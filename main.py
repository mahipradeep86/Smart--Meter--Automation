import os
import sys
import json
import logging
from logging.handlers import TimedRotatingFileHandler
import win32com.client
import pythoncom
from datetime import datetime, timedelta
import qrcode
from PIL import Image
from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
from openpyxl import load_workbook
import time
import glob

# === PATH SETUP ===
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)

def resolve_path(path):
    if not os.path.isabs(path):
        return os.path.join(BASE_DIR, path)
    return path

# === CONFIG LOADING ===
def load_config():
    main_config_path = resolve_path('main_config.json')
    try:
        with open(main_config_path, 'r') as f:
            main_config = json.load(f)
            config_file_path = main_config['config_file_path']
    except Exception as e:
        raise Exception(f"Failed to load main_config.json: {e}")

    full_config_path = resolve_path(config_file_path)
    try:
        with open(full_config_path, 'r') as f:
            config = json.load(f)
    except Exception as e:
        raise Exception(f"Failed to load {config_file_path}: {e}")

    return config

config = load_config()

DEFECTIVE_THRESHOLD = config['DEFECTIVE_THRESHOLD']
TEMPLATE_FILE = resolve_path(config['TEMPLATE_FILE'])
OUTPUT_FOLDER = resolve_path(config['OUTPUT_FOLDER'])
LOG_FOLDER = resolve_path(config['LOG_FOLDER'])
LOG_FILENAME = config['LOG_FILENAME']
LOG_RETENTION_DAYS = config.get('LOG_RETENTION_DAYS', 30)
PRINT_AREA = config['PRINT_AREA']
ALERT_TEXT = config['ALERT_TEXT']
TIMESTAMP_FORMAT = config['TIMESTAMP_FORMAT']
QR_FOLDER = resolve_path(config['QR_FOLDER'])
CELL_MAP = config.get('CELL_MAP', {})

# === LOGGING WITH AUTO DELETE ===
os.makedirs(LOG_FOLDER, exist_ok=True)
log_path = os.path.join(LOG_FOLDER, LOG_FILENAME)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        TimedRotatingFileHandler(
            log_path,
            when='midnight',
            interval=1,
            backupCount=LOG_RETENTION_DAYS,
            encoding='utf-8'
        ),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

def cleanup_old_logs():
    """Delete log files older than LOG_RETENTION_DAYS"""
    try:
        cutoff_date = datetime.now() - timedelta(days=LOG_RETENTION_DAYS)
        log_pattern = os.path.join(LOG_FOLDER, f"{LOG_FILENAME}.*")
        
        deleted_count = 0
        for log_file in glob.glob(log_pattern):
            file_time = datetime.fromtimestamp(os.path.getmtime(log_file))
            if file_time < cutoff_date:
                os.remove(log_file)
                deleted_count += 1
                logger.info(f"Deleted old log: {os.path.basename(log_file)}")
        
        if deleted_count > 0:
            logger.info(f"Log cleanup complete: {deleted_count} old files deleted")
        else:
            logger.info(f"Log cleanup: No files older than {LOG_RETENTION_DAYS} days")
            
    except Exception as e:
        logger.error(f"Log cleanup failed: {e}")

cleanup_old_logs()

app = Flask(__name__)
CORS(app)

# === Helper to write cells with black font + unhide + error handling ===
def write_cell(ws, key, value, is_bold=False, font_size=None):
    cell_name = CELL_MAP.get(key)
    if not cell_name:
        logger.warning(f"No cell mapping for key '{key}'. Skipping.")
        return False

    try:
        rng = ws.Range(cell_name)
    except Exception as e:
        logger.warning(f"Named range '{cell_name}' not found for key '{key}'. Skipping. Error: {e}")
        return False

    try:
        rng.Value = value
        rng.Font.Color = 0
        rng.NumberFormat = 'General'
        if is_bold:
            rng.Font.Bold = True
        if font_size:
            rng.Font.Size = font_size
        logger.info(f"Filled {cell_name}: {value}")
        return True
    except Exception as e:
        logger.error(f"Failed to write to {cell_name}: {e}")
        return False

# === QR GENERATION WITH TEXT PREFIX ===
def generate_qr(data, filename):
    os.makedirs(QR_FOLDER, exist_ok=True)

    logger.info(f"QR Raw Data: {data}")

    benchName = str(data.get('benchName', 'NA')).strip() or 'NA'
    batchNo = str(data.get('batchNo', 'NA')).strip() or 'NA'
    timestamp = str(data.get('timestamp', 'NA')).strip() or 'NA'
    dut_index = str(data.get('dut_index', 'NA')).strip() or 'NA'
    total_duts = str(data.get('total_duts', 'NA')).strip() or 'NA'
    positionNo = str(data.get('positionNo', 'NA')).strip() or 'NA'
    dutSerialNo = str(data.get('dutSerialNo', 'NA')).strip() or 'NA'
    reason = str(data.get('reason', 'NA')).strip() or 'NA'
    is_alert = data.get('is_alert', False)
    deploymentID = str(data.get('deploymentID', 'NA')).strip() or 'NA'

    qr_content = f"""TEXT:
BENCH {benchName}
BATCH {batchNo}
TIME {timestamp}
DUT {dut_index} OF {total_duts}
POSITION {positionNo}
SERIAL {dutSerialNo}
REASON {reason}
ALERT {is_alert}
DEPLOY {deploymentID}"""

    logger.info(f"QR Content String: {qr_content}")
    logger.info(f"QR Content Length: {len(qr_content)}")

    if len(qr_content.strip()) < 20:
        logger.error("QR CONTENT TOO SHORT! Data missing from input JSON.")
        qr_content = f"TEXT:\nERROR DATA MISSING\nBATCH {batchNo}\nSN {dutSerialNo}"

    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_H,
        box_size=30,
        border=4,
    )
    qr.add_data(qr_content)
    qr.make(fit=True)

    img = qr.make_image(fill_color="black", back_color="white").convert('RGB')

    dpi = 600
    filepath = os.path.join(QR_FOLDER, filename)
    img.save(filepath, dpi=(dpi, dpi))
    logger.info(f"Generated QR: {filepath} size:{img.size} dpi:{dpi}")
    return filepath

# === EXCEL GENERATION & PRINT ===
def generate_excel(data):
    failed_duts = data.get('failedDutSerials', [])
    dut_count = len(failed_duts)
    is_alert = dut_count >= DEFECTIVE_THRESHOLD

    logger.info(f"=== ALERT CHECK === DUT count: {dut_count}, Threshold: {DEFECTIVE_THRESHOLD}, Alert: {is_alert}")

    if is_alert:
        logger.warning(f"HIGH DEFECT ALERT: {dut_count} DUTs in Bench {data['benchName']} Batch {data['batchNo']}")

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    batch_id = f"B{data['batchNo']}_{timestamp}"
    print_timestamp = datetime.now().strftime(TIMESTAMP_FORMAT)

    generated_files = []

    pythoncom.CoInitialize()

    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        try:
            for idx, dut in enumerate(failed_duts, 1):
                wb = load_workbook(TEMPLATE_FILE)
                ws = wb.active
                ws.print_area = PRINT_AREA

                filename = f"print_{batch_id}_{idx}.xlsx"
                filepath = os.path.abspath(os.path.join(OUTPUT_FOLDER, filename))
                wb.save(filepath)
                wb.close()

                time.sleep(0.5)
                filepath = os.path.normpath(filepath)

                generated_files.append(filename)
                logger.info(f"Generated clean Excel: {filename}")

                try:
                    wb_xl = excel.Workbooks.Open(filepath)
                    ws_xl = wb_xl.ActiveSheet

                    try:
                        ws_xl.Unprotect()
                        logger.info("Sheet unprotected")
                    except:
                        pass

                    wb_xl.Application.ActiveWorkbook.WebOptions.AllowPNG = True

                    if is_alert:
                        write_cell(ws_xl, 'alert', ALERT_TEXT, is_bold=True, font_size=12)
                    else:
                        write_cell(ws_xl, 'alert', '')

                    write_cell(ws_xl, 'print_timestamp', print_timestamp)
                    write_cell(ws_xl, 'benchName', data['benchName'])
                    write_cell(ws_xl, 'batchNo', data['batchNo'])
                    write_cell(ws_xl, 'index', str(idx))
                    write_cell(ws_xl, 'positionNo', dut.get('positionNo', 'NA'))
                    write_cell(ws_xl, 'dutSerialNo', dut.get('dutSerialNo', 'NA'))
                    write_cell(ws_xl, 'status', 'FAIL')
                    write_cell(ws_xl, 'reason', dut.get('reason', 'NA'))
                    write_cell(ws_xl, 'batchNo_repeat', data['batchNo'])

                    qr_data = {
                        'benchName': data['benchName'],
                        'batchNo': data['batchNo'],
                        'timestamp': print_timestamp,
                        'dut_index': idx,
                        'total_duts': dut_count,
                        'positionNo': dut.get('positionNo', 'NA'),
                        'dutSerialNo': dut.get('dutSerialNo', 'NA'),
                        'reason': dut.get('reason', 'NA'),
                        'deploymentID': data.get('deploymentID', 'NA'),
                        'is_alert': is_alert
                    }

                    qr_filename = f"qr_{batch_id}_{idx}.png"
                    qr_path = generate_qr(qr_data, qr_filename)
                    qr_path = os.path.normpath(qr_path)

                    qr_inserted = False
                    try:
                        qr_cell_name = CELL_MAP.get('qr_cell', 'C3')
                        qr_cell = ws_xl.Range(qr_cell_name)

                        width = 180
                        height = 180

                        left = qr_cell.Left + 5
                        top = qr_cell.Top + 5

                        logger.info(
                            f"QR Cell: {qr_cell_name} | Cell Size: W:{qr_cell.Width} H:{qr_cell.Height} | QR Size: {width}x{height}")

                        for shape in ws_xl.Shapes:
                            if shape.Name.startswith("QR_"):
                                shape.Delete()

                        pic = ws_xl.Shapes.AddPicture(qr_path, False, True, left, top, width, height)
                        pic.Name = f"QR_{idx}"
                        pic.Placement = 1
                        pic.LockAspectRatio = False
                        pic.Width = width
                        pic.Height = height

                        qr_inserted = True
                        logger.info(f"QR inserted. Final size W:{pic.Width} H:{pic.Height} Placement: FreeFloating")

                    except Exception as e:
                        logger.error(f"Failed to insert QR at cell: {e}", exc_info=True)

                    if not qr_inserted:
                        logger.warning(f"QR insert failed for {filename}")

                    ws_xl.PageSetup.PrintQuality = 600
                    ws_xl.PageSetup.BlackAndWhite = False
                    ws_xl.PageSetup.Zoom = False
                    ws_xl.PageSetup.FitToPagesWide = 1
                    ws_xl.PageSetup.FitToPagesTall = 1
                    logger.info("Print quality set to 600 DPI, Color mode for darker print")

                    ws_xl.PrintOut()
                    logger.info(f"Printed via Excel COM with QR: {filename}")

                    wb_xl.Close(SaveChanges=False)
                    time.sleep(2)

                except Exception as e:
                    logger.error(f"Print failed for {filename}: {str(e)}", exc_info=True)

        finally:
            excel.Quit()

    finally:
        pythoncom.CoUninitialize()

    return batch_id, generated_files, dut_count, is_alert

# === FLASK ROUTES ===
@app.route('/api/v1/smart-print-test', methods=['POST'])
def print_report():
    try:
        data = request.get_json()
        logger.info(f"API Request Data: {data}")

        required_fields = ['benchName', 'batchNo', 'deploymentID', 'failedDutSerials']
        for field in required_fields:
            if field not in data:
                return jsonify({'error': f'Missing required field: {field}'}), 400

        batch_id, files, dut_count, is_alert = generate_excel(data)

        return jsonify({
            'success': True,
            'batch_id': batch_id,
            'files_generated': files,
            'dut_count': dut_count,
            'alert_triggered': is_alert,
            'message': f'Generated {len(files)} files. Alert: {is_alert}'
        })

    except Exception as e:
        logger.error(f"API Error: {str(e)}", exc_info=True)
        return jsonify({'error': str(e)}), 500

@app.route('/api/download/<filename>', methods=['GET'])
def download_file(filename):
    try:
        return send_from_directory(OUTPUT_FOLDER, filename, as_attachment=True)
    except Exception as e:
        return jsonify({'error': str(e)}), 404

@app.route('/api/health', methods=['GET'])
def health():
    return jsonify({'status': 'running', 'timestamp': datetime.now().isoformat()})

if __name__ == '__main__':
    logger.info("=== Flask Server Starting ===")
    logger.info(f"BASE_DIR: {BASE_DIR}")
    logger.info(f"Template: {TEMPLATE_FILE}")
    logger.info(f"Output: {OUTPUT_FOLDER}")
    logger.info(f"QR Folder: {QR_FOLDER}")
    logger.info(f"Print Area: {PRINT_AREA}")
    logger.info(f"Log Retention: {LOG_RETENTION_DAYS} days")
    logger.info(f"Cell Map Loaded: {CELL_MAP}")
    app.run(host='0.0.0.0', port=5000, debug=False)
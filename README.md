# Smart Meter QC Automation | Python Flask API

### 🎯 Problem Solved
In Smart Meter production, QC engineers manually tested each unit and entered failure data into Excel. When error batches occurred, identifying trends was slow. Reporting 100+ DUT results per DNVGL standards took 3+ hours of manual copy-paste, delaying shipment decisions.

### 💡 Solution Built
Developed a Flask-based automation tool for the QC line. Engineers perform manual tests and send the results as JSON data. The system auto-populates a standardized DNVGL Excel template and instantly flags critical failures. 

**Key Logic**: If a specific error occurs **more than 10 times continuously**, the system generates a high-priority alert report for the production manager to stop the line.

### 🚀 Key Features
- **JSON to Excel Engine**: Parses QC test JSON and maps data to DNVGL template.xlsx
- **Batch Processing**: Generates individual reports for 100+ DUTs in one click
- **Smart Alerting**: Auto-detects and flags if same error repeats >10 times in a row
- **Web Interface**: Simple upload form for engineers to submit test data
- **DNVGL Compliant**: Output reports match exact DNVGL certification format

### 📈 Business Impact
- **Reduced QC reporting time by 95%**: From 3 hours to under 10 minutes
- **Prevented faulty batch shipments**: 10x continuous error rule stops bad lots early
- **Eliminated data entry errors**: Direct JSON-to-Excel removes manual typos
- **Faster DNVGL certification**: Standardized reports speed up audits

### 🛠️ Tech Stack
- **Backend**: Python, Flask
- **Data Processing**: Pandas, Openpyxl, JSON
- **Frontend**: HTML, Bootstrap
- **Domain**: DNVGL Smart Meter Testing, Production QC

### ⚙️ How to Run
1. `pip install -r requirements.txt`
2. `python app.py`
3. POST JSON test data to `/upload` endpoint or use web form
4. Download generated Excel reports with error highlights

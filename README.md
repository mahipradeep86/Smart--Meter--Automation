   # Energy Meter QC Analytics - API to Excel Automation with Defect Alert System
## Project Overview
End-to-end data pipeline that collects real-time test data from energy meter testing bench APIs, 
populates DNVGL-compliant Excel reports, and runs analytics to identify failure patterns.

## Key Features - Data Analyst Role
1. **API Data Collection**: Pulls live JSON test data from multiple testing benches via REST API
2. **Automated Report Generation**: Populates official DNVGL Excel templates using Python - 0 manual entry
3. **Defect Analytics**: Identifies individual defect for each failed meter with error codes
4. **Bench Performance Tracking**: Analytics engine flags which testing bench has abnormally high defect rate
5. **Smart Alert System**: Triggers warnings when same defect occurs >10 times continuously on a bench, 
   preventing faulty batch release

## Business Impact
- **95% Time Reduction**: 3 hours manual Excel work → 10 mins automated
- **Proactive Quality Control**: Identified faulty testing bench before 500+ meters were shipped
- **Data-Driven Decisions**: Converted raw API logs into actionable QC insights for management

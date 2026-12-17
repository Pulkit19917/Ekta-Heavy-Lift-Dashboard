# Ekta Dashboard
### Fleet Management & Business Intelligence Platform

An industry-focused dashboard designed to centralize fleet operations, equipment performance, maintenance monitoring, billing analysis, and management reporting.

## Overview

Ekta Dashboard is a Python-based business intelligence application developed to simplify operational monitoring and management reporting for equipment-intensive logistics and container-handling operations.

The platform brings operational information into a centralized dashboard, helping management monitor equipment utilization, identify operational inefficiencies, analyse breakdowns, and improve business decision-making.

## Key Features

### 1. Fleet & Asset Management
- Centralized equipment monitoring.
- Asset register and equipment information.
- Equipment-wise operational analysis.
- Fleet performance monitoring.

### 2. Operational Analysis
- Monthly operational summaries.
- Equipment working-hour analysis.
- Breakdown monitoring.
- Site-wise operational reporting.
- Performance comparison across locations.

### 3. Maintenance & Breakdown Monitoring
- Breakdown tracking.
- Equipment downtime analysis.
- Maintenance-related monitoring.
- Identification of equipment performance issues.

### 4. Billing & Financial Analysis
- Billing and SES-related monitoring.
- Operational data supporting revenue analysis.
- Equipment-wise and site-wise reporting.
- Management reporting support.

### 5. Data Management & Reporting
- Excel-based data integration.
- Structured operational data processing.
- Automated reporting workflows.
- Interactive dashboard visualizations.

## Technology Stack

| Technology | Purpose |
|---|---|
| Python | Application development |
| Streamlit | Interactive dashboard |
| Pandas | Data processing |
| NumPy | Numerical analysis |
| Plotly | Data visualization |
| SQL Server | Database integration |
| PyODBC | Database connectivity |
| Excel / OpenPyXL | Spreadsheet processing |
| GitHub | Version control |
| Streamlit Community Cloud | Cloud deployment |

## Project Structure

```text
Ekta-Dashboard/
│
├── modules/
│   ├── Live_A.py
│   ├── config.py
│   ├── analysis_tabs.py
│   ├── asset_dashboard.py
│   ├── billing_ses_tabs.py
│   └── other modules
│
├── json/
├── sql/
├── Worksheets/
├── Logsheet2/
│
├── requirements.txt
├── README.md
└── .gitignore
```

*Note: The cloud demonstration repository may exclude confidential operational data and local-only resources.*

## Deployment

The cloud demonstration version is being prepared for Streamlit Community Cloud.

**Application entry point:**
`modules/Live_A.py`

Deployment requirements:
- Python dependencies configured through `requirements.txt`.
- Cloud-compatible data sources.
- Secure database configuration.
- Separation of demonstration data from confidential operational information.

## Development Approach

This project follows a practical, operations-driven approach to business intelligence.

The application is designed around real operational reporting requirements, with an emphasis on:

- Data visibility.
- Operational efficiency.
- Equipment performance.
- Financial monitoring.
- Management decision support.

## Security & Data Privacy

This repository is intended to demonstrate application functionality.

Confidential business information, database credentials, private operational workbooks, and internal company records must not be published in the public repository.

## Future Development

- Cloud-based database integration.
- Advanced fleet performance analytics.
- Predictive maintenance indicators.
- Automated MIS reporting.
- Advanced financial and operational KPIs.
- Mobile-friendly dashboard experience.

## Project Purpose

To demonstrate how Python, SQL, Excel automation, and business intelligence can be combined to transform operational data into meaningful management insights.

**Built around practical fleet operations and business intelligence requirements.**

# BSNL FTTH Warangal OA Dashboard — V2

A Streamlit-based executive dashboard for BSNL FTTH provisioning analysis in Warangal OA.

## V2 highlights

- Executive KPI cards: Target, Cumulative, Daily Provision, Disconnections, Achievement and NET
- Interactive BBC-wise, Manager/MT-wise and Maintenance Franchisee analysis
- Multi-select filters for Manager/MT, Area/TIP, BBC and Maintenance Franchisee
- Interactive Plotly charts
- Source workbook validation before processing
- Data-quality visibility for unmapped OLT/BBC records
- Excel executive workbook with dashboard, data and editable master sheets
- Standalone HTML dashboard
- Temporary upload processing; no uploads directory is required
- Fixed datetime handling and previous-day provisioning-date comparison

## Input workbook

The application expects:

- Worksheet: `Sheet0`
- Header row: Excel row 3
- Required columns:
  - BBC Name
  - CLSR
  - Ont Acquisition Type
  - Disconnection reason
  - Completion_Date
  - Maintenance Franchisee
  - OLT IP
  - Order Id

The source filename can be anything.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deployment

The repository is ready for Streamlit deployment. No `uploads` folder is required. The uploaded workbook is written to a temporary session directory and removed after processing.

## Output workbook

The generated Excel file contains:

- `Dashboard` — executive KPI and charts
- `FTTHDashboard` — BBM/BBC performance table
- `Data` — classified source rows
- `OLT_BBC_Map` — editable OLT to BBC mapping
- `BBC_Master` — editable BBC targets/master information

## Important operational note

The embedded OLT/BBC and BBC target masters are the baseline supplied with this repository. When new OLTs, renamed BBCs, targets or organizational changes occur, update the master sheets in the generated workbook and, for permanent application changes, update the corresponding master data in `report_processor.py`.

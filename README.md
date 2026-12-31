<p align="center">
  <img src="docs/banner.jpg" alt="TradeBook Executive Order Dashboard" width="100%" />
</p>

<h1 align="center">TradeBook Executive Order Dashboard</h1>

<p align="center">
  A Streamlit executive dashboard that reads daily and monthly TradeBook Excel macro workbooks directly — delivering live KPIs, product and segment breakdowns, company comparisons, client/login trends, and role-based column permissions.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10+-3776AB?style=flat-square&logo=python&logoColor=white" alt="Python" />
  <img src="https://img.shields.io/badge/Streamlit-App-FF4B4B?style=flat-square&logo=streamlit&logoColor=white" alt="Streamlit" />
  <img src="https://img.shields.io/badge/Plotly-Interactive-3F4F75?style=flat-square&logo=plotly&logoColor=white" alt="Plotly" />
  <img src="https://img.shields.io/badge/Role_Access-Admin_%2F_Viewer-8B5CF6?style=flat-square" alt="Role Based Access" />
</p>

---

## Overview

Built for broking operations teams who already maintain daily and monthly TradeBook Excel logs. **TradeBook Executive Order Dashboard** reads those workbooks directly in read-only mode (no database required, nothing written back to Excel) and transforms them into an executive dark-theme analytics interface.

## Architecture

```mermaid
flowchart LR
    D["Daily TradeBook (.xlsm)"] --> EXT["extraction.py (pandas + openpyxl)"]
    M["Monthly TradeBook (.xlsm)"] --> EXT
    PERM["column_permissions.json"] --> UI["app.py (Streamlit + Plotly)"]
    EXT --> UI
```

## Source Sheet Mapping

| Section | Excel Source Sheet(s) |
|---|---|
| **KPI Cards** | `TABLE` live snapshot (falls back to latest row in `Daily_History`) |
| **Daily Trend** | `Daily_History` (daily workbook) |
| **Monthly Trend** | `Monthly_History` (monthly workbook) |
| **Product-wise Breakdown** | `TABLE` + `Monthly_Product_History` |
| **Segment-wise Breakdown** | `Monthly_Segment_History` |
| **Company Comparison** | `Daily_History` + `Monthly_History` |
| **Client & Login Counts** | `TABLE` (live) + `Daily_History` (trend) |

## Quick Start

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Configure paths & demo credentials (optional env vars)

| Variable | Default | Purpose |
|---|---|---|
| `TRADEBOOK_DAILY_PATH` | `TradeBook_Daily_Log.xlsm` | Path to daily TradeBook workbook |
| `TRADEBOOK_MONTHLY_PATH` | `TradeBook_Monthly_Log.xlsm` | Path to monthly TradeBook workbook |
| `DASHBOARD_ADMIN_PASS` | `demo-admin` | Password for `admin` role |
| `DASHBOARD_VIEWER_PASS` | `demo-viewer` | Password for `user` (viewer) role |

### 3. Run
```bash
streamlit run app.py
# or use start_dashboard.bat / start_dashboard.vbs on Windows
```

Open **`http://localhost:8501`** and point the sidebar file inputs at your TradeBook `.xlsm` files. Click **Refresh data** any time after updating Excel.

## Project Structure

```text
trade-order-dashboard/
├── docs/
│   └── banner.jpg               # Project cover illustration
├── .streamlit/
│   └── config.toml              # Dark theme configuration
├── app.py                       # Role-gated Streamlit dashboard UI
├── extraction.py                # Standalone Excel-parsing layer
├── column_permissions.json      # Column visibility schema per view
├── requirements.txt             # Python dependencies
├── start_dashboard.bat          # Windows launcher
└── start_dashboard.vbs          # Silent Windows launcher
```

> Local `.pkl` cache files and real TradeBook `.xlsm`/`.xlsx` workbooks are excluded via `.gitignore`.

---

<p align="center">Built by <strong>Saran VJ</strong> · IT Infrastructure &amp; Operations Automation</p>

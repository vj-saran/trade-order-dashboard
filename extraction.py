import os
import calendar
import warnings
import pandas as pd
import numpy as np

# Suppress pandas/openpyxl engine warnings
warnings.filterwarnings("ignore")

# ==========================================
# 1. EXCEL FILE & DATA CLEANING UTILITIES
# ==========================================

def safe_read_excel(file_path, sheet_name=0, header=0):
    """
    Safely reads an Excel sheet using multiple available engines:
    1. Calamine (fastest engine for xlsm/xlsx)
    2. Openpyxl (standard XLSX/XLSM reader)
    3. Default pandas fallback
    """
    if not os.path.exists(file_path):
        return pd.DataFrame()
    
    # Try Calamine engine
    try:
        return pd.read_excel(file_path, sheet_name=sheet_name, header=header, engine="calamine")
    except Exception:
        pass

    # Try Openpyxl engine
    try:
        return pd.read_excel(file_path, sheet_name=sheet_name, header=header, engine="openpyxl")
    except Exception:
        pass

    # Standard Pandas fallback
    try:
        return pd.read_excel(file_path, sheet_name=sheet_name, header=header)
    except Exception:
        return pd.DataFrame()


def clean_df(df):
    """
    Cleans raw DataFrame by dropping completely empty rows and columns,
    and stripping trailing/leading spaces from header string names.
    """
    if df.empty:
        return df
    
    # Drop rows and columns that are entirely NaN
    df = df.dropna(how="all").dropna(how="all", axis=1)
    
    # Clean up column header strings if flat index
    if not isinstance(df.columns, pd.MultiIndex):
        df.columns = [str(c).strip() for c in df.columns]
    
    return df


def parse_dates_safely(series):
    """
    Parses dates safely handling standard datetime strings as well as 
    Excel serial numbers (e.g., 45151 -> 2023-08-13).
    """
    if series.empty:
        return series
    
    # Try standard string conversion
    parsed = pd.to_datetime(series, errors="coerce")
    
    # Fallback for Excel numeric serial dates if mostly NaT
    if parsed.isna().sum() > (len(series) * 0.5):
        try:
            num_series = pd.to_numeric(series, errors="coerce")
            parsed = pd.to_datetime(num_series, unit="D", origin="1899-12-30", errors="coerce")
        except Exception:
            pass
            
    return parsed


# ==========================================
# 2. SHEET & COLUMN DISCOVERY LOGIC
# ==========================================

def find_sheet_by_keywords(sheet_names, primary_keywords, exclude_keywords=[]):
    """
    Scans a list of sheet names to find the best matching sheet 
    based on primary inclusion keywords and secondary exclusion keywords.
    """
    sheet_map = {str(s).lower().strip(): s for s in sheet_names}
    
    # First Pass: Must match primary keywords and avoid exclude keywords
    for s_low, s_original in sheet_map.items():
        if any(pk.lower() in s_low for pk in primary_keywords):
            if not any(ek.lower() in s_low for ek in exclude_keywords):
                return s_original
                
    # Second Pass: Fallback matching primary keywords without exclusion check
    for s_low, s_original in sheet_map.items():
        if any(pk.lower() in s_low for pk in primary_keywords):
            return s_original
            
    return None


def _month_name_to_number(text):
    """
    Matches a raw cell value like 'June', 'Jun', 'jun-26' etc. to a month
    number (1-12) by checking full and abbreviated month names. Returns
    None if no month can be identified.
    """
    if text is None:
        return None
    s = str(text).strip().lower()
    if not s:
        return None

    for num in range(1, 13):
        if s == calendar.month_name[num].lower() or s.startswith(calendar.month_abbr[num].lower()):
            return num
    return None


def _assign_years_to_months(month_numbers, anchor_date=None):
    """
    Login_History only stores bare month names (e.g. 'June', 'July',
    'August') with no year, so a plain pd.to_datetime() parse silently
    lands in year 1. This reconstructs real years by assuming the rows
    are consecutive, chronologically ascending months, anchored so the
    LAST row lines up with anchor_date (defaults to today).

    Walks backward from the most recent row: whenever a month number is
    greater than the next (more recent) row's month number, that means
    a year boundary was crossed, so the year steps back by one.
    """
    if anchor_date is None:
        anchor_date = pd.Timestamp.today()
    anchor_date = pd.Timestamp(anchor_date)

    n = len(month_numbers)
    years = [None] * n
    if n == 0:
        return years

    last_month = month_numbers[-1]
    last_year = anchor_date.year if (last_month is None or last_month <= anchor_date.month) else anchor_date.year - 1
    years[-1] = last_year

    prev_month, prev_year = last_month, last_year
    for i in range(n - 2, -1, -1):
        m = month_numbers[i]
        if m is None:
            years[i] = prev_year
            continue
        if prev_month is not None and m > prev_month:
            prev_year -= 1
        years[i] = prev_year
        prev_month = m

    return years


def parse_login_history_sheet(file_path, anchor_date=None):
    """
    Parses Login_History tab using explicit 0-indexed column positions:
    - Col A (0): SKY Month
    - Col B (1): SKY MOB
    - Col C (2): SKY WEB
    - Col E (4): Platform B MOB
    - Col F (5): Platform B WEB
    Ignores merged header names completely to prevent cross-contamination.

    The Month column in this sheet holds bare month names with no year
    (e.g. 'June'), so years are reconstructed via _assign_years_to_months
    rather than parsed directly - pd.to_datetime('June') silently produces
    year 1, which breaks any join against real dated data.
    """
    try:
        excel = pd.ExcelFile(file_path)
        sheet_name = find_sheet_by_keywords(excel.sheet_names, ["login_history", "login"])
        if not sheet_name:
            return pd.DataFrame()

        # Read without headers to use pure row/column indices
        df_raw = safe_read_excel(file_path, sheet_name=sheet_name, header=None)
        if df_raw.empty or len(df_raw) < 3:
            return pd.DataFrame()

        # Data starts at Row index 2 (Row 3 in Excel)
        data_df = df_raw.iloc[2:].copy().reset_index(drop=True)

        month_numbers_all = [_month_name_to_number(v) for v in data_df.iloc[:, 0]]
        keep_idx = [i for i, m in enumerate(month_numbers_all) if m is not None]
        if not keep_idx:
            return pd.DataFrame()

        month_numbers = [month_numbers_all[i] for i in keep_idx]
        years = _assign_years_to_months(month_numbers, anchor_date=anchor_date)

        res = pd.DataFrame()
        res["Month"] = [pd.Timestamp(year=y, month=m, day=1) for y, m in zip(years, month_numbers)]

        sky_mob = pd.to_numeric(data_df.iloc[keep_idx, 1], errors="coerce").fillna(0).reset_index(drop=True)
        sky_web = pd.to_numeric(data_df.iloc[keep_idx, 2], errors="coerce").fillna(0).reset_index(drop=True)
        gpkt_mob = pd.to_numeric(data_df.iloc[keep_idx, 4], errors="coerce").fillna(0).reset_index(drop=True)
        gpkt_web = pd.to_numeric(data_df.iloc[keep_idx, 5], errors="coerce").fillna(0).reset_index(drop=True)

        res["SKY_MOB"] = sky_mob
        res["SKY_WEB"] = sky_web
        res["GPKT_MOB"] = gpkt_mob
        res["GPKT_WEB"] = gpkt_web
        res["SKY_Logins"] = sky_mob + sky_web
        res["GPKT_Logins"] = gpkt_mob + gpkt_web
        res["Total_MOB"] = sky_mob + gpkt_mob
        res["Total_WEB"] = sky_web + gpkt_web
        res["Total_Logins"] = res["SKY_Logins"] + res["GPKT_Logins"]

        return res.sort_values("Month").reset_index(drop=True)
    except Exception as e:
        print(f"[ERROR] Parsing Login_History sheet by position: {e}")
        return pd.DataFrame()


def standardize_columns(df, is_monthly=False):
    """
    Standardizes column names across diverse excel structures into uniform 
    internal keys for charts and calculations (Date, Month, SKY_Trade, GPKT_Trade, Total_Orders).
    """
    if df.empty:
        return df
    
    df = df.copy()
    col_map = {str(c).lower().strip(): c for c in df.columns}

    # 1. Standardize Date / Month column
    date_col = next((c for l, c in col_map.items() if any(k in l for k in ["date", "month", "period", "dt", "day"])), None)
    if date_col:
        if is_monthly or "month" in date_col.lower():
            df["Month"] = parse_dates_safely(df[date_col])
        else:
            df["Date"] = parse_dates_safely(df[date_col])

    # 2. Standardize SKY Volume / Trade column
    sky_col = next((c for l, c in col_map.items() if "sky" in l and any(k in l for k in ["trade", "order", "vol", "total"])), None)
    if sky_col:
        df["SKY_Trade"] = pd.to_numeric(df[sky_col], errors="coerce").fillna(0)

    # 3. Standardize GPKT Volume / Trade column
    gpkt_col = next((c for l, c in col_map.items() if ("gpkt" in l or "platform_b" in l) and any(k in l for k in ["trade", "order", "vol", "total"])), None)
    if gpkt_col:
        df["GPKT_Trade"] = pd.to_numeric(df[gpkt_col], errors="coerce").fillna(0)

    # 4. Standardize Total Orders column
    total_col = next((c for l, c in col_map.items() if "total" in l and any(k in l for k in ["order", "trade", "vol"])), None)
    if total_col:
        df["Total_Orders"] = pd.to_numeric(df[total_col], errors="coerce").fillna(0)
    elif "SKY_Trade" in df.columns and "GPKT_Trade" in df.columns:
        df["Total_Orders"] = df["SKY_Trade"] + df["GPKT_Trade"]

    return df


# ==========================================
# 3. METRIC EXTRACTION HELPERS
# ==========================================

def get_row_value_by_keywords(row, keywords, prefix=""):
    """
    Searches a single pandas series/row for a numeric value matching column keywords 
    and an optional prefix (e.g., 'sky' or 'gpkt').
    """
    for col in row.index:
        c_low = str(col).lower()
        if any(k in c_low for k in keywords):
            if not prefix or prefix.lower() in c_low:
                try:
                    val = float(row[col])
                    if not np.isnan(val):
                        return val
                except Exception:
                    pass
    return 0


# ==========================================
# 4. MAIN EXTRACTION PIPELINE
# ==========================================

def load_all(daily_path, monthly_path):
    """
    Main extraction loader function that opens both Daily and Monthly Excel files,
    parses history logs, product breakdowns, segment breakdowns, and creates snapshots.
    """
    output = {
        "dashboard_raw": pd.DataFrame(),
        "daily_history": pd.DataFrame(),
        "daily_product_history": pd.DataFrame(),
        "daily_segment_history": pd.DataFrame(),
        "monthly_history": pd.DataFrame(),
        "monthly_product_history": pd.DataFrame(),
        "monthly_segment_history": pd.DataFrame(),
        "monthly_login_history": pd.DataFrame(),
        "daily_snapshot": {},
        "monthly_snapshot": {}
    }

    # ----------------------------------------------------
    # A. READ DAILY LOG FILE
    # ----------------------------------------------------
    if os.path.exists(daily_path):
        try:
            excel_daily = pd.ExcelFile(daily_path)
            d_sheets = excel_daily.sheet_names

            s_dash = find_sheet_by_keywords(d_sheets, ["dash", "summary", "kpi", "overview"])
            if s_dash:
                output["dashboard_raw"] = clean_df(safe_read_excel(daily_path, sheet_name=s_dash))

            s_daily_hist = find_sheet_by_keywords(d_sheets, ["daily_log", "daily", "history", "trend"], exclude_keywords=["prod", "seg"]) or (d_sheets[0] if d_sheets else None)
            if s_daily_hist:
                df_dh = clean_df(safe_read_excel(daily_path, sheet_name=s_daily_hist))
                output["daily_history"] = standardize_columns(df_dh, is_monthly=False)

            s_daily_prod = find_sheet_by_keywords(d_sheets, ["product", "prod"])
            if s_daily_prod:
                df_dp = clean_df(safe_read_excel(daily_path, sheet_name=s_daily_prod))
                output["daily_product_history"] = standardize_columns(df_dp, is_monthly=False)

            s_daily_seg = find_sheet_by_keywords(d_sheets, ["segment", "seg"])
            if s_daily_seg:
                df_ds = clean_df(safe_read_excel(daily_path, sheet_name=s_daily_seg))
                output["daily_segment_history"] = standardize_columns(df_ds, is_monthly=False)

        except Exception as e:
            print(f"[ERROR] Reading daily excel file ({daily_path}): {e}")

    # ----------------------------------------------------
    # B. READ MONTHLY LOG FILE
    # ----------------------------------------------------
    if os.path.exists(monthly_path):
        try:
            excel_monthly = pd.ExcelFile(monthly_path)
            m_sheets = excel_monthly.sheet_names

            s_monthly_hist = find_sheet_by_keywords(m_sheets, ["monthly_log", "monthly", "history", "summary"], exclude_keywords=["prod", "seg", "login"]) or (m_sheets[0] if m_sheets else None)
            if s_monthly_hist:
                df_mh = clean_df(safe_read_excel(monthly_path, sheet_name=s_monthly_hist))
                output["monthly_history"] = standardize_columns(df_mh, is_monthly=True)

            s_monthly_prod = find_sheet_by_keywords(m_sheets, ["product", "prod"])
            if s_monthly_prod:
                df_mp = clean_df(safe_read_excel(monthly_path, sheet_name=s_monthly_prod))
                output["monthly_product_history"] = standardize_columns(df_mp, is_monthly=True)

            s_monthly_seg = find_sheet_by_keywords(m_sheets, ["segment", "seg"])
            if s_monthly_seg:
                df_ms = clean_df(safe_read_excel(monthly_path, sheet_name=s_monthly_seg))
                output["monthly_segment_history"] = standardize_columns(df_ms, is_monthly=True)

            # Extract Login History Tab using Positional Parser.
            # Anchor the (year-less) month names in Login_History to the
            # latest real, dated month in Monthly_History so years are
            # reconstructed correctly instead of defaulting to "today".
            login_anchor = None
            if not output["monthly_history"].empty and "Month" in output["monthly_history"].columns:
                valid_months = output["monthly_history"]["Month"].dropna()
                if not valid_months.empty:
                    login_anchor = valid_months.max()

            df_login_hist = parse_login_history_sheet(monthly_path, anchor_date=login_anchor)
            if not df_login_hist.empty:
                output["monthly_login_history"] = df_login_hist
                
                if not output["monthly_history"].empty and "Month" in output["monthly_history"].columns:
                    # Drop existing login columns from monthly_history to avoid duplicate column conflicts
                    cols_to_drop = [c for c in output["monthly_history"].columns if any(k in c.lower() for k in ["login", "logins"])]
                    if cols_to_drop:
                        output["monthly_history"] = output["monthly_history"].drop(columns=cols_to_drop)
                    
                    # Normalize dates for merging
                    output["monthly_history"]["Month_Join"] = pd.to_datetime(output["monthly_history"]["Month"]).dt.to_period("M")
                    df_login_hist["Month_Join"] = pd.to_datetime(df_login_hist["Month"]).dt.to_period("M")
                    
                    merged = pd.merge(output["monthly_history"], df_login_hist.drop(columns=["Month"]), on="Month_Join", how="left")
                    output["monthly_history"] = merged.drop(columns=["Month_Join"])

        except Exception as e:
            print(f"[ERROR] Reading monthly excel file ({monthly_path}): {e}")

    # ----------------------------------------------------
    # C. BUILD DAILY SNAPSHOT METRICS
    # ----------------------------------------------------
    dh = output["daily_history"]
    if not dh.empty:
        latest_row = dh.iloc[-1]
        dt_val = latest_row.get("Date")
        output["daily_snapshot"] = {
            "period_label": dt_val.strftime("%d.%m.%Y") if pd.notna(dt_val) and hasattr(dt_val, "strftime") else "Latest Daily",
            "total_orders": float(latest_row.get("Total_Orders", 0)),
            "sky_totals": {"Trade": float(latest_row.get("SKY_Trade", 0))},
            "gpkt_totals": {"Trade": float(latest_row.get("GPKT_Trade", 0))},
            "sky_clients": get_row_value_by_keywords(latest_row, ["client", "clients"], "sky"),
            "gpkt_clients": get_row_value_by_keywords(latest_row, ["client", "clients"], "gpkt") or get_row_value_by_keywords(latest_row, ["client", "clients"], "platform_b"),
            "sky_logins": get_row_value_by_keywords(latest_row, ["login", "logins"], "sky"),
            "gpkt_logins": get_row_value_by_keywords(latest_row, ["login", "logins"], "gpkt") or get_row_value_by_keywords(latest_row, ["login", "logins"], "platform_b"),
        }

    # ----------------------------------------------------
    # D. BUILD MONTHLY SNAPSHOT METRICS
    # ----------------------------------------------------
    mh = output["monthly_history"]
    lh = output["monthly_login_history"]
    if not mh.empty:
        latest_m_row = mh.iloc[-1]
        m_val = latest_m_row.get("Month")
        
        # Prefer direct values from positional login parser
        if not lh.empty:
            latest_l_row = lh.iloc[-1]
            sky_logins_val = float(latest_l_row.get("SKY_Logins", 0))
            gpkt_logins_val = float(latest_l_row.get("GPKT_Logins", 0))
            total_logins_val = float(latest_l_row.get("Total_Logins", 0))
        else:
            sky_logins_val = float(latest_m_row.get("SKY_Logins", 0)) or get_row_value_by_keywords(latest_m_row, ["login", "logins"], "sky")
            gpkt_logins_val = float(latest_m_row.get("GPKT_Logins", 0)) or get_row_value_by_keywords(latest_m_row, ["login", "logins"], "gpkt") or get_row_value_by_keywords(latest_m_row, ["login", "logins"], "platform_b")
            total_logins_val = sky_logins_val + gpkt_logins_val

        output["monthly_snapshot"] = {
            "period_label": m_val.strftime("%B %Y") if pd.notna(m_val) and hasattr(m_val, "strftime") else "Latest Month",
            "total_orders": float(latest_m_row.get("Total_Orders", 0)),
            "sky_totals": {"Trade": float(latest_m_row.get("SKY_Trade", 0))},
            "gpkt_totals": {"Trade": float(latest_m_row.get("GPKT_Trade", 0))},
            "sky_clients": get_row_value_by_keywords(latest_m_row, ["client", "clients"], "sky"),
            "gpkt_clients": get_row_value_by_keywords(latest_m_row, ["client", "clients"], "gpkt") or get_row_value_by_keywords(latest_m_row, ["client", "clients"], "platform_b"),
            "sky_logins": sky_logins_val,
            "gpkt_logins": gpkt_logins_val,
            "total_logins": total_logins_val,
        }

    return output
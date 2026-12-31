import hashlib
import json
import os
import pickle
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from extraction import load_all

# ==========================================
# 1. INITIAL CONFIGURATION & PAGE SETUP
# ==========================================
st.set_page_config(
    page_title="TradeBook Executive Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# User Database with Roles
USER_DB = {
    "admin": {
        "password": hashlib.sha256(os.environ.get("DASHBOARD_ADMIN_PASS", "demo-admin").encode()).hexdigest(),
        "role": "admin",
    },
    "user": {
        "password": hashlib.sha256(os.environ.get("DASHBOARD_VIEWER_PASS", "demo-viewer").encode()).hexdigest(),
        "role": "viewer",
    },
}


def verify_credentials(username, password):
  hashed_input = hashlib.sha256(password.encode()).hexdigest()
  user_info = USER_DB.get(username)
  if user_info and user_info["password"] == hashed_input:
    return user_info["role"]
  return None


if "authenticated" not in st.session_state:
  st.session_state.authenticated = False

# Global File Assets
LOGO_PATH = os.environ.get("LOGO_PATH", "logo.png")

# ==========================================
# 2. LOGIN SCREEN GUARD (Original Layout)
# ==========================================
if not st.session_state.authenticated:
  col1, col2, col3 = st.columns([1, 1.2, 1])
  with col2:
    st.markdown("<br><br>", unsafe_allow_html=True)
    with st.container(border=True):
      if os.path.exists(LOGO_PATH):
        _, center_col, _ = st.columns([1, 2, 1])
        with center_col:
          st.image(LOGO_PATH, use_container_width=True)
        st.markdown("<br>", unsafe_allow_html=True)

      st.markdown("### 🔒 Executive Dashboard Login")
      st.caption("Please log in to access trading analytics.")

      with st.form("login_form"):
        username = st.text_input("Username", value="")
        password = st.text_input("Password", type="password")
        submit = st.form_submit_button("Log In", use_container_width=True)

        if submit:
          role = verify_credentials(username, password)
          if role:
            st.session_state.authenticated = True
            st.session_state.user = username
            st.session_state.role = role
            st.success("Login successful!")
            st.rerun()
          else:
            st.error("Invalid Username or Password")
  st.stop()

# ==========================================
# 3. GLOBAL CONFIG & COLOR SEMANTICS
# ==========================================
SEMANTIC_COLORS = {
    "SKY": "#3b82f6",  # Blue
    "SKY_Trade": "#3b82f6",
    "SKY_Clients": "#3b82f6",
    "GPKT": "#f97316",  # Orange
    "Platform B": "#f97316",
    "GPKT_Trade": "#f97316",
    "GPKT_Clients": "#f97316",
    "MOB": "#8b5cf6",  # Soft Purple Accent
    "WEB": "#f97316",  # Orange
    "Total_Orders": "#6366f1",  # Indigo/Violet
    "ACCENT": "#10b981",  # Emerald Green
}

CACHE_FILE = r"dashboard_data.pkl"
PERMISSIONS_FILE = r"column_permissions.json"

# Default Log Paths (Hidden from UI)
DEFAULT_DAILY_PATH = (
    os.environ.get("TRADEBOOK_DAILY_PATH", "TradeBook_Daily_Log.xlsm")
)
DEFAULT_MONTHLY_PATH = (
    os.environ.get("TRADEBOOK_MONTHLY_PATH", "TradeBook_Monthly_Log.xlsm")
)

if "daily_log_path" not in st.session_state:
  st.session_state.daily_log_path = DEFAULT_DAILY_PATH

if "monthly_log_path" not in st.session_state:
  st.session_state.monthly_log_path = DEFAULT_MONTHLY_PATH


# JSON Persistence Helper Functions
def load_permissions_from_json():
  if os.path.exists(PERMISSIONS_FILE):
    try:
      with open(PERMISSIONS_FILE, "r") as f:
        return json.load(f)
    except Exception:
      pass
  return {}


def save_permissions_to_json(perms):
  try:
    with open(PERMISSIONS_FILE, "w") as f:
      json.dump(perms, f, indent=4)
  except Exception as e:
    st.error(f"Error saving permissions: {e}")


# Initialize per-page viewer allowed columns dictionary state from JSON
if "page_viewer_cols" not in st.session_state:
  st.session_state.page_viewer_cols = load_permissions_from_json()

# ==========================================
# 4. MULTI-THEME & CUSTOM ACCENT PALETTE
# ==========================================
THEMES = {
    "Light": {
        "bg": "#f8fafc",
        "bg2": "#ffffff",
        "text": "#0f172a",
        "border": "rgba(15, 23, 42, 0.08)",
        "input_bg": "#f1f5f9",
        "shadow": "0 4px 20px rgba(15, 23, 42, 0.06)",
        "plotly_template": "plotly_white",
        "grid": "rgba(15, 23, 42, 0.08)",
    },
    "Dark": {
        "bg": "#0b0f19",
        "bg2": "#111827",
        "text": "#f1f5f9",
        "border": "rgba(148, 163, 184, 0.15)",
        "input_bg": "#1a2333",
        "shadow": "0 4px 20px rgba(0, 0, 0, 0.4)",
        "plotly_template": "plotly_dark",
        "grid": "rgba(148, 163, 184, 0.15)",
    },
    "Warm / Sepia": {
        "bg": "#fdfbf7",
        "bg2": "#f4f1ea",
        "text": "#292524",
        "border": "rgba(41, 37, 36, 0.12)",
        "input_bg": "#e7e5e4",
        "shadow": "0 4px 18px rgba(28, 25, 23, 0.06)",
        "plotly_template": "simple_white",
        "grid": "rgba(41, 37, 36, 0.08)",
    },
}

# Sidebar controls for Theme and Custom Accent Color
with st.sidebar:
  st.markdown("### 🎨 Appearance & Themes")
  st.caption("Theme Preset")

  th_col1, th_col2, th_col3 = st.columns(3)
  with th_col1:
    if st.button(
        "Light",
        use_container_width=True,
        type=(
            "primary"
            if st.session_state.get("active_theme", "Light") == "Light"
            else "secondary"
        ),
    ):
      st.session_state.active_theme = "Light"
      st.rerun()
  with th_col2:
    if st.button(
        "Dark",
        use_container_width=True,
        type=(
            "primary"
            if st.session_state.get("active_theme", "Light") == "Dark"
            else "secondary"
        ),
    ):
      st.session_state.active_theme = "Dark"
      st.rerun()
  with th_col3:
    if st.button(
        "Sepia",
        use_container_width=True,
        type=(
            "primary"
            if st.session_state.get("active_theme", "Light") == "Warm / Sepia"
            else "secondary"
        ),
    ):
      st.session_state.active_theme = "Warm / Sepia"
      st.rerun()

  selected_theme_name = st.session_state.get("active_theme", "Light")
  custom_accent = st.color_picker(
      "Custom Accent Color", value="#3b82f6", key="user_accent"
  )

T = THEMES[selected_theme_name]

# ==========================================
# 5. FINSET-INSPIRED THEME & UI STYLING
# ==========================================
st.markdown(
    f"""
    <style>
        :root, .stApp {{
            --background-color: {T['bg']};
            --secondary-background-color: {T['bg2']};
            --text-color: {T['text']};
            --accent-color: {custom_accent};
            --card-bg: var(--secondary-background-color, {T['bg2']});
            --card-border: {T['border']};
            --text-main: var(--text-color, {T['text']});
        }}

        header[data-testid="stHeader"] {{
            background-color: transparent !important;
            z-index: 1000 !important;
        }}

        [data-testid="stSidebarCollapsedControl"] {{
            color: var(--text-color) !important;
            display: block !important;
        }}

        html, body, .stApp,
        [data-testid="stAppViewContainer"],
        [data-testid="stMain"],
        [data-testid="stBottomBlockContainer"] {{
            background-color: var(--background-color) !important;
            color: var(--text-color) !important;
        }}

        .stMarkdown, .stMarkdown p, .stMarkdown li, .stMarkdown span,
        h1, h2, h3, h4, h5, h6,
        .stCaption, [data-testid="stCaptionContainer"],
        .stRadio label, .stRadio span, .stRadio p,
        .stButton button, .stToggle label, .stToggle span,
        .stMetric label, .stMetric div,
        label, .stSelectbox label, .stDateInput label, .stMultiSelect label {{
            color: var(--text-color) !important;
        }}

        hr {{ border-color: var(--card-border) !important; }}

        /* Universal Button & Form Submit & Download Button Fix */
        .stButton > button, 
        [data-testid="stFormSubmitButton"] > button, 
        [data-testid="stDownloadButton"] > button {{
            background-color: var(--secondary-background-color) !important;
            color: var(--text-color) !important;
            border: 1px solid var(--card-border) !important;
            border-radius: 10px !important;
        }}
        .stButton > button:hover, 
        [data-testid="stFormSubmitButton"] > button:hover, 
        [data-testid="stDownloadButton"] > button:hover {{
            border-color: var(--accent-color) !important;
            color: var(--accent-color) !important;
        }}

        /* Expander Styling Fix */
        [data-testid="stExpander"] {{
            background-color: var(--secondary-background-color) !important;
            border: 1px solid var(--card-border) !important;
            border-radius: 12px !important;
        }}
        [data-testid="stExpander"] summary, 
        [data-testid="stExpander"] summary * {{
            color: var(--text-color) !important;
        }}

        [data-testid="stDateInput"] input,
        [data-testid="stTextInput"] input,
        [data-baseweb="input"] {{
            background-color: {T['input_bg']} !important;
            color: {T['text']} !important;
            border-color: {T['border']} !important;
            border-radius: 10px !important;
        }}

        /* Main Area Selectbox & Multiselect Theme Sync */
        [data-testid="stMain"] [data-baseweb="select"],
        [data-testid="stMain"] [data-baseweb="select"] > div {{
            background-color: {T['input_bg']} !important;
            color: {T['text']} !important;
            border-color: {T['border']} !important;
            border-radius: 10px !important;
        }}
        [data-testid="stMain"] [data-baseweb="select"] span,
        [data-testid="stMain"] [data-baseweb="select"] svg {{
            color: {T['text']} !important;
            fill: {T['text']} !important;
            -webkit-text-fill-color: {T['text']} !important;
        }}

        /* Dropdown Popover Menu */
        div[data-baseweb="popover"],
        div[role="listbox"],
        ul[role="listbox"] {{
            background-color: {T['bg2']} !important;
            color: {T['text']} !important;
            border: 1px solid {T['border']} !important;
            border-radius: 10px !important;
        }}
        div[role="option"] {{
            background-color: {T['bg2']} !important;
            color: {T['text']} !important;
        }}
        div[role="option"] span {{
            color: {T['text']} !important;
            -webkit-text-fill-color: {T['text']} !important;
        }}
        div[role="option"]:hover {{
            background-color: {custom_accent} !important;
        }}
        div[role="option"]:hover span {{
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
        }}

        [data-testid="stDataFrameResizable"], [data-testid="stDataFrame"] {{
            background-color: var(--secondary-background-color) !important;
            border-radius: 12px !important;
        }}

        .block-container {{
            max-width: 100% !important;
            padding-left: 2.5rem !important;
            padding-right: 2.5rem !important;
            padding-top: 2rem !important;
        }}

        @media (max-width: 768px) {{
            .block-container {{
                padding-left: 1rem !important;
                padding-right: 1rem !important;
                padding-top: 1.5rem !important;
            }}
        }}

        section[data-testid="stSidebar"] {{
            background-color: var(--secondary-background-color, {T['bg2']}) !important;
            border-right: 1px solid var(--card-border) !important;
            z-index: 1001 !important;
            box-shadow: {T['shadow']};
        }}

        section[data-testid="stSidebar"] > div {{
            background-color: var(--secondary-background-color, {T['bg2']}) !important;
        }}

        @media (max-width: 768px) {{
            section[data-testid="stSidebar"] {{
                width: 82vw !important;
                min-width: 260px !important;
            }}
            section[data-testid="stSidebar"] div[role="radiogroup"] label {{
                padding: 10px 8px !important;
                font-size: 0.95rem !important;
            }}
        }}

        [data-testid="stImage"] button,
        [data-testid="stImageContainer"] button,
        [data-testid="stImageActionButtons"],
        [data-testid="stImage"] [data-testid="stElementActionButton"],
        button[title*="fullscreen" i],
        button[aria-label*="fullscreen" i] {{
            display: none !important;
            visibility: hidden !important;
            opacity: 0 !important;
            pointer-events: none !important;
        }}

        section[data-testid="stSidebar"] *, 
        section[data-testid="stSidebar"] label, 
        section[data-testid="stSidebar"] span,
        section[data-testid="stSidebar"] p,
        section[data-testid="stSidebar"] div[role="radiogroup"] label {{
            color: var(--text-color) !important;
            opacity: 1 !important;
        }}

        [data-testid="stVerticalBlock"] > [data-testid="element-container"] > [data-testid="stContainer"] {{
            background-color: var(--secondary-background-color, {T['bg2']}) !important;
            border-radius: 16px !important;
            border: 1px solid var(--card-border) !important;
            box-shadow: {T['shadow']} !important;
            padding: 18px !important;
        }}

        .kpi-card {{
            background-color: var(--secondary-background-color, {T['bg2']}) !important;
            border-radius: 14px;
            padding: 18px 22px;
            box-shadow: {T['shadow']};
            border: 1px solid var(--card-border);
            border-left: 5px solid var(--accent-color);
            margin-bottom: 12px;
        }}

        .kpi-sky {{ border-left-color: #3b82f6 !important; }}
        .kpi-gpkt {{ border-left-color: #f97316 !important; }}
        .kpi-total {{ border-left-color: #6366f1 !important; }}
        .kpi-active {{ border-left-color: #10b981 !important; }}
        .kpi-logins {{ border-left-color: #8b5cf6 !important; }}

        .kpi-title {{
            font-size: 0.75rem !important;
            font-weight: 700 !important;
            opacity: 0.7;
            text-transform: uppercase;
            letter-spacing: 0.06em;
            margin-bottom: 6px;
            color: var(--text-color) !important;
        }}
        .kpi-value {{
            font-size: 1.65rem !important;
            font-weight: 800 !important;
            color: var(--text-color) !important;
            line-height: 1.2;
        }}
        .kpi-subtext {{
            font-size: 0.75rem !important;
            opacity: 0.7;
            margin-top: 6px;
            color: var(--text-color) !important;
        }}

        .chart-card-title {{
            font-size: 0.95rem !important;
            font-weight: 700 !important;
            color: var(--text-color) !important;
            margin-bottom: 12px;
        }}
    </style>
""",
    unsafe_allow_html=True,
)


# ==========================================
# 6. HELPER FUNCTIONS & UTILITIES
# ==========================================
def get_file_mtime(filepath):
  try:
    return os.path.getmtime(filepath)
  except Exception:
    return 0


def render_empty_state(message="Chart Data Unavailable"):
  st.markdown(
      f"""
        <div style="display: flex; flex-direction: column; align-items: center; justify-content: center; height: 320px; border: 1px dashed {T['border']}; border-radius: 12px; opacity: 0.8; text-align: center; padding: 20px; background-color: {T['bg2']};">
            <div style="font-size: 1.8rem; margin-bottom: 8px;">📊</div>
            <div style="font-weight: 600; font-size: 0.95rem; color: {T['text']};">{message}</div>
            <div style="font-size: 0.75rem; opacity: 0.6; margin-top: 4px; color: {T['text']};">No corresponding data series found in active logs.</div>
        </div>
        """,
      unsafe_allow_html=True,
  )


@st.cache_data
def convert_df_to_csv(df):
  return df.to_csv(index=False).encode("utf-8")


def get_display_columns_for_page(df, page_key):
  if df is None or df.empty:
    return []
  user_role = st.session_state.get("role", "viewer")
  if user_role == "admin":
    return df.columns.tolist()
  else:
    allowed = st.session_state.get("page_viewer_cols", {}).get(
        page_key, df.columns.tolist()
    )
    cols = [c for c in allowed if c in df.columns]
    return cols if cols else df.columns.tolist()


def apply_chart_style(fig):
  theme = T
  fig.update_layout(
      template=theme["plotly_template"],
      margin=dict(l=20, r=15, t=25, b=20),
      font=dict(family="Inter, sans-serif", size=10, color=theme["text"]),
      legend=dict(
          orientation="h",
          yanchor="bottom",
          y=1.02,
          xanchor="left",
          x=0,
          title_text="",
          font=dict(color=theme["text"]),
      ),
      paper_bgcolor="rgba(0,0,0,0)",
      plot_bgcolor="rgba(0,0,0,0)",
      hovermode="x unified",
      hoverlabel=dict(
          bgcolor=theme["bg2"],
          font_color=theme["text"],
          font_size=12,
          font_family="Inter, sans-serif",
          bordercolor=theme["border"],
      ),
  )
  fig.update_xaxes(
      showgrid=True,
      gridcolor=theme["grid"],
      title_text="",
      color=theme["text"],
      tickfont=dict(color=theme["text"]),
      title_font=dict(color=theme["text"]),
      linecolor=theme["text"],
      zerolinecolor=theme["grid"],
  )
  fig.update_yaxes(
      showgrid=True,
      gridcolor=theme["grid"],
      title_text="",
      color=theme["text"],
      tickfont=dict(color=theme["text"]),
      title_font=dict(color=theme["text"]),
      linecolor=theme["text"],
      zerolinecolor=theme["grid"],
  )
  try:
    fig.update_traces(textfont_color=theme["text"])
  except Exception:
    pass
  return fig


def render_kpi_card(container, title, value, card_type="kpi-card", subtext=""):
  sub_html = f'<div class="kpi-subtext">{subtext}</div>' if subtext else ""
  container.markdown(
      f"""
        <div class="kpi-card {card_type}">
            <div class="kpi-title">{title}</div>
            <div class="kpi-value">{value}</div>
            {sub_html}
        </div>
        """,
      unsafe_allow_html=True,
  )


def extract_latest_numeric(df, keywords):
  if df is None or df.empty:
    return 0
  for kw in keywords:
    for col in df.columns:
      if kw.lower() in str(col).lower():
        valid_series = pd.to_numeric(df[col], errors="coerce").dropna()
        if not valid_series.empty:
          return float(valid_series.iloc[-1])
  return 0


def get_clean_breakdown_cols(df):
  if df is None or df.empty:
    return []

  exclude_kw = [
      "month",
      "date",
      "total",
      "unnamed",
      "platform",
      "product",
      "client",
      "login",
      "mobi",
      "web",
      "trade",
  ]

  clean_cols = []
  for c in df.columns:
    c_str = str(c).strip().lower()
    if any(kw in c_str for kw in exclude_kw):
      continue
    if pd.to_numeric(df[c], errors="coerce").notna().any():
      clean_cols.append(c)

  return clean_cols


# ==========================================
# 7. SIDEBAR NAVIGATION & USER INFO
# ==========================================
with st.sidebar:
  st.divider()
  st.markdown(
      f"👤 **User:** **{st.session_state.get('user', 'admin')}**"
      f" <span style='opacity: 0.7; font-size:"
      f" 0.9em;'>({st.session_state.get('role', 'admin')})</span>",
      unsafe_allow_html=True,
  )
  if st.button("🚪 Log Out", use_container_width=True):
    st.session_state.authenticated = False
    st.session_state.role = None
    st.rerun()

  st.divider()
  st.markdown("### Navigation Menu")

  available_tabs = [
      "📊 Chart Dashboard",
      "👥 Clients & Logins",
      "📅 Daily Trend",
      "🗓️ Monthly Trend",
      "📦 Product Breakdown",
      "🧩 Segment Breakdown",
      "🏢 Company Comparison",
  ]

  if st.session_state.get("role") == "admin":
    available_tabs.append("⚙️ Admin Settings")

  selected_tab = st.radio(
      "Navigation", available_tabs, label_visibility="collapsed"
  )

  if st.button("🔄 Refresh Data", use_container_width=True):
    st.session_state.force_refresh = True
    st.rerun()

  st.divider()
  st.caption("⚙️ **System Status:** Online")
  st.caption("📁 **Excel Connection:** Active")


# ==========================================
# 8. MASTER DATA CACHING PIPELINE
# ==========================================
CACHE_SCHEMA_VERSION = 2
REQUIRED_BUNDLE_KEYS = [
    "dash_raw",
    "daily_hist",
    "daily_prod_hist",
    "daily_seg_hist",
    "monthly_hist",
    "monthly_prod",
    "monthly_seg",
    "monthly_login",
    "daily_snap",
    "monthly_snap",
    "mh_df",
    "ms_df",
    "latest_prod_date",
    "daily_kpis",
    "monthly_kpis",
    "kpis",
]


def get_master_data(daily_file_path, monthly_file_path, force_refresh=False):
  daily_mtime = get_file_mtime(daily_file_path)
  monthly_mtime = get_file_mtime(monthly_file_path)

  if not force_refresh and os.path.exists(CACHE_FILE):
    try:
      with open(CACHE_FILE, "rb") as f:
        saved_data = pickle.load(f)
      cached_bundle = saved_data.get("bundle", {})
      is_current_schema = (
          saved_data.get("schema_version") == CACHE_SCHEMA_VERSION
      )
      has_all_keys = all(k in cached_bundle for k in REQUIRED_BUNDLE_KEYS)
      if (
          is_current_schema
          and has_all_keys
          and saved_data.get("daily_mtime") == daily_mtime
          and saved_data.get("monthly_mtime") == monthly_mtime
      ):
        return cached_bundle
    except Exception:
      pass

  with st.spinner("⚡ Extracting and Processing Excel logs..."):
    try:
      raw_data = load_all(daily_file_path, monthly_file_path)
    except Exception as e:
      st.error(f"Error loading Excel files: {e}")
      raw_data = {}

    dash_raw = raw_data.get("dashboard_raw", pd.DataFrame())
    daily_hist = raw_data.get("daily_history", pd.DataFrame())
    daily_prod_hist = raw_data.get("daily_product_history", pd.DataFrame())
    daily_seg_hist = raw_data.get("daily_segment_history", pd.DataFrame())
    monthly_hist = raw_data.get("monthly_history", pd.DataFrame())
    monthly_prod = raw_data.get("monthly_product_history", pd.DataFrame())
    monthly_seg = raw_data.get("monthly_segment_history", pd.DataFrame())
    monthly_login = raw_data.get("monthly_login_history", pd.DataFrame())
    daily_snap = raw_data.get("daily_snapshot", {})
    monthly_snap = raw_data.get("monthly_snapshot", {})

    def format_month_labels(df):
      if df.empty or "Month" not in df.columns:
        return df
      d = df.copy()
      if pd.api.types.is_datetime64_any_dtype(d["Month"]):
        d["MonthLabel"] = d["Month"].dt.strftime("%b-%Y")
      else:
        d["MonthLabel"] = d["Month"].astype(str)
      return d

    mh_df = format_month_labels(monthly_hist)
    ms_df = format_month_labels(monthly_seg)
    mp_df = format_month_labels(monthly_prod)
    ml_df = format_month_labels(monthly_login)

    latest_prod_date = None
    if not daily_prod_hist.empty and "Date" in daily_prod_hist.columns:
      valid_dates = daily_prod_hist["Date"].dropna()
      if not valid_dates.empty:
        latest_prod_date = valid_dates.max()

    d_orders = daily_snap.get("total_orders", 0)
    d_sky_trade = daily_snap.get("sky_totals", {}).get("Trade", 0)
    d_gpkt_trade = daily_snap.get("gpkt_totals", {}).get("Trade", 0)
    d_sky_clients = daily_snap.get("sky_clients", 0)
    d_gpkt_clients = daily_snap.get("gpkt_clients", 0)
    d_sky_logins = daily_snap.get("sky_logins", 0)
    d_gpkt_logins = daily_snap.get("gpkt_logins", 0)

    daily_kpis = {
        "orders": d_orders,
        "sky_trade": d_sky_trade,
        "gpkt_trade": d_gpkt_trade,
        "clients": d_sky_clients + d_gpkt_clients,
        "sky_clients": d_sky_clients,
        "gpkt_clients": d_gpkt_clients,
        "logins": d_sky_logins + d_gpkt_logins,
        "sky_logins": d_sky_logins,
        "gpkt_logins": d_gpkt_logins,
    }

    m_orders = monthly_snap.get("total_orders", 0) or extract_latest_numeric(
        mh_df, ["total_orders", "total orders", "orders"]
    )
    m_sky_trade = monthly_snap.get("sky_totals", {}).get(
        "Trade", 0
    ) or extract_latest_numeric(mh_df, ["sky_trade", "sky trade"])
    m_gpkt_trade = monthly_snap.get("gpkt_totals", {}).get(
        "Trade", 0
    ) or extract_latest_numeric(
        mh_df, ["gpkt_trade", "platform_b_trade", "gpkt trade"]
    )

    m_sky_clients = monthly_snap.get("sky_clients") or extract_latest_numeric(
        mh_df, ["sky_client", "sky_clients"]
    )
    m_gpkt_clients = monthly_snap.get("gpkt_clients") or extract_latest_numeric(
        mh_df, ["gpkt_client", "platform_b_client"]
    )
    m_total_clients = m_sky_clients + m_gpkt_clients

    m_mob_logins = extract_latest_numeric(
        ml_df, ["total_mob"]
    ) or extract_latest_numeric(mh_df, ["mob", "mobi", "mob_login"])
    m_web_logins = extract_latest_numeric(
        ml_df, ["total_web"]
    ) or extract_latest_numeric(mh_df, ["web", "web_login"])
    m_sky_logins = monthly_snap.get("sky_logins", 0) or extract_latest_numeric(
        mh_df, ["sky_login", "sky_logins", "sky logins"]
    )
    m_gpkt_logins = monthly_snap.get("gpkt_logins", 0) or extract_latest_numeric(
        mh_df, ["gpkt_login", "gpkt_logins", "gpkt logins"]
    )
    m_total_logins = (
        (m_sky_logins + m_gpkt_logins)
        if (m_sky_logins + m_gpkt_logins) > 0
        else (m_mob_logins + m_web_logins)
    )

    monthly_kpis = {
        "orders": m_orders,
        "sky_trade": m_sky_trade,
        "gpkt_trade": m_gpkt_trade,
        "clients": m_total_clients,
        "sky_clients": m_sky_clients,
        "gpkt_clients": m_gpkt_clients,
        "logins": m_total_logins,
        "sky_logins": m_sky_logins or m_mob_logins,
        "gpkt_logins": m_gpkt_logins or m_web_logins,
    }

    active_kpis = (
        daily_kpis.copy() if daily_kpis["orders"] > 0 else monthly_kpis.copy()
    )

    if active_kpis["clients"] == 0 and monthly_kpis["clients"] > 0:
      active_kpis["clients"] = monthly_kpis["clients"]
      active_kpis["sky_clients"] = monthly_kpis["sky_clients"]
      active_kpis["gpkt_clients"] = monthly_kpis["gpkt_clients"]

    if active_kpis["logins"] == 0 and monthly_kpis["logins"] > 0:
      active_kpis["logins"] = monthly_kpis["logins"]
      active_kpis["sky_logins"] = monthly_kpis["sky_logins"]
      active_kpis["gpkt_logins"] = monthly_kpis["gpkt_logins"]

    bundle = {
        "dash_raw": dash_raw,
        "daily_hist": daily_hist,
        "daily_prod_hist": daily_prod_hist,
        "daily_seg_hist": daily_seg_hist,
        "monthly_hist": monthly_hist,
        "monthly_prod": mp_df,
        "monthly_seg": ms_df,
        "monthly_login": ml_df,
        "daily_snap": daily_snap,
        "monthly_snap": monthly_snap,
        "mh_df": mh_df,
        "ms_df": ms_df,
        "latest_prod_date": latest_prod_date,
        "daily_kpis": daily_kpis,
        "monthly_kpis": monthly_kpis,
        "kpis": active_kpis,
    }

    try:
      with open(CACHE_FILE, "wb") as f:
        pickle.dump(
            {
                "schema_version": CACHE_SCHEMA_VERSION,
                "daily_mtime": daily_mtime,
                "monthly_mtime": monthly_mtime,
                "bundle": bundle,
            },
            f,
        )
    except Exception:
      pass

    return bundle


if "force_refresh" not in st.session_state:
  st.session_state.force_refresh = False

data_bundle = get_master_data(
    st.session_state.daily_log_path,
    st.session_state.monthly_log_path,
    force_refresh=st.session_state.force_refresh,
)
st.session_state.force_refresh = False

# Unpack Data
daily_hist = data_bundle["daily_hist"]
daily_prod_hist = data_bundle["daily_prod_hist"]
daily_seg_hist = data_bundle["daily_seg_hist"]
monthly_prod = data_bundle["monthly_prod"]
monthly_login = data_bundle["monthly_login"]
daily_snap = data_bundle["daily_snap"]
monthly_snap = data_bundle["monthly_snap"]
mh_df = data_bundle["mh_df"]
ms_df = data_bundle["ms_df"]
latest_prod_date = data_bundle["latest_prod_date"]
kpis = data_bundle["kpis"]
daily_kpis = data_bundle["daily_kpis"]
monthly_kpis = data_bundle["monthly_kpis"]

# Ensure default column lists if not set in JSON
if "daily_trend" not in st.session_state.page_viewer_cols and not daily_hist.empty:
  st.session_state.page_viewer_cols["daily_trend"] = daily_hist.columns.tolist()
if "monthly_trend" not in st.session_state.page_viewer_cols and not mh_df.empty:
  st.session_state.page_viewer_cols["monthly_trend"] = mh_df.columns.tolist()
if "prod_breakdown" not in st.session_state.page_viewer_cols and not monthly_prod.empty:
  st.session_state.page_viewer_cols["prod_breakdown"] = (
      monthly_prod.columns.tolist()
  )
if "seg_breakdown" not in st.session_state.page_viewer_cols and not ms_df.empty:
  st.session_state.page_viewer_cols["seg_breakdown"] = ms_df.columns.tolist()

# ==========================================
# 9. HEADER & EXECUTIVE SUMMARY KPI BAR
# ==========================================
period_str = daily_snap.get("period_label") or (
    latest_prod_date.strftime("%d-%m-%Y")
    if latest_prod_date is not None
    else "N/A"
)
month_period_str = monthly_snap.get("period_label") or "Aug-2026"

if os.path.exists(LOGO_PATH):
  st.image(LOGO_PATH, width=220)

st.title("Analytics")
st.markdown(
    f"Detailed overview of your financial situation &nbsp;|&nbsp; 📅 **Daily:**"
    f" `{period_str}` &nbsp;|&nbsp; 🗓️ **Monthly:** `{month_period_str}`"
)
st.write("")

# Executive KPI Bar
k1, k2, k3, k4, k5 = st.columns(5)
render_kpi_card(
    k1,
    "Total Orders",
    f"{int(kpis['orders']):,}",
    "kpi-total",
    "Combined Platforms",
)
render_kpi_card(
    k2, "SKY Volume", f"{int(kpis['sky_trade']):,}", "kpi-sky", "SKY Portal"
)
render_kpi_card(
    k3,
    "Platform B Volume",
    f"{int(kpis['gpkt_trade']):,}",
    "kpi-gpkt",
    "Platform B App",
)
render_kpi_card(
    k4,
    "Active Clients",
    f"{int(kpis['clients']):,}",
    "kpi-active",
    "Active Traders",
)
render_kpi_card(
    k5,
    "Total Logins",
    f"{int(kpis['logins']):,}",
    "kpi-logins",
    "User Sessions",
)

st.divider()

# ==========================================
# TAB 1: 📊 CHART DASHBOARD
# ==========================================
if selected_tab == "📊 Chart Dashboard":
  st.subheader("📊 Monthly Excel Dashboard")
  st.caption(
      "Replicating the exact layout and charts from the Monthly Log Excel"
      " Dashboard Sheet"
  )
  st.write("")

  # ROW 1
  r1_c1, r1_c2, r1_c3 = st.columns(3)

  with r1_c1:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Monthly Total Orders Trend</div>",
          unsafe_allow_html=True,
      )
      if not mh_df.empty and "Total_Orders" in mh_df.columns:
        fig1 = px.line(
            mh_df,
            x="MonthLabel",
            y="Total_Orders",
            text="Total_Orders",
            markers=True,
        )
        fig1.update_traces(
            textposition="top center",
            line_color=SEMANTIC_COLORS["Total_Orders"],
            marker_size=7,
        )
        st.plotly_chart(
            apply_chart_style(fig1), use_container_width=True, theme=None
        )
      else:
        render_empty_state("Monthly Total Orders Trend Unavailable")

  with r1_c2:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>SKY vs GPKT Monthly Trade</div>",
          unsafe_allow_html=True,
      )
      if (
          not mh_df.empty
          and "SKY_Trade" in mh_df.columns
          and "GPKT_Trade" in mh_df.columns
      ):
        fig2 = go.Figure()
        fig2.add_trace(
            go.Bar(
                x=mh_df["MonthLabel"],
                y=mh_df["SKY_Trade"],
                name="SKY_Trade",
                marker_color=SEMANTIC_COLORS["SKY"],
                text=mh_df["SKY_Trade"],
                textposition="outside",
            )
        )
        fig2.add_trace(
            go.Bar(
                x=mh_df["MonthLabel"],
                y=mh_df["GPKT_Trade"],
                name="GPKT_Trade",
                marker_color=SEMANTIC_COLORS["GPKT"],
                text=mh_df["GPKT_Trade"],
                textposition="outside",
            )
        )
        fig2.update_layout(barmode="group")
        st.plotly_chart(
            apply_chart_style(fig2), use_container_width=True, theme=None
        )
      else:
        render_empty_state("SKY vs GPKT Monthly Trade Unavailable")

  with r1_c3:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Segment-Wise Order Chart</div>",
          unsafe_allow_html=True,
      )
      if not ms_df.empty:
        clean_seg_cols = get_clean_breakdown_cols(ms_df)
        melted_seg = ms_df.melt(
            id_vars="MonthLabel",
            value_vars=clean_seg_cols,
            var_name="Segment",
            value_name="Orders",
        )
        fig3 = px.bar(
            melted_seg,
            x="MonthLabel",
            y="Orders",
            color="Segment",
            barmode="group",
            text="Orders",
        )
        fig3.update_traces(textposition="outside")
        st.plotly_chart(
            apply_chart_style(fig3), use_container_width=True, theme=None
        )
      else:
        render_empty_state("Segment-Wise Order Data Unavailable")

  # ROW 2
  r2_c1, r2_c2, r2_c3 = st.columns(3)

  with r2_c1:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>SKY MOBI vs WEB Order Chart</div>",
          unsafe_allow_html=True,
      )
      if not monthly_prod.empty and {
          "Platform",
          "Product",
          "Trade",
          "MonthLabel",
      }.issubset(monthly_prod.columns):
        sky_channel_data = monthly_prod[
            (monthly_prod["Platform"].astype(str).str.upper() == "SKY")
            & (
                monthly_prod["Product"]
                .astype(str)
                .str.upper()
                .isin(["MOBI", "WEB"])
            )
        ]
        if not sky_channel_data.empty:
          fig4 = px.bar(
              sky_channel_data,
              x="Product",
              y="Trade",
              color="MonthLabel",
              barmode="group",
              text="Trade",
          )
          fig4.update_traces(textposition="outside")
          st.plotly_chart(
              apply_chart_style(fig4), use_container_width=True, theme=None
          )
        else:
          render_empty_state("SKY MOBI vs WEB Data Unavailable")
      else:
        render_empty_state("SKY MOBI vs WEB Data Unavailable")

  with r2_c2:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Month-wise Total Logins</div>",
          unsafe_allow_html=True,
      )
      if not monthly_login.empty and {
          "MonthLabel",
          "Total_MOB",
          "Total_WEB",
      }.issubset(monthly_login.columns):
        logins_data = monthly_login.melt(
            id_vars="MonthLabel",
            value_vars=["Total_MOB", "Total_WEB"],
            var_name="Type",
            value_name="Logins",
        )
        logins_data["Type"] = logins_data["Type"].replace(
            {"Total_MOB": "MOB", "Total_WEB": "WEB"}
        )
        fig5 = px.bar(
            logins_data,
            x="MonthLabel",
            y="Logins",
            color="Type",
            barmode="group",
            text="Logins",
            color_discrete_map={
                "MOB": SEMANTIC_COLORS["MOB"],
                "WEB": SEMANTIC_COLORS["WEB"],
            },
        )
        fig5.update_traces(textposition="outside")
        st.plotly_chart(
            apply_chart_style(fig5), use_container_width=True, theme=None
        )
      else:
        render_empty_state("Month-wise Total Logins Unavailable")

  with r2_c3:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Monthly Client Growth</div>",
          unsafe_allow_html=True,
      )
      if not mh_df.empty and {
          "SKY_Clients",
          "GPKT_Clients",
          "MonthLabel",
      }.issubset(mh_df.columns):
        client_data = mh_df.melt(
            id_vars="MonthLabel",
            value_vars=["SKY_Clients", "GPKT_Clients"],
            var_name="Client_Type",
            value_name="Clients",
        )
        fig6 = px.bar(
            client_data,
            y="Client_Type",
            x="Clients",
            color="MonthLabel",
            orientation="h",
            barmode="group",
            text="Clients",
        )
        fig6.update_traces(textposition="outside")
        st.plotly_chart(
            apply_chart_style(fig6), use_container_width=True, theme=None
        )
      else:
        render_empty_state("Monthly Client Growth Data Unavailable")

  # ROW 3
  r3_c1, r3_c2, r3_c3 = st.columns(3)

  with r3_c1:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>SKY Segment-Wise Order Chart</div>",
          unsafe_allow_html=True,
      )
      sky_seg_cols = (
          [
              c
              for c in ["SKY_NSE", "SKY_MCX", "SKY_BSE", "SKY_NCOM"]
              if c in mh_df.columns
          ]
          if not mh_df.empty
          else []
      )
      if sky_seg_cols:
        melted_sky = mh_df.melt(
            id_vars="MonthLabel",
            value_vars=sky_seg_cols,
            var_name="Segment",
            value_name="Orders",
        )
        fig7 = px.bar(
            melted_sky,
            x="MonthLabel",
            y="Orders",
            color="Segment",
            barmode="group",
            text="Orders",
        )
        fig7.update_traces(textposition="outside")
        st.plotly_chart(
            apply_chart_style(fig7), use_container_width=True, theme=None
        )
      else:
        render_empty_state("SKY Segment-Wise Data Unavailable")

  with r3_c2:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Platform B Segment-Wise Order"
          " Chart</div>",
          unsafe_allow_html=True,
      )
      gpkt_seg_cols = (
          [
              c
              for c in ["GPKT_NSE", "GPKT_MCX", "GPKT_BSE", "GPKT_NCOM"]
              if c in mh_df.columns
          ]
          if not mh_df.empty
          else []
      )
      if gpkt_seg_cols:
        melted_gpkt = mh_df.melt(
            id_vars="MonthLabel",
            value_vars=gpkt_seg_cols,
            var_name="Segment",
            value_name="Orders",
        )
        fig8 = px.bar(
            melted_gpkt,
            x="MonthLabel",
            y="Orders",
            color="Segment",
            barmode="group",
            text="Orders",
        )
        fig8.update_traces(textposition="outside")
        st.plotly_chart(
            apply_chart_style(fig8), use_container_width=True, theme=None
        )
      else:
        render_empty_state("Platform B Segment-Wise Data Unavailable")

  with r3_c3:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Platform B MOBI vs WEB Order Chart</div>",
          unsafe_allow_html=True,
      )
      if not monthly_prod.empty and {
          "Platform",
          "Product",
          "Trade",
          "MonthLabel",
      }.issubset(monthly_prod.columns):
        gpkt_channel_data = monthly_prod[
            (
                monthly_prod["Platform"]
                .astype(str)
                .str.upper()
                .isin(["GPKT", "Platform B"])
            )
            & (
                monthly_prod["Product"]
                .astype(str)
                .str.upper()
                .isin(["MOBI", "WEB"])
            )
        ]
        if not gpkt_channel_data.empty:
          fig9 = px.bar(
              gpkt_channel_data,
              x="Product",
              y="Trade",
              color="MonthLabel",
              barmode="group",
              text="Trade",
          )
          fig9.update_traces(textposition="outside")
          st.plotly_chart(
              apply_chart_style(fig9), use_container_width=True, theme=None
          )
        else:
          render_empty_state("Platform B MOBI vs WEB Data Unavailable")
      else:
        render_empty_state("Platform B MOBI vs WEB Data Unavailable")

  # ROW 4
  r4_c1, r4_c2 = st.columns(2)


  def build_dynamic_login_fig(
      df_login, platform_prefix, default_colors, fallback_data
  ):
    fig = go.Figure()
    has_data = False
    if not df_login.empty and "MonthLabel" in df_login.columns:
      mob_col = next(
          (
              c
              for c in df_login.columns
              if platform_prefix.lower() in c.lower() and "mob" in c.lower()
          ),
          None,
      )
      web_col = next(
          (
              c
              for c in df_login.columns
              if platform_prefix.lower() in c.lower() and "web" in c.lower()
          ),
          None,
      )

      if mob_col and web_col:
        months = df_login["MonthLabel"].unique()
        for idx, m in enumerate(months):
          m_row = df_login[df_login["MonthLabel"] == m]
          mob_val = (
              pd.to_numeric(m_row[mob_col], errors="coerce").fillna(0).sum()
          )
          web_val = (
              pd.to_numeric(m_row[web_col], errors="coerce").fillna(0).sum()
          )
          fig.add_trace(
              go.Bar(
                  name=str(m),
                  x=["MOB", "WEB"],
                  y=[mob_val, web_val],
                  marker_color=default_colors[idx % len(default_colors)],
                  text=[int(mob_val), int(web_val)],
                  textposition="outside",
              )
          )
        has_data = True

    if not has_data:
      for item in fallback_data:
        fig.add_trace(
            go.Bar(
                name=item["name"],
                x=["MOB", "WEB"],
                y=item["y"],
                marker_color=item["color"],
                text=item["y"],
                textposition="outside",
            )
        )
    fig.update_layout(barmode="group")
    return fig


  with r4_c1:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Platform B Month-wise Total"
          " Logins</div>",
          unsafe_allow_html=True,
      )
      gpkt_fallback = [
          {"name": "June", "y": [55093, 5569], "color": "#8b5cf6"},
          {"name": "July", "y": [58795, 5699], "color": "#f97316"},
          {"name": "August", "y": [55074, 5505], "color": "#64748b"},
      ]
      fig_gpkt_login = build_dynamic_login_fig(
          monthly_login,
          "GPKT",
          ["#8b5cf6", "#f97316", "#64748b"],
          gpkt_fallback,
      )
      st.plotly_chart(
          apply_chart_style(fig_gpkt_login),
          use_container_width=True,
          theme=None,
      )

  with r4_c2:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>SKY Month-wise Total Logins</div>",
          unsafe_allow_html=True,
      )
      sky_fallback = [
          {"name": "June", "y": [1759, 122], "color": "#3b82f6"},
          {"name": "July", "y": [1684, 119], "color": "#10b981"},
          {"name": "August", "y": [1327, 84], "color": "#64748b"},
      ]
      fig_sky_login = build_dynamic_login_fig(
          monthly_login,
          "SKY",
          ["#3b82f6", "#10b981", "#64748b"],
          sky_fallback,
      )
      st.plotly_chart(
          apply_chart_style(fig_sky_login), use_container_width=True, theme=None
      )

# ==========================================
# TAB 2: 👥 CLIENTS & LOGINS
# ==========================================
elif selected_tab == "👥 Clients & Logins":
  st.subheader("👥 Active Clients & Platform Logins Breakdown")

  view_mode = st.radio(
      "Select View Dataset",
      ["📅 Daily Data", "🗓️ Monthly Data", "📊 Custom Range"],
      horizontal=True,
      key="cl_mode",
  )
  st.write("")

  if view_mode == "📅 Daily Data":
    if not daily_prod_hist.empty and "Date" in daily_prod_hist.columns:
      df_daily_sorted = daily_prod_hist.sort_values("Date").copy()
      avail_dates_obj = sorted(
          df_daily_sorted["Date"].dropna().dt.date.unique().tolist()
      )

      if avail_dates_obj:
        min_d, max_d = avail_dates_obj[0], avail_dates_obj[-1]
        picked_date = st.date_input(
            "📅 Select Log Date",
            value=max_d,
            min_value=min_d,
            max_value=max_d,
            key="sel_daily_date",
        )

        if picked_date in avail_dates_obj:
          selected_date_obj = picked_date
        else:
          earlier = [d for d in avail_dates_obj if d <= picked_date]
          later = [d for d in avail_dates_obj if d >= picked_date]
          selected_date_obj = earlier[-1] if earlier else later[0]
          st.caption(
              f"No log entry for {picked_date.strftime('%d-%m-%Y')} — showing"
              " nearest available date:"
              f" {selected_date_obj.strftime('%d-%m-%Y')}"
          )

        selected_date_str = selected_date_obj.strftime("%d-%m-%Y")
        df_p_date = df_daily_sorted[
            df_daily_sorted["Date"].dt.date == selected_date_obj
        ]
      else:
        selected_date_str = "N/A"
        df_p_date = pd.DataFrame()

      sky_d = (
          df_p_date[df_p_date["Platform"] == "SKY"]
          if "Platform" in df_p_date.columns
          else pd.DataFrame()
      )
      gpkt_d = (
          df_p_date[df_p_date["Platform"] == "GPKT"]
          if "Platform" in df_p_date.columns
          else pd.DataFrame()
      )

      c_col = (
          "Client"
          if "Client" in df_p_date.columns
          else ("Clients" if "Clients" in df_p_date.columns else None)
      )
      l_col = (
          "Login"
          if "Login" in df_p_date.columns
          else ("Logins" if "Logins" in df_p_date.columns else None)
      )

      sky_c = (
          int(pd.to_numeric(sky_d[c_col], errors="coerce").fillna(0).sum())
          if c_col and not sky_d.empty
          else daily_kpis.get("sky_clients", 0)
      )
      sky_l = (
          int(pd.to_numeric(sky_d[l_col], errors="coerce").fillna(0).sum())
          if l_col and not sky_d.empty
          else daily_kpis.get("sky_logins", 0)
      )
      gpkt_c = (
          int(pd.to_numeric(gpkt_d[c_col], errors="coerce").fillna(0).sum())
          if c_col and not gpkt_d.empty
          else daily_kpis.get("gpkt_clients", 0)
      )
      gpkt_l = (
          int(pd.to_numeric(gpkt_d[l_col], errors="coerce").fillna(0).sum())
          if l_col and not gpkt_d.empty
          else daily_kpis.get("gpkt_logins", 0)
      )

      c_left, c_right = st.columns(2)
      with c_left:
        render_kpi_card(
            st,
            f"SKY Active Clients ({selected_date_str})",
            f"{sky_c:,}",
            "kpi-sky",
        )
        render_kpi_card(
            st, f"SKY Logins ({selected_date_str})", f"{sky_l:,}", "kpi-logins"
        )
      with c_right:
        render_kpi_card(
            st,
            f"Platform B Active Clients ({selected_date_str})",
            f"{gpkt_c:,}",
            "kpi-gpkt",
        )
        render_kpi_card(
            st,
            f"Platform B Logins ({selected_date_str})",
            f"{gpkt_l:,}",
            "kpi-logins",
        )

      st.divider()
      with st.container(border=True):
        st.markdown(
            "<div class='chart-card-title'>Daily Logins & Client Activity"
            " Trend</div>",
            unsafe_allow_html=True,
        )
        d_trend = df_daily_sorted.copy()
        d_trend["DateStr"] = d_trend["Date"].dt.strftime("%d-%m")

        if l_col and "Platform" in d_trend.columns:
          d_trend[l_col] = (
              pd.to_numeric(d_trend[l_col], errors="coerce").fillna(0)
          )
          grouped_trend = (
              d_trend.groupby(["Date", "DateStr", "Platform"], as_index=False)[
                  l_col
              ]
              .sum()
              .sort_values("Date")
          )

          fig_l_trend = px.bar(
              grouped_trend,
              x="DateStr",
              y=l_col,
              color="Platform",
              barmode="group",
              color_discrete_map=SEMANTIC_COLORS,
              text_auto=".2s",
          )
          fig_l_trend.update_traces(textposition="outside", cliponaxis=False)
          fig_l_trend.update_layout(
              legend=dict(
                  orientation="h",
                  yanchor="bottom",
                  y=1.02,
                  xanchor="right",
                  x=1,
              )
          )
          st.plotly_chart(
              apply_chart_style(fig_l_trend),
              use_container_width=True,
              theme=None,
          )
        else:
          render_empty_state("Daily Login Trend Data Unavailable")
    else:
      c_left, c_right = st.columns(2)
      with c_left:
        render_kpi_card(
            st,
            "SKY Active Clients (Daily)",
            f"{int(daily_kpis.get('sky_clients', 0)):,}",
            "kpi-sky",
        )
        render_kpi_card(
            st,
            "SKY Logins (Daily)",
            f"{int(daily_kpis.get('sky_logins', 0)):,}",
            "kpi-logins",
        )
      with c_right:
        render_kpi_card(
            st,
            "Platform B Active Clients (Daily)",
            f"{int(daily_kpis.get('gpkt_clients', 0)):,}",
            "kpi-gpkt",
        )
        render_kpi_card(
            st,
            "Platform B Logins (Daily)",
            f"{int(daily_kpis.get('gpkt_logins', 0)):,}",
            "kpi-logins",
        )

  elif view_mode == "🗓️ Monthly Data":
    if not mh_df.empty and "MonthLabel" in mh_df.columns:
      avail_months = mh_df["MonthLabel"].dropna().unique().tolist()
      selected_month_str = st.selectbox(
          "🗓️ Select Month",
          options=avail_months,
          index=len(avail_months) - 1,
          key="sel_monthly_date",
      )
      mh_selected = mh_df[mh_df["MonthLabel"] == selected_month_str]

      if not mh_selected.empty:
        sky_c_m = (
            int(
                pd.to_numeric(mh_selected["SKY_Clients"], errors="coerce")
                .fillna(0)
                .iloc[0]
            )
            if "SKY_Clients" in mh_selected.columns
            else int(monthly_kpis.get("sky_clients", 0))
        )
        gpkt_c_m = (
            int(
                pd.to_numeric(mh_selected["GPKT_Clients"], errors="coerce")
                .fillna(0)
                .iloc[0]
            )
            if "GPKT_Clients" in mh_selected.columns
            else int(monthly_kpis.get("gpkt_clients", 0))
        )

        sky_l_col = next(
            (
                c
                for c in mh_selected.columns
                if "sky" in c.lower() and "login" in c.lower()
            ),
            None,
        )
        sky_m_logins = (
            int(
                pd.to_numeric(mh_selected[sky_l_col], errors="coerce")
                .fillna(0)
                .iloc[0]
            )
            if sky_l_col
            else int(monthly_kpis.get("sky_logins", 0))
        )

        gpkt_l_col = next(
            (
                c
                for c in mh_selected.columns
                if any(p in c.lower() for p in ["gpkt", "platform_b"])
                and "login" in c.lower()
            ),
            None,
        )
        gpkt_m_logins = (
            int(
                pd.to_numeric(mh_selected[gpkt_l_col], errors="coerce")
                .fillna(0)
                .iloc[0]
            )
            if gpkt_l_col
            else int(monthly_kpis.get("gpkt_logins", 0))
        )
      else:
        sky_c_m = int(monthly_kpis.get("sky_clients", 0))
        gpkt_c_m = int(monthly_kpis.get("gpkt_clients", 0))
        sky_m_logins = int(monthly_kpis.get("sky_logins", 0))
        gpkt_m_logins = int(monthly_kpis.get("gpkt_logins", 0))
    else:
      selected_month_str = "Monthly"
      sky_c_m = int(monthly_kpis.get("sky_clients", 0))
      gpkt_c_m = int(monthly_kpis.get("gpkt_clients", 0))
      sky_m_logins = int(monthly_kpis.get("sky_logins", 0))
      gpkt_m_logins = int(monthly_kpis.get("gpkt_logins", 0))

    c_left, c_right = st.columns(2)
    with c_left:
      render_kpi_card(
          st,
          f"SKY Active Clients ({selected_month_str})",
          f"{sky_c_m:,}",
          "kpi-sky",
      )
      render_kpi_card(
          st,
          f"SKY Monthly Logins ({selected_month_str})",
          f"{sky_m_logins:,}",
          "kpi-logins",
      )
    with c_right:
      render_kpi_card(
          st,
          f"Platform B Active Clients ({selected_month_str})",
          f"{gpkt_c_m:,}",
          "kpi-gpkt",
      )
      render_kpi_card(
          st,
          f"Platform B Monthly Logins ({selected_month_str})",
          f"{gpkt_m_logins:,}",
          "kpi-logins",
      )

    st.divider()
    if not mh_df.empty:
      with st.container(border=True):
        st.markdown(
            "<div class='chart-card-title'>Monthly Client Growth Trend</div>",
            unsafe_allow_html=True,
        )
        fig_m_clients = go.Figure()

        if "SKY_Clients" in mh_df.columns:
          fig_m_clients.add_trace(
              go.Bar(
                  x=mh_df["MonthLabel"],
                  y=mh_df["SKY_Clients"],
                  name="SKY Clients",
                  marker_color=SEMANTIC_COLORS.get("SKY", "#0088FE"),
                  text=mh_df["SKY_Clients"],
                  texttemplate="%{y:.2s}",
                  textposition="outside",
              )
          )
        if "GPKT_Clients" in mh_df.columns:
          fig_m_clients.add_trace(
              go.Bar(
                  x=mh_df["MonthLabel"],
                  y=mh_df["GPKT_Clients"],
                  name="Platform B Clients",
                  marker_color=SEMANTIC_COLORS.get("GPKT", "#FF8042"),
                  text=mh_df["GPKT_Clients"],
                  texttemplate="%{y:.2s}",
                  textposition="outside",
              )
          )

        fig_m_clients.update_layout(
            barmode="group",
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="right",
                x=1,
            ),
        )
        st.plotly_chart(
            apply_chart_style(fig_m_clients),
            use_container_width=True,
            theme=None,
        )

  else:  # Custom Range View
    st.markdown("##### 📊 Select Custom Daily Range Filter")
    if not daily_prod_hist.empty and "Date" in daily_prod_hist.columns:
      df_sorted = daily_prod_hist.sort_values("Date").copy()
      avail_d = sorted(df_sorted["Date"].dropna().dt.date.unique().tolist())
      if avail_d:
        min_d, max_d = avail_d[0], avail_d[-1]
        c_range = st.date_input(
            "Custom Date Range",
            value=(min_d, max_d),
            min_value=min_d,
            max_value=max_d,
            key="cl_custom_range",
        )
        if isinstance(c_range, tuple) and len(c_range) == 2:
          s_date, e_date = c_range
        elif isinstance(c_range, tuple) and len(c_range) == 1:
          s_date = e_date = c_range[0]
        else:
          s_date = e_date = c_range

        filtered_cust = df_sorted[
            (df_sorted["Date"].dt.date >= s_date)
            & (df_sorted["Date"].dt.date <= e_date)
        ]
        range_label = f"{s_date.strftime('%d-%m-%Y')} to {e_date.strftime('%d-%m-%Y')}"
      else:
        filtered_cust = pd.DataFrame()
        range_label = "N/A"

      sky_cust = (
          filtered_cust[filtered_cust["Platform"] == "SKY"]
          if "Platform" in filtered_cust.columns
          else pd.DataFrame()
      )
      gpkt_cust = (
          filtered_cust[filtered_cust["Platform"] == "GPKT"]
          if "Platform" in filtered_cust.columns
          else pd.DataFrame()
      )

      c_col = (
          "Client"
          if "Client" in filtered_cust.columns
          else ("Clients" if "Clients" in filtered_cust.columns else None)
      )
      l_col = (
          "Login"
          if "Login" in filtered_cust.columns
          else ("Logins" if "Logins" in filtered_cust.columns else None)
      )

      sky_cc = (
          int(pd.to_numeric(sky_cust[c_col], errors="coerce").fillna(0).sum())
          if c_col and not sky_cust.empty
          else 0
      )
      sky_cl = (
          int(pd.to_numeric(sky_cust[l_col], errors="coerce").fillna(0).sum())
          if l_col and not sky_cust.empty
          else 0
      )
      gpkt_cc = (
          int(pd.to_numeric(gpkt_cust[c_col], errors="coerce").fillna(0).sum())
          if c_col and not gpkt_cust.empty
          else 0
      )
      gpkt_cl = (
          int(pd.to_numeric(gpkt_cust[l_col], errors="coerce").fillna(0).sum())
          if l_col and not gpkt_cust.empty
          else 0
      )

      c_left, c_right = st.columns(2)
      with c_left:
        render_kpi_card(
            st,
            f"SKY Active Clients ({range_label})",
            f"{sky_cc:,}",
            "kpi-sky",
        )
        render_kpi_card(
            st, f"SKY Logins ({range_label})", f"{sky_cl:,}", "kpi-logins"
        )
      with c_right:
        render_kpi_card(
            st,
            f"Platform B Active Clients ({range_label})",
            f"{gpkt_cc:,}",
            "kpi-gpkt",
        )
        render_kpi_card(
            st, f"Platform B Logins ({range_label})", f"{gpkt_cl:,}", "kpi-logins"
        )

      st.divider()
      with st.container(border=True):
        st.markdown(
            "<div class='chart-card-title'>Custom Range Logins & Client Activity"
            " Trend</div>",
            unsafe_allow_html=True,
        )
        if not filtered_cust.empty and l_col and "Platform" in filtered_cust.columns:
          filtered_cust["DateStr"] = filtered_cust["Date"].dt.strftime("%d-%m")
          filtered_cust[l_col] = pd.to_numeric(
              filtered_cust[l_col], errors="coerce"
          ).fillna(0)
          grouped_cust = (
              filtered_cust.groupby(
                  ["Date", "DateStr", "Platform"], as_index=False
              )[l_col]
              .sum()
              .sort_values("Date")
          )

          fig_cust = px.bar(
              grouped_cust,
              x="DateStr",
              y=l_col,
              color="Platform",
              barmode="group",
              color_discrete_map=SEMANTIC_COLORS,
              text_auto=".2s",
          )
          fig_cust.update_traces(textposition="outside")
          st.plotly_chart(
              apply_chart_style(fig_cust),
              use_container_width=True,
              theme=None,
          )
        else:
          render_empty_state("No data available for selected custom range")

# ==========================================
# TAB 3: 📅 DAILY TREND
# ==========================================
elif selected_tab == "📅 Daily Trend":
  st.subheader("📅 Daily Performance & Log History")

  if not daily_hist.empty:
    col_f1, col_f2 = st.columns([1, 3])
    with col_f1:
      st.markdown("##### Summary Metrics")
      st.metric("Total Recorded Days", f"{len(daily_hist)}")
      if "Total_Orders" in daily_hist.columns:
        st.metric(
            "Average Daily Orders", f"{int(daily_hist['Total_Orders'].mean()):,}"
        )
        st.metric(
            "Peak Single-Day Orders", f"{int(daily_hist['Total_Orders'].max()):,}"
        )

    with col_f2:
      with st.container(border=True):
        st.markdown(
            "<div class='chart-card-title'>Daily Trade Orders Overview</div>",
            unsafe_allow_html=True,
        )
        if (
            "Date" in daily_hist.columns
            and "Total_Orders" in daily_hist.columns
        ):
          fig_d_line = px.line(
              daily_hist, x="Date", y="Total_Orders", markers=True
          )
          fig_d_line.update_traces(line_color=SEMANTIC_COLORS["Total_Orders"])
          st.plotly_chart(
              apply_chart_style(fig_d_line),
              use_container_width=True,
              theme=None,
          )

    st.divider()
    st.markdown("### 📋 Daily Detailed Data Table")

    display_cols = get_display_columns_for_page(daily_hist, "daily_trend")
    export_df = daily_hist[display_cols].copy()
    if "Date" in export_df.columns:
      export_df["Date"] = pd.to_datetime(
          export_df["Date"], errors="coerce"
      ).dt.strftime("%d-%m-%Y")

    csv_data = convert_df_to_csv(export_df)
    st.download_button(
        label="📥 Download Daily Data as CSV",
        data=csv_data,
        file_name="tradebook_daily_export.csv",
        mime="text/csv",
    )

    st.dataframe(export_df, use_container_width=True, hide_index=True)
  else:
    render_empty_state("Daily History Records Unavailable")

# ==========================================
# TAB 4: 🗓️ MONTHLY TREND
# ==========================================
elif selected_tab == "🗓️ Monthly Trend":
  st.subheader("🗓️ Monthly Performance & Historical Trends")

  if not mh_df.empty:
    m_c1, m_c2 = st.columns([1, 2])
    with m_c1:
      st.markdown("##### Historical Monthly Summary")
      summary_cols = [
          c
          for c in ["MonthLabel", "SKY_Trade", "GPKT_Trade", "Total_Orders"]
          if c in mh_df.columns
      ]
      st.dataframe(
          mh_df[summary_cols] if summary_cols else mh_df,
          use_container_width=True,
          hide_index=True,
      )

    with m_c2:
      with st.container(border=True):
        st.markdown(
            "<div class='chart-card-title'>Monthly Trade Volume"
            " Progression</div>",
            unsafe_allow_html=True,
        )
        if "Total_Orders" in mh_df.columns:
          fig_m_bar = px.bar(
              mh_df, x="MonthLabel", y="Total_Orders", text_auto=True
          )
          fig_m_bar.update_traces(marker_color=SEMANTIC_COLORS["Total_Orders"])
          st.plotly_chart(
              apply_chart_style(fig_m_bar),
              use_container_width=True,
              theme=None,
          )

    st.divider()
    st.markdown("### 📋 Full Monthly Master Log Data")
    monthly_display_cols = get_display_columns_for_page(
        mh_df, "monthly_trend"
    )
    monthly_export_df = mh_df[monthly_display_cols].copy()
    if "Month" in monthly_export_df.columns:
      monthly_export_df["Month"] = pd.to_datetime(
          monthly_export_df["Month"], errors="coerce"
      ).dt.strftime("%b-%Y")

    monthly_csv = convert_df_to_csv(monthly_export_df)
    st.download_button(
        label="📥 Download Monthly Data as CSV",
        data=monthly_csv,
        file_name="tradebook_monthly_export.csv",
        mime="text/csv",
    )

    st.dataframe(monthly_export_df, use_container_width=True, hide_index=True)
  else:
    render_empty_state("Monthly History Records Unavailable")

# ==========================================
# TAB 5: 📦 PRODUCT BREAKDOWN
# ==========================================
elif selected_tab == "📦 Product Breakdown":
  st.subheader("📦 Product Breakdown Analysis")
  prod_view = st.radio(
      "Select View Dataset",
      ["🗓️ Monthly Data", "📅 Daily Data", "📊 Custom Range"],
      horizontal=True,
      key="prod_view_mode",
  )
  st.write("")

  if prod_view == "🗓️ Monthly Data":
    if not monthly_prod.empty:
      st.markdown("### 📊 Monthly Product Growth & Trajectory")
      with st.container(border=True):
        df_p = monthly_prod.copy()
        month_col = (
            "MonthLabel" if "MonthLabel" in df_p.columns else df_p.columns[0]
        )

        if "Product" in df_p.columns:
          if "Trade" in df_p.columns:
            df_p["Total_Volume"] = pd.to_numeric(
                df_p["Trade"], errors="coerce"
            ).fillna(0)
          else:
            num_cols = [
                c
                for c in df_p.select_dtypes(include=[np.number]).columns
                if c not in [month_col, "Month"]
            ]
            df_p["Total_Volume"] = df_p[num_cols].sum(axis=1)

          if "Month" in df_p.columns:
            df_p["Month"] = pd.to_datetime(df_p["Month"], errors="coerce")
            df_p = df_p.sort_values("Month")
            ordered_months = df_p["MonthLabel"].dropna().unique().tolist()
          else:
            ordered_months = None

          agg_prod = df_p.groupby([month_col, "Product"], as_index=False, sort=False)[
              "Total_Volume"
          ].sum()

          fig_prod = px.bar(
              agg_prod,
              x=month_col,
              y="Total_Volume",
              color="Product",
              barmode="group",
              text_auto=".2s",
              category_orders={month_col: ordered_months} if ordered_months else None,
          )
          fig_prod.update_traces(textposition="outside", cliponaxis=False)
          fig_prod.update_layout(
              legend=dict(
                  orientation="h",
                  yanchor="bottom",
                  y=1.02,
                  xanchor="right",
                  x=1,
              )
          )
          st.plotly_chart(
              apply_chart_style(fig_prod),
              use_container_width=True,
              theme=None,
          )
        else:
          render_empty_state("Product Column Unavailable")

      st.divider()
      st.markdown("### 📋 Monthly Product Log Table")
      prod_display_cols = get_display_columns_for_page(
          monthly_prod, "prod_breakdown"
      )
      prod_df_disp = monthly_prod[prod_display_cols].copy()
      if "Month" in prod_df_disp.columns:
        prod_df_disp["Month"] = pd.to_datetime(
            prod_df_disp["Month"], errors="coerce"
        ).dt.strftime("%b-%Y")

      st.dataframe(
          prod_df_disp,
          use_container_width=True,
          hide_index=True,
      )
    else:
      render_empty_state("Monthly Product Breakdown Unavailable")

  elif prod_view == "📅 Daily Data":
    if not daily_prod_hist.empty and "Date" in daily_prod_hist.columns:
      df_dp_all = daily_prod_hist.copy()
      avail_dates_obj = sorted(
          df_dp_all["Date"].dropna().dt.date.unique().tolist()
      )

      if avail_dates_obj:
        min_d, max_d = avail_dates_obj[0], avail_dates_obj[-1]
        picked_date = st.date_input(
            "📅 Select Log Date",
            value=max_d,
            min_value=min_d,
            max_value=max_d,
            key="prod_daily_date",
        )

        if picked_date in avail_dates_obj:
          selected_date_obj = picked_date
        else:
          earlier = [d for d in avail_dates_obj if d <= picked_date]
          later = [d for d in avail_dates_obj if d >= picked_date]
          selected_date_obj = earlier[-1] if earlier else later[0]
          st.caption(
              f"No log entry for {picked_date.strftime('%d-%m-%Y')} — showing"
              " nearest available date:"
              f" {selected_date_obj.strftime('%d-%m-%Y')}"
          )

        selected_date_label = selected_date_obj.strftime("%d-%m-%Y")
        df_dp = df_dp_all[
            df_dp_all["Date"].dt.date == selected_date_obj
        ].copy()
      else:
        selected_date_label = "N/A"
        df_dp = pd.DataFrame()

      st.markdown(f"### 📊 Product Growth — {selected_date_label}")
      with st.container(border=True):
        if not df_dp.empty and "Product" in df_dp.columns:
          if "Trade" in df_dp.columns:
            df_dp["Total_Volume"] = pd.to_numeric(
                df_dp["Trade"], errors="coerce"
            ).fillna(0)
          else:
            num_cols = [
                c for c in df_dp.select_dtypes(include=[np.number]).columns
            ]
            df_dp["Total_Volume"] = df_dp[num_cols].sum(axis=1)

          color_col = "Platform" if "Platform" in df_dp.columns else None
          agg_d_prod = df_dp.groupby(
              ["Product"] + ([color_col] if color_col else []), as_index=False
          )["Total_Volume"].sum()

          fig_d_prod = px.bar(
              agg_d_prod,
              x="Product",
              y="Total_Volume",
              color=color_col,
              color_discrete_map=SEMANTIC_COLORS if color_col else None,
              barmode="group",
              text_auto=".2s",
          )
          fig_d_prod.update_traces(textposition="outside", cliponaxis=False)
          fig_d_prod.update_layout(
              legend=dict(
                  orientation="h",
                  yanchor="bottom",
                  y=1.02,
                  xanchor="right",
                  x=1,
              )
          )
          st.plotly_chart(
              apply_chart_style(fig_d_prod),
              use_container_width=True,
              theme=None,
          )
        else:
          render_empty_state("Daily Product Data Unavailable")

      st.divider()
      st.markdown(f"### 📋 Product Log Table — {selected_date_label}")
      dp_display_cols = get_display_columns_for_page(df_dp, "prod_breakdown")
      dp_df_disp = df_dp[dp_display_cols].drop(
          columns=["Total_Volume"], errors="ignore"
      ).copy()
      if "Date" in dp_df_disp.columns:
        dp_df_disp["Date"] = pd.to_datetime(
            dp_df_disp["Date"], errors="coerce"
        ).dt.strftime("%d-%m-%Y")

      st.dataframe(
          dp_df_disp,
          use_container_width=True,
          hide_index=True,
      )
    else:
      render_empty_state("Daily Product Breakdown Sheet Unavailable")

  else:  # Custom Range
    st.markdown("##### 📊 Select Custom Product Date Range")
    if not daily_prod_hist.empty and "Date" in daily_prod_hist.columns:
      df_p_all = daily_prod_hist.sort_values("Date").copy()
      avail_d = sorted(df_p_all["Date"].dropna().dt.date.unique().tolist())
      if avail_d:
        min_d, max_d = avail_d[0], avail_d[-1]
        c_range = st.date_input(
            "Custom Date Range",
            value=(min_d, max_d),
            min_value=min_d,
            max_value=max_d,
            key="prod_cust_range",
        )
        if isinstance(c_range, tuple) and len(c_range) == 2:
          s_date, e_date = c_range
        elif isinstance(c_range, tuple) and len(c_range) == 1:
          s_date = e_date = c_range[0]
        else:
          s_date = e_date = c_range

        df_pcust = df_p_all[
            (df_p_all["Date"].dt.date >= s_date)
            & (df_p_all["Date"].dt.date <= e_date)
        ].copy()
        cust_label = f"{s_date.strftime('%d-%m-%Y')} to {e_date.strftime('%d-%m-%Y')}"
      else:
        df_pcust = pd.DataFrame()
        cust_label = "N/A"

      with st.container(border=True):
        if not df_pcust.empty and "Product" in df_pcust.columns:
          if "Trade" in df_pcust.columns:
            df_pcust["Total_Volume"] = pd.to_numeric(
                df_pcust["Trade"], errors="coerce"
            ).fillna(0)
          else:
            num_cols = [
                c for c in df_pcust.select_dtypes(include=[np.number]).columns
            ]
            df_pcust["Total_Volume"] = df_pcust[num_cols].sum(axis=1)

          color_col = "Platform" if "Platform" in df_pcust.columns else None
          agg_cust_prod = df_pcust.groupby(
              ["Product"] + ([color_col] if color_col else []), as_index=False
          )["Total_Volume"].sum()

          fig_cp = px.bar(
              agg_cust_prod,
              x="Product",
              y="Total_Volume",
              color=color_col,
              color_discrete_map=SEMANTIC_COLORS if color_col else None,
              barmode="group",
              text_auto=".2s",
          )
          fig_cp.update_traces(textposition="outside")
          st.plotly_chart(
              apply_chart_style(fig_cp), use_container_width=True, theme=None
          )
        else:
          render_empty_state("No product data for custom range")

      st.divider()
      st.markdown(f"### 📋 Product Log Table — {cust_label}")
      if not df_pcust.empty:
        p_disp = df_pcust.drop(columns=["Total_Volume"], errors="ignore").copy()
        if "Date" in p_disp.columns:
          p_disp["Date"] = pd.to_datetime(
              p_disp["Date"], errors="coerce"
          ).dt.strftime("%d-%m-%Y")
        st.dataframe(p_disp, use_container_width=True, hide_index=True)

# ==========================================
# TAB 6: 🧩 SEGMENT BREAKDOWN
# ==========================================
elif selected_tab == "🧩 Segment Breakdown":
  st.subheader("🧩 Segment Breakdown Performance")
  seg_view = st.radio(
      "Select View Dataset",
      ["🗓️ Monthly Data", "📅 Daily Data", "📊 Custom Range"],
      horizontal=True,
      key="seg_view_mode",
  )
  st.write("")

  if seg_view == "🗓️ Monthly Data":
    if not ms_df.empty:
      with st.container(border=True):
        st.markdown(
            "<div class='chart-card-title'>Monthly Segment Volume"
            " Comparison</div>",
            unsafe_allow_html=True,
        )
        id_col = (
            "MonthLabel" if "MonthLabel" in ms_df.columns else ms_df.columns[0]
        )
        clean_seg_cols = get_clean_breakdown_cols(ms_df)
        if clean_seg_cols:
          melted_seg = ms_df.melt(
              id_vars=id_col,
              value_vars=clean_seg_cols,
              var_name="Segment",
              value_name="Orders",
          )
          fig_seg_group = px.bar(
              melted_seg,
              x=id_col,
              y="Orders",
              color="Segment",
              barmode="group",
              text_auto=".2s",
          )
          fig_seg_group.update_traces(textposition="outside")
          st.plotly_chart(
              apply_chart_style(fig_seg_group),
              use_container_width=True,
              theme=None,
          )
        else:
          render_empty_state("Clean Segment Columns Unavailable")

      st.divider()
      st.markdown("### 📋 Monthly Segment Data Table")
      ms_display_cols = get_display_columns_for_page(ms_df, "seg_breakdown")
      ms_df_disp = ms_df[ms_display_cols].copy()
      if "Month" in ms_df_disp.columns:
        ms_df_disp["Month"] = pd.to_datetime(
            ms_df_disp["Month"], errors="coerce"
        ).dt.strftime("%b-%Y")

      st.dataframe(
          ms_df_disp, use_container_width=True, hide_index=True
      )
    else:
      render_empty_state("Monthly Segment Breakdown Unavailable")
  elif seg_view == "📅 Daily Data":
    if not daily_seg_hist.empty and "Date" in daily_seg_hist.columns:
      df_ds_all = daily_seg_hist.copy()
      avail_dates_obj_seg = sorted(
          df_ds_all["Date"].dropna().dt.date.unique().tolist()
      )

      if avail_dates_obj_seg:
        min_d, max_d = avail_dates_obj_seg[0], avail_dates_obj_seg[-1]
        picked_date = st.date_input(
            "📅 Select Log Date",
            value=max_d,
            min_value=min_d,
            max_value=max_d,
            key="seg_daily_date",
        )

        if picked_date in avail_dates_obj_seg:
          selected_seg_date_obj = picked_date
        else:
          earlier = [d for d in avail_dates_obj_seg if d <= picked_date]
          later = [d for d in avail_dates_obj_seg if d >= picked_date]
          selected_seg_date_obj = earlier[-1] if earlier else later[0]
          st.caption(
              f"No log entry for {picked_date.strftime('%d-%m-%Y')} — showing"
              " nearest available date:"
              f" {selected_seg_date_obj.strftime('%d-%m-%Y')}"
          )

        selected_seg_date_label = selected_seg_date_obj.strftime("%d-%m-%Y")
        df_ds = df_ds_all[
            df_ds_all["Date"].dt.date == selected_seg_date_obj
        ].copy()
      else:
        selected_seg_date_label = "N/A"
        df_ds = pd.DataFrame()

      with st.container(border=True):
        st.markdown(
            f"<div class='chart-card-title'>Segment Volume —"
            f" {selected_seg_date_label}</div>",
            unsafe_allow_html=True,
        )
        clean_seg_cols = get_clean_breakdown_cols(df_ds)
        if not df_ds.empty and clean_seg_cols:
          melted_d_seg = df_ds.melt(
              value_vars=clean_seg_cols,
              var_name="Segment",
              value_name="Orders",
          )
          fig_d_seg = px.bar(
              melted_d_seg,
              x="Segment",
              y="Orders",
              color="Segment",
              text_auto=".2s",
          )
          fig_d_seg.update_traces(textposition="outside")
          st.plotly_chart(
              apply_chart_style(fig_d_seg),
              use_container_width=True,
              theme=None,
          )
        else:
          render_empty_state("Segment Data Unavailable for Date")

      st.divider()
      st.markdown(f"### 📋 Segment Data Table — {selected_seg_date_label}")
      ds_display_cols = get_display_columns_for_page(df_ds, "seg_breakdown")
      ds_df_disp = df_ds[ds_display_cols].copy()
      if "Date" in ds_df_disp.columns:
        ds_df_disp["Date"] = pd.to_datetime(
            ds_df_disp["Date"], errors="coerce"
        ).dt.strftime("%d-%m-%Y")

      st.dataframe(
          ds_df_disp, use_container_width=True, hide_index=True
      )
    else:
      render_empty_state("Daily Segment Breakdown Unavailable")
  else:  # Custom Range
    st.markdown("##### 📊 Select Custom Segment Date Range")
    if not daily_seg_hist.empty and "Date" in daily_seg_hist.columns:
      df_s_all = daily_seg_hist.sort_values("Date").copy()
      avail_d = sorted(df_s_all["Date"].dropna().dt.date.unique().tolist())
      if avail_d:
        min_d, max_d = avail_d[0], avail_d[-1]
        c_range = st.date_input(
            "Custom Date Range",
            value=(min_d, max_d),
            min_value=min_d,
            max_value=max_d,
            key="seg_cust_range",
        )
        if isinstance(c_range, tuple) and len(c_range) == 2:
          s_date, e_date = c_range
        elif isinstance(c_range, tuple) and len(c_range) == 1:
          s_date = e_date = c_range[0]
        else:
          s_date = e_date = c_range

        df_scust = df_s_all[
            (df_s_all["Date"].dt.date >= s_date)
            & (df_s_all["Date"].dt.date <= e_date)
        ].copy()
        cust_s_label = f"{s_date.strftime('%d-%m-%Y')} to {e_date.strftime('%d-%m-%Y')}"
      else:
        df_scust = pd.DataFrame()
        cust_s_label = "N/A"

      with st.container(border=True):
        clean_seg_cols = get_clean_breakdown_cols(df_scust)
        if not df_scust.empty and clean_seg_cols:
          melted_cs = df_scust.melt(
              value_vars=clean_seg_cols,
              var_name="Segment",
              value_name="Orders",
          )
          agg_cs = melted_cs.groupby("Segment", as_index=False)["Orders"].sum()
          fig_cs = px.bar(
              agg_cs,
              x="Segment",
              y="Orders",
              color="Segment",
              text_auto=".2s",
          )
          fig_cs.update_traces(textposition="outside")
          st.plotly_chart(
              apply_chart_style(fig_cs), use_container_width=True, theme=None
          )
        else:
          render_empty_state("No segment data for custom range")

      st.divider()
      st.markdown(f"### 📋 Segment Data Table — {cust_s_label}")
      if not df_scust.empty:
        s_disp = df_scust.copy()
        if "Date" in s_disp.columns:
          s_disp["Date"] = pd.to_datetime(
              s_disp["Date"], errors="coerce"
          ).dt.strftime("%d-%m-%Y")
        st.dataframe(s_disp, use_container_width=True, hide_index=True)

# ==========================================
# TAB 7: 🏢 COMPANY COMPARISON
# ==========================================
elif selected_tab == "🏢 Company Comparison":
  st.subheader("🏢 Market & Platform Comparative Analysis")

  sky_v = kpis.get("sky_trade", 0)
  gpkt_v = kpis.get("gpkt_trade", 0)
  total_v = sky_v + gpkt_v if (sky_v + gpkt_v) > 0 else 1

  cmp_col1, cmp_col2 = st.columns(2)

  with cmp_col1:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Volume Market Share</div>",
          unsafe_allow_html=True,
      )
      fig_pie = px.pie(
          names=["SKY", "Platform B"],
          values=[sky_v, gpkt_v],
          color=["SKY", "Platform B"],
          color_discrete_map=SEMANTIC_COLORS,
          hole=0.4,
      )
      st.plotly_chart(
          apply_chart_style(fig_pie), use_container_width=True, theme=None
      )

  with cmp_col2:
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Platform Performance Metrics</div>",
          unsafe_allow_html=True,
      )
      st.write("")
      st.markdown(
          f"**SKY Share:** `{sky_v / total_v * 100:.2f}%` ({int(sky_v):,}"
          " orders)"
      )
      st.progress(sky_v / total_v)
      st.write("")
      st.markdown(
          f"**Platform B Share:** `{gpkt_v / total_v * 100:.2f}%`"
          f" ({int(gpkt_v):,} orders)"
      )
      st.progress(gpkt_v / total_v)

  st.divider()
  if (
      not mh_df.empty
      and "SKY_Trade" in mh_df.columns
      and "GPKT_Trade" in mh_df.columns
  ):
    with st.container(border=True):
      st.markdown(
          "<div class='chart-card-title'>Historical Company Volume"
          " Comparison</div>",
          unsafe_allow_html=True,
      )

      fig_cmp_hist = go.Figure()
      fig_cmp_hist.add_trace(
          go.Bar(
              x=mh_df["MonthLabel"],
              y=mh_df["SKY_Trade"],
              name="SKY",
              marker_color=SEMANTIC_COLORS.get("SKY", "#0088FE"),
              text=mh_df["SKY_Trade"],
              texttemplate="%{y:.2s}",
              textposition="outside",
          )
      )
      fig_cmp_hist.add_trace(
          go.Bar(
              x=mh_df["MonthLabel"],
              y=mh_df["GPKT_Trade"],
              name="Platform B",
              marker_color=SEMANTIC_COLORS.get("GPKT", "#FF8042"),
              text=mh_df["GPKT_Trade"],
              texttemplate="%{y:.2s}",
              textposition="outside",
          )
      )

      fig_cmp_hist.update_layout(
          barmode="group",
          legend=dict(
              orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1
          ),
      )
      st.plotly_chart(
          apply_chart_style(fig_cmp_hist),
          use_container_width=True,
          theme=None,
      )

# ==========================================
# TAB 8: ⚙️ ADMIN SETTINGS (Centralized)
# ==========================================
elif selected_tab == "⚙️ Admin Settings":
  st.subheader("⚙️ Centralized Admin Settings")
  st.caption(
      "Manage viewer column permissions for all dashboard pages from one"
      " centralized location."
  )
  st.write("")

  if st.session_state.get("role") != "admin":
    st.warning("⚠️ You must be logged in as an **admin** to access this page.")
  else:
    with st.container(border=True):
      with st.form("centralized_admin_form"):
        st.markdown("### 📋 Per-Page Viewer Column Permissions")
        st.info(
            "Select which columns are visible to 'viewer' users on each"
            " respective page."
        )

        all_daily_cols = (
            daily_hist.columns.tolist() if not daily_hist.empty else []
        )
        current_daily = st.session_state.page_viewer_cols.get(
            "daily_trend", all_daily_cols
        )
        new_daily = st.multiselect(
            "📅 **Daily Trend Page Columns:**",
            options=all_daily_cols,
            default=[c for c in current_daily if c in all_daily_cols],
        )

        st.divider()

        all_monthly_cols = mh_df.columns.tolist() if not mh_df.empty else []
        current_monthly = st.session_state.page_viewer_cols.get(
            "monthly_trend", all_monthly_cols
        )
        new_monthly = st.multiselect(
            "🗓️ **Monthly Trend Page Columns:**",
            options=all_monthly_cols,
            default=[c for c in current_monthly if c in all_monthly_cols],
        )

        st.divider()

        all_prod_cols = (
            monthly_prod.columns.tolist() if not monthly_prod.empty else []
        )
        current_prod = st.session_state.page_viewer_cols.get(
            "prod_breakdown", all_prod_cols
        )
        new_prod = st.multiselect(
            "📦 **Product Breakdown Page Columns:**",
            options=all_prod_cols,
            default=[c for c in current_prod if c in all_prod_cols],
        )

        st.divider()

        all_seg_cols = ms_df.columns.tolist() if not ms_df.empty else []
        current_seg = st.session_state.page_viewer_cols.get(
            "seg_breakdown", all_seg_cols
        )
        new_seg = st.multiselect(
            "🧩 **Segment Breakdown Page Columns:**",
            options=all_seg_cols,
            default=[c for c in current_seg if c in all_seg_cols],
        )

        st.write("")
        submitted = st.form_submit_button(
            "💾 Save All Column Permissions", use_container_width=True
        )

        if submitted:
          st.session_state.page_viewer_cols["daily_trend"] = new_daily
          st.session_state.page_viewer_cols["monthly_trend"] = new_monthly
          st.session_state.page_viewer_cols["prod_breakdown"] = new_prod
          st.session_state.page_viewer_cols["seg_breakdown"] = new_seg
          save_permissions_to_json(st.session_state.page_viewer_cols)
          st.success(
              "✅ All per-page column permissions saved successfully and written"
              " to JSON!"
          )
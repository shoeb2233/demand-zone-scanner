import streamlit as st
import requests
import time
import datetime
import gzip
import json
import html
import threading
import pandas as pd
import concurrent.futures
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.formatting.rule import CellIsRule

# --- PAGE CONFIG ---
st.set_page_config(
    page_title="Shoeb Institutional Terminal",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Theme State Management
if "theme" not in st.session_state:
    st.session_state.theme = "Dark"

def toggle_theme():
    if st.session_state.theme == "Dark":
        st.session_state.theme = "Light"
    else:
        st.session_state.theme = "Dark"

# Colors for UI
if st.session_state.theme == "Dark":
    bg_color = "#07090e"
    sidebar_bg = "#0b0f17"
    panel_bg = "#0f172a"
    text_color = "#f8fafc"
    border_col = "#1e293b"
    table_bg = "#0b0f19"
    table_header = "#131c31"
    row_hover = "#162032"
else:
    bg_color = "#f1f5f9"
    sidebar_bg = "#ffffff"
    panel_bg = "#ffffff"
    text_color = "#0f172a"
    border_col = "#cbd5e1"
    table_bg = "#ffffff"
    table_header = "#e2e8f0"
    row_hover = "#f8fafc"

# --- PRO WEBSITE UI STYLING ---
st.markdown(f"""
<style>
    :root {{
        --bg: {bg_color};
        --sidebar: {sidebar_bg};
        --panel: {panel_bg};
        --text: {text_color};
        --border: {border_col};
        --muted: #94a3b8;
        --accent: #38bdf8;
        --accent-2: #6366f1;
        --success: #34d399;
        --danger: #f87171;
    }}

    .stApp {{
        background:
            radial-gradient(circle at 78% 8%, rgba(56,189,248,.075), transparent 26%),
            radial-gradient(circle at 45% 90%, rgba(99,102,241,.055), transparent 30%),
            {bg_color};
        color: {text_color};
    }}

    [data-testid="stAppViewContainer"] > .main {{
        background: transparent;
    }}

    .main .block-container {{
        max-width: 1500px;
        padding-top: 2.4rem;
        padding-bottom: 3rem;
        padding-left: 2.4rem;
        padding-right: 2.4rem;
    }}

    #MainMenu,
    footer {{
        visibility: hidden;
    }}

    [data-testid="stHeader"] {{
        background: transparent;
        height: 0;
    }}

    [data-testid="stToolbar"] {{
        display: none;
    }}

    section[data-testid="stSidebar"] {{
        background:
            linear-gradient(180deg, rgba(15,23,42,.98) 0%, rgba(7,12,22,.99) 100%);
        border-right: 1px solid rgba(148,163,184,.12);
        box-shadow: 12px 0 35px rgba(0,0,0,.18);
    }}

    section[data-testid="stSidebar"] > div {{
        padding: 1.4rem 1rem 1.2rem;
    }}

    section[data-testid="stSidebar"] .block-container {{
        padding-top: 1rem;
    }}

    section[data-testid="stSidebar"] h3 {{
        color: #f8fafc !important;
        font-size: 1rem !important;
        font-weight: 800 !important;
        letter-spacing: .02em;
        margin-bottom: .5rem !important;
    }}

    section[data-testid="stSidebar"] hr {{
        border: 0;
        border-top: 1px solid rgba(148,163,184,.10);
        margin: 1.25rem 0;
    }}

    section[data-testid="stSidebar"] label {{
        color: #cbd5e1 !important;
        font-size: .82rem !important;
        font-weight: 600 !important;
    }}

    section[data-testid="stSidebar"] [data-baseweb="radio"] {{
        padding: .16rem 0;
    }}

    section[data-testid="stSidebar"] [data-baseweb="radio"] > div:first-child {{
        background: rgba(148,163,184,.10);
        border-color: rgba(148,163,184,.20);
    }}

    section[data-testid="stSidebar"] [data-baseweb="select"] > div {{
        background: rgba(15,23,42,.86);
        border: 1px solid rgba(148,163,184,.18);
        border-radius: 10px;
        min-height: 42px;
        box-shadow: inset 0 1px 0 rgba(255,255,255,.025);
    }}

    section[data-testid="stSidebar"] [data-baseweb="select"] > div:hover {{
        border-color: rgba(56,189,248,.55);
    }}

    section[data-testid="stSidebar"] [data-testid="stNumberInput"] input {{
        background: rgba(15,23,42,.86) !important;
        color: #f8fafc !important;
        border: 1px solid rgba(148,163,184,.18) !important;
        border-radius: 10px !important;
    }}

    section[data-testid="stSidebar"] [data-testid="stCheckbox"] {{
        margin-top: .15rem;
    }}

    section[data-testid="stSidebar"] .stButton > button {{
        width: 100%;
        min-height: 44px;
        border: 1px solid rgba(148,163,184,.18);
        border-radius: 11px;
        background: linear-gradient(135deg, rgba(30,41,59,.96), rgba(15,23,42,.96));
        color: #e2e8f0;
        font-weight: 700;
        letter-spacing: .01em;
        box-shadow: 0 8px 22px rgba(0,0,0,.18);
        transition: all .18s ease;
    }}

    section[data-testid="stSidebar"] .stButton > button:hover {{
        border-color: rgba(56,189,248,.55);
        color: #ffffff;
        transform: translateY(-1px);
        box-shadow: 0 10px 28px rgba(56,189,248,.12);
    }}

    section[data-testid="stSidebar"] button[kind="primary"] {{
        background: linear-gradient(135deg, #38bdf8 0%, #2563eb 100%) !important;
        border: 0 !important;
        color: white !important;
        min-height: 48px;
        font-size: .9rem;
        box-shadow: 0 10px 28px rgba(37,99,235,.28);
    }}

    section[data-testid="stSidebar"] button[kind="primary"]:hover {{
        background: linear-gradient(135deg, #60a5fa 0%, #4f46e5 100%) !important;
        transform: translateY(-1px);
        box-shadow: 0 14px 34px rgba(37,99,235,.35);
    }}

    .terminal-header {{
        position: relative;
        overflow: hidden;
        padding: 28px 32px;
        border-radius: 20px;
        background:
            linear-gradient(135deg, rgba(15,23,42,.97), rgba(15,23,42,.78)),
            radial-gradient(circle at 90% 0%, rgba(56,189,248,.16), transparent 34%);
        border: 1px solid rgba(56,189,248,.16);
        margin-bottom: 26px;
        box-shadow:
            0 18px 50px rgba(0,0,0,.24),
            inset 0 1px 0 rgba(255,255,255,.035);
    }}

    .terminal-header::before {{
        content: "";
        position: absolute;
        left: 0;
        top: 0;
        width: 5px;
        height: 100%;
        background: linear-gradient(180deg, #38bdf8, #6366f1);
        border-radius: 20px 0 0 20px;
    }}

    .terminal-header::after {{
        content: "";
        position: absolute;
        width: 260px;
        height: 260px;
        right: -120px;
        top: -160px;
        border-radius: 50%;
        background: rgba(56,189,248,.08);
        filter: blur(2px);
    }}

    .terminal-header h1 {{
        position: relative;
        z-index: 1;
        margin: 0 !important;
        font-size: 26px !important;
        font-weight: 850 !important;
        letter-spacing: -.02em;
        background: linear-gradient(90deg, #f8fafc, #7dd3fc);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }}

    .terminal-header p {{
        position: relative;
        z-index: 1;
        color: #94a3b8 !important;
        font-size: 13px !important;
        margin-top: 8px !important;
        letter-spacing: .015em;
    }}

    .premium-card {{
        position: relative;
        overflow: hidden;
        background:
            linear-gradient(145deg, rgba(15,23,42,.98), rgba(15,23,42,.78));
        border: 1px solid rgba(148,163,184,.13);
        padding: 20px 18px;
        min-height: 102px;
        border-radius: 16px;
        text-align: center;
        box-shadow:
            0 12px 32px rgba(0,0,0,.18),
            inset 0 1px 0 rgba(255,255,255,.025);
        margin-bottom: 15px;
        transition: transform .18s ease, border-color .18s ease;
    }}

    .premium-card:hover {{
        transform: translateY(-2px);
        border-color: rgba(56,189,248,.24);
    }}

    .premium-card::after {{
        content: "";
        position: absolute;
        left: 15%;
        right: 15%;
        bottom: -35px;
        height: 65px;
        background: rgba(56,189,248,.08);
        filter: blur(28px);
        border-radius: 50%;
    }}

    [data-testid="stAlert"] {{
        border-radius: 12px !important;
        border: 1px solid rgba(56,189,248,.16) !important;
        background: rgba(15,23,42,.72) !important;
    }}

    [data-testid="stDownloadButton"] > button {{
        border-radius: 11px !important;
        min-height: 44px !important;
        font-weight: 700 !important;
        border: 1px solid rgba(56,189,248,.22) !important;
        background: rgba(15,23,42,.86) !important;
        color: #e2e8f0 !important;
        transition: all .18s ease;
    }}

    [data-testid="stDownloadButton"] > button:hover {{
        border-color: rgba(56,189,248,.55) !important;
        color: #7dd3fc !important;
        transform: translateY(-1px);
    }}

    [data-testid="stProgress"] > div {{
        background: rgba(148,163,184,.10) !important;
        border-radius: 99px;
    }}

    [data-testid="stProgress"] > div > div {{
        background: linear-gradient(90deg, #38bdf8, #6366f1) !important;
        border-radius: 99px;
    }}

    .shoeb-table-wrapper {{
        box-shadow:
            0 18px 45px rgba(0,0,0,.24),
            inset 0 1px 0 rgba(255,255,255,.025) !important;
        border-color: rgba(148,163,184,.14) !important;
    }}

    @media (max-width: 900px) {{
        .main .block-container {{
            padding-left: 1rem;
            padding-right: 1rem;
        }}

        .terminal-header {{
            padding: 22px;
        }}

        .terminal-header h1 {{
            font-size: 21px !important;
        }}
    }}
</style>
""", unsafe_allow_html=True)

# --- PERMANENT HARDCODED TOKEN ---
GLOBAL_TOKEN = "eyJ0eXAiOiJKV1QiLCJrZXlfaWQiOiJza192MS4wIiwiYWxnIjoiSFMyNTYifQ.eyJzdWIiOiJIVTU0OTgiLCJqdGkiOiI2YTc5OGU2ZTBmZDM2ODI2MDg5NTJiNmQiLCJpc011bHRpQ2xpZW50IjpmYWxzZSwiaXNQbHVzUGxhbiI6dHJ1ZSwiaXNFeHRlbmRlZCI6dHJ1ZSwiaWF0IjoxNzg2MzUxMjE0LCJpc3MiOiJ1ZGFwaS1nYXRld2F5LXNlcnZpY2UiLCJleHAiOjE4MTc5MzUyMDB9.yXDWPFJwNAyTlQGzf_olWHdxxwG6q4blw1j0037WjQs"

# Thread-local persistent HTTP session for fast connection pooling without SSL overhead
_thread_local = threading.local()

def get_http_session():
    if not hasattr(_thread_local, "session"):
        session = requests.Session()
        session.headers.update({
            'Accept': 'application/json',
            'Authorization': f'Bearer {GLOBAL_TOKEN}'
        })
        _thread_local.session = session
    return _thread_local.session

def safe_api_get(url, timeout=12, retries=4):
    session = get_http_session()
    for attempt in range(retries + 1):
        try:
            time.sleep(0.05)
            response = session.get(url, timeout=timeout)
            if response.status_code == 200:
                return response.json()
            elif response.status_code == 429:
                # Rate limit protection: exponential backoff so NO stock is missed
                time.sleep(0.8 * (2 ** attempt))
            elif response.status_code == 401:
                break
            elif response.status_code >= 500:
                time.sleep(0.5 * (attempt + 1))
            else:
                break
        except Exception:
            if attempt < retries:
                time.sleep(0.4 * (attempt + 1))
    return None

@st.cache_data(ttl=86400)
def get_upstox_nse_master():
    upstox_url = "https://assets.upstox.com/market-quote/instruments/exchange/NSE.json.gz"
    try:
        response = requests.get(upstox_url, timeout=30)
        response.raise_for_status()
        return json.loads(gzip.decompress(response.content).decode("utf-8"))
    except Exception:
        return []

@st.cache_data(ttl=86400)
def get_nifty_500_instruments():
    nifty500_urls = [
        "https://nsearchives.nseindia.com/content/indices/ind_nifty500list.csv",
        "https://www.niftyindices.com/IndexConstituent/ind_nifty500list.csv",
    ]

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/151.0.0.0 Safari/537.36"
        ),
        "Accept": "text/csv,application/csv,text/plain,*/*",
        "Referer": "https://www.nseindia.com/",
    }

    nifty500_rows = None

    for csv_url in nifty500_urls:
        try:
            response = requests.get(csv_url, headers=headers, timeout=20)
            response.raise_for_status()
            reader = pd.read_csv(BytesIO(response.content))

            if reader.empty:
                continue

            reader.columns = [
                str(col).strip().lower().replace(" ", "_")
                for col in reader.columns
            ]

            symbol_key = next(
                (col for col in reader.columns if col in ("symbol", "symbols")),
                None
            )

            isin_key = next(
                (
                    col
                    for col in reader.columns
                    if col in ("isin_code", "isin", "isin_code_")
                ),
                None
            )

            if symbol_key:
                nifty500_rows = []
                for _, row in reader.iterrows():
                    symbol = str(row.get(symbol_key, "") or "").strip().upper()
                    isin = str(row.get(isin_key, "") or "").strip().upper() if isin_key else ""
                    if symbol:
                        nifty500_rows.append({"symbol": symbol, "isin": isin})
                if nifty500_rows:
                    break
        except Exception:
            pass

    if not nifty500_rows:
        nifty500_rows = [{"symbol": "RELIANCE", "isin": "INE002A01018"}, {"symbol": "TCS", "isin": "INE467B01029"}]

    unique_constituents = []
    seen_isins = set()
    seen_symbols = set()

    for item in nifty500_rows:
        isin = item["isin"]
        symbol = item["symbol"]

        if isin and isin not in seen_isins:
            unique_constituents.append(item)
            seen_isins.add(isin)
        elif not isin and symbol and symbol not in seen_symbols:
            unique_constituents.append(item)
            seen_symbols.add(symbol)

    instruments = get_upstox_nse_master()

    isin_to_key = {}
    symbol_to_key = {}

    for inst in instruments:
        if (
            inst.get("segment") == "NSE_EQ"
            and inst.get("instrument_type") in {"EQ", "BE", "BZ", "SM", "ST"}
            and inst.get("instrument_key")
        ):
            instrument_key = inst.get("instrument_key")
            isin = str(inst.get("isin") or "").strip().upper()
            trading_symbol = str(
                inst.get("trading_symbol")
                or inst.get("symbol")
                or ""
            ).strip().upper()

            if isin and isin not in isin_to_key:
                isin_to_key[isin] = instrument_key
            if trading_symbol and trading_symbol not in symbol_to_key:
                symbol_to_key[trading_symbol] = instrument_key

    mapped_instruments = []

    for constituent in unique_constituents:
        symbol = constituent["symbol"]
        isin = constituent["isin"]
        instrument_key = None

        if isin:
            instrument_key = isin_to_key.get(isin)
        if not instrument_key:
            instrument_key = symbol_to_key.get(symbol)
        if not instrument_key and isin.startswith("INE"):
            instrument_key = f"NSE_EQ|{isin}"

        if instrument_key:
            mapped_instruments.append((symbol, instrument_key))

    seen_keys = set()
    final_instruments = []

    for symbol, instrument_key in mapped_instruments:
        if instrument_key not in seen_keys:
            final_instruments.append((symbol, instrument_key))
            seen_keys.add(instrument_key)

    return final_instruments if final_instruments else [("RELIANCE", "NSE_EQ|INE002A01018"), ("TCS", "NSE_EQ|INE467B01029")]


@st.cache_data(ttl=86400)
def get_all_nse_sectors_and_thematic():
    exclude_broad = {
        "NIFTY 50", "NIFTY NEXT 50", "NIFTY 100", "NIFTY 200", "NIFTY 500",
        "NIFTY MIDCAP 50", "NIFTY MIDCAP 100", "NIFTY MIDCAP 150",
        "NIFTY SMLCAP 50", "NIFTY SMLCAP 100", "NIFTY SMLCAP 250",
        "NIFTY MIDSML 400", "NIFTY LARGEMID250", "NIFTY TOTAL MKT",
        "NIFTY MICROCAP250", "INDIA VIX", "NIFTY50 TR 2X LEV", "NIFTY50 TR 1X INV",
        "NIFTY50 PR 2X LEV", "NIFTY50 PR 1X INV", "NIFTY50 DIV POINT"
    }

    instruments = get_upstox_nse_master()
    sector_list = []
    seen_keys = set()

    for inst in instruments:
        if inst.get("segment") == "NSE_INDEX" and inst.get("instrument_key"):
            raw_name = str(inst.get("name") or inst.get("trading_symbol") or "").strip()
            upper_name = raw_name.upper()
            key = inst.get("instrument_key")
            if upper_name.startswith("NIFTY") and upper_name not in exclude_broad and "VIX" not in upper_name and "ARB" not in upper_name and "GS " not in upper_name:
                if key not in seen_keys:
                    sector_list.append((upper_name, key))
                    seen_keys.add(key)

    fallback_sectors = [
        ("NIFTY BANK", "NSE_INDEX|Nifty Bank"),
        ("NIFTY IT", "NSE_INDEX|Nifty IT"),
        ("NIFTY AUTO", "NSE_INDEX|Nifty Auto"),
        ("NIFTY PHARMA", "NSE_INDEX|Nifty Pharma"),
        ("NIFTY METAL", "NSE_INDEX|Nifty Metal"),
        ("NIFTY ENERGY", "NSE_INDEX|Nifty Energy"),
        ("NIFTY FMCG", "NSE_INDEX|Nifty FMCG"),
        ("NIFTY REALTY", "NSE_INDEX|Nifty Realty"),
        ("NIFTY PSU BANK", "NSE_INDEX|Nifty PSU Bank"),
        ("NIFTY PVT BANK", "NSE_INDEX|Nifty Pvt Bank"),
        ("NIFTY MEDIA", "NSE_INDEX|Nifty Media"),
        ("NIFTY FIN SERVICE", "NSE_INDEX|Nifty Fin Service"),
        ("NIFTY HEALTHCARE", "NSE_INDEX|Nifty Healthcare"),
        ("NIFTY CONSR DURBL", "NSE_INDEX|Nifty Consr Durbl"),
        ("NIFTY OIL AND GAS", "NSE_INDEX|Nifty Oil And Gas"),
        ("NIFTY INFRA", "NSE_INDEX|Nifty Infra"),
        ("NIFTY COMMODITIES", "NSE_INDEX|Nifty Commodities"),
        ("NIFTY CPSE", "NSE_INDEX|Nifty CPSE"),
        ("NIFTY MNC", "NSE_INDEX|Nifty MNC"),
        ("NIFTY CONSUMPTION", "NSE_INDEX|Nifty Consumption"),
        ("NIFTY PSE", "NSE_INDEX|Nifty PSE"),
        ("NIFTY SERV SECTOR", "NSE_INDEX|Nifty Serv Sector"),
        ("NIFTY INDIA DEFENCE", "NSE_INDEX|Nifty India Defence"),
        ("NIFTY INDIA MFG", "NSE_INDEX|Nifty India Manufacturing"),
    ]

    if not sector_list:
        return sorted(fallback_sectors, key=lambda x: x[0])

    existing_names = {item[0] for item in sector_list}
    for fname, fkey in fallback_sectors:
        if fname not in existing_names and fkey not in seen_keys:
            sector_list.append((fname, fkey))
            seen_keys.add(fkey)

    return sorted(sector_list, key=lambda x: x[0])


def fetch_monthly_base_df(instrument_key):
    today_date = datetime.date.today()
    all_raw_candles = []
    chunk_end = today_date
    earliest_limit = datetime.date(2000, 1, 1)

    while chunk_end > earliest_limit:
        chunk_start = max(earliest_limit, chunk_end - datetime.timedelta(days=3600))
        url = f"https://api.upstox.com/v2/historical-candle/{instrument_key}/month/{chunk_end.isoformat()}/{chunk_start.isoformat()}"
        data = safe_api_get(url, timeout=12, retries=3)
        candles = data.get('data', {}).get('candles', []) if (data and data.get('data')) else []
        if not candles:
            break
        all_raw_candles.extend(candles)
        chunk_end = chunk_start - datetime.timedelta(days=1)

    if not all_raw_candles:
        return None

    df = pd.DataFrame(all_raw_candles, columns=['timestamp', 'open', 'high', 'low', 'close', 'volume', 'oi'])
    ts_parsed = pd.to_datetime(df['timestamp'], errors='coerce')
    df = df[ts_parsed.notna()].copy()
    ts_parsed = ts_parsed[ts_parsed.notna()]
    if df.empty:
        return None
    if ts_parsed.dt.tz is None:
        ts_ist = ts_parsed.dt.tz_localize('Asia/Kolkata')
    else:
        ts_ist = ts_parsed.dt.tz_convert('Asia/Kolkata')

    df['dt'] = ts_ist.dt.tz_localize(None)
    df['ym'] = df['dt'].dt.to_period('M')
    df = df.sort_values('dt').drop_duplicates(subset=['ym'], keep='last')
    return df


def build_candles_from_monthly_df(df, interval, include_timestamp=False):
    if df is None or df.empty:
        return []

    if interval == "month":
        if include_timestamp:
            return [
                [str(row['timestamp']), float(row['open']), float(row['high']), float(row['low']), float(row['close']), float(row['volume'])]
                for _, row in df.iterrows()
            ]
        return df[['open', 'high', 'low', 'close', 'volume']].astype(float).values.tolist()

    req_months = int(interval.replace("month", ""))
    work_df = df.copy()
    work_df['year'] = work_df['dt'].dt.year
    work_df['period_idx'] = (work_df['dt'].dt.month - 1) // req_months

    grouped = work_df.groupby(['year', 'period_idx'], as_index=False).agg(
        timestamp=('timestamp', 'first'),
        open=('open', 'first'),
        high=('high', 'max'),
        low=('low', 'min'),
        close=('close', 'last'),
        volume=('volume', 'sum'),
        month_count=('ym', 'count')
    ).sort_values(['year', 'period_idx'])

    if len(grouped) > 1 and grouped.iloc[0]['month_count'] < req_months:
        grouped = grouped.iloc[1:]

    if include_timestamp:
        return [
            [str(row['timestamp']), float(row['open']), float(row['high']), float(row['low']), float(row['close']), float(row['volume'])]
            for _, row in grouped.iterrows()
        ]
    return grouped[['open', 'high', 'low', 'close', 'volume']].astype(float).values.tolist()


def get_upstox_historical_candles(instrument_key, interval, include_timestamp=False, monthly_cache=None):
    if interval in ["month", "3month", "6month", "12month"]:
        base_df = monthly_cache.get("df") if monthly_cache is not None else None
        if base_df is None:
            base_df = fetch_monthly_base_df(instrument_key)
            if monthly_cache is not None:
                monthly_cache["df"] = base_df
        return build_candles_from_monthly_df(base_df, interval, include_timestamp=include_timestamp)

    today_date = datetime.date.today()
    to_date = today_date.isoformat()
    api_interval = interval
    is_resampled = False
    resample_rule = ""

    if "minute" in interval:
        mins = int(interval.replace("minute", ""))
        if mins > 1 and mins not in [5, 30]:
            api_interval = "1minute"
            is_resampled = True
            resample_rule = f"{mins}min"
            from_date = (today_date - datetime.timedelta(days=15)).isoformat()
        else:
            from_date = (today_date - datetime.timedelta(days=10)).isoformat()
    elif interval in ["30minute", "60minute"]:
        from_date = (today_date - datetime.timedelta(days=180)).isoformat()
    elif interval == "day":
        from_date = (today_date - datetime.timedelta(days=550)).isoformat()
    else:
        from_date = (today_date - datetime.timedelta(days=730)).isoformat()

    url = f"https://api.upstox.com/v2/historical-candle/{instrument_key}/{api_interval}/{to_date}/{from_date}"
    data = safe_api_get(url, timeout=12, retries=3)

    if data and 'data' in data and data['data'] and 'candles' in data['data']:
        raw_candles = data['data']['candles']
        if not raw_candles:
            return []
        if is_resampled:
            df = pd.DataFrame(raw_candles, columns=['timestamp', 'open', 'high', 'low', 'close', 'volume', 'oi'])
            df['timestamp'] = pd.to_datetime(df['timestamp'], errors='coerce')
            df = df.dropna(subset=['timestamp'])
            if df.empty:
                return []
            df.set_index('timestamp', inplace=True)
            df = df.sort_index()
            resampled = df.resample(resample_rule).agg({
                'open': 'first',
                'high': 'max',
                'low': 'min',
                'close': 'last',
                'volume': 'sum'
            }).dropna()
            if include_timestamp:
                return [
                    [idx.isoformat(), float(row['open']), float(row['high']), float(row['low']), float(row['close']), float(row['volume'])]
                    for idx, row in resampled.iterrows()
                ]
            return resampled[['open', 'high', 'low', 'close', 'volume']].values.tolist()
        else:
            if include_timestamp:
                return [[str(c[0]), float(c[1]), float(c[2]), float(c[3]), float(c[4]), float(c[5])] for c in reversed(raw_candles)]
            return [[float(c[1]), float(c[2]), float(c[3]), float(c[4]), float(c[5])] for c in reversed(raw_candles)]
    return []


def filter_closed_candles(candles_with_ts, interval):
    if not candles_with_ts:
        return [], None

    ist_tz = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
    now_ist = datetime.datetime.now(ist_tz)
    today = now_ist.date()

    last_candle = candles_with_ts[-1]
    last_ts = pd.to_datetime(last_candle[0], errors='coerce')
    if pd.isna(last_ts):
        return candles_with_ts, None
    if last_ts.tzinfo is None:
        last_ts = last_ts.tz_localize(ist_tz)
    else:
        last_ts = last_ts.tz_convert(ist_tz)

    last_dt = last_ts.date()

    if interval == "12month":
        if last_dt.year == today.year:
            return candles_with_ts[:-1], last_candle

    elif interval == "6month":
        last_half = (last_dt.month - 1) // 6
        today_half = (today.month - 1) // 6
        if last_dt.year == today.year and last_half == today_half:
            return candles_with_ts[:-1], last_candle

    elif interval == "3month":
        last_quarter = (last_dt.month - 1) // 3
        today_quarter = (today.month - 1) // 3
        if last_dt.year == today.year and last_quarter == today_quarter:
            return candles_with_ts[:-1], last_candle

    elif interval == "month":
        if last_dt.year == today.year and last_dt.month == today.month:
            return candles_with_ts[:-1], last_candle

    elif interval == "week":
        last_iso = last_dt.isocalendar()
        today_iso = today.isocalendar()
        if last_iso[0] == today_iso[0] and last_iso[1] == today_iso[1]:
            return candles_with_ts[:-1], last_candle

    elif interval == "day":
        market_close_time = now_ist.replace(hour=15, minute=30, second=0, microsecond=0)
        if last_dt == today and now_ist < market_close_time:
            return candles_with_ts[:-1], last_candle

    elif "minute" in interval:
        mins = int(interval.replace("minute", ""))
        candle_end_time = last_ts + datetime.timedelta(minutes=mins)
        if now_ist < candle_end_time:
            return candles_with_ts[:-1], last_candle

    return candles_with_ts, None


def classify_candle(open_price, high_price, low_price, close_price):
    body_size = abs(close_price - open_price)
    total_range = high_price - low_price
    if total_range == 0: 
        return "Doji", 0
    
    body_percentage = (body_size / total_range) * 100
    is_green = close_price > open_price
    
    if body_percentage <= 40: 
        return "Base Candle", body_percentage
    else: 
        return ("Green Strong" if is_green else "Red Strong"), body_percentage


def extract_zones(candles_data, scan_type, marking_style, cmp_price, is_higher_tf=False, running_candle=None):
    zones = []
    if not candles_data or len(candles_data) < 3: 
        return zones

    i = 0
    n = len(candles_data)
    
    while i < n - 2:
        leg_in = candles_data[i]
        t_in, _ = classify_candle(leg_in[0], leg_in[1], leg_in[2], leg_in[3])
        
        base_candles = []
        j = i + 1
        while j < n - 1:
            b = candles_data[j]
            b_type, _ = classify_candle(b[0], b[1], b[2], b[3])
            if b_type == "Base Candle":
                base_candles.append(b)
                j += 1
            else: 
                break
        
        if len(base_candles) > 0 and len(base_candles) <= 5:
            leg_out_idx = i + 1 + len(base_candles)
            if leg_out_idx < n:
                leg_out = candles_data[leg_out_idx]
                t_out, _ = classify_candle(leg_out[0], leg_out[1], leg_out[2], leg_out[3])
                
                target_base_count = len(base_candles)
                
                # --- DEMAND ZONE ---
                if scan_type in ["Demand & Supply", "Demand Zone Only"] and ("Green" in t_out) and (leg_out[3] > leg_in[3]):
                    if marking_style == "Body to Wick":
                        proximal = max(max(b[0], b[3]) for b in base_candles)
                    else: 
                        proximal = max(b[1] for b in base_candles)
                        
                    distal = min(b[2] for b in base_candles)
                    
                    if proximal < cmp_price or is_higher_tf:
                        is_tested = False
                        zone_index = i + 1
                        
                        for future_idx in range(leg_out_idx + 1, n):
                            f_candle = candles_data[future_idx]
                            if f_candle[2] <= proximal:
                                is_tested = True
                                break
                        
                        if not is_tested and running_candle is not None:
                            if running_candle[2] <= proximal:
                                is_tested = True

                        if not is_tested:
                            pattern = "DBR" if "Red" in t_in else "RBR"
                            zones.append({
                                "Index": zone_index,
                                "Zone": "Demand Zone",
                                "Pattern": pattern,
                                "Base Group Size": target_base_count,
                                "Proximal": round(proximal, 2),
                                "Distal": round(distal, 2)
                            })
                
                # --- SUPPLY ZONE ---
                elif scan_type in ["Demand & Supply", "Supply Zone Only"] and ("Red" in t_out) and (leg_out[3] < leg_in[3]):
                    if marking_style == "Body to Wick":
                        proximal = min(min(b[0], b[3]) for b in base_candles)
                    else: 
                        proximal = min(b[2] for b in base_candles)
                        
                    distal = max(b[1] for b in base_candles)
                    
                    if proximal > cmp_price or is_higher_tf:
                        is_tested = False
                        zone_index = i + 1
                        
                        for future_idx in range(leg_out_idx + 1, n):
                            f_candle = candles_data[future_idx]
                            if f_candle[1] >= proximal:
                                is_tested = True
                                break

                        if not is_tested and running_candle is not None:
                            if running_candle[1] >= proximal:
                                is_tested = True
                        
                        if not is_tested:
                            pattern = "RBD" if "Green" in t_in else "DBD"
                            zones.append({
                                "Index": zone_index,
                                "Zone": "Supply Zone",
                                "Pattern": pattern,
                                "Base Group Size": target_base_count,
                                "Proximal": round(proximal, 2),
                                "Distal": round(distal, 2)
                            })
                
                i = leg_out_idx
                continue
                
        i += 1
        
    return zones


def scan_stock(symbol, key, interval, scan_type, marking_style):
    results = []
    try:
        monthly_cache = {}
        raw_data_ts = get_upstox_historical_candles(key, interval, include_timestamp=True, monthly_cache=monthly_cache)
        if not raw_data_ts or len(raw_data_ts) < 3:
            return results

        cmp_price = raw_data_ts[-1][4]
        prev_close = raw_data_ts[-2][4]
        change_pct = ((cmp_price - prev_close) / prev_close) * 100 if prev_close > 0 else 0.0

        closed_data_ts, running_candle_ts = filter_closed_candles(raw_data_ts, interval)
        if len(closed_data_ts) < 3:
            return results

        ltf_candles = [[c[1], c[2], c[3], c[4]] for c in closed_data_ts]
        running_ohlc = [running_candle_ts[1], running_candle_ts[2], running_candle_ts[3], running_candle_ts[4]] if running_candle_ts else None
        volumes = [c[5] for c in closed_data_ts]

        vol_series = pd.Series(volumes, dtype="float64")
        if len(vol_series) >= 21:
            avg_vol_20 = vol_series.iloc[-21:-1].mean()
            current_vol = volumes[-1]
            rvol = current_vol / avg_vol_20 if (pd.notna(avg_vol_20) and avg_vol_20 > 0) else 1.0
        else:
            rvol = 1.0

        ltf_zones = extract_zones(
            ltf_candles,
            scan_type,
            marking_style,
            cmp_price,
            is_higher_tf=False,
            running_candle=running_ohlc
        )

        htf_map = {
            "1minute": "5minute",
            "5minute": "30minute",
            "15minute": "60minute",
            "30minute": "day",
            "60minute": "day",
            "day": "week",
            "week": "month",
            "month": "3month",
            "3month": "6month",
            "6month": "12month"
        }
        htf_interval = htf_map.get(interval, None)

        if htf_interval:
            htf_raw_ts = get_upstox_historical_candles(key, htf_interval, include_timestamp=True, monthly_cache=monthly_cache)
            htf_closed_ts, htf_running_ts = filter_closed_candles(htf_raw_ts, htf_interval) if htf_raw_ts else ([], None)
            htf_candles = [[c[1], c[2], c[3], c[4]] for c in htf_closed_ts]
            htf_running_ohlc = [htf_running_ts[1], htf_running_ts[2], htf_running_ts[3], htf_running_ts[4]] if htf_running_ts else None
            htf_zones = extract_zones(
                htf_candles,
                scan_type,
                marking_style,
                cmp_price,
                is_higher_tf=True,
                running_candle=htf_running_ohlc
            ) if htf_candles else []
        else:
            htf_zones = []

        stock_zones = []
        for z in ltf_zones:
            if interval == "12month":
                htf_status = "🟢 Top-Tier Timeframe (Yearly)"
            else:
                htf_aligned = False
                for hz in htf_zones:
                    if z["Zone"] == hz["Zone"]:
                        if not (z["Proximal"] < hz["Distal"] or z["Distal"] > hz["Proximal"]):
                            htf_aligned = True
                            break
                htf_status = "🟢 HTF Aligned (A+)" if htf_aligned else "⚪ Local Zone Only"
            
            stock_zones.append({
                "Index": z["Index"],
                "Symbol": symbol,
                "Zone": z["Zone"],
                "Pattern": z["Pattern"],
                "Base Size": z["Base Group Size"],
                "Timeframe": interval,
                "HTF Status": htf_status,
                "Proximal": z["Proximal"],
                "Distal": z["Distal"],
                "CMP": cmp_price,
                "Distance (%)": round(
                    (abs(z["Proximal"] - cmp_price) / cmp_price) * 100, 2
                ) if cmp_price > 0 else 0.0,
                "Change (%)": round(change_pct, 2),
                "RVOL": round(rvol, 2),
                "DistanceToCMP": abs(z["Proximal"] - cmp_price)
            })

        stock_zones = sorted(stock_zones, key=lambda x: x["DistanceToCMP"])
        
        unique_zones = []
        seen_ranges = set()
        for z in stock_zones:
            range_signature = (z["Proximal"], z["Distal"])
            if range_signature not in seen_ranges:
                seen_ranges.add(range_signature)
                unique_zones.append(z)

        for z in unique_zones[:5]:
            z_copy = z.copy()
            del z_copy["Index"]
            del z_copy["DistanceToCMP"]
            results.append(z_copy)
    except Exception:
        pass
        
    return results


# --- STREAMLIT UI ---
st.markdown("""
    <div class="terminal-header">
        <h1 style="margin:0; font-size: 24px; font-weight: 800; color: #38bdf8; letter-spacing: 0.5px;">⚡ Shoeb Institutional Terminal</h1>
        <p style="margin:5px 0 0 0; font-size: 13px; opacity: 0.75;">Smart Money Concept (SMC) & Multi-Timeframe Confluence Engine • Nifty 500 + All Sectoral & Thematic Indices</p>
    </div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("<h3 style='margin-bottom:0;'>⚙️ Terminal Control</h3>", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    
    if st.button("🌓 Toggle Day/Night Mode", use_container_width=True):
        toggle_theme()
        st.rerun()
        
    st.markdown(f"<p style='text-align:center; font-size:12px; color:gray; margin-top:10px;'>Theme: <b>{st.session_state.theme} Mode</b></p>", unsafe_allow_html=True)
    st.markdown("---")
    
    scan_type = st.radio("What to Scan?", ["Demand & Supply", "Demand Zone Only", "Supply Zone Only"])
    st.markdown("<br>", unsafe_allow_html=True)
    
    marking_style = st.radio("Zone Marking Style", ["Body to Wick", "Wick to Wick"])
    st.markdown("<br>", unsafe_allow_html=True)
    
    tf_options = ["1minute", "5minute", "15minute", "30minute", "60minute", "day", "week", "month", "3month", "6month", "12month", "Custom Minute"]
    selected_tf_choice = st.selectbox("Select Timeframe", tf_options, index=7)
    
    if selected_tf_choice == "Custom Minute":
        custom_mins = st.number_input("Enter Minutes (e.g., 3, 10, 45, 240)", min_value=1, max_value=1440, value=15)
        selected_tf = f"{int(custom_mins)}minute"
    else:
        selected_tf = selected_tf_choice
        
    st.markdown("<br>", unsafe_allow_html=True)
    only_htf = st.checkbox("🎯 Show Only HTF Aligned (A+) Zones", value=False)
    st.markdown("<br>", unsafe_allow_html=True)

    max_distance_pct = st.slider(
        "📍 Max Proximal Distance from CMP (%)",
        min_value=0.5,
        max_value=30.0,
        value=15.0,
        step=0.5,
        help="Show only zones whose Proximal is within this percentage of CMP."
    )
    st.markdown("<br>", unsafe_allow_html=True)
    
    scan_stocks_button = st.button("🚀 Scan Nifty 500 Stocks", use_container_width=True, type="primary")
    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    scan_sectors_button = st.button("🏛️ Scan All Sectors & Thematic", use_container_width=True)

active_scan_mode = None
if scan_stocks_button:
    active_scan_mode = "STOCKS"
elif scan_sectors_button:
    active_scan_mode = "SECTORS"

if active_scan_mode:
    if active_scan_mode == "SECTORS":
        instruments = get_all_nse_sectors_and_thematic()
        st.info(f"Scanning all {len(instruments)} NSE Sectoral & Thematic Indices for {selected_tf} timeframe...")
    else:
        instruments = get_nifty_500_instruments()
        st.info(f"Scanning Nifty 500 universe ({len(instruments)} stocks) for {selected_tf} timeframe...")

    all_zones = []
    progress_bar = st.progress(0)
    total = len(instruments) if instruments else 1
    
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as executor:
        futures = {executor.submit(scan_stock, sym, key, selected_tf, scan_type, marking_style): sym for sym, key in instruments}
        
        completed = 0
        for future in concurrent.futures.as_completed(futures):
            completed += 1
            progress_bar.progress(completed / total)
            try:
                res = future.result()
                if res:
                    filtered_res = [
                        r for r in res
                        if r["Distance (%)"] <= max_distance_pct
                    ]

                    if only_htf and selected_tf != "12month":
                        filtered_res = [
                            r for r in filtered_res
                            if "HTF Aligned" in r["HTF Status"]
                        ]

                    all_zones.extend(filtered_res)
            except Exception:
                pass
                
    universe_label = "NSE Sectors & Thematic" if active_scan_mode == "SECTORS" else "Nifty 500 Stocks"
    st.success(f"{universe_label} Scan Complete! Successfully mapped {len(all_zones)} institutional zones.")
    
    if all_zones:
        df = pd.DataFrame(all_zones)
        
        # Metric Cards Layout
        col1, col2, col3 = st.columns(3)
        with col1:
            st.markdown(f'<div class="premium-card"><h4 style="font-size:12px; color:gray; margin-bottom:4px; text-transform:uppercase; letter-spacing:0.5px;">Total Zones Found</h4><h2 style="color:#38bdf8; margin:0; font-weight:700;">{len(df)}</h2></div>', unsafe_allow_html=True)
        with col2:
            a_plus_count = len(df[df["HTF Status"].str.contains(r"A\+|Top-Tier", na=False)])
            st.markdown(f'<div class="premium-card"><h4 style="font-size:12px; color:gray; margin-bottom:4px; text-transform:uppercase; letter-spacing:0.5px;">A+ HTF Confluence</h4><h2 style="color:#34d399; margin:0; font-weight:700;">{a_plus_count}</h2></div>', unsafe_allow_html=True)
        with col3:
            st.markdown(f'<div class="premium-card"><h4 style="font-size:12px; color:gray; margin-bottom:4px; text-transform:uppercase; letter-spacing:0.5px;">Active Timeframe</h4><h2 style="color:#f43f5e; margin:0; font-weight:700;">{html.escape(selected_tf.upper())}</h2></div>', unsafe_allow_html=True)
            
        st.markdown("<br>", unsafe_allow_html=True)
        
        # --- RESPONSIVE SCREEN-FITTED PRO TERMINAL TABLE RENDERER ---
        table_html = f"""
        <html>
        <head>
        <style>
            body {{
                background-color: {table_bg};
                color: {text_color};
                font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
                margin: 0;
                padding: 0;
            }}
            .shoeb-table-wrapper {{
                width: 100%;
                max-height: 600px;
                background: {table_bg};
                border: 1px solid {border_col};
                border-radius: 12px;
                box-shadow: 0 10px 30px -5px rgba(0, 0, 0, 0.3);
                overflow-y: auto;
                overflow-x: auto;
            }}
            .shoeb-pro-table {{
                width: 100%;
                border-collapse: collapse;
                table-layout: auto;
            }}
            .shoeb-pro-table th {{
                background-color: {table_header};
                color: {text_color};
                padding: 12px 8px;
                font-size: 10.5px;
                font-weight: 700;
                text-transform: uppercase;
                letter-spacing: 0.5px;
                border-bottom: 2px solid {border_col};
                overflow: hidden;
                text-overflow: ellipsis;
                white-space: nowrap;
                position: sticky;
                top: 0;
                z-index: 2;
            }}

            .change-sort-header {{
                cursor: pointer;
                user-select: none;
            }}

            .change-sort-header:hover {{
                color: #38bdf8;
            }}

            .sort-indicator {{
                font-size: 11px;
                margin-left: 3px;
            }}
            .shoeb-pro-table td {{
                padding: 11px 8px;
                color: {text_color};
                font-size: 12px;
                border-bottom: 1px solid {border_col};
                overflow: hidden;
                text-overflow: ellipsis;
                white-space: nowrap;
            }}

            .symbol-column {{
                width: 1%;
                white-space: nowrap !important;
                overflow: visible !important;
                text-overflow: clip !important;
            }}

            .base-column {{
                width: 1%;
                white-space: nowrap !important;
                text-align: center;
            }}
            .shoeb-pro-table tr:hover {{
                background-color: {row_hover};
            }}
            .badge-demand {{
                background-color: rgba(52, 211, 153, 0.12);
                color: #34d399;
                padding: 3px 6px;
                border-radius: 5px;
                font-weight: 600;
                font-size: 10px;
                border: 1px solid rgba(52, 211, 153, 0.25);
            }}
            .badge-supply {{
                background-color: rgba(248, 113, 113, 0.12);
                color: #f87171;
                padding: 3px 6px;
                border-radius: 5px;
                font-weight: 600;
                font-size: 10px;
                border: 1px solid rgba(248, 113, 113, 0.25);
            }}
            .badge-htf {{
                background-color: rgba(56, 189, 248, 0.12);
                color: #38bdf8;
                padding: 3px 5px;
                border-radius: 5px;
                font-weight: 600;
                font-size: 9.5px;
                border: 1px solid rgba(56, 189, 248, 0.25);
            }}
        </style>
        </head>
        <body>
        <div class="shoeb-table-wrapper">
            <table class="shoeb-pro-table">
                <thead>
                    <tr>
                        <th class="symbol-column">Symbol</th>
                        <th style="width: 11%;">Zone Type</th>
                        <th style="width: 7%;">Pattern</th>
                        <th class="base-column">Base</th>
                        <th style="width: 8%;">TF</th>
                        <th style="width: 13%;">HTF Status</th>
                        <th style="text-align:right; width: 9%;">Proximal</th>
                        <th style="text-align:right; width: 9%;">Distal</th>
                        <th style="text-align:right; width: 8%;">CMP</th>
                        <th class="distance-sort-header" onclick="sortDistancePercent()" style="text-align:right; width: 9%; cursor:pointer;" title="Click to sort Distance % ascending / descending">Distance % <span id="distanceSortIndicator" class="sort-indicator">↕</span></th>
                        <th class="change-sort-header" onclick="sortChangePercent()" style="text-align:right; width: 10%; cursor:pointer;" title="Click to sort Change % ascending / descending">Change % <span id="changeSortIndicator" class="sort-indicator">↕</span></th>
                        <th style="text-align:right; width: 9%;">RVOL</th>
                    </tr>
                </thead>
                <tbody>
        """
        
        for _, row in df.iterrows():
            safe_sym = html.escape(str(row['Symbol']))
            safe_zone = html.escape(str(row['Zone']))
            safe_pat = html.escape(str(row['Pattern']))
            safe_tf = html.escape(str(row['Timeframe']))
            safe_htf = html.escape(str(row['HTF Status']))

            zone_badge = f"<span class='badge-demand'>{safe_zone}</span>" if "Demand" in str(row['Zone']) else f"<span class='badge-supply'>{safe_zone}</span>"
            htf_badge = f"<span class='badge-htf'>{safe_htf}</span>" if "A+" in str(row['HTF Status']) or "Top-Tier" in str(row['HTF Status']) else f"<span style='color:gray; font-size:10px;'>{safe_htf}</span>"
            
            chg_val = float(row['Change (%)']) if pd.notna(row['Change (%)']) else 0.0
            chg_color = "#34d399" if chg_val > 0 else ("#f87171" if chg_val < 0 else "#f8fafc")
            
            table_html += f"""
                    <tr>
                        <td class="symbol-column" style="font-weight:700; color:#38bdf8;" title="{safe_sym}">{safe_sym}</td>
                        <td>{zone_badge}</td>
                        <td style="font-weight:600;">{safe_pat}</td>
                        <td class="base-column" style="font-weight:600;">{int(row['Base Size'])}</td>
                        <td title="{safe_tf}">{safe_tf}</td>
                        <td>{htf_badge}</td>
                        <td style="text-align:right; font-weight:600; color:#34d399;">₹ {float(row['Proximal']):,.2f}</td>
                        <td style="text-align:right; font-weight:600; color:#f87171;">₹ {float(row['Distal']):,.2f}</td>
                        <td style="text-align:right; font-weight:600;">₹ {float(row['CMP']):,.2f}</td>
                        <td style="text-align:right; font-weight:700;">{float(row['Distance (%)']):.2f}%</td>
                        <td style="text-align:right; font-weight:600; color:{chg_color};">{chg_val:+.2f}%</td>
                        <td style="text-align:right; font-weight:600;">{float(row['RVOL']):.2f}x</td>
                    </tr>
            """
            
        table_html += """
                </tbody>
            </table>
        </div>

        <script>
            function getSortDirection(table, key) {
                return table.getAttribute('data-' + key + '-sort-direction') || 'none';
            }

            function setSortDirection(table, key, direction) {
                table.setAttribute('data-' + key + '-sort-direction', direction);
            }

            function sortTableByColumn(columnIndex, key, indicatorId) {
                const table = document.querySelector('.shoeb-pro-table');
                const tbody = table.tBodies[0];
                const rows = Array.from(tbody.rows);

                const currentDirection = getSortDirection(table, key);
                const newDirection = currentDirection === 'asc' ? 'desc' : 'asc';

                rows.sort(function(a, b) {
                    const aValue = parseFloat(a.cells[columnIndex].innerText.replace('%', '').replace('+', '').trim()) || 0;
                    const bValue = parseFloat(b.cells[columnIndex].innerText.replace('%', '').replace('+', '').trim()) || 0;

                    return newDirection === 'asc'
                        ? aValue - bValue
                        : bValue - aValue;
                });

                rows.forEach(function(row) {
                    tbody.appendChild(row);
                });

                setSortDirection(table, key, newDirection);

                const indicator = document.getElementById(indicatorId);
                if (indicator) {
                    indicator.textContent = newDirection === 'asc' ? '↑' : '↓';
                }
            }

            function sortDistancePercent() {
                sortTableByColumn(9, 'distance', 'distanceSortIndicator');
            }

            function sortChangePercent() {
                sortTableByColumn(10, 'change', 'changeSortIndicator');
            }
        </script>

        </body>
        </html>
        """

        st.components.v1.html(table_html, height=620, scrolling=False)
        
        st.markdown("<br>", unsafe_allow_html=True)
        # HTF Status moved to the very end (Column L) for clean compact viewing
        export_columns = [
            "Symbol", "Zone", "Pattern", "Base Size", "Timeframe",
            "Proximal", "Distal", "CMP", "Distance (%)", "Change (%)", "RVOL", "HTF Status"
        ]

        report_df = df[export_columns].copy()
        report_df["HTF Status"] = (
            report_df["HTF Status"]
            .str.replace("🟢 ", "", regex=False)
            .str.replace("⚪ ", "", regex=False)
        )

        file_prefix = "sectors" if active_scan_mode == "SECTORS" else "stocks"
        csv = report_df.to_csv(index=False, encoding='utf-8-sig').encode('utf-8-sig')

        col_csv, col_excel = st.columns(2)

        with col_csv:
            st.download_button(
                "📥 Download CSV",
                data=csv,
                file_name=f"institutional_{file_prefix}_zones_{selected_tf}.csv",
                mime="text/csv",
                use_container_width=True
            )

        excel_buffer = BytesIO()

        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            report_df.to_excel(
                writer,
                index=False,
                sheet_name="Institutional Report",
                startrow=3
            )

        excel_buffer.seek(0)
        workbook = load_workbook(excel_buffer)
        worksheet = workbook["Institutional Report"]

        worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(export_columns))
        title_cell = worksheet.cell(row=1, column=1)
        title_cell.value = f"SHOEB INSTITUTIONAL TERMINAL — {universe_label.upper()} ZONE REPORT"
        title_cell.font = Font(
            name="Calibri",
            size=14,
            bold=True,
            color="FFFFFF"
        )
        title_cell.fill = PatternFill("solid", fgColor="0F172A")
        title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        worksheet.row_dimensions[1].height = 28

        worksheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(export_columns))
        meta_cell = worksheet.cell(row=2, column=1)
        meta_cell.value = f"Universe: {universe_label}   |   Timeframe: {selected_tf.upper()}   |   Total Zones: {len(report_df)}"
        meta_cell.font = Font(
            name="Calibri",
            size=10,
            bold=True,
            color="CBD5E1"
        )
        meta_cell.fill = PatternFill("solid", fgColor="1E293B")
        meta_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        worksheet.row_dimensions[2].height = 20

        worksheet.row_dimensions[3].height = 8

        header_fill = PatternFill("solid", fgColor="172554")
        header_font = Font(
            name="Calibri",
            size=10,
            bold=True,
            color="FFFFFF"
        )
        cell_border = Border(
            left=Side(style="thin", color="E2E8F0"),
            right=Side(style="thin", color="E2E8F0"),
            top=Side(style="thin", color="E2E8F0"),
            bottom=Side(style="thin", color="CBD5E1")
        )

        for cell in worksheet[4]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=False
            )
            cell.border = cell_border

        worksheet.row_dimensions[4].height = 24

        last_row = 4 + len(report_df)
        last_col_letter = chr(64 + len(export_columns))

        # Compact, screen-fitted column widths so all numbers stay close together
        widths = {
            "A": 22.0 if active_scan_mode == "SECTORS" else 14.5,  # Symbol / Sector Name
            "B": 13.5,  # Zone
            "C": 8.5,   # Pattern
            "D": 9.5,   # Base Size
            "E": 10.5,  # Timeframe
            "F": 12.0,  # Proximal
            "G": 12.0,  # Distal
            "H": 12.0,  # CMP
            "I": 11.5,  # Distance (%)
            "J": 11.0,  # Change (%)
            "K": 8.5,   # RVOL
            "L": 24.0   # HTF Status (moved to last column)
        }

        for col_letter, width in widths.items():
            worksheet.column_dimensions[col_letter].width = width

        worksheet.freeze_panes = "A5"
        worksheet.sheet_view.showGridLines = True
        if len(report_df) > 0:
            worksheet.auto_filter.ref = f"A4:{last_col_letter}{last_row}"

        zebra_fill = PatternFill("solid", fgColor="F8FAFC")
        white_fill = PatternFill("solid", fgColor="FFFFFF")
        default_font = Font(name="Calibri", size=10, color="0F172A")

        for row in range(5, last_row + 1):
            worksheet.row_dimensions[row].height = 20
            row_fill = zebra_fill if row % 2 == 1 else white_fill

            for col_idx in range(1, len(export_columns) + 1):
                c = worksheet.cell(row=row, column=col_idx)
                c.fill = row_fill
                c.font = default_font
                c.border = cell_border

            worksheet.cell(row=row, column=1).alignment = Alignment(horizontal="left", vertical="center")
            worksheet.cell(row=row, column=1).font = Font(name="Calibri", size=10, bold=True, color="0F172A")

            worksheet.cell(row=row, column=2).alignment = Alignment(horizontal="center", vertical="center")
            worksheet.cell(row=row, column=3).alignment = Alignment(horizontal="center", vertical="center")
            worksheet.cell(row=row, column=4).alignment = Alignment(horizontal="center", vertical="center")
            worksheet.cell(row=row, column=5).alignment = Alignment(horizontal="center", vertical="center")

            for col in [6, 7, 8]:
                worksheet.cell(row=row, column=col).number_format = '₹ #,##0.00'
                worksheet.cell(row=row, column=col).alignment = Alignment(horizontal="right", vertical="center")

            worksheet.cell(row=row, column=9).number_format = '0.00"%"'
            worksheet.cell(row=row, column=9).alignment = Alignment(horizontal="right", vertical="center")

            worksheet.cell(row=row, column=10).number_format = '+0.00"%" ; -0.00"%" ; 0.00"%"'
            worksheet.cell(row=row, column=10).alignment = Alignment(horizontal="right", vertical="center")

            worksheet.cell(row=row, column=11).number_format = '0.00"x"'
            worksheet.cell(row=row, column=11).alignment = Alignment(horizontal="right", vertical="center")

            worksheet.cell(row=row, column=12).alignment = Alignment(horizontal="left", vertical="center")

        green_fill = PatternFill("solid", fgColor="DCFCE7")
        green_font = Font(name="Calibri", size=10, color="166534", bold=True)
        red_fill = PatternFill("solid", fgColor="FEE2E2")
        red_font = Font(name="Calibri", size=10, color="991B1B", bold=True)

        if len(report_df) > 0:
            change_range = f"J5:J{last_row}"
            worksheet.conditional_formatting.add(
                change_range,
                CellIsRule(
                    operator="greaterThan",
                    formula=["0"],
                    fill=green_fill,
                    font=green_font
                )
            )
            worksheet.conditional_formatting.add(
                change_range,
                CellIsRule(
                    operator="lessThan",
                    formula=["0"],
                    fill=red_fill,
                    font=red_font
                )
            )

        for row in range(5, last_row + 1):
            zone_cell = worksheet.cell(row=row, column=2)
            zone_text = str(zone_cell.value or "")

            if "Demand" in zone_text:
                zone_cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=True,
                    color="047857"
                )
            elif "Supply" in zone_text:
                zone_cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=True,
                    color="B91C1C"
                )

            htf_cell = worksheet.cell(row=row, column=12)
            htf_text = str(htf_cell.value or "")
            if "A+" in htf_text or "Top-Tier" in htf_text:
                htf_cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=True,
                    color="0369A1"
                )

        worksheet.sheet_properties.pageSetUpPr.fitToPage = True
        worksheet.page_setup.fitToWidth = 1
        worksheet.page_setup.fitToHeight = 0
        worksheet.page_setup.orientation = "landscape"

        final_excel_buffer = BytesIO()
        workbook.save(final_excel_buffer)
        final_excel_buffer.seek(0)

        with col_excel:
            st.download_button(
                "📊 Download Professional Excel Report",
                data=final_excel_buffer.getvalue(),
                file_name=f"institutional_{file_prefix}_zones_{selected_tf}_professional.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
    else:
        st.warning("No valid zones found matching your active filters.")

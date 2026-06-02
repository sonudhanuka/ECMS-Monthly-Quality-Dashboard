"""
ECMS Monthly Audit Dashboard
═══════════════════════════════════════════════════════════════════════
AUTO-REFRESH FROM SHAREPOINT FOLDER — no IT credentials needed

HOW IT WORKS:
  You share a SharePoint FOLDER (not a single file).
  Every month you drop a new Excel audit file in that folder.
  The dashboard scans the folder, finds all Excel files,
  merges them all, and shows the combined data.
  No code changes needed — ever.

STEP 1 — Get your SharePoint folder link (30 seconds):
  1. Go to your SharePoint folder containing audit Excel files
  2. Click  Share  →  Anyone with the link can view  →  Copy link
  3. Paste that link below as  SHAREPOINT_FOLDER_URL

STEP 2 — Deploy to web (free, 5 minutes):
  1. github.com  →  New repo  →  upload this file + requirements.txt
  2. share.streamlit.io  →  New app  →  connect repo  →  Deploy
  3. Anyone opens the URL in any browser, no install needed

STEP 3 — Monthly workflow (30 seconds, zero code):
  Drop new Excel audit file into the SharePoint folder  →  Done
  Dashboard picks it up automatically on next refresh.

EXCEL FILE FORMAT EXPECTED (each monthly file):
  Columns: Week | Ticket Number | Audit Parameter | Evaluation |
           Tower | Teams | Agent | Comments
  Evaluation column values: "Met" or "Not Met"
  Week format: CW14, CW15, CW16 etc.
═══════════════════════════════════════════════════════════════════════
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests, io, re, os, json
from datetime import datetime

# ══════════════════════════════════════════════════════════════════════
#  ①  YOUR CONFIG — paste your SharePoint folder "Anyone with link" URL
# ══════════════════════════════════════════════════════════════════════

SHAREPOINT_FOLDER_URL = "https://ts.accenture.com/:f:/s/CCServiceIntegrator/IgB6YhCGX6t1TISNPjOTSCn7AZEWC0x_S1S8LeabDprQirc?email=sonu.dhanuka%40accenture.com&e=qmXNLn"
# Paste here. Looks like one of these:
#   https://yourcompany.sharepoint.com/:f:/s/SiteName/XXXXXXX?e=YYYYY
#   https://yourcompany.sharepoint.com/sites/SiteName/Shared%20Documents/Forms/AllItems.aspx?...
#
# IMPORTANT: Must be set to  "Anyone with the link can view"
# (same as sharing a document, but share the FOLDER instead)

# How often to auto-refresh (seconds). 300 = every 5 minutes.
REFRESH_EVERY = 300

# Column names in your Excel files (change if your headers differ)
COL = dict(
    week      = "Week",
    ticket    = "Ticket Number",
    parameter = "Audit Parameter",
    eval      = "Evaluation",      # values: "Met" or "Not Met"
    tower     = "Tower",
    team      = "Teams",
    agent     = "Agent",
    comments  = "Comments",
)
# ══════════════════════════════════════════════════════════════════════


# ── Page setup ─────────────────────────────────────────────────────────
st.set_page_config(
    page_title="ECMS Audit Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""<style>
[data-testid="stAppViewContainer"]{background:#06090f}
[data-testid="stSidebar"]{background:#0c1118!important;border-right:1px solid rgba(80,110,180,.14)}
.block-container{padding:1.2rem 1.8rem 2rem}
h1{color:#d8e4f4!important;font-size:1.5rem!important;letter-spacing:-.3px}
h2,h3{color:#d8e4f4!important}
[data-testid="stMetric"]{background:#0c1118;border:1px solid rgba(80,110,180,.15);
  border-radius:12px;padding:14px 16px}
[data-testid="stMetricLabel"]{color:#4e607e!important;font-size:10.5px!important;
  text-transform:uppercase;letter-spacing:.8px}
[data-testid="stMetricValue"]{color:#d8e4f4!important;font-family:monospace!important}
.stTabs [data-baseweb="tab-list"]{background:#0c1118;border-radius:8px;padding:3px;
  border:1px solid rgba(80,110,180,.14)}
.stTabs [data-baseweb="tab"]{color:#4e607e;border-radius:6px;padding:5px 14px}
.stTabs [aria-selected="true"]{background:#0f1e3a!important;color:#3d8ef0!important}
.stExpander{background:#0c1118!important;border:1px solid rgba(80,110,180,.14)!important;border-radius:10px}
[data-testid="stDataFrame"]{border:1px solid rgba(80,110,180,.14);border-radius:8px}
hr{border-color:rgba(80,110,180,.14)}
</style>""", unsafe_allow_html=True)

BG, BG2 = "#06090f", "#0c1118"
TEXT, MUTED = "#d8e4f4", "#4e607e"
GRID = "rgba(80,110,180,0.08)"

def T(fig, h=300):
    fig.update_layout(height=h, plot_bgcolor=BG, paper_bgcolor=BG2,
        font=dict(color=TEXT, size=11), margin=dict(l=6,r=6,t=28,b=6),
        legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(size=10)))
    fig.update_xaxes(gridcolor=GRID, showline=False, tickfont=dict(color=MUTED))
    fig.update_yaxes(gridcolor=GRID, showline=False, tickfont=dict(color=MUTED))
    return fig

def sc(pct):
    if pct >= 100: return "#00c49a"
    if pct >= 95:  return "#3d8ef0"
    if pct >= 90:  return "#f07832"
    return "#e84060"

def slabel(pct):
    if pct >= 100: return "✅ Perfect"
    if pct >= 95:  return "🟦 High"
    if pct >= 90:  return "🟧 Medium"
    return "🔴 Attention"


# ══════════════════════════════════════════════════════════════════════
#  ②  SHAREPOINT FOLDER SCANNER
#     Reads the folder page, finds all .xlsx links, downloads & merges
# ══════════════════════════════════════════════════════════════════════

def _sp_download_url(url: str) -> str:
    """Add download=1 to a SharePoint share URL."""
    url = url.strip()
    sep = "&" if "?" in url else "?"
    return url + sep + "download=1" if "download=1" not in url else url


def _fetch_bytes(url: str, timeout=25) -> bytes | None:
    """GET a URL and return raw bytes, or None on failure."""
    try:
        r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=timeout)
        r.raise_for_status()
        return r.content
    except Exception:
        return None


def _is_excel(content: bytes) -> bool:
    """Check if bytes are a valid Excel (zip) file."""
    return content is not None and len(content) > 4 and content[:2] == b'PK'


def _read_excel_bytes(content: bytes) -> pd.DataFrame | None:
    """Parse Excel bytes into a DataFrame."""
    try:
        xl = pd.ExcelFile(io.BytesIO(content))
        # Try first sheet that looks like audit data
        for sheet in xl.sheet_names:
            df = pd.read_excel(xl, sheet_name=sheet)
            df.columns = [str(c).strip() for c in df.columns]
            df = df.dropna(how="all").reset_index(drop=True)
            if len(df) > 0:
                return df
        return None
    except Exception:
        return None


def _extract_xlsx_urls_from_html(html: str, base_url: str) -> list[str]:
    """
    Extract direct download URLs for .xlsx files from a SharePoint folder page.
    SharePoint embeds file metadata as JSON inside script tags.
    """
    urls = []

    # Method 1: look for .xlsx in JSON blobs inside script tags
    # SharePoint renders file lists as JSON in <script> blocks
    json_matches = re.findall(r'\{[^{}]*"\.xlsx"[^{}]*\}', html, re.DOTALL)
    for match in json_matches:
        try:
            obj = json.loads(match)
            for key in ["downloadUrl","@content.downloadUrl","url","serverRelativeUrl"]:
                if key in obj:
                    u = obj[key]
                    if not u.startswith("http"):
                        base = re.match(r'https?://[^/]+', base_url)
                        u = base.group(0) + u if base else u
                    urls.append(u)
        except Exception:
            pass

    # Method 2: look for direct href links to .xlsx files
    href_matches = re.findall(r'href=["\']([^"\']*\.xlsx[^"\']*)["\']', html, re.IGNORECASE)
    for m in href_matches:
        url = m if m.startswith("http") else ""
        if url and url not in urls:
            urls.append(url)

    # Method 3: look for _api/v2 download URLs embedded in page
    api_matches = re.findall(r'(https?://[^\s\'"<>]*_api[^\s\'"<>]*\.xlsx[^\s\'"<>]*)', html)
    for m in api_matches:
        if m not in urls:
            urls.append(m)

    return list(dict.fromkeys(urls))  # deduplicate preserving order


def _try_graph_api_folder(folder_url: str) -> list[bytes]:
    """
    Attempt to list SharePoint folder contents using Graph API anonymous access.
    SharePoint share links can be resolved via graph.microsoft.com/v1.0/shares/
    using the encoded share URL — no credentials needed for publicly shared folders.
    """
    import base64
    # Encode the share URL as base64 for Graph API
    encoded = base64.urlsafe_b64encode(folder_url.encode()).decode().rstrip("=")
    share_token = f"u!{encoded}"
    graph_url = f"https://graph.microsoft.com/v1.0/shares/{share_token}/driveItem/children"

    try:
        resp = requests.get(graph_url, headers={"User-Agent":"Mozilla/5.0"}, timeout=15)
        if resp.status_code != 200:
            return []
        data = resp.json()
        files = data.get("value", [])
        excel_files = []
        for f in files:
            name = f.get("name","")
            if name.lower().endswith((".xlsx",".xls")):
                dl_url = f.get("@microsoft.graph.downloadUrl") or \
                         f.get("downloadUrl") or ""
                if dl_url:
                    content = _fetch_bytes(dl_url)
                    if _is_excel(content):
                        excel_files.append(content)
        return excel_files
    except Exception:
        return []


@st.cache_data(ttl=REFRESH_EVERY or 86400, show_spinner=False)
def load_folder(folder_url: str) -> tuple[pd.DataFrame | None, str, list[str]]:
    """
    Main loader. Tries multiple strategies to read all Excel files
    from a SharePoint shared folder.
    Returns (merged_df, error_message, list_of_file_names_found).
    """
    if not folder_url.strip():
        return None, "No folder URL configured.", []

    loaded_dfs = []
    file_names = []
    errors = []

    # ── Strategy 1: Graph API anonymous share resolution ──────────────
    excel_bytes_list = _try_graph_api_folder(folder_url)
    if excel_bytes_list:
        for i, content in enumerate(excel_bytes_list):
            df = _read_excel_bytes(content)
            if df is not None:
                df["_source_file"] = f"file_{i+1}"
                loaded_dfs.append(df)
                file_names.append(f"SharePoint file {i+1}")

    # ── Strategy 2: Fetch folder HTML page, scrape xlsx links ─────────
    if not loaded_dfs:
        page_content = _fetch_bytes(folder_url)
        if page_content:
            html = page_content.decode("utf-8", errors="replace")
            # Check if we got a usable page (not a login redirect)
            if "MicrosoftAjax" in html or "SharePoint" in html or "xlsx" in html.lower():
                xlsx_urls = _extract_xlsx_urls_from_html(html, folder_url)
                for url in xlsx_urls[:20]:  # cap at 20 files
                    content = _fetch_bytes(url)
                    if _is_excel(content):
                        df = _read_excel_bytes(content)
                        if df is not None:
                            fname = url.split("/")[-1].split("?")[0]
                            df["_source_file"] = fname
                            loaded_dfs.append(df)
                            file_names.append(fname)
            elif "login" in html.lower() or "signin" in html.lower():
                errors.append("Folder requires login. Change sharing to 'Anyone with the link can view'.")

    # ── Strategy 3: Try treating folder URL as a direct file URL ──────
    if not loaded_dfs:
        direct = _sp_download_url(folder_url)
        content = _fetch_bytes(direct)
        if _is_excel(content):
            df = _read_excel_bytes(content)
            if df is not None:
                df["_source_file"] = "direct_file"
                loaded_dfs.append(df)
                file_names.append("Direct file")

    if not loaded_dfs:
        msg = "; ".join(errors) if errors else (
            "Could not read any Excel files from the folder. "
            "Make sure sharing is set to 'Anyone with the link can view' "
            "and the folder contains .xlsx audit files.")
        return None, msg, []

    # Merge all loaded files
    merged = pd.concat(loaded_dfs, ignore_index=True)
    return merged, "", file_names


# ══════════════════════════════════════════════════════════════════════
#  ③  BUILT-IN SAMPLE DATA (April 2026, CW14-CW17)
#     Used when no SharePoint URL is configured, or as fallback
# ══════════════════════════════════════════════════════════════════════
@st.cache_data
def sample_data() -> pd.DataFrame:
    nm_records = [
        {"Week":"CW14","Ticket Number":"INC56052293","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Security","Agent":"Prakhar Saini","Comments":"New closure template not followed"},
        {"Week":"CW14","Ticket Number":"INC56166531","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Security","Agent":"Abigyat Snehi","Comments":"New closure template not followed"},
        {"Week":"CW14","Ticket Number":"INC56204600","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Cloud","Agent":"Apeksha Jadhav","Comments":"The ticket was closed using the 3-strike process, but the close code does not reflect this."},
        {"Week":"CW14","Ticket Number":"INC56206932","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Service Desk","Agent":"Writojaya Dey","Comments":"New closure template not followed"},
        {"Week":"CW14","Ticket Number":"INC56254753","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Service Desk","Agent":"Chandralekha Shesanala","Comments":"Close code is null"},
        {"Week":"CW15","Ticket Number":"INC56373053","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Cloud","Agent":"Abhishek B Biju Raj","Comments":"One point is missing in the closure template"},
        {"Week":"CW15","Ticket Number":"INC56149475","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Network","Agent":"Sharukh Razeen A","Comments":"New closure template not followed"},
        {"Week":"CW15","Ticket Number":"INC56270010","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Network","Agent":"Sharukh Razeen A","Comments":"Root Cause Analysis and Preventive Measures: template not followed"},
        {"Week":"CW15","Ticket Number":"INC56149475","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Network","Agent":"Sharukh Razeen A","Comments":"RCA step is not mentioned in the closure template"},
        {"Week":"CW15","Ticket Number":"INC56253551","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Security","Agent":"Prakhar Saini","Comments":"Closure template is not followed"},
        {"Week":"CW15","Ticket Number":"INC56218121","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Workplace","Agent":"Sreerag Narayanan","Comments":"New closure template not followed"},
        {"Week":"CW16","Ticket Number":"INC56405380","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Network","Agent":"Shweta R. Hebbal","Comments":"Closure template is not attached"},
        {"Week":"CW16","Ticket Number":"INC56407764","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Workplace","Agent":"SURAJ MOHANDAS","Comments":"Root Cause Analysis and Preventive Measures cannot be NA"},
        {"Week":"CW16","Ticket Number":"INC56522362","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Service Desk","Agent":"Ruchi Vinod Bopche","Comments":"New closure template not followed"},
        {"Week":"CW17","Ticket Number":"INC56572172","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Cloud","Agent":"Shajid Jamil","Comments":"Closure template not followed."},
        {"Week":"CW17","Ticket Number":"INC56497608","Audit Parameter":"Closure Information","Evaluation":"Not Met","Tower":"IMS","Teams":"Service Desk","Agent":"Ruchi Vinod Bopche","Comments":"Closure template not used"},
    ]
    agents = {
        "Aarti Lasure":{"met":117,"notMet":0,"team":"Workplace","tickets":12},
        "Abdul Kadar Aiyaz Mohiuddin":{"met":45,"notMet":0,"team":"Workplace","tickets":5},
        "Abhinav Pandey":{"met":27,"notMet":0,"team":"Network","tickets":3},
        "Abhishek B Biju Raj":{"met":17,"notMet":1,"team":"Cloud","tickets":2},
        "Abigyat Snehi":{"met":8,"notMet":1,"team":"Security","tickets":1},
        "Afnan Khalid":{"met":72,"notMet":0,"team":"Service Desk","tickets":8},
        "Akanksha Kharche":{"met":9,"notMet":0,"team":"Cloud","tickets":1},
        "Akshay Ramteke":{"met":108,"notMet":0,"team":"Service Desk","tickets":12},
        "Alok Kumar":{"met":144,"notMet":0,"team":"Workplace","tickets":16},
        "Aman Tiwari":{"met":9,"notMet":0,"team":"Service Desk","tickets":1},
        "Anchal Tiwari":{"met":18,"notMet":0,"team":"Cloud","tickets":2},
        "Ankita Uttekar":{"met":162,"notMet":0,"team":"Service Desk","tickets":18},
        "Apeksha Jadhav":{"met":8,"notMet":1,"team":"Cloud","tickets":1},
        "Archana Rajeshram Kahar":{"met":81,"notMet":0,"team":"Workplace","tickets":8},
        "Ashit Gangwar":{"met":90,"notMet":0,"team":"Workplace","tickets":10},
        "Bhagyesh Mandole":{"met":18,"notMet":0,"team":"Workplace","tickets":2},
        "Chandralekha Shesanala":{"met":17,"notMet":1,"team":"Service Desk","tickets":2},
        "Gaurav Shinde":{"met":27,"notMet":0,"team":"Network","tickets":3},
        "Habib Shaikh":{"met":63,"notMet":0,"team":"Service Desk","tickets":7},
        "Haripriya Dariboyina":{"met":117,"notMet":0,"team":"Workplace","tickets":13},
        "Junaid Ahmed":{"met":9,"notMet":0,"team":"Service Desk","tickets":1},
        "Komal Rao":{"met":189,"notMet":0,"team":"Workplace","tickets":20},
        "Lavanya Venkatarathnaiah":{"met":9,"notMet":0,"team":"Network","tickets":1},
        "Manik Borvadkar":{"met":54,"notMet":0,"team":"Workplace","tickets":5},
        "Manish Sonekar":{"met":108,"notMet":0,"team":"Workplace","tickets":11},
        "Niki Singh":{"met":9,"notMet":0,"team":"Workplace","tickets":1},
        "Nikita A. Kapgate":{"met":36,"notMet":0,"team":"Workplace","tickets":4},
        "Nikita Chari":{"met":18,"notMet":0,"team":"Workplace","tickets":2},
        "Paramraj Singh":{"met":18,"notMet":0,"team":"Network","tickets":2},
        "Pavan Kalyan s":{"met":36,"notMet":0,"team":"Service Desk","tickets":4},
        "Prakarsh Pandey":{"met":18,"notMet":0,"team":"Security","tickets":2},
        "Prakhar Saini":{"met":16,"notMet":2,"team":"Security","tickets":2},
        "Priyanka Anand":{"met":27,"notMet":0,"team":"Security","tickets":3},
        "Rahul Francis":{"met":9,"notMet":0,"team":"Workplace","tickets":1},
        "Rishabh Shrivastava":{"met":72,"notMet":0,"team":"Workplace","tickets":8},
        "Ruchi Vinod Bopche":{"met":137,"notMet":2,"team":"Service Desk","tickets":16},
        "SURAJ MOHANDAS":{"met":71,"notMet":1,"team":"Workplace","tickets":8},
        "Sabhyatha Suvarna":{"met":144,"notMet":0,"team":"Service Desk","tickets":15},
        "Sakshi Jagtap":{"met":45,"notMet":0,"team":"Service Desk","tickets":5},
        "Sarthak Shah":{"met":198,"notMet":0,"team":"Workplace","tickets":19},
        "Shahabaz Zainuddin Bagwan":{"met":18,"notMet":0,"team":"Cloud","tickets":2},
        "Shajid Jamil":{"met":17,"notMet":1,"team":"Cloud","tickets":2},
        "Sharukh Razeen A":{"met":47,"notMet":3,"team":"Network","tickets":5},
        "Shivani Nimse":{"met":18,"notMet":0,"team":"Cloud","tickets":2},
        "Shubham Patil":{"met":18,"notMet":0,"team":"Network","tickets":2},
        "Shweta R. Hebbal":{"met":8,"notMet":1,"team":"Network","tickets":1},
        "Sneha Zunake":{"met":36,"notMet":0,"team":"Cloud","tickets":4},
        "Sreerag Narayanan":{"met":35,"notMet":1,"team":"Workplace","tickets":4},
        "Sudarshan Jadhav":{"met":18,"notMet":0,"team":"Network","tickets":2},
        "Suman Aradhya A R":{"met":45,"notMet":0,"team":"Service Desk","tickets":5},
        "Surendra Paruchuri":{"met":9,"notMet":0,"team":"Workplace","tickets":1},
        "Vaishnavi Agawane":{"met":81,"notMet":0,"team":"Workplace","tickets":9},
        "Vaishnavi Chaudhari":{"met":108,"notMet":0,"team":"Workplace","tickets":12},
        "Vaishnavi Pawar":{"met":22,"notMet":0,"team":"Network","tickets":3},
        "Writojaya Dey":{"met":8,"notMet":1,"team":"Service Desk","tickets":1},
        "mithraa Supramanian":{"met":149,"notMet":0,"team":"Service Desk","tickets":17},
    }
    weeks = ["CW14","CW15","CW16","CW17"]
    rows = []
    for name, a in agents.items():
        for t in range(a["tickets"]):
            wk = weeks[t % 4]
            for _ in range(9):
                rows.append({COL["week"]:wk, COL["ticket"]:f"TKT_{name[:4]}_{t}",
                    COL["parameter"]:"Closure Information", COL["eval"]:"Met",
                    COL["tower"]:"IMS", COL["team"]:a["team"],
                    COL["agent"]:name, COL["comments"]:"", "_source_file":"sample_data"})
    df = pd.concat([pd.DataFrame(rows), pd.DataFrame(nm_records)], ignore_index=True)
    return df


# ══════════════════════════════════════════════════════════════════════
#  ④  SMART COLUMN FINDER + STATS BUILDER
# ══════════════════════════════════════════════════════════════════════
def find_col(df: pd.DataFrame, *keys) -> str | None:
    for k in keys:
        match = next((c for c in df.columns if k.lower() in c.lower()), None)
        if match: return match
    return None

def resolve_cols(df: pd.DataFrame) -> dict:
    """Map our logical column names to actual column names in df."""
    return {
        "week":      find_col(df, COL["week"],      "week","cw"),
        "ticket":    find_col(df, COL["ticket"],     "ticket","inc","number"),
        "parameter": find_col(df, COL["parameter"],  "parameter","param","audit"),
        "eval":      find_col(df, COL["eval"],       "evaluation","eval","result","status"),
        "team":      find_col(df, COL["team"],       "team","teams"),
        "agent":     find_col(df, COL["agent"],      "agent","engineer","name"),
        "comments":  find_col(df, COL["comments"],   "comment","remarks","notes"),
        "tower":     find_col(df, COL["tower"],      "tower"),
        "source":    find_col(df, "_source_file",    "source","file"),
    }

def build_stats(df: pd.DataFrame) -> dict:
    rc = resolve_cols(df)
    df = df.copy()

    ec = rc["eval"]
    if ec and ec in df.columns:
        df["_met"] = df[ec].astype(str).str.strip().str.lower().isin(["met","yes","pass","1","true"])
    else:
        df["_met"] = True
    df["_nm"] = ~df["_met"]

    ac = rc["agent"];  tc = rc["team"];  wc = rc["week"]
    tkc = rc["ticket"]; pc = rc["parameter"]; cc = rc["comments"]
    src = rc["source"]

    # Agent stats
    if ac and ac in df.columns:
        ag = df.groupby(ac).agg(
            team   = (tc, "first") if tc else ("_met","first"),
            met    = ("_met","sum"),
            notMet = ("_nm","sum"),
        ).reset_index()
        ag.columns = ["agent","team","met","notMet"]
        if tkc and tkc in df.columns:
            t_cnt = df.groupby(ac)[tkc].nunique().reset_index()
            t_cnt.columns = ["agent","tickets"]
            ag = ag.merge(t_cnt, on="agent", how="left")
        else:
            ag["tickets"] = ag["met"] // 9
        ag["total"] = ag["met"] + ag["notMet"]
        ag["score"] = (ag["met"] / ag["total"].replace(0,1) * 100).round(2)
    else:
        ag = pd.DataFrame(columns=["agent","team","met","notMet","tickets","total","score"])

    # Weekly stats
    if wc and wc in df.columns:
        wg = df.groupby(wc).agg(
            met    = ("_met","sum"),
            notMet = ("_nm","sum"),
        ).reset_index()
        wg.columns = ["week","met","notMet"]
        if tkc and tkc in df.columns:
            t_cnt = df.groupby(wc)[tkc].nunique().reset_index()
            t_cnt.columns = ["week","tickets"]
            wg = wg.merge(t_cnt, on="week", how="left")
        else:
            wg["tickets"] = wg["met"] // 9
        wg["total"] = wg["met"] + wg["notMet"]
        wg["score"] = (wg["met"] / wg["total"].replace(0,1) * 100).round(2)
        # Sort weeks naturally: CW14, CW15, ...
        def week_sort_key(w):
            m = re.search(r'(\d+)', str(w))
            return int(m.group(1)) if m else 999
        wg = wg.sort_values("week", key=lambda s: s.apply(week_sort_key))
    else:
        wg = pd.DataFrame(columns=["week","met","notMet","tickets","total","score"])

    # Team stats
    if tc and tc in df.columns:
        tg = df.groupby(tc).agg(
            met    = ("_met","sum"),
            notMet = ("_nm","sum"),
        ).reset_index()
        tg.columns = ["team","met","notMet"]
        if tkc and tkc in df.columns:
            t_cnt = df.groupby(tc)[tkc].nunique().reset_index()
            t_cnt.columns = ["team","tickets"]
            tg = tg.merge(t_cnt, on="team", how="left")
        else:
            tg["tickets"] = tg["met"] // 9
        tg["total"] = tg["met"] + tg["notMet"]
        tg["score"] = (tg["met"] / tg["total"].replace(0,1) * 100).round(2)
    else:
        tg = pd.DataFrame(columns=["team","met","notMet","tickets","total","score"])

    nm_df = df[df["_nm"]].copy()

    # Pareto of failing parameters
    if pc and pc in nm_df.columns:
        pareto = nm_df.groupby(pc).size().reset_index(name="count").sort_values("count",ascending=False)
    else:
        pareto = pd.DataFrame(columns=["parameter","count"])

    # Source file breakdown
    if src and src in df.columns:
        src_files = df[src].value_counts().reset_index()
        src_files.columns = ["file","records"]
    else:
        src_files = pd.DataFrame()

    t_met    = int(df["_met"].sum())
    t_nm     = int(df["_nm"].sum())
    t_params = t_met + t_nm
    t_tickets = df[tkc].nunique() if tkc and tkc in df.columns else len(df) // 9
    overall  = round(t_met / t_params * 100, 2) if t_params else 0

    return dict(
        ag=ag, wg=wg, tg=tg, nm=nm_df, pareto=pareto,
        src_files=src_files, raw=df, rc=rc,
        t_met=t_met, t_nm=t_nm, t_params=t_params,
        t_tickets=t_tickets, overall=overall,
    )


# ══════════════════════════════════════════════════════════════════════
#  ⑤  LOAD DATA
# ══════════════════════════════════════════════════════════════════════
live_df, load_err, file_list = None, "", []

if SHAREPOINT_FOLDER_URL.strip():
    with st.spinner("🔄 Scanning SharePoint folder for audit files..."):
        live_df, load_err, file_list = load_folder(SHAREPOINT_FOLDER_URL)

using_live = live_df is not None and len(live_df) > 0
raw_df     = live_df if using_live else sample_data()
base_stats = build_stats(raw_df)


# ══════════════════════════════════════════════════════════════════════
#  ⑥  SIDEBAR
# ══════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown("## 📊 ECMS Audit Hub")
    st.caption("IMS Tower · Quality Audit")
    st.divider()

    page = st.radio("", [
        "📊  Overview",
        "📅  Weekly Trend",
        "🏢  Team Performance",
        "⚠️  Non-Compliance",
        "👤  Engineer Performance",
        "📁  Data Sources",
        "📋  Executive Summary",
    ], label_visibility="collapsed")

    st.divider()
    st.markdown("**Filters**")

    weeks = sorted(base_stats["wg"]["week"].tolist(), key=lambda w: int(re.search(r'\d+',str(w)).group()) if re.search(r'\d+',str(w)) else 999)
    teams = sorted(base_stats["tg"]["team"].tolist())

    sel_week  = st.selectbox("Week",  ["All"] + weeks)
    sel_team  = st.selectbox("Team",  ["All"] + teams)
    sel_eval  = st.selectbox("Result",["All","Met","Not Met"])
    sel_agent = st.text_input("Search Agent","", placeholder="Type name…")

    if st.button("🔄 Reset"):
        st.rerun()

    st.divider()

    if load_err:
        st.error(f"⚠ {load_err}")
        st.caption("Showing built-in sample data.")
    elif using_live:
        st.success(f"🟢 **Live · {len(file_list)} file(s)**")
        st.caption("\n".join(f"• {f}" for f in file_list[:5]))
        if REFRESH_EVERY:
            st.caption(f"Auto-refreshes every {REFRESH_EVERY//60} min")
        if st.button("↻ Refresh now"):
            st.cache_data.clear(); st.rerun()
    else:
        st.info("📦 **Sample data** (Apr 2026)\n\nSet `SHAREPOINT_FOLDER_URL` at the top of this file to connect your SharePoint folder.")

    st.divider()
    st.caption(f"""
**{base_stats['t_tickets']}** tickets &nbsp;·&nbsp; **{base_stats['t_params']:,}** params  
**{len(base_stats['ag'])}** engineers &nbsp;·&nbsp; **{base_stats['t_nm']}** not-met  
**{base_stats['overall']:.2f}%** score
    """)


# ── Apply filters ──────────────────────────────────────────────────────
def filter_df(df: pd.DataFrame, rc: dict) -> pd.DataFrame:
    fdf = df.copy()
    if sel_week  != "All" and rc["week"]  and rc["week"]  in fdf.columns:
        fdf = fdf[fdf[rc["week"]] == sel_week]
    if sel_team  != "All" and rc["team"]  and rc["team"]  in fdf.columns:
        fdf = fdf[fdf[rc["team"]] == sel_team]
    if sel_eval  != "All":
        fdf = fdf[fdf["_met"] == (sel_eval == "Met")]
    if sel_agent and rc["agent"] and rc["agent"] in fdf.columns:
        fdf = fdf[fdf[rc["agent"]].astype(str).str.contains(sel_agent, case=False, na=False)]
    return fdf

fdf   = filter_df(base_stats["raw"], base_stats["rc"])
stats = build_stats(fdf) if len(fdf) > 0 else base_stats


# ══════════════════════════════════════════════════════════════════════
#  PAGES
# ══════════════════════════════════════════════════════════════════════

# ── Overview ──────────────────────────────────────────────────────────
if page == "📊  Overview":
    st.title("ECMS Monthly Audit Dashboard")
    st.caption(f"IMS Tower · Quality Audit · {'Live SharePoint' if using_live else 'Sample Data Apr 2026'}")

    c1,c2,c3,c4,c5 = st.columns(5)
    c1.metric("Audited Tickets",  f"{stats['t_tickets']:,}")
    c2.metric("Total Parameters", f"{stats['t_params']:,}")
    c3.metric("Quality Score",    f"{stats['overall']:.2f}%")
    c4.metric("Met",              f"{stats['t_met']:,}")
    c5.metric("Not Met",          f"{stats['t_nm']}",
              f"-{stats['t_nm']}" if stats['t_nm'] else "✅")

    st.divider()
    c1,c2,c3 = st.columns(3)

    with c1:
        st.subheader("Met vs Not Met")
        fig = go.Figure(go.Pie(
            labels=["Met","Not Met"], values=[stats["t_met"], stats["t_nm"]],
            hole=0.70, marker_colors=["#00c49a","#e84060"],
            textinfo="label+percent", textfont=dict(size=11,color=TEXT)))
        fig.add_annotation(text=f"<b>{stats['overall']:.1f}%</b>",
            x=0.5,y=0.5,showarrow=False,font=dict(size=16,color="#00c49a"))
        T(fig,260); fig.update_layout(showlegend=False)
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        st.subheader("Team Scores")
        tg = stats["tg"].sort_values("score")
        fig2 = px.bar(tg,y="team",x="score",orientation="h",
            text=tg["score"].apply(lambda s:f"{s:.1f}%"),
            color="score",
            color_continuous_scale=[[0,"#e84060"],[0.5,"#f07832"],[0.9,"#3d8ef0"],[1,"#00c49a"]],
            range_x=[85,101])
        fig2.update_layout(coloraxis_showscale=False)
        fig2.update_traces(textfont=dict(size=10))
        T(fig2,260); st.plotly_chart(fig2, use_container_width=True)

    with c3:
        st.subheader("Weekly Trend")
        wg = stats["wg"]
        fig3 = go.Figure(go.Scatter(
            x=wg["week"],y=wg["score"],mode="lines+markers+text",
            line=dict(color="#3d8ef0",width=2),
            fill="tozeroy",fillcolor="rgba(61,142,240,0.08)",
            marker=dict(color=[sc(s) for s in wg["score"]],size=8),
            text=wg["score"].apply(lambda s:f"{s:.2f}%"),
            textposition="top center",textfont=dict(size=9)))
        T(fig3,260); fig3.update_yaxes(range=[98,100.5],ticksuffix="%")
        st.plotly_chart(fig3, use_container_width=True)

    st.subheader("Engineers Needing Attention")
    attn = stats["ag"][stats["ag"]["notMet"] > 0].sort_values("score").head(10)
    if len(attn):
        d = attn.copy()
        d["Score"]  = d["score"].apply(lambda s:f"{s:.1f}%")
        d["Action"] = d["score"].apply(lambda s:
            "🔴 Urgent coaching" if s<90 else "🟡 Review SOP" if s<97 else "🔵 Monitor")
        st.dataframe(d[["agent","team","met","notMet","tickets","Score","Action"]].rename(
            columns={"agent":"Engineer","team":"Team","met":"Met","notMet":"Not Met","tickets":"Tickets"}),
            use_container_width=True, hide_index=True)
    else:
        st.success("✅ All engineers at 100% for current filters.")


# ── Weekly Trend ───────────────────────────────────────────────────────
elif page == "📅  Weekly Trend":
    st.title("Weekly Trend")
    wg = stats["wg"]

    wcols = st.columns(max(len(wg), 1))
    for i, (_, row) in enumerate(wg.iterrows()):
        s = row["score"]
        with wcols[i % len(wcols)]:
            st.markdown(f"""
<div style="background:#0c1118;border:1px solid rgba(80,110,180,.2);border-radius:10px;
  padding:14px;text-align:center;border-top:3px solid {sc(s)};margin-bottom:8px">
  <div style="font-size:10px;font-family:monospace;color:#4e607e">{row['week']}</div>
  <div style="font-size:28px;font-weight:700;font-family:monospace;color:{sc(s)}">{s:.2f}%</div>
  <div style="font-size:10px;color:#4e607e;margin-top:3px">Met {int(row['met']):,} · NM {int(row['notMet'])}</div>
  <div style="font-size:10px;color:#4e607e">{int(row['tickets'])} tickets</div>
</div>""", unsafe_allow_html=True)

    st.divider()
    c1,c2 = st.columns(2)
    with c1:
        st.subheader("Score Trend")
        fig = go.Figure(go.Scatter(
            x=wg["week"],y=wg["score"],mode="lines+markers+text",
            line=dict(color="#3d8ef0",width=3),
            fill="tozeroy",fillcolor="rgba(61,142,240,0.08)",
            marker=dict(color=[sc(s) for s in wg["score"]],size=10),
            text=wg["score"].apply(lambda s:f"{s:.2f}%"),
            textposition="top center",textfont=dict(size=11)))
        T(fig,300); fig.update_yaxes(range=[98,100.5],ticksuffix="%")
        st.plotly_chart(fig, use_container_width=True)
    with c2:
        st.subheader("Not-Met per Week")
        fig2 = px.bar(wg,x="week",y="notMet",text="notMet",
            color="notMet",
            color_continuous_scale=[[0,"#3d8ef0"],[0.5,"#f07832"],[1,"#e84060"]])
        fig2.update_traces(textfont=dict(size=12),textposition="outside")
        fig2.update_layout(coloraxis_showscale=False)
        T(fig2,300); st.plotly_chart(fig2, use_container_width=True)

    d = wg.copy()
    d["score"] = d["score"].apply(lambda s:f"{s:.2f}%")
    d["status"] = wg["score"].apply(slabel)
    st.dataframe(d[["week","tickets","met","notMet","total","score","status"]],
        use_container_width=True, hide_index=True)


# ── Team Performance ───────────────────────────────────────────────────
elif page == "🏢  Team Performance":
    st.title("Team Performance")
    tg = stats["tg"].sort_values("score",ascending=False)

    c1,c2,c3,c4 = st.columns(4)
    c1.metric("Teams",       len(tg))
    c2.metric("Best Team",   tg.iloc[0]["team"] if len(tg) else "—",
              f"{tg.iloc[0]['score']:.1f}%" if len(tg) else "")
    c3.metric("Lowest Team", tg.iloc[-1]["team"] if len(tg) else "—",
              f"{tg.iloc[-1]['score']:.1f}%" if len(tg) else "")
    c4.metric("Avg Score",   f"{tg['score'].mean():.2f}%" if len(tg) else "—")

    st.divider()
    c1,c2 = st.columns(2)
    with c1:
        st.subheader("Team Quality Scores")
        srt = tg.sort_values("score")
        fig = px.bar(srt,y="team",x="score",orientation="h",
            text=srt["score"].apply(lambda s:f"{s:.1f}%"),
            color="score",
            color_continuous_scale=[[0,"#e84060"],[0.5,"#f07832"],[0.9,"#3d8ef0"],[1,"#00c49a"]],
            range_x=[85,101])
        fig.update_layout(coloraxis_showscale=False)
        fig.update_traces(textfont=dict(size=11))
        T(fig,300); st.plotly_chart(fig, use_container_width=True)
    with c2:
        st.subheader("Not-Met by Team")
        rc_ = stats["rc"]
        tc  = rc_.get("team","Teams")
        nm = stats["nm"]
        if tc and tc in nm.columns and len(nm):
            ntm = nm.groupby(tc).size().reset_index(name="count")
            ntm.columns = ["team","count"]
            fig2 = px.pie(ntm,names="team",values="count",hole=0.55,
                color_discrete_sequence=["#e84060","#3d8ef0","#f07832","#00c49a","#e8b832"])
            fig2.update_traces(textinfo="label+value",textfont=dict(size=11,color=TEXT))
            T(fig2,300); fig2.update_layout(showlegend=False)
            st.plotly_chart(fig2, use_container_width=True)
        else:
            st.success("✅ No non-compliance for this filter.")

    d = tg.copy()
    d["score"] = d["score"].apply(lambda s:f"{s:.2f}%")
    d["status"] = tg["score"].apply(slabel)
    st.dataframe(d[["team","tickets","met","notMet","total","score","status"]],
        use_container_width=True, hide_index=True)


# ── Non-Compliance ─────────────────────────────────────────────────────
elif page == "⚠️  Non-Compliance":
    st.title("Non-Compliance Analysis")
    nm = stats["nm"]
    rc_ = stats["rc"]
    ac = rc_.get("agent","Agent"); wc = rc_.get("week","Week")
    tc = rc_.get("team","Teams");  pc = rc_.get("parameter","Audit Parameter")
    cc = rc_.get("comments","Comments"); tkc = rc_.get("ticket","Ticket Number")

    c1,c2,c3 = st.columns(3)
    c1.metric("Not-Met Records", len(nm))
    c2.metric("Agents Affected",  nm[ac].nunique() if ac in nm.columns and len(nm) else 0)
    top_fail = nm[pc].mode()[0] if pc in nm.columns and len(nm) else "—"
    c3.metric("Top Failing Param", top_fail[:30]+"…" if len(str(top_fail))>30 else top_fail)

    st.divider()
    c1,c2 = st.columns(2)
    with c1:
        st.subheader("Failing Parameters (Pareto)")
        par = stats["pareto"]
        if len(par):
            fig = px.bar(par.head(10),
                y=par.columns[0],x="count",orientation="h",text="count",
                color="count",
                color_continuous_scale=[[0,"#f07832"],[1,"#e84060"]])
            fig.update_layout(coloraxis_showscale=False)
            fig.update_traces(textfont=dict(size=11))
            T(fig,300); st.plotly_chart(fig, use_container_width=True)
        else:
            st.success("✅ No non-compliance for current filter.")
    with c2:
        st.subheader("Not-Met by Week & Team")
        if len(nm) and wc in nm.columns and tc in nm.columns:
            pivot = nm.groupby([wc,tc]).size().reset_index(name="count")
            fig2 = px.bar(pivot,x=wc,y="count",color=tc,barmode="stack",text_auto=True,
                color_discrete_sequence=["#3d8ef0","#00c49a","#e84060","#f07832","#e8b832"])
            T(fig2,300); st.plotly_chart(fig2, use_container_width=True)
        else:
            st.info("Not enough data for chart.")

    st.subheader("Not-Met Tickets — click to expand comment")
    if len(nm):
        for _, row in nm.reset_index(drop=True).iterrows():
            ticket  = str(row.get(tkc,"")) if tkc in row.index else "—"
            agent   = str(row.get(ac,""))  if ac  in row.index else "—"
            team    = str(row.get(tc,""))  if tc  in row.index else "—"
            week    = str(row.get(wc,""))  if wc  in row.index else "—"
            param   = str(row.get(pc,""))  if pc  in row.index else "—"
            comment = str(row.get(cc,""))  if cc  in row.index else ""
            with st.expander(f"🔴 {ticket}  ·  {agent}  ({team})  ·  {week}"):
                st.caption(f"**Parameter:** {param}")
                st.warning(f"💬 {comment or 'No comment recorded'}")
    else:
        st.success("✅ No non-compliance records for current filter.")


# ── Engineer Performance ───────────────────────────────────────────────
elif page == "👤  Engineer Performance":
    st.title("Engineer Performance")
    ag = stats["ag"].sort_values("score",ascending=False).reset_index(drop=True)
    perfect = ag[ag["score"]==100]
    attn    = ag[ag["score"]<100].sort_values("score")

    c1,c2,c3,c4 = st.columns(4)
    c1.metric("Engineers",   len(ag))
    c2.metric("Perfect 100%",len(perfect), f"{len(perfect)/len(ag)*100:.0f}%" if len(ag) else "")
    c3.metric("Need Attention",len(attn))
    c4.metric("Avg Score",   f"{ag['score'].mean():.2f}%" if len(ag) else "—")

    st.divider()
    t1,t2,t3 = st.tabs(["📋 All Engineers","🏆 Perfect (100%)","⚠️ Needs Attention"])

    with t1:
        d = ag.copy()
        d.index = d.index + 1
        d["Score"]  = d["score"].apply(lambda s:f"{s:.1f}%")
        d["Status"] = d["score"].apply(slabel)
        st.dataframe(
            d[["agent","team","met","notMet","tickets","Score","Status"]].rename(
                columns={"agent":"Engineer","team":"Team","met":"Met",
                         "notMet":"Not Met","tickets":"Tickets"}),
            use_container_width=True, height=480,
            column_config={"Met":st.column_config.ProgressColumn(
                "Met",min_value=0,max_value=int(ag["met"].max()) if len(ag) else 1,format="%d")})
        st.download_button("⬇ Export CSV", ag.to_csv(index=False),
            "engineer_scores.csv","text/csv")

    with t2:
        cols = st.columns(4)
        for i,(_,row) in enumerate(perfect.iterrows()):
            with cols[i%4]:
                st.markdown(f"""
<div style="background:#111822;border:1px solid rgba(0,196,154,.22);border-radius:10px;
  padding:12px 14px;margin-bottom:9px">
  <div style="font-size:12.5px;font-weight:700;color:#d8e4f4">{row['agent']}</div>
  <div style="font-size:10px;color:#4e607e">{row['team']}</div>
  <div style="font-size:10px;font-family:monospace;color:#00c49a;margin-top:5px">
    100% · {int(row['tickets'])} tickets</div>
</div>""", unsafe_allow_html=True)

    with t3:
        if len(attn):
            d = attn.copy()
            d["Score"]  = d["score"].apply(lambda s:f"{s:.1f}%")
            d["Action"] = d["score"].apply(lambda s:
                "🔴 Urgent coaching" if s<90 else "🟡 Review closure SOP" if s<97 else "🔵 Monitor")
            st.dataframe(d[["agent","team","met","notMet","Score","Action"]].rename(
                columns={"agent":"Engineer","team":"Team","met":"Met",
                         "notMet":"Not Met"}),
                use_container_width=True, hide_index=True)
        else:
            st.success("✅ All engineers at 100%.")

    st.subheader("Score Distribution — Non-Perfect Engineers")
    sub = ag[ag["score"]<100].sort_values("score")
    if len(sub):
        fig = px.bar(sub,x="agent",y="score",
            text=sub["score"].apply(lambda s:f"{s:.1f}%"),
            color="score",
            color_continuous_scale=[[0,"#e84060"],[0.5,"#f07832"],[0.9,"#3d8ef0"],[1,"#00c49a"]])
        fig.update_layout(coloraxis_showscale=False)
        fig.update_traces(textfont=dict(size=9),textposition="outside")
        T(fig,320); fig.update_xaxes(tickangle=45)
        fig.update_yaxes(range=[80,101],ticksuffix="%")
        st.plotly_chart(fig, use_container_width=True)
    else:
        st.info("All engineers at 100% — no distribution chart needed.")


# ── Data Sources ───────────────────────────────────────────────────────
elif page == "📁  Data Sources":
    st.title("Data Sources")
    st.caption("Files loaded from SharePoint folder")

    if using_live:
        st.success(f"🟢 **{len(file_list)} Excel file(s) loaded from SharePoint**")
        for f in file_list:
            st.markdown(f"📄 `{f}`")
    else:
        st.info("📦 Currently using built-in sample data (April 2026, CW14–CW17)")
        st.markdown("""
To connect your SharePoint folder:
1. Open `ecms_audit_dashboard.py` in any text editor
2. Find `SHAREPOINT_FOLDER_URL = ""`
3. Paste your folder's **"Anyone with the link"** share URL
4. Save and redeploy (or restart locally)
        """)

    st.divider()
    st.subheader("How auto-refresh works")
    st.markdown("""
| Action | What happens |
|---|---|
| New Excel file dropped in SharePoint folder | Dashboard picks it up on next refresh |
| Dashboard auto-refresh | Every **5 minutes** (configurable via `REFRESH_EVERY`) |
| Manual refresh | Click **↻ Refresh now** in the sidebar |
| New month's audit added | Just drop the file in the folder — no code changes |

**Required Excel column headers** (each monthly file):

| Column | Example values |
|---|---|
| `Week` | CW14, CW15, CW16 … |
| `Ticket Number` | INC56052293 |
| `Audit Parameter` | Closure Information |
| `Evaluation` | Met / Not Met |
| `Tower` | IMS |
| `Teams` | Workplace, Network, Cloud … |
| `Agent` | Komal Rao |
| `Comments` | New closure template not followed |
    """)

    if len(base_stats["src_files"]) > 0:
        st.subheader("Records per Source File")
        st.dataframe(base_stats["src_files"], use_container_width=True, hide_index=True)


# ── Executive Summary ──────────────────────────────────────────────────
elif page == "📋  Executive Summary":
    st.title("Executive Summary")
    st.caption(f"IMS Tower · Quality Audit · {datetime.now().strftime('%B %Y')}")

    c1,c2,c3,c4 = st.columns(4)
    c1.metric("Overall Score",   f"{stats['overall']:.2f}%")
    c2.metric("Tickets Audited", f"{stats['t_tickets']:,}")
    c3.metric("Engineers",       len(stats["ag"]))
    c4.metric("Non-Compliant",   stats["t_nm"])

    st.divider()
    ag = stats["ag"]; wg = stats["wg"]; tg = stats["tg"]
    perfect_n = len(ag[ag["score"]==100])
    total_eng  = len(ag)
    best_week  = wg.loc[wg["score"].idxmax(),"week"] if len(wg) else "—"
    best_sc    = wg["score"].max() if len(wg) else 0
    best_team  = tg.loc[tg["score"].idxmax(),"team"] if len(tg) else "—"
    best_tsc   = tg["score"].max() if len(tg) else 0
    worst_team = tg.loc[tg["score"].idxmin(),"team"] if len(tg) else "—"
    worst_tsc  = tg["score"].min() if len(tg) else 0
    rc_  = stats["rc"]
    pc   = rc_.get("parameter","Audit Parameter")
    ac   = rc_.get("agent","Agent")
    nm   = stats["nm"]
    top_fail = nm[pc].mode()[0] if pc in nm.columns and len(nm) else "—"
    offenders = nm.groupby(ac).size().reset_index(name="c").nlargest(3,"c") if ac in nm.columns and len(nm) else pd.DataFrame()

    c1,c2 = st.columns(2)
    with c1:
        st.subheader("✅ Strengths")
        items = [
            ("✓", f"{stats['overall']:.2f}% Overall Quality Score",
             f"{stats['t_params']:,} audit parameters evaluated. Only {stats['t_nm']} non-compliances recorded."),
            ("📈", f"Best Week: {best_week} at {best_sc:.2f}%",
             "Clear upward trajectory in quality performance across the review period."),
            ("🏆", f"{best_team} Team Leading at {best_tsc:.1f}%",
             "Top team demonstrates consistent adherence to all audit parameters."),
            ("👥", f"{perfect_n} of {total_eng} Engineers at 100%",
             "Majority of engineers achieved perfect compliance, showing strong team capability."),
        ]
        for icon, title, body in items:
            st.markdown(f"""<div style="display:flex;gap:10px;margin-bottom:11px;background:#0c1118;
  border:1px solid rgba(0,196,154,.14);border-radius:8px;padding:11px">
  <div style="width:28px;height:28px;border-radius:7px;background:rgba(0,196,154,.1);
    color:#00c49a;display:flex;align-items:center;justify-content:center;flex-shrink:0">{icon}</div>
  <div><strong style="color:#d8e4f4;font-size:12.5px">{title}</strong><br>
  <span style="font-size:11px;color:#4e607e;line-height:1.6">{body}</span></div>
</div>""", unsafe_allow_html=True)

    with c2:
        st.subheader("⚠️ Areas for Improvement")
        off_text = (", ".join(f"{r[ac]} ({int(r['c'])} NM)" for _,r in offenders.iterrows())
                    if len(offenders) else "No recurring offenders identified.")
        items2 = [
            ("⚠", f"'{top_fail}' — Top Failure",
             f"All {stats['t_nm']} Not-Met records attributed to: {top_fail}. Systemic gap, not random."),
            ("🔒", f"{worst_team} — Lowest at {worst_tsc:.1f}%",
             "Lowest scoring team requires targeted coaching and structured process review."),
            ("🔁", "Recurring Offenders", off_text),
            ("📋", "Template Adoption Gap",
             "Comments reveal varied failure modes. Standardised closure template workflow is critical."),
        ]
        for icon, title, body in items2:
            st.markdown(f"""<div style="display:flex;gap:10px;margin-bottom:11px;background:#0c1118;
  border:1px solid rgba(232,64,96,.14);border-radius:8px;padding:11px">
  <div style="width:28px;height:28px;border-radius:7px;background:rgba(232,64,96,.1);
    color:#e84060;display:flex;align-items:center;justify-content:center;flex-shrink:0">{icon}</div>
  <div><strong style="color:#d8e4f4;font-size:12.5px">{title}</strong><br>
  <span style="font-size:11px;color:#4e607e;line-height:1.6">{body}</span></div>
</div>""", unsafe_allow_html=True)

    st.subheader("🏅 Recommendations")
    recs = [
        ("#e84060","1","Mandatory Closure Template Refresher",
         "Issue a mandatory SOP refresher to all IMS engineers. Include explicit RCA and preventive measures sections. Schedule within CW18 as urgent."),
        ("#e84060","2","1:1 Coaching — Top Offenders",
         f"Immediate 1:1 coaching for: {off_text}. Focus on closure SOP, close codes, and RCA documentation."),
        ("#e8b832","3",f"Recognise {best_week} Performance",
         f"{best_week} achieved the best score of the review period. Formal acknowledgement reinforces the behaviour."),
        ("#e84060","4",f"{worst_team} Team Structured Review",
         f"Conduct a structured quality review for {worst_team} team. Target 100% in the next review period."),
        ("#3d8ef0","5","Standardise Close Code Policy",
         "Establish a clear close code selection guide integrated into ticket management tooling."),
        ("#00c49a","6","Replicate Best Practices",
         f"Document and share workflows of top-performing engineers. Peer learning accelerates team-wide improvement."),
    ]
    rec_cols = st.columns(3)
    for i,(col_h,num,title,body) in enumerate(recs):
        with rec_cols[i%3]:
            st.markdown(f"""<div style="background:#111822;border:1px solid rgba(80,110,180,.14);
  border-radius:10px;padding:14px;margin-bottom:10px">
  <div style="width:22px;height:22px;border-radius:50%;background:rgba(80,110,180,.15);
    color:{col_h};display:inline-flex;align-items:center;justify-content:center;
    font-size:11px;font-weight:700;margin-bottom:8px">{num}</div>
  <div style="font-size:12.5px;font-weight:600;color:#d8e4f4;margin-bottom:5px">{title}</div>
  <div style="font-size:11px;color:#4e607e;line-height:1.6">{body}</div>
</div>""", unsafe_allow_html=True)

    st.divider()
    # Weekly trend chips
    chips = ""
    prev = None
    for _,row in wg.iterrows():
        s = row["score"]
        arrow = (" ↑" if s>prev else " ↓" if s<prev else "") if prev is not None else ""
        color = "#00c49a" if "↑" in arrow else "#e84060" if "↓" in arrow else "#4e607e"
        chips += f'<span style="font-size:11px;font-family:monospace;padding:3px 9px;border-radius:4px;border:1px solid rgba(80,110,180,.18);color:{color};margin-right:6px">{row["week"]} → {s:.2f}%{arrow}</span>'
        prev = s
    st.markdown(chips, unsafe_allow_html=True)
    st.caption(f"Generated: {datetime.now().strftime('%d %b %Y  %H:%M')}")


# ── Footer ─────────────────────────────────────────────────────────────
st.divider()
st.markdown(
    f"<div style='text-align:center;font-size:10px;color:#4e607e;padding:2px'>"
    f"ECMS Audit Dashboard &nbsp;·&nbsp; IMS Tower &nbsp;·&nbsp; "
    f"{stats['t_tickets']} tickets · {stats['t_params']:,} parameters · "
    f"{len(stats['ag'])} engineers &nbsp;·&nbsp; "
    f"{'🟢 Live · ' + str(len(file_list)) + ' file(s)' if using_live else '📦 Sample data'}"
    f"</div>",
    unsafe_allow_html=True,
)
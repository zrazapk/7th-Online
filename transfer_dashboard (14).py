"""
Transfer Dashboard (web)

Reads the latest "Transfer_Lookup_*.xlsx" (output of Ming_file_lookup.py) from a fixed
folder and shows it as a web dashboard that anyone on the network can open in a browser.
Tab 1 = transfers overview, Tab 2 = lost sale analysis, Tab 3 = sales at the From store of the
NOT dispatched rows (tabs 2 and 3 need the sales columns made by Ming_file_lookup.py when a sales file was given).

Install (one time):  pip install streamlit pandas openpyxl
Run:
    streamlit run transfer_dashboard.py --server.address 0.0.0.0 --server.port 8501
Open (from any PC on the network):  http://<this-pc-ip>:8501

Settings (environment variables, optional):
    DASH_DATA_DIR   folder that contains the Transfer_Lookup_*.xlsx files
    DASH_USER       login user name (default: zohaib.raza)
    DASH_PASSWORD   login password (default: 7thonline)
"""
import io
import os
import re
from datetime import datetime
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

# ---------------------------------------------------------------- settings
DATA_DIR = Path(os.environ.get("DASH_DATA_DIR", str(Path(__file__).parent / "data")))
BANNER = Path(__file__).parent / "banner.png"   # put banner.png in the same folder as this script
FILE_PATTERN = "*Transfer_Lookup_*.xlsx"   # newest matching file is shown
SHEET = "Result"
USER_NAME = os.environ.get("DASH_USER", "zohaib.raza")
PASSWORD = os.environ.get("DASH_PASSWORD", "7thonline")

STATUS_NOT_DISPATCHED = "Not dispatched"
STATUS_PENDING = "Pending (in transit)"
STATUS_PARTIAL = "Partly received"
STATUS_RECEIVED = "Received"

st.set_page_config(page_title="MM- 7th Online Monitoring", page_icon="📦", layout="wide")

st.markdown("""
<style>
.block-container {padding-top: 1.4rem; max-width: 1500px;}
.hero {background: linear-gradient(120deg, #4f46e5 0%, #7c3aed 50%, #db2777 100%);
       padding: 22px 28px; border-radius: 18px; color: #fff; margin-bottom: 14px;
       box-shadow: 0 10px 30px rgba(79,70,229,.30);}
[data-testid="stImage"] img {border-radius: 18px; box-shadow: 0 10px 30px rgba(0,0,0,.18);}
.hero-flex {display: flex; align-items: center; justify-content: space-between; gap: 18px; padding: 14px 24px;}
.hero-flex h1 {font-size: clamp(1.15rem, 2.3vw, 1.9rem);}
.hero-img {height: 96px; max-width: 40%; object-fit: cover; border-radius: 12px; box-shadow: 0 6px 18px rgba(0,0,0,.25);}
@media (max-width: 760px) {.hero-flex {flex-direction: column; text-align: center;} .hero-img {max-width: 100%; height: auto;}}
.hero h1 {margin: 0; font-size: 1.9rem; font-weight: 800; letter-spacing: .3px; color: #fff;}
.hero p {margin: 4px 0 0 0; opacity: .9; font-size: .92rem;}
[data-testid="stMetric"] {background: linear-gradient(145deg, rgba(99,102,241,.10), rgba(236,72,153,.06));
       border: 1px solid rgba(99,102,241,.25); border-left: 5px solid #6366f1;
       padding: 14px 16px; border-radius: 14px; box-shadow: 0 4px 14px rgba(0,0,0,.06);
       transition: transform .15s ease, box-shadow .15s ease;}
[data-testid="stMetric"]:hover {transform: translateY(-3px); box-shadow: 0 10px 22px rgba(99,102,241,.22);}
[data-testid="stMetricValue"] {font-weight: 800;}
[data-testid="stMetricLabel"] p {font-weight: 600; text-transform: uppercase; font-size: .72rem; letter-spacing: .6px; opacity: .8;}
.stTabs [data-baseweb="tab-list"] {gap: 8px;}
.stTabs [data-baseweb="tab"] {border-radius: 999px; padding: 8px 18px; background: rgba(99,102,241,.08); font-weight: 600;}
.stTabs [aria-selected="true"] {background: linear-gradient(90deg, #6366f1, #8b5cf6); color: #fff !important;}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {display: none;}
[data-testid="stSidebar"] {border-right: 1px solid rgba(99,102,241,.25);}
[data-testid="stSidebar"] h2 {background: linear-gradient(90deg, #6366f1, #db2777); -webkit-background-clip: text;
       -webkit-text-fill-color: transparent; font-weight: 800;}
.stButton > button, .stDownloadButton > button {border-radius: 10px; font-weight: 600;
       border: 1px solid rgba(99,102,241,.5);}
.stButton > button:hover, .stDownloadButton > button:hover {background: #6366f1; color: #fff; border-color: #6366f1;}
[data-testid="stDataFrame"] {border-radius: 12px; overflow: hidden; box-shadow: 0 4px 14px rgba(0,0,0,.06);}
h3 {font-weight: 700;}
</style>
""", unsafe_allow_html=True)


# ---------------------------------------------------------------- helpers
def clean(h):
    return re.sub(r"\s+", " ", str(h)).strip()


def latest_file():
    if not DATA_DIR.exists():
        return None
    files = [p for p in DATA_DIR.glob(FILE_PATTERN) if not p.name.startswith("~$")]
    return max(files, key=lambda p: p.stat().st_mtime) if files else None


@st.cache_data(show_spinner="Loading data ...")
def load(source, mtime):
    """`mtime` is only here so the cache refreshes when the file changes."""
    with pd.ExcelFile(source) as xl:
        df = xl.parse(pick_sheet(xl.sheet_names))
    df.columns = [clean(c) for c in df.columns]
    return prepare(df)


def pick_sheet(names):
    """Use the 'Result' sheet; if it is missing, find a sheet that has the lookup columns."""
    for n in names:
        if n.strip().lower() == SHEET.lower():
            return n
    return names[0]


def parse_dates(series):
    """Real Excel dates, 2026-10-19 (year first) and 19/10/2026 (day first) all work."""
    txt = series.astype(str).str.strip()
    iso = txt.str.match(r"^\d{4}-\d{2}-\d{2}")
    out = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    if iso.any():
        out[iso] = pd.to_datetime(txt[iso], errors="coerce")
    if (~iso).any():
        out[~iso] = pd.to_datetime(txt[~iso], dayfirst=True, errors="coerce")
    return out.dt.normalize()


def num(series):
    return pd.to_numeric(series, errors="coerce")


def prepare(df):
    for c in ("Transfer Units", "Dispatch Qty", "Received Qty"):
        if c not in df.columns:
            raise ValueError(f"Column '{c}' not found. Is this a Transfer_Lookup file?")
    df["Planned"] = pd.to_numeric(df["Transfer Units"], errors="coerce").fillna(0)
    dispatched_raw = pd.to_numeric(df["Dispatch Qty"], errors="coerce")
    df["Dispatched"] = dispatched_raw.fillna(0)
    df["Received"] = pd.to_numeric(df["Received Qty"], errors="coerce").fillna(0)
    df["Pending"] = (df["Dispatched"] - df["Received"]).clip(lower=0)
    df["Not Dispatched"] = (df["Planned"] - df["Dispatched"]).clip(lower=0)

    status = pd.Series(STATUS_PENDING, index=df.index)
    status[df["Received"] >= df["Dispatched"]] = STATUS_RECEIVED
    status[(df["Received"] > 0) & (df["Received"] < df["Dispatched"])] = STATUS_PARTIAL
    status[dispatched_raw.isna()] = STATUS_NOT_DISPATCHED
    df["Status"] = status

    for c in ("UPC", "From Door", "To Door"):
        if c in df.columns:
            df[c] = df[c].astype(str)
    if "Voucher No" in df.columns:
        df["Voucher No"] = df["Voucher No"].fillna("").astype(str).str.replace(r"\.0+$", "", regex=True)

    # planned / shuffling date column (name can differ between lookup versions)
    pcol = next((c for c in df.columns if c.lower() in
                 ("planned date", "plan date", "shuffling date", "shuffle date", "planned shuffling date")), None)
    if pcol is None:
        pcol = next((c for c in df.columns if "shuffl" in c.lower() or "planned date" in c.lower()), None)
    if pcol is None and "Sales After Date" in df.columns:
        pcol = "Sales After Date"
    if pcol:
        df["Plan Date"] = parse_dates(df[pcol]).dt.strftime("%Y-%m-%d")

    # ---- lost sale columns (only when the lookup was run with a sales file) ----
    if all(c in df.columns for c in ("Lost Sale Covered Qty", "Covered Sale Value", "Sold Qty (To Store)")):
        df["Covered Qty"] = num(df["Lost Sale Covered Qty"]).fillna(0)
        df["Covered Value"] = num(df["Covered Sale Value"]).fillna(0)
        df["Sold Qty"] = num(df["Sold Qty (To Store)"])
        df["Lost Qty"] = num(df["Sold Beyond Inventory"]).fillna(0) if "Sold Beyond Inventory" in df.columns else 0
        for c in ("Sale Value", "Unit Sale Price", "Orig Value", "Inventory (To Door)", "Inventory + Received"):
            if c in df.columns:
                df[c] = num(df[c])
        for c in ("Lost Sale Covered", "Sales Check", "Lost Sale Note"):
            if c in df.columns:
                df[c] = df[c].fillna("").astype(str)
        key = df["Sales Key"].astype(str) if "Sales Key" in df.columns else df["To Door"] + "-" + df["UPC"]
        cut = df["Sales After Date"].astype(str) if "Sales After Date" in df.columns else ""
        df["_grp"] = key + "|" + cut      # one To store + UPC + transfer date = one group

    # ---- not dispatched: sales at the FROM store after the planned date ----
    if all(c in df.columns for c in ("Sold Qty (From Store)", "Sale Value (From Store)")):
        df["Sold Qty (From)"] = num(df["Sold Qty (From Store)"]).fillna(0)
        df["Sale Value (From)"] = num(df["Sale Value (From Store)"]).fillna(0)
        nkey = df["From Sales Key"].astype(str) if "From Sales Key" in df.columns else df["From Door"] + "-" + df["UPC"]
        df["_ntgrp"] = nkey               # one From store + UPC = one group (earliest planned date is used)
    return df


def has_sales(df):
    return "_grp" in df.columns


def has_nt(df):
    return "_ntgrp" in df.columns


def nt_groups(f):
    """Not dispatched rows, one row per From store + UPC so the same sale is not added twice."""
    s = f[f["Not Dispatched"] > 0]      # same rows as the Transfers tab "Not dispatched" (planned - dispatched)
    if "From Sales After Date" in s.columns:      # the date the From store sales start from (earliest planned date)
        s = s.assign(**{"Plan Date": parse_dates(s["From Sales After Date"]).dt.strftime("%Y-%m-%d")})
    first = [c for c in ("Region (From Door)", "City (From Door)", "From Door Name", "Class", "Subclass", "UPC",
                         "Plan Date") if c in s.columns]
    agg = {c: "first" for c in first}
    agg.update({"Sold Qty (From)": "first", "Sale Value (From)": "first", "Not Dispatched": "sum"})
    return s.groupby("_ntgrp").agg(agg)


def nt_table(g, dim):
    """Not dispatched qty vs what sold at the From store, per group."""
    t = g.groupby(dim)[["Not Dispatched", "Sold Qty (From)", "Sale Value (From)"]].sum()
    t["Sold % of Not Dispatched"] = (t["Sold Qty (From)"] / t["Not Dispatched"].where(t["Not Dispatched"] > 0) * 100).round(1)
    return t


def lost_groups(f):
    """One row per To store + UPC (+ transfer date) that had sales, so repeated values are not added twice."""
    s = f[f["Sold Qty"].fillna(0) > 0]
    first = [c for c in ("Region (To Door)", "City (To Door)", "To Door Name", "Class", "Subclass", "UPC",
                         "Plan Date", "Sale Value", "Sales Check") if c in s.columns]
    agg = {c: "first" for c in first}
    agg.update({"Sold Qty": "first", "Lost Qty": "first", "Covered Qty": "sum", "Covered Value": "sum"})
    g = s.groupby("_grp").agg(agg)
    g["Not Covered Qty"] = (g["Lost Qty"] - g["Covered Qty"]).clip(lower=0)
    return g

FLOW_COLORS = {"Planned": "#94a3b8", "Dispatched": "#6366f1", "Received": "#10b981"}
STATUS_COLORS = {STATUS_RECEIVED: "#10b981", STATUS_PARTIAL: "#eab308",
                 STATUS_PENDING: "#f97316", STATUS_NOT_DISPATCHED: "#ef4444"}


def line_chart(data, colors, height=380):
    """Grouped bar chart (name kept so the calls stay the same). Every x label is shown."""
    d = data.reset_index()
    d.columns = ["Group"] + list(d.columns[1:])
    long = d.melt("Group", var_name="Metric", value_name="Units")
    n = max(len(data.index), 1)
    chart = alt.Chart(long).mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4).encode(
        x=alt.X("Group:N", sort=[str(i) for i in data.index], title=None,
                axis=alt.Axis(labelAngle=-40, labelOverlap=False, labelLimit=220)),
        xOffset=alt.XOffset("Metric:N"),
        y=alt.Y("Units:Q", title=None, axis=alt.Axis(format=",.0f")),
        color=alt.Color("Metric:N", legend=alt.Legend(orient="top", title=None),
                        scale=alt.Scale(domain=list(colors), range=list(colors.values()))),
        tooltip=["Group", "Metric", alt.Tooltip("Units:Q", format=",.0f")],
    ).properties(height=height, width=max(700, n * 90))
    st.altair_chart(chart, use_container_width=(n <= 8))


def date_label(idx):
    return [pd.Timestamp(d).strftime("%d %b %y") for d in idx]


GROUP_OPTS = {"Planned date": "Plan Date", "Store": "To Door Name", "Region": "Region (To Door)",
              "City": "City (To Door)", "Class": "Class", "Subclass": "Subclass", "UPC": "UPC"}


def cover_table(f, g, dim):
    """Transfer qty (planned, from all filtered rows) vs lost sale covered qty (from groups with sales)."""
    t = f.groupby(dim)[["Planned", "Received"]].sum().rename(columns={"Planned": "Transfer Qty", "Received": "Received Qty"})
    c = g.groupby(dim)[["Covered Qty", "Covered Value"]].sum()
    cv = pd.concat([t, c], axis=1).fillna(0)
    cv["Cover %"] = (cv["Covered Qty"] / cv["Transfer Qty"].where(cv["Transfer Qty"] > 0) * 100).round(1)
    return cv


def top_bar(d, val_col, tip_cols, color="#10b981"):
    """Horizontal top-15 bar. `d` is indexed by the group name and already sorted."""
    d = d.head(15).reset_index()
    d = d.rename(columns={d.columns[0]: "Name"})
    st.altair_chart(
        alt.Chart(d).mark_bar(cornerRadiusEnd=6, color=color).encode(
            y=alt.Y("Name:N", sort="-x", title=None, axis=alt.Axis(labelLimit=260)),
            x=alt.X(f"{val_col}:Q", title=f"{val_col} (top 15)", axis=alt.Axis(format=",.0f")),
            tooltip=["Name"] + [alt.Tooltip(f"{c}:Q", format=",.0f") for c in tip_cols],
        ).properties(height=max(260, 28 * len(d))),
        use_container_width=True)


QTY_COLS = {"Planned", "Dispatched", "Received", "Pending", "Not Dispatched", "Transfer Qty", "Received Qty", "Covered Qty",
            "Covered Value", "Sold Qty", "Lost Qty", "Inventory (To Door)", "Inventory + Received",
            "Sale Value", "Orig Value", "Sold Qty (From)", "Sale Value (From)"}


def fmt_df(df):
    """Show quantity / value columns with thousands separators (1,234,567); codes and UPCs stay untouched."""
    fm = {}
    for c in df.columns:
        if c in QTY_COLS and pd.api.types.is_numeric_dtype(df[c]):
            col = df[c].dropna()
            fm[c] = "{:,.2f}" if len(col) and (col % 1 != 0).any() else "{:,.0f}"
    return df.style.format(fm, na_rep="")


PCT = st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100)


_ST_VER = tuple(int(x) for x in re.findall(r"\d+", st.__version__)[:2])


def show_df(df, column_config=None, **kw):
    """st.dataframe with thousands separators on quantity / value columns.
    New Streamlit: native column format (fast, works for any table size).
    Old Streamlit: pandas Styler (limit raised so big tables do not crash)."""
    cfg = dict(column_config or {})
    if _ST_VER >= (1, 43):
        for c in df.columns:
            if c in QTY_COLS and c not in cfg and pd.api.types.is_numeric_dtype(df[c]):
                cfg[c] = st.column_config.NumberColumn(format="localized")
        st.dataframe(df, column_config=cfg, **kw)
    else:
        pd.set_option("styler.render.max_elements", max(int(df.size), 262144))
        st.dataframe(fmt_df(df), column_config=cfg, **kw)


def to_excel_bytes(df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name="Filtered")
    return buf.getvalue()


def sidebar_filter(df, label, col):
    if col not in df.columns:
        return df
    options = sorted(o for o in df[col].dropna().astype(str).unique() if o != "")
    chosen = st.sidebar.multiselect(label, options)
    return df[df[col].astype(str).isin(chosen)] if chosen else df


def summary(df, by):
    g = df.groupby(by)[["Planned", "Dispatched", "Received", "Pending"]].sum()
    return g.sort_values("Planned", ascending=False)


# ---------------------------------------------------------------- password
@st.cache_resource
def banner_b64():
    """Small base64 copy of the banner so the header scales with the screen."""
    import base64
    if not BANNER.exists():
        return ""
    try:
        from PIL import Image
        im = Image.open(BANNER).convert("RGB")
        im.thumbnail((720, 280))
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=85)
        return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()
    except Exception:
        return "data:image/png;base64," + base64.b64encode(BANNER.read_bytes()).decode()


def do_login():
    ok = (st.session_state.get("login_user", "").strip().lower() == USER_NAME.lower()
          and st.session_state.get("login_pw", "") == PASSWORD)
    st.session_state["ok"] = ok
    st.session_state["login_err"] = not ok
    if ok:
        st.session_state["user"] = USER_NAME


# everything on the login page lives in ONE placeholder, so nothing of it is left on screen after login
login_ph = st.empty()
if PASSWORD and not st.session_state.get("ok"):
    with login_ph.container():
        _, mid, _ = st.columns([1, 1.4, 1])
        with mid:
            st.markdown('<div class="hero" style="text-align:center"><h1>📦 MM- 7th Online Monitoring</h1>'
                        '<p>Please sign in to continue</p></div>', unsafe_allow_html=True)
            if banner_b64():
                st.markdown(f'<img src="{banner_b64()}" style="width:100%;border-radius:14px;margin-bottom:10px">',
                            unsafe_allow_html=True)
            with st.form("login"):
                st.text_input("User", placeholder="User name", key="login_user")
                st.text_input("Password", type="password", placeholder="Password", key="login_pw")
                st.form_submit_button("🔐 Login", use_container_width=True, on_click=do_login)
            if st.session_state.get("login_err"):
                st.error("Wrong user name or password.")
    st.stop()

# ---------------------------------------------------------------- data
_img = banner_b64()
st.markdown(
    '<div class="hero hero-flex"><div><h1>📦 MM- 7th Online Monitoring</h1>'
    '<p>Planned vs dispatched vs received &nbsp;•&nbsp; Lost sale analysis &nbsp;•&nbsp; Live from the latest lookup file</p></div>'
    + (f'<img class="hero-img" src="{_img}">' if _img else "") + '</div>',
    unsafe_allow_html=True)

path = latest_file()
uploaded = None
if path is None:
    st.warning(f"No file matching {FILE_PATTERN} found in {DATA_DIR}. You can upload one below.")
    uploaded = st.file_uploader("Transfer_Lookup Excel file", type=["xlsx"])
    if uploaded is None:
        st.stop()
    try:
        df = load(uploaded, uploaded.name)
    except Exception as e:
        st.error(f"Could not read {uploaded.name}: {e}")
        st.stop()
    st.caption(f"File: {uploaded.name} (uploaded)")
else:
    mtime = path.stat().st_mtime
    try:
        df = load(str(path), mtime)
    except Exception as e:
        st.error(f"Could not read {path.name}: {e}")
        st.caption(f"Folder: {DATA_DIR}  |  The newest file matching {FILE_PATTERN} is used. "
                   "It must be the output of Ming_file_lookup (sheet 'Result').")
        st.stop()
    st.caption(f"File: {path.name}  |  last updated: {datetime.fromtimestamp(mtime):%Y-%m-%d %H:%M}")

if PASSWORD:
    st.sidebar.markdown(f"👤 **{st.session_state.get('user', USER_NAME)}**")
    if st.sidebar.button("🚪 Logout"):
        st.session_state.clear()
        st.rerun()

if st.sidebar.button("🔄 Refresh data"):
    st.cache_data.clear()
    st.rerun()

# ---------------------------------------------------------------- filters
st.sidebar.header("Filters")
f = df
f = sidebar_filter(f, "Region (To Door)", "Region (To Door)")
f = sidebar_filter(f, "City (To Door)", "City (To Door)")
f = sidebar_filter(f, "From Store", "From Door Name")
f = sidebar_filter(f, "To Store", "To Door Name")
f = sidebar_filter(f, "Class", "Class")
f = sidebar_filter(f, "Subclass", "Subclass")
f = sidebar_filter(f, "Status", "Status")

# Shuffling / planned date filter (sidebar -> applies to both Transfers and Lost sale analysis)
if "Plan Date" in df.columns:
    _dates = sorted(df["Plan Date"].dropna().unique())
    _sel = st.sidebar.multiselect("Shuffling / Planned date", _dates, key="plan_dates",
                                  format_func=lambda d: pd.Timestamp(d).strftime("%d %b %y"))
    if _sel:
        f = f[f["Plan Date"].isin(_sel)]
else:
    st.sidebar.warning("Planned / shuffling date column not found in this file.")
f = sidebar_filter(f, "Lost sale covered", "Lost Sale Covered")
f = sidebar_filter(f, "Sales check", "Sales Check")
st.sidebar.caption(f"{len(f):,} of {len(df):,} rows")

tab_over, tab_lost, tab_nt = st.tabs(["📦 Transfers", "🛒 Lost sale analysis", "🚫 Not dispatched sales"])

with tab_over:
    # ---------------------------------------------------------------- KPIs
    planned, dispatched, received = f["Planned"].sum(), f["Dispatched"].sum(), f["Received"].sum()
    pending, not_disp = f["Pending"].sum(), f["Not Dispatched"].sum()
    rate = (received / dispatched * 100) if dispatched else 0

    k = st.columns(5)
    k[0].metric("Planned units", f"{planned:,.0f}")
    k[1].metric("Dispatched", f"{dispatched:,.0f}", f"{dispatched / planned * 100:.0f}% of planned" if planned else None)
    k[2].metric("Received", f"{received:,.0f}", f"{rate:.0f}% of dispatched")
    k[3].metric("Pending in transit", f"{pending:,.0f}")
    k[4].metric("Not dispatched", f"{not_disp:,.0f}")

    pc1, pc2 = st.columns(2)
    pc1.caption(f"Dispatched vs planned: {dispatched / planned * 100 if planned else 0:.0f}%")
    pc1.progress(min(dispatched / planned, 1.0) if planned else 0.0)
    pc2.caption(f"Received vs dispatched: {rate:.0f}%")
    pc2.progress(min(received / dispatched, 1.0) if dispatched else 0.0)

    # ---------------------------------------------------------------- charts
    tabs = st.tabs(["By planned date", "By region (To)", "By class", "Top 15 stores (pending)", "Status"])
    with tabs[0]:
        if "Plan Date" in f.columns and f["Plan Date"].notna().any():
            t = summary(f.dropna(subset=["Plan Date"]), "Plan Date").sort_index()
            t.index = date_label(t.index)
            line_chart(t[["Planned", "Dispatched", "Received"]], FLOW_COLORS)
        else:
            st.info("No planned date available.")
    with tabs[1]:
        if "Region (To Door)" in f.columns:
            line_chart(summary(f, "Region (To Door)")[["Planned", "Dispatched", "Received"]], FLOW_COLORS)
    with tabs[2]:
        if "Class" in f.columns:
            line_chart(summary(f, "Class")[["Planned", "Dispatched", "Received"]], FLOW_COLORS)
    with tabs[3]:
        if "To Door Name" in f.columns:
            top = f.groupby("To Door Name")["Pending"].sum().sort_values(ascending=False).head(15)
            d = top.reset_index()
            d.columns = ["Store", "Pending"]
            st.altair_chart(
                alt.Chart(d).mark_bar(cornerRadiusEnd=6, color="#f59e0b").encode(
                    y=alt.Y("Store:N", sort="-x", title=None), x=alt.X("Pending:Q", title=None, axis=alt.Axis(format=",.0f")),
                    tooltip=["Store", alt.Tooltip("Pending:Q", format=",.0f")]).properties(height=420),
                use_container_width=True)
    with tabs[4]:
        d = f.groupby("Status")["Planned"].sum().reset_index()
        d.columns = ["Status", "Units"]
        st.altair_chart(
            alt.Chart(d).mark_arc(innerRadius=80, outerRadius=150).encode(
                theta="Units:Q",
                color=alt.Color("Status:N", legend=alt.Legend(orient="right", title=None),
                                scale=alt.Scale(domain=list(STATUS_COLORS), range=list(STATUS_COLORS.values()))),
                tooltip=["Status", alt.Tooltip("Units:Q", format=",.0f")]).properties(height=340),
            use_container_width=True)

    # ---------------------------------------------------------------- table
    st.subheader("Details")
    cols = [c for c in ["Class", "Subclass", "Style#", "Color Code", "Size Code", "UPC",
                        "From Door Name", "To Door Name", "Planned", "Dispatched", "Received",
                        "Pending", "Voucher No", "Status"] if c in f.columns]
    _icons = {STATUS_RECEIVED: "🟢 ", STATUS_PARTIAL: "🟡 ", STATUS_PENDING: "🟠 ", STATUS_NOT_DISPATCHED: "🔴 "}
    show = f[cols].copy()
    if "Status" in show.columns:
        show["Status"] = show["Status"].map(lambda x: _icons.get(x, "") + str(x))
    show_df(show, hide_index=True, height=480, use_container_width=True)

    d1, d2, _ = st.columns([1, 1, 6])
    d1.download_button("⬇ CSV", f[cols].to_csv(index=False).encode("utf-8-sig"),
                       "transfer_filtered.csv", "text/csv", key="over_csv")
    d2.download_button("⬇ Excel", to_excel_bytes(f[cols]), "transfer_filtered.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="over_xlsx")


# ================================================================ lost sale analysis
NO_SALES_MSG = ("This file has no sales columns. Run Ming_file_lookup with the sales file (File 3) "
                "and the lost sale analysis will appear here.")

with tab_lost:
    if not has_sales(f):
        st.info(NO_SALES_MSG)
    else:
        g = lost_groups(f)
        transfer_qty = f["Planned"].sum()
        recv_qty = f["Received"].sum()
        cov_qty, cov_val = g["Covered Qty"].sum(), g["Covered Value"].sum()
        cov_pct = (cov_qty / transfer_qty * 100) if transfer_qty else 0

        k = st.columns(5)
        k[0].metric("Transfer qty (planned)", f"{transfer_qty:,.0f}",
                    help="Units being transferred to the stores as per the planned shuffling dates")
        k[1].metric("Received qty", f"{recv_qty:,.0f}",
                    f"{recv_qty / transfer_qty * 100:.0f}% of transfer qty" if transfer_qty else None,
                    help="Units of these transfers already received (OK) at the To store")
        k[2].metric("Lost sale covered qty", f"{cov_qty:,.0f}")
        k[3].metric("% covered", f"{cov_pct:.1f}%", help="Lost sale covered qty / transfer qty")
        k[4].metric("Covered sale value", f"{cov_val:,.0f}")

        LOST_COLORS = {"Transfer Qty": "#6366f1", "Received Qty": "#f59e0b", "Covered Qty": "#10b981"}
        pct_cfg = {"Cover %": PCT}
        lt = st.tabs(["By planned date", "By region (To)"])
        with lt[0]:
            if "Plan Date" in f.columns and f["Plan Date"].notna().any():
                t = cover_table(f.dropna(subset=["Plan Date"]), g.dropna(subset=["Plan Date"]), "Plan Date").sort_index()
                ch = t[["Transfer Qty", "Received Qty", "Covered Qty"]].copy()
                ch.index = date_label(ch.index)
                line_chart(ch, LOST_COLORS)
                show_df(t.reset_index().rename(columns={"Plan Date": "Planned date"}), hide_index=True,
                             use_container_width=True, column_config=pct_cfg)
            else:
                st.info("No planned date available.")
        with lt[1]:
            if "Region (To Door)" in g.columns and "Region (To Door)" in f.columns:
                t = cover_table(f, g, "Region (To Door)").sort_values("Transfer Qty", ascending=False)
                line_chart(t[["Transfer Qty", "Received Qty", "Covered Qty"]], LOST_COLORS)
                show_df(t.reset_index().rename(columns={"Region (To Door)": "Region"}), hide_index=True,
                             use_container_width=True, column_config=pct_cfg)

        st.subheader("🏆 Where most lost sale was covered")
        opts = {k_: v for k_, v in GROUP_OPTS.items() if v in g.columns and v in f.columns}
        by = st.radio("Group by", list(opts), horizontal=True, key="cov_by")
        cv = cover_table(f, g, opts[by])
        cv = cv[cv["Covered Qty"] > 0]
        if cv.empty:
            st.info("No lost sale has been covered for the current filters.")
        else:
            top_bar(cv.sort_values("Covered Qty", ascending=False), "Covered Qty",
                    ["Transfer Qty", "Received Qty", "Covered Qty", "Covered Value"])
            tbl = cv.sort_index() if by == "Planned date" else cv.sort_values("Covered Qty", ascending=False)
            show_df(tbl.reset_index().rename(columns={opts[by]: by}), hide_index=True, height=340,
                         use_container_width=True, column_config=pct_cfg)

        st.subheader("Details")
        rows = f[f["Sold Qty"].fillna(0) != 0]
        dcols = [c for c in ["To Door Name", "UPC", "Plan Date", "Inventory (To Door)", "Received", "Sold Qty",
                             "Covered Qty", "Covered Value", "Lost Sale Covered", "Sales Check"] if c in rows.columns]
        show_df(rows[dcols], hide_index=True, height=380)
        e1, e2, _ = st.columns([1, 1, 6])
        e1.download_button("⬇ CSV", rows[dcols].to_csv(index=False).encode("utf-8-sig"),
                           "lost_sale_filtered.csv", "text/csv", key="lost_csv")
        e2.download_button("⬇ Excel", to_excel_bytes(rows[dcols]), "lost_sale_filtered.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="lost_xlsx")


# ================================================================ not dispatched: sales at the From store
NT_MSG = ("This file has no 'Sold Qty (From Store)' / 'Sale Value (From Store)' columns. Run the latest "
          "Ming_file_lookup with the sales file (File 3) and this tab will fill.")

with tab_nt:
    if not has_nt(f):
        st.info(NT_MSG)
    else:
        ng = nt_groups(f)
        if ng.empty:
            st.info("No not dispatched units for the current filters.")
        else:
            nd_qty = ng["Not Dispatched"].sum()
            sold_qty, sold_val = ng["Sold Qty (From)"].sum(), ng["Sale Value (From)"].sum()
            k = st.columns(4)
            k[0].metric("Not dispatched qty", f"{nd_qty:,.0f}",
                        help="Planned minus dispatched units (same as the Transfers tab)")
            k[1].metric("Sold at From store (qty)", f"{sold_qty:,.0f}",
                        help="Sales of the UPC at the From store after the planned shuffling date")
            k[2].metric("Sold at From store (value)", f"{sold_val:,.0f}")
            k[3].metric("From store + UPC with sale", f"{int((ng['Sold Qty (From)'] != 0).sum()):,}")

            NT_COLORS = {"Not Dispatched": "#ef4444", "Sold Qty (From)": "#10b981"}
            pct_nt = {"Sold % of Not Dispatched": st.column_config.NumberColumn(format="%.1f%%")}
            nt_opts = {"Planned date": "Plan Date", "From store": "From Door Name",
                       "From region": "Region (From Door)", "From city": "City (From Door)",
                       "Class": "Class", "Subclass": "Subclass", "UPC": "UPC"}
            nt_opts = {k_: v for k_, v in nt_opts.items() if v in ng.columns}
            nby = st.radio("Group by", list(nt_opts), horizontal=True, key="nt_by")
            t = nt_table(ng.dropna(subset=[nt_opts[nby]]), nt_opts[nby])
            if nby == "Planned date":
                t = t.sort_index()
                ch = t[["Not Dispatched", "Sold Qty (From)"]].copy()
                ch.index = date_label(ch.index)
                line_chart(ch, NT_COLORS)
            else:
                t = t.sort_values("Sold Qty (From)", ascending=False)
                top_bar(t[t["Sold Qty (From)"] > 0], "Sold Qty (From)",
                        ["Not Dispatched", "Sold Qty (From)", "Sale Value (From)"], color="#ef4444")
            show_df(t.reset_index().rename(columns={nt_opts[nby]: nby}), hide_index=True, height=340,
                    use_container_width=True, column_config=pct_nt)

            st.subheader("Details")
            nrows = f[(f["Not Dispatched"] > 0) & (f["Sold Qty (From)"] != 0)]
            ncols = [c for c in ["From Door Name", "To Door Name", "UPC", "Plan Date", "Not Dispatched",
                                 "Sold Qty (From)", "Sale Value (From)"] if c in nrows.columns]
            st.caption("Sold qty / value are at the From store (UPC level); if one From store + UPC has several "
                       "not dispatched rows, the same sale shows on each row but is counted once in the totals above.")
            show_df(nrows[ncols], hide_index=True, height=380, use_container_width=True)
            n1, n2, _ = st.columns([1, 1, 6])
            n1.download_button("⬇ CSV", nrows[ncols].to_csv(index=False).encode("utf-8-sig"),
                               "not_dispatched_sales.csv", "text/csv", key="nt_csv")
            n2.download_button("⬇ Excel", to_excel_bytes(nrows[ncols]), "not_dispatched_sales.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="nt_xlsx")

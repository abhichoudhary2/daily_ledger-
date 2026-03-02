import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
import pandas as pd
import numpy as np
from datetime import datetime

st.set_page_config(page_title="GemStock", layout="wide", page_icon="💎", initial_sidebar_state="collapsed")

SPANS = "".join(["<span></span>"] * 200)

# ─────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────
STOCK_FILE = "READY_STOCK_AND_INTRANSIT_STOCK.xlsx"
LEDGER_FILE = "Daily_Ledger.xlsx"
VALID_USERS = {"admin": "gemstock123", "abhi": "abhi@2026"}

META = {
    "CZ": {"icon": "💎", "full": "Cubic Zirconia"},
    "POTA": {"icon": "🌿", "full": "Pota Glass"},
    "MONALISA": {"icon": "🔮", "full": "Monalisa Glass"},
    "OSP": {"icon": "✦", "full": "One Side Cut"},
}

# ─────────────────────────────────────────────────────────────
# CSS
# ─────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Quicksand:wght@400;500;600;700&family=Cormorant+Garamond:wght@400;700&family=DM+Mono:wght@400;500&display=swap');

* { margin: 0; padding: 0; box-sizing: border-box; font-family: "Quicksand", sans-serif; }

html, body, [class*="css"] {
    background: #000 !important;
    color: #E8E4DC !important;
    font-family: 'Quicksand', sans-serif;
}

#MainMenu, footer, header { visibility: hidden; }

/* Matrix Grid Background */
.grid-bg {
    position: fixed;
    top: 0;
    left: 0;
    width: 100vw;
    height: 100vh;
    display: flex;
    flex-wrap: wrap;
    z-index: -2;
    pointer-events: none;
}

.grid-bg span {
    position: relative;
    display: block;
    width: calc(6.25vw - 2px);
    height: calc(6.25vw - 2px);
    background: #181818;
    z-index: 2;
    transition: 1.5s;
    pointer-events: all;
    cursor: default;
}

.grid-bg span:hover {
    background: #C9A84C;
    transition: 0s;
}

/* Login Page */
.login-page .block-container {
    min-height: 100vh !important;
    display: flex !important;
    align-items: center !important;
    padding-top: 0 !important;
    padding-bottom: 0 !important;
}

[data-testid="stVerticalBlockBorderWrapper"] {
    background: #111 !important;
    border: 1px solid rgba(201,168,76,0.4) !important;
    border-radius: 10px !important;
    box-shadow: 0 0 0 1px rgba(201,168,76,0.06), 0 0 60px rgba(201,168,76,0.1), 0 25px 60px rgba(0,0,0,0.95) !important;
    padding: 1rem !important;
}

/* Landing Page */
.landwrap {
    position: relative;
    min-height: 100vh;
    background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%);
    padding: 4rem 2rem;
}

.landwrap::before {
    content: "";
    position: fixed;
    top: 0;
    left: 0;
    width: 100%;
    height: 100%;
    background: linear-gradient(#000, rgba(201,168,76,0.65), #000);
    animation: gscan 5s linear infinite;
    z-index: 3;
    pointer-events: none;
}

@keyframes gscan {
    0% { transform: translateY(-100%); }
    100% { transform: translateY(100%); }
}

.landwrap::after {
    content: "";
    position: fixed;
    top: 0;
    left: 0;
    width: 100vw;
    height: 100vh;
    background-image: linear-gradient(rgba(201,168,76,0.07) 1px, transparent 1px),
                      linear-gradient(90deg, rgba(201,168,76,0.07) 1px, transparent 1px);
    background-size: 50px 50px;
    z-index: 0;
    pointer-events: none;
}

.landwrap > * { position: relative; z-index: 1; }

.lbrand { font-family:'DM Mono',monospace; font-size:0.75rem; letter-spacing:8px; color:#444; text-transform:uppercase; text-align:center; margin-bottom:0.5rem; }
.ltname { font-family:'Cormorant Garamond',serif; font-size:clamp(3rem,6vw,5rem); font-weight:700; color:#C9A84C; letter-spacing:12px; text-align:center; margin-bottom:0.5rem; text-transform:uppercase; }
.ltsub { font-family:'DM Mono',monospace; font-size:0.7rem; letter-spacing:4px; color:#555; text-align:center; text-transform:uppercase; margin-bottom:2rem; }

/* Category Cards */
.vcard {
    position: relative;
    border: 1px solid #2a2a2a;
    border-radius: 10px;
    padding: 0;
    text-align: center;
    overflow: hidden;
    transition: border-color 0.3s, transform 0.3s, box-shadow 0.3s;
    height: 320px;
    display: flex;
    flex-direction: column;
    justify-content: flex-end;
    cursor: pointer;
    background: linear-gradient(135deg, #0a0a0a 0%, #1a1a1a 100%);
}

.vcard:hover {
    border-color: #C9A84C;
    transform: translateY(-8px);
    box-shadow: 0 0 50px rgba(201,168,76,0.25), 0 20px 40px rgba(0,0,0,0.8);
}

.vcard-img {
    position: absolute;
    inset: 0;
    width: 100%;
    height: 100%;
    object-fit: cover;
    object-position: center;
    opacity: 0.55;
    transition: opacity 0.4s, transform 0.4s;
}

.vcard:hover .vcard-img { opacity: 0.75; transform: scale(1.05); }

.vcard-overlay {
    position: absolute;
    inset: 0;
    background: linear-gradient(to top, rgba(0,0,0,0.98) 0%, rgba(0,0,0,0.7) 40%, rgba(0,0,0,0.15) 100%);
}

.vcard-content {
    position: relative;
    z-index: 2;
    padding: 1.2rem 1rem 1.5rem;
}

.vglyph { font-size:2.8rem; margin-bottom:0.8rem; display:block; filter:drop-shadow(0 4px 12px rgba(201,168,76,0.3)); }
.vcode { font-family:'Cormorant Garamond',serif; font-size:1.9rem; font-weight:700; color:#C9A84C; letter-spacing:3px; display:block; margin-bottom:0.3rem; }
.vname { font-family:'DM Mono',monospace; font-size:0.64rem; color:#555; letter-spacing:2px; text-transform:uppercase; display:block; margin-bottom:1rem; }
.vnet { font-family:'DM Mono',monospace; font-size:1.1rem; color:#3DD68C; display:block; }
.vnetlbl { font-size:0.6rem; color:#555; letter-spacing:2px; text-transform:uppercase; margin-top:0.15rem; display:block; }
.vrev { font-size:0.78rem; color:#F0D080; font-family:'DM Mono',monospace; margin-top:0.35rem; display:block; }
.vsold { font-size:0.73rem; color:#FF6B6B; margin-top:0.15rem; display:block; }

/* Dashboard */
.dwrap { padding:2rem 3rem; max-width:1600px; margin:0 auto; background:#0a0a0a; min-height:100vh; }
.dhead { text-align:center; padding:1.5rem 0 1rem; border-bottom:1px solid #1a1a1a; margin-bottom:1.5rem; }
.dhead h1 { font-family:'Cormorant Garamond',serif; font-size:2.4rem; color:#C9A84C; margin:0; letter-spacing:3px; }
.dhead p { color:#444; font-family:'DM Mono',monospace; font-size:0.7rem; letter-spacing:3px; text-transform:uppercase; margin:0.4rem 0 0; }

/* Metrics */
.mrow { display:flex; gap:0.8rem; margin:1.2rem 0; flex-wrap:wrap; }
.mbox { flex:1; min-width:120px; background:#0a0a0a; border:1px solid #1a1a1a; border-radius:8px; padding:1rem 1.2rem; }
.mlbl { font-size:0.62rem; text-transform:uppercase; letter-spacing:2px; color:#555; margin-bottom:0.3rem; font-family:'DM Mono',monospace; }
.mval { font-family:'DM Mono',monospace; font-size:1.45rem; font-weight:500; color:#F0D080; line-height:1.2; }
.msub { font-size:0.67rem; color:#555; margin-top:0.12rem; }

/* Category Cards */
.ccard { background:#0a0a0a; border:1px solid #1a1a1a; border-radius:10px; padding:1.5rem 1rem; text-align:center; transition:border-color 0.3s, transform 0.3s; }
.ccard:hover { border-color:#C9A84C; transform:translateY(-5px); }

/* Section Title */
.stitle { font-family:'Cormorant Garamond',serif; font-size:1.15rem; color:#C9A84C; border-left:3px solid #C9A84C; padding-left:0.7rem; margin:2rem 0 0.8rem; }

/* Party Table */
.ptable { width:100%; border-collapse:collapse; font-family:'DM Mono',monospace; font-size:0.8rem; margin-top:0.5rem; }
.ptable th { background:#111; color:#C9A84C; font-size:0.62rem; letter-spacing:2px; text-transform:uppercase; padding:0.7rem 1rem; text-align:left; border-bottom:1px solid #2a2a2a; }
.ptable td { padding:0.6rem 1rem; border-bottom:1px solid #1a1a1a; color:#E8E4DC; }
.ptable tr:hover td { background:rgba(201,168,76,0.03); }

/* Gem Cards */
.gem-grid { display:grid; grid-template-columns:repeat(3,1fr); gap:0.8rem; margin-top:0.8rem; }
.gem-card {
    background:#0d0d0d;
    border:1px solid #1e1e1e;
    border-left:4px solid #C9A84C;
    border-radius:8px;
    padding:1rem 1.1rem;
    transition:transform 0.2s, border-color 0.2s, background 0.2s;
}
.gem-card:hover { transform:translateY(-3px); border-left-color:#F0D080; background:#121212; }
.gc-cat { font-size:0.6rem; letter-spacing:2px; text-transform:uppercase; color:#555; font-family:'DM Mono',monospace; margin-bottom:0.2rem; }
.gc-name { font-family:'Quicksand',sans-serif; font-size:1rem; font-weight:700; color:#E8E4DC; margin-bottom:0.1rem; }
.gc-sub { font-size:0.68rem; color:#444; font-family:'DM Mono',monospace; margin-bottom:0.6rem; }
.gc-row { display:flex; justify-content:space-between; font-family:'DM Mono',monospace; font-size:0.78rem; color:#666; margin-bottom:0.3rem; }
.gc-net { font-family:'DM Mono',monospace; font-size:1.1rem; font-weight:600; color:#F0D080; margin-top:0.4rem; }

.badge-ok { background:#0f2e1a; color:#3DD68C; padding:3px 9px; border-radius:3px; font-size:0.64rem; font-family:'DM Mono',monospace; }
.badge-low { background:#2e1f0f; color:#F0A040; padding:3px 9px; border-radius:3px; font-size:0.64rem; font-family:'DM Mono',monospace; }
.badge-out { background:#2e0f0f; color:#FF6B6B; padding:3px 9px; border-radius:3px; font-size:0.64rem; font-family:'DM Mono',monospace; }

/* Inputs */
.stTextInput > div > div > input {
    background: #1a1a1a !important;
    border: none !important;
    border-bottom: 1px solid #333 !important;
    color: #E8E4DC !important;
    font-family: 'DM Mono', monospace !important;
    font-size: 0.85rem !important;
    padding: 0.65rem 0.75rem !important;
    border-radius: 0 !important;
    caret-color: #C9A84C !important;
    outline: none !important;
    box-shadow: none !important;
}

.stTextInput > div > div > input:focus { border-bottom-color: #C9A84C !important; }
.stTextInput > div > div > input::placeholder { color: #444 !important; }
.stTextInput > label { color: #C9A84C !important; font-family: 'Quicksand', sans-serif !important; font-size: 0.72rem !important; font-weight: 700 !important; letter-spacing: 2px !important; text-transform: uppercase !important; }

.stButton > button {
    background: linear-gradient(135deg, #C9A84C, #A8832A) !important;
    color: #000 !important;
    border: none !important;
    border-radius: 6px !important;
    padding: 0.65rem 1.5rem !important;
    font-weight: 600 !important;
    font-family: 'Quicksand', sans-serif !important;
    letter-spacing: 1px !important;
    transition: all 0.3s !important;
}

.stButton > button:hover {
    background: linear-gradient(135deg, #A8832A, #C9A84C) !important;
    transform: translateY(-2px) !important;
    box-shadow: 0 8px 24px rgba(201,168,76,0.4) !important;
}

@media(max-width:900px) { 
    .grid-bg span { width:calc(10vw - 2px); height:calc(10vw - 2px); } 
    .gem-grid { grid-template-columns:repeat(2,1fr); } 
}

@media(max-width:600px) { 
    .grid-bg span { width:calc(20vw - 2px); height:calc(20vw - 2px); } 
    .gem-grid { grid-template-columns:1fr; } 
}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────
# DATA LOADERS
# ─────────────────────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def load_stock():
    frames = []
    for cat in ["CZ", "POTA", "MONALISA", "OSP"]:
        try:
            raw = pd.read_excel(STOCK_FILE, sheet_name=cat, header=None)
            ci = None
            for i, row in raw.iterrows():
                if any("COLOUR" in str(v).upper() or "COLOR" in str(v).upper() for v in row.values):
                    ci = i
                    break
            if ci is None:
                continue
            
            wh_row = raw.iloc[ci-1].tolist()
            nc = len(raw.iloc[ci])
            data = raw.iloc[ci+1:].reset_index(drop=True)
            data.columns = range(nc)
            
            rows = []
            for _, r in data.iterrows():
                colour = str(r.iloc[0]).strip() if pd.notna(r.iloc[0]) else None
                if not colour or colour.lower() in ("nan", "", "colour"):
                    continue
                size = str(r.iloc[1]).strip() if pd.notna(r.iloc[1]) else ""
                shape = str(r.iloc[2]).strip() if pd.notna(r.iloc[2]) else ""
                wh = {}
                for c in range(3, nc-1):
                    nm = (str(wh_row[c]).strip().upper().replace(" ", "_") if c < len(wh_row) and pd.notna(wh_row[c]) else f"WH_{c}")
                    v = r.iloc[c] if c < len(r) else np.nan
                    wh[nm] = float(v) if pd.notna(v) else 0.0
                tv = r.iloc[nc-1] if nc-1 < len(r) else np.nan
                total = float(tv) if pd.notna(tv) else sum(wh.values())
                rows.append({"category": cat, "colour": colour, "size": size, "shape": shape, "total_stock": total, **{f"wh_{k}": v for k, v in wh.items()}})
            
            df = pd.DataFrame(rows)
            wh_cols = [c for c in df.columns if c.startswith("wh_")]
            df = df.groupby(["category", "colour", "size", "shape"], as_index=False).agg({"total_stock": "sum", **{c: "sum" for c in wh_cols}})
            frames.append(df)
        except:
            pass
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()

@st.cache_data(show_spinner=False)
def load_sales():
    try:
        xl = pd.ExcelFile(LEDGER_FILE)
        party_sheets = [s for s in xl.sheet_names if not any(k.lower() in s.lower() for k in ["dashboard", "analysis", "stock", "purchase", "demand", "top 10"])]
        rows = []
        for sheet in party_sheets:
            raw = pd.read_excel(LEDGER_FILE, sheet_name=sheet, header=None)
            for _, row in raw.iterrows():
                date = pd.to_datetime(row[0], errors="coerce", dayfirst=True)
                if pd.isna(date):
                    continue
                if not pd.notna(row[3]):
                    continue
                colour = str(row[3]).strip()
                if colour.lower() in ("colour", "nan", ""):
                    continue
                try:
                    bags = float(row[6]) if pd.notna(row[6]) else 0.0
                except:
                    bags = 0.0
                try:
                    amount = float(row[8]) if pd.notna(row[8]) else 0.0
                except:
                    amount = 0.0
                try:
                    rate = float(row[7]) if pd.notna(row[7]) else 0.0
                except:
                    rate = 0.0
                shape = str(row[5]).strip() if pd.notna(row[5]) else ""
                cat = "CZ"
                if "MONA" in shape.upper():
                    cat = "MONALISA"
                elif "POTA" in shape.upper():
                    cat = "POTA"
                elif any(x in shape.upper() for x in ["ONE SIDE", "OSP", "OSC"]):
                    cat = "OSP"
                rows.append({"party": sheet, "date": date, "colour": colour, "size": str(row[4]).strip() if pd.notna(row[4]) else "", "shape": shape, "bags_sold": bags, "rate": rate, "amount": amount, "category": cat})
        return pd.DataFrame(rows) if rows else pd.DataFrame()
    except:
        return pd.DataFrame()

def calc_net(cat, stock_df, sales_df):
    s = stock_df[stock_df["category"] == cat].copy()
    if sales_df.empty or sales_df[sales_df["category"] == cat].empty:
        s["bags_sold"] = 0.0
        s["oversold"] = False
        s["net_stock"] = s["total_stock"]
        return s
    sold = sales_df[sales_df["category"] == cat].groupby(["colour", "size", "shape"], as_index=False)["bags_sold"].sum()
    m = s.merge(sold, on=["colour", "size", "shape"], how="left")
    m["bags_sold"] = m["bags_sold"].fillna(0.0)
    m["oversold"] = m["bags_sold"] > m["total_stock"]
    m["net_stock"] = (m["total_stock"] - m["bags_sold"]).clip(lower=0)
    return m

def fmt(v):
    if v >= 1_00_000:
        return f"Rs.{v/1_00_000:.1f}L"
    elif v >= 1_000:
        return f"Rs.{v/1_000:.1f}K"
    return f"Rs.{v:,.0f}"

# ─────────────────────────────────────────────────────────────
# SESSION STATE
# ─────────────────────────────────────────────────────────────
for k, v in [("page", "login"), ("logged_in", False), ("selected_cat", None), ("login_err", "")]:
    if k not in st.session_state:
        st.session_state[k] = v

stock_df = pd.DataFrame()
sales_df = pd.DataFrame()
cat_sum = {}

if st.session_state.logged_in:
    with st.spinner("Loading..."):
        stock_df = load_stock()
        sales_df = load_sales()
        for c in META:
            n = calc_net(c, stock_df, sales_df)
            rev = float(sales_df[sales_df["category"] == c]["amount"].sum()) if not sales_df.empty else 0.0
            bg = float(sales_df[sales_df["category"] == c]["bags_sold"].sum()) if not sales_df.empty else 0.0
            cat_sum[c] = {"total_stock": int(n["total_stock"].sum()), "bags_sold": int(n["bags_sold"].sum()), "net_stock": int(n["net_stock"].sum()), "revenue": rev, "bags_total": bg}
    NOW = datetime.now().strftime("%d %b %Y %I:%M %p")

# ─────────────────────────────────────────────────────────────
# LOGIN
# ─────────────────────────────────────────────────────────────
if st.session_state.page == "login":
    st.markdown(f'<div class="grid-bg">{SPANS}</div>', unsafe_allow_html=True)
    st.markdown('<div class="login-page">', unsafe_allow_html=True)
    _, mid, _ = st.columns([1.4, 1, 1.4])
    with mid:
        with st.container(border=True):
            st.markdown("""<div style="text-align:center; padding:1.5rem 0 1rem"><div style="font-size:3rem; filter:drop-shadow(0 0 20px rgba(201,168,76,0.7))">💎</div><div style="font-family:'Quicksand',sans-serif; font-size:1.9rem; font-weight:700; color:#C9A84C; text-transform:uppercase; letter-spacing:5px; margin-top:0.5rem">GemStock</div><div style="font-family:'DM Mono',monospace; font-size:0.6rem; color:#444; letter-spacing:3px; text-transform:uppercase; margin-top:0.3rem">Gem Inventory System</div></div><hr style="border:none; border-top:1px solid #1e1e1e; margin:0 0 1rem">""", unsafe_allow_html=True)
            username = st.text_input("Username", placeholder="Enter username", key="u_in")
            password = st.text_input("Password", type="password", placeholder="Enter password", key="p_in")
            if st.button("Sign In →", key="login_btn", use_container_width=True):
                if VALID_USERS.get(username) == password:
                    st.session_state.logged_in = True
                    st.session_state.page = "landing"
                    st.rerun()
                else:
                    st.error("⚠ Invalid credentials")
    st.markdown('</div>', unsafe_allow_html=True)
    st.stop()

# ─────────────────────────────────────────────────────────────
# LANDING
# ─────────────────────────────────────────────────────────────
if st.session_state.page == "landing":
    st.markdown('<div class="landwrap">', unsafe_allow_html=True)
    st.markdown("""<div class="lbrand">Gem Inventory System</div><div class="ltname">GemStock</div><div class="ltsub">Live Stock · Real Sales · Net Inventory</div><p style="font-family:'DM Mono',monospace; font-size:0.68rem; letter-spacing:3px; color:#444; text-transform:uppercase; margin-bottom:1.5rem">Select a category to enter</p>""", unsafe_allow_html=True)
    cols = st.columns(4, gap="large")
    for i, c in enumerate(META):
        m = META[c]
        s = cat_sum[c]
        pct = min(s["bags_sold"] / s["total_stock"] * 100, 100) if s["total_stock"] else 0
        with cols[i]:
            st.markdown(f"""<div class="vcard"><div class="vcard-overlay"></div><div class="vcard-content"><span class="vglyph">{m['icon']}</span><span class="vcode">{c}</span><span class="vname">{m['full']}</span><span class="vnet">{s['net_stock']:,}</span><span class="vnetlbl">bags available</span><span class="vrev">{fmt(s['revenue'])} revenue</span><span class="vsold">▼ {s['bags_sold']:,} sold ({pct:.1f}%)</span></div></div>""", unsafe_allow_html=True)
            if st.button(f"Enter {c}", key=f"l_{c}"):
                st.session_state.selected_cat = c
                st.session_state.page = "detail"
                st.rerun()
    _, bc, _ = st.columns([2, 1, 2])
    with bc:
        st.markdown("<div style='margin-top:1.5rem'></div>", unsafe_allow_html=True)
        if st.button("View Full Dashboard →", key="l_all"):
            st.session_state.page = "home"
            st.rerun()
    _, lc = st.columns([5, 1])
    with lc:
        if st.button("Logout", key="lo_l"):
            st.session_state.logged_in = False
            st.session_state.page = "login"
            st.rerun()
    st.markdown('</div>', unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────
# HOME
# ─────────────────────────────────────────────────────────────
elif st.session_state.page == "home":
    st.markdown('<div class="dwrap">', unsafe_allow_html=True)
    st.markdown(f'<div class="dhead"><h1>💎 GemStock</h1><p>All Categories · {NOW}</p></div>', unsafe_allow_html=True)
    c1, _, _, c4 = st.columns(4)
    with c1:
        if st.button("← Back", key="h_back"):
            st.session_state.page = "landing"
            st.rerun()
    with c4:
        if st.button("Logout", key="lo_h"):
            st.session_state.logged_in = False
            st.session_state.page = "login"
            st.rerun()
    gs = sum(v["total_stock"] for v in cat_sum.values())
    gsl = sum(v["bags_sold"] for v in cat_sum.values())
    grv = sum(v["revenue"] for v in cat_sum.values())
    stp = min(gsl / gs * 100, 100) if gs else 0
    st.markdown(f"""<div class="mrow"><div class="mbox"><div class="mlbl">Total Stock</div><div class="mval">{gs:,}</div><div class="msub">all categories</div></div><div class="mbox"><div class="mlbl">Total Sold</div><div class="mval" style="color:#FF6B6B">{gsl:,}</div><div class="msub">bags</div></div><div class="mbox"><div class="mlbl">Net Available</div><div class="mval" style="color:#3DD68C">{gs - gsl:,}</div><div class="msub">bags</div></div><div class="mbox"><div class="mlbl">Total Revenue</div><div class="mval" style="color:#F0D080">Rs.{grv:,.0f}</div><div class="msub">from sales</div></div><div class="mbox"><div class="mlbl">Sell-Through</div><div class="mval">{stp:.1f}%</div><div class="msub">of stock sold</div></div></div>""", unsafe_allow_html=True)
    cols = st.columns(4, gap="large")
    for i, c in enumerate(META):
        m = META[c]
        s = cat_sum[c]
        pct = min(s["bags_sold"] / s["total_stock"] * 100, 100) if s["total_stock"] else 0
        with cols[i]:
            st.markdown(f"""<div class="ccard"><div style="font-size:2rem">{m['icon']}</div><div style="font-family:'Cormorant Garamond',serif; font-size:1.2rem; color:#C9A84C; font-weight:700; margin-top:0.3rem">{m['full']}</div><div style="font-family:'DM Mono',monospace; font-size:0.62rem; color:#444; letter-spacing:2px">{c}</div><div style="font-family:'DM Mono',monospace; font-size:1.3rem; color:#3DD68C; margin-top:0.5rem">{s['net_stock']:,}</div><div style="font-size:0.6rem; color:#444; letter-spacing:2px; text-transform:uppercase">Net Bags</div><div style="font-size:0.74rem; color:#FF6B6B; margin-top:0.2rem">▼ {s['bags_sold']:,} ({pct:.1f}%)</div><div style="font-size:0.76rem; color:#F0D080; font-family:'DM Mono',monospace">Rs.{s['revenue']:,.0f}</div></div>""", unsafe_allow_html=True)
            if st.button(f"Open {c}", key=f"h_{c}"):
                st.session_state.selected_cat = c
                st.session_state.page = "detail"
                st.rerun()
    st.markdown("<div class='stitle'>Stock vs Sold</div>", unsafe_allow_html=True)
    cdf = pd.DataFrame([{"Cat": c, "Net": cat_sum[c]["net_stock"], "Sold": cat_sum[c]["bags_sold"]} for c in META])
    fig = go.Figure()
    fig.add_bar(name="Net Stock", x=cdf["Cat"], y=cdf["Net"], marker_color="#3DD68C", text=[f"{x:,}" for x in cdf["Net"]], textposition="outside")
    fig.add_bar(name="Sold", x=cdf["Cat"], y=cdf["Sold"], marker_color="#FF6B6B", text=[f"{x:,}" for x in cdf["Sold"]], textposition="outside")
    fig.update_layout(barmode="group", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#E8E4DC", family="DM Mono"), legend=dict(bgcolor="rgba(0,0,0,0)"), xaxis=dict(gridcolor="#2A2A40"), yaxis=dict(gridcolor="#2A2A40"), margin=dict(t=20, b=20), height=340)
    st.plotly_chart(fig, width='stretch')
    st.markdown("<div class='stitle'>Revenue by Category</div>", unsafe_allow_html=True)
    rdf = pd.DataFrame([{"Cat": c, "Revenue": cat_sum[c]["revenue"]} for c in META])
    fig2 = go.Figure()
    fig2.add_bar(x=rdf["Cat"], y=rdf["Revenue"], marker_color="#C9A84C", text=[f"Rs.{x:,.0f}" for x in rdf["Revenue"]], textposition="outside")
    fig2.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#E8E4DC", family="DM Mono"), xaxis=dict(gridcolor="#2A2A40"), yaxis=dict(gridcolor="#2A2A40"), margin=dict(t=20, b=20), height=280)
    st.plotly_chart(fig2, width='stretch')
    st.markdown('</div>', unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────
# DETAIL
# ─────────────────────────────────────────────────────────────
elif st.session_state.page == "detail":
    cat = st.session_state.selected_cat
    if not cat:
        st.session_state.page = "landing"
        st.rerun()
    m = META[cat]
    st.markdown('<div class="dwrap">', unsafe_allow_html=True)
    nc1, nc2, nc3 = st.columns(3)
    with nc1:
        if st.button("← Product Select", key="d_back"):
            st.session_state.page = "landing"
            st.rerun()
    with nc2:
        if st.button("⊞ All Categories", key="d_home"):
            st.session_state.page = "home"
            st.rerun()
    with nc3:
        if st.button("Logout", key="lo_d"):
            st.session_state.logged_in = False
            st.session_state.page = "login"
            st.rerun()
    st.markdown(f"""<div style="margin:1rem 0 1.5rem"><span style="font-family:'Cormorant Garamond',serif; font-size:2.2rem; color:#C9A84C; font-weight:700">{m['icon']} {m['full']}</span><span style="color:#333; margin-left:1rem; font-family:'DM Mono',monospace; font-size:0.75rem; letter-spacing:3px">{cat}</span></div>""", unsafe_allow_html=True)
    n = calc_net(cat, stock_df, sales_df)
    wh_cols = [c for c in n.columns if c.startswith("wh_")]
    ts_v = int(n["total_stock"].sum())
    tsl_v = int(n["bags_sold"].sum())
    tn_v = int(n["net_stock"].sum())
    oos = int((n["net_stock"] <= 0).sum())
    low = int(((n["net_stock"] > 0) & (n["net_stock"] < 500)).sum())
    ov = int(n["oversold"].sum()) if "oversold" in n.columns else 0
    stp = min(tsl_v / ts_v * 100, 100) if ts_v else 0
    cs = sales_df[sales_df["category"] == cat] if not sales_df.empty else pd.DataFrame()
    cat_rev = float(cs["amount"].sum()) if not cs.empty else 0.0
    cat_bg = float(cs["bags_sold"].sum()) if not cs.empty else 0.0
    avg_r = cat_rev / cat_bg if cat_bg else 0.0
    st.markdown(f"""<div class="mrow"><div class="mbox"><div class="mlbl">Original Stock</div><div class="mval">{ts_v:,}</div><div class="msub">bags</div></div><div class="mbox"><div class="mlbl">Total Sold</div><div class="mval" style="color:#FF6B6B">{tsl_v:,}</div><div class="msub">bags</div></div><div class="mbox"><div class="mlbl">Net Available</div><div class="mval" style="color:#3DD68C">{tn_v:,}</div><div class="msub">bags</div></div><div class="mbox"><div class="mlbl">Total Revenue</div><div class="mval" style="color:#F0D080">Rs.{cat_rev:,.0f}</div><div class="msub">from sales</div></div><div class="mbox"><div class="mlbl">Avg Rate / Bag</div><div class="mval">Rs.{avg_r:.2f}</div><div class="msub">per bag</div></div><div class="mbox"><div class="mlbl">Sell-Through</div><div class="mval">{stp:.1f}%</div><div class="msub">sold</div></div><div class="mbox"><div class="mlbl">Out of Stock</div><div class="mval" style="color:#FF6B6B">{oos}</div><div class="msub">SKUs</div></div><div class="mbox"><div class="mlbl">Low Stock</div><div class="mval" style="color:#F0A040">{low}</div><div class="msub">&lt;500 bags</div></div><div class="mbox"><div class="mlbl">Oversold ⚠</div><div class="mval" style="color:#F0A040">{ov}</div><div class="msub">SKUs</div></div></div>""", unsafe_allow_html=True)
    cgrp = n.groupby("colour", as_index=False).agg(net_stock=("net_stock", "sum"), bags_sold=("bags_sold", "sum")).sort_values("net_stock", ascending=False).head(15)
    ca, cb = st.columns(2)
    with ca:
        st.markdown("<div class='stitle'>Net Stock by Colour (Top 15)</div>", unsafe_allow_html=True)
        f2 = go.Figure()
        f2.add_bar(name="Net Stock", x=cgrp["colour"], y=cgrp["net_stock"], marker_color="#C9A84C")
        f2.add_bar(name="Sold", x=cgrp["colour"], y=cgrp["bags_sold"], marker_color="#FF6B6B")
        f2.update_layout(barmode="stack", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#E8E4DC", family="DM Mono"), legend=dict(bgcolor="rgba(0,0,0,0)"), xaxis=dict(gridcolor="#2A2A40", tickangle=-35), yaxis=dict(gridcolor="#2A2A40"), margin=dict(t=10, b=90), height=360)
        st.plotly_chart(f2, width='stretch')
    with cb:
        st.markdown("<div class='stitle'>Colour Share</div>", unsafe_allow_html=True)
        pie_d = cgrp[cgrp["net_stock"] > 0]
        f3 = px.pie(pie_d, values="net_stock", names="colour", color_discrete_sequence=px.colors.sequential.Plasma_r)
        f3.update_traces(textposition="inside", textinfo="percent+label", textfont_size=11)
        f3.update_layout(showlegend=False, height=360, paper_bgcolor="rgba(0,0,0,0)", font=dict(color="#666", family="DM Mono"), margin=dict(t=10, b=10, l=10, r=10))
        st.plotly_chart(f3, width='stretch')
    if wh_cols:
        st.markdown("<div class='stitle'>Warehouse Breakdown</div>", unsafe_allow_html=True)
        wt = {c.replace("wh_", ""): int(n[c].sum()) for c in wh_cols}
        wd = pd.DataFrame({"Warehouse": list(wt.keys()), "Bags": list(wt.values())})
        f4 = go.Figure()
        f4.add_bar(x=wd["Warehouse"], y=wd["Bags"], marker_color="#6EC6F0", text=[f"{x:,}" for x in wd["Bags"]], textposition="outside")
        f4.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#E8E4DC", family="DM Mono"), xaxis=dict(gridcolor="#2A2A40"), yaxis=dict(gridcolor="#2A2A40"), margin=dict(t=20, b=20), height=260)
        st.plotly_chart(f4, width='stretch')
    if not cs.empty:
        pg = cs.groupby("party", as_index=False).agg(bags_sold=("bags_sold", "sum"), revenue=("amount", "sum")).sort_values("revenue", ascending=False).reset_index(drop=True)
        pg["avg_rate"] = (pg["revenue"] / pg["bags_sold"].replace(0, np.nan)).round(2).fillna(0)
        st.markdown("<div class='stitle'>Revenue per Party</div>", unsafe_allow_html=True)
        f5 = go.Figure()
        f5.add_bar(x=pg["party"], y=pg["revenue"], marker_color="#C9A84C", text=[f"Rs.{x:,.0f}" for x in pg["revenue"]], textposition="outside", hovertemplate="<b>%{x}</b><br>Revenue: Rs.%{y:,.2f}<extra></extra>")
        f5.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#E8E4DC", family="DM Mono"), xaxis=dict(gridcolor="#2A2A40", tickangle=-35), yaxis=dict(gridcolor="#2A2A40"), margin=dict(t=20, b=120), height=380)
        st.plotly_chart(f5, width='stretch')
        st.markdown("<div class='stitle'>Bags Sold per Party</div>", unsafe_allow_html=True)
        f5b = go.Figure()
        f5b.add_bar(x=pg["party"], y=pg["bags_sold"], marker_color="#6EC6F0", text=[f"{int(x):,}" for x in pg["bags_sold"]], textposition="outside", hovertemplate="<b>%{x}</b><br>Bags: %{y:,.0f}<extra></extra>")
        f5b.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#E8E4DC", family="DM Mono"), xaxis=dict(gridcolor="#2A2A40", tickangle=-35), yaxis=dict(gridcolor="#2A2A40"), margin=dict(t=20, b=120), height=360)
        st.plotly_chart(f5b, width='stretch')
        st.markdown("<div class='stitle'>Party-wise Detail</div>", unsafe_allow_html=True)
        total_rev = pg["revenue"].sum()
        total_bags = pg["bags_sold"].sum()
        rh = ""
        for idx, row in pg.iterrows():
            share = (row["revenue"] / total_rev * 100) if total_rev else 0
            bw = max(int(share * 1.4), 2)
            rh += f"""<tr><td style="color:#333;font-size:0.75rem">#{idx+1}</td><td style="font-weight:600">{row['party']}</td><td style="color:#F0D080">Rs.{row['revenue']:,.2f}</td><td style="color:#6EC6F0">{int(row['bags_sold']):,}</td><td style="color:#444">Rs.{row['avg_rate']:.2f}</td><td><div style="background:rgba(201,168,76,0.12);border-radius:2px;height:6px;width:130px;display:inline-block;vertical-align:middle"><div style="background:#C9A84C;border-radius:2px;height:6px;width:{bw}px"></div></div><span style="font-size:0.66rem;color:#333;margin-left:6px">{share:.1f}%</span></td></tr>"""
        st.markdown(f"""<table class="ptable"><thead><tr><th>#</th><th>Party</th><th>Total Amount</th><th>Bags Sold</th><th>Avg Rate/Bag</th><th>Revenue Share</th></tr></thead><tbody>{rh}<tr style="border-top:2px solid #C9A84C;font-weight:700"><td colspan="2" style="color:#C9A84C">GRAND TOTAL</td><td style="color:#F0D080">Rs.{total_rev:,.2f}</td><td style="color:#6EC6F0">{int(total_bags):,}</td><td style="color:#444">—</td><td></td></tr></tbody></table>""", unsafe_allow_html=True)
        st.markdown("<div class='stitle'>Revenue by Colour</div>", unsafe_allow_html=True)
        crev = cs.groupby("colour", as_index=False).agg(revenue=("amount", "sum")).sort_values("revenue", ascending=False)
        f6 = go.Figure()
        f6.add_bar(x=crev["colour"], y=crev["revenue"], marker_color="#C9A84C", text=[f"Rs.{x:,.0f}" for x in crev["revenue"]], textposition="outside")
        f6.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#E8E4DC", family="DM Mono"), xaxis=dict(gridcolor="#2A2A40", tickangle=-35), yaxis=dict(gridcolor="#2A2A40"), margin=dict(t=20, b=90), height=320)
        st.plotly_chart(f6, width='stretch')
    st.markdown("<div class='stitle'>Inventory View</div>", unsafe_allow_html=True)
    fc1, fc2, fc3 = st.columns([2, 3, 1])
    with fc1:
        cf = st.selectbox("Filter by Colour", ["All"] + sorted(n["colour"].unique().tolist()), key="cf_sel")
    with fc2:
        srch = st.text_input("Search colour / size / shape", placeholder="e.g. WHITE AA · 1.3 · ROUND", key="srch_in")
    with fc3:
        view_mode = st.radio("View", ["Cards", "Table"], key="view_mode", horizontal=True, label_visibility="collapsed")
    disp = n.copy()
    if cf != "All":
        disp = disp[disp["colour"] == cf]
    if srch:
        mk = (disp["colour"].str.contains(srch, case=False, na=False) | disp["size"].str.contains(srch, case=False, na=False) | disp["shape"].str.contains(srch, case=False, na=False))
        disp = disp[mk]
    disp = disp.sort_values("net_stock", ascending=False).reset_index(drop=True)
    st.markdown(f"<p style='color:#444; font-size:0.7rem; margin:0.4rem 0 0.8rem'>{len(disp):,} SKUs &nbsp;·&nbsp; 🔴 Out of Stock &nbsp;·&nbsp; 🟠 &lt;500 bags &nbsp;·&nbsp; 🟢 OK</p>", unsafe_allow_html=True)
    if view_mode == "Cards":
        cards_html = '<div class="gem-grid">'
        for _, row in disp.iterrows():
            net = int(row["net_stock"])
            stock = int(row["total_stock"])
            sold = int(row["bags_sold"])
            size = str(row["size"]) if row["size"] else "—"
            shape = str(row["shape"]) if row["shape"] else "—"
            if net <= 0:
                badge = '<span class="badge-out">OUT OF STOCK</span>'
                border_color = "#FF6B6B"
            elif net < 500:
                badge = '<span class="badge-low">LOW STOCK</span>'
                border_color = "#F0A040"
            else:
                badge = '<span class="badge-ok">AVAILABLE</span>'
                border_color = "#C9A84C"
            cards_html += f"""<div class="gem-card" style="border-left-color:{border_color}"><div class="gc-cat">{cat}</div><div class="gc-name">{row['colour']}</div><div class="gc-sub">{size} · {shape}</div><div class="gc-row"><span>Stock <b style="color:#E8E4DC">{stock:,}</b></span><span>Sold <b style="color:#FF6B6B">{sold:,}</b></span></div><div class="gc-net">{net:,} bags net</div>{badge}</div>"""
        cards_html += '</div>'
        st.markdown(cards_html, unsafe_allow_html=True)
    else:
        keep = ["colour", "size", "shape", "total_stock", "bags_sold", "net_stock"] + wh_cols
        tbl = disp[keep].copy()
        tbl.columns = (["Colour", "Size", "Shape", "Stock", "Sold", "Net Available"] + [c.replace("wh_", "") for c in wh_cols])
        for col in tbl.columns[3:]:
            tbl[col] = tbl[col].apply(lambda x: int(round(x)) if pd.notna(x) else 0)
        def cn(val):
            if isinstance(val, (int, float, np.integer)):
                if val <= 0:
                    return "color:#FF6B6B;font-weight:bold"
                if val < 500:
                    return "color:#F0A040"
                return "color:#3DD68C"
            return ""
        col_cfg = {"Stock": st.column_config.NumberColumn("Stock 📦", format="%d"), "Sold": st.column_config.NumberColumn("Sold 📉", format="%d"), "Net Available": st.column_config.NumberColumn("Net Avail ✅", format="%d")}
        st.dataframe(tbl.style.map(cn, subset=["Net Available"]), width='stretch', hide_index=True, height=520, column_config=col_cfg)
    st.markdown('</div>', unsafe_allow_html=True)

# Footer
if st.session_state.logged_in:
    st.markdown(f"""<div style="text-align:center; color:#1a1a1a; font-size:0.64rem; font-family:'DM Mono',monospace; padding:2rem 0 1rem; letter-spacing:2px; border-top:1px solid #111; margin-top:2rem">GEMSTOCK · STOCK − SALES = NET · {NOW}</div>""", unsafe_allow_html=True)

import streamlit as st
import pandas as pd
import numpy as np
import io, re
import matplotlib.pyplot as plt

st.set_page_config(page_title="Amazon Seller Analyzer – Pro", page_icon="🛒", layout="wide")

# ---------------- THEME / BRANDING ----------------
PRIMARY = "#FF9900"
st.markdown(f"""
<style>
:root {{ --primary:{PRIMARY}; --bg:#0f1116; --card:#161a22; --text:#e5e7eb; --muted:#9aa0a6; }}
html, body, [class*="css"]  {{ background-color: var(--bg) !important; color: var(--text) !important; }}
h1, h2, h3, h4 {{ color: var(--text) !important; }}
.small {{ font-size: 0.9rem; color: var(--muted); }}
.card {{ background: var(--card); padding: 1rem 1.25rem; border-radius: 16px; border: 1px solid #222633; }}
.metric {{ font-size: 2.2rem; font-weight: 900; color: var(--primary); }}
.sidebar .stSelectbox label {{ color: var(--text) !important; }}
.sidebar .stSelectbox div[data-baseweb="select"] {{ color: black !important; }}
.stDownloadButton>button {{ border-radius: 10px; border: 1px solid #333; }}
.header {{ display:flex; align-items:center; gap:14px; }}
.logo {{ width:38px; height:38px; }}
</style>
""", unsafe_allow_html=True)

# ---------------- LANG ----------------
LANGS = ["Deutsch", "English", "العربية"]
texts = {
    "Deutsch": {
        "title": "Amazon Seller Analyzer – Pro",
        "upload": "Excel/CSV hochladen (Helium10/Amazon Export)",
        "drop_note": "Datei hierher ziehen oder auf 'Browse files' klicken (XLSX, XLS, CSV, TSV)",
        "kpis": "KPIs (Kurzfassung)",
        "brands": "Top-Marken",
        "charts": "Charts",
        "score": "Opportunity-Score",
        "notes": "Score mischt Nachfrage, Market-Fit (Preis ≥ 50€, Gewicht < 23 kg) & Wettbewerb.",
        "need_file": "Bitte lade zuerst eine Datei hoch.",
        "download": "Excel-Report herunterladen",
        "about": "Pro-Version mit Auto-Erkennung, Excel-Export & Branding.",
        "read_ok": "✅ Datei geladen",
        "raw": "Rohdaten (Auszug)"
    },
    "English": {
        "title": "Amazon Seller Analyzer – Pro",
        "upload": "Upload Excel/CSV (Helium10/Amazon export)",
        "drop_note": "Drag file here or click 'Browse files' (XLSX, XLS, CSV, TSV)",
        "kpis": "KPIs (Summary)",
        "brands": "Top Brands",
        "charts": "Charts",
        "score": "Opportunity Score",
        "notes": "Score mixes demand, market fit (price ≥ €50, weight < 23kg) & competition.",
        "need_file": "Please upload a file first.",
        "download": "Download Excel report",
        "about": "Pro edition with auto-detect, Excel export & branding.",
        "read_ok": "✅ File loaded",
        "raw": "Raw data (sample)"
    },
    "العربية": {
        "title": "محلل بائعي أمازون – نسخة احترافية",
        "upload": "ارفع ملف Excel/CSV (تصدير Helium10/Amazon)",
        "drop_note": "اسحب الملف هنا أو اضغط 'Browse files' (XLSX, XLS, CSV, TSV)",
        "kpis": "المؤشرات (ملخص)",
        "brands": "أفضل العلامات",
        "charts": "الرسوم البيانية",
        "score": "درجة الفرصة",
        "notes": "تجمع الدرجة بين الطلب وملاءمة السوق (السعر ≥ 50€، الوزن < 23كغ) والمنافسة.",
        "need_file": "يرجى رفع الملف أولاً.",
        "download": "تنزيل تقرير Excel",
        "about": "نسخة احترافية بميزة الاكتشاف التلقائي وتصدير Excel وهوية بصرية.",
        "read_ok": "✅ تم تحميل الملف",
        "raw": "البيانات الخام (عينة)"
    },
}

with st.sidebar:
    lang = st.selectbox("🌐 Sprache / Language / اللغة", LANGS, index=0)
T = texts[lang]
if lang == "العربية":
    st.markdown("""<style>html, body, [class*="css"] { direction: rtl; text-align: right; }</style>""", unsafe_allow_html=True)

# header
st.markdown(f"""
<div class="header">
  <img class="logo" src="https://raw.githubusercontent.com/streamlit/brand/main/logomark/streamlit-mark-color.png" />
  <h1>{T["title"]}</h1>
</div>
<p class="small">{T["about"]}</p>
""", unsafe_allow_html=True)

uploaded = st.file_uploader(T["upload"], type=["xlsx","xls","csv","tsv"], help=T["drop_note"])

# ---------------- HELPERS ----------------
def _norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", s.lower())

def first_col(df, names):
    cand = {_norm(n): n for n in df.columns}
    for name in names:
        key = _norm(name)
        if key in cand: return cand[key]
    # fuzzy: startswith
    for key, orig in cand.items():
        if any(key.startswith(_norm(n)) for n in names): return orig
    return None

def map_columns(df: pd.DataFrame):
    # synonyms for typical exports (Helium10 / Amazon)
    mapping = {
        "Price  €": ["price", "preis", "price€", "priceeur", "price_eur", "price  €", "price (eur)"],
        "Ratings": ["rating", "bewertungen", "ratings", "avg rating"],
        "Review Count": ["reviews", "reviewcount", "anzahl bewertungen", "total reviews"],
        "ASIN Sales": ["sales", "monthlysales", "units/month", "monatliche verkäufe"],
        "ASIN Revenue": ["revenue", "umsatz", "monthlyrevenue", "revenue/month", "umsatz/monat"],
        "Brand": ["brand", "marke"],
        "Fulfillment": ["fulfillment", "fba/fbm", "fba", "fbm"],
        "Weight": ["weight", "gewicht", "item weight"],
        "Sponsored": ["sponsored", "ad", "ads", "sponsored?","is sponsored"],
        "Best Seller": ["best seller", "bestseller", "best-seller"],
        "ASIN": ["asin"],
        "Category": ["category", "kategorie"]
    }
    new = df.copy()
    for target, candidates in mapping.items():
        if target in new.columns: continue
        found = first_col(new, candidates)
        if found is not None:
            new[target] = new[found]
        else:
            new[target] = np.nan
    return new

def to_float(x):
    if pd.isna(x): return np.nan
    if isinstance(x,(int,float,np.integer,np.floating)): return float(x)
    s = str(x).replace("€","").replace("$","").replace("£","")
    s = s.replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    try: return float(s)
    except: return np.nan

def to_int(x):
    if pd.isna(x): return np.nan
    if isinstance(x,(int,np.integer)): return int(x)
    s = re.sub(r"[^0-9\-]", "", str(x))
    try: return int(s)
    except: return np.nan

def parse_weight(x):
    if pd.isna(x): return np.nan
    s = str(x).strip()
    m = re.search(r"([0-9]+(?:[.,][0-9]+)?)\s*([a-zA-Z]+)?", s)
    if not m: return np.nan
    val = float(m.group(1).replace(",", "."))
    unit = (m.group(2) or "").lower()
    if unit in ["kg","kilogram","kilograms","kilo","kgs"]: return val
    if unit in ["g","gram","grams"]: return val/1000.0
    if unit in ["lb","lbs","pound","pounds"]: return val*0.453592
    if unit in ["oz","ounce","ounces"]: return val*0.0283495
    return val

def analyze(df: pd.DataFrame):
    df = map_columns(df)

    df["_price"] = df["Price  €"].apply(to_float)
    df["_rating"] = df["Ratings"].apply(to_float)
    df["_reviews"] = df["Review Count"].apply(to_int)
    df["_sales"] = df["ASIN Sales"].apply(to_float)
    df["_revenue"] = df["ASIN Revenue"].apply(to_float)
    df["_brand"] = df["Brand"].fillna("Unknown").astype(str)
    df["_fulfillment"] = df["Fulfillment"].astype(str)
    df["_weight_kg"] = df["Weight"].apply(parse_weight)
    df["_sponsored"] = df["Sponsored"].astype(str).str.lower().isin(["true","yes","1"])
    df["_best_seller"] = df["Best Seller"].astype(str).str.lower().isin(["true","yes","1"])

    n_listings = len(df)
    n_brands = df["_brand"].nunique()
    median_price = float(np.nanmedian(df["_price"]))
    avg_price = float(np.nanmean(df["_price"]))
    avg_rating = float(np.nanmean(df["_rating"]))
    median_reviews = float(np.nanmedian(df["_reviews"]))
    avg_reviews = float(np.nanmean(df["_reviews"]))
    total_monthly_sales = float(np.nansum(df["_sales"]))
    total_monthly_revenue = float(np.nansum(df["_revenue"]))

    pct_price_ge_50 = float(np.nanmean((df["_price"] >= 50).astype(float))) * 100.0
    pct_weight_lt_23kg = float(np.nanmean((df["_weight_kg"] < 23).astype(float))) * 100.0
    fba_share = float((df["_fulfillment"].fillna("Unknown").str.upper().value_counts().get("FBA",0) / max(1, n_listings)) * 100.0)
    top5_share = float(df["_brand"].value_counts().head(5).sum() / max(1, df["_brand"].shape[0]) * 100.0)
    high_review_thr = 300
    pct_high_reviews = float(np.nanmean((df["_reviews"] >= high_review_thr).astype(float)) * 100.0)
    pct_sponsored = float(np.nanmean(df["_sponsored"].astype(float)) * 100.0)

    if np.nansum(df["_sales"]) > 0:
        demand = float(np.nanmean(np.clip(df["_sales"] / (np.nanmax(df["_sales"]) or 1), 0, 1)))
    elif np.nansum(df["_revenue"]) > 0:
        demand = float(np.nanmean(np.clip(df["_revenue"] / (np.nanmax(df["_revenue"]) or 1), 0, 1)))
    else:
        demand = float(np.nanmean(np.clip(df["_reviews"] / (np.nanmax(df["_reviews"]) or 1), 0, 1)))

    competition = float(np.nanmean([pct_high_reviews/100.0, pct_sponsored/100.0, top5_share/100.0]))
    market_fit = float(np.nanmean([pct_price_ge_50/100.0, pct_weight_lt_23kg/100.0]))
    score = round((0.45*demand + 0.35*market_fit + 0.20*(1.0 - competition)) * 10, 2)

    summary = pd.DataFrame({
        "Metric": [
            "Listings (n)","Brands (n)","Median Price (€)","Avg. Price (€)","Avg. Rating",
            "Median Reviews","Avg. Reviews","Total Monthly Sales (sum)","Total Monthly Revenue (€)",
            "Listings ≥ €50 (%)","Weight < 23 kg (%)","FBA Share (%)","Top-5 Brand Share (%)",
            f"Listings with ≥{high_review_thr} Reviews (%)","Sponsored Density (%)",
        ],
        "Value": [
            n_listings, n_brands, round(median_price,2), round(avg_price,2), round(avg_rating,2),
            round(median_reviews,1), round(avg_reviews,1), int(total_monthly_sales), round(total_monthly_revenue,2),
            round(pct_price_ge_50,1), round(pct_weight_lt_23kg,1), round(fba_share,1), round(top5_share,1),
            round(pct_high_reviews,1), round(pct_sponsored,1),
        ]
    })

    brands = (df.groupby("_brand")
                .agg(Listings=("_brand","size"),
                     AvgPrice=("_price","mean"),
                     AvgRating=("_rating","mean"),
                     AvgReviews=("_reviews","mean"),
                     RevenueSum=("_revenue","sum"))
                .reset_index()
                .rename(columns={"_brand":"Brand"})
                .sort_values(["RevenueSum","Listings"], ascending=[False, False]))

    return summary, brands, score, df

def build_excel(summary: pd.DataFrame, brands: pd.DataFrame, raw: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    # Try xlsxwriter first (fast). Fall back to openpyxl if xlsxwriter is not available.
    try:
        with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
            summary.to_excel(writer, sheet_name="Overview", index=False)
            brands.to_excel(writer, sheet_name="Brands", index=False)
            cols = ["ASIN","Brand","Price  €","Ratings","Review Count","ASIN Sales","ASIN Revenue","Fulfillment","Weight","Category"]
            cols = [c for c in cols if c in raw.columns]
            raw[cols].to_excel(writer, sheet_name="Selected Raw", index=False)
    except Exception:
        # Fallback: openpyxl (present on Streamlit Cloud by default)
        buf.seek(0)
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            summary.to_excel(writer, sheet_name="Overview", index=False)
            brands.to_excel(writer, sheet_name="Brands", index=False)
            cols = ["ASIN","Brand","Price  €","Ratings","Review Count","ASIN Sales","ASIN Revenue","Fulfillment","Weight","Category"]
            cols = [c for c in cols if c in raw.columns]
            raw[cols].to_excel(writer, sheet_name="Selected Raw", index=False)
    buf.seek(0)
    return buf.read()# ---------------- UI ----------------
if not uploaded:
    st.info(T["need_file"])
    st.stop()

# Read file
try:
    if uploaded.name.endswith((".csv",".tsv")):
        sep = "\t" if uploaded.name.endswith(".tsv") else ","
        df = pd.read_csv(uploaded, sep=sep)
    else:
        df = pd.read_excel(uploaded)
    st.success(T["read_ok"] + f" — {df.shape[0]} rows, {df.shape[1]} columns")
except Exception as e:
    st.error(f"❌ {e}")
    st.stop()

summary, brands, score, raw = analyze(df)

# Top cards
c1, c2, c3 = st.columns([2,3,2])
with c1:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.subheader("⭐ " + T["score"])
    st.markdown(f'<div class="metric">{score}</div>', unsafe_allow_html=True)
    st.caption(T["notes"])
    st.markdown("</div>", unsafe_allow_html=True)
with c2:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.subheader("📌 " + T["kpis"])
    st.dataframe(summary, use_container_width=True, height=360)
    st.markdown("</div>", unsafe_allow_html=True)
with c3:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.subheader("🏷️ " + T["brands"])
    st.dataframe(brands.head(12), use_container_width=True, height=360)
    st.markdown("</div>", unsafe_allow_html=True)

# Download report
excel_bytes = build_excel(summary, brands, raw)
st.download_button(T["download"], data=excel_bytes, file_name="amazon_seller_analysis_report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# Charts
st.markdown("### 📈 " + T["charts"])
fig1 = plt.figure()
raw["_price"].dropna().plot(kind="hist", bins=15)
plt.xlabel("€"); plt.ylabel("Count"); plt.title("Price Distribution (€)")
st.pyplot(fig1)

fig2 = plt.figure()
clean = raw[["_price","_reviews"]].dropna()
plt.scatter(clean["_reviews"], clean["_price"])
plt.xlabel("Reviews"); plt.ylabel("€"); plt.title("Reviews vs Price")
st.pyplot(fig2)

fig3 = plt.figure()
topb = (raw.groupby("_brand").size().sort_values(ascending=False).head(10))
plt.bar(topb.index.astype(str), topb.values)
plt.xticks(rotation=45, ha="right"); plt.title("Top 10 Brands (Listings)"); plt.ylabel("Listings")
st.pyplot(fig3)

# Raw sample
st.markdown("### 🧾 " + T["raw"])
st.dataframe(raw.head(50), use_container_width=True)

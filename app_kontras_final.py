
import io
import re
import tempfile
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

st.set_page_config(page_title="Analisis Arus Laut", page_icon="🌊", layout="wide", initial_sidebar_state="expanded")

LOGO_PAGE_URL = "https://oceantech.store/aplikasi"
POSSIBLE_LOGO_URLS = [
    "https://oceantech.store/wp-content/uploads/2024/10/cropped-logo-oceantech-store.png",
    "https://oceantech.store/wp-content/uploads/2024/10/logo-oceantech-store.png",
    "https://oceantech.store/wp-content/uploads/2024/09/logo-oceantech-store.png",
]
DISCLAIMER_ID = (
    'Batasan Tanggung Jawab: Aplikasi ini disediakan "APA ADANYA" dan ditujukan '
    "untuk keperluan analisis data, penilaian awal (rapid assessment), serta kegiatan akademik. "
    "Analisis yang dihasilkan didasarkan pada data Copernicus Marine Service dan perhitungan oseanografi standar, "
    "sehingga hasil yang diperoleh bersifat indikatif dan sangat bergantung pada kualitas, resolusi, serta cakupan temporal data yang digunakan. "
    "Aplikasi ini tidak menggantikan studi oseanografi detail, pengukuran lapangan, maupun proses perencanaan teknik. "
    "Pengembang tidak bertanggung jawab atas segala keputusan, kerugian, atau dampak yang timbul akibat penggunaan aplikasi ini. "
    "Segala risiko penggunaan sepenuhnya menjadi tanggung jawab pengguna."
)
CSS = '''
<style>
:root {--bg:#ffffff; --panel:#ffffff; --line:#d7e3ef; --text:#111827; --muted:#4b5563;}
html, body, [class*="css"] {font-family:"Segoe UI", Arial, sans-serif;}
[data-testid="stAppViewContainer"] {background:#ffffff;}
[data-testid="stSidebar"] {background:#f7fafc; border-right:1px solid #e5e7eb;}
.block-container {padding-top:1.2rem; padding-bottom:2rem; max-width:1500px;}
h1,h2,h3,h4,h5,h6,p,span,li,label,div {color:#111827;}
[data-testid="stMetricValue"] {font-size:1.7rem; color:#111827;}
[data-testid="stMetricLabel"] {color:#4b5563; font-weight:600;}
.dashboard-card {background:#ffffff; border:1px solid #d7e3ef; border-radius:18px; padding:1.1rem 1.1rem 0.9rem 1.1rem; box-shadow:0 8px 24px rgba(17,24,39,0.06);}
.hero {background:linear-gradient(120deg,#eaf4ff,#d9efff 60%,#f4fbff); border:1px solid #cfe4f8; border-radius:22px; padding:24px 26px; box-shadow:0 10px 26px rgba(21,101,192,0.10);}
.hero small {color:#1e3a5f !important; font-size:0.95rem;}
.hero h1 {margin:0; font-size:2.15rem; line-height:1.1; color:#0f3c63 !important;}
.hero p {margin:0.35rem 0 0 0; color:#23445f !important; font-size:1.02rem;}
.section-title {font-size:1.22rem; font-weight:700; margin-bottom:0.65rem; color:#0f3c63 !important;}
.caption {color:#4b5563 !important; font-size:0.93rem;}
.stTabs [data-baseweb="tab-list"] {gap:6px; background:#f3f7fb; padding:6px; border-radius:12px;}
.stTabs [data-baseweb="tab"] {background:transparent; border-radius:10px; color:#111827; font-weight:600; height:46px;}
.stTabs [aria-selected="true"] {background:#dbeafe !important; color:#0f3c63 !important;}
.stDownloadButton > button, .stButton > button {background:linear-gradient(120deg,#1565c0,#0ea5e9); color:white; border:none; border-radius:10px; padding:0.55rem 1rem; font-weight:700;}
.note-box {background:#fff7ed; border:1px solid #fed7aa; border-radius:14px; padding:1rem; color:#7c2d12 !important;}
.disclaimer-box {background:#fffaf0; border:1px solid #fde68a; border-left:4px solid #f59e0b; border-radius:14px; padding:1rem 1.1rem;}

/* Inputs with stronger contrast */
[data-baseweb="select"] > div,
div[data-baseweb="input"] > div,
.stNumberInput div[data-baseweb="input"] > div,
.stTextInput div[data-baseweb="input"] > div {
    background: #ffffff !important;
    color: #111827 !important;
    border: 1.5px solid #94a3b8 !important;
}
[data-baseweb="select"] span,
[data-baseweb="select"] div,
.stNumberInput input,
.stTextInput input,
.stTextArea textarea {
    color: #111827 !important;
    -webkit-text-fill-color: #111827 !important;
    font-weight: 700 !important;
}
[data-baseweb="select"] svg {
    color: #111827 !important;
    fill: #111827 !important;
}
ul[role="listbox"] {
    background: #ffffff !important;
    border: 1px solid #94a3b8 !important;
}
ul[role="listbox"] li,
ul[role="listbox"] div {
    color: #111827 !important;
    background: #ffffff !important;
    font-weight: 700 !important;
}
ul[role="listbox"] li:hover {
    background: #dbeafe !important;
}
.stSlider [data-baseweb="slider"] * {
    color: #111827 !important;
}
.stCheckbox label,
.stRadio label {
    color: #111827 !important;
    font-weight: 700 !important;
}


[data-baseweb="popover"],
[data-baseweb="menu"],
[role="listbox"] {
    background: #ffffff !important;
    color: #111827 !important;
    border: 1px solid #94a3b8 !important;
}
[role="option"] {
    background: #ffffff !important;
    color: #111827 !important;
    font-weight: 700 !important;
}
[role="option"]:hover {
    background: #dbeafe !important;
    color: #111827 !important;
}
svg text {
    fill: #000000 !important;
    font-weight: bold !important;
}
</style>

'''
DIR_8_ID = ["U","TL","T","TG","S","BD","B","BL"]
DIR_16_ID = ["U","UTL","TL","TTL","T","TTG","TG","STG","S","SBD","BD","BBD","B","BBL","BL","UBL"]
RANGE_MAP_8 = {"U":"337.50°-22.50°","TL":"22.50°-67.50°","T":"67.50°-112.50°","TG":"112.50°-157.50°","S":"157.50°-202.50°","BD":"202.50°-247.50°","B":"247.50°-292.50°","BL":"292.50°-337.50°"}
RANGE_MAP_16 = {"U":"348.75°-11.25°","UTL":"11.25°-33.75°","TL":"33.75°-56.25°","TTL":"56.25°-78.75°","T":"78.75°-101.25°","TTG":"101.25°-123.75°","TG":"123.75°-146.25°","STG":"146.25°-168.75°","S":"168.75°-191.25°","SBD":"191.25°-213.75°","BD":"213.75°-236.25°","BBD":"236.25°-258.75°","B":"258.75°-281.25°","BBL":"281.25°-303.75°","BL":"303.75°-326.25°","UBL":"326.25°-348.75°"}

def inject_css():
    st.markdown(CSS, unsafe_allow_html=True)

def fetch_logo_bytes() -> Optional[bytes]:
    for url in POSSIBLE_LOGO_URLS:
        try:
            r = requests.get(url, timeout=5)
            if r.ok and r.content:
                return r.content
        except Exception:
            pass
    return None

@st.cache_data(show_spinner=False)
def parse_uploaded_csv(file_name: str, file_bytes: bytes) -> Tuple[pd.DataFrame, Dict[str, Optional[str]]]:
    text = file_bytes.decode("utf-8-sig", errors="ignore")
    meta = {"file_name":file_name,"product":None,"dataset":None,"variable":None,"geometry":None,"longitude":None,"latitude":None,"depth_m":None}
    for line in text.splitlines():
        line = line.strip()
        if not line.startswith("#"):
            continue
        line = line.lstrip("#").strip()
        if line.lower().startswith("product:"): meta["product"] = line.split(":",1)[1].strip()
        elif line.lower().startswith("dataset:"): meta["dataset"] = line.split(":",1)[1].strip()
        elif line.lower().startswith("variable:"): meta["variable"] = line.split(":",1)[1].strip()
        elif line.lower().startswith("geometry:"):
            geo = line.split(":",1)[1].strip()
            meta["geometry"] = geo
            m = re.search(r"POINT\s*\(([-0-9.]+)\s+([-0-9.]+)\)", geo)
            if m:
                meta["longitude"] = float(m.group(1)); meta["latitude"] = float(m.group(2))
    df = pd.read_csv(io.StringIO(text), comment="#", skip_blank_lines=True)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all").replace(r"^\s*$", np.nan, regex=True)
    if "time" in df.columns:
        df["time"] = df["time"].astype(str).str.strip()
        df = df[df["time"].notna() & (df["time"] != "")]
    value_cols = [c for c in df.columns if c.lower() != "time"]
    for col in value_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    if value_cols:
        df = df.dropna(subset=value_cols, how="all")
    return df.reset_index(drop=True), meta

def normalize_measurement_columns(df, meta):
    renamed = df.copy()
    lower_map = {c.lower(): c for c in renamed.columns}
    canonical = None
    for key in ["uo","vo","sea_water_velocity"]:
        if key in renamed.columns:
            canonical = key; break
        if key in lower_map:
            renamed = renamed.rename(columns={lower_map[key]: key}); canonical = key; break
    if canonical is None:
        non_time = [c for c in renamed.columns if c.lower() != "time"]
        if len(non_time) == 1:
            guess = non_time[0]
            meta_var = (meta.get("variable") or "").lower()
            if "eastward" in meta_var or "(uo)" in meta_var: canonical = "uo"
            elif "northward" in meta_var or "(vo)" in meta_var: canonical = "vo"
            elif "sea water velocity" in meta_var or "sea_water_velocity" in meta_var: canonical = "sea_water_velocity"
            else: canonical = guess
            renamed = renamed.rename(columns={guess: canonical})
    return renamed

@st.cache_data(show_spinner=False)
def combine_uploaded_files(items):
    merged = None
    metas = []
    for file_name, content in items:
        df, meta = parse_uploaded_csv(file_name, content)
        df = normalize_measurement_columns(df, meta)
        if "time" not in df.columns:
            continue
        keep_cols = [c for c in df.columns if c in {"time","uo","vo","sea_water_velocity"}]
        df = df[keep_cols].copy()
        metas.append(meta)
        merged = df if merged is None else pd.merge(merged, df, on="time", how="outer")
    if merged is None or merged.empty:
        return pd.DataFrame(), {}, metas
    merged = merged.replace(r"^\s*$", np.nan, regex=True).dropna(how="all")
    merged["time"] = pd.to_datetime(merged["time"], utc=True, errors="coerce")
    merged = merged.dropna(subset=["time"])
    for col in ["uo","vo","sea_water_velocity"]:
        if col in merged.columns:
            merged[col] = pd.to_numeric(merged[col], errors="coerce")
    if {"uo","vo"}.issubset(merged.columns):
        merged = merged.dropna(subset=["uo","vo"], how="any")
        merged["speed"] = np.sqrt((merged["uo"]**2) + (merged["vo"]**2))
    elif "sea_water_velocity" in merged.columns:
        merged = merged.dropna(subset=["sea_water_velocity"])
        merged["speed"] = merged["sea_water_velocity"]
    else:
        merged["speed"] = np.nan
    if "sea_water_velocity" in merged.columns:
        merged["speed"] = merged["sea_water_velocity"].fillna(merged["speed"])
    if {"uo","vo"}.issubset(merged.columns):
        merged["direction_deg"] = (np.degrees(np.arctan2(merged["uo"], merged["vo"])) + 360.0) % 360.0
    else:
        merged["direction_deg"] = np.nan
    merged = merged.sort_values("time").reset_index(drop=True)
    merged["time_wib"] = merged["time"].dt.tz_convert("Asia/Jakarta")
    merged["time_wib_text"] = merged["time_wib"].dt.strftime("%d %B %Y %H:%M WIB")
    summary_meta = {
        "product": next((m.get("product") for m in metas if m.get("product")), None),
        "dataset": next((m.get("dataset") for m in metas if m.get("dataset")), None),
        "depth_m": next((m.get("depth_m") for m in metas if m.get("depth_m") is not None), None),
        "longitude": next((m.get("longitude") for m in metas if m.get("longitude") is not None), None),
        "latitude": next((m.get("latitude") for m in metas if m.get("latitude") is not None), None),
        "files": ", ".join([m["file_name"] for m in metas]),
    }
    return merged, summary_meta, metas

def format_wib(dt):
    return "-" if pd.isna(dt) else dt.tz_convert("Asia/Jakarta").strftime("%d %B %Y %H:%M WIB")

def sector_labels(n):
    return DIR_8_ID if n == 8 else DIR_16_ID

def assign_sector(angle, n):
    labels = sector_labels(n)
    sector_size = 360.0 / n
    idx = int(((angle + sector_size / 2.0) % 360.0) // sector_size)
    return labels[idx]

def build_frequency_table(df, n):
    labels = sector_labels(n)
    range_map = RANGE_MAP_8 if n == 8 else RANGE_MAP_16
    tmp = df.dropna(subset=["direction_deg","speed"]).copy()
    tmp["sector"] = tmp["direction_deg"].apply(lambda x: assign_sector(x, n))
    total = len(tmp)
    rows = []
    for label in labels:
        part = tmp[tmp["sector"] == label]
        freq = int(len(part)); pct = (freq / total * 100.0) if total else 0.0
        mean_speed = float(part["speed"].mean()) if freq else 0.0
        rows.append({"Sektor":label,"Rentang arah":range_map[label],"Frekuensi":freq,"Persentase (%)":round(pct,2),"Kecepatan rata-rata (m/s)":round(mean_speed,4)})
    return pd.DataFrame(rows)

def dominant_direction(df, n=16):
    if df["direction_deg"].dropna().empty: return "-"
    tmp = df.dropna(subset=["direction_deg"]).copy()
    tmp["sector"] = tmp["direction_deg"].apply(lambda x: assign_sector(x, n))
    return tmp["sector"].value_counts().idxmax()

def direction_name_deg(angle):
    return assign_sector(angle, 16)

def nice_speed_bins(max_speed):
    if max_speed <= 0.25: return [0.0,0.05,0.10,0.15,0.20,round(max_speed + 0.02,2)]
    if max_speed <= 0.5: return [0.0,0.10,0.20,0.30,0.40,round(max_speed + 0.05,2)]
    if max_speed <= 1.0: return [0.0,0.10,0.25,0.50,0.75,round(max_speed + 0.05,2)]
    return [0.0,0.25,0.50,0.75,1.00,round(max_speed + 0.10,2)]

def current_rose_figure(df, n_sectors=16):
    labels = sector_labels(n_sectors)
    centers = np.arange(0, 360, 360 / n_sectors)
    tmp = df.dropna(subset=["direction_deg","speed"]).copy()
    if tmp.empty:
        return go.Figure()
    tmp["sector"] = tmp["direction_deg"].apply(lambda x: assign_sector(x, n_sectors))
    bins = sorted(list(dict.fromkeys(nice_speed_bins(float(tmp["speed"].max())))))
    if len(bins) < 3: bins = [0.0, 0.1, 0.2]
    tmp["speed_bin"] = pd.cut(tmp["speed"], bins=bins, include_lowest=True, right=False)
    table = pd.crosstab(tmp["sector"], tmp["speed_bin"]).reindex(labels, fill_value=0)
    pct_table = table / len(tmp) * 100.0
    colors = ["#dbeafe","#bfdbfe","#93c5fd","#60a5fa","#2563eb","#1d4ed8"]
    fig = go.Figure()
    for i, speed_bin in enumerate(pct_table.columns):
        fig.add_trace(go.Barpolar(r=pct_table[speed_bin].tolist(), theta=centers, width=[360/n_sectors*0.92]*len(labels), name=str(speed_bin).replace(",", " -"), opacity=0.95, marker_color=colors[i % len(colors)]))
    fig.update_layout(template="plotly_white", paper_bgcolor="white", plot_bgcolor="white", font=dict(color="#111827", size=16), polar=dict(bgcolor="white", angularaxis=dict(rotation=90,direction="clockwise",tickmode="array",tickvals=centers,ticktext=labels,gridcolor="#6b7280",tickfont=dict(color="#111827")), radialaxis=dict(ticksuffix="%",angle=90,gridcolor="#6b7280",linecolor="#d1d5db",tickfont=dict(color="#111827"))), legend=dict(orientation="h", yanchor="bottom", y=1.08, x=0.5, xanchor="center"), margin=dict(l=20,r=20,t=70,b=20))
    return fig

def map_figure(lat, lon, hover_text, zoom=8.0):
    fig = px.scatter_mapbox(lat=[lat], lon=[lon], hover_name=["Titik Pengamatan"], hover_data={"Latitude":[round(lat,6)],"Longitude":[round(lon,6)],"Keterangan":[hover_text]}, color_discrete_sequence=["#ef4444"], zoom=zoom, height=500)
    fig.update_traces(marker=dict(size=18))
    fig.update_layout(mapbox_style="carto-positron", margin=dict(l=0,r=0,t=0,b=0), paper_bgcolor="white", plot_bgcolor="white")
    return fig

def time_series_figure(df):
    tmp = df.dropna(subset=["time_wib","speed"]).copy()
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=tmp["time_wib"], y=tmp["speed"], mode="lines", name="Kecepatan arus", line=dict(color="#1565c0", width=3.6)))
    fig.update_layout(template="plotly_white", paper_bgcolor="white", plot_bgcolor="white", font=dict(color="#111827", size=16), margin=dict(l=20,r=20,t=50,b=20), xaxis_title="Waktu (WIB)", yaxis_title="Kecepatan arus (m/s)", title=dict(text="Grafik deret waktu kecepatan arus", font=dict(size=21, color="#000000", family="Arial Black")))
    return fig

def uv_timeseries_figure(df):
    tmp = df.dropna(subset=["time_wib"]).copy()
    fig = go.Figure()
    if "uo" in tmp.columns:
        fig.add_trace(go.Scatter(x=tmp["time_wib"], y=tmp["uo"], mode="lines", name="Komponen u (timur-barat)", line=dict(color="#0284c7", width=3.2)))
    if "vo" in tmp.columns:
        fig.add_trace(go.Scatter(x=tmp["time_wib"], y=tmp["vo"], mode="lines", name="Komponen v (utara-selatan)", line=dict(color="#ea580c", width=3.2)))
    fig.update_layout(template="plotly_white", paper_bgcolor="white", plot_bgcolor="white", font=dict(color="#111827", size=16), margin=dict(l=20,r=20,t=50,b=20), xaxis_title="Waktu (WIB)", yaxis_title="Komponen arus (m/s)", title=dict(text="Grafik deret waktu komponen arus u dan v", font=dict(size=21, color="#000000", family="Arial Black")))
    return fig

def monthly_boxplot_figure(df):
    tmp = df.dropna(subset=["time_wib","speed"]).copy()
    if tmp.empty:
        return go.Figure()
    tmp["Bulan"] = tmp["time_wib"].dt.strftime("%Y-%m")
    fig = px.box(tmp, x="Bulan", y="speed", points=False, color_discrete_sequence=["#16a34a"], title="Sebaran kecepatan arus per bulan")
    fig.update_layout(template="plotly_white", paper_bgcolor="white", plot_bgcolor="white", font=dict(color="#111827", size=16), margin=dict(l=20,r=20,t=50,b=20), xaxis_title="Bulan", yaxis_title="Kecepatan arus (m/s)")
    return fig

def dataframe_for_excel(df):
    out = df.copy()
    for col in out.columns:
        if pd.api.types.is_datetime64tz_dtype(out[col]):
            out[col] = out[col].dt.tz_localize(None)
    return out

def interpretation_paragraphs(stats):
    return [
        f"Berdasarkan hasil pengolahan data arus laut, diperoleh kecepatan arus maksimum sebesar {stats['max_speed']} m/s, kecepatan rata-rata sebesar {stats['mean_speed']} m/s, dan kecepatan minimum sebesar {stats['min_speed']} m/s. Nilai tersebut menunjukkan variabilitas arus yang berkisar dari lemah hingga relatif lebih kuat selama periode pengamatan.",
        f"Arah arus dominan berada pada sektor {stats['dominant_dir']}, yang mengindikasikan kecenderungan utama gerakan massa air menuju sektor tersebut. Informasi ini penting sebagai dasar interpretasi dinamika perairan, transport sedimen, dan sebaran material tersuspensi.",
        "Distribusi pada mawar arus memperlihatkan bahwa frekuensi kejadian arus tidak tersebar merata pada seluruh sektor arah. Konsentrasi kejadian pada beberapa sektor tertentu menunjukkan adanya pola dominansi yang dapat dikaitkan dengan forcing regional, kondisi musiman, topografi dasar laut, maupun konfigurasi garis pantai setempat.",
        "Secara umum, hasil ini dapat digunakan sebagai informasi awal untuk keperluan akademik, rapid assessment, serta pendukung analisis oseanografi terapan. Namun demikian, untuk kebutuhan perencanaan teknis detail atau desain rekayasa, hasil ini tetap perlu diverifikasi dengan data lapangan dan analisis lanjutan yang lebih komprehensif.",
    ]

def create_excel_bytes(df_clean, freq8, freq16, summary_table):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe_for_excel(summary_table).to_excel(writer, index=False, sheet_name="Ringkasan")
        dataframe_for_excel(freq8).to_excel(writer, index=False, sheet_name="Frekuensi_8_Sektor")
        dataframe_for_excel(freq16).to_excel(writer, index=False, sheet_name="Frekuensi_16_Sektor")
        dataframe_for_excel(df_clean).to_excel(writer, index=False, sheet_name="Data_Bersih")
    return output.getvalue()

def safe_fig_png(fig):
    try:
        return fig.to_image(format="png", width=1300, height=900, scale=2)
    except Exception:
        return None

def pdf_story_styles():
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="Justify", parent=styles["BodyText"], alignment=TA_JUSTIFY, leading=15, fontSize=10))
    styles.add(ParagraphStyle(name="CoverTitle", parent=styles["Title"], alignment=TA_CENTER, fontSize=18, leading=22, textColor=colors.HexColor("#123456")))
    styles.add(ParagraphStyle(name="CoverSub", parent=styles["BodyText"], alignment=TA_CENTER, fontSize=10.5, leading=14))
    styles.add(ParagraphStyle(name="BabTitle", parent=styles["Heading1"], fontSize=14, leading=18, textColor=colors.HexColor("#123456"), spaceAfter=10))
    styles.add(ParagraphStyle(name="SubTitle", parent=styles["Heading2"], fontSize=11, leading=13, textColor=colors.HexColor("#0f3c63"), spaceBefore=6, spaceAfter=6))
    return styles

def table_for_pdf(df, col_widths=None):
    data = [list(df.columns)] + df.astype(str).values.tolist()
    tbl = Table(data, colWidths=col_widths, repeatRows=1)
    tbl.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#123456")),("TEXTCOLOR",(0,0),(-1,0),colors.whitesmoke),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),8.5),("GRID",(0,0),(-1,-1),0.35,colors.HexColor("#9ca3af")),("BACKGROUND",(0,1),(-1,-1),colors.HexColor("#ffffff")),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.HexColor("#ffffff"),colors.HexColor("#f5f9ff")]),("LEADING",(0,0),(-1,-1),10),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
    return tbl

def build_pdf_report(summary_df, freq8, freq16, analysis_paragraphs, stats, rose_fig, time_fig, uv_fig, monthly_fig, logo_bytes):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=1.6*cm, bottomMargin=1.4*cm, leftMargin=1.6*cm, rightMargin=1.6*cm)
    styles = pdf_story_styles()
    story = []
    if logo_bytes:
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        tmp.write(logo_bytes); tmp.flush()
        story.append(Image(tmp.name, width=3.5*cm, height=3.5*cm)); story.append(Spacer(1,0.2*cm))
    else:
        story.append(Paragraph("OCEANTECH STORE", styles["CoverTitle"])); story.append(Spacer(1,0.1*cm))
    story.append(Paragraph("LAPORAN ANALISIS ARUS LAUT", styles["CoverTitle"]))
    story.append(Spacer(1,0.15*cm))
    story.append(Paragraph("Berdasarkan Data Marine Copernicus", styles["CoverSub"]))
    story.append(Spacer(1,0.6*cm))
    for _, row in summary_df.iterrows():
        story.append(Paragraph(f"<b>{row['Parameter']}</b>: {row['Nilai']}", styles["CoverSub"]))
        story.append(Spacer(1,0.06*cm))
    story.append(Spacer(1,0.45*cm))
    story.append(Paragraph(f"Disusun otomatis pada {datetime.now().strftime('%d %B %Y %H:%M')}", styles["CoverSub"]))
    story.append(Spacer(1,0.35*cm))
    story.append(Paragraph(DISCLAIMER_ID, styles["Justify"]))
    story.append(PageBreak())
    story.append(Paragraph("BAB I. PENDAHULUAN", styles["BabTitle"]))
    story.append(Paragraph("Bab ini memuat gambaran umum analisis arus laut yang dilakukan menggunakan data Copernicus Marine Service. Tujuan utama aplikasi adalah menyajikan ringkasan statistik kecepatan arus, arah dominan, mawar arus, informasi spasial titik pengamatan, dan grafik deret waktu arus secara cepat dan sistematis.", styles["Justify"]))
    story.append(Spacer(1,0.18*cm))
    story.append(Paragraph("Output utama yang dihasilkan meliputi kecepatan minimum, rata-rata, maksimum, arah dominan, tabel frekuensi arah, visualisasi grafik, serta interpretasi ringkas yang dapat digunakan sebagai dasar penulisan laporan teknis atau akademik.", styles["Justify"]))
    story.append(PageBreak())
    story.append(Paragraph("BAB II. DATA DAN METODE", styles["BabTitle"]))
    story.append(Paragraph("Data yang digunakan berupa komponen arus arah timur-barat (uo), komponen arus arah utara-selatan (vo), serta besar vektor kecepatan arus (sea_water_velocity) dalam format CSV. Baris kosong atau data tidak lengkap dibersihkan secara otomatis sebelum dianalisis.", styles["Justify"]))
    story.append(Spacer(1,0.18*cm))
    story.append(Paragraph("Arah arus dihitung dari komponen u dan v dengan konvensi 0° = utara, 90° = timur, dan bertambah searah jarum jam. Distribusi arah selanjutnya disajikan dalam klasifikasi 8 sektor dan 16 sektor, serta divisualisasikan melalui mawar arus polar.", styles["Justify"]))
    story.append(Spacer(1,0.24*cm))
    story.append(Paragraph("Ringkasan metadata dan parameter analisis", styles["SubTitle"]))
    story.append(table_for_pdf(summary_df, col_widths=[5.0*cm,10.2*cm]))
    story.append(PageBreak())
    story.append(Paragraph("BAB III. HASIL ANALISIS", styles["BabTitle"]))
    story.append(Paragraph(f"Hasil pengolahan menunjukkan kecepatan arus minimum {stats['min_speed']} m/s, rata-rata {stats['mean_speed']} m/s, dan maksimum {stats['max_speed']} m/s. Arah dominan arus tercatat pada sektor {stats['dominant_dir']}.", styles["Justify"]))
    for title, fig in [("Visualisasi mawar arus", rose_fig), ("Grafik deret waktu kecepatan arus", time_fig), ("Grafik komponen arus u dan v", uv_fig), ("Sebaran kecepatan arus per bulan", monthly_fig)]:
        fig_png = safe_fig_png(fig)
        if fig_png:
            tmp_fig = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
            tmp_fig.write(fig_png); tmp_fig.flush()
            story.append(Spacer(1,0.18*cm)); story.append(Paragraph(title, styles["SubTitle"])); story.append(Image(tmp_fig.name, width=16.2*cm, height=8.6*cm))
    story.append(Spacer(1,0.2*cm)); story.append(Paragraph("Tabel frekuensi arah 8 sektor", styles["SubTitle"])); story.append(table_for_pdf(freq8, col_widths=[1.5*cm,3.8*cm,1.9*cm,2.8*cm,4.5*cm]))
    story.append(Spacer(1,0.2*cm)); story.append(Paragraph("Tabel frekuensi arah 16 sektor", styles["SubTitle"])); story.append(table_for_pdf(freq16, col_widths=[1.5*cm,3.8*cm,1.9*cm,2.8*cm,4.5*cm]))
    story.append(PageBreak())
    story.append(Paragraph("BAB IV. PEMBAHASAN", styles["BabTitle"]))
    for para in analysis_paragraphs:
        story.append(Paragraph(para, styles["Justify"])); story.append(Spacer(1,0.12*cm))
    story.append(Spacer(1,0.18*cm)); story.append(Paragraph("Disclaimer", styles["SubTitle"])); story.append(Paragraph(DISCLAIMER_ID, styles["Justify"]))
    doc.build(story)
    return buffer.getvalue()

def build_docx_report(summary_df, freq8, freq16, analysis_paragraphs, stats, logo_bytes):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.65); sec.bottom_margin = Inches(0.65); sec.left_margin = Inches(0.7); sec.right_margin = Inches(0.7)
    normal = doc.styles["Normal"]; normal.font.name = "Arial"; normal.font.size = Pt(10)
    doc.styles["Title"].font.name = "Arial"; doc.styles["Title"].font.size = Pt(17)
    if logo_bytes:
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        tmp.write(logo_bytes); tmp.flush()
        doc.add_picture(tmp.name, width=Inches(1.4))
    p = doc.add_paragraph(); p.alignment = 1
    r = p.add_run("LAPORAN ANALISIS ARUS LAUT\n"); r.bold = True; r.font.size = Pt(17)
    p.add_run("Berdasarkan Data Marine Copernicus")
    doc.add_paragraph("")
    for _, row in summary_df.iterrows():
        para = doc.add_paragraph(); para.add_run(f"{row['Parameter']}: ").bold = True; para.add_run(str(row["Nilai"]))
    doc.add_page_break()
    doc.add_heading("BAB I. PENDAHULUAN", level=1)
    doc.add_paragraph("Bab ini memuat gambaran umum analisis arus laut yang dilakukan menggunakan data Copernicus Marine Service. Tujuan utama aplikasi adalah menyajikan ringkasan statistik kecepatan arus, arah dominan, mawar arus, informasi spasial titik pengamatan, dan grafik deret waktu arus secara cepat dan sistematis.")
    doc.add_paragraph("Output utama yang dihasilkan meliputi kecepatan minimum, rata-rata, maksimum, arah dominan, tabel frekuensi arah, visualisasi grafik, serta interpretasi ringkas yang dapat digunakan sebagai dasar penulisan laporan teknis atau akademik.")
    doc.add_heading("BAB II. DATA DAN METODE", level=1)
    doc.add_paragraph("Data yang digunakan berupa komponen arus arah timur-barat (uo), komponen arus arah utara-selatan (vo), serta besar vektor kecepatan arus (sea_water_velocity) dalam format CSV. Baris kosong atau data tidak lengkap dibersihkan secara otomatis sebelum dianalisis.")
    doc.add_paragraph("Arah arus dihitung dari komponen u dan v dengan konvensi 0° = utara, 90° = timur, dan bertambah searah jarum jam. Distribusi arah selanjutnya disajikan dalam klasifikasi 8 sektor dan 16 sektor, serta divisualisasikan melalui mawar arus polar.")
    doc.add_heading("Ringkasan metadata dan parameter", level=2)
    tbl = doc.add_table(rows=1, cols=2); tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = tbl.rows[0].cells; hdr[0].text = "Parameter"; hdr[1].text = "Nilai"
    for _, row in summary_df.iterrows():
        cells = tbl.add_row().cells; cells[0].text = str(row["Parameter"]); cells[1].text = str(row["Nilai"])
    doc.add_page_break()
    doc.add_heading("BAB III. HASIL ANALISIS", level=1)
    doc.add_paragraph(f"Hasil pengolahan menunjukkan kecepatan arus minimum {stats['min_speed']} m/s, rata-rata {stats['mean_speed']} m/s, dan maksimum {stats['max_speed']} m/s. Arah dominan arus tercatat pada sektor {stats['dominant_dir']}.")
    doc.add_heading("Tabel frekuensi arah 8 sektor", level=2)
    tbl8 = doc.add_table(rows=1, cols=len(freq8.columns)); tbl8.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, c in enumerate(freq8.columns): tbl8.rows[0].cells[i].text = str(c)
    for _, row in freq8.iterrows():
        cells = tbl8.add_row().cells
        for i, c in enumerate(freq8.columns): cells[i].text = str(row[c])
    doc.add_heading("Tabel frekuensi arah 16 sektor", level=2)
    tbl16 = doc.add_table(rows=1, cols=len(freq16.columns)); tbl16.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, c in enumerate(freq16.columns): tbl16.rows[0].cells[i].text = str(c)
    for _, row in freq16.iterrows():
        cells = tbl16.add_row().cells
        for i, c in enumerate(freq16.columns): cells[i].text = str(row[c])
    doc.add_page_break(); doc.add_heading("BAB IV. PEMBAHASAN", level=1)
    for para in analysis_paragraphs: doc.add_paragraph(para)
    doc.add_heading("Disclaimer", level=2); doc.add_paragraph(DISCLAIMER_ID)
    buf = io.BytesIO(); doc.save(buf); return buf.getvalue()

inject_css()
logo_bytes = fetch_logo_bytes()
left, right = st.columns([6, 1.6])
with left:
    st.markdown(f'''<div class="hero"><small>OCEANTECH STORE · <a href="{LOGO_PAGE_URL}" target="_blank" style="color:#1e3a5f;text-decoration:none;">oceantech.store/aplikasi</a></small><h1>Analisis Arus Laut berbasis Data Marine Copernicus</h1><p>Aplikasi Analisis statistik arus, arah dominan, mawar arus polar, peta interaktif, grafik data, dan penyusunan laporan teknis otomatis.</p></div>''', unsafe_allow_html=True)
with right:
    st.markdown('<div class="dashboard-card">', unsafe_allow_html=True)
    st.markdown("**Format masukan**")
    st.markdown("- CSV Copernicus: `uo`, `vo`, dan/atau `sea_water_velocity`")
    st.markdown("- Baris kosong otomatis dibersihkan")
    st.markdown("- Mendukung beberapa file sekaligus")
    st.markdown("</div>", unsafe_allow_html=True)
with st.sidebar:
    st.markdown("## Parameter Aplikasi")
    uploaded_files = st.file_uploader("Unggah file CSV Copernicus", type=["csv"], accept_multiple_files=True)
    st.markdown("---")
    st.markdown("### Pengaturan visualisasi")
    rose_sectors = st.selectbox("Jumlah sektor mawar arus", [16, 8], index=0)
    map_zoom = st.slider("Zoom peta", min_value=4.0, max_value=14.0, value=8.5, step=0.5)
    use_manual_location = st.checkbox("Gunakan lokasi manual (override metadata)", value=False)
    manual_lat = st.number_input("Latitude", value=-4.111198, format="%.6f")
    manual_lon = st.number_input("Longitude", value=119.615795, format="%.6f")
if not uploaded_files:
    st.markdown('<div class="note-box">Unggah file CSV terlebih dahulu untuk menjalankan analisis. Aplikasi ini mengikuti patokan file dasar yang Anda unggah, lalu disesuaikan menjadi latar putih, tulisan hitam, arah mata angin Bahasa Indonesia, serta tambahan grafik data.</div>', unsafe_allow_html=True)
    st.stop()
items = [(f.name, f.getvalue()) for f in uploaded_files]
with st.spinner("Memproses file dan menyusun dashboard..."):
    data, meta, _ = combine_uploaded_files(items)
if data.empty:
    st.error("Tidak ada data valid yang berhasil dibaca."); st.stop()
lat = float(manual_lat if use_manual_location else (meta.get("latitude") if meta.get("latitude") is not None else manual_lat))
lon = float(manual_lon if use_manual_location else (meta.get("longitude") if meta.get("longitude") is not None else manual_lon))
if data["speed"].dropna().empty:
    st.error("Data kecepatan arus tidak tersedia setelah proses pembersihan data."); st.stop()
max_speed = float(data["speed"].max()); mean_speed = float(data["speed"].mean()); min_speed = float(data["speed"].min())
dom_dir = dominant_direction(data, 16)
mean_dir = direction_name_deg(float((np.degrees(np.arctan2(data["uo"].mean(), data["vo"].mean())) + 360) % 360)) if {"uo","vo"}.issubset(data.columns) else "-"
start_time = format_wib(data["time"].min()); end_time = format_wib(data["time"].max())
stats = {"max_speed":f"{max_speed:.4f}","mean_speed":f"{mean_speed:.4f}","min_speed":f"{min_speed:.4f}","dominant_dir":dom_dir}
summary_table = pd.DataFrame([
    ["Produk", meta.get("product") or "-"], ["Dataset", meta.get("dataset") or "-"], ["Periode data (WIB)", f"{start_time} s.d. {end_time}"], ["Jumlah data valid", len(data)],
    ["Latitude", f"{lat:.6f}"], ["Longitude", f"{lon:.6f}"], ["Kedalaman (m)", f"{float(meta.get('depth_m')):.3f}" if meta.get("depth_m") is not None else "-"],
    ["Kecepatan minimum (m/s)", stats["min_speed"]], ["Kecepatan rata-rata (m/s)", stats["mean_speed"]], ["Kecepatan maksimum (m/s)", stats["max_speed"]],
    ["Arah dominan", dom_dir], ["Arah rata-rata vektor", mean_dir], ["Sumber file", meta.get("files") or "-"]], columns=["Parameter","Nilai"])
freq8 = build_frequency_table(data, 8); freq16 = build_frequency_table(data, 16)
rose_fig = current_rose_figure(data, n_sectors=rose_sectors)
time_fig = time_series_figure(data); uv_fig = uv_timeseries_figure(data); monthly_fig = monthly_boxplot_figure(data)
interp = interpretation_paragraphs(stats)
hover_text = f"Periode: {start_time} s.d. {end_time}<br>Kecepatan rata-rata: {stats['mean_speed']} m/s<br>Arah dominan: {dom_dir}"
map_fig = map_figure(lat, lon, hover_text=hover_text, zoom=map_zoom)
for col, label, value in zip(st.columns(4), ["Kecepatan maksimum","Kecepatan rata-rata","Kecepatan minimum","Arah dominan"], [f"{max_speed:.4f} m/s", f"{mean_speed:.4f} m/s", f"{min_speed:.4f} m/s", dom_dir]):
    with col: st.metric(label, value)
tab1, tab2, tab3, tab4 = st.tabs(["Dashboard","Frekuensi Arah","Laporan BAB I-IV","Data Bersih"])
with tab1:
    col1, col2 = st.columns([1.3,1.0])
    with col1:
        st.markdown('<div class="dashboard-card">', unsafe_allow_html=True); st.markdown('<div class="section-title">Peta lokasi titik pengamatan</div>', unsafe_allow_html=True); st.plotly_chart(map_fig, use_container_width=True); st.markdown('</div>', unsafe_allow_html=True)
    with col2:
        st.markdown('<div class="dashboard-card">', unsafe_allow_html=True); st.markdown('<div class="section-title">Parameter dan ringkasan analisis</div>', unsafe_allow_html=True); st.dataframe(summary_table, use_container_width=True, hide_index=True, height=500); st.markdown('</div>', unsafe_allow_html=True)
    st.markdown('<div class="dashboard-card" style="margin-top:1rem;">', unsafe_allow_html=True); st.markdown('<div class="section-title">Mawar arus polar profesional</div>', unsafe_allow_html=True); st.markdown('<div class="caption">Distribusi frekuensi arah arus ditampilkan secara polar dengan klasifikasi kelas kecepatan dan arah mata angin.</div>', unsafe_allow_html=True); st.plotly_chart(rose_fig, use_container_width=True); st.markdown('</div>', unsafe_allow_html=True)
    g1, g2 = st.columns(2)
    with g1:
        st.markdown('<div class="dashboard-card" style="margin-top:1rem;">', unsafe_allow_html=True); st.plotly_chart(time_fig, use_container_width=True); st.markdown('</div>', unsafe_allow_html=True)
    with g2:
        st.markdown('<div class="dashboard-card" style="margin-top:1rem;">', unsafe_allow_html=True); st.plotly_chart(uv_fig, use_container_width=True); st.markdown('</div>', unsafe_allow_html=True)
    st.markdown('<div class="dashboard-card" style="margin-top:1rem;">', unsafe_allow_html=True); st.plotly_chart(monthly_fig, use_container_width=True); st.markdown('</div>', unsafe_allow_html=True)
with tab2:
    c1, c2 = st.columns(2)
    with c1:
        st.markdown('<div class="dashboard-card">', unsafe_allow_html=True); st.markdown('<div class="section-title">Tabel frekuensi arah · 8 sektor</div>', unsafe_allow_html=True); st.dataframe(freq8, use_container_width=True, hide_index=True, height=390); st.markdown('</div>', unsafe_allow_html=True)
    with c2:
        st.markdown('<div class="dashboard-card">', unsafe_allow_html=True); st.markdown('<div class="section-title">Tabel frekuensi arah · 16 sektor</div>', unsafe_allow_html=True); st.dataframe(freq16, use_container_width=True, hide_index=True, height=390); st.markdown('</div>', unsafe_allow_html=True)
with tab3:
    st.markdown('<div class="dashboard-card">', unsafe_allow_html=True); st.markdown('<div class="section-title">Draft laporan otomatis · siap pakai untuk BAB I-IV</div>', unsafe_allow_html=True)
    st.markdown("#### BAB I. Pendahuluan"); st.write("Bab ini memuat gambaran umum analisis arus laut berbasis data Marine Copernicus. Aplikasi digunakan untuk merangkum statistik kecepatan, arah dominan, mawar arus, peta, dan grafik data sebagai bahan laporan teknis maupun akademik.")
    st.markdown("#### BAB II. Data dan Metode"); st.write("Data masukan terdiri atas komponen arus arah timur-barat (`uo`), arah utara-selatan (`vo`), dan/atau besar vektor kecepatan arus (`sea_water_velocity`) dalam format CSV. Data dibersihkan dari baris kosong, digabungkan berdasarkan waktu, dikonversi ke WIB, lalu dianalisis untuk memperoleh statistik dan distribusi arah.")
    st.markdown("#### BAB III. Hasil Analisis"); st.write(f"Kecepatan arus minimum sebesar {stats['min_speed']} m/s, rata-rata {stats['mean_speed']} m/s, dan maksimum {stats['max_speed']} m/s. Arah dominan arus berada pada sektor {dom_dir}. Tabel frekuensi 8 sektor dan 16 sektor memperlihatkan distribusi arah kejadian arus selama periode pengamatan.")
    st.markdown("#### BAB IV. Pembahasan")
    for p in interp: st.write(p)
    st.markdown("---"); st.markdown("##### Disclaimer"); st.write(DISCLAIMER_ID); st.markdown('</div>', unsafe_allow_html=True)
    pdf_bytes = build_pdf_report(summary_table, freq8, freq16, interp, stats, rose_fig, time_fig, uv_fig, monthly_fig, logo_bytes)
    docx_bytes = build_docx_report(summary_table, freq8, freq16, interp, stats, logo_bytes)
    excel_bytes = create_excel_bytes(data, freq8, freq16, summary_table)
    d1, d2, d3 = st.columns(3)
    with d1: st.download_button("Unduh laporan PDF", data=pdf_bytes, file_name="laporan_analisis_arus_putih.pdf", mime="application/pdf", use_container_width=True)
    with d2: st.download_button("Unduh laporan Word (.docx)", data=docx_bytes, file_name="laporan_analisis_arus_putih.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
    with d3: st.download_button("Unduh workbook Excel", data=excel_bytes, file_name="ringkasan_analisis_arus_putih.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
with tab4:
    st.markdown('<div class="dashboard-card">', unsafe_allow_html=True); st.markdown('<div class="section-title">Data bersih hasil penggabungan</div>', unsafe_allow_html=True); st.dataframe(dataframe_for_excel(data), use_container_width=True, hide_index=True, height=520); st.markdown('</div>', unsafe_allow_html=True)
st.markdown("---")
st.markdown(f'<div class="disclaimer-box"><strong>Disclaimer</strong><br>{DISCLAIMER_ID}</div>', unsafe_allow_html=True)

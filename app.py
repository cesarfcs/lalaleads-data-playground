
import io
from datetime import datetime
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
from pptx import Presentation
from pptx.util import Inches, Pt
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas
from PIL import Image

# Branding Lalaleads
BRAND_BG = "#000000"
BRAND_PRIMARY = "#852e31"
BRAND_TEXT = "#fcfcfc"
BRAND_MUTED = "#a7a7a7"
GRID_COLOR = "#222222"

st.set_page_config(page_title="Data Playground – Lalaleads", layout="wide")

st.markdown(f"""
<style>
html, body, [class^="css"] {{
  background-color: {BRAND_BG} !important;
  color: {BRAND_TEXT} !important;
}}
section[data-testid="stSidebar"] {{
  background: {BRAND_BG};
  border-right: 1px solid {GRID_COLOR};
}}
h1,h2,h3,h4 {{ color: {BRAND_TEXT} !important; }}
div[data-testid="stMetric"] {{
  background: rgba(255,255,255,0.02);
  border: 1px solid {GRID_COLOR};
  border-radius: 14px;
  padding: 14px;
}}
button[kind="primary"] {{
  background: {BRAND_PRIMARY} !important;
  color: {BRAND_TEXT} !important;
  border-radius: 10px;
}}
button {{ border-radius: 10px; }}
</style>
""", unsafe_allow_html=True)

# Header & logo
try:
    st.image("assets/logo.png", width=220)
except Exception:
    pass
st.title("🧩 Data Playground – CRM CSV → Dashboards & Rapports")
st.caption("Branding Lalaleads appliqué à l’interface, aux graphiques et aux exports.")

# Plotly theme
PLOTLY_TEMPLATE = dict(
    layout=dict(
        font=dict(color=BRAND_TEXT),
        paper_bgcolor=BRAND_BG,
        plot_bgcolor=BRAND_BG,
        legend=dict(bgcolor="rgba(0,0,0,0)", bordercolor=GRID_COLOR),
        xaxis=dict(gridcolor=GRID_COLOR, zerolinecolor=GRID_COLOR),
        yaxis=dict(gridcolor=GRID_COLOR, zerolinecolor=GRID_COLOR),
    )
)
COLOR_SEQUENCE = [BRAND_PRIMARY, BRAND_TEXT, BRAND_MUTED]

POSSIBLE_DELIMS = [",", ";", "\t", "|"]

@st.cache_data(show_spinner=False)
def read_csv_smart(file, encoding="utf-8", delimiter=None):
    file.seek(0)
    try:
        df = pd.read_csv(file, encoding=encoding, sep=delimiter)
        return df
    except Exception:
        pass
    for d in POSSIBLE_DELIMS:
        file.seek(0)
        try:
            df = pd.read_csv(file, encoding=encoding, sep=d)
            return df
        except Exception:
            continue
    file.seek(0)
    try:
        df = pd.read_excel(file)
        return df
    except Exception as e:
        raise e

DATE_HINTS = ["date", "created", "closed", "closing", "timestamp", "time"]
AMOUNT_HINTS = ["amount", "montant", "value", "revenue", "ca", "mrr", "arr", "price"]
CLIENT_HINTS = ["client", "account", "company", "prospect", "customer", "compte"]
CATEGORY_HINTS = ["product", "service", "segment", "category", "pipeline", "stage", "statut", "status"]
ID_HINTS = ["id", "deal", "opportunity"]

def guess_column(cols, hints):
    cols_lower = {c.lower(): c for c in cols}
    for h in hints:
        for c in cols_lower:
            if h in c:
                return cols_lower[c]
    return None

# Sidebar
st.sidebar.header("⬆️ Import CSV CRM")
files = st.sidebar.file_uploader(
    "Glissez-déposez 1 ou plusieurs fichiers CSV/XLSX",
    type=["csv", "xlsx"],
    accept_multiple_files=True,
)
encoding = st.sidebar.selectbox("Encodage", ["utf-8", "latin-1", "cp1252"], index=0)

logo_file = st.sidebar.file_uploader("Logo (pour exports)", type=["png","jpg","jpeg"])
logo_img = None
if logo_file is not None:
    logo_img = Image.open(logo_file).convert("RGBA")
else:
    try:
        logo_img = Image.open("assets/logo.png").convert("RGBA")
    except Exception:
        logo_img = None

raw_dfs = []
if files:
    for f in files:
        df = read_csv_smart(f, encoding=encoding)
        df["__source_file"] = f.name
        raw_dfs.append(df)

if len(raw_dfs) == 0:
    st.info("Chargez vos exports CRM pour commencer. Exemple de colonnes attendues: Date, Montant, Client, Catégorie. Un fichier d'exemple est disponible dans le repo (`sample_lalaleads.csv`).")
    st.stop()

raw = pd.concat(raw_dfs, ignore_index=True)
raw_cols = list(raw.columns)

st.sidebar.markdown("---")
st.sidebar.subheader("🧩 Mapping des colonnes")

guess_date = guess_column(raw_cols, DATE_HINTS) or st.sidebar.selectbox("Colonne date", options=[None] + raw_cols, index=0)
if not guess_date:
    guess_date = st.sidebar.selectbox("Colonne date", options=[None] + raw_cols, index=0)

guess_amount = guess_column(raw_cols, AMOUNT_HINTS) or st.sidebar.selectbox("Colonne montant", options=[None] + raw_cols, index=0)
if not guess_amount:
    guess_amount = st.sidebar.selectbox("Colonne montant", options=[None] + raw_cols, index=0)

guess_client = guess_column(raw_cols, CLIENT_HINTS) or st.sidebar.selectbox("Colonne client", options=[None] + raw_cols, index=0)
if not guess_client:
    guess_client = st.sidebar.selectbox("Colonne client", options=[None] + raw_cols, index=0)

guess_category = guess_column(raw_cols, CATEGORY_HINTS) or st.sidebar.selectbox("Colonne catégorie/statut", options=[None] + raw_cols, index=0)
if not guess_category:
    guess_category = st.sidebar.selectbox("Colonne catégorie/statut", options=[None] + raw_cols, index=0)

work = raw.copy()

# Parse date
if guess_date:
    try:
        work[guess_date] = pd.to_datetime(work[guess_date], errors='coerce')
    except Exception:
        pass

# Parse amount
if guess_amount:
    work[guess_amount] = (
        work[guess_amount]
        .astype(str)
        .str.replace(" ", "", regex=False)
        .str.replace("€", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.extract(r"([-+]?[0-9]*\.?[0-9]+)")[0]
    )
    work[guess_amount] = pd.to_numeric(work[guess_amount], errors='coerce')

# Filters
st.sidebar.subheader("🔎 Filtres")
if guess_date and work[guess_date].dropna().size > 0:
    min_d = pd.to_datetime(work[guess_date]).min()
    max_d = pd.to_datetime(work[guess_date]).max()
    d_from, d_to = st.sidebar.date_input(
        "Période",
        value=(min_d.date(), max_d.date()),
        min_value=min_d.date(),
        max_value=max_d.date(),
    )
    mask = (work[guess_date] >= pd.to_datetime(d_from)) & (work[guess_date] <= pd.to_datetime(d_to) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1))
    work = work.loc[mask]

if guess_client:
    clients = ["(Tous)"] + sorted([c for c in work[guess_client].dropna().astype(str).unique()])
    chosen_client = st.sidebar.selectbox("Client", clients)
    if chosen_client != "(Tous)":
        work = work[work[guess_client].astype(str) == chosen_client]

if guess_category:
    cats = ["(Toutes)"] + sorted([c for c in work[guess_category].dropna().astype(str).unique()])
    chosen_cat = st.sidebar.selectbox("Catégorie / Statut", cats)
    if chosen_cat != "(Toutes)":
        work = work[work[guess_category].astype(str) == chosen_cat]

freq = st.sidebar.radio("Fréquence d'analyse", ["Hebdomadaire", "Mensuelle"], index=1)
rule = "W-MON" if freq == "Hebdomadaire" else "MS"

st.sidebar.markdown("---")
report_title = st.sidebar.text_input("Titre du rapport", value=f"Rapport {freq} – {datetime.now().strftime('%Y-%m-%d')}")
company_name = st.sidebar.text_input("Nom de l'entreprise / client", value="Lalaleads")
btn_pptx = st.sidebar.button("📤 Exporter en PowerPoint (.pptx)")
btn_pdf = st.sidebar.button("📄 Exporter en PDF (.pdf)")

# Checks
if guess_date is None or work[guess_date].dropna().empty:
    st.warning("⚠️ Aucune colonne de date valide détectée. Merci de mapper une colonne Date dans la sidebar.")
    st.dataframe(work)
    st.stop()

work = work.dropna(subset=[guess_date]).sort_values(by=guess_date)

# Aggregations
if guess_amount:
    ts = work.set_index(guess_date).groupby(pd.Grouper(freq=rule))[guess_amount].agg(["sum", "mean", "count"]).reset_index()
else:
    ts = work.set_index(guess_date).groupby(pd.Grouper(freq=rule)).size().reset_index(name="count")

# KPIs
kpi_cols = st.columns(4)
if guess_amount:
    total = work[guess_amount].sum(skipna=True)
    avg = work[guess_amount].mean(skipna=True)
    n = work.shape[0]
    last_period = ts.iloc[-1]["sum"] if "sum" in ts.columns and not ts.empty else 0
    prev_period = ts.iloc[-2]["sum"] if "sum" in ts.columns and ts.shape[0] > 1 else 0
    delta = last_period - prev_period
    kpi_cols[0].metric("CA total (filtré)", f"{total:,.2f}")
    kpi_cols[1].metric("Panier moyen", f"{avg:,.2f}")
    kpi_cols[2].metric("Transactions", f"{n}")
    kpi_cols[3].metric(f"{freq} dernier(e)", f"{last_period:,.2f}", delta=f"{delta:,.2f}")
else:
    n = work.shape[0]
    last_period = ts.iloc[-1]["count"] if not ts.empty else 0
    prev_period = ts.iloc[-2]["count"] if ts.shape[0] > 1 else 0
    delta = last_period - prev_period
    kpi_cols[0].metric("Lignes (filtré)", f"{n}")
    kpi_cols[3].metric(f"{freq} dernier(e)", f"{last_period}", delta=f"{delta}")

st.markdown("---")

# Charts
charts = {}
if guess_amount:
    fig_ts = px.line(ts, x=guess_date, y="sum", title=f"{freq}: CA", template=PLOTLY_TEMPLATE, color_discrete_sequence=COLOR_SEQUENCE)
else:
    fig_ts = px.line(ts, x=guess_date, y="count", title=f"{freq}: Volume", template=PLOTLY_TEMPLATE, color_discrete_sequence=COLOR_SEQUENCE)
st.plotly_chart(fig_ts, use_container_width=True)
charts["Séries temporelles"] = fig_ts

if guess_amount and "client" in [c.lower() for c in work.columns]:
    # Try to find the mapped client column name
    client_col = next((c for c in work.columns if c.lower() == guess_client.lower()), guess_client)
else:
    client_col = guess_client

if client_col and guess_amount and client_col in work.columns:
    top_clients = work.groupby(client_col, dropna=True)[guess_amount].sum().sort_values(ascending=False).head(15).reset_index()
    fig_clients = px.bar(top_clients, x=client_col, y=guess_amount, title="Top clients (CA)", template=PLOTLY_TEMPLATE, color_discrete_sequence=[BRAND_PRIMARY])
    st.plotly_chart(fig_clients, use_container_width=True)
    charts["Top clients (CA)"] = fig_clients

if guess_category and guess_amount and guess_category in work.columns:
    cat = work.groupby(guess_category, dropna=True)[guess_amount].sum().sort_values(ascending=False).reset_index()
    fig_cat = px.bar(cat, x=guess_category, y=guess_amount, title="Répartition par catégorie/statut", template=PLOTLY_TEMPLATE, color_discrete_sequence=[BRAND_PRIMARY])
    st.plotly_chart(fig_cat, use_container_width=True)
    charts["Répartition par catégorie/statut"] = fig_cat

st.markdown("### Données filtrées")
st.dataframe(work, use_container_width=True)

@st.cache_data(show_spinner=False)
def fig_to_png_bytes(fig):
    return fig.to_image(format="png", scale=2)

def export_pptx(title, company, charts_dict, kpis, logo=None):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    slide.placeholders[1].text = company
    if logo is not None:
        bio_logo = io.BytesIO()
        logo.save(bio_logo, format="PNG")
        bio_logo.seek(0)
        slide.shapes.add_picture(bio_logo, Inches(9.0), Inches(0.2), height=Inches(0.6))

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "KPIs"
    left, top = Inches(0.5), Inches(1.2)
    txbox = slide.shapes.add_textbox(left, top, Inches(9), Inches(4.5))
    tf = txbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.font.size = Pt(18)
    for label, value in kpis:
        run = p.add_run()
        run.text = f"• {label}: {value}\n"
        run.font.size = Pt(18)

    for name, fig in charts_dict.items():
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = name
        png = fig_to_png_bytes(fig)
        image_stream = io.BytesIO(png)
        slide.shapes.add_picture(image_stream, Inches(0.5), Inches(1.5), width=Inches(9))

    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio

def export_pdf(title, company, charts_dict, kpis, logo=None):
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    width, height = A4

    c.setFillColorRGB(0,0,0)
    c.rect(0, 0, width, height, fill=1, stroke=0)
    c.setFillColorRGB(1,1,1)
    c.setFont("Helvetica-Bold", 22)
    c.drawString(2*cm, height - 3*cm, title)
    c.setFont("Helvetica", 12)
    c.drawString(2*cm, height - 4*cm, company)
    r,g,b = tuple(int(BRAND_PRIMARY.strip('#')[i:i+2], 16)/255 for i in (0,2,4))
    c.setFillColorRGB(r,g,b)
    c.rect(2*cm, height - 4.2*cm, width - 4*cm, 3, fill=1, stroke=0)
    if logo is not None:
        bio_logo = io.BytesIO()
        logo.save(bio_logo, format="PNG")
        bio_logo.seek(0)
        c.drawImage(bio_logo, width-5*cm, height-3.5*cm, 3.5*cm, 1.2*cm, mask='auto')
    c.showPage()

    c.setFillColorRGB(0,0,0)
    c.rect(0, 0, width, height, fill=1, stroke=0)
    c.setFillColorRGB(1,1,1)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(2*cm, height - 2.5*cm, "KPIs")
    c.setFont("Helvetica", 12)
    y = height - 4*cm
    for label, value in kpis:
        c.drawString(2*cm, y, f"• {label}: {value}")
        y -= 0.8*cm
    c.showPage()

    for name, fig in charts_dict.items():
        png = fig_to_png_bytes(fig)
        img_stream = io.BytesIO(png)
        im = Image.open(img_stream)
        c.setFillColorRGB(1,1,1)
        c.rect(0, 0, width, height, fill=1, stroke=0)
        c.setFillColorRGB(0,0,0)
        c.setFont("Helvetica-Bold", 14)
        c.drawString(2*cm, height - 2.0*cm, name)
        max_w, max_h = width - 4*cm, height - 6*cm
        iw, ih = im.size
        scale = min(max_w/iw, max_h/ih)
        w, h = iw*scale, ih*scale
        c.drawInlineImage(im, (width - w)/2, (height - h)/2 - 0.5*cm, w, h)
        c.showPage()

    c.save()
    buffer.seek(0)
    return buffer

# KPI list for exports
if guess_amount:
    kpis = [
        ("CA total (filtré)", f"{work[guess_amount].sum(skipna=True):,.2f}"),
        ("Panier moyen", f"{work[guess_amount].mean(skipna=True):,.2f}"),
        ("Transactions", f"{work.shape[0]}"),
        (f"{freq} dernier(e)", f"{(ts.iloc[-1]['sum'] if not ts.empty else 0):,.2f}"),
    ]
else:
    kpis = [
        ("Lignes (filtré)", f"{work.shape[0]}"),
        (f"{freq} dernier(e)", f"{(ts.iloc[-1]['count'] if not ts.empty else 0)}"),
    ]

if btn_pptx:
    bio = export_pptx(report_title, company_name, charts, kpis, logo=logo_img)
    st.download_button(
        "Télécharger le rapport PowerPoint",
        data=bio,
        file_name=f"{report_title.replace(' ', '_')}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )

if btn_pdf:
    pdf = export_pdf(report_title, company_name, charts, kpis, logo=logo_img)
    st.download_button(
        "Télécharger le rapport PDF",
        data=pdf,
        file_name=f"{report_title.replace(' ', '_')}.pdf",
        mime="application/pdf",
    )

with st.expander("❓ Conseils de mapping et bonnes pratiques"):
    st.write(
        """
        - **Date**: `created_at`, `close_date`, `date`… détecté automatiquement, mapping manuel possible.
        - **Montant**: supporte `1 234,56`, `1234.56`, `€1.234,56` (normalisé automatiquement).
        - **Client**: `client`, `account`, `company`, `customer`…
        - **Catégorie/Statut**: `stage`, `pipeline`, `product`, `segment`…
        - **Exports**: .PPTX et .PDF intègrent le logo et les couleurs Lalaleads.
        - **Fréquences**: Hebdo (du lundi) et Mensuel (début de mois).
        """
    )

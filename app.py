import contextlib
import io
import uuid
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# Konfigurasi Halaman (Wide Layout)
st.set_page_config(
    page_title="MONITA Area 3 · Media Monitoring",
    page_icon="📊",
    layout="wide",
)

# --- KONSTANTA WARNA & KONFIGURASI AREA 3 ---
OPERATOR_ORDER = ["Telkomsel", "XLSmart", "Indosat", "Lainnya"]
OPERATOR_COLORS = {
    "Telkomsel": "#dc2626",
    "XLSmart": "#7c3aed",
    "Indosat": "#d97706",
    "Lainnya": "#94A3B8",
}
WILAYAH_LIST = ["Jateng & DIY", "Jatim", "Balnus"]
DEFAULT_START_DATE = pd.to_datetime("2026-11-01")
DEFAULT_END_DATE = pd.to_datetime("today").normalize()

# --- LOAD DATA DARI GOOGLE SHEETS CSV ---
SHEET_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vSagGREXvnH3FDfKWaPqxwWsgrY7gniCSTdLu1iWmMU2rbiDVhgBo8siG2S7nA1dDifRZCVPdTFgqsy/pub?gid=0&single=true&output=csv"


# --- FUNGSI PEMBANTU KONVERSI EXCEL (.XLSX) ---
def convert_df_to_excel(df):
  output = io.BytesIO()
  df_export = df.copy()
  if "tanggal" in df_export.columns and pd.api.types.is_datetime64_any_dtype(
      df_export["tanggal"]
  ):
    df_export["tanggal"] = df_export["tanggal"].dt.strftime("%d-%m-%Y")
  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    df_export.to_excel(writer, index=False, sheet_name="Data Berita A3")
  return output.getvalue()


# --- DEFINISI MVP: FULL-WIDTH FIXED CONTAINER (RESPONSIF MOBILE & DESKTOP) ---
@contextlib.contextmanager
def fixed_container(y=0, y_unit="px", background_color="#FFFFFF"):
  unique_id = str(uuid.uuid4()).replace("-", "")[:8]
  container_key = f"fixed_box_{unique_id}"

  y_val = f"{y}{y_unit}" if isinstance(y, (int, float)) else y

  st.markdown(
      f"""
        <style>
        /* Background halaman utama light grey */
        .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main {{
            background-color: #F8FAFC !important;
        }}
        
        [data-testid="stMainBlockContainer"], .block-container {{
            padding-top: 1rem !important;
            background-color: #F8FAFC !important;
        }}

        /* Styling Full-Width Fixed Container (Filter Bar di Atas) - DESKTOP */
        div.st-key-{container_key} {{
            position: fixed !important;
            top: {y_val} !important;
            left: 50% !important;
            right: 50% !important;
            margin-left: -50vw !important;
            margin-right: -50vw !important;
            width: 100vw !important;
            z-index: 999999 !important;
            background-color: {background_color} !important;
            padding: 14px max(calc((100vw - 1440px) / 2 + 32px), 32px) !important;
            border-radius: 0px 0px 12px 12px !important;
            border-bottom: 1px solid #E2E8F0 !important;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05) !important;
            box-sizing: border-box !important;
        }}

        /* KHUSUS HP / MOBILE (Layar di bawah 768px): Matikan fixed agar tidak menutupi layar */
        @media (max-width: 768px) {{
            div.st-key-{container_key} {{
                position: relative !important;
                top: auto !important;
                left: auto !important;
                right: auto !important;
                margin-left: 0 !important;
                margin-right: 0 !important;
                width: 100% !important;
                padding: 12px !important;
                border-radius: 12px !important;
                box-sizing: border-box !important;
            }}
        }}
        </style>
    """,
      unsafe_allow_html=True,
  )

  with st.container(key=container_key):
    yield


# --- CUSTOM CSS GLOBAL UNTUK MEMASTIKAN CARDS TETAP PUTIH ---
st.markdown(
    """
    <style>
    [data-testid="stHeader"] {
        background-color: #FFFFFF !important;
    }
    
    .main .block-container {
        max-width: 1440px;
        padding-right: 32px;
        padding-left: 32px;
        margin: 0 auto;
        overflow: visible !important;
    }

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, Roboto, Helvetica, sans-serif;
        font-size: 14px;
        color: #1E293B;
    }

    /* Memastikan seluruh Card & Metric Box BERWARNA PUTIH SOLID */
    .st-key-card_sov_area3, .st-key-card_kategori, .st-key-card_sentimen,
    .st-key-card_jateng_diy, .st-key-card_jatim, .st-key-card_balnus, .st-key-card_tabel,
    [class*="st-key-metric_box_"],
    [data-testid="stContainer"][data-baseweb="block"] {
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 12px !important;
        padding: 20px !important;
        box-shadow: 0 1px 3px rgba(0, 0, 0, 0.02) !important;
    }

    .metric-title {
        font-size: 12px;
        color: #64748B;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 6px;
    }
    .metric-value {
        font-size: 26px;
        font-weight: 700;
        color: #0F172A;
    }
    </style>
""",
    unsafe_allow_html=True,
)

# --- INISIALISASI SESSION STATE & HISTORY ---
if "filter_wilayah" not in st.session_state:
  st.session_state.filter_wilayah = "Area"
if "filter_periode" not in st.session_state:
  st.session_state.filter_periode = [DEFAULT_START_DATE, DEFAULT_END_DATE]
if "op_telkomsel" not in st.session_state:
  st.session_state.op_telkomsel = True
if "op_xlsmart" not in st.session_state:
  st.session_state.op_xlsmart = True
if "op_indosat" not in st.session_state:
  st.session_state.op_indosat = True
if "op_lainnya" not in st.session_state:
  st.session_state.op_lainnya = True

if "history_state" not in st.session_state:
  st.session_state.history_state = []


def save_current_state():
  current_snapshot = {
      "wilayah": st.session_state.filter_wilayah,
      "periode": st.session_state.filter_periode,
      "tsel": st.session_state.op_telkomsel,
      "xl": st.session_state.op_xlsmart,
      "isat": st.session_state.op_indosat,
      "lainnya": st.session_state.op_lainnya,
  }
  if (
      not st.session_state.history_state
      or st.session_state.history_state[-1] != current_snapshot
  ):
    st.session_state.history_state.append(current_snapshot)


def go_back():
  if len(st.session_state.history_state) > 1:
    st.session_state.history_state.pop()
    prev_state = st.session_state.history_state[-1]
    st.session_state.filter_wilayah = prev_state["wilayah"]
    st.session_state.filter_periode = prev_state["periode"]
    st.session_state.op_telkomsel = prev_state["tsel"]
    st.session_state.op_xlsmart = prev_state["xl"]
    st.session_state.op_indosat = prev_state["isat"]
    st.session_state.op_lainnya = prev_state["lainnya"]


def reset_filters():
  st.session_state.filter_wilayah = "Area"
  st.session_state.filter_periode = [DEFAULT_START_DATE, DEFAULT_END_DATE]
  st.session_state.op_telkomsel = True
  st.session_state.op_xlsmart = True
  st.session_state.op_indosat = True
  st.session_state.op_lainnya = True
  st.session_state.history_state.clear()


@st.cache_data(ttl=300)
def load_data(url):
  try:
    df = pd.read_csv(url)
    df.columns = [str(c).strip().lower() for c in df.columns]
    if "tanggal" in df.columns:
      df["tanggal"] = pd.to_datetime(
          df["tanggal"], dayfirst=True, errors="coerce"
      )
    return df
  except Exception:
    data_dummy = {
        "no": [1, 2, 3, 4, 5, 6, 7, 8],
        "judul berita": [
            "Telkomsel Perluas Jaringan 5G di Semarang dan Yogyakarta",
            "IM3 Hadirkan Paket Internet Hemat di Surabaya",
            "XLSmart Tingkatkan Kapasitas Fiberisasi di Denpasar",
            "Telkomsel Gelar Program UMKM Digital di Malang",
            "Indosat Perkuat Sinyal di Wilayah Mataram dan Lombok",
            "Telkomsel Siaga Jaringan di Jalur Wisata Solo",
            "MyRepublic Perluas Jangkauan Internet Rumah di Sidoarjo",
            "XLSmart Luncurkan Promo Kartu Perdana di Kupang",
        ],
        "operator": [
            "Telkomsel",
            "Indosat",
            "XLSmart",
            "Telkomsel",
            "Indosat",
            "Telkomsel",
            "Lainnya",
            "XLSmart",
        ],
        "link berita": [f"https://example.com/berita-a3-{i}" for i in range(1, 9)],
        "tanggal": [
            "02-11-2026",
            "05-11-2026",
            "08-11-2026",
            "11-11-2026",
            "14-11-2026",
            "17-11-2026",
            "19-11-2026",
            "21-11-2026",
        ],
        "wilayah": [
            "Jateng & DIY",
            "Jatim",
            "Balnus",
            "Jatim",
            "Balnus",
            "Jateng & DIY",
            "Jatim",
            "Balnus",
        ],
        "kategori berita": [
            "Network",
            "Sales",
            "Network",
            "Corporate Image",
            "Network",
            "Network",
            "Network",
            "Sales",
        ],
        "sentiment": [
            "Positif",
            "Positif",
            "Positif",
            "Positif",
            "Positif",
            "Positif",
            "Positif",
            "Positif",
        ],
        "metode pengumpulan": ["Otomatis"] * 8,
    }
    df_dummy = pd.DataFrame(data_dummy)
    df_dummy["tanggal"] = pd.to_datetime(df_dummy["tanggal"], dayfirst=True)
    return df_dummy


df = load_data(SHEET_CSV_URL)

if not st.session_state.history_state:
  save_current_state()


# --- HELPER PENCOCOKAN & AGREGASI OPERATOR ---
def filter_by_operators(dataframe, selected_ops):
  if dataframe.empty or not selected_ops:
    return dataframe.iloc[0:0]
  selected_lower = {op.lower() for op in selected_ops}
  mask = (
      dataframe["operator"]
      .fillna("")
      .astype(str)
      .apply(
          lambda val: any(
              part.strip().lower() in selected_lower for part in val.split(",")
          )
      )
  )
  return dataframe[mask]


def count_operator_mentions(dataframe, selected_ops=None):
  counts = {op: 0 for op in OPERATOR_ORDER}
  if dataframe.empty:
    return counts
  allowed = (
      {op.lower() for op in selected_ops}
      if selected_ops is not None
      else {op.lower() for op in OPERATOR_ORDER}
  )
  for val in dataframe["operator"].fillna("").astype(str):
    for part in val.split(","):
      clean_op = part.strip()
      for target in OPERATOR_ORDER:
        if clean_op.lower() == target.lower() and target.lower() in allowed:
          counts[target] += 1
  return counts


def build_operator_pie(counts_dict, total_articles, height=200):
  labels = [op for op in OPERATOR_ORDER if counts_dict.get(op, 0) > 0]
  values = [counts_dict[op] for op in labels]
  if not labels:
    labels = OPERATOR_ORDER
    values = [0, 0, 0, 0]
  colors = [OPERATOR_COLORS[op] for op in labels]

  fig = go.Figure(
      data=[
          go.Pie(
              labels=labels,
              values=values,
              hole=0.65,
              domain=dict(x=[0, 0.65]),
              marker_colors=colors,
              marker=dict(line=dict(color="#ffffff", width=2)),
              pull=[0.03] * len(labels),
          )
      ]
  )
  fig.update_layout(
      showlegend=True,
      legend=dict(orientation="v", x=0.72, y=0.5, font=dict(size=11)),
      margin=dict(t=5, b=5, l=5, r=5),
      height=height,
      paper_bgcolor="rgba(0,0,0,0)",
      plot_bgcolor="rgba(0,0,0,0)",
      annotations=[
          dict(
              text=(
                  f"<b>{total_articles}</b><br><span style='font-size:10px;"
                  " color:#64748b;'>Total Berita</span>"
              ),
              x=0.325,
              y=0.5,
              xanchor="center",
              yanchor="middle",
              showarrow=False,
              font_size=15,
          )
      ],
  )
  return fig


# =========================================================================
# 1. FILTER BAR FULL-WIDTH
# =========================================================================
with fixed_container(y=0):
  st.markdown(
      "<div style='font-size: 13px; font-weight: 600; color: #0F172A;"
      " margin-bottom: 6px;'>🔍 Filter Data Berita</div>",
      unsafe_allow_html=True,
  )
  f_col1, f_col2, f_col3, f_col4, f_col5 = st.columns(
      [2.3, 1.4, 2.5, 0.65, 0.65]
  )

  with f_col1:
    st.markdown(
        "<span style='font-size: 11px; font-weight: 600;"
        " color: #64748B;'>Wilayah</span>",
        unsafe_allow_html=True,
    )
    pilihan_wilayah = st.radio(
        "Wilayah",
        ["Area"] + WILAYAH_LIST,
        key="filter_wilayah",
        horizontal=True,
        label_visibility="collapsed",
    )

  with f_col2:
    st.markdown(
        "<span style='font-size: 11px; font-weight: 600;"
        " color: #64748B;'>Periode</span>",
        unsafe_allow_html=True,
    )
    periode = st.date_input(
        "Periode", key="filter_periode", label_visibility="collapsed"
    )

  with f_col3:
    st.markdown(
        "<span style='font-size: 11px; font-weight: 600;"
        " color: #64748B;'>Operator</span>",
        unsafe_allow_html=True,
    )
    c_op1, c_op2, c_op3, c_op4 = st.columns(4)
    with c_op1:
      chk_tsel = st.checkbox("Telkomsel", key="op_telkomsel")
    with c_op2:
      chk_xl = st.checkbox("XLSmart", key="op_xlsmart")
    with c_op3:
      chk_isat = st.checkbox("Indosat", key="op_indosat")
    with c_op4:
      chk_other = st.checkbox("Lainnya", key="op_lainnya")

    operators = []
    if chk_tsel:
      operators.append("Telkomsel")
    if chk_xl:
      operators.append("XLSmart")
    if chk_isat:
      operators.append("Indosat")
    if chk_other:
      operators.append("Lainnya")

  with f_col4:
    st.markdown(
        "<span style='font-size: 11px; font-weight: 600; color:"
        " transparent;'>Back</span>",
        unsafe_allow_html=True,
    )
    st.button(
        "⬅️ Back",
        on_click=go_back,
        use_container_width=True,
        help="Kembali ke filter sebelumnya",
    )

  with f_col5:
    st.markdown(
        "<span style='font-size: 11px; font-weight: 600; color:"
        " transparent;'>Reset</span>",
        unsafe_allow_html=True,
    )
    st.button("🔄 Reset", on_click=reset_filters, use_container_width=True)

save_current_state()

# --- PROSES FILTERING DATA ---
df_date_op = filter_by_operators(df.copy(), operators)
if (
    isinstance(periode, (list, tuple))
    and len(periode) == 2
    and "tanggal" in df_date_op.columns
):
  start_date, end_date = pd.to_datetime(periode[0]), pd.to_datetime(periode[1])
  df_date_op = df_date_op[
      (df_date_op["tanggal"] >= start_date)
      & (df_date_op["tanggal"] <= end_date)
  ]

# Data kebal filter wilayah (untuk SOV Area 3 & kartu per wilayah)
df_area3_sov = df_date_op.copy()

# Data mengikuti seluruh filter termasuk wilayah
df_filtered = df_date_op.copy()
if pilihan_wilayah != "Area":
  df_filtered = df_filtered[
      df_filtered["wilayah"].str.strip().str.lower()
      == pilihan_wilayah.lower()
  ]


def handle_pie_click(event_selection, region_name="Area"):
  if (
      event_selection
      and "selection" in event_selection
      and event_selection["selection"]["points"]
  ):
    point = event_selection["selection"]["points"][0]
    if "label" in point:
      clicked_op = point["label"]
      st.session_state.op_telkomsel = clicked_op == "Telkomsel"
      st.session_state.op_xlsmart = clicked_op == "XLSmart"
      st.session_state.op_indosat = clicked_op == "Indosat"
      st.session_state.op_lainnya = clicked_op == "Lainnya"
      if region_name != "Area":
        st.session_state.filter_wilayah = region_name
      save_current_state()
      st.rerun()


# --- SPACING RESPONSIF (DESKTOP VS MOBILE) ---
st.markdown(
    """
    <style>
    .content-spacer {
        margin-top: 140px;
    }
    @media (max-width: 768px) {
        .content-spacer {
            margin-top: 15px !important;
        }
    }
    </style>
    <div class='content-spacer'></div>
""",
    unsafe_allow_html=True,
)

# =========================================================================
# 2. HEADER JUDUL DASHBOARD
# =========================================================================
col_head1, col_head2 = st.columns([3, 1])
with col_head1:
  st.title("Dashboard MONITA Area 3")
  st.markdown(
      "<p style='color: #64748B; font-size: 13px; margin-top: -10px;"
      " margin-bottom: 15px;'>MONITA (Media Monitoring Telkomsel"
      " Nasional)</p>",
      unsafe_allow_html=True,
  )
with col_head2:
  st.markdown(
      "<p style='text-align: right; font-size: 12px; color: #64748B;'>Jateng"
      " & DIY · Jatim · Balnus</p>",
      unsafe_allow_html=True,
  )

# --- AREA KONTEN RINGKASAN ---
st.markdown("<div style='margin-top: 20px;'></div>", unsafe_allow_html=True)

col_info_title, col_info_note = st.columns([3, 1])
with col_info_title:
  st.markdown(
      "<h3 style='font-size: 20px; font-weight: 700; color: #0F172A;"
      " margin-bottom: 15px;'>Ringkasan pemberitaan</h3>",
      unsafe_allow_html=True,
  )
with col_info_note:
  st.markdown(
      "<p style='text-align: right; font-size: 11px; color: #64748B;'>Seluruh"
      " kartu & daftar berita mengikuti filter</p>",
      unsafe_allow_html=True,
  )

total_berita = len(df_filtered)
op_counts_filtered = count_operator_mentions(df_filtered, operators)

m1, m2, m3, m4, m5 = st.columns(5)
with m1:
  with st.container(border=True, key="metric_box_1"):
    st.markdown(
        "<div class='metric-title'>Total Berita 📄</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div class='metric-value'>{total_berita} <span style='font-size:"
        " 13px; font-weight: normal; color: #64748B;'>berita</span></div>",
        unsafe_allow_html=True,
    )
with m2:
  with st.container(border=True, key="metric_box_2"):
    st.markdown(
        "<div class='metric-title'><span style='color:#dc2626'>●</span>"
        " Telkomsel</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div class='metric-value'>{op_counts_filtered['Telkomsel']} <span"
        " style='font-size: 13px; font-weight: normal; color:"
        " #64748B;'>berita</span></div>",
        unsafe_allow_html=True,
    )
with m3:
  with st.container(border=True, key="metric_box_3"):
    st.markdown(
        "<div class='metric-title'><span style='color:#7c3aed'>●</span>"
        " XLSmart</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div class='metric-value'>{op_counts_filtered['XLSmart']} <span"
        " style='font-size: 13px; font-weight: normal; color:"
        " #64748B;'>berita</span></div>",
        unsafe_allow_html=True,
    )
with m4:
  with st.container(border=True, key="metric_box_4"):
    st.markdown(
        "<div class='metric-title'><span style='color:#d97706'>●</span>"
        " Indosat</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div class='metric-value'>{op_counts_filtered['Indosat']} <span"
        " style='font-size: 13px; font-weight: normal; color:"
        " #64748B;'>berita</span></div>",
        unsafe_allow_html=True,
    )
with m5:
  with st.container(border=True, key="metric_box_5"):
    st.markdown(
        "<div class='metric-title'><span style='color:#94A3B8'>●</span>"
        " Lainnya</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div class='metric-value'>{op_counts_filtered['Lainnya']} <span"
        " style='font-size: 13px; font-weight: normal; color:"
        " #64748B;'>berita</span></div>",
        unsafe_allow_html=True,
    )

st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

# --- BAGIAN GRAFIK UTAMA ---
c1, c2, c3 = st.columns([1.2, 1.2, 1.3])

with c1:
  with st.container(border=True, key="card_sov_area3"):
    col_t1, col_t2 = st.columns([3, 1])
    with col_t1:
      st.markdown(
          "<div style='font-size: 15px; font-weight: 600; color:"
          " #0F172A;'>Operator SOV Area 3</div>",
          unsafe_allow_html=True,
      )
    with col_t2:
      st.markdown(
          "<div style='text-align: right;'><span style='background: #E2E8F0;"
          " padding: 2px 6px; border-radius: 4px; font-size: 10px; font-weight:"
          " 600; color: #475569;'>FILTER</span></div>",
          unsafe_allow_html=True,
      )
    st.markdown(
        "<div style='font-size: 11px; color: #64748B; margin-bottom:"
        " 5px;'>Mengikuti filter operator & tanggal</div>",
        unsafe_allow_html=True,
    )

    sov_counts_dict = count_operator_mentions(df_area3_sov, operators)
    fig_sov = build_operator_pie(
        sov_counts_dict, len(df_area3_sov), height=200
    )

    selected_sov = st.plotly_chart(
        fig_sov,
        use_container_width=True,
        key="chart_sov_area3",
        on_select="rerun",
        selection_mode="points",
    )
    handle_pie_click(selected_sov, region_name="Area")
    st.markdown(
        "<div style='font-size: 11px; color: #64748B; margin-top: 5px;'>🔒"
        " Kebal terhadap filter wilayah.</div>",
        unsafe_allow_html=True,
    )

with c2:
  with st.container(border=True, key="card_kategori"):
    st.markdown(
        "<div style='font-size: 15px; font-weight: 600; color:"
        " #0F172A;'>Kategori berita</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<div style='font-size: 11px; color: #64748B; margin-bottom: 2px;'>Jumlah"
        " pemberitaan per kategori</div>",
        unsafe_allow_html=True,
    )

    cat_counts = (
        df_filtered["kategori berita"].value_counts()
        if "kategori berita" in df_filtered.columns
        else pd.Series(dtype=int)
    )
    cat_labels = ["Corporate Image", "Sales", "Network", "Others"]
    y_cat = [int(cat_counts.get(cat, 0)) for cat in cat_labels]
    max_y = max(y_cat) if max(y_cat) > 0 else 10

    fig_cat = px.bar(
        x=cat_labels,
        y=y_cat,
        text=y_cat,
        color_discrete_sequence=["#1E3A8A"],
    )
    fig_cat.update_traces(
        textposition="outside",
        textfont=dict(size=12, color="#0F172A", weight="bold"),
        cliponaxis=False,
    )
    fig_cat.update_layout(
        xaxis_title="",
        yaxis_title="",
        yaxis=dict(range=[0, max_y * 1.2], showgrid=True, gridcolor="#F1F5F9"),
        margin=dict(t=25, b=0, l=0, r=0),
        height=265,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
    )
    st.plotly_chart(fig_cat, use_container_width=True, key="chart_kategori")

with c3:
  with st.container(border=True, key="card_sentimen"):
    st.markdown(
        "<div style='font-size: 15px; font-weight: 600; color:"
        " #0F172A;'>Sentimen pemberitaan</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<div style='font-size: 11px; color: #64748B; margin-bottom:"
        " 12px;'>Proporsi positif dan negatif per operator</div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        """
            <div style='display: flex; justify-content: space-between; font-size: 11px; margin-bottom: 8px;'>
                <div><span style='color: #16a34a;'>●</span> Positif &nbsp;&nbsp; <span style='color: #d97706;'>●</span> Negatif</div>
                <div style='color: #64748B;'>Negatif</div>
            </div>
        """,
        unsafe_allow_html=True,
    )

    def format_pct(val):
      rounded = round(val, 2)
      if rounded.is_integer():
        return f"{int(rounded)}%"
      return f"{rounded:.2f}".rstrip("0").rstrip(".").replace(".", ",") + "%"

    for op_name in OPERATOR_ORDER:
      df_op_sent = filter_by_operators(df_filtered, [op_name])
      total_op = len(df_op_sent)
      if total_op > 0 and "sentiment" in df_op_sent.columns:
        sent_series = (
            df_op_sent["sentiment"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.lower()
        )
        neg_cnt = int((sent_series == "negatif").sum())
        pos_cnt = total_op - neg_cnt
        pos_pct = (pos_cnt / total_op) * 100.0
        neg_pct = (neg_cnt / total_op) * 100.0
      else:
        pos_pct = 0.0
        neg_pct = 0.0

      st.markdown(
          f"""
                <div style='font-size: 12px; margin-bottom: 2px; display: flex; justify-content: space-between;'>
                    <b>{op_name}</b>
                    <span style='color: #16a34a; font-weight: 600;'>{format_pct(pos_pct)}</span>
                </div>
                <div style='display: flex; align-items: center; gap: 10px; margin-bottom: 10px;'>
                    <div style='background: #E2E8F0; border-radius: 4px; height: 8px; flex-grow: 1;'>
                        <div style='background: #16a34a; width: {min(pos_pct, 100)}%; height: 8px; border-radius: 4px;'></div>
                    </div>
                    <span style='font-size: 11px; color: #64748B; width: 42px; text-align: right;'>{format_pct(neg_pct)}</span>
                </div>
            """,
          unsafe_allow_html=True,
      )
    st.markdown(
        "<div style='font-size: 10px; color: #64748B; text-align: right;"
        " margin-top: -5px;'>Porsi negatif ditulis terpisah agar tetap"
        " terbaca.</div>",
        unsafe_allow_html=True,
    )

st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

# --- SHARE OF VOICE PER WILAYAH (3 GRAFIK SEJAJAR 1 BARIS) ---
col_sov_w1, col_sov_w2 = st.columns([3, 1])
with col_sov_w1:
  st.markdown(
      "<h3 style='font-size: 20px; font-weight: 700; color: #0F172A;"
      " margin-bottom: 15px;'>Share of voice per wilayah</h3>",
      unsafe_allow_html=True,
  )
with col_sov_w2:
  st.markdown(
      "<p style='text-align: right; font-size: 11px; color: #64748B;'>Klik"
      " potongan grafik untuk memfilter wilayah & operator</p>",
      unsafe_allow_html=True,
  )

w1, w2, w3 = st.columns(3)


def render_regional_pie_dynamic(wilayah_name, subtitle_text, key_name):
  df_reg = df_filtered[
      df_filtered["wilayah"].str.strip().str.lower() == wilayah_name.lower()
  ]
  reg_counts_dict = count_operator_mentions(df_reg, operators)
  fig = build_operator_pie(reg_counts_dict, len(df_reg), height=180)

  sel_chart = st.plotly_chart(
      fig,
      use_container_width=True,
      key=key_name,
      on_select="rerun",
      selection_mode="points",
  )
  handle_pie_click(sel_chart, region_name=wilayah_name)


with w1:
  with st.container(border=True, key="card_jateng_diy"):
    st.markdown(
        "<div style='font-size: 15px; font-weight: 600; color:"
        " #0F172A;'>Operator SOV Jateng & DIY</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<div style='font-size: 11px; color: #64748B; margin-bottom:"
        " 8px;'>Jawa Tengah & DI Yogyakarta</div>",
        unsafe_allow_html=True,
    )
    render_regional_pie_dynamic(
        "Jateng & DIY", "Jawa Tengah & DI Yogyakarta", "chart_jateng_diy"
    )

with w2:
  with st.container(border=True, key="card_jatim"):
    st.markdown(
        "<div style='font-size: 15px; font-weight: 600; color:"
        " #0F172A;'>Operator SOV Jatim</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<div style='font-size: 11px; color: #64748B; margin-bottom:"
        " 8px;'>Jawa Timur</div>",
        unsafe_allow_html=True,
    )
    render_regional_pie_dynamic("Jatim", "Jawa Timur", "chart_jatim")

with w3:
  with st.container(border=True, key="card_balnus"):
    st.markdown(
        "<div style='font-size: 15px; font-weight: 600; color:"
        " #0F172A;'>Operator SOV Balnus</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<div style='font-size: 11px; color: #64748B; margin-bottom:"
        " 8px;'>Bali & Nusa Tenggara</div>",
        unsafe_allow_html=True,
    )
    render_regional_pie_dynamic(
        "Balnus", "Bali & Nusa Tenggara", "chart_balnus"
    )

st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

# --- TABEL DAFTAR BERITA & TOMBOL DOWNLOAD EXCEL (.XLSX) ---
col_tabel_title, col_tabel_btn = st.columns([2.3, 1.7])
with col_tabel_title:
  st.markdown(
      "<h3 style='font-size: 20px; font-weight: 700; color: #0F172A;"
      " margin-bottom: 2px;'>Daftar berita</h3>",
      unsafe_allow_html=True,
  )
  st.markdown(
      "<p style='font-size: 12px; color: #64748B; margin-bottom: 10px;'>Rincian"
      " pemberitaan sesuai pilihan wilayah, periode, dan operator.</p>",
      unsafe_allow_html=True,
  )

with col_tabel_btn:
  if not df_filtered.empty:
    excel_data = convert_df_to_excel(df_filtered)
    st.download_button(
        label="📊 Download Excel (.xlsx)",
        data=excel_data,
        file_name="daftar_berita_monita_area3.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        use_container_width=True,
    )

with st.container(border=True, key="card_tabel"):
  if not df_filtered.empty:
    df_display = df_filtered.copy()
    if "tanggal" in df_display.columns and pd.api.types.is_datetime64_any_dtype(
        df_display["tanggal"]
    ):
      df_display["tanggal"] = df_display["tanggal"].dt.strftime("%d-%m-%Y")

    st.dataframe(df_display, use_container_width=True, hide_index=True)
    col_foot1, col_foot2 = st.columns([1, 1])
    with col_foot1:
      st.markdown(
          f"<p style='font-size: 11px; color: #64748B; margin: 0;'>{len(df_filtered)}"
          " baris ditampilkan dari snapshot</p>",
          unsafe_allow_html=True,
      )
    with col_foot2:
      st.markdown(
          "<p style='text-align: right; font-size: 11px; color: #64748B;"
          " margin: 0;'>Data otomatis diperbarui setiap 5 menit dari Google"
          " Sheets.</p>",
          unsafe_allow_html=True,
      )
  else:
    st.info("Tidak ada data berita yang cocok dengan filter yang dipilih.")
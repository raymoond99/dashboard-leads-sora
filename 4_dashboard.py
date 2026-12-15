import io
import math
from pathlib import Path

import folium
from folium.plugins import Fullscreen, HeatMap, MarkerCluster
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from streamlit_folium import st_folium

# ==========================================
# KONFIGURASI HALAMAN
# ==========================================
st.set_page_config(
    page_title="Dashboard Leads F&B — Sora Seventh",
    layout="wide",
    initial_sidebar_state="collapsed",
)

OFFICE_LAT, OFFICE_LON = -7.5876601, 110.8122981
OFFICE_NAME = "Kantor Sora Seventh"

BASE_DIR = Path(__file__).resolve().parent
CANDIDATE_FILES = [
    BASE_DIR / "Data" / "Skor_Final_V2.xlsx",
    BASE_DIR / "Skor_Final_V2.xlsx",
]
DATA_PATH = next((p for p in CANDIDATE_FILES if p.exists()), CANDIDATE_FILES[0])

# ==========================================
# PALET WARNA (SORA SEVENTH)
# ==========================================
UI_COLORS = {
    "darkest": "#1B4332",
    "dark": "#2D6A4F",
    "mid": "#40916C",
    "bg": "#F4FAF6",
    "card": "#FFFFFF",
    "text": "#1B2B22",
}

PRIORITY_COLORS = {
    "HOT LEADS": "#D97706",
    "WARM LEADS": "#2D6A4F",
    "COLD LEADS": "#028090",
}
PRIORITY_ORDER = ["HOT LEADS", "WARM LEADS", "COLD LEADS"]

CATEGORY_COLORS = {
    "Restoran": "#1B9E77",
    "Cafe": "#7570B3",
    "RM": "#386CB0",
    "WM": "#E6AB02",
    "Cloud Kitchen": "#E7298A",
}

# ==========================================
# CSS KUSTOM
# ==========================================
st.markdown(
    f"""
    <style>
    .stApp {{ background-color: {UI_COLORS['bg']}; }}
    #MainMenu, footer {{ visibility: hidden; }}
    
    h1, h2, h3, h4, p, span, label, div {{ font-family: 'Segoe UI', sans-serif; }}

    .hero {{
        background: linear-gradient(135deg, {UI_COLORS['darkest']} 0%, {UI_COLORS['dark']} 60%, #028090 100%);
        padding: 30px 36px;
        border-radius: 12px;
        margin-bottom: 24px;
        box-shadow: 0 8px 20px rgba(27, 67, 50, 0.12);
    }}
    .hero h1 {{ color: #FFFFFF !important; margin: 0 0 8px 0; font-size: 30px; font-weight: 700; }}
    .hero p {{ color: #D8F3DC !important; margin: 0 0 14px 0; font-size: 15px; }}
    
    .hero-badge {{
        display: inline-block;
        background-color: rgba(255, 255, 255, 0.18);
        border: 1px solid rgba(255, 255, 255, 0.35);
        padding: 5px 14px;
        border-radius: 6px;
        font-size: 13px;
        font-weight: 600;
        color: #FFFFFF;
    }}

    div[data-testid="stMetric"] {{
        background: {UI_COLORS['card']};
        border: 1px solid #E5E7EB;
        border-top: 4px solid {UI_COLORS['mid']};
        border-radius: 10px;
        padding: 16px 20px;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.04);
    }}
    div[data-testid="stMetricLabel"] {{ color: #4B5563; font-weight: 600; font-size: 13px; text-transform: uppercase; }}
    div[data-testid="stMetricValue"] {{ color: {UI_COLORS['darkest']}; font-size: 32px !important; font-weight: 700; }}
    </style>
    """,
    unsafe_allow_html=True,
)

# ==========================================
# UTILITAS SPASIAL & LINK
# ==========================================
def haversine_km(lat1, lon1, lat2, lon2):
    R = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi, dlambda = math.radians(lat2 - lat1), math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlambda / 2) ** 2
    return 2 * R * math.asin(math.sqrt(a))


def make_wa_link(wa):
    wa = str(wa).strip()
    if wa in ["Tidak Ada", "nan", "None", ""]:
        return None
    if wa.endswith(".0"):
        wa = wa[:-2]
    if wa.startswith("0"):
        wa = "62" + wa[1:]
    elif wa.startswith("8"):
        wa = "62" + wa
    return f"https://wa.me/{wa}"


def make_gmaps_link(lat, lon):
    if pd.isna(lat) or pd.isna(lon):
        return None
    return f"https://www.google.com/maps/dir/?api=1&origin={OFFICE_LAT},{OFFICE_LON}&destination={lat},{lon}"


# ==========================================
# DATA LOADER (MEMBACA OUTPUT 3_scoring_final.py)
# ==========================================
@st.cache_data(show_spinner=False)
def load_data(file_path: Path, file_mtime: float):
    xls = pd.ExcelFile(file_path)
    df = pd.read_excel(xls, sheet_name=xls.sheet_names[0], dtype={"Nomor_WA": str, "Kontak_WA": str})

    # Muat sheet pendukung metodologi jika tersedia
    meta_sheets = {}
    for sheet in ["Bobot_ROC_Entropy", "Profil_Cluster_ICP", "Evaluasi_K_Cluster"]:
        if sheet in xls.sheet_names:
            meta_sheets[sheet] = pd.read_excel(xls, sheet_name=sheet)

    # Standardisasi Label Prioritas
    df["Label_Prioritas"] = (
        df["Label_Prioritas"].astype(str).str.replace(r"[🔥⭐💡]", "", regex=True).str.strip()
    )

    # Hitung Jarak Kantor
    df["Jarak_Kantor_KM"] = df.apply(
        lambda r: haversine_km(OFFICE_LAT, OFFICE_LON, r["Latitude"], r["Longitude"])
        if pd.notna(r.get("Latitude")) and pd.notna(r.get("Longitude"))
        else np.nan,
        axis=1,
    )

    # Link WhatsApp & Google Maps
    wa_col = "Nomor_WA" if "Nomor_WA" in df.columns else "Kontak_WA"
    df["Link_WhatsApp"] = df[wa_col].apply(make_wa_link) if wa_col in df.columns else None
    df["Link_Maps"] = df.apply(lambda r: make_gmaps_link(r.get("Latitude"), r.get("Longitude")), axis=1)

    # Standardisasi Link Media Sosial
    if "URL_IG" in df.columns:
        df["URL_IG"] = df["URL_IG"].apply(
            lambda x: str(x).strip() if pd.notna(x) and str(x).strip().startswith("http") else None
        )
    else:
        df["URL_IG"] = None

    if "URL_Tiktok" in df.columns:
        df["URL_Tiktok"] = df["URL_Tiktok"].apply(
            lambda x: str(x).strip() if pd.notna(x) and str(x).strip().startswith("http") else None
        )
    else:
        df["URL_Tiktok"] = None

    return df, meta_sheets


# ==========================================
# EKSEKUSI DATA
# ==========================================
if DATA_PATH.exists():
    df, meta_sheets = load_data(DATA_PATH, DATA_PATH.stat().st_mtime)
else:
    st.error(f"File 'Skor_Final_V2.xlsx' tidak ditemukan di: {DATA_PATH}. Jalankan '3_scoring_final.py' terlebih dahulu.")
    st.stop()

# HERO HEADER
st.markdown(
    """
    <div class="hero">
        <h1>Dashboard Leads F&B — Sora Seventh</h1>
        <p>Pemetaan target pasar F&B di Surakarta berbasis ROC-Entropy Weighted K-Means & TOPSIS Scoring.</p>
        <div class="hero-badge">
            Periode Pengambilan Data: Agustus – September 2026
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# FILTER LEADS
st.markdown("### Filter Leads")
f1, f2, f3, f4 = st.columns([1.2, 1.2, 1, 1.4])
with f1:
    pilihan_prioritas = st.multiselect("Label Prioritas", options=PRIORITY_ORDER, default=PRIORITY_ORDER)
with f2:
    opsi_kat = sorted(df["Kategori"].dropna().unique().tolist()) if "Kategori" in df.columns else []
    pilihan_kategori = st.multiselect("Kategori Usaha", options=opsi_kat, default=opsi_kat) if opsi_kat else []
with f3:
    max_dist_val = float(np.ceil(df["Jarak_Kantor_KM"].max())) if not df["Jarak_Kantor_KM"].isna().all() else 10.0
    max_dist = st.slider(
        "Batas Jarak (KM)", min_value=1.0, max_value=max_dist_val, value=min(15.0, max_dist_val), step=0.5
    )
with f4:
    kata_kunci = st.text_input("Cari nama resto", placeholder="Contoh: soto, steak, kopi...")

st.markdown("<hr style='border-color: #E5E7EB; margin-top: 5px; margin-bottom: 25px;'>", unsafe_allow_html=True)

# APPLY FILTER
mask = (df["Label_Prioritas"].isin(pilihan_prioritas)) & (df["Jarak_Kantor_KM"] <= max_dist)
if pilihan_kategori:
    mask &= df["Kategori"].isin(pilihan_kategori)
if kata_kunci:
    mask &= df["Nama_Resto"].str.contains(kata_kunci, case=False, na=False)
df_filtered = df[mask].copy()

# METRIK KPI
k1, k2, k3, k4 = st.columns(4)
k1.metric("Total Leads", f"{len(df_filtered)}")
k2.metric("Hot Leads", f"{(df_filtered['Label_Prioritas'] == 'HOT LEADS').sum()}")
k3.metric("Kasus Komplain", f"{int(df_filtered['Total_Indikasi_Komplain_Operasional_Tiga_Bulan'].sum())}")
k4.metric("Jarak Rata-rata", f"{df_filtered['Jarak_Kantor_KM'].mean():.1f} km" if len(df_filtered) else "-")
st.write("")

# PETA SEBARAN & TOP LEADS
map_col, side_col = st.columns([2.2, 1])

with map_col:
    st.markdown("### Analisis Spasial & Sebaran Wilayah Target")
    df_map = df_filtered.dropna(subset=["Latitude", "Longitude"]).copy()

    if len(df_map) == 0:
        st.info("Tidak ada data koordinat yang memenuhi kriteria filter.")
    else:
        m = folium.Map(
            location=[OFFICE_LAT, OFFICE_LON],
            zoom_start=13,
            tiles=None,
            prefer_canvas=True,
        )

        # 1. BASEMAP BERSIH (BEBAS WATERMARK API KEY)
        folium.TileLayer(
            tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}",
            attr="Esri",
            name="Peta Jalan (Detail)",
            overlay=False,
            control=True,
        ).add_to(m)

        folium.TileLayer(
            tiles="OpenStreetMap",
            name="Peta Standar (OSM)",
            overlay=False,
            control=True,
        ).add_to(m)

        # 2. LAYER HEATMAP KOMPLAIN OPERASIONAL
        heat_data = []
        for _, r in df_map.iterrows():
            bobot = max(1, int(r["Total_Indikasi_Komplain_Operasional_Tiga_Bulan"]))
            heat_data.append([r["Latitude"], r["Longitude"], bobot])

        heat_layer = folium.FeatureGroup(name="🔥 Heatmap Titik Komplain Operasional", show=True)
        HeatMap(
            heat_data,
            radius=22,
            blur=15,
            max_zoom=14,
            gradient={0.2: "blue", 0.4: "lime", 0.7: "orange", 1: "red"},
        ).add_to(heat_layer)
        heat_layer.add_to(m)

        # 3. LAYER KANTOR & ZONASI RADIUS SALES
        hq_layer = folium.FeatureGroup(name="🏢 Zona Jangkauan Kantor", show=True)
        folium.Marker(
            location=[OFFICE_LAT, OFFICE_LON],
            popup=f"<b>{OFFICE_NAME}</b><br>Titik Keberangkatan Sales",
            tooltip=OFFICE_NAME,
            icon=folium.Icon(color="darkgreen", icon="briefcase", prefix="fa"),
        ).add_to(hq_layer)

        folium.Circle(
            location=[OFFICE_LAT, OFFICE_LON],
            radius=3000,
            color="#1B4332",
            weight=1.5,
            fill=True,
            fill_opacity=0.04,
            dash_array="5, 5",
            tooltip="Ring 1: 0 - 3 KM (Prioritas Kunjungan Kilat)",
        ).add_to(hq_layer)

        folium.Circle(
            location=[OFFICE_LAT, OFFICE_LON],
            radius=6000,
            color="#40916C",
            weight=1.2,
            fill=False,
            dash_array="3, 5",
            tooltip="Ring 2: 3 - 6 KM",
        ).add_to(hq_layer)
        hq_layer.add_to(m)

        # 4. LAYER PIN RESTORAN (MARKER CLUSTER)
        leads_layer = folium.FeatureGroup(name="📍 Pin Restoran (Leads)", show=True)
        cluster = MarkerCluster(
            options={
                "maxClusterRadius": 32,
                "spiderfyOnMaxZoom": True,
                "showCoverageOnHover": False,
            }
        ).add_to(leads_layer)

        pin_colors = {
            "HOT LEADS": "orange",
            "WARM LEADS": "green",
            "COLD LEADS": "blue",
        }

        for _, row in df_map.iterrows():
            prio = row["Label_Prioritas"]
            color = pin_colors.get(prio, "green")
            komp = int(row["Total_Indikasi_Komplain_Operasional_Tiga_Bulan"])

            wa_url = row.get("Link_WhatsApp")
            maps_url = row.get("Link_Maps")

            action_buttons = ""
            if wa_url:
                action_buttons += f"<a href='{wa_url}' target='_blank' style='display:inline-block; padding:3px 8px; background:#25D366; color:white; border-radius:4px; text-decoration:none; font-size:11px; margin-right:4px;'>Chat WA</a>"
            if maps_url:
                action_buttons += f"<a href='{maps_url}' target='_blank' style='display:inline-block; padding:3px 8px; background:#1A73E8; color:white; border-radius:4px; text-decoration:none; font-size:11px;'>Rute</a>"

            popup_html = f"""
            <div style='font-family: Segoe UI, sans-serif; font-size: 12px; width: 220px; line-height: 1.4;'>
                <b style='font-size: 14px; color: #1B2B22;'>{row['Nama_Resto']}</b><br>
                <span style='color: #6B7280;'>{row.get('Kategori', '-')}</span>
                <div style='margin: 8px 0; padding: 6px 8px; background: #F4FAF6; border-left: 3px solid #2D6A4F; border-radius: 2px;'>
                    Status: <b>{prio}</b><br>
                    Skor TOPSIS: <b>{row['Total_Skor']}/100</b> | Jarak: <b>{row['Jarak_Kantor_KM']:.1f} km</b><br>
                    Komplain Kasir/Antre: <b style='color:#B91C1C;'>{komp} Kasus</b>
                </div>
                <div style='margin-top: 6px;'>
                    {action_buttons}
                </div>
            </div>
            """

            folium.Marker(
                location=[row["Latitude"], row["Longitude"]],
                popup=folium.Popup(popup_html, max_width=260),
                tooltip=f"{row['Nama_Resto']} ({row['Total_Skor']} Poin)",
                icon=folium.Icon(
                    color=color,
                    icon="cutlery" if komp == 0 else "exclamation-triangle",
                    prefix="fa",
                ),
            ).add_to(cluster)

        leads_layer.add_to(m)
        folium.LayerControl(position="topright", collapsed=False).add_to(m)
        Fullscreen(position="topleft").add_to(m)
        st_folium(m, use_container_width=True, height=500, returned_objects=[])

with side_col:
    st.markdown("### Top 10 Peringkat")
    top10 = (
        df_filtered.sort_values(
            by=["Total_Skor", "Total_Indikasi_Komplain_Operasional_Tiga_Bulan"],
            ascending=[False, False],
        )
        .head(10)
        .copy()
    )
    if len(top10):
        fig_top = px.bar(
            top10,
            x="Total_Skor",
            y="Nama_Resto",
            orientation="h",
            color="Kategori" if "Kategori" in df.columns else None,
            color_discrete_map=CATEGORY_COLORS,
            text="Total_Skor",
        )
        fig_top.update_traces(
            textposition="outside",
            cliponaxis=False,
        )
        fig_top.update_layout(
            plot_bgcolor="rgba(0,0,0,0)",
            paper_bgcolor="rgba(0,0,0,0)",
            height=460,
            margin=dict(l=0, r=45, t=45, b=10),
            xaxis=dict(
                range=[0, 118],
                title="Skor Prioritas TOPSIS (1-100)",
            ),
            yaxis=dict(
                title="",
                categoryorder="array",
                categoryarray=top10["Nama_Resto"].tolist()[::-1],
            ),
            legend_title="Kategori",
            font=dict(color=UI_COLORS["text"]),
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="left",
                x=0,
            ),
        )
        st.plotly_chart(fig_top, use_container_width=True, config={"displayModeBar": False})
    else:
        st.info("Tidak ada data.")

st.markdown("<br>", unsafe_allow_html=True)

# TIGA GRAFIK DISTRIBUSI
c1, c2, c3 = st.columns(3)
with c1:
    st.markdown("**Rasio Prioritas (Hasil Clustering)**")
    prio_count = df_filtered["Label_Prioritas"].value_counts().reindex(PRIORITY_ORDER).dropna()
    fig_pie = go.Figure(
        data=[
            go.Pie(
                labels=prio_count.index,
                values=prio_count.values,
                hole=0.55,
                sort=False,
                marker=dict(colors=[PRIORITY_COLORS.get(p) for p in prio_count.index]),
            )
        ]
    )
    fig_pie.update_layout(
        height=300,
        margin=dict(l=0, r=0, t=10, b=0),
        showlegend=True,
        font=dict(color=UI_COLORS["text"]),
        paper_bgcolor="rgba(0,0,0,0)",
    )
    st.plotly_chart(fig_pie, use_container_width=True, config={"displayModeBar": False})

with c2:
    st.markdown("**Distribusi Kategori Usaha**")
    if "Kategori" in df_filtered.columns and len(df_filtered):
        kat_count = df_filtered["Kategori"].value_counts().reset_index()
        kat_count.columns = ["Kategori", "Jumlah"]
        max_kat = int(kat_count["Jumlah"].max()) if len(kat_count) else 10
        fig_kat = px.bar(
            kat_count,
            x="Jumlah",
            y="Kategori",
            orientation="h",
            color="Kategori",
            color_discrete_map=CATEGORY_COLORS,
            text="Jumlah",
        )
        fig_kat.update_traces(textposition="outside", cliponaxis=False)
        fig_kat.update_layout(
            height=300,
            margin=dict(l=0, r=35, t=10, b=0),
            showlegend=False,
            xaxis=dict(range=[0, max_kat * 1.2], title="Jumlah"),
            yaxis=dict(
                title="",
                categoryorder="array",
                categoryarray=kat_count["Kategori"].tolist()[::-1],
            ),
            plot_bgcolor="rgba(0,0,0,0)",
            paper_bgcolor="rgba(0,0,0,0)",
            font=dict(color=UI_COLORS["text"]),
        )
        st.plotly_chart(fig_kat, use_container_width=True, config={"displayModeBar": False})

with c3:
    st.markdown("**Distribusi Rating Google Maps**")
    if "Rating_GMaps" in df_filtered.columns:
        fig_hist = px.histogram(
            df_filtered,
            x="Rating_GMaps",
            nbins=12,
            color_discrete_sequence=[PRIORITY_COLORS["COLD LEADS"]],
        )
        fig_hist.update_layout(
            height=300,
            margin=dict(l=0, r=0, t=10, b=0),
            xaxis_title="Rating Google Maps",
            yaxis_title="Frekuensi",
            plot_bgcolor="rgba(0,0,0,0)",
            paper_bgcolor="rgba(0,0,0,0)",
            font=dict(color=UI_COLORS["text"]),
        )
        st.plotly_chart(fig_hist, use_container_width=True, config={"displayModeBar": False})
    else:
        st.info("Data Rating_GMaps tidak tersedia.")

st.markdown("<hr style='border-color: #E5E7EB;'>", unsafe_allow_html=True)

# TABEL DATA & EXECUTABLE LINKS
st.markdown("### Data Leads Terpilih")

kolom_tampil = [
    "Nama_Resto",
    "Kategori",
    "Label_Prioritas",
    "Total_Skor",
    "Total_Indikasi_Komplain_Operasional_Tiga_Bulan",
    "Rasio_Komplain_Persen",
    "Review_Tiga_Bulan",
    "Jumlah_Outlet",
    "Jarak_Kantor_KM",
    "URL_IG",
    "URL_Tiktok",
    "Link_WhatsApp",
    "Link_Maps",
]
kolom_tampil = [k for k in kolom_tampil if k in df_filtered.columns]

st.dataframe(
    df_filtered[kolom_tampil]
    .sort_values(by=["Total_Skor", "Total_Indikasi_Komplain_Operasional_Tiga_Bulan"], ascending=[False, False])
    .reset_index(drop=True),
    use_container_width=True,
    height=400,
    column_config={
        "Nama_Resto": "Nama Restoran",
        "Kategori": "Kategori",
        "Label_Prioritas": "Prioritas",
        "Total_Skor": st.column_config.ProgressColumn("Skor TOPSIS", format="%d", min_value=1, max_value=100),
        "Total_Indikasi_Komplain_Operasional_Tiga_Bulan": st.column_config.NumberColumn("Komplain (3 Bln)", format="%d"),
        "Rasio_Komplain_Persen": st.column_config.NumberColumn("Rasio Komplain", format="%.2f%%"),
        "Review_Tiga_Bulan": st.column_config.NumberColumn("Review 3 Bln", format="%d"),
        "Jumlah_Outlet": st.column_config.NumberColumn("Outlet", format="%d"),
        "Jarak_Kantor_KM": st.column_config.NumberColumn("Jarak", format="%.1f km"),
        "URL_IG": st.column_config.LinkColumn("Instagram", display_text="Buka IG"),
        "URL_Tiktok": st.column_config.LinkColumn("TikTok", display_text="Buka TikTok"),
        "Link_WhatsApp": st.column_config.LinkColumn("Kontak WA", display_text="Chat WA"),
        "Link_Maps": st.column_config.LinkColumn("Rute GMaps", display_text="Buka Maps"),
    },
)

# ==========================================
# PANEL VALIDASI DATA SCIENCE (UNTUK PRESENTASI / DOSEN)
# ==========================================
with st.expander("📊 Metodologi & Validasi Model Data Science (ROC-Entropy Weighted K-Means & TOPSIS)"):
    df_eval = meta_sheets.get("Evaluasi_K_Cluster")
    df_weights = meta_sheets.get("Bobot_ROC_Entropy")
    df_profile = meta_sheets.get("Profil_Cluster_ICP")

    if df_eval is not None and 3 in df_eval["K"].values:
        row_k3 = df_eval[df_eval["K"] == 3].iloc[0]
        m1, m2, m3 = st.columns(3)
        m1.metric("Algoritma Segmentasi", "Weighted K-Means (K = 3)")
        m2.metric("Silhouette Score", f"{row_k3['Silhouette_Score']:.4f}")
        m3.metric("Davies-Bouldin Index", f"{row_k3['Davies_Bouldin_Index']:.4f}")

    st.markdown(
        r"""
- **Ekstraksi Pain-Point (Lexicon-Based Text Mining):** Menyaring ulasan negatif ($\text{rating} \le 3$) dalam 90 hari terakhir ke dalam 4 dimensi operasional POS (*kecepatan antrian, akurasi pesanan/struk, manajemen stok,* dan *product knowledge kasir*).
- **Pembobotan Objektif (Combined ROC-Entropy):** Menggabungkan urutan prioritas strategis bisnis (*Rank-Order Centroid*) dengan divergensi informasi empiris data (*Shannon Entropy*), sehingga faktor komplain operasional secara matematis memegang porsi bobot dominan (**68,83%**).
- **Segmentasi & Skoring:** Pengelompokan menggunakan **Weighted K-Means ($K=3$)** dan pemeringkatan skor `1–100` dihitung melalui kedekatan relatif **TOPSIS** terhadap *Positive Ideal Solution* ($V^+$).
        """
    )

    col_w, col_p = st.columns([1, 1.4])
    with col_w:
        if df_weights is not None:
            st.markdown("**Bobot Gabungan ROC-Entropy:**")
            st.dataframe(df_weights, use_container_width=True, hide_index=True)
    with col_p:
        if df_profile is not None:
            st.markdown("**Profil Rata-Rata Centroid per Segmen:**")
            st.dataframe(df_profile, use_container_width=True, hide_index=True)

        # Penjelasan interpretasi metrik & segmen mengisi ruang kosong di bawah tabel centroid
        st.markdown(
            """
            <div style="background-color:#FFFFFF; border:1px solid #D1FAE5; border-left:4px solid #2D6A4F; border-radius:8px; padding:12px 15px; margin-top:6px; font-size:13px; line-height:1.5; color:#1B2B22;">
                <b>Interpretasi Validasi Model & Karakteristik Segmen:</b>
                <ul style="margin:6px 0 0 0; padding-left:18px;">
                    <li><b>Silhouette Score (0,6452):</b> Berada di rentang struktur klaster kuat (&gt; 0,50 dari skala -1 hingga 1), menandakan batas pemisahan antar-segmen tegas dan tidak tumpang tindih.</li>
                    <li><b>Davies-Bouldin Index / DBI (0,8015):</b> Nilai rendah (&lt; 1,00) membuktikan jarak antar-pusat klaster jauh lebih lebar dibanding keragaman internal anggotanya.</li>
                    <li><b>Makna Centroid Segmen:</b> <i>HOT LEADS</i> (20 resto) terkonsentrasi pada krisis komplain tertinggi (rata-rata 1,85 kasus; skor 67,3); <i>WARM LEADS</i> (18 resto) mencerminkan trafik ramai (265,4 review/3 bln) dengan keluhan awal; sedangkan <i>COLD LEADS</i> (74 resto) seluruhnya bebas komplain (0 kasus; skor 10,0).</li>
                </ul>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # Tombol ekspor hasil scoring ke Excel
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.sort_values("Total_Skor", ascending=False).to_excel(writer, index=False, sheet_name="Hasil_ML_Scoring")
    st.download_button(
        label="⬇️ Download Hasil ML Scoring (.xlsx)",
        data=buffer.getvalue(),
        file_name="Sora_Seventh_ML_Scoring_Final.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
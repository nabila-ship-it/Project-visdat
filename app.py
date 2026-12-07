"""PanganTrack ID (2021–2025) — Dashboard Analisis Pola Konsumsi Pangan Wilayah."""

from __future__ import annotations

from pathlib import Path
from typing import Optional, Tuple

import openpyxl  # noqa: F401 - Engine pembaca file Excel (.xlsx) untuk pandas
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# KONFIGURASI HALAMAN & KONSTANTA VISUAL
# ==============================================================================
st.set_page_config(
    layout="wide",
    page_title="PanganTrack ID (2021–2025)",
    page_icon="🌾",
    initial_sidebar_state="expanded",
)

REQUIRED_COLUMNS = [
    "No",
    "Tahun",
    "Kode_Wilayah",
    "Provinsi",
    "Kabupaten_Kota",
    "Kelompok_Bahan_Pangan",
    "Komoditas",
    "Konsumsi_Pangan",
]

TEXT_COLUMNS = [
    "Provinsi",
    "Kabupaten_Kota",
    "Kelompok_Bahan_Pangan",
    "Komoditas",
]

DEFAULT_LOCAL_FILES = [
    Path("data_konsumsi_pangan.xlsx"),
    Path("data_konsumsi_pangan.csv"),
    Path("dataset_konsumsipangan.xlsx"),
    Path("dataset_konsumsipangan.csv"),
    Path("dataset_konsumsi_pangan.xlsx"),
    Path("dataset_konsumsi_pangan.csv"),
]

# Palet warna kontras tinggi & ramah buta warna untuk grafik kategori
COLOR_PALETTE = [
    "#10B981",  # Emerald
    "#38BDF8",  # Sky Blue
    "#F59E0B",  # Amber
    "#F43F5E",  # Rose
    "#A855F7",  # Violet
    "#14B8A6",  # Teal
    "#FB923C",  # Orange
    "#84CC16",  # Lime
    "#6366F1",  # Indigo
    "#EC4899",  # Pink
]


# ==============================================================================
# STYLING CSS KUSTOM (ADAPTIF DARK & LIGHT MODE)
# ==============================================================================
def terapkan_gaya_kustom() -> None:
    """Menyuntikkan CSS kustom untuk mempercantik tata letak, kartu KPI, dan sidebar."""
    st.markdown(
        """
        <style>
        /* Ruang utama yang terpusat rapi saat sidebar ditutup & tidak terpotong toolbar */
        .block-container {
            max-width: 1440px;
            margin-left: auto;
            margin-right: auto;
            padding-top: 3.4rem;
            padding-bottom: 2.5rem;
        }

        /* Hero Banner Header */
        .hero-banner {
            background: linear-gradient(
                135deg,
                rgba(16, 185, 129, 0.14) 0%,
                rgba(14, 165, 233, 0.10) 55%,
                rgba(245, 158, 11, 0.08) 100%
            );
            border: 1px solid rgba(16, 185, 129, 0.30);
            border-left: 5px solid #10B981;
            border-radius: 16px;
            padding: 1.35rem 1.6rem;
            margin-bottom: 1.15rem;
        }
        .hero-badge {
            display: inline-block;
            font-size: 0.75rem;
            font-weight: 600;
            letter-spacing: 0.04em;
            text-transform: uppercase;
            color: #10B981;
            background: rgba(16, 185, 129, 0.14);
            border: 1px solid rgba(16, 185, 129, 0.35);
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            margin-bottom: 0.5rem;
        }
        .hero-title {
            font-size: 2.05rem;
            font-weight: 800;
            line-height: 1.18;
            margin: 0.15rem 0 0.45rem 0;
        }
        .hero-subtitle {
            font-size: 0.94rem;
            line-height: 1.55;
            opacity: 0.88;
            margin: 0;
        }

        /* Filter Status Pills */
        .pill-row {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
            margin-top: 0.9rem;
        }
        .filter-pill {
            font-size: 0.80rem;
            padding: 0.28rem 0.72rem;
            border-radius: 999px;
            background: rgba(148, 163, 184, 0.12);
            border: 1px solid rgba(148, 163, 184, 0.26);
        }
        .filter-pill strong {
            color: #10B981;
        }

        /* Kartu KPI st.metric */
        div[data-testid="stMetric"] {
            background: rgba(148, 163, 184, 0.06);
            border: 1px solid rgba(148, 163, 184, 0.20);
            border-top: 3px solid #10B981;
            border-radius: 14px;
            padding: 1rem 1.15rem;
            transition: transform 0.18s ease, border-color 0.18s ease, box-shadow 0.18s ease;
        }
        div[data-testid="stMetric"]:hover {
            transform: translateY(-2px);
            border-color: rgba(16, 185, 129, 0.55);
            box-shadow: 0 8px 20px rgba(16, 185, 129, 0.08);
        }
        div[data-testid="stMetricLabel"] {
            font-size: 0.84rem;
            font-weight: 600;
            opacity: 0.82;
        }
        div[data-testid="stMetricValue"] {
            font-size: 1.75rem;
            font-weight: 700;
        }

        /* Sejajarkan logo di puncak sidebar dengan tombol collapse (<<) gaya modern */
        div[data-testid="stSidebarHeader"] {
            height: 3.1rem !important;
            min-height: 3.1rem !important;
            margin-bottom: 0 !important;
            padding-top: 0.75rem !important;
            position: relative !important;
            z-index: 3 !important;
            pointer-events: none !important;
        }
        div[data-testid="stSidebarHeader"] * {
            pointer-events: auto !important;
        }
        section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {
            padding-top: 0 !important;
        }
        section[data-testid="stSidebar"] div[data-baseweb="select"] > div {
            max-height: none !important;
            border-radius: 10px !important;
        }

        /* Brand Header bersih tanpa kotak di puncak Sidebar */
        .sidebar-brand {
            display: flex;
            align-items: center;
            gap: 0.65rem;
            padding: 0.35rem 2.2rem 0.75rem 0.05rem;
            margin-top: -2.25rem;
            margin-bottom: 0.85rem;
            border-bottom: 1px solid rgba(148, 163, 184, 0.22);
            position: relative;
            z-index: 1;
        }
        .sidebar-logo-box {
            width: 36px;
            height: 36px;
            border-radius: 10px;
            background: linear-gradient(135deg, #10B981 0%, #059669 100%);
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
            box-shadow: 0 3px 10px rgba(16, 185, 129, 0.28);
        }
        .sidebar-brand-name {
            font-size: 1.02rem;
            font-weight: 800;
            line-height: 1.15;
            letter-spacing: -0.01em;
            white-space: nowrap;
        }
        .sidebar-brand-sub {
            font-size: 0.72rem;
            opacity: 0.72;
            margin-top: 0.1rem;
            white-space: nowrap;
        }
        .sidebar-status-chip {
            display: flex;
            align-items: center;
            gap: 0.45rem;
            font-size: 0.76rem;
            padding: 0.36rem 0.7rem;
            border-radius: 999px;
            background: rgba(16, 185, 129, 0.12);
            border: 1px solid rgba(16, 185, 129, 0.28);
            margin-bottom: 0.65rem;
        }
        .sidebar-status-dot {
            width: 7px;
            height: 7px;
            border-radius: 50%;
            background: #10B981;
            display: inline-block;
            flex-shrink: 0;
        }
        .sidebar-filter-heading {
            font-size: 1.02rem;
            font-weight: 700;
            padding-top: 0.32rem;
        }

        /* Judul Seksi */
        .section-title {
            font-size: 1.22rem;
            font-weight: 700;
            margin: 0.2rem 0 0.2rem 0;
        }
        .section-caption {
            font-size: 0.85rem;
            opacity: 0.76;
            margin-bottom: 0.65rem;
        }

        /* Tabs lebih rapi */
        button[data-baseweb="tab"] {
            font-weight: 600 !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# FUNGSI PEMBANTU & PEMROSESAN DATA
# ==============================================================================
def format_angka(nilai: float, desimal: int = 2) -> str:
    """Memformat angka dengan pemisah ribuan titik dan desimal koma (format Indonesia)."""
    formatted = f"{nilai:,.{desimal}f}"
    return formatted.replace(",", "_").replace(".", ",").replace("_", ".")


def standarisasi_kapitalisasi_kelompok(series: pd.Series) -> pd.Series:
    """Menyatukan variasi penulisan huruf besar/kecil pada Kelompok_Bahan_Pangan.

    Contoh: 'sayur dan buah' dan 'Sayur dan Buah' disatukan ke satu label kanonik.
    """
    peta_kanonik: dict[str, str] = {}
    for nilai in series.dropna().unique():
        kunci = str(nilai).strip().casefold()
        if kunci not in peta_kanonik:
            peta_kanonik[kunci] = str(nilai).strip()
        else:
            # Prioritaskan label yang diawali huruf kapital (Title/Sentence case)
            kandidat = str(nilai).strip()
            eksisting = peta_kanonik[kunci]
            if not eksisting[:1].isupper() and kandidat[:1].isupper():
                peta_kanonik[kunci] = kandidat
            elif sum(1 for c in kandidat if c.isupper()) > sum(
                1 for c in eksisting if c.isupper()
            ):
                peta_kanonik[kunci] = kandidat

    return series.map(lambda x: peta_kanonik.get(str(x).strip().casefold(), str(x).strip()))


def baca_file_mentah(file_path: Path) -> pd.DataFrame:
    """Membaca file dataset berformat Excel (.xlsx) atau CSV (.csv)."""
    ekstensi = file_path.suffix.lower()
    if ekstensi == ".xlsx":
        return pd.read_excel(file_path, engine="openpyxl")
    if ekstensi == ".csv":
        return pd.read_csv(file_path)
    raise ValueError(
        f"Format file '{ekstensi}' tidak didukung. Gunakan file berformat .xlsx atau .csv."
    )


@st.cache_data(show_spinner="Memuat dan membersihkan dataset konsumsi pangan...")
def muat_dan_bersihkan_data(
    local_path_str: str,
    local_mtime: float,
    gabung_variasi_huruf: bool = True,
) -> Tuple[pd.DataFrame, int]:
    """Memuat dataset lokal dan menjalankan seluruh aturan pembersihan wajib.

    Parameter local_mtime memastikan cache diperbarui otomatis saat file lokal berubah.
    Mengembalikan tuple (dataframe_bersih, jumlah_baris_subtotal_dihapus).
    """
    _ = local_mtime
    df_raw = baca_file_mentah(Path(local_path_str))

    df = df_raw.copy()
    df.columns = [str(kolom).strip() for kolom in df.columns]

    kolom_hilang = [kol for kol in REQUIRED_COLUMNS if kol not in df.columns]
    if kolom_hilang:
        raise ValueError(
            "Struktur kolom dataset tidak sesuai. Kolom yang belum ditemukan: "
            + ", ".join(kolom_hilang)
        )

    # Standardisasi kolom teks menggunakan .str.strip() dan penanganan NaN yang aman
    for col in TEXT_COLUMNS:
        df[col] = df[col].fillna("Tidak Diketahui").astype(str).str.strip()

    df["Kode_Wilayah"] = df["Kode_Wilayah"].fillna("-").astype(str).str.strip()

    # Standardisasi kolom numerik Tahun (int) dan Konsumsi_Pangan (float)
    df["Tahun"] = pd.to_numeric(df["Tahun"], errors="coerce")
    df = df.dropna(subset=["Tahun"]).copy()
    df["Tahun"] = df["Tahun"].astype(int)

    df["No"] = pd.to_numeric(df["No"], errors="coerce").fillna(0).astype(int)
    df["Konsumsi_Pangan"] = (
        pd.to_numeric(df["Konsumsi_Pangan"], errors="coerce").fillna(0.0).astype(float)
    )

    # Pencegahan Double Counting (Kritis):
    # Filter keluar baris ringkasan/subtotal di mana Kelompok_Bahan_Pangan == Komoditas
    jumlah_sebelum = len(df)
    df = df[df["Kelompok_Bahan_Pangan"] != df["Komoditas"]].copy()
    # Tangani juga baris subtotal yang hanya berbeda kapitalisasi huruf
    df = df[
        df["Kelompok_Bahan_Pangan"].str.casefold() != df["Komoditas"].str.casefold()
    ].copy()
    jumlah_subtotal_dihapus = jumlah_sebelum - len(df)

    if gabung_variasi_huruf and not df.empty:
        df["Kelompok_Bahan_Pangan"] = standarisasi_kapitalisasi_kelompok(
            df["Kelompok_Bahan_Pangan"]
        )

    df = df.sort_values(
        by=["Tahun", "Provinsi", "Kabupaten_Kota", "Kelompok_Bahan_Pangan", "Komoditas"]
    ).reset_index(drop=True)

    return df, jumlah_subtotal_dihapus


def temukan_file_lokal() -> Optional[Path]:
    """Mencari file dataset default di direktori kerja saat ini."""
    for path_kandidat in DEFAULT_LOCAL_FILES:
        if path_kandidat.exists() and path_kandidat.is_file():
            return path_kandidat

    # Fallback: deteksi otomatis file .xlsx / .csv dataset di folder proyek
    for pola in ("*.xlsx", "*.csv"):
        for path_file in sorted(Path(".").glob(pola)):
            if path_file.is_file() and not path_file.name.startswith("pangantrack_id_"):
                return path_file
    return None


def gaya_layout_plotly_umum(fig: go.Figure, tinggi: int = 430) -> go.Figure:
    """Menerapkan gaya layout Plotly yang bersih dan transparan agar adaptif di Dark/Light mode."""
    fig.update_layout(
        height=tinggi,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="sans-serif", size=12),
        title=dict(font=dict(size=15), x=0.0, xanchor="left"),
    )
    fig.update_xaxes(
        showgrid=False,
        zeroline=False,
        linecolor="rgba(148, 163, 184, 0.30)",
    )
    fig.update_yaxes(
        gridcolor="rgba(148, 163, 184, 0.16)",
        zeroline=False,
        linecolor="rgba(148, 163, 184, 0.30)",
    )
    return fig


# ==============================================================================
# KOMPONEN VISUALISASI INTERAKTIF
# ==============================================================================
def buat_grafik_tren(
    df_trend: pd.DataFrame,
    mode_rincian: str,
    mode_skala: str,
    tahun_awal: int,
    tahun_akhir: int,
) -> go.Figure:
    """Membuat grafik garis interaktif tren konsumsi pangan historis."""
    if mode_rincian == "Kelompok Bahan Pangan":
        kolom_kategori = "Kelompok_Bahan_Pangan"
        df_agg = (
            df_trend.groupby(["Tahun", kolom_kategori], as_index=False)["Konsumsi_Pangan"]
            .sum()
        )
        judul_dasar = f"Tren Konsumsi per Kelompok Bahan Pangan ({tahun_awal}–{tahun_akhir})"
        label_legenda = "Kelompok Bahan Pangan"
    else:
        kolom_kategori = "Komoditas"
        top_5_komoditas = (
            df_trend.groupby("Komoditas")["Konsumsi_Pangan"]
            .sum()
            .nlargest(5)
            .index.tolist()
        )
        df_agg = (
            df_trend[df_trend["Komoditas"].isin(top_5_komoditas)]
            .groupby(["Tahun", kolom_kategori], as_index=False)["Konsumsi_Pangan"]
            .sum()
        )
        judul_dasar = f"Tren Konsumsi Top 5 Komoditas Pangan ({tahun_awal}–{tahun_akhir})"
        label_legenda = "Komoditas"

    df_agg = df_agg.sort_values(["Tahun", kolom_kategori]).copy()

    # Transformasi metrik sesuai Mode Skala yang dipilih pengguna
    kolom_y = "Konsumsi_Pangan"
    label_y = "Total Konsumsi Pangan"
    format_nilai_hover = "%{y:,.2f}"
    use_log = False

    if mode_skala == "Skala Logaritmik":
        df_agg = df_agg[df_agg["Konsumsi_Pangan"] > 0].copy()
        use_log = True
        label_y = "Total Konsumsi Pangan (Skala Log)"
    elif mode_skala == "Indeks (Tahun Awal = 100)":
        df_basis = (
            df_agg.sort_values("Tahun")
            .groupby(kolom_kategori, as_index=False)
            .first()[[kolom_kategori, "Konsumsi_Pangan"]]
            .rename(columns={"Konsumsi_Pangan": "Basis"})
        )
        df_agg = df_agg.merge(df_basis, on=kolom_kategori, how="left")
        df_agg["Nilai_Tampil"] = df_agg.apply(
            lambda r: (r["Konsumsi_Pangan"] / r["Basis"] * 100.0)
            if r["Basis"] and r["Basis"] > 0
            else 0.0,
            axis=1,
        )
        kolom_y = "Nilai_Tampil"
        label_y = "Indeks Pertumbuhan (Basis = 100)"
        format_nilai_hover = "%{y:,.1f} pts"
    elif mode_skala == "Kontribusi (%)":
        total_per_tahun = df_agg.groupby("Tahun")["Konsumsi_Pangan"].transform("sum")
        df_agg["Nilai_Tampil"] = df_agg.apply(
            lambda r: (r["Konsumsi_Pangan"] / total_per_tahun.loc[r.name] * 100.0)
            if total_per_tahun.loc[r.name] > 0
            else 0.0,
            axis=1,
        )
        kolom_y = "Nilai_Tampil"
        label_y = "Kontribusi terhadap Total (%)"
        format_nilai_hover = "%{y:,.2f}%"

    fig = px.line(
        df_agg,
        x="Tahun",
        y=kolom_y,
        color=kolom_kategori,
        markers=True,
        log_y=use_log,
        title=f"{judul_dasar} — {mode_skala}",
        labels={
            "Tahun": "Tahun",
            kolom_y: label_y,
            kolom_kategori: label_legenda,
        },
        color_discrete_sequence=COLOR_PALETTE,
    )

    fig.update_traces(
        line=dict(width=2.8),
        marker=dict(size=8, line=dict(width=1, color="rgba(255,255,255,0.6)")),
        hovertemplate=(
            "<b>%{fullData.name}</b><br>"
            "Tahun: %{x}<br>"
            f"{label_y}: {format_nilai_hover}<extra></extra>"
        ),
    )

    fig = gaya_layout_plotly_umum(fig, tinggi=450)
    if tahun_awal == tahun_akhir:
        xaxis_cfg = dict(
            range=[tahun_awal - 0.5, tahun_akhir + 0.5],
            tickvals=[tahun_awal],
            title="Tahun",
        )
    else:
        xaxis_cfg = dict(
            tickmode="linear",
            dtick=1,
            title="Tahun",
            showspikes=True,
            spikemode="across",
            spikedash="dot",
            spikethickness=1,
        )
    fig.update_layout(
        xaxis=xaxis_cfg,
        yaxis=dict(title=label_y, separatethousands=True),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            title=None,
            itemclick="toggle",
            itemdoubleclick="toggleothers",
        ),
        margin=dict(l=20, r=20, t=55, b=95),
        hovermode="x unified",
    )
    return fig


def buat_heatmap_tren(
    df_trend: pd.DataFrame, mode_rincian: str, tahun_awal: int, tahun_akhir: int
) -> go.Figure:
    """Membuat peta panas (Heatmap) intensitas konsumsi pangan per tahun."""
    if mode_rincian == "Kelompok Bahan Pangan":
        kolom_kategori = "Kelompok_Bahan_Pangan"
        df_sub = df_trend
        judul = f"Peta Panas Konsumsi per Kelompok Bahan Pangan ({tahun_awal}–{tahun_akhir})"
    else:
        kolom_kategori = "Komoditas"
        top_10 = (
            df_trend.groupby("Komoditas")["Konsumsi_Pangan"]
            .sum()
            .nlargest(10)
            .index.tolist()
        )
        df_sub = df_trend[df_trend["Komoditas"].isin(top_10)]
        judul = f"Peta Panas Top 10 Komoditas Pangan ({tahun_awal}–{tahun_akhir})"

    pivot_df = (
        df_sub.pivot_table(
            index=kolom_kategori,
            columns="Tahun",
            values="Konsumsi_Pangan",
            aggfunc="sum",
            fill_value=0.0,
        )
        .sort_values(by=list(df_sub["Tahun"].unique()), ascending=True)
    )
    # Urutkan dari total terbesar di atas
    urutan = pivot_df.sum(axis=1).sort_values(ascending=True).index
    pivot_df = pivot_df.loc[urutan]

    fig = px.imshow(
        pivot_df,
        text_auto=".2s",
        aspect="auto",
        color_continuous_scale="Tealgrn",
        title=judul,
        labels=dict(x="Tahun", y=kolom_kategori.replace("_", " "), color="Konsumsi"),
    )
    fig.update_traces(
        hovertemplate=(
            "<b>%{y}</b><br>"
            "Tahun: %{x}<br>"
            "Total Konsumsi: %{z:,.2f}<extra></extra>"
        )
    )
    fig = gaya_layout_plotly_umum(fig, tinggi=450)
    fig.update_xaxes(type="category")
    fig.update_layout(margin=dict(l=20, r=20, t=55, b=35))
    return fig


def buat_area_proporsi_tren(
    df_trend: pd.DataFrame, tahun_awal: int, tahun_akhir: int
) -> go.Figure:
    """Membuat grafik area bertumpuk 100% untuk melihat pergeseran pangsa konsumsi."""
    if df_trend["Kelompok_Bahan_Pangan"].nunique() > 1:
        kolom_warna = "Kelompok_Bahan_Pangan"
        df_sub = df_trend
        judul = f"Pergeseran Proporsi Antar Kelompok Pangan ({tahun_awal}–{tahun_akhir})"
        label_legenda = "Kelompok Bahan Pangan"
    else:
        kolom_warna = "Komoditas"
        top_8 = (
            df_trend.groupby("Komoditas")["Konsumsi_Pangan"]
            .sum()
            .nlargest(8)
            .index.tolist()
        )
        df_sub = df_trend[df_trend["Komoditas"].isin(top_8)]
        judul = f"Pergeseran Proporsi Top 8 Komoditas ({tahun_awal}–{tahun_akhir})"
        label_legenda = "Komoditas"

    df_agg = (
        df_sub.groupby(["Tahun", kolom_warna], as_index=False)["Konsumsi_Pangan"]
        .sum()
        .sort_values(["Tahun", kolom_warna])
    )

    fig = px.area(
        df_agg,
        x="Tahun",
        y="Konsumsi_Pangan",
        color=kolom_warna,
        groupnorm="percent",
        title=judul,
        labels={
            "Tahun": "Tahun",
            "Konsumsi_Pangan": "Pangsa Konsumsi (%)",
            kolom_warna: label_legenda,
        },
        color_discrete_sequence=COLOR_PALETTE,
    )
    fig.update_traces(
        hovertemplate=(
            "<b>%{fullData.name}</b><br>"
            "Tahun: %{x}<br>"
            "Pangsa: %{y:.2f}%<extra></extra>"
        )
    )
    fig = gaya_layout_plotly_umum(fig, tinggi=450)
    fig.update_layout(
        xaxis=dict(tickmode="linear", dtick=1),
        yaxis=dict(title="Pangsa Konsumsi (%)", range=[0, 100]),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            title=None,
        ),
        margin=dict(l=20, r=20, t=55, b=95),
        hovermode="x unified",
    )
    return fig


def buat_grafik_komposisi(
    df_focus: pd.DataFrame, tahun_fokus: int, tipe_diagram: str
) -> go.Figure:
    """Membuat Treemap atau Sunburst hierarki kelompok bahan pangan & komoditas."""
    df_tree = (
        df_focus.groupby(["Kelompok_Bahan_Pangan", "Komoditas"], as_index=False)[
            "Konsumsi_Pangan"
        ]
        .sum()
    )
    df_tree = df_tree[df_tree["Konsumsi_Pangan"] > 0].copy()

    if tipe_diagram == "Sunburst":
        fig = px.sunburst(
            df_tree,
            path=["Kelompok_Bahan_Pangan", "Komoditas"],
            values="Konsumsi_Pangan",
            color="Kelompok_Bahan_Pangan",
            color_discrete_sequence=COLOR_PALETTE,
            title=f"Diagram Sunburst Komposisi Pangan (Tahun {tahun_fokus})",
        )
        fig.update_traces(
            textinfo="label+percent root",
            hovertemplate=(
                "<b>%{label}</b><br>"
                "Konsumsi Pangan: %{value:,.2f}<br>"
                "Kontribusi Total: %{percentRoot:.2%}<br>"
                "Kontribusi Kelompok: %{percentParent:.2%}<extra></extra>"
            ),
        )
    else:
        fig = px.treemap(
            df_tree,
            path=["Kelompok_Bahan_Pangan", "Komoditas"],
            values="Konsumsi_Pangan",
            color="Kelompok_Bahan_Pangan",
            color_discrete_sequence=COLOR_PALETTE,
            title=f"Treemap Hierarki Konsumsi Pangan (Tahun {tahun_fokus})",
        )
        fig.update_traces(
            texttemplate="<b>%{label}</b><br>%{value:,.2f}<br>%{percentRoot:.1%}",
            textposition="middle center",
            hovertemplate=(
                "<b>%{label}</b><br>"
                "Konsumsi Pangan: %{value:,.2f}<br>"
                "Kontribusi Total: %{percentRoot:.2%}<br>"
                "Kontribusi Kelompok: %{percentParent:.2%}<extra></extra>"
            ),
        )

    fig = gaya_layout_plotly_umum(fig, tinggi=490)
    fig.update_layout(margin=dict(l=8, r=8, t=50, b=10))
    return fig


def buat_bar_peringkat(
    df_focus: pd.DataFrame,
    kolom_grup: str,
    judul: str,
    label_y: str,
    warna_skala: str,
    jumlah_top: int = 10,
    tertinggi: bool = True,
) -> go.Figure:
    """Membuat horizontal bar chart Top N / Bottom N berdasarkan kolom pengelompokan."""
    df_agg = df_focus.groupby(kolom_grup, as_index=False)["Konsumsi_Pangan"].sum()

    if tertinggi:
        df_top = df_agg.nlargest(jumlah_top, "Konsumsi_Pangan").sort_values(
            by="Konsumsi_Pangan", ascending=True
        )
    else:
        df_top = (
            df_agg[df_agg["Konsumsi_Pangan"] > 0]
            .nsmallest(jumlah_top, "Konsumsi_Pangan")
            .sort_values(by="Konsumsi_Pangan", ascending=False)
        )

    fig = px.bar(
        df_top,
        x="Konsumsi_Pangan",
        y=kolom_grup,
        orientation="h",
        title=judul,
        text="Konsumsi_Pangan",
        color="Konsumsi_Pangan",
        color_continuous_scale=warna_skala,
        labels={
            "Konsumsi_Pangan": "Total Konsumsi Pangan",
            kolom_grup: label_y,
        },
    )
    bar_width = 0.35 if len(df_top) == 1 else (0.55 if len(df_top) <= 3 else None)
    fig.update_traces(
        width=bar_width,
        texttemplate="%{text:,.2f}",
        textposition="outside",
        cliponaxis=False,
        hovertemplate=f"<b>%{{y}}</b><br>Total Konsumsi Pangan: %{{x:,.2f}}<extra></extra>",
    )
    fig = gaya_layout_plotly_umum(fig, tinggi=445)
    fig.update_layout(
        coloraxis_showscale=False,
        xaxis=dict(title="Total Konsumsi Pangan", separatethousands=True),
        yaxis=dict(title=label_y),
        margin=dict(l=10, r=60, t=50, b=20),
    )
    return fig


def buat_scatter_kuadran(
    df_scoped: pd.DataFrame,
    tahun_fokus: int,
    kolom_entitas: str,
    label_entitas: str,
) -> Optional[go.Figure]:
    """Membuat scatter kuadran Volume Konsumsi vs Pertumbuhan YoY pada Tahun Fokus."""
    tahun_lalu = tahun_fokus - 1
    df_curr = (
        df_scoped[df_scoped["Tahun"] == tahun_fokus]
        .groupby(kolom_entitas, as_index=False)["Konsumsi_Pangan"]
        .sum()
        .rename(columns={"Konsumsi_Pangan": "Konsumsi_Fokus"})
    )
    df_prev = (
        df_scoped[df_scoped["Tahun"] == tahun_lalu]
        .groupby(kolom_entitas, as_index=False)["Konsumsi_Pangan"]
        .sum()
        .rename(columns={"Konsumsi_Pangan": "Konsumsi_Lalu"})
    )

    if df_prev.empty:
        return None

    df_merge = df_curr.merge(df_prev, on=kolom_entitas, how="inner")
    df_merge = df_merge[
        (df_merge["Konsumsi_Lalu"] > 0) & (df_merge["Konsumsi_Fokus"] > 0)
    ].copy()
    if df_merge.empty:
        return None

    df_merge["YoY_Persen"] = (
        (df_merge["Konsumsi_Fokus"] - df_merge["Konsumsi_Lalu"])
        / df_merge["Konsumsi_Lalu"]
    ) * 100.0
    # Batasi outlier ekstrem agar visual tetap terbaca, simpan nilai asli untuk hover
    df_merge["Total_Multi_Tahun"] = df_merge["Konsumsi_Fokus"] + df_merge["Konsumsi_Lalu"]

    median_x = float(df_merge["Konsumsi_Fokus"].median())
    fig = px.scatter(
        df_merge,
        x="Konsumsi_Fokus",
        y="YoY_Persen",
        size="Total_Multi_Tahun",
        color="YoY_Persen",
        color_continuous_scale="RdYlGn",
        color_continuous_midpoint=0,
        hover_name=kolom_entitas,
        title=f"Kuadran Volume vs Pertumbuhan YoY {label_entitas} ({tahun_fokus} vs {tahun_lalu})",
        labels={
            "Konsumsi_Fokus": f"Konsumsi Tahun {tahun_fokus}",
            "YoY_Persen": "Pertumbuhan YoY (%)",
        },
        size_max=28,
    )
    fig.add_hline(y=0, line_dash="dash", line_color="rgba(148, 163, 184, 0.55)")
    fig.add_vline(
        x=median_x,
        line_dash="dot",
        line_color="rgba(148, 163, 184, 0.55)",
        annotation_text="Median Volume",
        annotation_position="top right",
    )
    fig.update_traces(
        hovertemplate=(
            "<b>%{hovertext}</b><br>"
            f"Konsumsi {tahun_fokus}: %{{x:,.2f}}<br>"
            "Pertumbuhan YoY: %{y:+.2f}%<extra></extra>"
        )
    )
    fig = gaya_layout_plotly_umum(fig, tinggi=445)
    fig.update_layout(
        coloraxis_showscale=False,
        margin=dict(l=15, r=20, t=55, b=25),
    )
    return fig


# ==============================================================================
# ANTARMUKA UTAMA APLIKASI
# ==============================================================================
def main() -> None:
    """Titik masuk utama aplikasi Streamlit PanganTrack ID."""
    terapkan_gaya_kustom()

    # Logo & Identitas Aplikasi di Puncak Sidebar
    st.sidebar.markdown(
        """
        <div class="sidebar-brand">
            <div class="sidebar-logo-box">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M4 19.5H20" stroke="white" stroke-width="2" stroke-linecap="round"/>
                    <rect x="5" y="12.5" width="3.2" height="4.8" rx="1" fill="white" fill-opacity="0.85"/>
                    <rect x="10.4" y="8.5" width="3.2" height="8.8" rx="1" fill="white"/>
                    <rect x="15.8" y="4.5" width="3.2" height="12.8" rx="1" fill="#A7F3D0"/>
                    <path d="M5.5 10C8 6.5 12 4.5 17.5 3.6" stroke="#ECFDF5" stroke-width="1.6" stroke-linecap="round"/>
                </svg>
            </div>
            <div>
                <div class="sidebar-brand-name">PanganTrack ID</div>
                <div class="sidebar-brand-sub">Konsumsi Pangan 2021–2025</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    local_file = temukan_file_lokal()
    gabung_variasi_huruf = st.session_state.get("toggle_gabung_huruf", True)

    if local_file is None:
        st.markdown(
            """
            <div class="hero-banner">
                <span class="hero-badge">Dashboard Analitik • 2021–2025</span>
                <div class="hero-title">🌾 PanganTrack ID (2021–2025)</div>
                <p class="hero-subtitle">
                    Dashboard Analisis Pola Konsumsi Pangan Wilayah — Menyajikan evaluasi
                    tren multi-tahun (2021–2025), struktur komposisi kelompok bahan pangan,
                    serta komparasi antar-Provinsi dan Kabupaten/Kota.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.warning(
            "Dataset lokal (`dataset_konsumsipangan.csv` atau `data_konsumsi_pangan.xlsx/.csv`) "
            "tidak ditemukan di folder aplikasi."
        )
        st.markdown(
            "**Struktur kolom wajib dataset:** `No`, `Tahun`, `Kode_Wilayah`, "
            "`Provinsi`, `Kabupaten_Kota`, `Kelompok_Bahan_Pangan`, `Komoditas`, `Konsumsi_Pangan`."
        )
        st.stop()

    try:
        df_clean, jumlah_subtotal = muat_dan_bersihkan_data(
            local_path_str=str(local_file),
            local_mtime=local_file.stat().st_mtime,
            gabung_variasi_huruf=gabung_variasi_huruf,
        )
        nama_sumber = local_file.name
    except Exception as exc:
        st.error(f"Gagal memuat dan memproses dataset: {exc}")
        st.stop()

    if df_clean.empty:
        st.warning(
            "Dataset tidak memiliki baris komoditas yang valid setelah proses pembersihan data."
        )
        st.stop()

    st.sidebar.markdown(
        f"""
        <div class="sidebar-status-chip" title="{nama_sumber}">
            <span class="sidebar-status-dot"></span>
            <span><strong>{len(df_clean):,}</strong> baris aktif • <strong>{jumlah_subtotal:,}</strong> subtotal disaring</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # B. Sidebar Filter (Cascading / Dinamis)
    daftar_tahun = sorted(df_clean["Tahun"].unique().tolist())
    min_tahun, max_tahun = min(daftar_tahun), max(daftar_tahun)
    default_awal = 2021 if 2021 in daftar_tahun and 2021 <= max_tahun else min_tahun
    default_akhir = 2025 if 2025 in daftar_tahun and 2025 >= default_awal else max_tahun
    default_fokus = 2025 if 2025 in daftar_tahun else max_tahun
    daftar_provinsi = sorted(df_clean["Provinsi"].unique().tolist())
    daftar_kelompok = sorted(df_clean["Kelompok_Bahan_Pangan"].unique().tolist())

    # Inisialisasi Session State dengan aman (sinkron jika dataset/opsi berubah)
    opsi_kelompok_sig = tuple(daftar_kelompok)
    if st.session_state.get("_kelompok_sig") != opsi_kelompok_sig:
        st.session_state["_kelompok_sig"] = opsi_kelompok_sig
        st.session_state["filter_kelompok"] = list(daftar_kelompok)

    if (
        "filter_rentang_tahun" not in st.session_state
        or st.session_state["filter_rentang_tahun"][0] < min_tahun
        or st.session_state["filter_rentang_tahun"][1] > max_tahun
    ):
        st.session_state["filter_rentang_tahun"] = (default_awal, default_akhir)

    if st.session_state.get("filter_tahun_fokus") not in daftar_tahun:
        st.session_state["filter_tahun_fokus"] = default_fokus

    opsi_provinsi = ["Semua Provinsi"] + daftar_provinsi
    if st.session_state.get("filter_provinsi") not in opsi_provinsi:
        st.session_state["filter_provinsi"] = "Semua Provinsi"

    def _reset_semua_filter() -> None:
        st.session_state["filter_rentang_tahun"] = (default_awal, default_akhir)
        st.session_state["filter_tahun_fokus"] = default_fokus
        st.session_state["filter_provinsi"] = "Semua Provinsi"
        st.session_state["filter_kab_kota"] = "Semua Kabupaten/Kota"
        st.session_state["filter_kelompok"] = list(daftar_kelompok)

    def _pilih_semua_kelompok() -> None:
        st.session_state["filter_kelompok"] = list(daftar_kelompok)

    def _kosongkan_kelompok() -> None:
        st.session_state["filter_kelompok"] = []

    hdr_col1, hdr_col2 = st.sidebar.columns([1.8, 1.0])
    with hdr_col1:
        st.markdown(
            '<div class="sidebar-filter-heading">🎛️ Filter Analisis</div>',
            unsafe_allow_html=True,
        )
    with hdr_col2:
        st.button(
            "↺ Reset",
            width="stretch",
            on_click=_reset_semua_filter,
        )

    # 1. Rentang Tahun Analisis
    if min_tahun < max_tahun:
        rentang_tahun = st.sidebar.slider(
            "📅 Rentang Tahun Analisis",
            min_value=min_tahun,
            max_value=max_tahun,
            step=1,
            key="filter_rentang_tahun",
        )
    else:
        rentang_tahun = (min_tahun, max_tahun)
        st.sidebar.info(f"📅 Rentang Tahun Analisis: {min_tahun}")

    tahun_awal, tahun_akhir = rentang_tahun

    # 2. Tahun Fokus (Snapshot) — klik langsung 1-tap jika <= 6 tahun
    if len(daftar_tahun) <= 6:
        tahun_fokus = st.sidebar.segmented_control(
            "🎯 Tahun Fokus (Snapshot)",
            options=daftar_tahun,
            selection_mode="single",
            required=True,
            key="filter_tahun_fokus",
            width="stretch",
            help="Klik langsung tahun untuk kartu KPI, Treemap komposisi, dan peringkat.",
        )
        if tahun_fokus is None:
            tahun_fokus = default_fokus
    else:
        tahun_fokus = st.sidebar.selectbox(
            "🎯 Tahun Fokus (Snapshot)",
            options=daftar_tahun,
            key="filter_tahun_fokus",
            help="Digunakan untuk kartu KPI, Treemap komposisi, dan peringkat.",
        )

    # 3. Provinsi
    pilihan_provinsi = st.sidebar.selectbox(
        "🗺️ Provinsi",
        options=opsi_provinsi,
        key="filter_provinsi",
    )

    # 4. Kabupaten/Kota (Dinamis menyesuaikan Provinsi terpilih)
    if pilihan_provinsi == "Semua Provinsi":
        df_untuk_kab = df_clean
    else:
        df_untuk_kab = df_clean[df_clean["Provinsi"] == pilihan_provinsi]

    daftar_kab_kota = sorted(df_untuk_kab["Kabupaten_Kota"].unique().tolist())
    opsi_kab_kota = ["Semua Kabupaten/Kota"] + daftar_kab_kota
    if st.session_state.get("filter_kab_kota") not in opsi_kab_kota:
        st.session_state["filter_kab_kota"] = "Semua Kabupaten/Kota"
    pilihan_kab_kota = st.sidebar.selectbox(
        "🏙️ Kabupaten/Kota",
        options=opsi_kab_kota,
        key="filter_kab_kota",
    )

    # 5. Kelompok Bahan Pangan — chip interaktif klik-langsung tanpa terpotong
    pilihan_kelompok = st.sidebar.pills(
        f"🧺 Kelompok Bahan Pangan ({len(st.session_state.get('filter_kelompok', []))}/{len(daftar_kelompok)})",
        options=daftar_kelompok,
        selection_mode="multi",
        key="filter_kelompok",
    )
    if pilihan_kelompok is None:
        pilihan_kelompok = []

    btn_k1, btn_k2 = st.sidebar.columns(2)
    with btn_k1:
        st.button(
            "✓ Pilih Semua",
            width="stretch",
            key="btn_pilih_semua_kel",
            on_click=_pilih_semua_kelompok,
        )
    with btn_k2:
        st.button(
            "✕ Kosongkan",
            width="stretch",
            key="btn_kosongkan_kel",
            on_click=_kosongkan_kelompok,
        )

    if not pilihan_kelompok:
        st.warning(
            "Silakan pilih minimal satu **Kelompok Bahan Pangan** pada panel filter di bilah samping."
        )
        st.stop()

    # Penerapan Filter ke Dataset
    mask_wilayah_kelompok = df_clean["Kelompok_Bahan_Pangan"].isin(pilihan_kelompok)
    if pilihan_provinsi != "Semua Provinsi":
        mask_wilayah_kelompok &= df_clean["Provinsi"] == pilihan_provinsi
    if pilihan_kab_kota != "Semua Kabupaten/Kota":
        mask_wilayah_kelompok &= df_clean["Kabupaten_Kota"] == pilihan_kab_kota

    df_scoped = df_clean[mask_wilayah_kelompok].copy()
    df_trend = df_scoped[
        (df_scoped["Tahun"] >= tahun_awal) & (df_scoped["Tahun"] <= tahun_akhir)
    ].copy()
    df_focus = df_scoped[df_scoped["Tahun"] == tahun_fokus].copy()

    # A. Konfigurasi Header Utama (Hero Banner + Pills Filter Aktif)
    st.markdown(
        f"""
        <div class="hero-banner">
            <span class="hero-badge">Dashboard Visualisasi Data • {min_tahun}–{max_tahun}</span>
            <div class="hero-title">🌾 PanganTrack ID (2021–2025)</div>
            <p class="hero-subtitle">
                Dashboard Analisis Pola Konsumsi Pangan Wilayah — Evaluasi tren historis multi-tahun,
                struktur komposisi kelompok bahan pangan, dan perbandingan konsumsi antar-Provinsi
                serta Kabupaten/Kota. Seluruh metrik dihitung dari agregasi bersih <b>Konsumsi_Pangan</b>
                tanpa baris subtotal untuk mencegah penghitungan ganda.
            </p>
            <div class="pill-row">
                <span class="filter-pill">📅 Tahun Fokus: <strong>{tahun_fokus}</strong></span>
                <span class="filter-pill">📈 Rentang Tren: <strong>{tahun_awal}–{tahun_akhir}</strong></span>
                <span class="filter-pill">🗺️ Provinsi: <strong>{pilihan_provinsi}</strong></span>
                <span class="filter-pill">🏙️ Kab/Kota: <strong>{pilihan_kab_kota}</strong></span>
                <span class="filter-pill">🧺 Kelompok Pangan: <strong>{len(pilihan_kelompok)}/{len(daftar_kelompok)}</strong></span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if df_scoped.empty or df_trend.empty:
        st.warning(
            "Kombinasi filter yang dipilih tidak menghasilkan data. "
            "Silakan ubah pilihan wilayah, rentang tahun, atau kelompok bahan pangan."
        )
        st.stop()

    if df_focus.empty:
        st.warning(
            f"Tidak ditemukan data untuk **Tahun Fokus {tahun_fokus}** dengan kombinasi "
            "filter wilayah dan kelompok bahan pangan yang sedang aktif."
        )
        st.stop()

    # ==========================================================================
    # C. BARIS 1 — KPI CARDS (4 Kolom)
    # ==========================================================================
    total_fokus = float(df_focus["Konsumsi_Pangan"].sum())

    # Metrik 1: Total Agregat Konsumsi + YoY Delta
    tahun_sebelumnya = tahun_fokus - 1
    df_prev_year = df_scoped[df_scoped["Tahun"] == tahun_sebelumnya]
    if not df_prev_year.empty:
        total_prev = float(df_prev_year["Konsumsi_Pangan"].sum())
        if total_prev > 0:
            yoy_pct = ((total_fokus - total_prev) / total_prev) * 100.0
            delta_yoy = f"{yoy_pct:+.2f}% YoY (vs {tahun_sebelumnya})"
        else:
            delta_yoy = None
    else:
        delta_yoy = None

    # Metrik 2: Pertumbuhan Periode (tahun_awal -> tahun_akhir)
    total_awal_periode = float(
        df_trend[df_trend["Tahun"] == tahun_awal]["Konsumsi_Pangan"].sum()
    )
    total_akhir_periode = float(
        df_trend[df_trend["Tahun"] == tahun_akhir]["Konsumsi_Pangan"].sum()
    )
    if tahun_awal != tahun_akhir and total_awal_periode > 0:
        pertumbuhan_periode = (
            (total_akhir_periode - total_awal_periode) / total_awal_periode
        ) * 100.0
        nilai_pertumbuhan = f"{pertumbuhan_periode:+.2f}%"
        delta_periode = f"{format_angka(total_akhir_periode - total_awal_periode)} selisih"
    elif tahun_awal == tahun_akhir:
        nilai_pertumbuhan = "0,00%"
        delta_periode = "Rentang 1 tahun"
    else:
        nilai_pertumbuhan = "N/A"
        delta_periode = "Data tahun awal nol"

    # Metrik 3: Komoditas Dominan pada Tahun Fokus
    agregat_komoditas = (
        df_focus.groupby("Komoditas")["Konsumsi_Pangan"].sum().sort_values(ascending=False)
    )
    komoditas_dominan = str(agregat_komoditas.index[0])
    nilai_komoditas_dominan = float(agregat_komoditas.iloc[0])

    # Metrik 4: Wilayah Konsumsi Tertinggi pada Tahun Fokus
    kolom_wilayah_kpi = (
        "Provinsi"
        if (pilihan_provinsi == "Semua Provinsi" and pilihan_kab_kota == "Semua Kabupaten/Kota")
        else "Kabupaten_Kota"
    )
    agregat_wilayah = (
        df_focus.groupby(kolom_wilayah_kpi)["Konsumsi_Pangan"]
        .sum()
        .sort_values(ascending=False)
    )
    wilayah_tertinggi = str(agregat_wilayah.index[0])
    nilai_wilayah_tertinggi = float(agregat_wilayah.iloc[0])

    kpi_col1, kpi_col2, kpi_col3, kpi_col4 = st.columns(4)
    with kpi_col1:
        st.metric(
            label=f"Total Konsumsi ({tahun_fokus})",
            value=format_angka(total_fokus),
            delta=delta_yoy,
        )
    with kpi_col2:
        st.metric(
            label=f"Pertumbuhan Periode ({tahun_awal}–{tahun_akhir})",
            value=nilai_pertumbuhan,
            delta=delta_periode,
            delta_color=(
                "normal"
                if tahun_awal != tahun_akhir and total_awal_periode > 0
                else "off"
            ),
        )
    with kpi_col3:
        st.metric(
            label=f"Komoditas Dominan ({tahun_fokus})",
            value=komoditas_dominan,
            delta=f"Total: {format_angka(nilai_komoditas_dominan)}",
            delta_color="off",
        )
    with kpi_col4:
        label_wilayah = (
            "Provinsi Tertinggi"
            if kolom_wilayah_kpi == "Provinsi"
            else "Kab/Kota Tertinggi"
        )
        st.metric(
            label=f"{label_wilayah} ({tahun_fokus})",
            value=wilayah_tertinggi,
            delta=f"Total: {format_angka(nilai_wilayah_tertinggi)}",
            delta_color="off",
        )

    st.markdown("<div style='height: 0.7rem;'></div>", unsafe_allow_html=True)

    # ==========================================================================
    # D. BARIS 2 — VISUALISASI TREN HISTORIS (Full Width & Multi-Mode)
    # ==========================================================================
    st.markdown(
        f"""
        <div class="section-title">📈 Eksplorasi Tren Konsumsi Pangan ({tahun_awal}–{tahun_akhir})</div>
        <div class="section-caption">
            Klik item legenda untuk menyembunyikan/menampilkan seri data, atau klik ganda untuk mengisolasi satu kategori.
        </div>
        """,
        unsafe_allow_html=True,
    )

    ctrl_kiri, ctrl_kanan = st.columns([1.0, 1.4])
    with ctrl_kiri:
        mode_tren = st.segmented_control(
            "Rincian Garis Berdasarkan:",
            options=["Kelompok Bahan Pangan", "Top 5 Komoditas"],
            default="Kelompok Bahan Pangan",
            selection_mode="single",
            key="seg_mode_tren",
        )
        if not mode_tren:
            mode_tren = "Kelompok Bahan Pangan"

    with ctrl_kanan:
        mode_skala = st.segmented_control(
            "Skala / Perspektif Metrik:",
            options=[
                "Nilai Absolut",
                "Skala Logaritmik",
                "Indeks (Tahun Awal = 100)",
                "Kontribusi (%)",
            ],
            default="Nilai Absolut",
            selection_mode="single",
            key="seg_mode_skala",
        )
        if not mode_skala:
            mode_skala = "Nilai Absolut"

    tab_tren_garis, tab_heatmap, tab_area_pangsa = st.tabs(
        [
            "📉 Grafik Tren Garis",
            "🔥 Peta Panas (Heatmap) Tahunan",
            "📊 Pergeseran Proporsi (100%)",
        ]
    )

    with tab_tren_garis:
        fig_tren = buat_grafik_tren(
            df_trend=df_trend,
            mode_rincian=mode_tren,
            mode_skala=mode_skala,
            tahun_awal=tahun_awal,
            tahun_akhir=tahun_akhir,
        )
        st.plotly_chart(fig_tren, width="stretch")

    with tab_heatmap:
        fig_heatmap = buat_heatmap_tren(
            df_trend=df_trend,
            mode_rincian=mode_tren,
            tahun_awal=tahun_awal,
            tahun_akhir=tahun_akhir,
        )
        st.plotly_chart(fig_heatmap, width="stretch")

    with tab_area_pangsa:
        fig_area = buat_area_proporsi_tren(
            df_trend=df_trend,
            tahun_awal=tahun_awal,
            tahun_akhir=tahun_akhir,
        )
        st.plotly_chart(fig_area, width="stretch")

    st.divider()

    # ==========================================================================
    # E. BARIS 3 — KOMPOSISI & PERINGKAT (2 Kolom Sejajar)
    # ==========================================================================
    col_kiri, col_kanan = st.columns([1.05, 1.0], gap="large")

    with col_kiri:
        st.markdown(
            f"""
            <div class="section-title">🧩 Komposisi Hierarki Pangan ({tahun_fokus})</div>
            <div class="section-caption">
                Klik kotak kelompok pada diagram untuk menelusuri rincian komoditas di dalamnya (drill-down).
            </div>
            """,
            unsafe_allow_html=True,
        )
        tipe_hierarki = st.segmented_control(
            "Tipe Visualisasi Hierarki:",
            options=["Treemap", "Sunburst"],
            default="Treemap",
            selection_mode="single",
            key="seg_tipe_hierarki",
        )
        if not tipe_hierarki:
            tipe_hierarki = "Treemap"

        if (df_focus["Konsumsi_Pangan"] > 0).any():
            fig_komposisi = buat_grafik_komposisi(
                df_focus=df_focus,
                tahun_fokus=tahun_fokus,
                tipe_diagram=tipe_hierarki,
            )
            st.plotly_chart(fig_komposisi, width="stretch")
        else:
            st.warning(
                f"Total konsumsi pangan pada tahun {tahun_fokus} bernilai 0, "
                "sehingga diagram komposisi tidak dapat dirender."
            )

    with col_kanan:
        st.markdown(
            f"""
            <div class="section-title">🏆 Peringkat & Komparasi ({tahun_fokus})</div>
            <div class="section-caption">
                Sesuaikan jumlah peringkat dan urutan untuk membandingkan komoditas maupun wilayah.
            </div>
            """,
            unsafe_allow_html=True,
        )
        rank_ctrl1, rank_ctrl2 = st.columns([1.1, 1.0])
        with rank_ctrl1:
            jumlah_top = st.slider(
                "Jumlah Peringkat (Top N):",
                min_value=5,
                max_value=20,
                value=10,
                step=1,
            )
        with rank_ctrl2:
            arah_peringkat = st.segmented_control(
                "Urutan:",
                options=["Tertinggi", "Terendah"],
                default="Tertinggi",
                selection_mode="single",
                key="seg_arah_peringkat",
            )
            if not arah_peringkat:
                arah_peringkat = "Tertinggi"

        is_tertinggi = arah_peringkat == "Tertinggi"
        awalan_judul = f"Top {jumlah_top}" if is_tertinggi else f"Bottom {jumlah_top}"

        tab_komoditas, tab_wilayah, tab_kuadran = st.tabs(
            [
                f"Top {jumlah_top} Komoditas",
                f"Top {jumlah_top} Kabupaten/Kota",
                "Kuadran Pertumbuhan",
            ]
        )

        with tab_komoditas:
            fig_top_komoditas = buat_bar_peringkat(
                df_focus=df_focus,
                kolom_grup="Komoditas",
                judul=f"{awalan_judul} Komoditas Konsumsi ({tahun_fokus})",
                label_y="Komoditas",
                warna_skala="Teal",
                jumlah_top=jumlah_top,
                tertinggi=is_tertinggi,
            )
            st.plotly_chart(fig_top_komoditas, width="stretch")

        with tab_wilayah:
            fig_top_wilayah = buat_bar_peringkat(
                df_focus=df_focus,
                kolom_grup="Kabupaten_Kota",
                judul=f"{awalan_judul} Kabupaten/Kota Konsumsi ({tahun_fokus})",
                label_y="Kabupaten/Kota",
                warna_skala="Greens",
                jumlah_top=jumlah_top,
                tertinggi=is_tertinggi,
            )
            st.plotly_chart(fig_top_wilayah, width="stretch")

        with tab_kuadran:
            kolom_kuadran = (
                "Provinsi"
                if (
                    pilihan_provinsi == "Semua Provinsi"
                    and pilihan_kab_kota == "Semua Kabupaten/Kota"
                )
                else "Komoditas"
            )
            label_kuadran = "Provinsi" if kolom_kuadran == "Provinsi" else "Komoditas"
            fig_kuadran = buat_scatter_kuadran(
                df_scoped=df_scoped,
                tahun_fokus=tahun_fokus,
                kolom_entitas=kolom_kuadran,
                label_entitas=label_kuadran,
            )
            if fig_kuadran is not None:
                st.plotly_chart(fig_kuadran, width="stretch")
            else:
                st.info(
                    f"Data pembanding tahun {tahun_fokus - 1} tidak tersedia untuk "
                    "menghitung pertumbuhan YoY pada kuadran ini."
                )

    st.divider()

    # ==========================================================================
    # F. BARIS 4 — EKSPLORASI DATA & UNDUH LAPORAN
    # ==========================================================================
    with st.expander("Lihat Tabel Data Lengkap & Unduh", expanded=False):
        cari_teks = st.text_input(
            "🔍 Cari di dalam tabel (Provinsi, Kabupaten/Kota, Kelompok, atau Komoditas):",
            placeholder="Contoh: Beras, Jawa Barat, Bandung...",
        ).strip()

        if cari_teks:
            pola = cari_teks.casefold()
            mask_cari = (
                df_trend["Provinsi"].str.casefold().str.contains(pola, regex=False)
                | df_trend["Kabupaten_Kota"].str.casefold().str.contains(pola, regex=False)
                | df_trend["Kelompok_Bahan_Pangan"]
                .str.casefold()
                .str.contains(pola, regex=False)
                | df_trend["Komoditas"].str.casefold().str.contains(pola, regex=False)
            )
            df_tampil = df_trend[mask_cari].copy()
        else:
            df_tampil = df_trend

        stat1, stat2, stat3, stat4 = st.columns(4)
        stat1.metric("Jumlah Baris", f"{len(df_tampil):,}")
        stat2.metric("Jumlah Provinsi", f"{df_tampil['Provinsi'].nunique():,}")
        stat3.metric("Jumlah Kab/Kota", f"{df_tampil['Kabupaten_Kota'].nunique():,}")
        stat4.metric("Komoditas Unik", f"{df_tampil['Komoditas'].nunique():,}")

        if df_tampil.empty:
            st.warning(f"Tidak ditemukan baris yang cocok dengan kata kunci '{cari_teks}'.")
        else:
            st.dataframe(
                df_tampil,
                width="stretch",
                hide_index=True,
                column_config={
                    "Tahun": st.column_config.NumberColumn("Tahun", format="%d"),
                    "Konsumsi_Pangan": st.column_config.NumberColumn(
                        "Konsumsi Pangan", format="%.2f"
                    ),
                },
            )

            csv_data = df_tampil.to_csv(index=False).encode("utf-8-sig")
            nama_file_unduh = (
                f"pangantrack_id_{tahun_awal}_{tahun_akhir}_"
                f"{pilihan_provinsi.lower().replace(' ', '_')}.csv"
            )
            st.download_button(
                label="⬇️ Unduh Data Terfilter (.csv)",
                data=csv_data,
                file_name=nama_file_unduh,
                mime="text/csv",
                type="primary",
            )


if __name__ == "__main__":
    main()

"""PanganTrack ID (2021–2025) — Dashboard Analisis Pola Konsumsi Pangan Wilayah."""

from __future__ import annotations

from html import escape
from pathlib import Path
from typing import Optional, Tuple

import numpy as np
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

        /* Kartu Ringkasan Temuan Visual */
        .insight-card {
            background: rgba(148, 163, 184, 0.06);
            border: 1px solid rgba(148, 163, 184, 0.22);
            border-left: 4px solid #10B981;
            border-radius: 14px;
            padding: 1.05rem 1.25rem;
            height: 100%;
        }
        .insight-card-alt {
            border-left-color: #0EA5E9;
        }
        .insight-title {
            font-size: 0.98rem;
            font-weight: 700;
            margin-bottom: 0.45rem;
        }
        .insight-body {
            font-size: 0.90rem;
            line-height: 1.6;
            opacity: 0.90;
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


def tampilkan_ringkasan_temuan(
    df_focus: pd.DataFrame,
    tahun_fokus: int,
    pilihan_provinsi: str,
) -> None:
    """Menampilkan ringkasan temuan dinamis dari Treemap & Horizontal Bar Chart."""
    total_fokus = float(df_focus["Konsumsi_Pangan"].sum())
    if total_fokus <= 0:
        return

    grp_agg = (
        df_focus.groupby("Kelompok_Bahan_Pangan")["Konsumsi_Pangan"]
        .sum()
        .sort_values(ascending=False)
    )
    kom_agg = (
        df_focus.groupby("Komoditas")["Konsumsi_Pangan"]
        .sum()
        .sort_values(ascending=False)
    )
    kab_agg = (
        df_focus.groupby(["Kabupaten_Kota", "Provinsi"])["Konsumsi_Pangan"]
        .sum()
        .sort_values(ascending=False)
    )

    # Susun Temuan 1: Komposisi Kelompok & Komoditas Utama
    top_grp_items = [
        f"<b>{escape(str(nama))}</b> ({format_angka(float(val))} / <b>{float(val) / total_fokus * 100:.2f}%</b>)"
        for nama, val in grp_agg.head(3).items()
    ]
    top3_pct = float(grp_agg.head(3).sum()) / total_fokus * 100.0
    jumlah_kelompok_aktif = len(grp_agg)

    top_kom_items = [
        f"<b>{escape(str(nama))}</b> ({format_angka(float(val))} / {float(val) / total_fokus * 100:.2f}%)"
        for nama, val in kom_agg.head(3).items()
    ]

    if jumlah_kelompok_aktif >= 3:
        teks_kelompok = (
            f"Tiga kelompok utama menguasai <b>{top3_pct:.2f}%</b> dari total konsumsi "
            f"(<b>{format_angka(total_fokus)}</b>), yaitu {', '.join(top_grp_items[:-1])}, "
            f"dan {top_grp_items[-1]}."
        )
    else:
        teks_kelompok = (
            f"Dari total konsumsi <b>{format_angka(total_fokus)}</b>, komposisi "
            f"kelompok bahan pangan terdiri atas {', '.join(top_grp_items)}."
        )

    teks_temuan_1 = (
        f"{teks_kelompok} Pada tingkat komoditas, konsumsi terbesar disumbang oleh "
        f"{', '.join(top_kom_items[:-1]) + ', dan ' + top_kom_items[-1] if len(top_kom_items) > 1 else top_kom_items[0]}."
    )

    # Susun Temuan 2: Disparitas & Kekhasan Pangan Lokal Antarwilayah
    jumlah_kab = len(kab_agg)
    if jumlah_kab > 1:
        (kab1, prov1), val1 = kab_agg.index[0], float(kab_agg.iloc[0])
        (kab2, _), val2 = kab_agg.index[1], float(kab_agg.iloc[1])
        rata_kab = float(kab_agg.mean())
        kab_positif = kab_agg[kab_agg > 0]
        (kab_min, _), val_min = (
            (kab_positif.index[-1], float(kab_positif.iloc[-1]))
            if not kab_positif.empty
            else (kab_agg.index[-1], float(kab_agg.iloc[-1]))
        )

        # Cek kelompok pangan dominan di wilayah #1
        grp_kab1 = (
            df_focus[df_focus["Kabupaten_Kota"] == kab1]
            .groupby("Kelompok_Bahan_Pangan")["Konsumsi_Pangan"]
            .sum()
            .sort_values(ascending=False)
        )
        dom_kab1_nama = str(grp_kab1.index[0])
        dom_kab1_val = float(grp_kab1.iloc[0])
        dom_agregat_nama = str(grp_agg.index[0])

        if dom_kab1_nama != dom_agregat_nama:
            catatan_lokal = (
                f"Berbeda dari pola agregat yang didominasi {escape(dom_agregat_nama)}, "
                f"konsumsi di {escape(str(kab1))} justru ditopang oleh kelompok "
                f"<b>{escape(dom_kab1_nama)}</b> ({format_angka(dom_kab1_val)}), "
                f"yang menunjukkan keragaman pangan pokok lokal antarwilayah."
            )
        else:
            catatan_lokal = (
                f"Struktur konsumsi di {escape(str(kab1))} sejalan dengan pola agregat, "
                f"dipimpin oleh kelompok <b>{escape(dom_kab1_nama)}</b> ({format_angka(dom_kab1_val)})."
            )

        cakupan_wilayah_teks = (
            "nasional"
            if pilihan_provinsi == "Semua Provinsi"
            else f"Provinsi {escape(pilihan_provinsi)}"
        )
        teks_temuan_2 = (
            f"Dari <b>{jumlah_kab:,}</b> Kabupaten/Kota pada cakupan {cakupan_wilayah_teks}, "
            f"peringkat teratas ditempati oleh <b>{escape(str(kab1))}</b> ({escape(str(prov1))}, "
            f"<b>{format_angka(val1)}</b>) dan <b>{escape(str(kab2))}</b> (<b>{format_angka(val2)}</b>). "
            f"Angka ini melampaui rata-rata wilayah (<b>{format_angka(rata_kab)}</b>) serta jauh di atas "
            f"wilayah terendah (<b>{escape(str(kab_min))}</b>, {format_angka(val_min)}). {catatan_lokal}"
        )
    else:
        (kab_tunggal, prov_tunggal), val_tunggal = kab_agg.index[0], float(kab_agg.iloc[0])
        grp_dom = str(grp_agg.index[0])
        grp_dom_val = float(grp_agg.iloc[0])
        teks_temuan_2 = (
            f"Wilayah terpilih <b>{escape(str(kab_tunggal))}</b> ({escape(str(prov_tunggal))}) "
            f"mencatat total konsumsi sebesar <b>{format_angka(val_tunggal)}</b> pada tahun {tahun_fokus}, "
            f"dengan kontributor utama berasal dari kelompok <b>{escape(grp_dom)}</b> "
            f"({format_angka(grp_dom_val)} atau <b>{grp_dom_val / total_fokus * 100:.2f}%</b>)."
        )

    st.markdown(
        f"""
        <div class="section-title">📌 Temuan Utama Keragaman Konsumsi Pangan ({tahun_fokus})</div>
        <div class="section-caption">
            Interpretasi otomatis dari grafik Treemap komposisi dan Horizontal Bar Chart peringkat antarwilayah sesuai filter aktif.
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_t1, col_t2 = st.columns(2, gap="large")
    with col_t1:
        st.markdown(
            f"""
            <div class="insight-card">
                <div class="insight-title">1. Dominasi Komposisi Kelompok &amp; Komoditas Utama</div>
                <div class="insight-body">{teks_temuan_1}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_t2:
        st.markdown(
            f"""
            <div class="insight-card insight-card-alt">
                <div class="insight-title">2. Disparitas &amp; Kekhasan Pangan Antarwilayah</div>
                <div class="insight-body">{teks_temuan_2}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )


# ==============================================================================
# MODUL PERAMALAN DERET WAKTU (TIME-SERIES FORECASTING)
# ==============================================================================
def redam_anomali_mad(y: np.ndarray) -> Tuple[np.ndarray, list[int]]:
    """Mendeteksi dan meredam lonjakan anomali ekstrem memakai Modified Z-Score (MAD)."""
    if len(y) < 4:
        return y.copy(), []

    med = float(np.median(y))
    mad = float(np.median(np.abs(y - med)))
    if mad <= 1e-9:
        return y.copy(), []

    mod_z = 0.6745 * (y - med) / mad
    mask_anomali = np.abs(mod_z) > 3.5
    if not mask_anomali.any() or int((~mask_anomali).sum()) < 2:
        return y.copy(), []

    y_clean = y.copy()
    idx = np.arange(len(y), dtype=float)
    y_clean[mask_anomali] = np.interp(idx[mask_anomali], idx[~mask_anomali], y[~mask_anomali])
    indeks_anomali = [int(i) for i in np.where(mask_anomali)[0]]
    return y_clean, indeks_anomali


def proyeksi_deret_waktu(
    years: np.ndarray,
    values: np.ndarray,
    horizon: int,
    model_name: str,
    redam_anomali: bool = True,
) -> dict[str, object]:
    """Memproyeksikan deret waktu tahunan menggunakan ARIMA(1,1,0), Holt, atau Theil-Sen."""
    y_raw = values.astype(float)
    n = len(y_raw)
    if n < 2:
        raise ValueError("Minimal dibutuhkan 2 tahun data historis untuk melakukan proyeksi.")

    y_fit, indeks_anomali = (
        redam_anomali_mad(y_raw) if redam_anomali else (y_raw.copy(), [])
    )
    future_years = np.arange(int(years[-1]) + 1, int(years[-1]) + horizon + 1, dtype=int)

    if model_name == "ARIMA (1,1,0)":
        diffs = np.diff(y_fit)
        if len(diffs) >= 3:
            X = np.column_stack([np.ones(len(diffs) - 1), diffs[:-1]])
            coef, *_ = np.linalg.lstsq(X, diffs[1:], rcond=None)
            c_ar = float(coef[0])
            phi_ar = float(np.clip(coef[1], -0.7, 0.7))
            # Fit in-sample
            fitted = np.empty(n, dtype=float)
            fitted[0] = y_fit[0]
            fitted[1] = y_fit[1]
            for t in range(2, n):
                fitted[t] = max(0.0, y_fit[t - 1] + c_ar + phi_ar * diffs[t - 2])
            resid = y_fit[2:] - fitted[2:]
            sigma = float(np.std(resid, ddof=1)) if len(resid) > 1 else float(np.std(diffs))

            preds = []
            prev_y = float(y_fit[-1])
            prev_d = float(diffs[-1])
            for _ in range(horizon):
                next_d = c_ar + phi_ar * prev_d
                prev_y = max(0.0, prev_y + next_d)
                preds.append(prev_y)
                prev_d = next_d
            y_pred = np.array(preds, dtype=float)
        else:
            drift = float(np.mean(diffs))
            fitted = np.concatenate([[y_fit[0]], y_fit[:-1] + drift])
            resid = y_fit[1:] - fitted[1:]
            sigma = float(np.std(resid)) if len(resid) > 0 else 0.0
            y_pred = np.maximum(0.0, y_fit[-1] + drift * np.arange(1, horizon + 1))

        steps = np.sqrt(np.arange(1, horizon + 1, dtype=float))
        margin = 1.96 * sigma * steps

    elif model_name == "Holt's Exponential Smoothing":
        phi_damp = 0.85
        best_sse = float("inf")
        best_params = (0.5, 0.3)
        best_fitted = y_fit.copy()
        best_state = (float(y_fit[-1]), 0.0)

        for alpha in (0.2, 0.4, 0.6, 0.8):
            for beta in (0.1, 0.3, 0.5, 0.7):
                level = float(y_fit[0])
                trend = float(y_fit[1] - y_fit[0])
                f_vals = np.empty(n, dtype=float)
                f_vals[0] = level
                for t in range(1, n):
                    f_vals[t] = max(0.0, level + phi_damp * trend)
                    prev_level = level
                    level = alpha * y_fit[t] + (1.0 - alpha) * (level + phi_damp * trend)
                    trend = beta * (level - prev_level) + (1.0 - beta) * (phi_damp * trend)
                sse = float(np.sum((y_fit[1:] - f_vals[1:]) ** 2))
                if sse < best_sse:
                    best_sse = sse
                    best_params = (alpha, beta)
                    best_fitted = f_vals
                    best_state = (level, trend)

        _ = best_params
        fitted = best_fitted
        final_level, final_trend = best_state
        resid = y_fit[1:] - fitted[1:]
        sigma = float(np.std(resid, ddof=1)) if len(resid) > 1 else float(np.std(resid))

        preds = []
        damp_sum = 0.0
        for h in range(1, horizon + 1):
            damp_sum += phi_damp**h
            preds.append(max(0.0, final_level + damp_sum * final_trend))
        y_pred = np.array(preds, dtype=float)
        margin = 1.96 * sigma * np.sqrt(np.arange(1, horizon + 1, dtype=float))

    else:
        # Regresi Tren Robust (Theil-Sen Median Slope)
        x = np.arange(n, dtype=float)
        slopes = [
            (y_fit[j] - y_fit[i]) / (j - i)
            for i in range(n)
            for j in range(i + 1, n)
        ]
        slope = float(np.median(slopes))
        intercept = float(np.median(y_fit - slope * x))
        fitted = np.maximum(0.0, intercept + slope * x)
        resid = y_fit - fitted
        sigma = float(np.std(resid, ddof=2)) if n > 2 else float(np.std(resid))

        x_future = np.arange(n, n + horizon, dtype=float)
        y_pred = np.maximum(0.0, intercept + slope * x_future)
        x_mean = float(np.mean(x))
        sxx = float(np.sum((x - x_mean) ** 2)) or 1.0
        margin = 1.96 * sigma * np.sqrt(1.0 + 1.0 / n + ((x_future - x_mean) ** 2) / sxx)

    lower = np.maximum(0.0, y_pred - margin)
    upper = y_pred + margin

    valid_mask = y_fit > 0
    mape = (
        float(np.mean(np.abs((y_fit[valid_mask] - fitted[valid_mask]) / y_fit[valid_mask])) * 100.0)
        if valid_mask.any()
        else 0.0
    )
    rmse = float(np.sqrt(np.mean((y_fit - fitted) ** 2)))
    anomali_tahun = [int(years[i]) for i in indeks_anomali]

    return {
        "future_years": future_years,
        "y_pred": y_pred,
        "lower": lower,
        "upper": upper,
        "mape": mape,
        "rmse": rmse,
        "anomali_tahun": anomali_tahun,
    }


def buat_grafik_proyeksi(
    df_scoped: pd.DataFrame,
    target_mode: str,
    model_name: str,
    horizon: int,
    redam_anomali: bool,
) -> Tuple[go.Figure, pd.DataFrame, dict[str, object]]:
    """Membangun grafik proyeksi interaktif beserta tabel ringkas dan metrik akurasi."""
    fig = go.Figure()
    baris_tabel: list[dict[str, object]] = []
    meta_ringkas: dict[str, object] = {}

    if target_mode == "Total Konsumsi Agregat":
        seri_dict = {
            "Total Konsumsi": df_scoped.groupby("Tahun")["Konsumsi_Pangan"]
            .sum()
            .sort_index()
        }
    elif target_mode == "Per Kelompok Bahan Pangan":
        top_groups = (
            df_scoped.groupby("Kelompok_Bahan_Pangan")["Konsumsi_Pangan"]
            .sum()
            .nlargest(5)
            .index.tolist()
        )
        seri_dict = {
            grp: df_scoped[df_scoped["Kelompok_Bahan_Pangan"] == grp]
            .groupby("Tahun")["Konsumsi_Pangan"]
            .sum()
            .sort_index()
            for grp in top_groups
        }
    else:
        top_kom = (
            df_scoped.groupby("Komoditas")["Konsumsi_Pangan"]
            .sum()
            .nlargest(3)
            .index.tolist()
        )
        seri_dict = {
            kom: df_scoped[df_scoped["Komoditas"] == kom]
            .groupby("Tahun")["Konsumsi_Pangan"]
            .sum()
            .sort_index()
            for kom in top_kom
        }

    semua_tahun_hist = sorted(df_scoped["Tahun"].unique().tolist())
    tahun_terakhir_hist = int(max(semua_tahun_hist))
    semua_anomali: set[int] = set()
    mape_list: list[float] = []
    rmse_list: list[float] = []

    for idx_seri, (nama_seri, s_hist) in enumerate(seri_dict.items()):
        s_hist = s_hist.reindex(semua_tahun_hist, fill_value=0.0)
        years_arr = s_hist.index.to_numpy(dtype=int)
        vals_arr = s_hist.to_numpy(dtype=float)
        warna = COLOR_PALETTE[idx_seri % len(COLOR_PALETTE)]

        hasil = proyeksi_deret_waktu(
            years=years_arr,
            values=vals_arr,
            horizon=horizon,
            model_name=model_name,
            redam_anomali=redam_anomali,
        )
        future_years = hasil["future_years"]
        y_pred = hasil["y_pred"]
        lower = hasil["lower"]
        upper = hasil["upper"]
        mape_list.append(float(hasil["mape"]))
        rmse_list.append(float(hasil["rmse"]))
        semua_anomali.update(hasil["anomali_tahun"])

        # Garis Historis
        fig.add_trace(
            go.Scatter(
                x=years_arr,
                y=vals_arr,
                mode="lines+markers",
                name=f"{nama_seri} (Historis)",
                line=dict(color=warna, width=3),
                marker=dict(size=8, color=warna),
                legendgroup=nama_seri,
                hovertemplate=(
                    f"<b>{nama_seri} (Historis)</b><br>"
                    "Tahun: %{x}<br>Konsumsi: %{y:,.2f}<extra></extra>"
                ),
            )
        )

        # Sambungkan titik terakhir historis ke titik proyeksi
        x_proj = np.concatenate([[years_arr[-1]], future_years])
        y_proj = np.concatenate([[vals_arr[-1]], y_pred])

        if target_mode == "Total Konsumsi Agregat":
            fig.add_trace(
                go.Scatter(
                    x=np.concatenate([future_years, future_years[::-1]]),
                    y=np.concatenate([upper, lower[::-1]]),
                    fill="toself",
                    fillcolor="rgba(16, 185, 129, 0.14)",
                    line=dict(color="rgba(255,255,255,0)"),
                    hoverinfo="skip",
                    showlegend=True,
                    name="Interval Kepercayaan 95%",
                )
            )

        fig.add_trace(
            go.Scatter(
                x=x_proj,
                y=y_proj,
                mode="lines+markers",
                name=f"{nama_seri} (Proyeksi)",
                line=dict(color=warna, width=2.8, dash="dash"),
                marker=dict(size=8, symbol="diamond", color=warna),
                legendgroup=nama_seri,
                hovertemplate=(
                    f"<b>{nama_seri} (Proyeksi)</b><br>"
                    "Tahun: %{x}<br>Proyeksi: %{y:,.2f}<extra></extra>"
                ),
            )
        )

        for i_h, thn_f in enumerate(future_years):
            baris_tabel.append(
                {
                    "Kategori": nama_seri,
                    "Tahun": int(thn_f),
                    "Proyeksi_Konsumsi": round(float(y_pred[i_h]), 2),
                    "Batas_Bawah_95": round(float(lower[i_h]), 2),
                    "Batas_Atas_95": round(float(upper[i_h]), 2),
                }
            )

        if idx_seri == 0:
            meta_ringkas["nilai_akhir_hist"] = float(vals_arr[-1])
            meta_ringkas["tahun_akhir_hist"] = int(years_arr[-1])
            meta_ringkas["nilai_akhir_proj"] = float(y_pred[-1])
            meta_ringkas["tahun_akhir_proj"] = int(future_years[-1])

    fig.add_vline(
        x=tahun_terakhir_hist,
        line_dash="dot",
        line_width=1.8,
        line_color="rgba(148, 163, 184, 0.7)",
        annotation_text="Batas Historis → Proyeksi",
        annotation_position="top left",
        annotation_font=dict(size=11),
    )

    fig = gaya_layout_plotly_umum(fig, tinggi=460)
    fig.update_layout(
        title=f"Proyeksi Konsumsi Pangan ({model_name}) — {target_mode}",
        xaxis=dict(tickmode="linear", dtick=1, title="Tahun"),
        yaxis=dict(title="Total Konsumsi Pangan", separatethousands=True),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            title=None,
        ),
        margin=dict(l=20, r=25, t=58, b=95),
        hovermode="x unified",
    )

    meta_ringkas["mape"] = float(np.mean(mape_list)) if mape_list else 0.0
    meta_ringkas["rmse"] = float(np.mean(rmse_list)) if rmse_list else 0.0
    meta_ringkas["anomali_tahun"] = sorted(semua_anomali)

    df_proj_table = pd.DataFrame(baris_tabel)
    return fig, df_proj_table, meta_ringkas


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
    # E2. RINGKASAN TEMUAN VISUAL (DINAMIS SESUAI FILTER AKTIF)
    # ==========================================================================
    tampilkan_ringkasan_temuan(
        df_focus=df_focus,
        tahun_fokus=tahun_fokus,
        pilihan_provinsi=pilihan_provinsi,
    )

    st.divider()

    # ==========================================================================
    # E3. PROYEKSI KEBUTUHAN KONSUMSI PANGAN (TIME-SERIES FORECASTING)
    # ==========================================================================
    st.markdown(
        """
        <div class="section-title">🔮 Proyeksi Kebutuhan Konsumsi Pangan (Forecasting)</div>
        <div class="section-caption">
            Pemodelan deret waktu untuk memproyeksikan kebutuhan konsumsi pangan pada tahun-tahun mendatang berdasarkan pola historis wilayah &amp; kelompok terpilih.
        </div>
        """,
        unsafe_allow_html=True,
    )

    if df_scoped["Tahun"].nunique() < 2:
        st.info(
            "Minimal dibutuhkan 2 tahun data historis pada filter aktif untuk menjalankan proyeksi deret waktu."
        )
    else:
        fc1, fc2, fc3, fc4 = st.columns([1.25, 1.35, 0.9, 1.0])
        with fc1:
            target_proyeksi = st.selectbox(
                "Target Proyeksi:",
                options=[
                    "Total Konsumsi Agregat",
                    "Per Kelompok Bahan Pangan",
                    "Top 3 Komoditas",
                ],
                index=0,
                key="fc_target",
            )
        with fc2:
            model_proyeksi = st.selectbox(
                "Model Peramalan:",
                options=[
                    "ARIMA (1,1,0)",
                    "Holt's Exponential Smoothing",
                    "Regresi Tren Robust (Theil-Sen)",
                ],
                index=0,
                key="fc_model",
            )
        with fc3:
            horizon_proyeksi = st.slider(
                "Horizon (Tahun):",
                min_value=1,
                max_value=5,
                value=3,
                step=1,
                key="fc_horizon",
            )
        with fc4:
            st.markdown("<div style='height: 1.65rem;'></div>", unsafe_allow_html=True)
            redam_anomali = st.toggle(
                "Redam Anomali (MAD)",
                value=True,
                key="fc_redam_anomali",
                help="Meredam lonjakan ekstrem (mis. anomali tahun 2022) sebelum melatih parameter model agar proyeksi tetap stabil.",
            )

        fig_proj, df_proj_table, meta_proj = buat_grafik_proyeksi(
            df_scoped=df_scoped,
            target_mode=target_proyeksi,
            model_name=model_proyeksi,
            horizon=horizon_proyeksi,
            redam_anomali=redam_anomali,
        )
        st.plotly_chart(fig_proj, width="stretch")

        # Ringkasan Metrik Proyeksi
        p_col1, p_col2, p_col3 = st.columns(3)
        if target_proyeksi == "Total Konsumsi Agregat" and "nilai_akhir_proj" in meta_proj:
            val_hist_akhir = float(meta_proj["nilai_akhir_hist"])
            val_proj_akhir = float(meta_proj["nilai_akhir_proj"])
            thn_hist_akhir = int(meta_proj["tahun_akhir_hist"])
            thn_proj_akhir = int(meta_proj["tahun_akhir_proj"])
            delta_proj_pct = (
                ((val_proj_akhir - val_hist_akhir) / val_hist_akhir) * 100.0
                if val_hist_akhir > 0
                else 0.0
            )
            laju_tahunan = (val_proj_akhir - val_hist_akhir) / horizon_proyeksi
            p_col1.metric(
                label=f"Proyeksi Total ({thn_proj_akhir})",
                value=format_angka(val_proj_akhir),
                delta=f"{delta_proj_pct:+.2f}% vs {thn_hist_akhir}",
            )
            p_col2.metric(
                label="Rata-rata Perubahan / Tahun",
                value=f"{'+' if laju_tahunan >= 0 else ''}{format_angka(laju_tahunan)}",
                delta=f"Horizon {horizon_proyeksi} tahun ke depan",
                delta_color="off",
            )
        else:
            p_col1.metric(
                label="Jumlah Seri Diproyeksikan",
                value=f"{df_proj_table['Kategori'].nunique()} seri",
                delta=f"Tahun {int(df_proj_table['Tahun'].min())}–{int(df_proj_table['Tahun'].max())}",
                delta_color="off",
            )
            p_col2.metric(
                label="Model Aktif",
                value=model_proyeksi.split(" (")[0],
                delta=f"Horizon +{horizon_proyeksi} tahun",
                delta_color="off",
            )

        p_col3.metric(
            label="Galat In-Sample (MAPE)",
            value=f"{meta_proj['mape']:.2f}%",
            delta=f"RMSE: {format_angka(float(meta_proj['rmse']))}",
            delta_color="off",
        )

        catatan_anomali = (
            f" Tahun anomali terdeteksi & diredam saat fitting: {', '.join(map(str, meta_proj['anomali_tahun']))}."
            if redam_anomali and meta_proj["anomali_tahun"]
            else ""
        )
        st.caption(
            f"Catatan metodologi: Proyeksi dihitung dari {df_scoped['Tahun'].nunique()} titik "
            "observasi tahunan historis sehingga hasil bersifat indikatif."
            f"{catatan_anomali}"
        )

        with st.expander("Lihat Tabel Rincian Proyeksi", expanded=False):
            st.dataframe(
                df_proj_table,
                width="stretch",
                hide_index=True,
                column_config={
                    "Tahun": st.column_config.NumberColumn("Tahun", format="%d"),
                    "Proyeksi_Konsumsi": st.column_config.NumberColumn(
                        "Proyeksi Konsumsi", format="%.2f"
                    ),
                    "Batas_Bawah_95": st.column_config.NumberColumn(
                        "Batas Bawah (95%)", format="%.2f"
                    ),
                    "Batas_Atas_95": st.column_config.NumberColumn(
                        "Batas Atas (95%)", format="%.2f"
                    ),
                },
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

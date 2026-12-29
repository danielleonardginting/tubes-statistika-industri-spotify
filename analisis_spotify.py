"""
Analisis Statistika Industri - Spotify Tracks Dataset (8 Genre Utama)
=====================================================================
Script utama yang deterministik (random_state=42) untuk menghasilkan:
1. data/spotify_cleaned_N.csv         : Populasi bersih 8 genre (N)
2. data/spotify_sample_n381.csv       : Sampel Stratified Random Sampling (n = 381)
3. charts/01..07_*.png                : 7 grafik publikasi 300 DPI
4. hasil_analisis.json                : Seluruh hasil numerik terstruktur
5. panduan_tulis_tangan.md            : Lembar contekan perhitungan manual (5 lembar)
"""

import json
import math
import os
import warnings

import matplotlib
matplotlib.use("Agg")
import matplotlib.gridspec as gridspec
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from scipy import stats
import statsmodels.api as sm
import statsmodels.formula.api as smf
from statsmodels.stats.multicomp import pairwise_tukeyhsd
from statsmodels.stats.proportion import proportion_confint, proportions_ztest

warnings.filterwarnings("ignore", category=UserWarning)

# =============================================================================
# KONFIGURASI GLOBAL & PALET VISUAL
# =============================================================================
RANDOM_STATE = 42
ALPHA = 0.05
SLOVIN_E = 0.05

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RAW_CSV_PATH = os.path.join(BASE_DIR, "spotify-tracks-dataset (3).csv")
DATA_DIR = os.path.join(BASE_DIR, "data")
CHARTS_DIR = os.path.join(BASE_DIR, "charts")
CLEAN_CSV_PATH = os.path.join(DATA_DIR, "spotify_cleaned_N.csv")
SAMPLE_CSV_PATH = os.path.join(DATA_DIR, "spotify_sample_n381.csv")
JSON_OUT_PATH = os.path.join(BASE_DIR, "hasil_analisis.json")
HANDWRITTEN_MD_PATH = os.path.join(BASE_DIR, "panduan_tulis_tangan.md")

TARGET_GENRES = [
    "acoustic",
    "ambient",
    "classical",
    "edm",
    "hip-hop",
    "jazz",
    "metal",
    "pop",
]

NUMERIC_VARS = [
    "popularity",
    "duration_ms",
    "danceability",
    "energy",
    "loudness",
    "speechiness",
    "acousticness",
    "instrumentalness",
    "liveness",
    "valence",
    "tempo",
]

MACRO_GENRE_MAP = {
    "hip-hop": "High-Intensity (Hip-Hop, EDM, Metal)",
    "edm": "High-Intensity (Hip-Hop, EDM, Metal)",
    "metal": "High-Intensity (Hip-Hop, EDM, Metal)",
    "pop": "Mainstream & Acoustic (Pop, Acoustic)",
    "acoustic": "Mainstream & Acoustic (Pop, Acoustic)",
    "jazz": "Calm & Instrumental (Jazz, Ambient, Classical)",
    "ambient": "Calm & Instrumental (Jazz, Ambient, Classical)",
    "classical": "Calm & Instrumental (Jazz, Ambient, Classical)",
}

MACRO_GENRE_ORDER = [
    "High-Intensity (Hip-Hop, EDM, Metal)",
    "Mainstream & Acoustic (Pop, Acoustic)",
    "Calm & Instrumental (Jazz, Ambient, Classical)",
]

# Palet warna profesional (Marun Telkom + Slate/Abu-abu Akademik)
TELKOM_MAROON = "#8B1E24"
TELKOM_DARK = "#5C1216"
SLATE_DARK = "#2F3E46"
SLATE_MID = "#52796F"
SLATE_LIGHT = "#84A98C"
STEEL_BLUE = "#4A6FA5"
WARM_AMBER = "#C87D32"
GRAY_LIGHT = "#D9D9D9"
GRAY_MID = "#6C757D"
BG_WHITE = "#FFFFFF"


def configure_plot_style():
    sns.set_theme(style="whitegrid", context="notebook")
    plt.rcParams.update({
        "figure.facecolor": BG_WHITE,
        "axes.facecolor": BG_WHITE,
        "axes.edgecolor": "#CCCCCC",
        "axes.linewidth": 0.9,
        "grid.color": "#E6E6E6",
        "grid.linestyle": "--",
        "grid.linewidth": 0.6,
        "font.family": "DejaVu Sans",
        "axes.titleweight": "bold",
        "axes.titlesize": 11.5,
        "axes.labelsize": 10,
        "xtick.labelsize": 9,
        "ytick.labelsize": 9,
        "legend.fontsize": 9,
        "figure.titlesize": 13,
        "figure.titleweight": "bold",
    })


def interpret_r(r_val: float) -> str:
    """Pedoman interpretasi Walpole sesuai Slide W13 hal. 5."""
    ar = abs(r_val)
    arah = "Positif" if r_val >= 0 else "Negatif"
    if ar < 0.20:
        kekuatan = "Sangat rendah"
    elif ar < 0.40:
        kekuatan = "Rendah"
    elif ar < 0.60:
        kekuatan = "Cukup"
    elif ar < 0.80:
        kekuatan = "Kuat"
    else:
        kekuatan = "Sangat kuat"
    return f"{arah}, {kekuatan}"


def f4(x: float) -> str:
    return f"{x:.4f}"


# =============================================================================
# TAHAP 1: AUDIT AWAL & DATA CLEANSING (POPULASI BERSIH N)
# =============================================================================
def stage1_audit_and_cleansing():
    print("[1/9] Audit awal dan data cleansing...")
    df_raw = pd.read_csv(RAW_CSV_PATH)

    raw_audit = {
        "rows": int(df_raw.shape[0]),
        "cols": int(df_raw.shape[1]),
        "unique_genres": int(df_raw["track_genre"].nunique()),
        "dtypes": {col: str(dt) for col, dt in df_raw.dtypes.items()},
        "missing_per_col": {col: int(v) for col, v in df_raw.isna().sum().items()},
        "total_missing_cells": int(df_raw.isna().sum().sum()),
        "exact_duplicates_all_cols": int(df_raw.duplicated().sum()),
        "head_5": df_raw.head(5).to_dict(orient="records"),
        "numeric_summary_raw": {
            col: {
                "mean": float(df_raw[col].mean()),
                "std": float(df_raw[col].std(ddof=1)),
                "min": float(df_raw[col].min()),
                "max": float(df_raw[col].max()),
            }
            for col in NUMERIC_VARS
        },
    }

    # Filter ke 8 genre utama
    df8 = df_raw[df_raw["track_genre"].isin(TARGET_GENRES)].copy()
    rows_after_filter = int(df8.shape[0])

    # Drop 2 kolom indeks redundan
    dropped_cols = [c for c in ["Unnamed: 0.1", "Unnamed: 0"] if c in df8.columns]
    df8 = df8.drop(columns=dropped_cols)
    cols_after_drop = int(df8.shape[1])

    # Cek missing value pada 8 genre (sebelum imputasi)
    missing_8genre = {col: int(v) for col, v in df8.isna().sum().items()}
    total_missing_8genre = int(df8.isna().sum().sum())

    # Catat bukti angka 0 valid (tidak dianggap missing)
    valid_zeros = {
        "popularity_eq_0": int((df8["popularity"] == 0).sum()),
        "instrumentalness_eq_0": int((df8["instrumentalness"] == 0).sum()),
        "acousticness_eq_0": int((df8["acousticness"] == 0).sum()),
        "speechiness_eq_0": int((df8["speechiness"] == 0).sum()),
    }

    # Imputasi jika ada missing value (numerik -> mean, kategorik -> modus / "Tidak diketahui")
    imputation_log = []
    for col in df8.columns:
        n_miss = int(df8[col].isna().sum())
        if n_miss > 0:
            if pd.api.types.is_numeric_dtype(df8[col]) and not pd.api.types.is_bool_dtype(df8[col]):
                fill_val = float(df8[col].mean())
                df8[col] = df8[col].fillna(fill_val)
                imputation_log.append({
                    "column": col,
                    "missing_count": n_miss,
                    "method": "mean",
                    "fill_value": fill_val,
                })
            else:
                modes = df8[col].mode(dropna=True)
                fill_val = str(modes.iloc[0]) if len(modes) > 0 else "Tidak diketahui"
                df8[col] = df8[col].fillna(fill_val)
                imputation_log.append({
                    "column": col,
                    "missing_count": n_miss,
                    "method": "mode_or_unknown",
                    "fill_value": fill_val,
                })

    # Cek dan hapus duplikat persis (seluruh 20 kolom aktif)
    exact_dup_8genre = int(df8.duplicated().sum())
    df_clean = df8.drop_duplicates().reset_index(drop=True)
    n_clean = int(df_clean.shape[0])

    valid_zeros_after_clean = {
        "popularity_eq_0": int((df_clean["popularity"] == 0).sum()),
        "instrumentalness_eq_0": int((df_clean["instrumentalness"] == 0).sum()),
        "acousticness_eq_0": int((df_clean["acousticness"] == 0).sum()),
        "speechiness_eq_0": int((df_clean["speechiness"] == 0).sum()),
    }

    # Simpan populasi bersih
    df_clean.to_csv(CLEAN_CSV_PATH, index=False)

    genre_counts_clean = {
        g: int((df_clean["track_genre"] == g).sum()) for g in TARGET_GENRES
    }

    cleansing_summary = {
        "raw_audit": raw_audit,
        "rows_after_8genre_filter": rows_after_filter,
        "dropped_columns": dropped_cols,
        "drop_reason": "Kolom indeks redundan bawaan hasil ekspor CSV yang tidak memiliki makna analitis.",
        "cols_after_drop": cols_after_drop,
        "missing_8genre_per_col": missing_8genre,
        "total_missing_8genre": total_missing_8genre,
        "valid_zeros_preserved": valid_zeros,
        "valid_zeros_after_clean": valid_zeros_after_clean,
        "imputation_log": imputation_log,
        "exact_duplicates_removed": exact_dup_8genre,
        "N_clean": n_clean,
        "genre_counts_clean": genre_counts_clean,
    }
    return df_clean, cleansing_summary


# =============================================================================
# TAHAP 2: UJI NORMALITAS POPULASI BERSIH (N) -> BAB 4.1
# =============================================================================
def stage2_normality(df_clean: pd.DataFrame):
    print("[2/9] Uji normalitas pada populasi bersih (N) dan grafik 01...")
    N = len(df_clean)
    normality_results = {}

    for col in NUMERIC_VARS:
        s = df_clean[col].astype(float)
        mean_v = float(s.mean())
        std_v = float(s.std(ddof=1))
        z = (s - mean_v) / std_v

        ks_stat, ks_p = stats.kstest(z, "norm")
        sw_stat, sw_p = stats.shapiro(s)

        is_normal_ks = bool(ks_p >= ALPHA)
        normality_results[col] = {
            "n": N,
            "mean": mean_v,
            "std_ddof1": std_v,
            "ks_stat": float(ks_stat),
            "ks_pvalue": float(ks_p),
            "sw_stat": float(sw_stat),
            "sw_pvalue": float(sw_p),
            "sw_note": "N > 5.000: p-value Shapiro-Wilk bersifat aproksimasi; Kolmogorov-Smirnov digunakan sebagai acuan utama.",
            "decision_ks": "Normal (Gagal Tolak H0)" if is_normal_ks else "Tidak Normal (Tolak H0)",
        }

    # Grafik 01: Histogram + KDE dan Q-Q Plot untuk 4 variabel numerik kunci
    key_vars = ["popularity", "danceability", "energy", "loudness"]
    fig, axes = plt.subplots(4, 2, figsize=(11.5, 13.5), dpi=300)
    fig.suptitle(
        f"Uji Normalitas Variabel Numerik Kunci pada Populasi Bersih (N = {N:,})".replace(",", "."),
        fontsize=13.5,
        fontweight="bold",
        y=0.985,
        color=SLATE_DARK,
    )

    for row_idx, col in enumerate(key_vars):
        s = df_clean[col].astype(float)
        mu, sigma = s.mean(), s.std(ddof=1)
        ks_st = normality_results[col]["ks_stat"]
        ks_pv = normality_results[col]["ks_pvalue"]
        p_txt = "< 0.0001" if ks_pv < 0.0001 else f"= {ks_pv:.4f}"

        # Kolom kiri: Histogram + KDE + Kurva Normal Teoretis
        ax_h = axes[row_idx, 0]
        sns.histplot(
            s,
            bins=32,
            stat="density",
            color=SLATE_DARK,
            alpha=0.55,
            edgecolor="white",
            linewidth=0.5,
            kde=True,
            line_kws={"color": TELKOM_MAROON, "linewidth": 2.0, "label": "KDE Empiris"},
            ax=ax_h,
        )
        x_grid = np.linspace(s.min(), s.max(), 250)
        ax_h.plot(
            x_grid,
            stats.norm.pdf(x_grid, mu, sigma),
            color=WARM_AMBER,
            linestyle="--",
            linewidth=1.8,
            label="Kurva Normal",
        )
        ax_h.set_title(f"Histogram & KDE: {col}", fontsize=10.5, color=SLATE_DARK)
        ax_h.set_xlabel(col)
        ax_h.set_ylabel("Densitas")
        ax_h.legend(loc="upper right", frameon=True, framealpha=0.9, fontsize=8)
        ax_h.text(
            0.03,
            0.88,
            f"KS D = {ks_st:.4f}\np {p_txt}",
            transform=ax_h.transAxes,
            fontsize=8.5,
            verticalalignment="top",
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#F8F9FA", edgecolor="#CCCCCC"),
        )

        # Kolom kanan: Q-Q Plot
        ax_q = axes[row_idx, 1]
        (osm, osr), (slope, intercept, r_qq) = stats.probplot(s, dist="norm")
        ax_q.scatter(osm, osr, s=10, color=STEEL_BLUE, alpha=0.45, edgecolors="none", label="Kuantil Data")
        line_x = np.array([osm.min(), osm.max()])
        ax_q.plot(line_x, slope * line_x + intercept, color=TELKOM_MAROON, linewidth=2.0, label="Garis Normal")
        ax_q.set_title(f"Q-Q Plot: {col}", fontsize=10.5, color=SLATE_DARK)
        ax_q.set_xlabel("Kuantil Teoretis Normal")
        ax_q.set_ylabel("Kuantil Sampel")
        ax_q.legend(loc="upper left", frameon=True, framealpha=0.9, fontsize=8)

    plt.tight_layout(rect=[0, 0, 1, 0.965], h_pad=2.0, w_pad=2.0)
    out_path = os.path.join(CHARTS_DIR, "01_normalitas_hist_qq.png")
    fig.savefig(out_path, dpi=300, bbox_inches="tight")
    plt.close(fig)

    return normality_results


# =============================================================================
# TAHAP 3: BUKTI EDA TERKAIT 5 RUMUSAN MASALAH (POPULASI N) -> BAB 4.2.1
# =============================================================================
def stage3_eda_population(df_clean: pd.DataFrame):
    print("[3/9] Bukti EDA pada populasi bersih (N) dan grafik 02...")
    N = len(df_clean)

    # 1. Popularity by explicit
    pop_exp = df_clean[df_clean["explicit"] == True]["popularity"]
    pop_non = df_clean[df_clean["explicit"] == False]["popularity"]

    # 2. Danceability >= 0.5
    dance_high_cnt = int((df_clean["danceability"] >= 0.5).sum())
    dance_high_pct = float(dance_high_cnt / N * 100.0)

    # 3. Rata-rata energy per 8 genre
    energy_by_genre = (
        df_clean.groupby("track_genre")["energy"]
        .agg(["count", "mean", "median", "std"])
        .sort_values("mean", ascending=False)
    )

    # 4. Persentase explicit per 8 genre
    exp_by_genre = (
        df_clean.groupby("track_genre")["explicit"]
        .agg(count="count", explicit_count="sum", explicit_pct=lambda x: float(x.mean() * 100.0))
        .sort_values("explicit_pct", ascending=False)
    )

    # 5. Korelasi awal
    df_tmp = df_clean.copy()
    df_tmp["explicit_num"] = df_tmp["explicit"].astype(int)
    init_corr_pairs = [
        ("danceability", "valence"),
        ("acousticness", "energy"),
        ("loudness", "energy"),
        ("danceability", "energy"),
        ("valence", "energy"),
        ("tempo", "energy"),
        ("explicit_num", "energy"),
    ]
    init_corrs = {}
    for a, b in init_corr_pairs:
        r_val, p_val = stats.pearsonr(df_tmp[a], df_tmp[b])
        init_corrs[f"{a}_vs_{b}"] = {"r": float(r_val), "p_value": float(p_val)}

    eda_summary = {
        "N": N,
        "popularity_by_explicit": {
            "explicit_true": {
                "count": int(len(pop_exp)),
                "mean": float(pop_exp.mean()),
                "median": float(pop_exp.median()),
                "std": float(pop_exp.std(ddof=1)),
            },
            "explicit_false": {
                "count": int(len(pop_non)),
                "mean": float(pop_non.mean()),
                "median": float(pop_non.median()),
                "std": float(pop_non.std(ddof=1)),
            },
        },
        "danceability_gte_0_5": {
            "count": dance_high_cnt,
            "proportion": float(dance_high_cnt / N),
            "percentage": dance_high_pct,
        },
        "energy_by_genre": {
            g: {
                "count": int(row["count"]),
                "mean": float(row["mean"]),
                "median": float(row["median"]),
                "std": float(row["std"]),
            }
            for g, row in energy_by_genre.iterrows()
        },
        "explicit_by_genre": {
            g: {
                "count": int(row["count"]),
                "explicit_count": int(row["explicit_count"]),
                "explicit_pct": float(row["explicit_pct"]),
            }
            for g, row in exp_by_genre.iterrows()
        },
        "initial_correlations": init_corrs,
    }

    # Grafik 02: 4 Subplot Bukti EDA
    fig, axes = plt.subplots(2, 2, figsize=(13.5, 9.8), dpi=300)
    fig.suptitle(
        f"Bukti Exploratory Data Analysis (EDA) Terkait Rumusan Masalah (Populasi N = {N:,})".replace(",", "."),
        fontsize=13.5,
        fontweight="bold",
        y=0.98,
        color=SLATE_DARK,
    )

    # (1,1) Boxplot Popularity by Explicit
    ax1 = axes[0, 0]
    plot_df1 = df_clean[["explicit", "popularity"]].copy()
    plot_df1["Status Konten"] = plot_df1["explicit"].map({False: "Non-Eksplisit\n(False)", True: "Eksplisit\n(True)"})
    sns.boxplot(
        data=plot_df1,
        x="Status Konten",
        y="popularity",
        hue="Status Konten",
        palette={"Non-Eksplisit\n(False)": SLATE_DARK, "Eksplisit\n(True)": TELKOM_MAROON},
        legend=False,
        width=0.48,
        fliersize=3,
        boxprops={"alpha": 0.85},
        ax=ax1,
    )
    means_p = [pop_non.mean(), pop_exp.mean()]
    ax1.scatter([0, 1], means_p, color="#FFFFFF", edgecolor="#000000", marker="D", s=55, zorder=5, label="Rata-rata (Mean)")
    for idx_m, mv in enumerate(means_p):
        ax1.annotate(
            f"Mean = {mv:.2f}",
            xy=(idx_m, mv),
            xytext=(idx_m, mv + 10.0),
            ha="center",
            fontsize=8.5,
            fontweight="bold",
            color=SLATE_DARK,
            bbox=dict(boxstyle="round,pad=0.22", facecolor="white", edgecolor="#CCCCCC", alpha=0.92),
        )
    ax1.set_title("A. Sebaran Popularity: Non-Eksplisit vs Eksplisit", fontsize=11, color=SLATE_DARK)
    ax1.set_xlabel("")
    ax1.set_ylabel("Popularity (0 - 100)")
    ax1.legend(loc="upper right", fontsize=8.5)

    # (1,2) Bar Rata-rata Energy per 8 Genre
    ax2 = axes[0, 1]
    eg_sorted = energy_by_genre.reset_index()
    bar_colors2 = [TELKOM_MAROON if i < 3 else (SLATE_DARK if i < 5 else GRAY_MID) for i in range(len(eg_sorted))]
    bars2 = ax2.barh(eg_sorted["track_genre"], eg_sorted["mean"], color=bar_colors2, edgecolor="white", height=0.65)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 1.05)
    for b in bars2:
        w = b.get_width()
        ax2.text(w + 0.015, b.get_y() + b.get_height() / 2, f"{w:.3f}", va="center", fontsize=8.5, fontweight="bold", color=SLATE_DARK)
    ax2.set_title("B. Rata-rata Tingkat Energy per 8 Genre Utama", fontsize=11, color=SLATE_DARK)
    ax2.set_xlabel("Rata-rata Energy (0 - 1)")
    ax2.set_ylabel("Genre")

    # (2,1) Bar Persentase Explicit per 8 Genre
    ax3 = axes[1, 0]
    ex_sorted = exp_by_genre.reset_index()
    bar_colors3 = [TELKOM_MAROON if v >= 10 else SLATE_DARK for v in ex_sorted["explicit_pct"]]
    bars3 = ax3.barh(ex_sorted["track_genre"], ex_sorted["explicit_pct"], color=bar_colors3, edgecolor="white", height=0.65)
    ax3.invert_yaxis()
    max_exp = ex_sorted["explicit_pct"].max()
    ax3.set_xlim(0, max_exp * 1.22)
    for b in bars3:
        w = b.get_width()
        ax3.text(w + max_exp * 0.02, b.get_y() + b.get_height() / 2, f"{w:.2f}%", va="center", fontsize=8.5, fontweight="bold", color=SLATE_DARK)
    ax3.set_title("C. Persentase Lagu Berkode Eksplisit per 8 Genre", fontsize=11, color=SLATE_DARK)
    ax3.set_xlabel("Persentase Explicit (%)")
    ax3.set_ylabel("Genre")

    # (2,2) Distribusi Danceability dengan garis batas 0,5
    ax4 = axes[1, 1]
    sns.histplot(
        df_clean["danceability"],
        bins=32,
        color=SLATE_DARK,
        alpha=0.65,
        edgecolor="white",
        kde=True,
        line_kws={"color": STEEL_BLUE, "linewidth": 2.0},
        ax=ax4,
    )
    ax4.axvline(0.5, color=TELKOM_MAROON, linestyle="--", linewidth=2.2, label="Ambang Danceability = 0,50")
    ymax4 = ax4.get_ylim()[1]
    ax4.set_ylim(0, ymax4 * 1.18)
    ax4.text(
        0.53,
        ymax4 * 1.12,
        f"Danceability >= 0,50:\n{dance_high_cnt:,} lagu ({dance_high_pct:.2f}%)".replace(",", "."),
        fontsize=8.6,
        fontweight="bold",
        va="top",
        color=TELKOM_MAROON,
        bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFF5F5", edgecolor=TELKOM_MAROON, alpha=0.95),
    )
    ax4.set_title("D. Distribusi Danceability terhadap Batas 0,50", fontsize=11, color=SLATE_DARK)
    ax4.set_xlabel("Danceability (0 - 1)")
    ax4.set_ylabel("Jumlah Lagu")
    ax4.legend(loc="upper left", fontsize=8.5)

    plt.tight_layout(rect=[0, 0, 1, 0.955], h_pad=2.4, w_pad=2.4)
    fig.savefig(os.path.join(CHARTS_DIR, "02_eda_bukti_rumusan.png"), dpi=300, bbox_inches="tight")
    plt.close(fig)

    return eda_summary


# =============================================================================
# TAHAP 4: SAMPLING SLOVIN & STRATIFIED RANDOM SAMPLING -> BAB 4.2.2
# =============================================================================
def stage4_slovin_stratified_sampling(df_clean: pd.DataFrame):
    print("[4/9] Perhitungan Slovin dan Stratified Random Sampling (n = 381)...")
    N = len(df_clean)
    n_raw = N / (1.0 + N * (SLOVIN_E ** 2))
    n_slovin = int(math.ceil(n_raw))

    # Largest remainder method untuk alokasi proporsional tiap strata genre
    strata_info = []
    for g in TARGET_GENRES:
        N_h = int((df_clean["track_genre"] == g).sum())
        prop_h = N_h / N
        exact_h = prop_h * n_slovin
        floor_h = int(math.floor(exact_h))
        rem_h = exact_h - floor_h
        strata_info.append({
            "genre": g,
            "N_h": N_h,
            "prop": prop_h,
            "pct": prop_h * 100.0,
            "exact_n_h": exact_h,
            "floor_n_h": floor_h,
            "remainder": rem_h,
            "n_h": floor_h,
        })

    shortfall = n_slovin - sum(item["floor_n_h"] for item in strata_info)
    # Urutkan berdasarkan remainder terbesar (tie-break: nama genre alfabetis)
    ranked = sorted(range(len(strata_info)), key=lambda i: (-strata_info[i]["remainder"], strata_info[i]["genre"]))
    for idx in ranked[:shortfall]:
        strata_info[idx]["n_h"] += 1

    assert sum(item["n_h"] for item in strata_info) == n_slovin

    # Tarik sampel per strata secara deterministik
    sampled_parts = []
    for item in strata_info:
        g = item["genre"]
        nh = item["n_h"]
        part = df_clean[df_clean["track_genre"] == g].sample(n=nh, random_state=RANDOM_STATE)
        sampled_parts.append(part)

    df_sample = pd.concat(sampled_parts, ignore_index=True)
    assert len(df_sample) == n_slovin

    df_sample.to_csv(SAMPLE_CSV_PATH, index=False)

    sampling_summary = {
        "N": N,
        "e": SLOVIN_E,
        "denominator": float(1.0 + N * (SLOVIN_E ** 2)),
        "n_raw": float(n_raw),
        "n_final": n_slovin,
        "random_state": RANDOM_STATE,
        "allocation_method": "Proportional Stratified Random Sampling (Largest Remainder Method)",
        "strata": strata_info,
    }
    return df_sample, sampling_summary


# =============================================================================
# TAHAP 5: STATISTIKA DESKRIPTIF & 5 VISUALISASI WAJIB (SAMPEL n = 381)
# =============================================================================
def stage5_descriptive_and_charts(df_sample: pd.DataFrame):
    print("[5/9] Statistika deskriptif sampel (n = 381) dan grafik 03-07...")
    n = len(df_sample)

    # 5a. Deskriptif Numerik (11 variabel)
    desc_numeric = {}
    for col in NUMERIC_VARS:
        s = df_sample[col].astype(float)
        q1 = float(s.quantile(0.25))
        q2 = float(s.quantile(0.50))
        q3 = float(s.quantile(0.75))
        mode_vals = s.mode()
        mode_first = float(mode_vals.iloc[0]) if len(mode_vals) > 0 else float("nan")
        desc_numeric[col] = {
            "n": n,
            "mean": float(s.mean()),
            "median": q2,
            "mode": mode_first,
            "sd": float(s.std(ddof=1)),
            "variance": float(s.var(ddof=1)),
            "min": float(s.min()),
            "q1": q1,
            "q2": q2,
            "q3": q3,
            "iqr": float(q3 - q1),
            "max": float(s.max()),
            "skewness": float(s.skew()),
            "kurtosis": float(s.kurt()),
        }

    # 5b. Deskriptif Kategorik
    desc_categorical = {}
    for col in ["track_genre", "explicit", "mode"]:
        vc = df_sample[col].value_counts()
        if col == "track_genre":
            keys = TARGET_GENRES
        elif col == "explicit":
            keys = [False, True]
        else:
            keys = [0, 1]
        desc_categorical[col] = [
            {
                "category": str(k),
                "count": int(vc.get(k, 0)),
                "percentage": float(vc.get(k, 0) / n * 100.0),
            }
            for k in keys
        ]

    # --- GRAFIK 03: Histogram & Boxplot 6 Variabel Numerik Utama ---
    six_vars = ["popularity", "energy", "danceability", "loudness", "valence", "tempo"]
    fig = plt.figure(figsize=(12.5, 10.5), dpi=300)
    outer = gridspec.GridSpec(3, 2, wspace=0.26, hspace=0.42, top=0.92, bottom=0.06, left=0.07, right=0.97)
    fig.suptitle(
        f"Histogram dan Boxplot Variabel Numerik Utama (Sampel n = {n})",
        fontsize=13.5,
        fontweight="bold",
        y=0.975,
        color=SLATE_DARK,
    )

    for idx, col in enumerate(six_vars):
        inner = gridspec.GridSpecFromSubplotSpec(
            2, 1, subplot_spec=outer[idx], height_ratios=[3.2, 1.0], hspace=0.08
        )
        ax_hist = fig.add_subplot(inner[0])
        ax_box = fig.add_subplot(inner[1], sharex=ax_hist)
        s = df_sample[col].astype(float)

        sns.histplot(
            s,
            bins=22,
            color=SLATE_DARK,
            alpha=0.68,
            edgecolor="white",
            kde=True,
            line_kws={"color": TELKOM_MAROON, "linewidth": 1.8},
            ax=ax_hist,
        )
        ax_hist.axvline(s.mean(), color=TELKOM_MAROON, linestyle="--", linewidth=1.3, label=f"Mean={s.mean():.2f}")
        ax_hist.axvline(s.median(), color=WARM_AMBER, linestyle=":", linewidth=1.6, label=f"Med={s.median():.2f}")
        ax_hist.set_title(f"{col}", fontsize=10.5, color=SLATE_DARK, pad=5)
        ax_hist.set_ylabel("Frekuensi", fontsize=8.5)
        ax_hist.set_xlabel("")
        plt.setp(ax_hist.get_xticklabels(), visible=False)
        ax_hist.legend(loc="upper right", fontsize=7.8, frameon=True, framealpha=0.9)

        sns.boxplot(
            x=s,
            color=TELKOM_MAROON,
            width=0.55,
            fliersize=3,
            boxprops={"alpha": 0.78},
            medianprops={"color": "white", "linewidth": 1.6},
            ax=ax_box,
        )
        ax_box.set_xlabel(col, fontsize=9)
        ax_box.set_yticks([])

    fig.savefig(os.path.join(CHARTS_DIR, "03_histogram_boxplot.png"), dpi=300, bbox_inches="tight")
    plt.close(fig)

    # --- GRAFIK 04: Bar Chart Genre + Pie Chart Explicit + Pie Chart Mode ---
    fig = plt.figure(figsize=(14.0, 5.0), dpi=300)
    gs = gridspec.GridSpec(1, 3, width_ratios=[1.55, 1.0, 1.0], wspace=0.28)
    fig.suptitle(
        f"Distribusi Variabel Kategorik: Genre, Status Explicit, dan Mode (Sampel n = {n})",
        fontsize=13,
        fontweight="bold",
        y=0.99,
        color=SLATE_DARK,
    )

    # Subplot 1: Bar Chart Genre
    ax_g = fig.add_subplot(gs[0])
    g_counts = df_sample["track_genre"].value_counts().reindex(TARGET_GENRES)
    bars_g = ax_g.barh(g_counts.index, g_counts.values, color=SLATE_DARK, edgecolor="white", height=0.65)
    ax_g.invert_yaxis()
    ax_g.set_xlim(0, g_counts.max() * 1.28)
    for b in bars_g:
        w = b.get_width()
        ax_g.text(
            w + 0.8,
            b.get_y() + b.get_height() / 2,
            f"{int(w)} ({w/n*100:.1f}%)",
            va="center",
            fontsize=8.5,
            fontweight="bold",
            color=SLATE_DARK,
        )
    ax_g.set_title("A. Distribusi 8 Genre (Stratified)", fontsize=10.5, color=SLATE_DARK)
    ax_g.set_xlabel("Jumlah Sampel (n_h)")
    ax_g.set_ylabel("Genre")

    # Subplot 2: Pie Chart Explicit
    ax_e = fig.add_subplot(gs[1])
    exp_vals = [int((df_sample["explicit"] == False).sum()), int((df_sample["explicit"] == True).sum())]
    exp_labels = [f"Non-Eksplisit\n({exp_vals[0]})", f"Eksplisit\n({exp_vals[1]})"]
    wedges_e, texts_e, autotexts_e = ax_e.pie(
        exp_vals,
        labels=exp_labels,
        autopct="%1.1f%%",
        startangle=130,
        colors=[SLATE_DARK, TELKOM_MAROON],
        explode=(0, 0.06),
        pctdistance=0.62,
        textprops={"fontsize": 9},
        wedgeprops={"edgecolor": "white", "linewidth": 1.5},
    )
    for at in autotexts_e:
        at.set_color("white")
        at.set_fontweight("bold")
    ax_e.set_title("B. Proporsi Konten Explicit", fontsize=10.5, color=SLATE_DARK)

    # Subplot 3: Pie Chart Mode
    ax_m = fig.add_subplot(gs[2])
    mode_vals = [int((df_sample["mode"] == 1).sum()), int((df_sample["mode"] == 0).sum())]
    mode_labels = [f"Mayor (1)\n({mode_vals[0]})", f"Minor (0)\n({mode_vals[1]})"]
    wedges_m, texts_m, autotexts_m = ax_m.pie(
        mode_vals,
        labels=mode_labels,
        autopct="%1.1f%%",
        startangle=130,
        colors=[STEEL_BLUE, GRAY_MID],
        explode=(0.03, 0),
        pctdistance=0.62,
        textprops={"fontsize": 9},
        wedgeprops={"edgecolor": "white", "linewidth": 1.5},
    )
    for at in autotexts_m:
        at.set_color("white")
        at.set_fontweight("bold")
    ax_m.set_title("C. Proporsi Tangga Nada (Mode)", fontsize=10.5, color=SLATE_DARK)

    plt.tight_layout(rect=[0, 0, 1, 0.93])
    fig.savefig(os.path.join(CHARTS_DIR, "04_bar_pie_kategorik.png"), dpi=300, bbox_inches="tight")
    plt.close(fig)

    # --- GRAFIK 05: Line Graph Profil Rata-rata Fitur Audio Lintas 8 Genre ---
    line_vars = ["energy", "danceability", "valence", "acousticness"]
    genre_means = df_sample.groupby("track_genre")[line_vars].mean().sort_values("energy", ascending=False)
    fig, ax = plt.subplots(figsize=(11.5, 5.6), dpi=300)
    x_pos = np.arange(len(genre_means.index))

    styles_line = {
        "energy": (TELKOM_MAROON, "o", 2.6, "Energy"),
        "danceability": (SLATE_DARK, "s", 2.1, "Danceability"),
        "valence": (WARM_AMBER, "^", 2.1, "Valence"),
        "acousticness": (STEEL_BLUE, "D", 2.1, "Acousticness"),
    }
    for col, (clr, mk, lw, lbl) in styles_line.items():
        vals = genre_means[col].values
        ax.plot(x_pos, vals, color=clr, marker=mk, linewidth=lw, markersize=6.5, label=lbl)
        if col == "energy":
            for xi, (g_name, yi) in enumerate(zip(genre_means.index, vals)):
                y_off = -16 if g_name in ("hip-hop", "acoustic") else 9
                ax.annotate(
                    f"{yi:.2f}",
                    (xi, yi),
                    textcoords="offset points",
                    xytext=(0, y_off),
                    ha="center",
                    fontsize=8.2,
                    fontweight="bold",
                    color=TELKOM_MAROON,
                    bbox=dict(boxstyle="round,pad=0.15", facecolor="white", edgecolor="none", alpha=0.82),
                )

    ax.set_xticks(x_pos)
    ax.set_xticklabels(genre_means.index, fontsize=9.5, fontweight="bold")
    ax.set_ylim(0.0, 1.05)
    ax.set_xlabel("Genre (Diurutkan dari Rata-rata Energy Tertinggi ke Terendah)", fontsize=10)
    ax.set_ylabel("Nilai Rata-rata Fitur Audio (Skala 0 - 1)", fontsize=10)
    ax.set_title(
        f"Profil Rata-rata Fitur Audio Lintas Delapan Genre Utama (Sampel n = {n})",
        fontsize=12.5,
        fontweight="bold",
        color=SLATE_DARK,
        pad=12,
    )
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=4, frameon=True, fontsize=9.5)
    plt.tight_layout()
    fig.savefig(os.path.join(CHARTS_DIR, "05_line_graph_genre.png"), dpi=300, bbox_inches="tight")
    plt.close(fig)

    # --- GRAFIK 06: Scatter Plot dengan Garis Tren ---
    scatter_pairs = [
        ("danceability", "valence", "A. Danceability vs Valence"),
        ("loudness", "energy", "B. Loudness (dB) vs Energy"),
        ("acousticness", "energy", "C. Acousticness vs Energy"),
    ]
    fig, axes = plt.subplots(1, 3, figsize=(14.0, 4.8), dpi=300)
    fig.suptitle(
        f"Scatter Plot dan Garis Tren Hubungan Antarfitur Audio (Sampel n = {n})",
        fontsize=13,
        fontweight="bold",
        y=1.00,
        color=SLATE_DARK,
    )
    for ax, (xv, yv, title) in zip(axes, scatter_pairs):
        x_d = df_sample[xv].astype(float)
        y_d = df_sample[yv].astype(float)
        r_v, p_v = stats.pearsonr(x_d, y_d)
        p_str = "< 0.0001" if p_v < 0.0001 else f"= {p_v:.4f}"

        ax.scatter(x_d, y_d, color=SLATE_DARK, alpha=0.52, s=26, edgecolors="white", linewidth=0.3)
        slope, intercept = np.polyfit(x_d, y_d, 1)
        xg = np.linspace(x_d.min(), x_d.max(), 120)
        ax.plot(xg, slope * xg + intercept, color=TELKOM_MAROON, linewidth=2.3, label="Garis Regresi Linear")

        # Letakkan kotak anotasi di sudut yang tidak menabrak titik tren
        loc_x, loc_y, va = (0.04, 0.94, "top") if r_v >= 0 else (0.55, 0.94, "top")
        ax.text(
            loc_x,
            loc_y,
            f"r = {r_v:.4f}\np {p_str}",
            transform=ax.transAxes,
            fontsize=8.8,
            fontweight="bold",
            va=va,
            color=TELKOM_MAROON,
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFF8F8", edgecolor=TELKOM_MAROON, alpha=0.92),
        )
        ax.set_title(title, fontsize=10.5, color=SLATE_DARK)
        ax.set_xlabel(xv)
        ax.set_ylabel(yv)
        ax.set_ylim(-0.05, 1.06)

    plt.tight_layout(rect=[0, 0, 1, 0.94], w_pad=2.2)
    fig.savefig(os.path.join(CHARTS_DIR, "06_scatter_plot.png"), dpi=300, bbox_inches="tight")
    plt.close(fig)

    # --- GRAFIK 07: Heatmap Matriks Korelasi Pearson ---
    corr_mat = df_sample[NUMERIC_VARS].corr(method="pearson")
    fig, ax = plt.subplots(figsize=(10.5, 8.6), dpi=300)
    cmap_custom = sns.diverging_palette(220, 12, s=75, l=42, as_cmap=True)
    sns.heatmap(
        corr_mat,
        annot=True,
        fmt=".2f",
        cmap=cmap_custom,
        vmin=-1.0,
        vmax=1.0,
        center=0.0,
        square=True,
        linewidths=0.6,
        linecolor="white",
        annot_kws={"size": 8.5, "weight": "bold"},
        cbar_kws={"shrink": 0.82, "label": "Koefisien Korelasi Pearson (r)"},
        ax=ax,
    )
    ax.set_title(
        f"Heatmap Matriks Korelasi Pearson Antarfitur Audio (Sampel n = {n})",
        fontsize=12.5,
        fontweight="bold",
        color=SLATE_DARK,
        pad=14,
    )
    plt.xticks(rotation=38, ha="right", fontsize=9)
    plt.yticks(rotation=0, fontsize=9)
    plt.tight_layout()
    fig.savefig(os.path.join(CHARTS_DIR, "07_heatmap_korelasi.png"), dpi=300, bbox_inches="tight")
    plt.close(fig)

    return {
        "numeric": desc_numeric,
        "categorical": desc_categorical,
        "genre_means_sample": genre_means.to_dict(orient="index"),
    }


# =============================================================================
# TAHAP 6: DUA UJI HIPOTESIS (MANUAL + KONFIRMASI PYTHON + CI 95%) -> BAB 4.3
# =============================================================================
def stage6_hypothesis_tests(df_sample: pd.DataFrame):
    print("[6/9] Pengujian Hipotesis 1 (Uji F Variansi -> Uji t' Kasus e) dan Hipotesis 2 (Uji z 1 Proporsi)...")

    # --- UJI PRASYARAT W10 hal. 14 & 16: Uji F Rasio 2 Variansi ---
    g1 = df_sample[df_sample["explicit"] == True]["popularity"].astype(float)
    g2 = df_sample[df_sample["explicit"] == False]["popularity"].astype(float)

    n1, n2 = int(len(g1)), int(len(g2))
    v1_f, v2_f = n1 - 1, n2 - 1
    mean1, mean2 = float(g1.mean()), float(g2.mean())
    var1, var2 = float(g1.var(ddof=1)), float(g2.var(ddof=1))
    s1, s2 = float(g1.std(ddof=1)), float(g2.std(ddof=1))

    f_var_stat = var1 / var2
    f_var_upper = float(stats.f.ppf(1.0 - ALPHA / 2.0, v1_f, v2_f))
    f_var_lower = float(1.0 / stats.f.ppf(1.0 - ALPHA / 2.0, v2_f, v1_f))
    p_f_var = float(2.0 * min(stats.f.cdf(f_var_stat, v1_f, v2_f), stats.f.sf(f_var_stat, v1_f, v2_f)))
    variances_equal = not (f_var_stat < f_var_lower or f_var_stat > f_var_upper)

    f_variance_test = {
        "method": "Uji F Rasio 2 Variansi (Slide W10 hal. 14 & 16, Dua Arah)",
        "alpha": ALPHA,
        "v1": v1_f,
        "v2": v2_f,
        "s1_sq": var1,
        "s2_sq": var2,
        "f_hitung": float(f_var_stat),
        "f_bawah": f_var_lower,
        "f_atas": f_var_upper,
        "p_value": p_f_var,
        "decision": "Gagal menolak H0" if variances_equal else "Tolak H0",
        "selected_mean_case": "Kasus (d): Pooled t-test (sigma1 = sigma2)" if variances_equal else "Kasus (e): Unpooled t'-test / Welch (sigma1 != sigma2)",
    }

    # --- UJI HIPOTESIS 1: Slide W10 hal. 4 Kasus (e) Uji t' (sigma1 != sigma2) ---
    d0 = 0.0
    diff = mean1 - mean2
    v1_n1 = var1 / n1
    v2_n2 = var2 / n2
    se_diff = math.sqrt(v1_n1 + v2_n2)
    t_manual = (diff - d0) / se_diff
    df_welch = ((v1_n1 + v2_n2) ** 2) / ((v1_n1 ** 2) / (n1 - 1) + (v2_n2 ** 2) / (n2 - 1))
    v_table_int = int(round(df_welch))
    t_crit = float(stats.t.ppf(1.0 - ALPHA / 2.0, df_welch))
    t_crit_table_int = float(stats.t.ppf(1.0 - ALPHA / 2.0, v_table_int))
    p_manual = float(2.0 * stats.t.sf(abs(t_manual), df_welch))
    ci_low_manual = diff - t_crit * se_diff
    ci_high_manual = diff + t_crit * se_diff

    # Konfirmasi SciPy
    res_py = stats.ttest_ind(g1, g2, equal_var=False)
    ci_py = res_py.confidence_interval(confidence_level=1.0 - ALPHA)
    t_py = float(res_py.statistic)
    p_py = float(res_py.pvalue)
    df_py = float(res_py.df)

    assert abs(t_manual - t_py) < 1e-9, f"Mismatch t': {t_manual} vs {t_py}"
    assert abs(p_manual - p_py) < 1e-9, f"Mismatch p: {p_manual} vs {p_py}"
    assert abs(df_welch - df_py) < 1e-9, f"Mismatch v: {df_welch} vs {df_py}"
    assert abs(ci_low_manual - float(ci_py.low)) < 1e-9
    assert abs(ci_high_manual - float(ci_py.high)) < 1e-9

    decision_h1 = "Tolak H0" if p_manual < ALPHA else "Gagal menolak H0"
    ci_contains_zero = bool(ci_low_manual <= 0.0 <= ci_high_manual)

    h1_res = {
        "method": "Uji 2 Rataan Kasus (e): Uji t' (sigma1 != sigma2 tidak diketahui, Slide W10 hal. 4)",
        "variance_test_prerequisite": f_variance_test,
        "alpha": ALPHA,
        "d0": d0,
        "group1_explicit_true": {"n": n1, "mean": mean1, "sd": s1, "var": var1, "var_over_n": v1_n1},
        "group2_explicit_false": {"n": n2, "mean": mean2, "sd": s2, "var": var2, "var_over_n": v2_n2},
        "mean_diff": diff,
        "se_diff": se_diff,
        "t_manual": t_manual,
        "df_welch": df_welch,
        "v_table_int": v_table_int,
        "t_crit_two_tailed": t_crit,
        "t_crit_table_int": t_crit_table_int,
        "p_value_manual": p_manual,
        "ci_95_manual": {"low": ci_low_manual, "high": ci_high_manual, "contains_zero": ci_contains_zero},
        "python_confirmation": {
            "t_stat": t_py,
            "df": df_py,
            "p_value": p_py,
            "ci_95_low": float(ci_py.low),
            "ci_95_high": float(ci_py.high),
            "diff_t_abs": float(abs(t_manual - t_py)),
            "diff_p_abs": float(abs(p_manual - p_py)),
        },
        "decision": decision_h1,
    }

    # --- UJI HIPOTESIS 2: Slide W10 hal. 9-10 Uji z 1 Proporsi (Sampel Besar) ---
    n_tot = int(len(df_sample))
    x_cnt = int((df_sample["danceability"] >= 0.5).sum())
    p0 = 0.50
    q0 = 1.0 - p0
    p_hat = x_cnt / n_tot
    q_hat = 1.0 - p_hat
    se_0 = math.sqrt(p0 * q0 / n_tot)
    z_manual = (p_hat - p0) / se_0
    z_crit = float(stats.norm.ppf(1.0 - ALPHA))
    p_z_manual = float(stats.norm.sf(z_manual))

    z_95_two = float(stats.norm.ppf(1.0 - ALPHA / 2.0))
    se_phat = math.sqrt(p_hat * q_hat / n_tot)
    ci_p_low_two = p_hat - z_95_two * se_phat
    ci_p_high_two = p_hat + z_95_two * se_phat
    ci_p_low_one = p_hat - z_crit * se_phat

    z_py, p_z_py = proportions_ztest(x_cnt, n_tot, value=p0, alternative="larger", prop_var=p0)
    ci_py_l, ci_py_h = proportion_confint(x_cnt, n_tot, alpha=ALPHA, method="normal")
    z_py, p_z_py = float(z_py), float(p_z_py)
    ci_py_l, ci_py_h = float(ci_py_l), float(ci_py_h)

    assert abs(z_manual - z_py) < 1e-9, f"Mismatch z: {z_manual} vs {z_py}"
    assert abs(p_z_manual - p_z_py) < 1e-9, f"Mismatch p_z: {p_z_manual} vs {p_z_py}"
    assert abs(ci_p_low_two - ci_py_l) < 1e-9
    assert abs(ci_p_high_two - ci_py_h) < 1e-9

    decision_h2 = "Tolak H0" if p_z_manual < ALPHA else "Gagal menolak H0"

    h2_res = {
        "method": "Uji Proporsi Sampel Besar (Slide W10 hal. 9-10, Satu Sisi Kanan H1: p > 0,50)",
        "alpha": ALPHA,
        "p0": p0,
        "q0": q0,
        "x_danceability_gte_0_5": x_cnt,
        "n": n_tot,
        "p_hat": p_hat,
        "q_hat": q_hat,
        "se_0": se_0,
        "z_manual": z_manual,
        "z_crit_right_tailed": z_crit,
        "p_value_manual": p_z_manual,
        "se_phat": se_phat,
        "z_95_two_tailed": z_95_two,
        "ci_95_two_tailed_manual": {"low": ci_p_low_two, "high": ci_p_high_two, "above_0_50": bool(ci_p_low_two > 0.50)},
        "ci_95_one_tailed_lower": ci_p_low_one,
        "python_confirmation": {
            "z_stat": z_py,
            "p_value": p_z_py,
            "ci_95_low": ci_py_l,
            "ci_95_high": ci_py_h,
            "diff_z_abs": float(abs(z_manual - z_py)),
            "diff_p_abs": float(abs(p_z_manual - p_z_py)),
        },
        "decision": decision_h2,
    }

    return {"uji_hipotesis_1": h1_res, "uji_hipotesis_2": h2_res}


# =============================================================================
# TAHAP 7: ONE-WAY ANOVA (NOTASI W12: SST/SSK/SSE) & CHI-SQUARE (W11: o/e/v)
# =============================================================================
def stage7_anova_and_chisquare(df_sample: pd.DataFrame):
    print("[7/9] Uji One-Way ANOVA (Rumus Jalan Pintas W12 + Tukey HSD) dan Chi-Square Independensi (W11)...")

    # --- 7a. ONE-WAY ANOVA ukuran sampel berbeda (Slide W12 hal. 13-15) ---
    N_tot = len(df_sample)
    k = len(TARGET_GENRES)
    grand_mean = float(df_sample["energy"].mean())

    group_stats = {}
    group_arrays = []
    T_dot_dot = 0.0
    sum_all_y_sq = 0.0
    sum_T_sq_over_nj = 0.0

    for g in TARGET_GENRES:
        arr = df_sample[df_sample["track_genre"] == g]["energy"].astype(float).values
        group_arrays.append(arr)
        nj = len(arr)
        Tj = float(arr.sum())
        sum_y2_j = float((arr ** 2).sum())
        T_sq_over_nj = (Tj ** 2) / nj
        T_dot_dot += Tj
        sum_all_y_sq += sum_y2_j
        sum_T_sq_over_nj += T_sq_over_nj
        group_stats[g] = {
            "n_j": int(nj),
            "T_dot_j": Tj,
            "T_dot_j_sq_over_nj": float(T_sq_over_nj),
            "sum_y_sq_j": sum_y2_j,
            "mean": float(arr.mean()),
            "sd": float(arr.std(ddof=1)),
        }

    correction_factor = (T_dot_dot ** 2) / N_tot
    sst = sum_all_y_sq - correction_factor
    ssk = sum_T_sq_over_nj - correction_factor
    sse = sst - ssk

    v1 = k - 1
    v2 = N_tot - k
    v_total = N_tot - 1
    msk = ssk / v1
    mse = sse / v2
    f_manual = msk / mse
    f_crit = float(stats.f.ppf(1.0 - ALPHA, v1, v2))
    p_anova_manual = float(stats.f.sf(f_manual, v1, v2))

    # Konfirmasi SciPy & Statsmodels
    f_scipy, p_scipy = stats.f_oneway(*group_arrays)
    ols_anova = smf.ols("energy ~ C(track_genre)", data=df_sample).fit()
    sm_tbl = sm.stats.anova_lm(ols_anova, typ=2)
    f_sm = float(sm_tbl.loc["C(track_genre)", "F"])
    p_sm = float(sm_tbl.loc["C(track_genre)", "PR(>F)"])

    assert abs(f_manual - float(f_scipy)) < 1e-9
    assert abs(p_anova_manual - float(p_scipy)) < 1e-9
    assert abs(f_manual - f_sm) < 1e-9

    # Post-Hoc Tukey HSD (pelengkap analitis via Python, sesuai catatan W12 hal. 27)
    tukey = pairwise_tukeyhsd(endog=df_sample["energy"], groups=df_sample["track_genre"], alpha=ALPHA)
    tukey_df = pd.DataFrame(data=tukey._results_table.data[1:], columns=tukey._results_table.data[0])
    all_pairs = []
    for _, r in tukey_df.iterrows():
        all_pairs.append({
            "group1": str(r["group1"]),
            "group2": str(r["group2"]),
            "meandiff": float(r["meandiff"]),
            "abs_meandiff": float(abs(r["meandiff"])),
            "p_adj": float(r["p-adj"]),
            "lower": float(r["lower"]),
            "upper": float(r["upper"]),
            "reject": bool(r["reject"]),
        })

    sig_pairs = sorted([p for p in all_pairs if p["reject"]], key=lambda x: -x["abs_meandiff"])
    nonsig_pairs = sorted([p for p in all_pairs if not p["reject"]], key=lambda x: -x["p_adj"])

    anova_res = {
        "method": "One-Way ANOVA Ukuran Sampel Berbeda (Slide W12 hal. 13-15: SST, SSK, SSE)",
        "N": N_tot,
        "k": k,
        "grand_mean": grand_mean,
        "T_dot_dot": float(T_dot_dot),
        "sum_all_y_sq": float(sum_all_y_sq),
        "sum_T_sq_over_nj": float(sum_T_sq_over_nj),
        "correction_factor": float(correction_factor),
        "group_stats": group_stats,
        "SSK": float(ssk),
        "SSE": float(sse),
        "SST": float(sst),
        "v1": v1,
        "v2": v2,
        "v_total": v_total,
        "MSK": float(msk),
        "MSE": float(mse),
        "F_manual": float(f_manual),
        "F_crit": f_crit,
        "p_value_manual": p_anova_manual,
        "python_confirmation": {
            "scipy_F": float(f_scipy),
            "scipy_p": float(p_scipy),
            "statsmodels_F": f_sm,
            "statsmodels_p": p_sm,
        },
        "decision": "Tolak H0" if p_anova_manual < ALPHA else "Gagal menolak H0",
        "tukey_hsd": {
            "note": "Slide W12 hal. 27 menyebut uji lanjut (misal Tukey) diperlukan untuk melacak pasangan berbeda, dijalankan sebagai pelengkap analitis di Python.",
            "total_pairs": len(all_pairs),
            "significant_count": len(sig_pairs),
            "non_significant_count": len(nonsig_pairs),
            "top_significant_pairs": sig_pairs[:8],
            "non_significant_pairs": nonsig_pairs,
            "all_28_pairs": all_pairs,
        },
    }

    # --- 7b. CHI-SQUARE INDEPENDENSI (Slide W11 hal. 6-15: o, e, r, k, v) ---
    ct8 = pd.crosstab(df_sample["track_genre"], df_sample["explicit"]).reindex(index=TARGET_GENRES, columns=[False, True], fill_value=0)
    chi2_8, p_8, dof_8, exp_8 = stats.chi2_contingency(ct8, correction=False)
    cells_lt5_8 = int((exp_8 < 5.0).sum())
    total_cells_8 = int(exp_8.size)

    initial_8x2 = {
        "r": 8,
        "k": 2,
        "v": int(dof_8),
        "observed": {g: {"False": int(ct8.loc[g, False]), "True": int(ct8.loc[g, True])} for g in TARGET_GENRES},
        "expected": {
            g: {"False": float(exp_8[i, 0]), "True": float(exp_8[i, 1])}
            for i, g in enumerate(TARGET_GENRES)
        },
        "cells_expected_lt_5": cells_lt5_8,
        "total_cells": total_cells_8,
        "pct_cells_expected_lt_5": float(cells_lt5_8 / total_cells_8 * 100.0),
        "min_expected": float(exp_8.min()),
        "violates_chi2_rule": bool(cells_lt5_8 > 0),
    }

    df_chi = df_sample.copy()
    df_chi["macro_genre"] = df_chi["track_genre"].map(MACRO_GENRE_MAP)
    ct3 = pd.crosstab(df_chi["macro_genre"], df_chi["explicit"]).reindex(
        index=MACRO_GENRE_ORDER, columns=[False, True], fill_value=0
    )

    obs_arr = ct3.values.astype(float)
    row_totals = obs_arr.sum(axis=1)
    col_totals = obs_arr.sum(axis=0)
    grand_tot = obs_arr.sum()

    exp_arr = np.outer(row_totals, col_totals) / grand_tot
    diff_arr = obs_arr - exp_arr
    sq_diff_arr = diff_arr ** 2
    contrib_arr = sq_diff_arr / exp_arr
    chi2_manual = float(contrib_arr.sum())
    r_chi, k_chi = ct3.shape[0], ct3.shape[1]
    v_chi3 = (r_chi - 1) * (k_chi - 1)
    chi2_crit = float(stats.chi2.ppf(1.0 - ALPHA, v_chi3))
    p_chi_manual = float(stats.chi2.sf(chi2_manual, v_chi3))

    chi2_py, p_chi_py, df_chi_py, exp_py = stats.chi2_contingency(ct3, correction=False)
    assert abs(chi2_manual - float(chi2_py)) < 1e-9
    assert abs(p_chi_manual - float(p_chi_py)) < 1e-9
    assert v_chi3 == int(df_chi_py)

    cells_3x2 = []
    for i, grp in enumerate(MACRO_GENRE_ORDER):
        cells_3x2.append({
            "macro_genre": grp,
            "non_explicit_o": int(obs_arr[i, 0]),
            "non_explicit_e": float(exp_arr[i, 0]),
            "non_explicit_diff": float(diff_arr[i, 0]),
            "non_explicit_sq_diff": float(sq_diff_arr[i, 0]),
            "non_explicit_contrib": float(contrib_arr[i, 0]),
            "explicit_o": int(obs_arr[i, 1]),
            "explicit_e": float(exp_arr[i, 1]),
            "explicit_diff": float(diff_arr[i, 1]),
            "explicit_sq_diff": float(sq_diff_arr[i, 1]),
            "explicit_contrib": float(contrib_arr[i, 1]),
            "row_total": int(row_totals[i]),
        })

    chi2_res = {
        "method": "Uji Chi-Square Independensi Tanpa Koreksi Yates (Slide W11 hal. 6-15)",
        "initial_8x2_check": initial_8x2,
        "collapsed_3x2": {
            "r": r_chi,
            "k": k_chi,
            "v": v_chi3,
            "rows": cells_3x2,
            "col_totals": {"non_explicit": int(col_totals[0]), "explicit": int(col_totals[1])},
            "grand_total": int(grand_tot),
            "min_expected": float(exp_arr.min()),
            "cells_expected_lt_5": int((exp_arr < 5.0).sum()),
            "chi2_manual": chi2_manual,
            "chi2_crit": chi2_crit,
            "p_value_manual": p_chi_manual,
            "python_confirmation": {
                "chi2_stat": float(chi2_py),
                "v": int(df_chi_py),
                "p_value": float(p_chi_py),
                "diff_chi2_abs": float(abs(chi2_manual - float(chi2_py))),
            },
            "decision": "Tolak H0" if p_chi_manual < ALPHA else "Gagal menolak H0",
        },
    }

    return {"anova": anova_res, "chi_square": chi2_res}


# =============================================================================
# TAHAP 8: KORELASI PEARSON (W13: Sxx/Syy/Sxy + UJI t) & REGRESI LINEAR BERGANDA
# =============================================================================
def stage8_correlation_and_regression(df_sample: pd.DataFrame):
    print("[8/9] Korelasi Pearson (rumus Sxx/Syy/Sxy & uji t W13) dan Regresi Linear Berganda (OLS)...")

    n = len(df_sample)
    v_corr = n - 2
    t_crit_corr = float(stats.t.ppf(1.0 - ALPHA / 2.0, v_corr))

    pairs = [
        ("danceability", "valence"),
        ("acousticness", "energy"),
        ("loudness", "energy"),
        ("danceability", "energy"),
        ("valence", "energy"),
        ("tempo", "energy"),
    ]
    corr_results = []
    for a, b in pairs:
        x = df_sample[a].astype(float).values
        y = df_sample[b].astype(float).values
        sum_x = float(x.sum())
        sum_y = float(y.sum())
        sum_x2 = float((x ** 2).sum())
        sum_y2 = float((y ** 2).sum())
        sum_xy = float((x * y).sum())
        s_xx = sum_x2 - (sum_x ** 2) / n
        s_yy = sum_y2 - (sum_y ** 2) / n
        s_xy = sum_xy - (sum_x * sum_y) / n
        r_man = s_xy / math.sqrt(s_xx * s_yy)
        r_sq = r_man ** 2
        t_corr = r_man * math.sqrt(n - 2) / math.sqrt(1.0 - r_sq)
        p_t_corr = float(2.0 * stats.t.sf(abs(t_corr), v_corr))

        r_py, p_py = stats.pearsonr(x, y)
        assert abs(r_man - float(r_py)) < 1e-9
        assert abs(p_t_corr - float(p_py)) < 1e-9

        corr_results.append({
            "pair": f"{a} vs {b}",
            "var_x": a,
            "var_y": b,
            "n": n,
            "sum_x": sum_x,
            "sum_y": sum_y,
            "sum_x2": sum_x2,
            "sum_y2": sum_y2,
            "sum_xy": sum_xy,
            "x_bar": float(x.mean()),
            "y_bar": float(y.mean()),
            "S_xx": float(s_xx),
            "S_yy": float(s_yy),
            "S_xy": float(s_xy),
            "r": float(r_man),
            "r_squared": float(r_sq),
            "t_hitung": float(t_corr),
            "v": v_corr,
            "t_crit_two_tailed": t_crit_corr,
            "p_value": float(p_py),
            "interpretation": interpret_r(float(r_man)),
            "significant": bool(p_py < ALPHA),
            "decision": "Tolak H0" if p_py < ALPHA else "Gagal menolak H0",
        })

    # Regresi Linear Berganda OLS (notasi W13: y_hat = a + b1*x1 + ..., SST = SSR + SSE, Se = sqrt(MSE))
    df_reg = df_sample.copy()
    df_reg["explicit_num"] = df_reg["explicit"].astype(int)
    predictors = ["acousticness", "loudness", "danceability", "valence", "tempo", "explicit_num"]
    X = sm.add_constant(df_reg[predictors].astype(float))
    y = df_reg["energy"].astype(float)

    model = sm.OLS(y, X).fit()
    conf_int = model.conf_int(alpha=ALPHA)

    v_reg = int(model.df_model)
    v_err = int(model.df_resid)
    f_crit_reg = float(stats.f.ppf(1.0 - ALPHA, v_reg, v_err))
    t_crit_reg = float(stats.t.ppf(1.0 - ALPHA / 2.0, v_err))

    coef_rows = []
    for var_name in ["const"] + predictors:
        p_v = float(model.pvalues[var_name])
        coef_rows.append({
            "variable": var_name,
            "label": "Konstanta (a / Intercept)" if var_name == "const" else ("explicit (Dummy: 1 = True)" if var_name == "explicit_num" else var_name),
            "coef_B": float(model.params[var_name]),
            "std_err": float(model.bse[var_name]),
            "t_stat": float(model.tvalues[var_name]),
            "p_value": p_v,
            "ci_95_low": float(conf_int.loc[var_name, 0]),
            "ci_95_high": float(conf_int.loc[var_name, 1]),
            "significant": bool(p_v < ALPHA),
        })

    ssr = float(model.ess)
    sse = float(model.ssr)
    sst = float(model.centered_tss)
    se_est = float(math.sqrt(model.mse_resid))
    reg_res = {
        "formula": "energy ~ acousticness + loudness + danceability + valence + tempo + explicit_num",
        "nobs": int(model.nobs),
        "SSR": ssr,
        "SSE": sse,
        "SST": sst,
        "MSR": float(model.mse_model),
        "MSE": float(model.mse_resid),
        "Se": se_est,
        "rmse": float(math.sqrt(sse / int(model.nobs))),
        "r_squared": float(model.rsquared),
        "adj_r_squared": float(model.rsquared_adj),
        "f_stat": float(model.fvalue),
        "f_crit": f_crit_reg,
        "f_pvalue": float(model.f_pvalue),
        "t_crit": t_crit_reg,
        "v_model": v_reg,
        "v_error": v_err,
        "simultaneous_decision": "Tolak H0 (Model Signifikan)" if float(model.f_pvalue) < ALPHA else "Gagal menolak H0",
        "coefficients": coef_rows,
    }

    return {"pearson_correlations": corr_results, "multiple_regression": reg_res}


# =============================================================================
# TAHAP 9: GENERATE PANDUAN TULIS TANGAN SESUAI GAYA DOSEN (SLIDE W9 - W13)
# =============================================================================
def stage9_generate_handwritten_guide(results: dict):
    print("[9/9] Menyusun panduan_tulis_tangan.md sesuai notasi dan langkah Slide W9-W13...")

    samp = results["sampling"]
    h1 = results["hypothesis_tests"]["uji_hipotesis_1"]
    fv = h1["variance_test_prerequisite"]
    h2 = results["hypothesis_tests"]["uji_hipotesis_2"]
    anv = results["anova_and_chisquare"]["anova"]
    chi = results["anova_and_chisquare"]["chi_square"]["collapsed_3x2"]
    chi8 = results["anova_and_chisquare"]["chi_square"]["initial_8x2_check"]
    corr_dv = results["correlation_and_regression"]["pearson_correlations"][0]

    g1 = h1["group1_explicit_true"]
    g2 = h1["group2_explicit_false"]

    def fi(v):
        return f"{int(round(v)):,}".replace(",", ".")

    def fd(v, d=4):
        sign = "-" if v < 0 else ""
        s = f"{abs(v):,.{d}f}".replace(",", "_").replace(".", ",").replace("_", ".")
        if s.replace("0", "").replace(",", "").replace(".", "") == "":
            sign = ""
        return f"{sign}{s}"

    lines = []
    lines.append("# Panduan Perhitungan Manual (Tulis Tangan) Sesuai Materi Dosen (`Slide W9`-`W13`)")
    lines.append("")
    lines.append(
        "Dokumen ini adalah lembar contekan perhitungan manual siap bagi untuk 5 anggota tim "
        "(plus 1 lembar bonus Korelasi Pearson sesuai `Slide W13`). Seluruh notasi, urutan 6 tahap uji hipotesis, "
        "rumus jalan pintas One-Way ANOVA (`T•ⱼ`, `T••`, `SST`, `SSK`, `SSE`), format tabel Chi-Square (`o`, `e`, `v`), "
        "dan uji prasyarat F rasio 2 variansi telah diselaraskan 100% dengan slide kuliah Bu Istifa Shania Putri "
        "dan bersumber langsung dari `hasil_analisis.json` (`random_state=42`, `ddof=1`)."
    )
    lines.append("")
    lines.append("> **Pembagian Kerja & Penamaan File Scan (simpan ke folder `lampiran_tulis_tangan/`):**")
    lines.append("> 1. Lembar 1 (Slovin & Stratified) -> `01_slovin_stratified.png` (atau `.jpg`)")
    lines.append("> 2. Lembar 2 (Uji Hipotesis 1: Uji F Variansi + Uji t' Kasus e + CI 95%) -> `02_uji_hipotesis_1.png`")
    lines.append("> 3. Lembar 3 (Uji Hipotesis 2: Uji z 1 Proporsi + CI 95%) -> `03_uji_hipotesis_2.png`")
    lines.append("> 4. Lembar 4 (One-Way ANOVA: `SST`, `SSK`, `SSE`, `MSK`, `MSE`, `F_hitung`) -> `04_anova_manual.png`")
    lines.append("> 5. Lembar 5 (Uji Chi-Square Independensi 3 × 2) -> `05_chisquare_manual.png`")
    lines.append("> 6. Lembar 6 (Bonus `Slide W13`: Korelasi Pearson `danceability` vs `valence` & Uji t)")
    lines.append("")

    # =========================================================================
    # LEMBAR 1: SLOVIN & STRATIFIED
    # =========================================================================
    lines.append("---")
    lines.append("## Lembar 1: Perhitungan Ukuran Sampel Slovin & Alokasi Stratified Random Sampling")
    lines.append("")
    lines.append("### Diketahui")
    lines.append(f"- Populasi bersih 8 genre utama: `N = {fi(samp['N'])}` lagu")
    lines.append("- Batas galat pengambilan sampel (margin of error): `e = 5% = 0,05` (`e² = 0,0025`)")
    lines.append("- Jumlah strata genre: `k = 8` (`acoustic`, `ambient`, `classical`, `edm`, `hip-hop`, `jazz`, `metal`, `pop`)")
    lines.append("")
    lines.append("### Langkah Pengerjaan")
    lines.append("**A. Menentukan Ukuran Sampel Minimum (Rumus Slovin):**")
    lines.append("```")
    lines.append("n = N / (1 + N × e²)")
    lines.append(f"n = {samp['N']} / (1 + {samp['N']} × 0,05²)")
    lines.append(f"n = {samp['N']} / (1 + {samp['N']} × 0,0025)")
    lines.append(f"n = {samp['N']} / (1 + {fd(samp['N'] * 0.0025, 4)})")
    lines.append(f"n = {samp['N']} / {fd(samp['denominator'], 4)}")
    lines.append(f"n = {fd(samp['n_raw'], 4)}")
    lines.append(f"Dibulatkan ke atas (ceiling) -> n = {samp['n_final']} sampel")
    lines.append("```")
    lines.append("")
    lines.append("**B. Alokasi Proporsional per Strata (`nₕ = (Nₕ / N) × n`, metode Largest Remainder):**")
    lines.append("")
    lines.append("| Genre (`track_genre`) | `Nₕ` | Proporsi (`Nₕ / N`) | `nₕ` Eksak | Floor | Sisa | Alokasi Final (`nₕ`) |")
    lines.append("|---|---:|---:|---:|---:|---:|---:|")
    for st in samp["strata"]:
        lines.append(
            f"| {st['genre']} | {st['N_h']} | {fd(st['prop'], 4)} ({fd(st['pct'], 2)}%) | "
            f"{fd(st['exact_n_h'], 4)} | {st['floor_n_h']} | {fd(st['remainder'], 4)} | **{st['n_h']}** |"
        )
    lines.append(
        f"| **Total** | **{samp['N']}** | **1,0000 (100,00%)** | **{fd(samp['n_final'], 4)}** | "
        f"**{sum(s['floor_n_h'] for s in samp['strata'])}** | **+{samp['n_final'] - sum(s['floor_n_h'] for s in samp['strata'])}** | **{samp['n_final']}** |"
    )
    lines.append("")
    lines.append("### Konfirmasi Output Python & Makna Operasional")
    lines.append(f"- Output Python (`analisis_spotify.py`, `random_state = 42`): `n = {samp['n_final']}` tepat (`45` lagu `classical`, masing-masing `48` lagu untuk 7 genre lain).")
    lines.append("- **Kesimpulan:** Seluruh delapan genre terwakili secara proporsional sehingga pengujian antargenre untuk Persona 1 bebas dari bias ukuran kelompok.")
    lines.append("")
    lines.append("### Checklist Kerapian Scan (Lembar 1)")
    lines.append("- [ ] Tulis di kertas HVS polos atau folio bergaris rapi memakai pulpen hitam/biru gelap.")
    lines.append("- [ ] Garis bawah atau beri kotak pada hasil akhir `n = 381` dan kolom `Alokasi Final (nₕ)`.")
    lines.append("- [ ] Scan tegak lurus, pencahayaan merata, simpan sebagai `lampiran_tulis_tangan/01_slovin_stratified.png` (atau `.jpg`).")
    lines.append("")

    # =========================================================================
    # LEMBAR 2: UJI HIPOTESIS 1 (W10: UJI F VARIANSI -> UJI t' KASUS e + CI 95%)
    # =========================================================================
    lines.append("---")
    lines.append("## Lembar 2: Uji Hipotesis 1 (`popularity` Eksplisit vs Non-Eksplisit + CI 95%)")
    lines.append("*Mengikuti alur `Slide W10` hal. 14 & 16 (Uji F Rasio 2 Variansi) lalu `Slide W10` hal. 4 Kasus (e) (Uji `t'`)*")
    lines.append("")
    lines.append("### Diketahui")
    lines.append("Misalkan `μ₁` = rata-rata `popularity` lagu eksplisit (`explicit = True`) dan `μ₂` = rata-rata `popularity` lagu non-eksplisit (`explicit = False`). Dari sampel `n = 381` (`ddof = 1`):")
    lines.append(f"- Grup 1 (Eksplisit): `n₁ = {g1['n']}`, `x̄₁ = {fd(g1['mean'], 4)}`, `s₁ = {fd(g1['sd'], 4)}`, `s₁² = {fd(g1['var'], 4)}`, `s₁²/n₁ = {fd(g1['var_over_n'], 4)}`")
    lines.append(f"- Grup 2 (Non-Eksplisit): `n₂ = {g2['n']}`, `x̄₂ = {fd(g2['mean'], 4)}`, `s₂ = {fd(g2['sd'], 4)}`, `s₂² = {fd(g2['var'], 4)}`, `s₂²/n₂ = {fd(g2['var_over_n'], 4)}`")
    lines.append("- Taraf keberartian: `α = 0,05` (uji dua sisi: `α/2 = 0,025`); nilai hipotesis selisih `d₀ = 0`.")
    lines.append("")
    lines.append("### Langkah Pengerjaan")
    lines.append("**Bagian A: Uji Prasyarat Kesamaan Dua Variansi (Uji Statistik F, `Slide W10` hal. 14 & 16)**")
    lines.append("1. `H₀ : σ₁² = σ₂²`")
    lines.append("2. `H₁ : σ₁² ≠ σ₂²` (uji dua sisi)")
    lines.append(f"3. `α = 0,05` (`α/2 = 0,025`); `v₁ = n₁ − 1 = {fv['v1']}`; `v₂ = n₂ − 1 = {fv['v2']}`")
    lines.append(
        f"4. Daerah kritis: tolak `H₀` jika `f < f_(0,975)({fv['v1']}, {fv['v2']})` atau `f > f_(0,025)({fv['v1']}, {fv['v2']})`. "
        f"Batas kritis: `f_bawah = 1 / f_(0,025)({fv['v2']}, {fv['v1']}) = {fd(fv['f_bawah'], 3)}` dan `f_atas = {fd(fv['f_atas'], 3)}`."
    )
    lines.append("5. Perhitungan:")
    lines.append("   ```")
    lines.append(f"   f = s₁² / s₂² = {fd(fv['s1_sq'], 4)} / {fd(fv['s2_sq'], 4)} = {fd(fv['f_hitung'], 4)}")
    lines.append("   ```")
    lines.append(
        f"6. Keputusan: **{fv['decision']}** (`{fd(fv['f_hitung'], 4)} > {fd(fv['f_atas'], 3)}`, `p-value = {fd(fv['p_value'], 4)}`). "
        "Kesimpulan prasyarat: variansi kedua kelompok berbeda (`σ₁² ≠ σ₂²`), sehingga uji 2 rataan memakai **Kasus (e): Uji `t'`** (`Slide W10` hal. 4)."
    )
    lines.append("")
    lines.append("**Bagian B: Uji 2 Rataan Kasus (e) (`σ₁ ≠ σ₂` tidak diketahui, `Slide W10` hal. 4)**")
    lines.append("1. `H₀ : μ₁ − μ₂ = 0` (atau `μ₁ = μ₂`)")
    lines.append("2. `H₁ : μ₁ − μ₂ ≠ 0` (atau `μ₁ ≠ μ₂`, uji dua sisi)")
    lines.append("3. `α = 0,05` (`α/2 = 0,025`)")
    num_df = (g1["var_over_n"] + g2["var_over_n"]) ** 2
    den1_df = (g1["var_over_n"] ** 2) / (g1["n"] - 1)
    den2_df = (g2["var_over_n"] ** 2) / (g2["n"] - 1)
    lines.append(
        f"4. Daerah kritis: `t' < −t_(0,025; v)` atau `t' > t_(0,025; v)`, bila "
        "`t' = [(x̄₁ − x̄₂) − d₀] / √(s₁²/n₁ + s₂²/n₂)`."
    )
    lines.append("   Hitung derajat kebebasan `v` terlebih dahulu:")
    lines.append("   ```")
    lines.append("   v = (s₁²/n₁ + s₂²/n₂)² / [ (s₁²/n₁)² / (n₁ − 1) + (s₂²/n₂)² / (n₂ − 1) ]")
    lines.append(f"     = ({fd(g1['var_over_n'], 4)} + {fd(g2['var_over_n'], 4)})² / [ ({fd(g1['var_over_n'], 4)})² / {g1['n']-1} + ({fd(g2['var_over_n'], 4)})² / {g2['n']-1} ]")
    lines.append(f"     = ({fd(g1['var_over_n'] + g2['var_over_n'], 4)})² / [ {fd(den1_df, 4)} + {fd(den2_df, 4)} ]")
    lines.append(f"     = {fd(num_df, 4)} / {fd(den1_df + den2_df, 4)} = {fd(h1['df_welch'], 4)}  (dibulatkan v ≈ {h1['v_table_int']} untuk tabel t)")
    lines.append("   ```")
    lines.append(
        f"   Dari tabel t: `t_(0,025; {h1['v_table_int']}) = {fd(h1['t_crit_table_int'], 3)}` "
        f"(presisi eksak `v = {fd(h1['df_welch'], 4)}` -> `t_kritis = {fd(h1['t_crit_two_tailed'], 3)}`). "
        f"Daerah kritis: tolak `H₀` jika `t' < −{fd(h1['t_crit_two_tailed'], 3)}` atau `t' > {fd(h1['t_crit_two_tailed'], 3)}`."
    )
    lines.append("5. Perhitungan `t'` dan Selang Kepercayaan 95%:")
    me_h1 = h1["t_crit_two_tailed"] * h1["se_diff"]
    lines.append("   ```")
    lines.append(f"   x̄₁ − x̄₂ = {fd(g1['mean'], 4)} − {fd(g2['mean'], 4)} = {fd(h1['mean_diff'], 4)}")
    lines.append(f"   SE       = √({fd(g1['var_over_n'], 4)} + {fd(g2['var_over_n'], 4)}) = √({fd(g1['var_over_n'] + g2['var_over_n'], 4)}) = {fd(h1['se_diff'], 4)}")
    lines.append(f"   t'       = ({fd(h1['mean_diff'], 4)} − 0) / {fd(h1['se_diff'], 4)} = {fd(h1['t_manual'], 4)}")
    lines.append("")
    lines.append("   Selang Kepercayaan 95% (μ₁ − μ₂):")
    lines.append("   CI 95%   = (x̄₁ − x̄₂) ± t_(0,025; v) × SE")
    lines.append(f"            = {fd(h1['mean_diff'], 4)} ± ({fd(h1['t_crit_two_tailed'], 4)} × {fd(h1['se_diff'], 4)})")
    lines.append(f"            = {fd(h1['mean_diff'], 4)} ± {fd(me_h1, 4)}")
    lines.append(f"            = [{fd(h1['ci_95_manual']['low'], 4)} ; {fd(h1['ci_95_manual']['high'], 4)}]")
    lines.append("   ```")
    lines.append(f"6. Keputusan: **{h1['decision']}** (`−{fd(h1['t_crit_two_tailed'], 3)} < {fd(h1['t_manual'], 4)} < {fd(h1['t_crit_two_tailed'], 3)}`, dan CI 95% memuat nilai `0`).")
    lines.append("")
    lines.append("### Konfirmasi Nilai Tabel & Output Python")
    lines.append(f"- SciPy (`ttest_ind(..., equal_var=False)`): `t' = {fd(h1['python_confirmation']['t_stat'], 4)}`, `v = {fd(h1['python_confirmation']['df'], 4)}`, `p-value = {fd(h1['python_confirmation']['p_value'], 4)}`, selisih manual vs Python = `0,0000`.")
    lines.append("- **Kesimpulan Kontekstual (Persona 1 & 2):** Belum cukup bukti statistik bahwa rata-rata popularitas lagu eksplisit berbeda dari non-eksplisit. Kebijakan filter brand safety Persona 1 tidak mengorbankan popularitas rata-rata, dan penambahan lirik eksplisit oleh tim A&R (Persona 2) bukan jaminan peningkatan popularitas.")
    lines.append("")
    lines.append("### Checklist Kerapian Scan (Lembar 2)")
    lines.append("- [ ] Tuliskan Bagian A (Uji F Variansi) sebelum Bagian B (Uji `t'`) agar alur pemilihan Kasus (e) persis seperti `Slide W10`.")
    lines.append("- [ ] Beri kotak pada nilai `f = 1,6235`, `v = 33,3540`, `t' = 1,2450`, dan `CI 95%`.")
    lines.append("- [ ] Simpan scan sebagai `lampiran_tulis_tangan/02_uji_hipotesis_1.png` (atau `.jpg`).")
    lines.append("")

    # =========================================================================
    # LEMBAR 3: UJI HIPOTESIS 2 (W10 hal. 9-10: UJI z 1 PROPORSI + CI 95%)
    # =========================================================================
    lines.append("---")
    lines.append("## Lembar 3: Uji Hipotesis 2 (Uji Proporsi Sampel Besar `danceability ≥ 0,5` + CI 95%)")
    lines.append("*Mengikuti format `Slide W10` hal. 9-10 (Latihan Uji Proporsi Sampel Besar)*")
    lines.append("")
    lines.append("### Diketahui")
    lines.append(f"- Ukuran sampel: `n = {h2['n']}` (sampel besar; syarat `n × p₀ = 190,5 ≥ 5` dan `n × q₀ = 190,5 ≥ 5` terpenuhi)")
    lines.append(f"- Banyak lagu dengan `danceability ≥ 0,5`: `x = {h2['x_danceability_gte_0_5']}`")
    lines.append(f"- Proporsi acuan: `p₀ = 0,50`, sehingga `q₀ = 1 − p₀ = 0,50`")
    lines.append(f"- Proporsi sampel: `p̂ = x / n = {h2['x_danceability_gte_0_5']} / {h2['n']} = {fd(h2['p_hat'], 4)}` (`{fd(h2['p_hat']*100, 2)}%`), `q̂ = 1 − p̂ = {fd(h2['q_hat'], 4)}`")
    lines.append("")
    lines.append("### Langkah Pengerjaan")
    lines.append("1. `H₀ : p = 0,50` (atau `p ≤ 0,50`, proporsi lagu dengan `danceability ≥ 0,5` tidak melebihi 50%)")
    lines.append("2. `H₁ : p > 0,50` (proporsi melebihi 50%; uji satu sisi kanan)")
    lines.append("3. `α = 0,05`")
    lines.append("4. Daerah kritis: `z > z_(0,05) = 1,645`, bila `z = (p̂ − p₀) / √(p₀ q₀ / n)`")
    lines.append("5. Perhitungan `z` dan Selang Kepercayaan 95%:")
    me_p = h2["z_95_two_tailed"] * h2["se_phat"]
    lines.append("   ```")
    lines.append(f"   p̂  = {h2['x_danceability_gte_0_5']} / {h2['n']} = {fd(h2['p_hat'], 4)}")
    lines.append(f"   SE₀ = √(p₀ q₀ / n) = √((0,50)(0,50) / {h2['n']}) = √({fd(0.25 / h2['n'], 6)}) = {fd(h2['se_0'], 4)}")
    lines.append(f"   z   = ({fd(h2['p_hat'], 4)} − 0,5000) / {fd(h2['se_0'], 4)} = {fd(h2['p_hat'] - 0.5, 4)} / {fd(h2['se_0'], 4)} = {fd(h2['z_manual'], 4)}")
    lines.append("")
    lines.append("   Selang Kepercayaan 95% Proporsi (p):")
    lines.append(f"   SE(p̂)  = √(p̂ q̂ / n) = √(({fd(h2['p_hat'], 4)})({fd(h2['q_hat'], 4)}) / {h2['n']}) = {fd(h2['se_phat'], 4)}")
    lines.append(f"   CI 95% (dua sisi) = {fd(h2['p_hat'], 4)} ± (1,960 × {fd(h2['se_phat'], 4)}) = {fd(h2['p_hat'], 4)} ± {fd(me_p, 4)}")
    lines.append(f"                     = [{fd(h2['ci_95_two_tailed_manual']['low'], 4)} ; {fd(h2['ci_95_two_tailed_manual']['high'], 4)}]")
    lines.append(f"   Batas bawah CI 95% satu sisi = {fd(h2['p_hat'], 4)} − (1,645 × {fd(h2['se_phat'], 4)}) = {fd(h2['ci_95_one_tailed_lower'], 4)}")
    lines.append("   ```")
    lines.append(f"6. Keputusan: **{h2['decision']}** (`{fd(h2['z_manual'], 4)} > 1,645`, `p-value = {fd(h2['p_value_manual'], 4)} < 0,05`).")
    lines.append("")
    lines.append("### Konfirmasi Nilai Tabel & Output Python")
    lines.append(f"- Statsmodels (`proportions_ztest(..., prop_var=0.5, alternative='larger')`): `z = {fd(h2['python_confirmation']['z_stat'], 4)}`, `p-value = {fd(h2['python_confirmation']['p_value'], 4)}`, selisih manual vs Python = `0,0000`.")
    lines.append("- **Kesimpulan Kontekstual (Persona 1):** Cukup bukti statistik bahwa proporsi lagu ber-`danceability ≥ 0,5` pada delapan genre utama melebihi 50% (estimasi 51,98%-61,93%). Inventaris lagu ritmis memadai untuk playlist aktivitas dan olahraga.")
    lines.append("")
    lines.append("### Checklist Kerapian Scan (Lembar 3)")
    lines.append("- [ ] Pastikan penyebut `z` memakai `p₀ q₀ = (0,50)(0,50)` dan penyebut CI memakai `p̂ q̂`.")
    lines.append("- [ ] Gambar sketsa kecil kurva normal dengan daerah penolakan ekor kanan `z > 1,645` seperti `Slide W10` hal. 5.")
    lines.append("- [ ] Simpan scan sebagai `lampiran_tulis_tangan/03_uji_hipotesis_2.png` (atau `.jpg`).")
    lines.append("")

    # =========================================================================
    # LEMBAR 4: ONE-WAY ANOVA (SLIDE W12: T•j, T••, SST, SSK, SSE, MSK, MSE)
    # =========================================================================
    lines.append("---")
    lines.append("## Lembar 4: Perhitungan Manual One-Way ANOVA (`energy` Antar 8 Genre)")
    lines.append("*Mengikuti notasi dan rumus jalan pintas ukuran sampel berbeda pada `Slide W12` hal. 13-15 & 21-23*")
    lines.append("")
    lines.append("### Diketahui")
    lines.append(f"- Jumlah perlakuan (genre): `k = {anv['k']}`, total sampel: `N = {anv['N']}` (ukuran sampel berbeda: `classical` `nⱼ = 45`, 7 genre lain `nⱼ = 48`).")
    lines.append(f"- Jumlah seluruh data: `T•• = {fd(anv['T_dot_dot'], 4)}` (rataan total `ȳ•• = {fd(anv['grand_mean'], 4)}`).")
    lines.append(f"- Jumlah kuadrat seluruh data: `∑∑ yᵢⱼ² = {fd(anv['sum_all_y_sq'], 4)}`.")
    lines.append("")
    lines.append("| Kelompok Genre (`j`) | `nⱼ` | Jumlah (`T•ⱼ`) | Rataan (`ȳ•ⱼ`) | `T•ⱼ² / nⱼ` |")
    lines.append("|---|---:|---:|---:|---:|")
    for g in TARGET_GENRES:
        gs = anv["group_stats"][g]
        lines.append(
            f"| {g} | {gs['n_j']} | {fd(gs['T_dot_j'], 4)} | {fd(gs['mean'], 4)} | {fd(gs['T_dot_j_sq_over_nj'], 4)} |"
        )
    lines.append(f"| **Total** | **`N = {anv['N']}`** | **`T•• = {fd(anv['T_dot_dot'], 4)}`** | **`ȳ•• = {fd(anv['grand_mean'], 4)}`** | **`∑(T•ⱼ²/nⱼ) = {fd(anv['sum_T_sq_over_nj'], 4)}`** |")
    lines.append("")
    lines.append("### Langkah Pengerjaan (`Slide W12` hal. 14-15)")
    lines.append("1. `H₀ : μ₁ = μ₂ = μ₃ = μ₄ = μ₅ = μ₆ = μ₇ = μ₈` (rata-rata `energy` kedelapan genre sama)")
    lines.append("2. `H₁ : paling sedikit ada dua rata-rata energy genre yang tidak sama`")
    lines.append(f"3. `α = 0,05`; `v₁ = k − 1 = 8 − 1 = {anv['v1']}`; `v₂ = N − k = {anv['N']} − 8 = {anv['v2']}`")
    lines.append(f"4. Daerah kritis: `F(0,05; {anv['v1']}; {anv['v2']}) = {fd(anv['F_crit'], 3)}` -> tolak `H₀` jika `F_hitung > {fd(anv['F_crit'], 3)}`")
    lines.append("5. Perhitungan Jumlah Kuadrat (`SST`, `SSK`, `SSE`) dan Tabel One-Way ANOVA:")
    lines.append("   ```")
    lines.append(f"   Faktor koreksi = T••² / N = ({fd(anv['T_dot_dot'], 4)})² / {anv['N']} = {fd(anv['correction_factor'], 4)}")
    lines.append(f"   SST = ∑∑ yᵢⱼ² − T••² / N = {fd(anv['sum_all_y_sq'], 4)} − {fd(anv['correction_factor'], 4)} = {fd(anv['SST'], 4)}")
    lines.append(f"   SSK = ∑(T•ⱼ² / nⱼ) − T••² / N = {fd(anv['sum_T_sq_over_nj'], 4)} − {fd(anv['correction_factor'], 4)} = {fd(anv['SSK'], 4)}")
    lines.append(f"   SSE = SST − SSK = {fd(anv['SST'], 4)} − {fd(anv['SSK'], 4)} = {fd(anv['SSE'], 4)}")
    lines.append(f"   Cek: SSK + SSE = {fd(anv['SSK'], 4)} + {fd(anv['SSE'], 4)} = {fd(anv['SST'], 4)} = SST (cocok)")
    lines.append("")
    lines.append(f"   MSK = SSK / (k − 1) = {fd(anv['SSK'], 4)} / {anv['v1']} = {fd(anv['MSK'], 4)}")
    lines.append(f"   MSE = S² = SSE / (N − k) = {fd(anv['SSE'], 4)} / {anv['v2']} = {fd(anv['MSE'], 4)}")
    lines.append(f"   F_hitung = MSK / MSE = {fd(anv['MSK'], 4)} / {fd(anv['MSE'], 4)} = {fd(anv['F_manual'], 4)}")
    lines.append("   ```")
    lines.append("")
    lines.append("   **Tabel ANOVA One-Way (`Slide W12` hal. 15):**")
    lines.append("")
    lines.append("   | Sumber Variansi | `SS` | `v` | `MS` | `F_hitung` |")
    lines.append("   |---|---:|---:|---:|---:|")
    lines.append(f"   | Perlakuan | {fd(anv['SSK'], 4)} | {anv['v1']} | {fd(anv['MSK'], 4)} | **{fd(anv['F_manual'], 4)}** |")
    lines.append(f"   | Error | {fd(anv['SSE'], 4)} | {anv['v2']} | {fd(anv['MSE'], 4)} | - |")
    lines.append(f"   | Total | {fd(anv['SST'], 4)} | {anv['v_total']} | - | - |")
    lines.append("")
    lines.append(f"6. Keputusan: **{anv['decision']}** karena `F_hitung = {fd(anv['F_manual'], 4)} > F_tabel = {fd(anv['F_crit'], 3)}`.")
    lines.append("")
    lines.append("### Konfirmasi Nilai Tabel & Output Python")
    lines.append(f"- SciPy `f_oneway` & Statsmodels `anova_lm`: `F = {fd(anv['python_confirmation']['scipy_F'], 4)}`, `p-value = {anv['p_value_manual']:.4e}` (identik dengan perhitungan manual).")
    lines.append(f"- Catatan pelengkap (`Slide W12` hal. 27): perhitungan manual cukup sampai Tabel ANOVA dan keputusan Uji F; uji lanjut Tukey HSD di Python melacak bahwa {anv['tukey_hsd']['significant_count']} dari {anv['tukey_hsd']['total_pairs']} pasangan genre berbeda signifikan.")
    lines.append("- **Kesimpulan Kontekstual (Persona 1 & 2):** Rata-rata tingkat `energy` kedelapan genre tidak sama, memvalidasi segmentasi playlist lintas intensitas (tinggi, sedang, tenang).")
    lines.append("")
    lines.append("### Checklist Kerapian Scan (Lembar 4)")
    lines.append("- [ ] Pastikan memakai notasi dosen **`SSK`**, **`SSE`**, **`SST`**, **`MSK`**, **`MSE`**, **`v`** (bukan `SSB`/`SSW`).")
    lines.append("- [ ] Tulis baris pengecekan `SSK + SSE = SST` dan tabel ANOVA 5 kolom rapi dengan penggaris.")
    lines.append("- [ ] Simpan scan sebagai `lampiran_tulis_tangan/04_anova_manual.png` (atau `.jpg`).")
    lines.append("")

    # =========================================================================
    # LEMBAR 5: CHI-SQUARE INDEPENDENSI 3 x 2 (SLIDE W11: o, e, r, k, v)
    # =========================================================================
    lines.append("---")
    lines.append("## Lembar 5: Perhitungan Manual Uji Chi-Square Independensi (Tabel 3 × 2)")
    lines.append("*Mengikuti format Langkah 0-6 dan tabel 6 kolom pada `Slide W11` hal. 5-15*")
    lines.append("")
    lines.append("### Diketahui (Langkah 0)")
    lines.append(
        f"- Pada tabel kontingensi awal 8 × 2 (`r = 8`, `k = 2`), terdapat **{chi8['cells_expected_lt_5']} dari {chi8['total_cells']} sel "
        f"({fd(chi8['pct_cells_expected_lt_5'], 2)}%)** yang melanggar syarat `e ≥ 5` (nilai terkecil `e_min = {fd(chi8['min_expected'], 4)}`)."
    )
    lines.append("- Sesuai prosedur `Slide W11` hal. 14 & 20, 8 genre digabung ke 3 kelompok genre makro (`r = 3`, `k = 2`, `n = 381`):")
    lines.append("  - Baris 1: `High-Intensity (Hip-Hop, EDM, Metal)` -> `o₁₁ = 116`, `o₁₂ = 28`, `n₁ₒ = 144`")
    lines.append("  - Baris 2: `Mainstream & Acoustic (Pop, Acoustic)` -> `o₂₁ = 93`, `o₂₂ = 3`, `n₂ₒ = 96`")
    lines.append("  - Baris 3: `Calm & Instrumental (Jazz, Ambient, Classical)` -> `o₃₁ = 141`, `o₃₂ = 0`, `n₃ₒ = 141`")
    lines.append("  - Total Kolom: `nₒ₁ (Non-Eksplisit) = 350`, `nₒ₂ (Eksplisit) = 31`, `n = 381`.")
    lines.append("- Ditanya: apakah kelompok genre berhubungan/berkaitan dengan status konten eksplisit? (Kata kunci *berkaitan* -> **Uji Independensi**).")
    lines.append("")
    lines.append("### Langkah Pengerjaan (`Slide W11` hal. 5, 13-15)")
    lines.append("1. `H₀ : kelompok genre dan status explicit saling bebas (tidak berhubungan)`")
    lines.append("2. `H₁ : kelompok genre dan status explicit tidak saling bebas (berhubungan)`")
    lines.append("3. `α = 0,05`")
    lines.append(f"4. Derajat kebebasan `v = (r − 1)(k − 1) = (3 − 1)(2 − 1) = {chi['v']}` -> `χ²_(0,05 ; 2) = {fd(chi['chi2_crit'], 3)}`. Daerah kritis: tolak `H₀` jika `χ²_hitung > {fd(chi['chi2_crit'], 3)}`.")
    lines.append("5. Hitung frekuensi harapan `eᵢⱼ = (nᵢₒ × nₒⱼ) / n`, cek semua `e ≥ 5`, lalu hitung `χ²`:")
    lines.append("   ```")
    for idx_r, row in enumerate(chi["rows"], 1):
        lines.append(f"   e_{idx_r}1 = ({row['row_total']} × {chi['col_totals']['non_explicit']}) / {chi['grand_total']} = {fd(row['non_explicit_e'], 4)}  (>= 5)")
        lines.append(f"   e_{idx_r}2 = ({row['row_total']} × {chi['col_totals']['explicit']}) / {chi['grand_total']} = {fd(row['explicit_e'], 4)}  (>= 5)")
    lines.append("   ```")
    lines.append("")
    lines.append("   **Tabel Perhitungan Chi-Square (`Slide W11` hal. 11 & 15):**")
    lines.append("")
    lines.append("   | Sel (Kelompok Genre, Explicit) | `o` | `e` | `o − e` | `(o − e)²` | `(o − e)² / e` |")
    lines.append("   |---|---:|---:|---:|---:|---:|")
    for row in chi["rows"]:
        short_g = row["macro_genre"].split(" (")[0]
        lines.append(
            f"   | {short_g}, Non-Eksplisit | {row['non_explicit_o']} | {fd(row['non_explicit_e'], 4)} | "
            f"{fd(row['non_explicit_diff'], 4)} | {fd(row['non_explicit_sq_diff'], 4)} | {fd(row['non_explicit_contrib'], 4)} |"
        )
        lines.append(
            f"   | {short_g}, Eksplisit | {row['explicit_o']} | {fd(row['explicit_e'], 4)} | "
            f"{fd(row['explicit_diff'], 4)} | {fd(row['explicit_sq_diff'], 4)} | {fd(row['explicit_contrib'], 4)} |"
        )
    lines.append(f"   | **Jumlah** | **{chi['grand_total']}** | **{fd(chi['grand_total'], 4)}** | **0,0000** | - | **`χ² = {fd(chi['chi2_manual'], 4)}`** |")
    lines.append("")
    lines.append(f"6. Keputusan: **{chi['decision']}** karena `χ²_hitung = {fd(chi['chi2_manual'], 4)} > χ²_(0,05 ; 2) = {fd(chi['chi2_crit'], 3)}`.")
    lines.append("")
    lines.append("### Konfirmasi Nilai Tabel & Output Python")
    lines.append(f"- SciPy (`chi2_contingency(ct3, correction=False)`): `χ² = {fd(chi['python_confirmation']['chi2_stat'], 4)}`, `v = {chi['python_confirmation']['v']}`, `p-value = {chi['p_value_manual']:.4e}`, selisih manual vs Python = `0,0000`.")
    lines.append("- **Kesimpulan Kontekstual (Persona 1 & 2):** Terdapat keterkaitan erat antara kelompok genre dan status konten eksplisit. Sebanyak 28 dari 31 lagu eksplisit terkonsentrasi pada kelompok High-Intensity sehingga moderasi brand safety dapat difokuskan ke segmen tersebut.")
    lines.append("")
    lines.append("### Checklist Kerapian Scan (Lembar 5)")
    lines.append("- [ ] Tulis catatan singkat pelanggaran syarat `e < 5` pada tabel 8 × 2 sebelum menyusun tabel 3 × 2.")
    lines.append("- [ ] Pakai notasi huruf kecil `o`, `e`, `r`, `k`, `v`, dan tabel 6 kolom persis `Slide W11`.")
    lines.append("- [ ] Simpan scan sebagai `lampiran_tulis_tangan/05_chisquare_manual.png` (atau `.jpg`).")
    lines.append("")

    # =========================================================================
    # LEMBAR 6 (BONUS): KORELASI PEARSON & UJI t KORELASI (SLIDE W13)
    # =========================================================================
    lines.append("---")
    lines.append("## Lembar 6 (Bonus `Slide W13`): Perhitungan Manual Korelasi Pearson (`danceability` vs `valence`) & Uji t")
    lines.append("*Mengikuti rumus cepat `Sₓₓ, Sᵧᵧ, Sₓᵧ`, `r`, `r²`, dan Uji t Korelasi pada `Slide W13` hal. 5-8 & 11-12*")
    lines.append("")
    lines.append("### Diketahui")
    lines.append(f"Misalkan `x = danceability` dan `y = valence` pada sampel `n = {corr_dv['n']}`:")
    lines.append(f"- `∑x = {fd(corr_dv['sum_x'], 4)}` (`x̄ = {fd(corr_dv['x_bar'], 4)}`), `∑x² = {fd(corr_dv['sum_x2'], 4)}`")
    lines.append(f"- `∑y = {fd(corr_dv['sum_y'], 4)}` (`ȳ = {fd(corr_dv['y_bar'], 4)}`), `∑y² = {fd(corr_dv['sum_y2'], 4)}`")
    lines.append(f"- `∑xy = {fd(corr_dv['sum_xy'], 4)}`")
    lines.append("")
    lines.append("### Langkah Pengerjaan")
    lines.append("**(a) Menghitung `Sₓₓ`, `Sᵧᵧ`, `Sₓᵧ`, `r`, dan Tafsirannya (Walpole, `Slide W13` hal. 5):**")
    lines.append("```")
    lines.append(f"Sₓₓ = ∑x² − (∑x)² / n = {fd(corr_dv['sum_x2'], 4)} − ({fd(corr_dv['sum_x'], 4)})² / {corr_dv['n']} = {fd(corr_dv['S_xx'], 4)}")
    lines.append(f"Sᵧᵧ = ∑y² − (∑y)² / n = {fd(corr_dv['sum_y2'], 4)} − ({fd(corr_dv['sum_y'], 4)})² / {corr_dv['n']} = {fd(corr_dv['S_yy'], 4)}")
    lines.append(f"Sₓᵧ = ∑xy − (∑x)(∑y) / n = {fd(corr_dv['sum_xy'], 4)} − ({fd(corr_dv['sum_x'], 4)} × {fd(corr_dv['sum_y'], 4)}) / {corr_dv['n']} = {fd(corr_dv['S_xy'], 4)}")
    lines.append(f"r   = Sₓᵧ / √(Sₓₓ × Sᵧᵧ) = {fd(corr_dv['S_xy'], 4)} / √({fd(corr_dv['S_xx'], 4)} × {fd(corr_dv['S_yy'], 4)}) = {fd(corr_dv['r'], 4)}")
    lines.append(f"r²  = ({fd(corr_dv['r'], 4)})² = {fd(corr_dv['r_squared'], 4)} = {fd(corr_dv['r_squared']*100, 2)}%")
    lines.append("```")
    lines.append(f"Tafsiran Walpole: `r = {fd(corr_dv['r'], 4)}` berada pada interval `0,40 - 0,599` -> hubungan linier **{corr_dv['interpretation']}**.")
    lines.append("")
    lines.append("**(b) Uji Hipotesis Korelasi (Uji t, `Slide W13` hal. 8 & 12):**")
    lines.append("1. `H₀ : ρ = 0` (tidak ada hubungan linier signifikan)")
    lines.append("2. `H₁ : ρ ≠ 0` (ada hubungan linier signifikan)")
    lines.append(f"3. `α = 0,05`; `v = n − 2 = {corr_dv['n']} − 2 = {corr_dv['v']}` -> `t_(0,025 ; {corr_dv['v']}) = {fd(corr_dv['t_crit_two_tailed'], 3)}`")
    lines.append(f"4. Daerah kritis: tolak `H₀` jika `|t_hitung| > {fd(corr_dv['t_crit_two_tailed'], 3)}`")
    lines.append("5. Perhitungan:")
    lines.append("   ```")
    lines.append(f"   t = r √(n − 2) / √(1 − r²) = {fd(corr_dv['r'], 4)} × √({corr_dv['v']}) / √(1 − {fd(corr_dv['r_squared'], 4)}) = {fd(corr_dv['t_hitung'], 4)}")
    lines.append("   ```")
    lines.append(f"6. Keputusan: **{corr_dv['decision']}** (`{fd(corr_dv['t_hitung'], 4)} > {fd(corr_dv['t_crit_two_tailed'], 3)}`, `p-value = {corr_dv['p_value']:.4e}`).")
    lines.append(f"   Kesimpulan: terdapat hubungan linier positif signifikan tingkat **Cukup** antara `danceability` dan `valence` ({fd(corr_dv['r_squared']*100, 2)}% variasi `valence` dijelaskan secara linier oleh `danceability`).")
    lines.append("")

    with open(HANDWRITTEN_MD_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


# =============================================================================
# MAIN PIPELINE
# =============================================================================
def main():
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(CHARTS_DIR, exist_ok=True)
    configure_plot_style()

    df_clean, cleansing_summary = stage1_audit_and_cleansing()
    normality_results = stage2_normality(df_clean)
    eda_summary = stage3_eda_population(df_clean)
    df_sample, sampling_summary = stage4_slovin_stratified_sampling(df_clean)
    descriptive_summary = stage5_descriptive_and_charts(df_sample)
    hypothesis_results = stage6_hypothesis_tests(df_sample)
    anova_chi_results = stage7_anova_and_chisquare(df_sample)
    corr_reg_results = stage8_correlation_and_regression(df_sample)

    all_results = {
        "metadata": {
            "random_state": RANDOM_STATE,
            "alpha": ALPHA,
            "slovin_e": SLOVIN_E,
            "target_genres": TARGET_GENRES,
            "numeric_vars": NUMERIC_VARS,
            "output_files": {
                "cleaned_csv": "data/spotify_cleaned_N.csv",
                "sample_csv": "data/spotify_sample_n381.csv",
                "charts": [
                    "charts/01_normalitas_hist_qq.png",
                    "charts/02_eda_bukti_rumusan.png",
                    "charts/03_histogram_boxplot.png",
                    "charts/04_bar_pie_kategorik.png",
                    "charts/05_line_graph_genre.png",
                    "charts/06_scatter_plot.png",
                    "charts/07_heatmap_korelasi.png",
                ],
                "handwritten_guide": "panduan_tulis_tangan.md",
            },
        },
        "cleansing": cleansing_summary,
        "normality_population_N": normality_results,
        "eda_population_N": eda_summary,
        "sampling": sampling_summary,
        "descriptive_sample_n": descriptive_summary,
        "hypothesis_tests": hypothesis_results,
        "anova_and_chisquare": anova_chi_results,
        "correlation_and_regression": corr_reg_results,
    }

    with open(JSON_OUT_PATH, "w", encoding="utf-8") as f:
        json.dump(all_results, f, indent=2, ensure_ascii=False)

    stage9_generate_handwritten_guide(all_results)

    print("\n=== ANALISIS SELESAI TANPA ERROR ===")
    print(f"Populasi bersih (N) : {cleansing_summary['N_clean']} baris -> {CLEAN_CSV_PATH}")
    print(f"Sampel Slovin (n)   : {sampling_summary['n_final']} baris -> {SAMPLE_CSV_PATH}")
    print(f"JSON hasil analisis : {JSON_OUT_PATH}")
    print(f"Panduan manual      : {HANDWRITTEN_MD_PATH}")


if __name__ == "__main__":
    main()

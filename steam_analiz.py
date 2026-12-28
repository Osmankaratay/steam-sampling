# -*- coding: utf-8 -*-
"""
İST-309-02 Örnekleme Dersi — Dönem Ödevi Analiz Scripti
Hacettepe Üniversitesi İstatistik Bölümü
Dersin Öğretim Üyesi: Prof. Dr. Sevil Bacanlı
Öğrenci: Osman Karatay

Veri Kaynağı: FronkonGames/steam-games-dataset (Hugging Face)
Kapsam: 2015–2025, Ücretli (Price > 0), Eksiksiz İnceleme, Aksiyon / Macera / RPG
Tekrarlanabilirlik Tohumu: SEED = 42
Tüm formüller yalnızca ders sunumlarındaki kavram, teorem ve kurallara dayanır.
"""

import argparse
import io
import json
import math
import sys
import tempfile
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
import numpy as np
import pandas as pd

if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

SEED = 42
DATASET_URL = (
    "https://huggingface.co/datasets/FronkonGames/steam-games-dataset/resolve/main/games.csv"
)
BASE_DIR = Path(__file__).resolve().parent
GRAPH_DIR = BASE_DIR / "grafikler"
POP_CSV = BASE_DIR / "steam_kitle_2015_2025.csv"
S3_CSV = BASE_DIR / "orneklem_s3_tro.csv"
S4_CSV = BASE_DIR / "orneklem_s4_bro.csv"
S5_CSV = BASE_DIR / "orneklem_s5_sistematik.csv"
RESULTS_JSON = BASE_DIR / "analiz_sonuclari.json"
OUTPUT_TXT = BASE_DIR / "analiz_ciktisi.txt"
CLEANING_META_JSON = BASE_DIR / "temizleme_ozeti.json"

USE_COLS = ["AppID", "Name", "Release date", "Price", "Positive", "Negative", "Genres"]

ALL_STANDARD_GENRES = {
    "Action", "Adventure", "Casual", "Indie", "RPG",
    "Simulation", "Strategy", "Sports", "Racing",
}
TARGET_GENRE_MAP = {
    "Action": "Aksiyon",
    "Adventure": "Macera",
    "RPG": "Rol Yapma (RPG)",
}
STRATUM_ORDER = ["Aksiyon", "Macera", "Rol Yapma (RPG)"]


def fmt_int_tr(val) -> str:
    return f"{int(round(val)):,}".replace(",", ".")


def fmt_tr(val: float, dec: int = 4) -> str:
    s = f"{float(val):,.{dec}f}"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def assign_primary_stratum(genres_val: str):
    """Genres listesindeki ilk standart oyun türünü bulur; Aksiyon/Macera/RPG ise döndürür."""
    if not isinstance(genres_val, str) or not genres_val.strip():
        return None
    parts = [p.strip() for p in genres_val.split(",") if p.strip()]
    for g in parts:
        if g in ALL_STANDARD_GENRES:
            return TARGET_GENRE_MAP.get(g, None)
    return None


def download_and_prepare_population(refresh: bool = False):
    """Ham veriyi %TEMP% içine indirir (veya mevcut 3 kategorili temiz CSV'yi okur)."""
    if POP_CSV.exists() and CLEANING_META_JSON.exists() and not refresh:
        df = pd.read_csv(POP_CSV, low_memory=False)
        with open(CLEANING_META_JSON, "r", encoding="utf-8") as f:
            meta = json.load(f)
        if set(df["Stratum"].unique()).issubset(set(STRATUM_ORDER)) and len(df["Stratum"].unique()) == 3:
            return df, meta

    import requests
    with tempfile.NamedTemporaryFile(delete=False) as tmp:
        tmp_path = Path(tmp.name)
    print(f"Ham veri indiriliyor -> {tmp_path}")
    try:
        with requests.get(DATASET_URL, stream=True, timeout=120) as resp:
            resp.raise_for_status()
            with open(tmp_path, "wb") as f:
                for chunk in resp.iter_content(chunk_size=1024 * 1024):
                    if chunk:
                        f.write(chunk)
        df = pd.read_csv(tmp_path, usecols=USE_COLS, low_memory=False)
    finally:
        tmp_path.unlink(missing_ok=True)

    cleaning_log = []
    raw_count = int(len(df))
    cleaning_log.append({
        "adim": "Ham veri seti (FronkonGames/steam-games-dataset)",
        "kalan": raw_count,
        "elenen": 0,
    })

    before = len(df)
    df["AppID"] = pd.to_numeric(df["AppID"], errors="coerce")
    df = df.dropna(subset=["AppID"]).drop_duplicates(subset=["AppID"]).copy()
    df["AppID"] = df["AppID"].astype(int)
    cleaning_log.append({
        "adim": "Mükerrer ve geçersiz AppID temizliği",
        "kalan": int(len(df)),
        "elenen": int(before - len(df)),
    })

    before = len(df)
    df["Release_Date_DT"] = pd.to_datetime(df["Release date"], format="mixed", errors="coerce")
    df = df.dropna(subset=["Release_Date_DT"]).copy()
    df["Release_Year"] = df["Release_Date_DT"].dt.year.astype(int)
    df = df[(df["Release_Year"] >= 2015) & (df["Release_Year"] <= 2025)].copy()
    cleaning_log.append({
        "adim": "2015–2025 yayın yılı filtresi",
        "kalan": int(len(df)),
        "elenen": int(before - len(df)),
    })

    before = len(df)
    df["Price"] = pd.to_numeric(df["Price"], errors="coerce")
    df = df.dropna(subset=["Price"]).copy()
    df = df[df["Price"] > 0.0].copy()
    cleaning_log.append({
        "adim": "Ücretli oyun filtresi (Price > 0 USD)",
        "kalan": int(len(df)),
        "elenen": int(before - len(df)),
    })

    before = len(df)
    df["Positive"] = pd.to_numeric(df["Positive"], errors="coerce")
    df["Negative"] = pd.to_numeric(df["Negative"], errors="coerce")
    df = df.dropna(subset=["Positive", "Negative"]).copy()
    df["Positive"] = df["Positive"].astype(int)
    df["Negative"] = df["Negative"].astype(int)
    df["Total_Reviews"] = df["Positive"] + df["Negative"]
    df = df[df["Total_Reviews"] >= 1].copy()
    cleaning_log.append({
        "adim": "Eksiksiz inceleme verisi filtresi (Positive + Negative >= 1)",
        "kalan": int(len(df)),
        "elenen": int(before - len(df)),
    })

    df["Positive_Rate"] = df["Positive"] / df["Total_Reviews"]
    df["High_Rating"] = (df["Positive_Rate"] >= 0.80).astype(int)

    before = len(df)
    df["Stratum"] = df["Genres"].apply(assign_primary_stratum)
    df = df.dropna(subset=["Stratum"]).copy()
    cleaning_log.append({
        "adim": "Hedef 3 oyun kategorisi filtresi (Aksiyon, Macera, RPG)",
        "kalan": int(len(df)),
        "elenen": int(before - len(df)),
    })

    target_stratum = "Rol Yapma (RPG)"
    target_df = df[df["Stratum"] == target_stratum].sort_values(
        by=["Release_Date_DT", "AppID"], ascending=[True, True]
    )
    n_target_raw = len(target_df)
    rem = n_target_raw % 3
    removed_for_mod3 = []
    if rem != 0:
        to_remove = target_df.tail(rem)
        for _, row in to_remove.iterrows():
            removed_for_mod3.append({
                "AppID": int(row["AppID"]),
                "Name": str(row["Name"]),
                "Release_Date": row["Release_Date_DT"].strftime("%Y-%m-%d"),
                "Price": float(row["Price"]),
            })
        df = df[~df["AppID"].isin(to_remove["AppID"])].copy()

    cleaning_log.append({
        "adim": f"Soru 4–5 hedef tabakası ({target_stratum}) N_h mod 3 = 0 kontrolü",
        "kalan": int(len(df)),
        "elenen": int(rem),
    })

    df["Release_Date"] = df["Release_Date_DT"].dt.strftime("%Y-%m-%d")
    stratum_rank = {s: i for i, s in enumerate(STRATUM_ORDER)}
    df["Stratum_Order"] = df["Stratum"].map(stratum_rank)
    df = df.sort_values(
        by=["Stratum_Order", "Release_Date", "AppID"], ascending=[True, True, True]
    ).reset_index(drop=True)

    out_cols = [
        "AppID", "Name", "Release_Date", "Release_Year", "Price",
        "Positive", "Negative", "Total_Reviews", "Positive_Rate",
        "High_Rating", "Stratum", "Genres",
    ]
    df_out = df[out_cols].copy()
    df_out.to_csv(POP_CSV, index=False, encoding="utf-8-sig")

    meta = {
        "raw_count": raw_count,
        "cleaning_log": cleaning_log,
        "target_stratum": target_stratum,
        "target_raw_Nh": int(n_target_raw),
        "mod3_removed_count": int(rem),
        "mod3_removed_games": removed_for_mod3,
    }
    with open(CLEANING_META_JSON, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    return df_out, meta


def largest_remainder_round(exact_allocs: np.ndarray, total_n: int, pop_sizes: np.ndarray) -> np.ndarray:
    """Tam sayıya yuvarlama sırasında sum(n_h) = n ve 2 <= n_h <= N_h koşulunu korur."""
    floors = np.floor(exact_allocs).astype(int)
    floors = np.maximum(floors, 2)
    floors = np.minimum(floors, pop_sizes)
    remainders = exact_allocs - np.floor(exact_allocs)

    diff = total_n - int(floors.sum())
    if diff > 0:
        for idx in np.argsort(-remainders):
            if diff == 0:
                break
            if floors[idx] < pop_sizes[idx]:
                floors[idx] += 1
                diff -= 1
    elif diff < 0:
        for idx in np.argsort(remainders):
            if diff == 0:
                break
            if floors[idx] > 2:
                floors[idx] -= 1
                diff += 1
    return floors


def generate_figures(strata_df: pd.DataFrame, results: dict):
    """3 adet 300 DPI akademik grafik üretir (yalnızca ders sunumu kavramları ve Türkçe sayı formatı)."""
    GRAPH_DIR.mkdir(parents=True, exist_ok=True)
    plt.rcParams["font.family"] = "DejaVu Sans"
    plt.rcParams["axes.edgecolor"] = "#333333"
    plt.rcParams["axes.linewidth"] = 0.8

    labels = strata_df["Stratum"].tolist()
    y_pos = np.arange(len(labels))
    int_formatter = FuncFormatter(lambda x, pos: fmt_int_tr(x))
    dec2_formatter = FuncFormatter(lambda x, pos: fmt_tr(x, 2))

    # Şekil 1: Tabaka Büyüklüğü (N_h) ve Örneklem Dağıtımı (Neyman vs Orantılı)
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.3), dpi=300)
    axes[0].barh(y_pos, strata_df["N_h"], color="#1B365D", alpha=0.92, height=0.50)
    axes[0].set_yticks(y_pos)
    axes[0].set_yticklabels(labels, fontsize=9.5)
    axes[0].invert_yaxis()
    axes[0].xaxis.set_major_formatter(int_formatter)
    axes[0].set_xlabel("Kitle Birim Sayısı ($N_h$)", fontsize=9.5)
    axes[0].set_title(
        "A) Tabakalara Göre Kitle Dağılımı ($N_h$)",
        fontsize=10.5, fontweight="bold", color="#1B365D", pad=10,
    )
    axes[0].grid(axis="x", linestyle="--", alpha=0.4)
    for i, v in enumerate(strata_df["N_h"]):
        axes[0].text(v + max(strata_df["N_h"]) * 0.02, i, fmt_int_tr(v), va="center", fontsize=9)
    axes[0].set_xlim(0, max(strata_df["N_h"]) * 1.24)

    bar_h = 0.32
    axes[1].barh(
        y_pos - bar_h / 2, strata_df["n_h_neyman"], height=bar_h,
        color="#8B1E3F", label="Neyman Dağıtımı ($n_h$)",
    )
    axes[1].barh(
        y_pos + bar_h / 2, strata_df["n_h_prop"], height=bar_h,
        color="#5B84B1", label="Orantılı Dağıtım ($n_{h,orantılı}$)",
    )
    axes[1].set_yticks(y_pos)
    axes[1].set_yticklabels(labels, fontsize=9.5)
    axes[1].invert_yaxis()
    axes[1].xaxis.set_major_formatter(int_formatter)
    axes[1].set_xlabel("Örneklem Birim Sayısı ($n_h$)", fontsize=9.5)
    axes[1].set_title(
        "B) Neyman ve Orantılı Dağıtım Karşılaştırması",
        fontsize=10.5, fontweight="bold", color="#1B365D", pad=10,
    )
    max_n = max(max(strata_df["n_h_neyman"]), max(strata_df["n_h_prop"]))
    for i, (vn, vp) in enumerate(zip(strata_df["n_h_neyman"], strata_df["n_h_prop"])):
        axes[1].text(vn + max_n * 0.02, i - bar_h / 2, fmt_int_tr(vn), va="center", fontsize=8.5, color="#8B1E3F")
        axes[1].text(vp + max_n * 0.02, i + bar_h / 2, fmt_int_tr(vp), va="center", fontsize=8.5, color="#2C5E8A")
    axes[1].legend(fontsize=8.5, loc="lower right")
    axes[1].grid(axis="x", linestyle="--", alpha=0.4)
    axes[1].set_xlim(0, max_n * 1.24)

    fig.tight_layout(pad=1.5)
    fig.savefig(GRAPH_DIR / "fig1_tabaka_dagilimi.png", dpi=300, bbox_inches="tight", pad_inches=0.22)
    plt.close(fig)

    # Şekil 2: Tabakalara Göre Ortalama Fiyat ve ≥ %80 Olumlu İnceleme Oranı
    se_h = strata_df["se_h_neyman"].to_numpy()
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.4), dpi=300)
    axes[0].barh(
        y_pos, strata_df["Y_bar_h"], xerr=se_h,
        color="#2C5E8A", alpha=0.90,
        error_kw={"ecolor": "#222222", "elinewidth": 1.3, "capsize": 4, "capthick": 1.2},
        height=0.50,
        label="Ortalama Fiyat ve ±1 SH (sonlu kitle düzeltmeli)",
    )
    axes[0].set_yticks(y_pos)
    axes[0].set_yticklabels(labels, fontsize=9.5)
    axes[0].invert_yaxis()
    axes[0].set_xlabel("Ortalama Fiyat (USD)", fontsize=9.5)
    axes[0].set_title(
        "A) Tabakalara Göre Ortalama Oyun Fiyatı ($\\bar{Y}_h \\pm 1\\,\\mathrm{SH}$)",
        fontsize=10.3, fontweight="bold", color="#1B365D", pad=10,
    )
    axes[0].grid(axis="x", linestyle="--", alpha=0.4)
    for i, (v, err) in enumerate(zip(strata_df["Y_bar_h"], se_h)):
        axes[0].text(v + err + 0.30, i, f"{fmt_tr(v, 2)} USD", va="center", fontsize=9, fontweight="bold", color="#111111")
    axes[0].set_xlim(0, max(strata_df["Y_bar_h"] + se_h) * 1.35)
    axes[0].set_ylim(2.95, -0.50)
    axes[0].legend(fontsize=8.0, loc="lower right", framealpha=0.95)

    axes[1].barh(y_pos, strata_df["P_h"] * 100, color="#2E7D32", alpha=0.88, height=0.50)
    axes[1].set_yticks(y_pos)
    axes[1].set_yticklabels(labels, fontsize=9.5)
    axes[1].invert_yaxis()
    axes[1].set_xlabel("≥ %80 Olumlu İnceleme Oranı (%)", fontsize=9.5)
    axes[1].set_title(
        "B) Tabakalara Göre Başarı Oranı ($P_h \\times 100$)",
        fontsize=10.3, fontweight="bold", color="#1B365D", pad=10,
    )
    axes[1].grid(axis="x", linestyle="--", alpha=0.4)
    for i, v in enumerate(strata_df["P_h"] * 100):
        axes[1].text(v + 1.5, i, f"%{fmt_tr(v, 1)}", va="center", fontsize=9, fontweight="bold", color="#111111")
    axes[1].set_xlim(0, 100)
    axes[1].set_ylim(2.95, -0.50)

    fig.tight_layout(pad=1.5)
    fig.savefig(GRAPH_DIR / "fig2_tabaka_fiyat_oran.png", dpi=300, bbox_inches="tight", pad_inches=0.22)
    plt.close(fig)

    # Şekil 3: RPG Tabakasında Ortalama Tahminleri ve Teorem 7.2 Varyans Karşılaştırması
    # (Sistematik örneklemede ders sunumlarında bulunmayan ±1,96·SH bandı çizilmez.)
    s4 = results["soru4"]
    s5 = results["soru5"]
    true_mean = s4["true_Y_bar_yeni"]

    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.5), dpi=300)

    # Panel A: BRÖ (n=288) ve Sistematik Örneklem Uzayı Ortalamaları (k=3)
    m_labels = [
        f"Soru 4: BRÖ\n(n = {fmt_int_tr(s4['n_yeni'])})",
        f"Sist. Örneklem 1\n(i = 1, 4, ...)",
        f"Soru 5: Sist. 2\n(i = 2, 5, ...)",
        f"Sist. Örneklem 3\n(i = 3, 6, ...)",
    ]
    m_vals = [
        s4["y_bar"],
        s5["possible_sis_means"][0],
        s5["possible_sis_means"][1],
        s5["possible_sis_means"][2],
    ]
    m_colors = ["#2C5E8A", "#90A4AE", "#8B1E3F", "#90A4AE"]
    x_a = np.arange(len(m_labels))
    axes[0].bar(x_a, m_vals, color=m_colors, width=0.55, alpha=0.92)
    axes[0].axhline(
        true_mean, color="#2E7D32", linestyle="--", linewidth=1.6,
        label=f"Gerçek $\\bar{{Y}}_{{yeni}}$ = {fmt_tr(true_mean, 4)} USD",
    )
    axes[0].set_xticks(x_a)
    axes[0].set_xticklabels(m_labels, fontsize=8.3)
    axes[0].yaxis.set_major_formatter(dec2_formatter)
    axes[0].set_ylabel("Ortalama Oyun Fiyatı (USD)", fontsize=9.5)
    axes[0].set_title(
        "A) RPG Tabakasında Ortalama Tahminleri",
        fontsize=10.3, fontweight="bold", color="#1B365D", pad=12,
    )
    axes[0].set_ylim(0, max(m_vals) * 1.32)
    axes[0].grid(axis="y", linestyle="--", alpha=0.4)
    for xi, vi in zip(x_a, m_vals):
        y_off = 0.42 if abs(vi - true_mean) < 0.35 else 0.24
        axes[0].text(
            xi, vi + y_off, fmt_tr(vi, 4), ha="center", va="bottom",
            fontsize=8.4, fontweight="bold",
            bbox={"boxstyle": "round,pad=0.12", "facecolor": "white", "edgecolor": "none", "alpha": 0.85},
        )
    axes[0].legend(fontsize=8.3, loc="upper right", framealpha=0.95)

    # Panel B: Teorem 7.2 Varyans Karşılaştırması
    v_labels = [
        f"BRÖ Teorik\n$V(\\bar{{y}})$ (n = {fmt_int_tr(s5['n_sis'])})",
        f"Soru 4 BRÖ\n$v(\\bar{{y}})$ (n = {fmt_int_tr(s4['n_yeni'])})",
        f"Soru 5 Sistematik\n$V(\\bar{{y}}_{{sis}})$ (n = {fmt_int_tr(s5['n_sis'])})",
    ]
    v_vals = [s5["V_bro_equiv"], s4["v_y_bar"], s5["V_sis_7_6"]]
    v_colors = ["#2E7D32", "#2C5E8A", "#8B1E3F"]
    x_b = np.arange(len(v_labels))
    axes[1].bar(x_b, v_vals, color=v_colors, width=0.52, alpha=0.92)
    axes[1].set_xticks(x_b)
    axes[1].set_xticklabels(v_labels, fontsize=8.5)
    axes[1].yaxis.set_major_formatter(dec2_formatter)
    axes[1].set_ylabel("Varyans (USD²)", fontsize=9.5)
    axes[1].set_title(
        "B) Ortalama Tahminlerinin Varyans Karşılaştırması (Teorem 7.2)",
        fontsize=10.1, fontweight="bold", color="#1B365D", pad=12,
    )
    axes[1].set_ylim(0, max(v_vals) * 1.24)
    axes[1].grid(axis="y", linestyle="--", alpha=0.4)
    for xi, vi in zip(x_b, v_vals):
        axes[1].text(xi, vi + 0.010, fmt_tr(vi, 6), ha="center", va="bottom", fontsize=8.6, fontweight="bold")

    fig.tight_layout(pad=1.6)
    fig.savefig(GRAPH_DIR / "fig3_yontem_karsilastirma.png", dpi=300, bbox_inches="tight", pad_inches=0.26)
    plt.close(fig)


def run_analysis(refresh: bool = False):
    df, meta = download_and_prepare_population(refresh=refresh)

    N = int(len(df))
    Y_total = float(df["Price"].sum())
    Y_bar = float(df["Price"].mean())
    S_pop_sq = float(df["Price"].var(ddof=1))
    S_pop = float(math.sqrt(S_pop_sq))
    A_total = int(df["High_Rating"].sum())
    P_pop = float(A_total / N)

    # Tabaka istatistikleri (l = 3)
    strata_rows = []
    for s_name in STRATUM_ORDER:
        sub = df[df["Stratum"] == s_name]
        N_h = int(len(sub))
        W_h = float(N_h / N)
        Y_bar_h = float(sub["Price"].mean())
        S_h_sq = float(sub["Price"].var(ddof=1))
        S_h = float(math.sqrt(S_h_sq))
        A_h = int(sub["High_Rating"].sum())
        P_h = float(A_h / N_h)
        strata_rows.append({
            "Stratum": s_name,
            "N_h": N_h,
            "W_h": W_h,
            "Y_bar_h": Y_bar_h,
            "S_h_sq": S_h_sq,
            "S_h": S_h,
            "N_h_S_h": float(N_h * S_h),
            "N_h_S_h_sq": float(N_h * S_h_sq),
            "W_h_S_h": float(W_h * S_h),
            "W_h_S_h_sq": float(W_h * S_h_sq),
            "A_h": A_h,
            "P_h": P_h,
        })
    strata_df = pd.DataFrame(strata_rows)

    # --- SORU 2: TRÖ ÖRNEKLEM BÜYÜKLÜĞÜ VE NEYMAN DAĞITIMI (Denklem 4.70 & 4.46) ---
    t_val = 1.96
    d_tro = 0.50
    V_tro = (d_tro / t_val) ** 2

    sum_Wh_Sh = float(strata_df["W_h_S_h"].sum())
    sum_Wh_Sh2 = float(strata_df["W_h_S_h_sq"].sum())
    sum_Nh_Sh = float(strata_df["N_h_S_h"].sum())
    sum_Nh_Sh2 = float(strata_df["N_h_S_h_sq"].sum())

    strata_df["k_h_neyman"] = strata_df["W_h_S_h"] / sum_Wh_Sh
    n0_tro = (sum_Wh_Sh ** 2) / V_tro
    n_ham_tro = (sum_Wh_Sh ** 2) / (V_tro + sum_Wh_Sh2 / N)  # Denklem (4.70)
    n_tro = int(math.ceil(n_ham_tro))

    exact_neyman = n_tro * (strata_df["N_h_S_h"].values / sum_Nh_Sh)  # Denklem (4.46)
    n_h_neyman = largest_remainder_round(exact_neyman, n_tro, strata_df["N_h"].values)

    # Orantılı dağıtım (Sonuç 4.15, Denklem 4.47)
    exact_prop = n_tro * strata_df["W_h"].values
    n_h_prop = largest_remainder_round(exact_prop, n_tro, strata_df["N_h"].values)

    strata_df["n_h_neyman_exact"] = exact_neyman
    strata_df["n_h_neyman"] = n_h_neyman
    strata_df["n_h_prop"] = n_h_prop
    strata_df["se_h_neyman"] = np.sqrt(
        (1.0 - n_h_neyman / strata_df["N_h"].values) * (strata_df["S_h_sq"].values / n_h_neyman)
    )

    # Teorem 4.3 (Denklem 4.17) teorik varyans karşılaştırması: Neyman vs Orantılı
    W_arr = strata_df["W_h"].values
    N_arr = strata_df["N_h"].values
    S2_arr = strata_df["S_h_sq"].values
    V_theory_neyman = float(np.sum((W_arr ** 2) * (1.0 - n_h_neyman / N_arr) * (S2_arr / n_h_neyman)))
    V_theory_prop = float(np.sum((W_arr ** 2) * (1.0 - n_h_prop / N_arr) * (S2_arr / n_h_prop)))

    # --- SORU 3: TRÖ TAHMİNLERİ VE VARYANSLARI (Teorem 4.1, 4.3, Sonuç 4.13, Denklem 4.27) ---
    rng_s3 = np.random.default_rng(SEED)
    s3_parts = []
    s3_strata_stats = []
    for _, row in strata_df.iterrows():
        s_name = row["Stratum"]
        n_h = int(row["n_h_neyman"])
        N_h = int(row["N_h"])
        W_h = float(row["W_h"])
        sub = df[df["Stratum"] == s_name]
        chosen_idx = rng_s3.choice(sub.index.to_numpy(), size=n_h, replace=False)
        samp = sub.loc[np.sort(chosen_idx)].copy()
        s3_parts.append(samp)

        y_bar_h = float(samp["Price"].mean())
        s_h_sq = float(samp["Price"].var(ddof=1))
        a_h = int(samp["High_Rating"].sum())
        p_h = float(a_h / n_h)
        q_h = float(1.0 - p_h)
        f_h = float(n_h / N_h)
        fpc_h = float(1.0 - f_h)

        var_contrib_y = float((W_h ** 2) * fpc_h * (s_h_sq / n_h))
        var_contrib_p = float((W_h ** 2) * fpc_h * (p_h * q_h / (n_h - 1)))

        s3_strata_stats.append({
            "Stratum": s_name,
            "N_h": N_h,
            "W_h": W_h,
            "n_h": n_h,
            "f_h": f_h,
            "fpc_h": fpc_h,
            "y_bar_h": y_bar_h,
            "s_h_sq": s_h_sq,
            "s_h": float(math.sqrt(s_h_sq)),
            "a_h": a_h,
            "p_h": p_h,
            "q_h": q_h,
            "var_contrib_y": var_contrib_y,
            "var_contrib_p": var_contrib_p,
        })

    s3_sample_df = pd.concat(s3_parts, ignore_index=True)
    s3_sample_df.to_csv(S3_CSV, index=False, encoding="utf-8-sig")
    s3_df = pd.DataFrame(s3_strata_stats)

    y_bar_tb = float(np.sum(s3_df["W_h"] * s3_df["y_bar_h"]))
    v_y_bar_tb = float(np.sum(s3_df["var_contrib_y"]))
    sh_y_bar_tb = float(math.sqrt(v_y_bar_tb))
    ci_y_bar_tb = [y_bar_tb - t_val * sh_y_bar_tb, y_bar_tb + t_val * sh_y_bar_tb]

    Y_hat_tb = float(N * y_bar_tb)
    v_Y_hat_tb = float((N ** 2) * v_y_bar_tb)
    sh_Y_hat_tb = float(math.sqrt(v_Y_hat_tb))
    ci_Y_hat_tb = [Y_hat_tb - t_val * sh_Y_hat_tb, Y_hat_tb + t_val * sh_Y_hat_tb]

    p_tb = float(np.sum(s3_df["W_h"] * s3_df["p_h"]))
    v_p_tb = float(np.sum(s3_df["var_contrib_p"]))
    sh_p_tb = float(math.sqrt(v_p_tb))

    A_hat_tb = float(N * p_tb)
    v_A_hat_tb = float((N ** 2) * v_p_tb)
    sh_A_hat_tb = float(math.sqrt(v_A_hat_tb))

    # Soru 3 içi RPG tabakası (h = 3, n_3 = 43) alt-kitle tahminleri (karşılaştırma için)
    rpg_s3 = s3_df[s3_df["Stratum"] == meta["target_stratum"]].iloc[0]
    rpg_pop_row = strata_df[strata_df["Stratum"] == meta["target_stratum"]].iloc[0]
    N3 = int(rpg_s3["N_h"])
    n3 = int(rpg_s3["n_h"])
    f3 = float(rpg_s3["f_h"])
    fpc3 = float(rpg_s3["fpc_h"])
    y_bar_3 = float(rpg_s3["y_bar_h"])
    s3_sq = float(rpg_s3["s_h_sq"])
    v_y_bar_3 = float(fpc3 * (s3_sq / n3))
    sh_y_bar_3 = float(math.sqrt(v_y_bar_3))
    ci_y_bar_3 = [y_bar_3 - t_val * sh_y_bar_3, y_bar_3 + t_val * sh_y_bar_3]

    Y_hat_3 = float(N3 * y_bar_3)
    v_Y_hat_3 = float((N3 ** 2) * v_y_bar_3)
    sh_Y_hat_3 = float(math.sqrt(v_Y_hat_3))
    ci_Y_hat_3 = [Y_hat_3 - t_val * sh_Y_hat_3, Y_hat_3 + t_val * sh_Y_hat_3]

    a3 = int(rpg_s3["a_h"])
    p3 = float(rpg_s3["p_h"])
    q3 = float(rpg_s3["q_h"])
    v_p_3 = float(fpc3 * (p3 * q3 / (n3 - 1)))
    sh_p_3 = float(math.sqrt(v_p_3))

    A_hat_3 = float(N3 * p3)
    v_A_hat_3 = float((N3 ** 2) * v_p_3)
    sh_A_hat_3 = float(math.sqrt(v_A_hat_3))

    rpg_tro_dict = {
        "Stratum": str(meta["target_stratum"]),
        "N_h": N3,
        "W_h": float(rpg_s3["W_h"]),
        "n_h": n3,
        "f_h": f3,
        "fpc_h": fpc3,
        "y_bar_h": y_bar_3,
        "s_h_sq": s3_sq,
        "v_y_bar_h": v_y_bar_3,
        "sh_y_bar_h": sh_y_bar_3,
        "ci_y_bar_h": ci_y_bar_3,
        "in_ci_y_bar": bool(ci_y_bar_3[0] <= float(rpg_pop_row["Y_bar_h"]) <= ci_y_bar_3[1]),
        "Y_hat_h": Y_hat_3,
        "v_Y_hat_h": v_Y_hat_3,
        "sh_Y_hat_h": sh_Y_hat_3,
        "ci_Y_hat_h": ci_Y_hat_3,
        "in_ci_Y": bool(ci_Y_hat_3[0] <= float(rpg_pop_row["Y_bar_h"] * N3) <= ci_Y_hat_3[1]),
        "a_h": a3,
        "p_h": p3,
        "q_h": q3,
        "v_p_h": v_p_3,
        "sh_p_h": sh_p_3,
        "A_hat_h": A_hat_3,
        "v_A_hat_h": v_A_hat_3,
        "sh_A_hat_h": sh_A_hat_3,
    }

    # --- SORU 4: TEK TABAKADA BRÖ (Denklem 3.4, süreklilik düzeltmeli GA) ---
    target_stratum = meta["target_stratum"]
    pop_yeni_df = df[df["Stratum"] == target_stratum].sort_values(
        by=["Release_Date", "AppID"], ascending=[True, True]
    ).reset_index(drop=True)
    pop_yeni_df["Sira_No"] = np.arange(1, len(pop_yeni_df) + 1)

    N_yeni = int(len(pop_yeni_df))
    Y_yeni_total = float(pop_yeni_df["Price"].sum())
    Y_bar_yeni = float(pop_yeni_df["Price"].mean())
    S_yeni_sq = float(pop_yeni_df["Price"].var(ddof=1))
    S_yeni = float(math.sqrt(S_yeni_sq))
    A_yeni_total = int(pop_yeni_df["High_Rating"].sum())
    P_yeni = float(A_yeni_total / N_yeni)

    d_bro = 1.00
    n0_bro = (t_val ** 2) * S_yeni_sq / (d_bro ** 2)
    n_yeni = int(math.ceil(n0_bro / (1.0 + n0_bro / N_yeni)))

    # Karşılaştırma: d = 0,50 USD kullanılsaydı N_yeni/2 aşımı
    d_bro_alt = 0.50
    n0_bro_alt = (t_val ** 2) * S_yeni_sq / (d_bro_alt ** 2)
    n_yeni_alt = int(math.ceil(n0_bro_alt / (1.0 + n0_bro_alt / N_yeni)))

    rng_s4 = np.random.default_rng(SEED)
    chosen_s4 = rng_s4.choice(pop_yeni_df.index.to_numpy(), size=n_yeni, replace=False)
    s4_sample_df = pop_yeni_df.loc[np.sort(chosen_s4)].copy()
    s4_sample_df.to_csv(S4_CSV, index=False, encoding="utf-8-sig")

    f_bro = float(n_yeni / N_yeni)
    fpc_bro = float(1.0 - f_bro)
    y_bar_bro = float(s4_sample_df["Price"].mean())
    s_bro_sq = float(s4_sample_df["Price"].var(ddof=1))
    s_bro = float(math.sqrt(s_bro_sq))
    a_bro = int(s4_sample_df["High_Rating"].sum())
    p_bro = float(a_bro / n_yeni)
    q_bro = float(1.0 - p_bro)

    v_y_bar_bro = float(fpc_bro * (s_bro_sq / n_yeni))
    sh_y_bar_bro = float(math.sqrt(v_y_bar_bro))
    ci_y_bar_bro = [y_bar_bro - t_val * sh_y_bar_bro, y_bar_bro + t_val * sh_y_bar_bro]

    Y_hat_bro = float(N_yeni * y_bar_bro)
    v_Y_hat_bro = float((N_yeni ** 2) * v_y_bar_bro)
    sh_Y_hat_bro = float(math.sqrt(v_Y_hat_bro))
    ci_Y_hat_bro = [Y_hat_bro - t_val * sh_Y_hat_bro, Y_hat_bro + t_val * sh_Y_hat_bro]

    v_p_bro = float(fpc_bro * (p_bro * q_bro / (n_yeni - 1)))
    sh_p_bro = float(math.sqrt(v_p_bro))
    cont_corr = float(1.0 / (2.0 * n_yeni))
    ci_p_bro = [p_bro - (t_val * sh_p_bro + cont_corr), p_bro + (t_val * sh_p_bro + cont_corr)]

    A_hat_bro = float(N_yeni * p_bro)
    v_A_hat_bro = float((N_yeni ** 2) * v_p_bro)
    sh_A_hat_bro = float(math.sqrt(v_A_hat_bro))

    # --- SORU 5: 3'TE BİR SİSTEMATİK ÖRNEKLEME (Teorem 7.1, 7.2, 7.3, Denklem 7.6, 7.13) ---
    k_sis = 3
    start_unit = int((k_sis + 1) / 2)  # k tek ise (k + 1) / 2 = 2
    s5_sample_df = pop_yeni_df.iloc[(start_unit - 1)::k_sis].copy()
    s5_sample_df.to_csv(S5_CSV, index=False, encoding="utf-8-sig")

    n_sis = int(len(s5_sample_df))
    f_sis = float(n_sis / N_yeni)

    y_sis = s5_sample_df["Price"].to_numpy()
    y_bar_sis = float(np.mean(y_sis))
    Y_hat_sis = float(N_yeni * y_bar_sis)

    # Sistematik örneklem uzayı (k = 3 mümkün örneklem)
    samples_k = [pop_yeni_df.iloc[r::k_sis]["Price"].to_numpy() for r in range(k_sis)]
    possible_sis_means = [float(np.mean(arr)) for arr in samples_k]
    possible_sis_totals = [float(np.sum(arr)) for arr in samples_k]
    E_y_bar_sis = float(np.mean(possible_sis_means))

    # 1) Denklem (7.6)
    V_sis_7_6 = float(np.mean([(m - Y_bar_yeni) ** 2 for m in possible_sis_means]))

    # 2) Teorem 7.1 (Denklem 7.3–7.4)
    ss_within = float(sum(np.sum((arr - np.mean(arr)) ** 2) for arr in samples_k))
    S_ic_sq = float(ss_within / (k_sis * (n_sis - 1)))
    V_sis_7_3 = float(((N_yeni - 1) / N_yeni) * S_yeni_sq - (k_sis * (n_sis - 1) / N_yeni) * S_ic_sq)

    # 3) Teorem 7.3 (Denklem 7.7–7.8)
    pair_sum_2x = float(sum((np.sum(arr - Y_bar_yeni) ** 2) - np.sum((arr - Y_bar_yeni) ** 2) for arr in samples_k))
    rho_ic = float(pair_sum_2x / ((n_sis - 1) * (N_yeni - 1) * S_yeni_sq))
    V_sis_7_7 = float((S_yeni_sq / n_sis) * ((N_yeni - 1) / N_yeni) * (1.0 + (n_sis - 1) * rho_ic))
    teorem_7_3_factor = float(1.0 + (n_sis - 1) * rho_ic)

    # 4) Denklem (7.13)
    T_total = float(sum(possible_sis_totals))
    sum_Ti_sq = float(sum(t_i ** 2 for t_i in possible_sis_totals))
    V_sis_7_13 = float((sum_Ti_sq - (T_total ** 2) / k_sis) / (n_sis * N_yeni))

    SH_y_bar_sis = float(math.sqrt(V_sis_7_6))
    V_Y_hat_sis = float((N_yeni ** 2) * V_sis_7_6)
    SH_Y_hat_sis = float(math.sqrt(V_Y_hat_sis))

    # Teorem 7.2 karşılaştırması: aynı n_sis için BRÖ teorik varyansı
    V_bro_equiv = float(((N_yeni - n_sis) / N_yeni) * (S_yeni_sq / n_sis))

    # --- İÇ TUTARLILIK DOĞRULAMALARI ---
    assert N == int(strata_df["N_h"].sum())
    assert abs(float(strata_df["W_h"].sum()) - 1.0) < 1e-12
    assert n_tro == int(strata_df["n_h_neyman"].sum())
    assert all((strata_df["n_h_neyman"] >= 2) & (strata_df["n_h_neyman"] <= strata_df["N_h"]))
    assert N_yeni % 3 == 0 and n_sis == N_yeni // 3
    assert s5_sample_df["Sira_No"].tolist() == list(range(2, N_yeni + 1, 3))
    assert abs(E_y_bar_sis - Y_bar_yeni) < 1e-9
    assert abs(V_sis_7_6 - V_sis_7_3) < 1e-9
    assert abs(V_sis_7_6 - V_sis_7_7) < 1e-9
    assert abs(V_sis_7_6 - V_sis_7_13) < 1e-9
    for v_name, v_val in [
        ("v_y_bar_tb", v_y_bar_tb), ("v_Y_hat_tb", v_Y_hat_tb),
        ("v_p_tb", v_p_tb), ("v_A_hat_tb", v_A_hat_tb),
        ("v_y_bar_bro", v_y_bar_bro), ("v_Y_hat_bro", v_Y_hat_bro),
        ("v_p_bro", v_p_bro), ("v_A_hat_bro", v_A_hat_bro),
        ("V_sis_7_6", V_sis_7_6), ("V_Y_hat_sis", V_Y_hat_sis),
    ]:
        assert v_val > 0, f"{v_name} pozitif değil!"

    results = {
        "seed": SEED,
        "cleaning": meta,
        "soru1": {
            "N": N,
            "l": len(STRATUM_ORDER),
            "Y_total": Y_total,
            "Y_bar": Y_bar,
            "S_pop_sq": S_pop_sq,
            "S_pop": S_pop,
            "A_total": A_total,
            "P_pop": P_pop,
            "strata": strata_df.to_dict(orient="records"),
        },
        "soru2": {
            "t": t_val,
            "confidence_level": 0.95,
            "d": d_tro,
            "V": V_tro,
            "sum_Wh_Sh": sum_Wh_Sh,
            "sum_Wh_Sh2": sum_Wh_Sh2,
            "sum_Nh_Sh": sum_Nh_Sh,
            "sum_Nh_Sh2": sum_Nh_Sh2,
            "n0": float(n0_tro),
            "n_ham": float(n_ham_tro),
            "n": n_tro,
            "allocation_method": "Neyman Dağıtımı",
            "V_theory_neyman": V_theory_neyman,
            "V_theory_prop": V_theory_prop,
        },
        "soru3": {
            "strata_sample": s3_df.to_dict(orient="records"),
            "y_bar_tb": y_bar_tb,
            "v_y_bar_tb": v_y_bar_tb,
            "sh_y_bar_tb": sh_y_bar_tb,
            "ci_y_bar_tb": ci_y_bar_tb,
            "in_ci_y_bar": bool(ci_y_bar_tb[0] <= Y_bar <= ci_y_bar_tb[1]),
            "Y_hat_tb": Y_hat_tb,
            "v_Y_hat_tb": v_Y_hat_tb,
            "sh_Y_hat_tb": sh_Y_hat_tb,
            "ci_Y_hat_tb": ci_Y_hat_tb,
            "in_ci_Y": bool(ci_Y_hat_tb[0] <= Y_total <= ci_Y_hat_tb[1]),
            "p_tb": p_tb,
            "v_p_tb": v_p_tb,
            "sh_p_tb": sh_p_tb,
            "A_hat_tb": A_hat_tb,
            "v_A_hat_tb": v_A_hat_tb,
            "sh_A_hat_tb": sh_A_hat_tb,
            "rpg_stratum": rpg_tro_dict,
        },
        "soru4": {
            "target_stratum": target_stratum,
            "N_yeni": N_yeni,
            "true_Y_yeni": Y_yeni_total,
            "true_Y_bar_yeni": Y_bar_yeni,
            "true_S_yeni_sq": S_yeni_sq,
            "true_S_yeni": S_yeni,
            "true_A_yeni": A_yeni_total,
            "true_P_yeni": P_yeni,
            "t": t_val,
            "d_bro": d_bro,
            "n0_bro": float(n0_bro),
            "n_yeni": n_yeni,
            "d050_n0": float(n0_bro_alt),
            "d050_n_yeni": n_yeni_alt,
            "f_bro": f_bro,
            "fpc_bro": fpc_bro,
            "y_bar": y_bar_bro,
            "s_sq": s_bro_sq,
            "s": s_bro,
            "v_y_bar": v_y_bar_bro,
            "sh_y_bar": sh_y_bar_bro,
            "ci_y_bar": ci_y_bar_bro,
            "in_ci_y_bar": bool(ci_y_bar_bro[0] <= Y_bar_yeni <= ci_y_bar_bro[1]),
            "Y_hat": Y_hat_bro,
            "v_Y_hat": v_Y_hat_bro,
            "sh_Y_hat": sh_Y_hat_bro,
            "ci_Y_hat": ci_Y_hat_bro,
            "in_ci_Y": bool(ci_Y_hat_bro[0] <= Y_yeni_total <= ci_Y_hat_bro[1]),
            "a": a_bro,
            "p": p_bro,
            "q": q_bro,
            "v_p": v_p_bro,
            "sh_p": sh_p_bro,
            "cont_corr": cont_corr,
            "ci_p": ci_p_bro,
            "in_ci_p": bool(ci_p_bro[0] <= P_yeni <= ci_p_bro[1]),
            "A_hat": A_hat_bro,
            "v_A_hat": v_A_hat_bro,
            "sh_A_hat": sh_A_hat_bro,
        },
        "soru5": {
            "target_stratum": target_stratum,
            "N_yeni": N_yeni,
            "k": k_sis,
            "start_unit": start_unit,
            "n_sis": n_sis,
            "f_sis": f_sis,
            "y_bar_sis": y_bar_sis,
            "Y_hat_sis": Y_hat_sis,
            "possible_sis_means": possible_sis_means,
            "possible_sis_totals": possible_sis_totals,
            "T_total": T_total,
            "sum_Ti_sq": sum_Ti_sq,
            "E_y_bar_sis": E_y_bar_sis,
            "S_ic_sq": S_ic_sq,
            "rho_ic": rho_ic,
            "teorem_7_3_factor": teorem_7_3_factor,
            "V_sis_7_6": V_sis_7_6,
            "V_sis_7_3": V_sis_7_3,
            "V_sis_7_7": V_sis_7_7,
            "V_sis_7_13": V_sis_7_13,
            "SH_y_bar_sis": SH_y_bar_sis,
            "V_Y_hat_sis": V_Y_hat_sis,
            "SH_Y_hat_sis": SH_Y_hat_sis,
            "V_bro_equiv": V_bro_equiv,
            "teorem_7_2_sis_better": bool(S_ic_sq > S_yeni_sq),
            "selected_first5": s5_sample_df[["Sira_No", "AppID", "Name", "Release_Date", "Price"]].head(5).to_dict(orient="records"),
            "selected_last5": s5_sample_df[["Sira_No", "AppID", "Name", "Release_Date", "Price"]].tail(5).to_dict(orient="records"),
        },
    }

    with open(RESULTS_JSON, "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)

    generate_figures(strata_df, results)

    lines = []
    lines.append("=" * 80)
    lines.append("İST-309-02 ÖRNEKLEME ÖDEVİ — HAM ANALİZ ÇIKTILARI (3 KATEGORİ, SEED = 42)")
    lines.append("=" * 80)
    lines.append("\n[1] VERİ TEMİZLEME VE KİTLE ÖZETİ")
    for c in meta["cleaning_log"]:
        lines.append(f"  - {c['adim']}: Kalan = {fmt_int_tr(c['kalan'])} | Elenen = {fmt_int_tr(c['elenen'])}")
    lines.append(f"\nNihai Kitle Büyüklüğü (N): {fmt_int_tr(N)} | Tabaka Sayısı (l): {len(STRATUM_ORDER)}")
    lines.append(
        f"Kitle Toplamı (Y): {fmt_tr(Y_total, 2)} USD | Ortalama (Ȳ): {fmt_tr(Y_bar, 4)} USD "
        f"(S = {fmt_tr(S_pop, 4)}, S^2 = {fmt_tr(S_pop_sq, 4)})"
    )
    lines.append(f"Olumlu >= %80 Sayısı (A): {fmt_int_tr(A_total)} | Oran (P): {fmt_tr(P_pop, 6)} (%{fmt_tr(P_pop * 100, 2)})")

    lines.append("\n[2] TABAKA PARAMETRELERİ VE NEYMAN DAĞITIMI (SORU 1 & 2)")
    lines.append(
        f"Güven Düzeyi: %95 (t = {fmt_tr(t_val, 2)}) | Hoşgörü (d): {fmt_tr(d_tro, 2)} USD | "
        f"V = {fmt_tr(V_tro, 8)}"
    )
    lines.append(f"n_ham = {fmt_tr(n_ham_tro, 4)} -> n = {fmt_int_tr(n_tro)}")
    lines.append(
        f"Teorik Varyans (Neyman): {fmt_tr(V_theory_neyman, 6)} | "
        f"Teorik Varyans (Orantılı): {fmt_tr(V_theory_prop, 6)}"
    )
    lines.append(
        f"{'Tabaka':<17} {'N_h':>8} {'W_h':>10} {'Ȳ_h':>9} {'S_h':>9} {'k_h':>8} {'n_h':>7} {'n_or':>7}"
    )
    for _, r in strata_df.iterrows():
        lines.append(
            f"{r['Stratum']:<17} {fmt_int_tr(r['N_h']):>8} {fmt_tr(r['W_h'], 6):>10} "
            f"{fmt_tr(r['Y_bar_h'], 4):>9} {fmt_tr(r['S_h'], 4):>9} "
            f"{fmt_tr(r['k_h_neyman'], 4):>8} {fmt_int_tr(r['n_h_neyman']):>7} {fmt_int_tr(r['n_h_prop']):>7}"
        )

    lines.append("\n[3] TRÖ ÖRNEKLEM SONUÇLARI (SORU 3)")
    lines.append(
        f"{'Tabaka':<17} {'N_h':>8} {'n_h':>6} {'f_h':>8} {'ȳ_h':>9} {'s_h^2':>10} {'a_h':>6} {'p_h':>8}"
    )
    for _, r in s3_df.iterrows():
        lines.append(
            f"{r['Stratum']:<17} {fmt_int_tr(r['N_h']):>8} {fmt_int_tr(r['n_h']):>6} "
            f"{fmt_tr(r['f_h'], 4):>8} {fmt_tr(r['y_bar_h'], 4):>9} {fmt_tr(r['s_h_sq'], 4):>10} "
            f"{fmt_int_tr(r['a_h']):>6} {fmt_tr(r['p_h'], 4):>8}"
        )
    lines.append(
        f"ȳ_tb = {fmt_tr(y_bar_tb, 4)} | v(ȳ_tb) = {fmt_tr(v_y_bar_tb, 6)} | sh = {fmt_tr(sh_y_bar_tb, 4)} | "
        f"%95 GA: [{fmt_tr(ci_y_bar_tb[0], 4)} ; {fmt_tr(ci_y_bar_tb[1], 4)}]"
    )
    lines.append(
        f"Ŷ_tb = {fmt_tr(Y_hat_tb, 2)} | v(Ŷ_tb) = {fmt_tr(v_Y_hat_tb, 2)} | sh = {fmt_tr(sh_Y_hat_tb, 2)} | "
        f"%95 GA: [{fmt_tr(ci_Y_hat_tb[0], 2)} ; {fmt_tr(ci_Y_hat_tb[1], 2)}]"
    )
    lines.append(
        f"p_tb = {fmt_tr(p_tb, 6)} | v(p_tb) = {fmt_tr(v_p_tb, 8)} | sh(p_tb) = {fmt_tr(sh_p_tb, 6)}"
    )
    lines.append(
        f"Â_tb = {fmt_tr(A_hat_tb, 2)} | v(Â_tb) = {fmt_tr(v_A_hat_tb, 2)} | sh(Â_tb) = {fmt_tr(sh_A_hat_tb, 2)}"
    )
    lines.append(
        f"  [TRÖ — Rol Yapma (RPG) Tabakası (h = 3, N_3 = {fmt_int_tr(N3)}, n_3 = {fmt_int_tr(n3)}, f_3 = {fmt_tr(f3, 4)})]"
    )
    lines.append(
        f"  ȳ_3 = {fmt_tr(y_bar_3, 4)} | v(ȳ_3) = {fmt_tr(v_y_bar_3, 6)} | sh(ȳ_3) = {fmt_tr(sh_y_bar_3, 4)} | "
        f"%95 GA: [{fmt_tr(ci_y_bar_3[0], 4)} ; {fmt_tr(ci_y_bar_3[1], 4)}]"
    )
    lines.append(
        f"  Ŷ_3 = {fmt_tr(Y_hat_3, 2)} | v(Ŷ_3) = {fmt_tr(v_Y_hat_3, 2)} | sh(Ŷ_3) = {fmt_tr(sh_Y_hat_3, 2)} | "
        f"%95 GA: [{fmt_tr(ci_Y_hat_3[0], 2)} ; {fmt_tr(ci_Y_hat_3[1], 2)}]"
    )
    lines.append(
        f"  p_3 = {fmt_tr(p3, 6)} (a_3 = {fmt_int_tr(a3)}) | v(p_3) = {fmt_tr(v_p_3, 8)} | sh(p_3) = {fmt_tr(sh_p_3, 6)}"
    )
    lines.append(
        f"  Â_3 = {fmt_tr(A_hat_3, 2)} | v(Â_3) = {fmt_tr(v_A_hat_3, 2)} | sh(Â_3) = {fmt_tr(sh_A_hat_3, 2)}"
    )

    lines.append(f"\n[4] TEK TABAKADA BRÖ SONUÇLARI (SORU 4 — {target_stratum})")
    lines.append(
        f"N_yeni = {fmt_int_tr(N_yeni)} | Gerçek Ȳ = {fmt_tr(Y_bar_yeni, 4)} | Gerçek P = {fmt_tr(P_yeni, 6)} | "
        f"d = {fmt_tr(d_bro, 2)} | n_yeni = {fmt_int_tr(n_yeni)}"
    )
    lines.append(
        f"ȳ = {fmt_tr(y_bar_bro, 4)} | v(ȳ) = {fmt_tr(v_y_bar_bro, 6)} | sh = {fmt_tr(sh_y_bar_bro, 4)} | "
        f"%95 GA: [{fmt_tr(ci_y_bar_bro[0], 4)} ; {fmt_tr(ci_y_bar_bro[1], 4)}]"
    )
    lines.append(
        f"Ŷ = {fmt_tr(Y_hat_bro, 2)} | v(Ŷ) = {fmt_tr(v_Y_hat_bro, 2)} | sh = {fmt_tr(sh_Y_hat_bro, 2)} | "
        f"%95 GA: [{fmt_tr(ci_Y_hat_bro[0], 2)} ; {fmt_tr(ci_Y_hat_bro[1], 2)}]"
    )
    lines.append(
        f"p = {fmt_tr(p_bro, 6)} (a = {fmt_int_tr(a_bro)}) | v(p) = {fmt_tr(v_p_bro, 8)} | "
        f"sh(p) = {fmt_tr(sh_p_bro, 6)} | 1/(2n) = {fmt_tr(cont_corr, 6)} | "
        f"%95 GA: [{fmt_tr(ci_p_bro[0], 6)} ; {fmt_tr(ci_p_bro[1], 6)}]"
    )
    lines.append(
        f"Â = {fmt_tr(A_hat_bro, 2)} | v(Â) = {fmt_tr(v_A_hat_bro, 2)} | sh(Â) = {fmt_tr(sh_A_hat_bro, 2)}"
    )

    lines.append(f"\n[5] SİSTEMATİK ÖRNEKLEME k = 3, BAŞLANGIÇ = 2. BİRİM (SORU 5 — {target_stratum})")
    lines.append(
        f"N_yeni = {fmt_int_tr(N_yeni)} | k = {k_sis} | Başlangıç = (k+1)/2 = {start_unit} | n_sis = {fmt_int_tr(n_sis)}"
    )
    lines.append(f"ȳ_sis = {fmt_tr(y_bar_sis, 4)} | Ŷ_sis = {fmt_tr(Y_hat_sis, 2)}")
    means_str = " ; ".join(fmt_tr(x, 4) for x in possible_sis_means)
    lines.append(f"3 Örneklem Ortalamaları = ({means_str}) | E(ȳ_sis) = {fmt_tr(E_y_bar_sis, 4)}")
    lines.append(
        f"V(ȳ_sis) = {fmt_tr(V_sis_7_6, 6)} | SH(ȳ_sis) = {fmt_tr(SH_y_bar_sis, 4)}"
    )
    lines.append(
        f"V(Ŷ_sis) = {fmt_tr(V_Y_hat_sis, 2)} | SH(Ŷ_sis) = {fmt_tr(SH_Y_hat_sis, 2)}"
    )
    lines.append(
        f"S_iç^2 = {fmt_tr(S_ic_sq, 4)} vs S^2 = {fmt_tr(S_yeni_sq, 4)} | "
        f"ρ_iç = {fmt_tr(rho_ic, 6)} | V_BRÖ(n=378) = {fmt_tr(V_bro_equiv, 6)}"
    )

    out_text = "\n".join(lines)
    with open(OUTPUT_TXT, "w", encoding="utf-8") as f:
        f.write(out_text)

    print(out_text)
    print("\nTüm ders sunumu uyumlu analizler ve doğrulama kontrolleri tamamlandı.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--refresh", action="store_true", help="Ham veriyi yeniden indir")
    args = parser.parse_args()
    run_analysis(refresh=args.refresh)

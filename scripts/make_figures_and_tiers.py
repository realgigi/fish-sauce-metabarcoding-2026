"""
產出所有論文主圖 + 三層分析
=============================
Output → refinement_2026/figures/ 與更新 final_consolidated_v2.xlsx

Figures:
  Fig1 — Stacked bar: species by country (Top 15)
  Fig2A — PCoA (Bray-Curtis) 全數據
  Fig2B — PCoA (Bray-Curtis) Top 10
  Fig3  — Heatmap 保育/食安物種
  Fig4  — Top 10 per-sample 頻率 bar chart

Tiers:
  Tier A — ≥50 樣本 Top 10 出現 (泛亞洲核心)
  Tier B — 10-49 樣本 (次要核心)
  Tier C — <10 樣本 (國別特異/稀有)
"""
from __future__ import annotations

import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from matplotlib import rcParams
from matplotlib.colors import LinearSegmentedColormap
from openpyxl.styles import Font, PatternFill

# 自訂 heatmap colormap: 0 → 灰色 (masked)，非零 → 綠→黃→橘→紅
HEATMAP_CMAP = LinearSegmentedColormap.from_list(
    "gyor",
    ["#2ca02c", "#ffff33", "#ff7f00", "#d62728"],  # green → yellow → orange → red
)
HEATMAP_CMAP.set_bad(color="#dddddd")  # 0 值顯示為淺灰

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# 中文字型（Windows 一般預裝 Microsoft JhengHei）
try:
    rcParams["font.family"] = "Microsoft JhengHei"
except Exception:
    pass
rcParams["axes.unicode_minus"] = False
import warnings
warnings.filterwarnings("ignore")
import logging
logging.getLogger("matplotlib").setLevel(logging.ERROR)

ROOT = Path(__file__).resolve().parents[1]
FIG_DIR = ROOT / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)
XLSX = ROOT / "results" / "final" / "final_consolidated_v2.xlsx"

# 國家顯示代碼（投稿國際期刊用）
COUNTRY_CODE = {
    "泰國": "TH",
    "越南": "VN",
    "韓國": "KR",
    "台灣": "TW",
    "日本": "JP",
    "菲律賓": "PH",
}

# 形狀 (matplotlib markers)
COUNTRY_MARKER = {
    "泰國": "o",      # 圓
    "越南": "s",      # 方
    "韓國": "^",      # 上三角
    "台灣": "D",      # 菱形
    "日本": "v",      # 下三角
    "菲律賓": "P",    # 加號
}


def build_sample_alias(samples):
    """把 (sample_id, country) 轉成 {sample_id: TH1/VN1/...}"""
    alias = {}
    counters = {}
    # 按國家分組（保留原 sample_id 順序）
    grouped = defaultdict(list)
    for sid, c in samples:
        grouped[c].append(sid)
    for c, sids in grouped.items():
        code = COUNTRY_CODE.get(c, c)
        for i, sid in enumerate(sids, 1):
            alias[sid] = f"{code}{i}"
    return alias


# 顏色 (openpyxl 用無 # 的 aRGB/RGB hex；matplotlib 用有 # 的)
COLOR_STRONG = "D5E3D5"
COLOR_LIKELY = "FFF3CC"
COLOR_UNCERT = "F2F2F2"
COLOR_EXCL = "F4CCCC"


def load_data():
    """從 xlsx 讀全部 species × sample reads，回傳：
    samples: [(sample_id, country)]
    species_list: [sp1, sp2, ...]
    matrix: np.array shape (n_species, n_samples)
    """
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["by_sample"]
    rows = list(ws.iter_rows(values_only=True))

    country_row = rows[0]
    sample_row = rows[1]
    samples = list(zip(sample_row[1:-1], country_row[1:-1]))

    species_list = []
    data_rows = []
    for r in rows[2:]:
        sp = r[0]
        if sp in (None, ""):
            continue
        species_list.append(sp)
        data_rows.append([int(v or 0) for v in r[1:-1]])

    matrix = np.array(data_rows, dtype=float)
    return samples, species_list, matrix


def classify_species_by_evidence(species_list):
    """回傳 {species: 'STRONG'|'LIKELY'|'UNCERTAIN'|'Standard'}"""
    cls = {}
    for sp in species_list:
        if sp.endswith("†"):
            cls[sp] = "LIKELY"
        elif sp.endswith("_spp") or "_spp" in sp:
            cls[sp] = "UNCERTAIN"
        else:
            cls[sp] = "Standard"  # 可能是 STRONG 或單物種
    # 讀 ambiguous_inferences 找 STRONG
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["ambiguous_inferences"]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and len(r) >= 4 and r[2] == "STRONG":
            sp = r[3]
            if sp in cls and cls[sp] == "Standard":
                cls[sp] = "STRONG"
    return cls


def compute_per_sample_top10(matrix, species_list, samples):
    """對每個樣本找 Top 10 物種，回傳：
    sample_top10: list of lists (per sample's top 10 species)
    freq: Counter of species appearing in per-sample top 10
    """
    n_sp, n_samp = matrix.shape
    sample_top10 = []
    for j in range(n_samp):
        col = matrix[:, j]
        if col.sum() == 0:
            sample_top10.append([])
            continue
        top10_idx = np.argsort(-col)[:10]
        sp_list = [species_list[i] for i in top10_idx if col[i] > 0]
        sample_top10.append(sp_list)
    freq = Counter()
    for top in sample_top10:
        for sp in top:
            freq[sp] += 1
    return sample_top10, freq


def three_tier_classify(freq, n_samples=60):
    """Tier A: ≥50, B: 10-49, C: <10"""
    tiers = {}
    for sp, n in freq.items():
        if n >= 50:
            tiers[sp] = "A"
        elif n >= 10:
            tiers[sp] = "B"
        else:
            tiers[sp] = "C"
    return tiers


# ============================================================
# Figure 1 — Stacked bar by country (Top 15 + Others)
# ============================================================
def make_fig1(samples, species_list, matrix, evidence, top_n=15):
    countries = sorted(set(c for _, c in samples))
    # 按國家合併樣本 reads
    country_matrix = defaultdict(lambda: np.zeros(len(species_list)))
    for j, (_, c) in enumerate(samples):
        country_matrix[c] += matrix[:, j]

    # 全局 top N 物種
    global_total = matrix.sum(axis=1)
    top_idx = np.argsort(-global_total)[:top_n]
    top_species = [species_list[i] for i in top_idx]

    # 計算每國 % (with "Others")
    fig, ax = plt.subplots(figsize=(10, 7))
    bottom = np.zeros(len(countries))
    cmap = plt.get_cmap("tab20")

    # 順序：樣本數多的國家在前
    sample_count_per_country = Counter(c for _, c in samples)
    countries_ordered = sorted(countries, key=lambda c: -sample_count_per_country[c])

    for i, sp in enumerate(top_species):
        sp_idx = species_list.index(sp)
        pcts = []
        for c in countries_ordered:
            total = country_matrix[c].sum()
            pct = (country_matrix[c][sp_idx] / total * 100) if total > 0 else 0
            pcts.append(pct)
        label = sp.replace("_", " ")
        if len(label) > 28:
            label = label[:26] + "..."
        ax.bar(countries_ordered, pcts, bottom=bottom, label=label, color=cmap(i % 20))
        bottom += np.array(pcts)

    # Others
    others_pcts = [100 - b for b in bottom]
    ax.bar(countries_ordered, others_pcts, bottom=bottom, label="Others",
           color="lightgray", hatch="//", alpha=0.5)

    # 顯示樣本數
    x_labels = [f"{c}\n(n={sample_count_per_country[c]})" for c in countries_ordered]
    ax.set_xticks(range(len(countries_ordered)))
    ax.set_xticklabels(x_labels)
    ax.set_ylabel("Relative abundance (%)", fontsize=11)
    ax.set_title(f"Species composition by country (Top {top_n})", fontsize=12, fontweight="bold")
    ax.set_ylim(0, 105)
    ax.legend(loc="center left", bbox_to_anchor=(1.02, 0.5), fontsize=8)
    plt.tight_layout()
    out = FIG_DIR / "Fig1_species_by_country.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


# ============================================================
# Figure 2 — PCoA (Bray-Curtis), full vs Top 10
# ============================================================
def bray_curtis_matrix(M):
    """M: shape (n_samples, n_species). Return pairwise BC distance."""
    n = M.shape[0]
    D = np.zeros((n, n))
    for i in range(n):
        for j in range(i + 1, n):
            num = np.abs(M[i] - M[j]).sum()
            den = (M[i] + M[j]).sum()
            D[i, j] = D[j, i] = num / den if den > 0 else 0
    return D


def pcoa_coords(D):
    """Classical PCoA returning (coords, % var explained)"""
    n = D.shape[0]
    H = np.eye(n) - np.ones((n, n)) / n
    B = -0.5 * H @ (D ** 2) @ H
    eigvals, eigvecs = np.linalg.eigh(B)
    # 降序
    order = np.argsort(-eigvals)
    eigvals = eigvals[order]
    eigvecs = eigvecs[:, order]
    # 只取正 eigenvalues
    pos = eigvals > 1e-10
    coords = eigvecs[:, pos] * np.sqrt(eigvals[pos])
    total = eigvals[pos].sum()
    var_pct = eigvals[pos] / total * 100
    return coords, var_pct


def make_fig2_pcoa(samples, species_list, matrix, top_sp_set=None, title_suffix="", fname="Fig2A_PCoA_all.png"):
    # 樣本 × 物種 matrix (轉置 + 正規化 relative)
    n_sp, n_samp = matrix.shape
    if top_sp_set:
        keep_idx = [i for i, sp in enumerate(species_list) if sp in top_sp_set]
        M = matrix[keep_idx, :]
    else:
        M = matrix
    # 轉置: (n_samp, n_species)
    M_t = M.T
    # 移除全零樣本
    row_sum = M_t.sum(axis=1)
    valid = row_sum > 0
    M_v = M_t[valid]
    samples_v = [s for s, keep in zip(samples, valid) if keep]
    # relative
    M_rel = M_v / M_v.sum(axis=1, keepdims=True)

    D = bray_curtis_matrix(M_rel)
    coords, var_pct = pcoa_coords(D)

    fig, ax = plt.subplots(figsize=(9, 7))
    # 固定順序：主要產地在前
    country_order = ["泰國", "越南", "韓國", "台灣", "日本", "菲律賓"]
    countries = [c for c in country_order if c in set(cc for _, cc in samples_v)]
    color_map = {c: plt.cm.tab10(i) for i, c in enumerate(countries)}

    for c in countries:
        idx = [i for i, (_, cc) in enumerate(samples_v) if cc == c]
        if not idx:
            continue
        marker = COUNTRY_MARKER.get(c, "o")
        code = COUNTRY_CODE.get(c, c)
        ax.scatter(coords[idx, 0], coords[idx, 1],
                   label=f"{code} ({c}, n={len(idx)})", color=color_map[c],
                   marker=marker,
                   s=100, alpha=0.8, edgecolors="black", linewidths=0.7)

    ax.set_xlabel(f"PCoA 1 ({var_pct[0]:.1f}%)", fontsize=11)
    ax.set_ylabel(f"PCoA 2 ({var_pct[1]:.1f}%)", fontsize=11)
    ax.set_title(f"PCoA (Bray-Curtis) — {title_suffix}", fontsize=12, fontweight="bold")
    ax.axhline(0, color="gray", linewidth=0.5, linestyle="--")
    ax.axvline(0, color="gray", linewidth=0.5, linestyle="--")
    ax.legend(loc="best", fontsize=10, framealpha=0.9)
    plt.tight_layout()
    out = FIG_DIR / fname
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {fname}  (first 3 axes: {var_pct[:3]})")


# ============================================================
# Figure 3 — Heatmap 保育/食安物種
# ============================================================
def make_fig3_heatmap(samples, species_list, matrix, sample_alias=None):
    # 關注類群
    focus_patterns = [
        ("Alopias", "狐鯊科 (IUCN Vulnerable/Endangered)"),
        ("Carcharhinus", "真鯊科"),
        ("Sphyrna", "雙髻鯊科 (CITES II)"),
        ("Prionace", "鋸峰齒鯊"),
        ("Isurus", "鯖鯊 (CITES II)"),
        ("Squalus", "角鯊 (NT)"),
        ("Lagocephalus", "河豚 (TTX 毒素)"),
        ("Scomberomorus", "鰆/土魠"),
    ]
    focus_sps = []
    for pat, _ in focus_patterns:
        for sp in species_list:
            if sp.startswith(pat + "_") or sp == pat + "_spp":
                focus_sps.append(sp)
    if not focus_sps:
        print("  ⚠ 無 focus species，跳過 Fig3")
        return

    # 樣本按國家排序
    countries = sorted(set(c for _, c in samples))
    # 順序: 泰、越、菲、台、日、韓
    country_order = ["泰國", "越南", "菲律賓", "台灣", "日本", "韓國"]
    country_order = [c for c in country_order if c in countries]

    sorted_samples = []
    for c in country_order:
        for i, (sid, cc) in enumerate(samples):
            if cc == c:
                sorted_samples.append((i, sid, cc))

    sp_idx = [species_list.index(sp) for sp in focus_sps]
    sample_idx = [s[0] for s in sorted_samples]
    M = matrix[np.ix_(sp_idx, sample_idx)]

    # log10(reads+1); 0 值 mask 成灰色
    M_log = np.log10(M + 1)
    M_masked = np.ma.masked_where(M == 0, M_log)

    fig, ax = plt.subplots(figsize=(16, max(4, len(focus_sps) * 0.45)))
    im = ax.imshow(M_masked, aspect="auto", cmap=HEATMAP_CMAP)
    ax.set_yticks(range(len(focus_sps)))
    ax.set_yticklabels([sp.replace("_", " ") for sp in focus_sps], fontsize=9)

    # X: 用 alias (TH1, VN1, ...) 簡短易讀
    xticks = range(len(sorted_samples))
    if sample_alias:
        xlabels = [sample_alias.get(s[1], s[1]) for s in sorted_samples]
    else:
        xlabels = [s[1] for s in sorted_samples]
    ax.set_xticks(xticks)
    ax.set_xticklabels(xlabels, rotation=90, fontsize=7)

    # 國別分隔線
    prev_c = None
    for idx, (_, _, c) in enumerate(sorted_samples):
        if c != prev_c:
            ax.axvline(idx - 0.5, color="blue", linewidth=1)
            prev_c = c

    # 國別註解 (用 ISO code, 放在圖上方)
    country_positions = []
    prev_c = None
    start = 0
    for idx, (_, _, c) in enumerate(sorted_samples):
        if c != prev_c:
            if prev_c is not None:
                country_positions.append((start, idx - 1, prev_c))
            start = idx
            prev_c = c
    country_positions.append((start, len(sorted_samples) - 1, prev_c))
    for start, end, c in country_positions:
        mid = (start + end) / 2
        code = COUNTRY_CODE.get(c, c)
        ax.text(mid, -0.8, f"{code} ({c})", ha="center", va="bottom",
                fontsize=10, fontweight="bold")

    # title 放得高一點避免重疊
    fig.suptitle("Conservation & food-safety species detection (log10 reads)",
                 fontsize=12, fontweight="bold", y=0.98)

    plt.colorbar(im, ax=ax, shrink=0.7, label="log10(reads+1)", pad=0.02)
    # 調整留空給 suptitle 和國別註解
    plt.subplots_adjust(top=0.85, bottom=0.18, left=0.16, right=0.95)
    out = FIG_DIR / "Fig3_focus_heatmap.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


# ============================================================
# Figure 4 — Per-sample Top 10 frequency
# ============================================================
def make_fig4_freq(freq, tiers, evidence):
    items = freq.most_common(30)  # Top 30 by frequency
    names = [f"{sp.replace('_',' ')[:30]} ({tiers.get(sp,'?')})" for sp, _ in items]
    counts = [n for _, n in items]

    colors = []
    for sp, _ in items:
        e = evidence.get(sp, "Standard")
        if e == "STRONG":
            colors.append("#7EB26D")
        elif e == "LIKELY":
            colors.append("#EAB839")
        elif e == "UNCERTAIN":
            colors.append("#999999")
        else:
            colors.append("#5794F2")

    fig, ax = plt.subplots(figsize=(9, 10))
    y = range(len(items))
    ax.barh(y, counts, color=colors, edgecolor="black", linewidth=0.3)
    ax.set_yticks(y)
    ax.set_yticklabels(names, fontsize=9)
    ax.invert_yaxis()
    ax.set_xlabel("Number of samples with this species in Top 10", fontsize=10)
    ax.set_title("Per-sample Top 10 species frequency (out of 60 samples)\n"
                 "Tier A: ≥50 samples | Tier B: 10-49 | Tier C: <10", fontsize=11, fontweight="bold")

    # 分層線
    tierA_cut = sum(1 for _, n in items if n >= 50)
    tierB_cut = sum(1 for _, n in items if n >= 10)
    if tierA_cut > 0:
        ax.axhline(tierA_cut - 0.5, color="green", linestyle="--", linewidth=1)
    if tierB_cut > 0:
        ax.axhline(tierB_cut - 0.5, color="orange", linestyle="--", linewidth=1)

    # Legend for evidence colors
    from matplotlib.patches import Patch
    legend_handles = [
        Patch(facecolor="#7EB26D", label="STRONG (Tier1)"),
        Patch(facecolor="#EAB839", label="LIKELY (GBIF †)"),
        Patch(facecolor="#999999", label="UNCERTAIN (spp.)"),
        Patch(facecolor="#5794F2", label="Standard"),
    ]
    ax.legend(handles=legend_handles, loc="lower right", fontsize=9)
    plt.tight_layout()
    out = FIG_DIR / "Fig4_top10_frequency.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


# ============================================================
# Figure 5 — 國家內 Top 10 物種分布 (box + strip)
# ============================================================
def make_fig5_within_country_boxplot(samples, species_list, matrix, top_n=10):
    country_order = ["泰國", "越南", "韓國", "台灣", "日本", "菲律賓"]
    countries = [c for c in country_order if c in set(cc for _, cc in samples)]

    # 找全局 Top N 物種
    global_total = matrix.sum(axis=1)
    top_idx = np.argsort(-global_total)[:top_n]
    top_sps = [species_list[i] for i in top_idx]

    # 每個樣本轉 relative (%)
    sample_totals = matrix.sum(axis=0)
    rel = np.divide(matrix, sample_totals, out=np.zeros_like(matrix),
                     where=sample_totals > 0) * 100

    # 準備繪圖資料
    fig, axes = plt.subplots(2, 5, figsize=(18, 8), sharey=False)
    axes = axes.flatten()

    color_map = {c: plt.cm.tab10(i) for i, c in enumerate(countries)}

    for plot_idx, (sp_idx, sp) in enumerate(zip(top_idx, top_sps)):
        if plot_idx >= len(axes):
            break
        ax = axes[plot_idx]
        data_by_country = []
        labels = []
        for c in countries:
            sample_idx = [i for i, (_, cc) in enumerate(samples) if cc == c]
            values = rel[sp_idx, sample_idx]
            data_by_country.append(values)
            labels.append(f"{COUNTRY_CODE[c]}\n(n={len(sample_idx)})")

        # box plot
        bp = ax.boxplot(data_by_country, widths=0.6, patch_artist=True,
                        showfliers=False, medianprops=dict(color="black"))
        for patch, c in zip(bp["boxes"], countries):
            patch.set_facecolor(color_map[c])
            patch.set_alpha(0.4)

        # strip plot (抖動散點)
        for i, (c, values) in enumerate(zip(countries, data_by_country), 1):
            jitter = np.random.uniform(-0.15, 0.15, size=len(values))
            ax.scatter(np.ones(len(values)) * i + jitter, values,
                        color=color_map[c], s=18, alpha=0.7, edgecolors="black", linewidths=0.3)

        ax.set_xticks(range(1, len(countries) + 1))
        ax.set_xticklabels(labels, fontsize=8)
        ax.set_ylabel("% within sample", fontsize=8)
        sp_short = sp.replace("_", " ")
        if len(sp_short) > 26:
            sp_short = sp_short[:24] + "..."
        ax.set_title(sp_short, fontsize=9, fontweight="bold")
        ax.tick_params(axis='y', labelsize=8)

    # 關閉多餘
    for i in range(len(top_sps), len(axes)):
        axes[i].set_visible(False)

    fig.suptitle(f"Within-country variation of Top {top_n} species",
                 fontsize=13, fontweight="bold", y=1.0)
    plt.tight_layout()
    out = FIG_DIR / "Fig5_within_country_boxplot.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


# ============================================================
# Figure 6 — Sample-level heatmap (top species × 60 samples)
# ============================================================
def make_fig6_sample_heatmap(samples, species_list, matrix, sample_alias, top_n=15):
    # 全局 top N
    global_total = matrix.sum(axis=1)
    top_idx = np.argsort(-global_total)[:top_n]
    top_sps = [species_list[i] for i in top_idx]

    # 樣本按國家排序
    country_order = ["泰國", "越南", "韓國", "台灣", "日本", "菲律賓"]
    sorted_samples = []
    for c in country_order:
        for i, (sid, cc) in enumerate(samples):
            if cc == c:
                sorted_samples.append((i, sid, cc))

    sample_idx = [s[0] for s in sorted_samples]
    sample_totals = matrix.sum(axis=0)
    # relative (%) per sample
    M = np.divide(matrix, sample_totals, out=np.zeros_like(matrix),
                   where=sample_totals > 0) * 100
    M_sub = M[np.ix_(top_idx, sample_idx)]

    fig, ax = plt.subplots(figsize=(16, 7))
    # 0 → 灰, 非零 → 綠→黃→橘→紅
    M_sub_masked = np.ma.masked_where(M_sub == 0, M_sub)
    im = ax.imshow(M_sub_masked, aspect="auto", cmap=HEATMAP_CMAP, vmin=0, vmax=60)

    ax.set_yticks(range(len(top_sps)))
    ax.set_yticklabels([sp.replace("_", " ") for sp in top_sps], fontsize=9)

    xlabels = [sample_alias.get(s[1], s[1]) for s in sorted_samples]
    ax.set_xticks(range(len(sorted_samples)))
    ax.set_xticklabels(xlabels, rotation=90, fontsize=7)

    # 國別分隔線
    prev_c = None
    for idx, (_, _, c) in enumerate(sorted_samples):
        if c != prev_c:
            ax.axvline(idx - 0.5, color="cyan", linewidth=1)
            prev_c = c

    # 國別註解
    country_positions = []
    prev_c = None
    start = 0
    for idx, (_, _, c) in enumerate(sorted_samples):
        if c != prev_c:
            if prev_c is not None:
                country_positions.append((start, idx - 1, prev_c))
            start = idx
            prev_c = c
    country_positions.append((start, len(sorted_samples) - 1, prev_c))
    for start, end, c in country_positions:
        mid = (start + end) / 2
        code = COUNTRY_CODE.get(c, c)
        ax.text(mid, -0.7, f"{code}", ha="center", va="bottom",
                fontsize=11, fontweight="bold")

    fig.suptitle(f"Top {top_n} species × 60 samples (% within sample)",
                 fontsize=12, fontweight="bold", y=0.98)
    plt.colorbar(im, ax=ax, shrink=0.7, label="Relative abundance (%)", pad=0.02)
    plt.subplots_adjust(top=0.85, bottom=0.22, left=0.18, right=0.95)
    out = FIG_DIR / "Fig6_sample_heatmap.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


# ============================================================
# 統計 — 國家內 vs 國家間 beta-diversity
# ============================================================
def analyze_within_vs_between(samples, species_list, matrix):
    """計算 within-country vs between-country 的平均 Bray-Curtis 距離。"""
    # transpose to (n_samples, n_species) relative
    M_t = matrix.T
    rs = M_t.sum(axis=1)
    valid = rs > 0
    M_v = M_t[valid]
    samples_v = [s for s, keep in zip(samples, valid) if keep]
    M_rel = M_v / M_v.sum(axis=1, keepdims=True)

    D = bray_curtis_matrix(M_rel)

    # 分組
    countries = [c for _, c in samples_v]
    within = defaultdict(list)
    between = []
    n = len(samples_v)
    for i in range(n):
        for j in range(i + 1, n):
            d = D[i, j]
            if countries[i] == countries[j]:
                within[countries[i]].append(d)
            else:
                between.append(d)

    # 統計表
    out = FIG_DIR / "within_vs_between_BC.tsv"
    with open(out, "w", encoding="utf-8") as f:
        f.write("Group\tN_pairs\tMean_BC\tSD_BC\tMin\tMax\n")
        for c, vals in sorted(within.items()):
            if not vals:
                continue
            arr = np.array(vals)
            f.write(f"Within_{c}\t{len(vals)}\t{arr.mean():.3f}\t{arr.std():.3f}\t{arr.min():.3f}\t{arr.max():.3f}\n")
        arr = np.array(between)
        f.write(f"Between_countries\t{len(between)}\t{arr.mean():.3f}\t{arr.std():.3f}\t{arr.min():.3f}\t{arr.max():.3f}\n")

    # Box plot
    fig, ax = plt.subplots(figsize=(10, 6))
    country_order = ["泰國", "越南", "韓國", "台灣", "日本", "菲律賓"]
    data = []
    labels = []
    colors = []
    cmap = plt.cm.tab10
    for i, c in enumerate(country_order):
        if c in within and within[c]:
            data.append(within[c])
            labels.append(f"Within\n{COUNTRY_CODE.get(c, c)}\n(n={len(within[c])})")
            colors.append(cmap(i))
    data.append(between)
    labels.append(f"Between\ncountries\n(n={len(between)})")
    colors.append("gray")

    bp = ax.boxplot(data, widths=0.6, patch_artist=True,
                    showfliers=True, medianprops=dict(color="black"))
    for patch, col in zip(bp["boxes"], colors):
        patch.set_facecolor(col)
        patch.set_alpha(0.5)

    ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylabel("Bray-Curtis dissimilarity", fontsize=11)
    ax.set_title("Within-country vs Between-country β-diversity",
                 fontsize=12, fontweight="bold")
    plt.tight_layout()
    fig_out = FIG_DIR / "Fig7_within_vs_between.png"
    plt.savefig(fig_out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {fig_out.name}  與 {out.name}")


# ============================================================
# 更新 xlsx：加入 three_tier_summary sheet
# ============================================================
def update_xlsx_tiers(freq, tiers, evidence, samples):
    wb = openpyxl.load_workbook(XLSX)
    # 移除舊的 tier sheet (若存在)
    if "three_tier_summary" in wb.sheetnames:
        del wb["three_tier_summary"]

    ws = wb.create_sheet("three_tier_summary", 0)  # 放在第一個
    ws.append(["三層物種分析（per-sample Top 10 聯集）"])
    ws[1][0].font = Font(bold=True, size=13)
    ws.append([f"說明：{len(freq)} 個物種在 60 樣本中至少一次進入該樣本的 Top 10"])
    ws[2][0].font = Font(italic=True)
    ws.append([])

    # Tier A
    ws.append(["Tier A — 泛亞洲核心 (≥50 樣本)", ""])
    ws[ws.max_row][0].font = Font(bold=True, size=12, color="2A6B2A")
    ws.append(["Species", "Samples in Top10", "Evidence"])
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="BDD7EE")
    for sp, n in sorted([(sp, n) for sp, n in freq.items() if n >= 50], key=lambda x: -x[1]):
        e = evidence.get(sp, "Standard")
        ws.append([sp, n, e])
        row_idx = ws.max_row
        fill = {"STRONG": COLOR_STRONG, "LIKELY": COLOR_LIKELY, "UNCERTAIN": COLOR_UNCERT}.get(e)
        if fill:
            for c in ws[row_idx]:
                c.fill = PatternFill("solid", fgColor=fill)
    ws.append([])

    # Tier B
    ws.append(["Tier B — 次要核心 (10-49 樣本)", ""])
    ws[ws.max_row][0].font = Font(bold=True, size=12, color="B07A00")
    ws.append(["Species", "Samples in Top10", "Evidence"])
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="BDD7EE")
    for sp, n in sorted([(sp, n) for sp, n in freq.items() if 10 <= n < 50], key=lambda x: -x[1]):
        e = evidence.get(sp, "Standard")
        ws.append([sp, n, e])
        row_idx = ws.max_row
        fill = {"STRONG": COLOR_STRONG, "LIKELY": COLOR_LIKELY, "UNCERTAIN": COLOR_UNCERT}.get(e)
        if fill:
            for c in ws[row_idx]:
                c.fill = PatternFill("solid", fgColor=fill)
    ws.append([])

    # Tier C
    ws.append(["Tier C — 國別特異/稀有 (<10 樣本)", ""])
    ws[ws.max_row][0].font = Font(bold=True, size=12, color="7A3B3B")
    ws.append(["Species", "Samples in Top10", "Evidence"])
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="BDD7EE")
    for sp, n in sorted([(sp, n) for sp, n in freq.items() if n < 10], key=lambda x: -x[1]):
        e = evidence.get(sp, "Standard")
        ws.append([sp, n, e])
        row_idx = ws.max_row
        fill = {"STRONG": COLOR_STRONG, "LIKELY": COLOR_LIKELY, "UNCERTAIN": COLOR_UNCERT}.get(e)
        if fill:
            for c in ws[row_idx]:
                c.fill = PatternFill("solid", fgColor=fill)

    # 欄寬
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 20

    wb.save(XLSX)
    print(f"  更新 xlsx: three_tier_summary sheet")


def main():
    print("=== 載入資料 ===")
    samples, species_list, matrix = load_data()
    print(f"  {len(samples)} 樣本, {len(species_list)} 物種")

    print("\n=== 計算 per-sample Top 10 ===")
    sample_top10, freq = compute_per_sample_top10(matrix, species_list, samples)
    print(f"  聯集物種: {len(freq)}")
    tiers = three_tier_classify(freq)
    print(f"  Tier A: {sum(1 for t in tiers.values() if t == 'A')}")
    print(f"  Tier B: {sum(1 for t in tiers.values() if t == 'B')}")
    print(f"  Tier C: {sum(1 for t in tiers.values() if t == 'C')}")

    evidence = classify_species_by_evidence(species_list)

    print("\n=== 圖表產出 ===")
    make_fig1(samples, species_list, matrix, evidence, top_n=15)

    # Top 10 set = Tier A + B
    top10_set = set(sp for sp, t in tiers.items() if t in ("A", "B"))
    make_fig2_pcoa(samples, species_list, matrix, None,
                    title_suffix=f"All {len(species_list)} species",
                    fname="Fig2A_PCoA_all.png")
    make_fig2_pcoa(samples, species_list, matrix, top10_set,
                    title_suffix=f"Tier A+B ({len(top10_set)} species)",
                    fname="Fig2B_PCoA_tier_AB.png")

    sample_alias = build_sample_alias(samples)
    # 匯出對照表
    alias_path = FIG_DIR / "sample_alias_table.tsv"
    with open(alias_path, "w", encoding="utf-8") as f:
        f.write("internal_id\talias\tcountry\n")
        for sid, c in samples:
            f.write(f"{sid}\t{sample_alias[sid]}\t{c}\n")
    print(f"  寫: {alias_path.name}")
    make_fig3_heatmap(samples, species_list, matrix, sample_alias)
    make_fig4_freq(freq, tiers, evidence)
    make_fig5_within_country_boxplot(samples, species_list, matrix, top_n=10)
    make_fig6_sample_heatmap(samples, species_list, matrix, sample_alias, top_n=15)
    analyze_within_vs_between(samples, species_list, matrix)

    print("\n=== 更新 xlsx ===")
    update_xlsx_tiers(freq, tiers, evidence, samples)

    print(f"\n全部完成！輸出在 {FIG_DIR} 與 {XLSX}")


if __name__ == "__main__":
    main()

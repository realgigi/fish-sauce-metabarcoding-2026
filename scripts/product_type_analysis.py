"""
按「宣稱原料類型」重新分析國家內樣本變異
======================================
韓國樣本刻意包含多種原料（鮪/玉筋魚/鯷魚/白帶魚）→ 高國內差異
實際上是「產品類型差異」而非「製程批次變異」。

本腳本:
1. 讀 Excel 樣本編號 的「魚露」欄位抽取產品類型 (鮪魚/玉筋魚/鯷魚/白帶魚/泛魚露/蝦油/鰹魚)
2. 對每個 (國家 × 類型) group 計算 within-type BC
3. 對比「原國家內 BC」 vs 「類型內 BC」
4. 輸出：
   - Fig8: 各 (國家×類型) group 的 within-type BC boxplot
   - 對照表 sample_by_product_type.tsv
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

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

try:
    rcParams["font.family"] = "Microsoft JhengHei"
except Exception:
    pass
rcParams["axes.unicode_minus"] = False
import warnings; warnings.filterwarnings("ignore")
import logging; logging.getLogger("matplotlib").setLevel(logging.ERROR)

ROOT = Path(__file__).resolve().parents[1]
PROJECT = ROOT.parent
FIG_DIR = ROOT / "figures"
XLSX = ROOT / "results" / "final" / "final_consolidated_v2.xlsx"
EXCEL = PROJECT / "魚露清單3 (2).xlsx"

COUNTRY_CODE = {
    "泰國": "TH", "越南": "VN", "韓國": "KR",
    "台灣": "TW", "日本": "JP", "菲律賓": "PH",
}


def classify_product_type(name: str) -> str:
    """從產品名判斷類型"""
    if not name:
        return "Unknown"
    n = name
    # 蝦油
    if "蝦油" in n:
        return "Shrimp oil"
    # 鮪魚/金槍魚
    if any(k in n for k in ["鮪魚", "金槍魚"]):
        return "Tuna"
    # 玉筋魚
    if "玉筋魚" in n:
        return "Sand lance"
    # 白帶魚
    if "白帶魚" in n:
        return "Cutlassfish"
    # 鯷魚
    if "鯷" in n:
        return "Anchovy-labeled"
    # 鰹魚（台灣有）
    if "鰹" in n:
        return "Bonito"
    # 日本魚醬油
    if "味露" in n or "味滋康" in n:
        return "Fish soy sauce"
    # 芭拉（泰式發酵魚醬）
    if "芭拉" in n or "芭" in n:
        return "Pla ra paste"
    # 其他一般魚露
    return "Generic fish sauce"


def load_sample_metadata():
    """回傳 {alias: (country, product_type, internal_id)}"""
    wb = openpyxl.load_workbook(EXCEL, data_only=True)
    ws = wb["樣本編號"]

    # {內部代號 1-60 → (product_name, country)}
    code_to_meta = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 3:
            continue
        name = row[0]
        raw_code = row[1]
        country = row[2]
        if raw_code is None or country is None or country == "產地":
            continue
        m = re.match(r"^\s*(\d+)", str(raw_code))
        if not m:
            continue
        code = int(m.group(1))
        code_to_meta[code] = (str(name or ""), str(country).strip())

    # 轉成 A1-A30/B1-B30
    sample_meta = {}
    for code, (name, country) in code_to_meta.items():
        ptype = classify_product_type(name)
        if 1 <= code <= 30:
            internal = f"FS1/A{code}"
            alias = f"{COUNTRY_CODE.get(country, country)}{code}"
        elif 31 <= code <= 60:
            internal = f"FS2/B{code - 30}"
            alias = f"{COUNTRY_CODE.get(country, country)}{code}"
        else:
            continue
        sample_meta[internal] = {
            "country": country, "product_type": ptype, "product_name": name
        }
    return sample_meta


def bray_curtis_matrix(M):
    n = M.shape[0]
    D = np.zeros((n, n))
    for i in range(n):
        for j in range(i + 1, n):
            num = np.abs(M[i] - M[j]).sum()
            den = (M[i] + M[j]).sum()
            D[i, j] = D[j, i] = num / den if den > 0 else 0
    return D


def main():
    print("=== 讀 metadata ===")
    sample_meta = load_sample_metadata()

    # 讀 by_sample matrix
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["by_sample"]
    rows = list(ws.iter_rows(values_only=True))
    sample_row = rows[1]
    sample_ids = list(sample_row[1:-1])

    species_list = []
    data_rows = []
    for r in rows[2:]:
        sp = r[0]
        if sp in (None, ""):
            continue
        species_list.append(sp)
        data_rows.append([int(v or 0) for v in r[1:-1]])
    matrix = np.array(data_rows, dtype=float)

    # 樣本類型表
    type_count_by_country = defaultdict(lambda: Counter())
    for sid in sample_ids:
        m = sample_meta.get(sid)
        if m:
            type_count_by_country[m["country"]][m["product_type"]] += 1

    print("\n=== 各國內產品類型分布 ===")
    for c in ["泰國", "越南", "韓國", "台灣", "日本", "菲律賓"]:
        types = type_count_by_country.get(c, Counter())
        print(f"  {c}: " + ", ".join(f"{t}={n}" for t, n in types.most_common()))

    # === 計算 within-type BC 距離 ===
    # 先相對化 sample reads
    M_t = matrix.T  # (n_samp, n_species)
    rs = M_t.sum(axis=1)
    valid = rs > 0
    M_rel = np.zeros_like(M_t, dtype=float)
    M_rel[valid] = M_t[valid] / rs[valid].reshape(-1, 1)
    D = bray_curtis_matrix(M_rel)

    # 分組: (country, type)
    group_pairs = defaultdict(list)
    within_type = defaultdict(list)
    within_country_cross_type = defaultdict(list)
    n = len(sample_ids)
    for i in range(n):
        mi = sample_meta.get(sample_ids[i])
        if not mi: continue
        for j in range(i + 1, n):
            mj = sample_meta.get(sample_ids[j])
            if not mj: continue
            d = D[i, j]
            if mi["country"] == mj["country"]:
                if mi["product_type"] == mj["product_type"]:
                    within_type[(mi["country"], mi["product_type"])].append(d)
                else:
                    within_country_cross_type[mi["country"]].append(d)

    print("\n=== Within-product-type BC (各國 × 類型) ===")
    rows_out = []
    for (c, t), vals in sorted(within_type.items()):
        if len(vals) < 1: continue
        arr = np.array(vals)
        print(f"  {c} × {t}: n={len(vals)}, mean BC={arr.mean():.3f} (SD={arr.std():.3f})")
        rows_out.append((c, t, len(vals), arr.mean(), arr.std()))

    print("\n=== 同國跨類型 BC ===")
    for c, vals in sorted(within_country_cross_type.items()):
        if not vals: continue
        arr = np.array(vals)
        print(f"  {c} (cross-type): n={len(vals)}, mean BC={arr.mean():.3f}")

    # 輸出 TSV
    tsv = FIG_DIR / "within_type_vs_cross_type.tsv"
    with open(tsv, "w", encoding="utf-8") as f:
        f.write("Group\tSubgroup\tN_pairs\tMean_BC\tSD_BC\n")
        for c, t, n_p, mean_bc, sd in rows_out:
            f.write(f"Within_{COUNTRY_CODE.get(c,c)}_{t}\t{t}\t{n_p}\t{mean_bc:.4f}\t{sd:.4f}\n")
        for c, vals in sorted(within_country_cross_type.items()):
            if vals:
                arr = np.array(vals)
                f.write(f"CrossType_within_{COUNTRY_CODE.get(c,c)}\tmixed_types\t{len(vals)}\t{arr.mean():.4f}\t{arr.std():.4f}\n")
    print(f"\n  寫: {tsv}")

    # 樣本類型對照
    alias_tsv = FIG_DIR / "sample_product_type.tsv"
    with open(alias_tsv, "w", encoding="utf-8") as f:
        f.write("internal_id\tcountry\tproduct_type\tproduct_name_hash\n")
        for sid, meta in sorted(sample_meta.items()):
            # 不揭露品牌，只放 type
            name_hash = meta["product_name"][:4] + "***"
            f.write(f"{sid}\t{meta['country']}\t{meta['product_type']}\t{name_hash}\n")
    print(f"  寫: {alias_tsv}")

    # === Figure 8: within-type vs cross-type boxplot (focus on Korea) ===
    fig, axes = plt.subplots(1, 2, figsize=(14, 6))

    # 左: Korea within-type breakdown
    ax = axes[0]
    korea_types = type_count_by_country.get("韓國", Counter())
    data_plot = []
    labels = []
    for t, n_s in korea_types.most_common():
        vals = within_type.get(("韓國", t), [])
        if vals:
            data_plot.append(vals)
            labels.append(f"{t}\n(n={n_s} samples,\n{len(vals)} pairs)")
    # 再加 cross-type
    if within_country_cross_type.get("韓國"):
        data_plot.append(within_country_cross_type["韓國"])
        labels.append(f"Cross-type\n(n={len(within_country_cross_type['韓國'])} pairs)")

    if data_plot:
        bp = ax.boxplot(data_plot, widths=0.6, patch_artist=True,
                         showfliers=True, medianprops=dict(color="black"))
        cmap = plt.cm.Set2
        for i, patch in enumerate(bp["boxes"][:-1]):
            patch.set_facecolor(cmap(i))
            patch.set_alpha(0.6)
        if len(bp["boxes"]) > 0:
            bp["boxes"][-1].set_facecolor("gray")
            bp["boxes"][-1].set_alpha(0.5)

        ax.set_xticklabels(labels, fontsize=8)
        ax.set_ylabel("Bray-Curtis dissimilarity", fontsize=11)
        ax.set_title("Korea: Within-product-type vs Cross-type\n(Korean 'high diversity' is product-type driven)",
                     fontsize=11, fontweight="bold")

    # 右: 各國 within-type BC 綜合 (取有 ≥3 pairs 的 group)
    ax = axes[1]
    data_plot = []
    labels = []
    for (c, t), vals in sorted(within_type.items(), key=lambda x: x[0][0]):
        if len(vals) < 3:
            continue
        data_plot.append(vals)
        labels.append(f"{COUNTRY_CODE.get(c, c)}-\n{t}\n(p={len(vals)})")

    if data_plot:
        bp = ax.boxplot(data_plot, widths=0.6, patch_artist=True,
                         showfliers=False, medianprops=dict(color="black"))
        cmap = plt.cm.tab20
        for i, patch in enumerate(bp["boxes"]):
            patch.set_facecolor(cmap(i % 20))
            patch.set_alpha(0.6)
        ax.set_xticklabels(labels, fontsize=8, rotation=0)
        ax.set_ylabel("Bray-Curtis dissimilarity", fontsize=11)
        ax.set_title("Within-product-type BC across countries\n(real batch variability)",
                     fontsize=11, fontweight="bold")

    plt.tight_layout()
    out = FIG_DIR / "Fig8_within_type_vs_cross_type.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


if __name__ == "__main__":
    main()

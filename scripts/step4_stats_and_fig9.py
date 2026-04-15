"""
Step 4 + Step 5 新增圖：
1. PERMANOVA (country + product_type) on core fish-sauce subset
2. betadisper (homogeneity of dispersion)
3. Fig 9: label concordance stacked bar
4. Table with ambiguous-pair evidence ladder
"""
from __future__ import annotations

import sys, json
from pathlib import Path
from collections import defaultdict, Counter
import numpy as np
import openpyxl
import matplotlib.pyplot as plt
from matplotlib import rcParams
from matplotlib.colors import LinearSegmentedColormap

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
FIG_DIR = ROOT / "figures"
XLSX = ROOT / "results" / "final" / "final_consolidated_v2.xlsx"
META = ROOT / "results" / "final" / "sample_metadata_v3.tsv"
CONCORD = ROOT / "results" / "final" / "label_concordance.tsv"

RNG = np.random.default_rng(42)
N_PERM = 999

COUNTRY_CODE = {"泰國":"TH","越南":"VN","韓國":"KR","台灣":"TW","日本":"JP","菲律賓":"PH"}


def load_tsv(p):
    with open(p, encoding="utf-8") as f:
        header = f.readline().rstrip().split("\t")
        rows = [dict(zip(header, line.rstrip().split("\t"))) for line in f]
    return rows


def load_by_sample():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["by_sample"]
    rows = list(ws.iter_rows(values_only=True))
    sample_ids = list(rows[1][1:-1])
    species = []
    data = []
    for r in rows[2:]:
        sp = r[0]
        if not sp: continue
        species.append(sp)
        data.append([int(v or 0) for v in r[1:-1]])
    M = np.array(data, dtype=float)  # (n_sp, n_samp)
    return sample_ids, species, M


def bray_curtis(M):
    """M: (n_samp, n_features) relative abundance"""
    n = M.shape[0]
    D = np.zeros((n, n))
    for i in range(n):
        for j in range(i + 1, n):
            num = np.abs(M[i] - M[j]).sum()
            den = (M[i] + M[j]).sum()
            D[i, j] = D[j, i] = num / den if den > 0 else 0
    return D


def permanova(D, groups, n_perm=999, rng=None):
    """Anderson 2001 pseudo-F + permutation p"""
    rng = rng or np.random.default_rng()
    groups = np.asarray(groups)
    n = len(groups)
    if len(D) != n:
        raise ValueError("D size mismatch")

    def pseudo_F(g):
        uniq = np.unique(g)
        a = len(uniq)
        # total SS
        SS_T = (D ** 2).sum() / (2 * n)
        # within SS
        SS_W = 0.0
        for u in uniq:
            idx = np.where(g == u)[0]
            if len(idx) < 2: continue
            sub = D[np.ix_(idx, idx)]
            SS_W += (sub ** 2).sum() / (2 * len(idx))
        SS_A = SS_T - SS_W
        if SS_W <= 0 or a <= 1: return 0.0
        F = (SS_A / (a - 1)) / (SS_W / (n - a))
        return F

    F_obs = pseudo_F(groups)
    count = 0
    for _ in range(n_perm):
        perm = rng.permutation(groups)
        F_p = pseudo_F(perm)
        if F_p >= F_obs: count += 1
    p = (count + 1) / (n_perm + 1)
    return F_obs, p


def betadisper(D, groups, n_perm=999, rng=None):
    """Centroid distances + F-test on within-group spread"""
    rng = rng or np.random.default_rng()
    groups = np.asarray(groups)
    uniq = np.unique(groups)
    # 近似：對每個 group 取其樣本間平均 distance 作 dispersion proxy
    disp_obs = {}
    all_vals = []
    for u in uniq:
        idx = np.where(groups == u)[0]
        if len(idx) < 2:
            disp_obs[u] = np.nan
            continue
        sub = D[np.ix_(idx, idx)]
        vals = sub[np.triu_indices(len(idx), k=1)]
        disp_obs[u] = vals.mean()
        all_vals.append((u, vals))
    # ANOVA on dispersion values (permutation test)
    # 合成 vec + group vec
    vec = np.concatenate([v for _, v in all_vals])
    g_vec = np.concatenate([[u] * len(v) for u, v in all_vals])
    grand = vec.mean()
    SS_between = sum(len(v) * (v.mean() - grand) ** 2 for _, v in all_vals)
    SS_within = sum(((v - v.mean()) ** 2).sum() for _, v in all_vals)
    k = len(all_vals); n = len(vec)
    if SS_within <= 0 or k <= 1: return disp_obs, 0.0, 1.0
    F_obs = (SS_between / (k - 1)) / (SS_within / (n - k))
    # permutation
    count = 0
    for _ in range(n_perm):
        perm_vec = rng.permutation(vec)
        parts = []
        idx_cur = 0
        for u, v in all_vals:
            parts.append((u, perm_vec[idx_cur:idx_cur + len(v)]))
            idx_cur += len(v)
        SSb = sum(len(v) * (v.mean() - grand) ** 2 for _, v in parts)
        SSw = sum(((v - v.mean()) ** 2).sum() for _, v in parts)
        if SSw <= 0: continue
        F_p = (SSb / (k - 1)) / (SSw / (n - k))
        if F_p >= F_obs: count += 1
    p = (count + 1) / (n_perm + 1)
    return disp_obs, F_obs, p


def main():
    meta_rows = load_tsv(META)
    concord_rows = load_tsv(CONCORD)
    meta_by_intern = {r["internal_id"]: r for r in meta_rows}

    sample_ids, species, M = load_by_sample()
    # 只保留 core fish sauce subset
    keep_idx = []
    keep_meta = []
    for i, sid in enumerate(sample_ids):
        m = meta_by_intern.get(sid)
        if m and m["in_core_fish_sauce_subset"] == "Y":
            keep_idx.append(i)
            keep_meta.append(m)
    print(f"Core subset: {len(keep_idx)} 樣本 (排除 {len(sample_ids)-len(keep_idx)} "
          f"= shrimp oil + pla ra + mentsuyu)")

    M_core = M[:, keep_idx]  # (n_sp, n_core)
    # transpose to (n_samp, n_sp) and relativise
    M_T = M_core.T
    totals = M_T.sum(axis=1)
    valid = totals > 0
    M_rel = np.zeros_like(M_T, dtype=float)
    M_rel[valid] = M_T[valid] / totals[valid, None]

    D = bray_curtis(M_rel)
    countries = np.array([m["country_iso"] for m in keep_meta])
    labels_kind = np.array([m["label_category"] for m in keep_meta])

    # ========= PERMANOVA =========
    print("\n=== PERMANOVA (Bray-Curtis) ===")
    # country
    # 限於 n >= 3 的群
    c_cnt = Counter(countries)
    ok_c = {c for c, n in c_cnt.items() if n >= 3}
    mask_c = np.array([c in ok_c for c in countries])
    D_c = D[np.ix_(mask_c, mask_c)]
    F_c, p_c = permanova(D_c, countries[mask_c], n_perm=N_PERM, rng=RNG)
    print(f"  country effect (n={mask_c.sum()}, groups={sorted(ok_c)}): "
          f"pseudo-F = {F_c:.3f}, p = {p_c:.4f}")

    # label_category (species_named vs generic)
    F_l, p_l = permanova(D, labels_kind, n_perm=N_PERM, rng=RNG)
    print(f"  label_category (species_named vs generic): "
          f"pseudo-F = {F_l:.3f}, p = {p_l:.4f}")

    # ========= betadisper =========
    print("\n=== betadisper (within-country dispersion) ===")
    disp, F_d, p_d = betadisper(D_c, countries[mask_c], n_perm=N_PERM, rng=RNG)
    for k, v in disp.items():
        print(f"  {k}: mean within-group BC = {v:.3f}")
    print(f"  homogeneity-of-dispersion F = {F_d:.3f}, p = {p_d:.4f}")

    # ========= Korean product-type PERMANOVA =========
    # 針對韓國做 within-country 檢定：product_type 是否顯著分群
    # 抽取韓國樣本並用原始產品名映射 product_type
    from product_type_analysis import classify_product_type  # 重用
    kr_meta = [m for m in keep_meta if m["country"] == "韓國"]
    kr_idx = [i for i, m in enumerate(keep_meta) if m["country"] == "韓國"]
    kr_types = np.array([classify_product_type(m["name_original"]) for m in kr_meta])
    D_kr = D[np.ix_(kr_idx, kr_idx)]
    # 限於 n>=2 types
    t_cnt = Counter(kr_types)
    ok_t = {t for t, n in t_cnt.items() if n >= 2}
    mask_t = np.array([t in ok_t for t in kr_types])
    D_kr2 = D_kr[np.ix_(mask_t, mask_t)]
    F_kt, p_kt = permanova(D_kr2, kr_types[mask_t], n_perm=N_PERM, rng=RNG)
    print(f"\n=== PERMANOVA within-Korea product_type (n={mask_t.sum()}) ===")
    print(f"  types: {sorted(ok_t)}")
    print(f"  pseudo-F = {F_kt:.3f}, p = {p_kt:.4f}")

    # ========= 輸出結果表 =========
    out_stats = ROOT / "results" / "final" / "permanova_results.tsv"
    with open(out_stats, "w", encoding="utf-8") as f:
        f.write("test\tn\tpseudo_F\tp_value\tnotes\n")
        f.write(f"country (core subset)\t{mask_c.sum()}\t{F_c:.3f}\t{p_c:.4f}\t"
                f"{sorted(ok_c)}\n")
        f.write(f"label_category\t{len(keep_meta)}\t{F_l:.3f}\t{p_l:.4f}\t"
                f"species_named vs generic\n")
        f.write(f"betadisper (country)\t{mask_c.sum()}\t{F_d:.3f}\t{p_d:.4f}\t"
                f"homogeneity of dispersion\n")
        f.write(f"Korean product_type\t{mask_t.sum()}\t{F_kt:.3f}\t{p_kt:.4f}\t"
                f"{sorted(ok_t)}\n")
    print(f"\n寫: {out_stats}")

    # ========= Fig 9: Label concordance stacked bar =========
    categories = ["Concordant", "PartialConcordant", "UndeclaredDominant",
                  "NonSpecificLabel", "NotFishProduct",
                  "PlaRa_NotAssessed", "Mentsuyu_NotAssessed"]
    colors = {
        "Concordant": "#2ca02c",
        "PartialConcordant": "#ffd92f",
        "UndeclaredDominant": "#d62728",
        "NonSpecificLabel": "#7f7f7f",
        "NotFishProduct": "#8c564b",
        "PlaRa_NotAssessed": "#c8c8c8",
        "Mentsuyu_NotAssessed": "#a0a0a0",
    }
    # count by country
    by_c = defaultdict(lambda: Counter())
    for r in concord_rows:
        by_c[r["country"]][r["concordance_category"]] += 1

    ordered_c = ["韓國", "台灣", "越南", "泰國", "日本", "菲律賓"]
    ordered_c = [c for c in ordered_c if c in by_c]

    fig, ax = plt.subplots(figsize=(10, 5.5))
    bottoms = np.zeros(len(ordered_c))
    for cat in categories:
        vals = np.array([by_c[c][cat] for c in ordered_c], dtype=float)
        if vals.sum() == 0: continue
        ax.bar([COUNTRY_CODE.get(c, c) + f"\n(n={sum(by_c[c].values())})"
                for c in ordered_c],
               vals, bottom=bottoms, color=colors[cat],
               label=cat.replace("_", " "), edgecolor="white", linewidth=0.5)
        bottoms += vals

    ax.set_ylabel("Number of samples", fontsize=11)
    ax.set_title("Label concordance analysis across 60 commercial fish sauce samples",
                  fontsize=12, fontweight="bold")
    ax.legend(loc="upper right", fontsize=9, framealpha=0.9)
    ax.grid(axis="y", linestyle="--", alpha=0.3)
    plt.tight_layout()
    out = FIG_DIR / "Fig9_label_concordance.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"寫: {out.name}")

    # ========= Fig 10: Shark / conservation taxa per sample =========
    conservation_patterns = ["Alopias", "Carcharhinus", "Sphyrna", "Prionace",
                              "Isurus", "Squalus", "Galeocerdo", "Lagocephalus",
                              "Tetrapturus", "Istiophorus", "Makaira"]
    sp_flags = []
    for sp in species:
        for pat in conservation_patterns:
            if sp.startswith(pat + "_") or sp == pat + "_spp":
                sp_flags.append(sp)
                break
    if not sp_flags:
        print("  ⚠ 無 conservation taxa")
    else:
        idxs = [species.index(sp) for sp in sp_flags]
        # 只算每樣本 %, focus 全 60
        tot_all = M.sum(axis=0)
        rel_all = np.divide(M, tot_all, out=np.zeros_like(M), where=tot_all > 0) * 100
        sub = rel_all[idxs]  # (n_flag, n_samp)

        # 找出任何樣本含 >0.5% 的 taxon
        mask_sp = sub.max(axis=1) >= 0.5
        show_sp = [sp_flags[i] for i in range(len(sp_flags)) if mask_sp[i]]
        show_mat = sub[mask_sp]

        # 找出任何 sample 含任何 conservation taxa >0.5%
        sam_flag = show_mat.max(axis=0) >= 0.5
        show_sam = [(sample_ids[i], meta_by_intern.get(sample_ids[i], {}).get("code",""),
                      meta_by_intern.get(sample_ids[i], {}).get("country_iso",""))
                     for i in range(len(sample_ids)) if sam_flag[i]]
        show_mat2 = show_mat[:, sam_flag]

        if show_mat2.size == 0:
            print("  無符合 >0.5% conservation taxa")
        else:
            HEATMAP_CMAP = LinearSegmentedColormap.from_list(
                "gyor", ["#2ca02c","#ffff33","#ff7f00","#d62728"])
            HEATMAP_CMAP.set_bad(color="#dddddd")
            masked = np.ma.masked_where(show_mat2 == 0, show_mat2)

            fig, ax = plt.subplots(figsize=(max(8, len(show_sam)*0.4),
                                             max(3, len(show_sp)*0.4)))
            im = ax.imshow(masked, aspect="auto", cmap=HEATMAP_CMAP, vmin=0, vmax=30)
            ax.set_yticks(range(len(show_sp)))
            ax.set_yticklabels([s.replace("_", " ") for s in show_sp], fontsize=9)
            xlabels = [f"{ciso}#{code}" for (_, code, ciso) in show_sam]
            ax.set_xticks(range(len(show_sam)))
            ax.set_xticklabels(xlabels, rotation=90, fontsize=8)
            ax.set_title("Conservation/food-safety taxa detection "
                         "(shark, pufferfish, billfish) in samples with ≥0.5% relative reads",
                          fontsize=11, fontweight="bold")
            cbar = plt.colorbar(im, ax=ax, pad=0.02, shrink=0.8)
            cbar.set_label("Relative abundance (%)", fontsize=9)
            plt.tight_layout()
            out = FIG_DIR / "Fig10_conservation_taxa.png"
            plt.savefig(out, dpi=200, bbox_inches="tight")
            plt.close()
            print(f"寫: {out.name}")


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).parent))
    main()

"""
v5 圖表重新設計：以「三組產品類型」為主視覺
============================================
Fig 1: 三組 × top-15 taxa 堆疊
Fig 2: 泛魚露組 PCoA (依國家著色)
Fig 3: 特定物種組內 top taxa 熱圖 (依宣稱類別分群)
Fig 4: concordance stacked bar (已有 Fig9 復用)
Fig 5: conservation taxa 熱圖 (已有 Fig10 復用)
"""
from __future__ import annotations

import sys
from pathlib import Path
from collections import defaultdict, Counter
import numpy as np
import openpyxl
import matplotlib.pyplot as plt
from matplotlib import rcParams
from matplotlib.colors import LinearSegmentedColormap
from sklearn.manifold import MDS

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
FIG = ROOT / "figures"
XLSX = ROOT / "results" / "final" / "final_consolidated_v2.xlsx"
META = ROOT / "results" / "final" / "sample_metadata_v3.tsv"

COUNTRY_COLOR = {"TW":"#1f77b4", "TH":"#ff7f0e", "VN":"#2ca02c",
                 "KR":"#d62728", "JP":"#9467bd", "PH":"#8c564b"}


def load_data():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["by_sample"]
    rows = list(ws.iter_rows(values_only=True))
    sample_ids = list(rows[1][1:-1])
    sp, data = [], []
    for r in rows[2:]:
        if not r[0]: continue
        sp.append(r[0])
        data.append([int(v or 0) for v in r[1:-1]])
    return sample_ids, sp, np.array(data, dtype=float)


def load_meta():
    meta = {}
    with open(META, encoding="utf-8") as f:
        hdr = f.readline().rstrip().split("\t")
        for line in f:
            d = dict(zip(hdr, line.rstrip().split("\t")))
            # 併 pla_ra → generic
            if d["label_category"] == "pla_ra":
                d["label_category"] = "generic"
                d["in_core_fish_sauce_subset"] = "Y"
            meta[d["internal_id"]] = d
    return meta


def assign_group(m):
    """三分類：generic / species-declared / non-fish-sauce"""
    if m["label_category"] == "species_named":
        return "species-declared"
    if m["label_category"] in ("shrimp_oil", "japanese_mentsuyu"):
        return "non-fish-sauce"
    return "generic"


def fig1_groups_composition(sample_ids, sp, M, meta):
    """三大組 × 組內子類別的 stacked bar（三 panel）"""
    # --- 定義子類別 ---
    # Panel A: Generic fish sauce，依市場細分
    # Panel B: Species-declared，依宣稱類別細分
    # Panel C: Non-fish-sauce，依類別細分
    # 每個 sub-group 蒐集樣本 index 與 label
    sub_def = {
        "A": [  # Generic
            ("Generic–TW", "generic", {"country_iso": "TW"}),
            ("Generic–TH", "generic", {"country_iso": "TH"}),
            ("Generic–VN", "generic", {"country_iso": "VN"}),
            ("Generic–KR/JP/PH", "generic", {"country_iso_in": ["KR","JP","PH"]}),
        ],
        "B": [  # Species-declared
            ("Sand-lance (KR)", "species-declared", {"label_species_kw": "玉筋魚"}),
            ("Anchovy (all)", "species-declared", {"label_species_kw_in": ["鯷魚","鯷鮮"]}),
            ("Tuna (KR)", "species-declared", {"label_species_kw_in": ["鮪魚","金槍魚"]}),
            ("Cutlassfish (KR)", "species-declared", {"label_species_kw": "白帶魚"}),
            ("Bonito (TW)", "species-declared", {"label_species_kw": "鰹魚"}),
        ],
        "C": [  # Non-fish-sauce
            ("Shrimp oil (TW)", "non-fish-sauce", {"label_category": "shrimp_oil"}),
            ("Mentsuyu (JP)", "non-fish-sauce", {"label_category": "japanese_mentsuyu"}),
        ],
    }

    def match(m, filt):
        for k, v in filt.items():
            if k.endswith("_in"):
                key = k[:-3]
                if m.get(key) not in v: return False
            else:
                if m.get(k) != v: return False
        return True

    def collect_subgroups(defs):
        results = []
        for name, grp, filt in defs:
            idxs = []
            for i, sid in enumerate(sample_ids):
                m = meta.get(sid)
                if not m: continue
                if assign_group(m) != grp: continue
                if not match(m, filt): continue
                idxs.append(i)
            if idxs:
                results.append((name, idxs))
        return results

    panels = {k: collect_subgroups(v) for k, v in sub_def.items()}
    panel_titles = {
        "A": "A. Generic fish sauce",
        "B": "B. Species-declared",
        "C": "C. Non-fish-sauce",
    }

    # 各 sub-group 計算 pooled pct
    def pooled_pct(idxs):
        s = M[:, idxs].sum(axis=1)
        tot = s.sum()
        return 100 * s / tot if tot > 0 else s

    # 收集所有 sub-group 的 pct → 找 top taxa union
    all_pct = {}
    for subs in panels.values():
        for name, idxs in subs:
            all_pct[name] = pooled_pct(idxs)

    top_set = set()
    for name, pct in all_pct.items():
        order = np.argsort(-pct)[:8]  # 每個 sub-group top 8
        for i in order:
            if pct[i] >= 2.0:
                top_set.add(sp[i])

    # 依全局 overall 排序
    overall = sum(all_pct.values()) / len(all_pct)
    top_list = sorted(top_set, key=lambda s: -overall[sp.index(s)])

    # 色盤 (固定順序以使三 panel 顏色一致)
    cmap = plt.get_cmap("tab20")
    color_of = {t: cmap(i % 20) for i, t in enumerate(top_list)}

    # --- 畫 ---
    n_subs = [len(panels[k]) for k in "ABC"]
    widths = [max(1, n) for n in n_subs]
    fig, axes = plt.subplots(1, 3, figsize=(14, 6.5), sharey=True,
                              gridspec_kw={"width_ratios": widths, "wspace": 0.08})

    for ax, key in zip(axes, "ABC"):
        subs = panels[key]
        x = np.arange(len(subs))
        bottom = np.zeros(len(subs))
        for taxon in top_list:
            vals = np.array([all_pct[name][sp.index(taxon)] for name, _ in subs])
            if vals.max() < 1: continue
            ax.bar(x, vals, bottom=bottom, color=color_of[taxon],
                   edgecolor="white", linewidth=0.4, width=0.7,
                   label=taxon.replace("_", " "))
            bottom += vals
        others = 100 - bottom
        ax.bar(x, others, bottom=bottom, color="#cccccc", width=0.7,
               label="Others" if key == "A" else None)

        ax.set_xticks(x)
        xlabels = [f"{name}\n(n={len(idxs)})" for name, idxs in subs]
        ax.set_xticklabels(xlabels, fontsize=9, rotation=30, ha="right")
        ax.set_ylim(0, 100)
        ax.set_title(panel_titles[key], fontsize=11, fontweight="bold", loc="left")

    axes[0].set_ylabel("Relative read abundance (%)", fontsize=11)

    # 統一 legend
    handles_seen = {}
    for ax in axes:
        for h, lb in zip(*ax.get_legend_handles_labels()):
            if lb not in handles_seen: handles_seen[lb] = h
    fig.legend(handles_seen.values(), handles_seen.keys(),
               loc="center left", bbox_to_anchor=(0.92, 0.5),
               fontsize=8, frameon=False)
    fig.suptitle("Top taxa composition by product sub-category "
                 "(pooled reads per sub-category)",
                 fontsize=12, fontweight="bold", y=0.995)
    plt.tight_layout(rect=[0, 0, 0.91, 0.97])
    out = FIG / "Fig1_groups_composition.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


def _bray_curtis(M_rel):
    n = M_rel.shape[0]
    D = np.zeros((n, n))
    for i in range(n):
        for j in range(i+1, n):
            d = np.abs(M_rel[i] - M_rel[j]).sum()
            s = (M_rel[i] + M_rel[j]).sum()
            D[i, j] = D[j, i] = d/s if s > 0 else 0
    return D


def _euclidean(X):
    from scipy.spatial.distance import squareform, pdist
    return squareform(pdist(X, metric="euclidean"))


def _top10_union_mask(M_cols, sp, top_n=10):
    """回傳 M_cols (n_sp, n_samp) 中，任一樣本進入 top-N 的物種 index"""
    keep = set()
    for j in range(M_cols.shape[1]):
        order = np.argsort(-M_cols[:, j])[:top_n]
        for k in order:
            if M_cols[k, j] > 0:
                keep.add(k)
    return sorted(keep)


def _permanova(D, g, n_perm=999, rng=None):
    rng = rng or np.random.default_rng(42)
    g = np.asarray(g)
    uniq = np.unique(g); n = len(g)
    def F(g_):
        SS_T = (D**2).sum()/(2*n); SS_W = 0
        for u in uniq:
            idx = np.where(g_ == u)[0]
            if len(idx) < 2: continue
            sub = D[np.ix_(idx, idx)]
            SS_W += (sub**2).sum()/(2*len(idx))
        SS_A = SS_T - SS_W
        if SS_W <= 0 or len(uniq) <= 1: return 0
        return (SS_A/(len(uniq)-1)) / (SS_W/(n-len(uniq)))
    F_obs = F(g); cnt = 0
    for _ in range(n_perm):
        if F(rng.permutation(g)) >= F_obs: cnt += 1
    return F_obs, (cnt+1)/(n_perm+1)


def fig2_generic_pcoa(sample_ids, sp, M, meta):
    """Generic 組 PCoA 四法比較 (2x2 panels)"""
    idxs = [i for i, sid in enumerate(sample_ids)
            if meta.get(sid) and assign_group(meta[sid]) == "generic"]
    if not idxs: return

    M_sub = M[:, idxs]  # (n_sp, n_gen)
    isos = np.array([meta[sample_ids[i]]["country_iso"] for i in idxs])

    # 相對豐度 (n_gen, n_sp)
    tot = M_sub.sum(axis=0)
    M_T = M_sub.T
    totals = M_T.sum(axis=1)
    mask = totals > 0
    M_rel = np.zeros_like(M_T, dtype=float)
    M_rel[mask] = M_T[mask] / totals[mask, None]

    # Top-10 聯集 83 taxa (across ALL 60 samples 而非 generic 僅 40，這樣對齊 Results 3.1)
    global_top = _top10_union_mask(M, sp, top_n=10)
    M_rel_top = M_rel[:, global_top]
    # 重新 normalize（因為截取後 rowsum 可能 <1）
    rs = M_rel_top.sum(axis=1, keepdims=True)
    rs[rs == 0] = 1
    M_rel_top = M_rel_top / rs

    # Hellinger
    M_hell = np.sqrt(M_rel)

    # CLR with pseudocount
    eps = 1e-6
    M_p = M_rel + eps
    M_p = M_p / M_p.sum(axis=1, keepdims=True)
    log_M = np.log(M_p)
    gm = log_M.mean(axis=1, keepdims=True)
    M_clr = log_M - gm

    methods = [
        ("A. All taxa + Bray–Curtis", _bray_curtis(M_rel), "distance"),
        (f"B. Top-10 union ({len(global_top)} taxa) + Bray–Curtis",
         _bray_curtis(M_rel_top), "distance"),
        ("C. Hellinger transform + Euclidean", _euclidean(M_hell), "distance"),
        ("D. CLR (Aitchison) + Euclidean", _euclidean(M_clr), "distance"),
    ]

    fig, axes = plt.subplots(2, 2, figsize=(13, 11))
    axes = axes.flatten()
    for ax, (title, D, _) in zip(axes, methods):
        mds = MDS(n_components=2, dissimilarity="precomputed",
                  random_state=42, n_init=10)
        coords = mds.fit_transform(D)
        for iso in sorted(set(isos)):
            m_iso = np.where(isos == iso)[0]
            ax.scatter(coords[m_iso, 0], coords[m_iso, 1],
                       c=COUNTRY_COLOR.get(iso, "#333"),
                       label=f"{iso} (n={len(m_iso)})",
                       s=110, alpha=0.8, edgecolors="black", linewidths=0.6)
        # PERMANOVA for TW/TH/VN subset
        ok_mask = np.isin(isos, ["TW", "TH", "VN"])
        if ok_mask.sum() >= 6:
            D_sub = D[np.ix_(ok_mask, ok_mask)]
            F, p = _permanova(D_sub, isos[ok_mask], n_perm=999)
            ax.text(0.02, 0.98, f"PERMANOVA (TW/TH/VN):\nF = {F:.2f}, p = {p:.3f}",
                    transform=ax.transAxes, fontsize=9, va="top",
                    bbox=dict(boxstyle="round,pad=0.3", fc="white",
                              ec="#888", alpha=0.9))
        ax.set_xlabel("Axis 1", fontsize=10)
        ax.set_ylabel("Axis 2", fontsize=10)
        ax.set_title(title, fontsize=11, fontweight="bold")
        ax.legend(fontsize=9, framealpha=0.9)
        ax.grid(True, linestyle="--", alpha=0.3)

    fig.suptitle(f"Generic fish sauces (n = {len(idxs)}): ordination under "
                 "four distance / transformation choices",
                 fontsize=12, fontweight="bold", y=0.995)
    plt.tight_layout(rect=[0, 0, 1, 0.97])
    out = FIG / "Fig2_generic_pcoa.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}  (generic n = {len(idxs)})")


def fig3_species_declared_heatmap(sample_ids, sp, M, meta):
    """特定物種組樣本 × top taxa heatmap，依宣稱類別分群，紅框標示預期物種"""
    # 每個宣稱類別對應之預期物種（用於紅框）
    EXPECTED = {
        "Sand-lance": ["Hyperoplus_immaculatus", "Ammodytes_personatus", "Ammodytes_japonicus"],
        "Anchovy":    ["Engraulis_japonicus", "Encrasicholina_punctifer", "Encrasicholina_spp",
                        "Stolephorus_indicus", "Stolephorus_spp", "Thryssa_spp"],
        "Tuna":       ["Katsuwonus_pelamis", "Thunnus_albacares", "Thunnus_obesus",
                        "Thunnus_orientalis", "Thunnus_tonggol", "Thunnus_alalunga",
                        "Auxis_thazard", "Auxis_rochei"],
        "Cutlassfish":["Trichiurus_lepturus", "Trichiurus_japonicus", "Trichiurus_spp",
                        "Lepturacanthus_savala"],
        "Bonito":     ["Katsuwonus_pelamis", "Euthynnus_affinis"],
    }

    # 整理 species-declared 樣本，merge 鮪/金槍 → tuna
    sd_idx = []
    sd_labels = []
    for i, sid in enumerate(sample_ids):
        m = meta.get(sid)
        if not m: continue
        if assign_group(m) != "species-declared": continue
        kw = m["label_species_kw"]
        merged = "Tuna" if kw in ("鮪魚", "金槍魚") else \
                 "Anchovy" if kw in ("鯷魚", "鯷鮮") else \
                 "Sand-lance" if kw == "玉筋魚" else \
                 "Cutlassfish" if kw == "白帶魚" else \
                 "Bonito" if kw == "鰹魚" else kw
        sd_idx.append(i)
        sd_labels.append((m["code"], m["country_iso"], merged))

    # 依類別排序
    order = sorted(range(len(sd_idx)),
                   key=lambda k: (sd_labels[k][2], sd_labels[k][1]))
    sd_idx = [sd_idx[i] for i in order]
    sd_labels = [sd_labels[i] for i in order]

    # 取每樣本 % 並找 top union
    sub_M = M[:, sd_idx]
    tot = sub_M.sum(axis=0)
    rel = np.divide(sub_M, tot, out=np.zeros_like(sub_M), where=tot > 0) * 100

    # 各樣本 top 5 → union
    top_sp_set = set()
    for j in range(rel.shape[1]):
        order_j = np.argsort(-rel[:, j])[:5]
        for k in order_j:
            if rel[k, j] >= 1.0:
                top_sp_set.add(sp[k])

    top_list = sorted(top_sp_set, key=lambda s: -rel[sp.index(s)].sum())[:25]
    sub_rel = np.array([rel[sp.index(t)] for t in top_list])

    # colormap
    HEATMAP_CMAP = LinearSegmentedColormap.from_list(
        "gyor", ["#2ca02c","#ffff33","#ff7f00","#d62728"])
    HEATMAP_CMAP.set_bad(color="#dddddd")
    masked = np.ma.masked_where(sub_rel == 0, sub_rel)

    fig, ax = plt.subplots(figsize=(max(9, len(sd_idx)*0.55),
                                     max(5, len(top_list)*0.32)))
    im = ax.imshow(masked, aspect="auto", cmap=HEATMAP_CMAP, vmin=0, vmax=70)

    ax.set_yticks(range(len(top_list)))
    ax.set_yticklabels([s.replace("_", " ") for s in top_list], fontsize=9)

    xlabels = [f"{lbl[2]}\n{lbl[1]}#{lbl[0]}" for lbl in sd_labels]
    ax.set_xticks(range(len(sd_idx)))
    ax.set_xticklabels(xlabels, rotation=45, ha="right", fontsize=8)

    # 類別分隔 + 收集每類別之樣本 x 範圍
    cat_spans = {}  # cat → (xmin, xmax)
    current_cat = None; start = 0
    for j, (_, _, cat) in enumerate(sd_labels):
        if cat != current_cat:
            if current_cat is not None:
                cat_spans[current_cat] = (start, j - 1)
                ax.axvline(j - 0.5, color="black", linewidth=1.2)
            current_cat = cat
            start = j
    cat_spans[current_cat] = (start, len(sd_labels) - 1)

    # 紅框標示各類別之預期物種 row（在該類別樣本 x 範圍內）
    from matplotlib.patches import Rectangle
    for cat, (xmin, xmax) in cat_spans.items():
        exp_taxa = EXPECTED.get(cat, [])
        for taxon in exp_taxa:
            if taxon in top_list:
                y = top_list.index(taxon)
                rect = Rectangle((xmin - 0.5, y - 0.5),
                                 xmax - xmin + 1, 1,
                                 edgecolor="red", facecolor="none",
                                 linewidth=2.0, zorder=5)
                ax.add_patch(rect)

    ax.set_title("Species-declared samples: relative read abundance (%) of "
                 "top taxa, grouped by declared category. "
                 "Red rectangles mark expected taxa for each category.",
                 fontsize=11, fontweight="bold")
    cbar = plt.colorbar(im, ax=ax, pad=0.015, shrink=0.85)
    cbar.set_label("Relative abundance (%)", fontsize=9)
    plt.tight_layout()
    out = FIG / "Fig3_species_declared_heatmap.png"
    plt.savefig(out, dpi=200, bbox_inches="tight")
    plt.close()
    print(f"  寫: {out.name}")


def main():
    sample_ids, sp, M = load_data()
    meta = load_meta()

    print("=== 產生新圖 ===")
    fig1_groups_composition(sample_ids, sp, M, meta)
    fig2_generic_pcoa(sample_ids, sp, M, meta)
    fig3_species_declared_heatmap(sample_ids, sp, M, meta)
    print("完成")


if __name__ == "__main__":
    main()

"""
樣本層 metadata v3 + 標示一致性分析
====================================
  - 為每樣本 parse「標示宣稱原料」(label_declared_taxon)
  - 分類為: species_named / type_named / generic
  - 建主分析納入/排除旗標 (core_fish_sauce_subset)
  - 讀 by_sample 取得 per-sample top 3 detected taxa
  - 產出 label concordance 表 (Table S3)
  - 判定 concordance category: Concordant / PartialConcordant / Undeclared / NonSpecific
"""
from __future__ import annotations

import sys, re, json
from pathlib import Path
from collections import defaultdict
import openpyxl

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
PROJECT = ROOT.parent
EXCEL = PROJECT / "魚露清單3 (2).xlsx"
XLSX_DATA = ROOT / "results" / "final" / "final_consolidated_v2.xlsx"
OUT_META = ROOT / "results" / "final" / "sample_metadata_v3.tsv"
OUT_CONCORD = ROOT / "results" / "final" / "label_concordance.tsv"

COUNTRY_CODE = {"泰國":"TH","越南":"VN","韓國":"KR","台灣":"TW","日本":"JP","菲律賓":"PH"}

# 標示宣稱物種 → 預期分子物種 (candidate list)
# key: 產品名中的中文物種詞  value: 對應物種 (接受為 concordant 的 detected taxa)
LABEL_TO_CANDIDATES = {
    "鮪魚": ["Katsuwonus_pelamis", "Thunnus_albacares", "Thunnus_obesus",
             "Thunnus_orientalis", "Thunnus_tonggol", "Thunnus_alalunga",
             "Auxis_thazard", "Auxis_rochei"],
    "金槍魚": ["Katsuwonus_pelamis", "Thunnus_albacares", "Thunnus_obesus",
               "Thunnus_orientalis", "Thunnus_tonggol", "Thunnus_alalunga"],
    "鰹魚": ["Katsuwonus_pelamis", "Euthynnus_affinis"],
    "鯷魚": ["Engraulis_japonicus", "Encrasicholina_punctifer",
             "Encrasicholina_spp", "Stolephorus_indicus", "Stolephorus_spp",
             "Thryssa_spp"],
    "鯷鮮": ["Engraulis_japonicus", "Encrasicholina_punctifer",
             "Encrasicholina_spp"],
    "玉筋魚": ["Hyperoplus_immaculatus", "Ammodytes_personatus",
               "Ammodytes_japonicus", "Hyperoplus_spp"],
    "白帶魚": ["Trichiurus_lepturus", "Trichiurus_japonicus",
               "Trichiurus_spp", "Lepturacanthus_savala"],
}

# 產品類別關鍵字 (用來分類、決定是否納入 core)
SHRIMP_KW = ["蝦油"]
PLARA_KW = ["芭拉"]
JP_MENTSUYU = ["味滋康", "追麵"]  # 「味露」太寬會誤判泰國含該字樣之產品


def parse_label(name: str):
    """回傳 (label_species_kw, label_category)
    label_category ∈ {species_named, type_named, generic}
    """
    if any(k in name for k in SHRIMP_KW):
        return None, "shrimp_oil"
    if any(k in name for k in PLARA_KW):
        return None, "pla_ra"
    if any(k in name for k in JP_MENTSUYU):
        return None, "japanese_mentsuyu"
    for kw in ["金槍魚", "鮪魚", "鰹魚", "鯷魚", "鯷鮮",
               "玉筋魚", "白帶魚"]:
        if kw in name:
            return kw, "species_named"
    # 非特定物種
    return None, "generic"


def load_samples():
    wb = openpyxl.load_workbook(EXCEL, data_only=True)
    ws = wb["樣本編號"]
    out = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 3: continue
        name, code_raw, country = row[0], row[1], row[2]
        if not name or not code_raw or not country or country == "產地":
            continue
        m = re.match(r"^\s*(\d+)", str(code_raw))
        if not m: continue
        code = int(m.group(1))
        if 1 <= code <= 30:
            internal = f"FS1/A{code}"
        elif 31 <= code <= 60:
            internal = f"FS2/B{code - 30}"
        else:
            continue
        kw, cat = parse_label(str(name))
        out.append({
            "code": code,
            "internal_id": internal,
            "country": str(country).strip(),
            "country_iso": COUNTRY_CODE.get(str(country).strip(),
                                             str(country).strip()),
            "name_original": str(name).strip(),
            "label_species_kw": kw or "",
            "label_category": cat,
        })
    return out


def load_by_sample_top3():
    """回傳 {internal_id: [(sp, reads, pct), ...] top3}"""
    wb = openpyxl.load_workbook(XLSX_DATA, data_only=True)
    ws = wb["by_sample"]
    rows = list(ws.iter_rows(values_only=True))
    sample_ids = list(rows[1][1:-1])
    totals = [0.0] * len(sample_ids)
    per_sample = defaultdict(list)
    for r in rows[2:]:
        sp = r[0]
        if not sp: continue
        vals = [int(v or 0) for v in r[1:-1]]
        for i, v in enumerate(vals):
            totals[i] += v
            if v > 0:
                per_sample[sample_ids[i]].append((sp, v))
    out = {}
    for sid, lst in per_sample.items():
        idx = sample_ids.index(sid)
        tot = totals[idx]
        if tot == 0:
            out[sid] = []
            continue
        lst_sorted = sorted(lst, key=lambda x: -x[1])
        out[sid] = [(sp, reads, 100 * reads / tot) for sp, reads in lst_sorted[:5]]
    return out


def classify_concordance(label_cat, candidates, top5):
    """回傳 (category, note)"""
    if label_cat == "shrimp_oil":
        return "NotFishProduct", "Shrimp oil – excluded from fish-marker analysis"
    if label_cat == "pla_ra":
        return "PlaRa_NotAssessed", "Pla ra paste – label does not claim single species"
    if label_cat == "japanese_mentsuyu":
        return "Mentsuyu_NotAssessed", "Japanese mentsuyu – aggregate condiment"
    if label_cat == "generic":
        if top5:
            top_sp = top5[0][0]
            return "NonSpecificLabel", f"Label does not specify species; top detected = {top_sp} ({top5[0][2]:.1f}%)"
        return "NonSpecificLabel", "No detections"
    if label_cat == "species_named":
        if not top5:
            return "UndeclaredDominant", "No detections"
        top1 = top5[0][0]
        top3_sp = [t[0] for t in top5[:3]]
        if top1 in candidates:
            return "Concordant", f"Top1 = {top1} ({top5[0][2]:.1f}%) matches label"
        for sp in top3_sp:
            if sp in candidates:
                return "PartialConcordant", (f"Label species among top3 but not top1; top1 = {top1} "
                                              f"({top5[0][2]:.1f}%)")
        return "UndeclaredDominant", (f"Label species absent from top3; top1 = {top1} "
                                       f"({top5[0][2]:.1f}%)")
    return "Unknown", ""


def main():
    samples = load_samples()
    top3 = load_by_sample_top3()

    # 樣本 metadata + core flag
    core_categories = {"species_named", "generic"}  # 主分析 = 宣稱物種 + 泛魚露
    rows_meta = []
    for s in samples:
        s["in_core_fish_sauce_subset"] = (s["label_category"] in core_categories)
        rows_meta.append(s)

    # 輸出 metadata
    with open(OUT_META, "w", encoding="utf-8") as f:
        f.write("code\tinternal_id\tcountry\tcountry_iso\tname_original\t"
                "label_species_kw\tlabel_category\tin_core_fish_sauce_subset\n")
        for s in rows_meta:
            f.write(f"{s['code']}\t{s['internal_id']}\t{s['country']}\t{s['country_iso']}\t"
                    f"{s['name_original']}\t{s['label_species_kw']}\t{s['label_category']}\t"
                    f"{'Y' if s['in_core_fish_sauce_subset'] else 'N'}\n")
    print(f"寫: {OUT_META}")

    # concordance
    rows_con = []
    for s in samples:
        cands = LABEL_TO_CANDIDATES.get(s["label_species_kw"], [])
        top5 = top3.get(s["internal_id"], [])
        cat, note = classify_concordance(s["label_category"], cands, top5)
        top_str = "; ".join(f"{sp} ({pct:.1f}%)" for sp, _, pct in top5[:3])
        rows_con.append({
            "code": s["code"],
            "country": s["country"],
            "name": s["name_original"],
            "label_category": s["label_category"],
            "label_species_kw": s["label_species_kw"],
            "expected_candidates": ";".join(cands) if cands else "",
            "top3_detected": top_str,
            "concordance_category": cat,
            "note": note,
        })

    with open(OUT_CONCORD, "w", encoding="utf-8") as f:
        f.write("code\tcountry\tname\tlabel_category\tlabel_species_kw\t"
                "expected_candidates\ttop3_detected\tconcordance_category\tnote\n")
        for r in rows_con:
            f.write("\t".join(str(r[k]) for k in
                    ["code","country","name","label_category","label_species_kw",
                     "expected_candidates","top3_detected","concordance_category","note"])
                    + "\n")
    print(f"寫: {OUT_CONCORD}")

    # 統計摘要
    print("\n=== label category 統計 ===")
    cnt = defaultdict(int)
    for s in samples: cnt[s["label_category"]] += 1
    for k, v in sorted(cnt.items(), key=lambda x: -x[1]):
        print(f"  {k}: {v}")

    print("\n=== concordance 結果 (only species_named samples) ===")
    cnt2 = defaultdict(int)
    for r in rows_con:
        if r["label_category"] == "species_named":
            cnt2[r["concordance_category"]] += 1
    for k, v in sorted(cnt2.items(), key=lambda x: -x[1]):
        print(f"  {k}: {v}")

    # 詳表 - species_named 的 concordance
    print("\n=== species_named 樣本明細 ===")
    for r in rows_con:
        if r["label_category"] != "species_named": continue
        print(f"  #{r['code']:>3} {r['country']:<3} [{r['concordance_category']}] "
              f"{r['name']}  → {r['top3_detected']}")


if __name__ == "__main__":
    main()

"""
套用 BLAST 審核結果做最終物種清單彙總
========================================

規則（基於 ambiguous_ASVs_info.tsv + blast_report.tsv）:
- TIER1_SINGLE_SPECIES → 把該 pair 的 spp. 改名為 Tier1 確認的單一物種
- TIER1_AMBIGUOUS / NO_TIER1_100% / NO_MITOGENOME_DATA → 保持 Genus_spp
- TIER1_UNEXPECTED → 改為 Tier1 指認物種（並在報告中標注）
- 跨目混合 (ambig_024) 且低 reads → 排除

產出:
- final_species_by_country.tsv (物種 × 國別, 絕對 reads)
- final_species_by_country_pct.tsv (物種 × 國別, 相對 %)
- final_species_by_sample.tsv (物種 × 樣本)
- audit_resolutions.tsv (每個 pair 的審核結論)
"""
from __future__ import annotations

import re
import sys
from collections import defaultdict
from pathlib import Path
import openpyxl

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
PROJECT = ROOT.parent

RESULTS = ROOT / "results"
AUDIT = ROOT / "audit" / "multi_hit_ambiguous.tsv"
BLAST_REPORT = ROOT / "audit" / "blast_report.tsv"
OUT_DIR = RESULTS / "final"
OUT_DIR.mkdir(parents=True, exist_ok=True)
EXCEL = PROJECT / "魚露清單3 (2).xlsx"


def load_sample_country() -> dict[str, str]:
    mapping = {}
    if not EXCEL.exists():
        return mapping
    wb = openpyxl.load_workbook(EXCEL, data_only=True)
    ws = wb["樣本編號"]
    code_country = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 3:
            continue
        raw_code = row[1]
        country = row[2]
        if raw_code is None or country is None or country == "產地":
            continue
        m = re.match(r"^\s*(\d+)", str(raw_code))
        if not m:
            continue
        code_country[int(m.group(1))] = str(country).strip()
    for code, country in code_country.items():
        if 1 <= code <= 30:
            mapping[f"FS1/A{code}"] = country
        elif 31 <= code <= 60:
            mapping[f"FS2/B{code - 30}"] = country
    return mapping


def load_blast_resolutions() -> tuple[dict[str, str], set[str]]:
    """
    讀 blast_report.tsv，以 pair (species_A;species_B) 為 key，
    決定 consensus:
      - 若所有代表都 SINGLE 且同一物種 → {pair: species}
      - 否則 (含 AMBIGUOUS / NO_100% / MIXED) → 保持 spp（不進入此 dict）
      - 跨目混合低 reads → 加入 exclude set
    """
    pair_classifications = defaultdict(list)
    if not BLAST_REPORT.exists():
        return {}, set()

    with open(BLAST_REPORT, encoding="utf-8") as f:
        f.readline()  # header
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 5:
                continue
            rep_id, pair, country, top_reads, classification = parts[:5]
            # blast_report 格式: "Sp1_or_Sp2" — 轉回 ";" 符合 audit TSV 格式
            pair = pair.replace("_or_", ";")
            pair_classifications[pair].append({
                "rep_id": rep_id,
                "reads": int(top_reads) if top_reads.isdigit() else 0,
                "class": classification,
            })

    resolutions = {}  # {pair: resolved_species}
    excluded = set()  # {pair} 或 {pair_with_reads_cap}

    for pair, reps in pair_classifications.items():
        # 取所有 TIER1_SINGLE_SPECIES 的物種
        single_species = []
        has_ambiguous = False
        has_unexpected = False
        has_pantax = False  # 跨目混合
        for r in reps:
            cls = r["class"]
            if cls.startswith("TIER1_SINGLE_SPECIES→"):
                single_species.append(cls.split("→", 1)[1])
            elif cls.startswith("TIER1_UNEXPECTED→"):
                single_species.append(cls.split("→", 1)[1])
                has_unexpected = True
            elif cls.startswith("TIER1_AMBIGUOUS"):
                has_ambiguous = True
                # 檢查跨目混合（Cobitis/Niwaella + Stolephorus 之類）
                content = cls[cls.index("[")+1: cls.index("]")] if "[" in cls else ""
                species = content.split(",")
                genera = set(s.split("_")[0] for s in species if "_" in s)
                if len(genera) >= 3:
                    # 判斷是否跨目: 若基因組中出現明顯異屬如 Cobitis/Niwaella + Stolephorus
                    has_pantax = True

        # 決策規則
        # 若有 ≥1 個 TIER1_SINGLE 指認單一物種 且 無 AMBIGUOUS → resolve
        # (NO_TIER1_100% 視為同物種的族群內變異，不阻礙 resolve)
        if single_species and not has_ambiguous:
            unique_sp = set(single_species)
            if len(unique_sp) == 1:
                resolutions[pair] = single_species[0]
        # 跨目污染且該 pair 總 reads 低（<500）→ 排除
        # 這裡簡化：若有 has_pantax 且所有 reads < 500
        if has_pantax:
            total_reads = sum(r["reads"] for r in reps)
            if total_reads < 1000:
                excluded.add(pair)

    return resolutions, excluded


def parse_table(path: Path) -> dict[str, int]:
    counts = {}
    if not path.exists():
        return counts
    with open(path, encoding="utf-8") as f:
        f.readline()
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 2:
                continue
            try:
                n = int(parts[1])
            except ValueError:
                continue
            if n > 0:
                counts[parts[0]] = counts.get(parts[0], 0) + n
    return counts


def target_to_species(t: str) -> str:
    return t.split("$", 1)[1] if "$" in t else t


def load_ambiguous_map() -> tuple[dict[str, str], dict[str, str]]:
    """{species: spp_label}, {species: pair_key(原始 audit 的 pair 字串)}"""
    sp_to_spp = {}
    sp_to_pair = {}
    if not AUDIT.exists():
        return sp_to_spp, sp_to_pair
    with open(AUDIT, encoding="utf-8") as f:
        f.readline()
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 7:
                continue
            sp_list = parts[6].split(";")
            if len(sp_list) < 2:
                continue
            genera = set(s.split("_")[0] for s in sp_list if "_" in s)
            spp_label = (genera.pop() + "_spp") if len(genera) == 1 else "/".join(sorted(genera)) + "_spp"
            pair_key = parts[6]
            for s in sp_list:
                sp_to_spp[s] = spp_label
                sp_to_pair[s] = pair_key
    return sp_to_spp, sp_to_pair


def main():
    sample_country = load_sample_country()
    resolutions, excluded_pairs = load_blast_resolutions()
    sp_to_spp, sp_to_pair = load_ambiguous_map()

    # pair → resolved_species (若有)
    # 結果: 原本的 sp 若在 sp_to_pair，先找 pair，再看 resolutions 是否 resolved
    def resolve_species(sp: str) -> str | None:
        """回傳最終物種名；None 表示排除。"""
        pair = sp_to_pair.get(sp)
        if pair and pair in excluded_pairs:
            return None
        if pair and pair in resolutions:
            return resolutions[pair]  # 用 Tier1 指認
        if sp in sp_to_spp:
            return sp_to_spp[sp]  # 保持 Genus_spp
        return sp  # 非歧義物種，保持原名

    print("=== 步驟 1: 讀 ASV tables 並套用審核結論 ===")
    final_data = defaultdict(lambda: defaultdict(int))  # {species: {sample: reads}}
    sample_list = []

    for batch in ["FS1", "FS2"]:
        for tbl in sorted(RESULTS.joinpath(batch).glob("*_ASV_table.txt")):
            sample = tbl.stem.replace("_ASV_table", "")
            full_id = f"{batch}/{sample}"
            sample_list.append(full_id)
            counts = parse_table(tbl)
            for target, n in counts.items():
                sp = target_to_species(target)
                final_sp = resolve_species(sp)
                if final_sp is None:
                    continue  # 排除
                final_data[final_sp][full_id] += n

    print(f"  樣本: {len(sample_list)}")
    print(f"  最終物種數: {len(final_data)}")

    # === 產出 1: species × sample (絕對 reads) ===
    out_ss = OUT_DIR / "final_species_by_sample.tsv"
    with open(out_ss, "w", encoding="utf-8") as f:
        f.write("Country\t" + "\t".join(sample_country.get(s, "?") for s in sample_list) + "\tTotal\n")
        f.write("Species\t" + "\t".join(sample_list) + "\tTotal\n")
        rows = sorted([(sum(d.values()), sp, d) for sp, d in final_data.items()], reverse=True)
        for total, sp, d in rows:
            f.write(sp + "\t" + "\t".join(str(d.get(s, 0)) for s in sample_list) + f"\t{total}\n")
    print(f"  寫: {out_ss}")

    # === 產出 2: 國別絕對 reads ===
    from collections import Counter
    country_counts = Counter(sample_country.values())
    countries = sorted(country_counts.keys())

    by_country = defaultdict(lambda: defaultdict(int))
    for sp, d in final_data.items():
        for s, n in d.items():
            c = sample_country.get(s, "Unknown")
            by_country[sp][c] += n
    country_total = defaultdict(int)
    for sp, cd in by_country.items():
        for c, n in cd.items():
            country_total[c] += n

    out_c_abs = OUT_DIR / "final_species_by_country.tsv"
    with open(out_c_abs, "w", encoding="utf-8") as f:
        f.write("Species\t" + "\t".join(f"{c}(n={country_counts[c]})" for c in countries) + "\tTotal\n")
        rows = sorted([(sum(d.values()), sp, d) for sp, d in by_country.items()], reverse=True)
        for total, sp, d in rows:
            f.write(sp + "\t" + "\t".join(str(d.get(c, 0)) for c in countries) + f"\t{total}\n")
    print(f"  寫: {out_c_abs}")

    # === 產出 3: 國別相對 % ===
    out_c_pct = OUT_DIR / "final_species_by_country_pct.tsv"
    with open(out_c_pct, "w", encoding="utf-8") as f:
        f.write("Species\t" + "\t".join(f"{c}(n={country_counts[c]})" for c in countries) + "\tTotal%\n")
        total_reads_all = sum(country_total.values())
        # 按 Total 排序
        rows = []
        for sp, d in by_country.items():
            total_sp = sum(d.values())
            rows.append((total_sp, sp, d))
        rows.sort(reverse=True)
        for total_sp, sp, d in rows:
            pct_row = []
            for c in countries:
                pct = (d.get(c, 0) / country_total[c] * 100) if country_total[c] > 0 else 0
                pct_row.append(f"{pct:.2f}")
            global_pct = (total_sp / total_reads_all * 100) if total_reads_all > 0 else 0
            f.write(sp + "\t" + "\t".join(pct_row) + f"\t{global_pct:.3f}\n")
    print(f"  寫: {out_c_pct}")

    # === 產出 4: 審核結論表 ===
    out_res = OUT_DIR / "audit_resolutions.tsv"
    with open(out_res, "w", encoding="utf-8") as f:
        f.write("pair\tresolution\tfinal_name\n")
        for pair in sorted(set(sp_to_pair.values())):
            if pair in excluded_pairs:
                f.write(f"{pair}\tEXCLUDED\t(dropped)\n")
            elif pair in resolutions:
                f.write(f"{pair}\tRESOLVED_BY_TIER1\t{resolutions[pair]}\n")
            else:
                # 找 spp label
                members = pair.split(";")
                genera = set(s.split("_")[0] for s in members if "_" in s)
                spp = (genera.pop() + "_spp") if len(genera) == 1 else "/".join(sorted(genera)) + "_spp"
                f.write(f"{pair}\tKEPT_AS_SPP\t{spp}\n")
    print(f"  寫: {out_res}")

    # 印摘要
    print("\n=== 摘要 ===")
    print(f"  解析 (TIER1_SINGLE): {len(resolutions)} pairs")
    print(f"  排除 (污染/跨目): {len(excluded_pairs)} pairs")
    kept_spp_pairs = set(sp_to_pair.values()) - set(resolutions.keys()) - excluded_pairs
    print(f"  保持 spp.: {len(kept_spp_pairs)} pairs")

    # === 產出 5: xlsx 多 sheet 彙總 ===
    print("\n=== 產出 xlsx ===")
    wb = openpyxl.Workbook()

    # Sheet 1: Species × Sample
    ws1 = wb.active
    ws1.title = "by_sample"
    ws1.append(["Country"] + [sample_country.get(s, "?") for s in sample_list] + ["Total"])
    ws1.append(["Species"] + sample_list + ["Total"])
    rows_ss = sorted([(sum(d.values()), sp, d) for sp, d in final_data.items()], reverse=True)
    for total, sp, d in rows_ss:
        ws1.append([sp] + [d.get(s, 0) for s in sample_list] + [total])

    # Sheet 2: Species × Country (absolute reads)
    ws2 = wb.create_sheet("by_country_abs")
    ws2.append(["Species"] + [f"{c}(n={country_counts[c]})" for c in countries] + ["Total"])
    rows_c = sorted([(sum(d.values()), sp, d) for sp, d in by_country.items()], reverse=True)
    for total, sp, d in rows_c:
        ws2.append([sp] + [d.get(c, 0) for c in countries] + [total])

    # Sheet 3: Species × Country (% within country)
    ws3 = wb.create_sheet("by_country_pct")
    ws3.append(["Species"] + [f"{c}(n={country_counts[c]})" for c in countries] + ["Global%"])
    total_reads_all = sum(country_total.values())
    for total_sp, sp, d in rows_c:
        pct_row = []
        for c in countries:
            pct = (d.get(c, 0) / country_total[c] * 100) if country_total[c] > 0 else 0
            pct_row.append(round(pct, 3))
        global_pct = (total_sp / total_reads_all * 100) if total_reads_all > 0 else 0
        ws3.append([sp] + pct_row + [round(global_pct, 4)])

    # Sheet 4: Audit resolutions
    ws4 = wb.create_sheet("audit_resolutions")
    ws4.append(["Pair", "Resolution", "Final_name", "Original_species"])
    for pair in sorted(set(sp_to_pair.values())):
        members = pair.split(";")
        if pair in excluded_pairs:
            ws4.append([pair, "EXCLUDED", "(dropped)", ";".join(members)])
        elif pair in resolutions:
            ws4.append([pair, "RESOLVED_BY_TIER1", resolutions[pair], ";".join(members)])
        else:
            genera = set(s.split("_")[0] for s in members if "_" in s)
            spp = (genera.pop() + "_spp") if len(genera) == 1 else "/".join(sorted(genera)) + "_spp"
            ws4.append([pair, "KEPT_AS_SPP", spp, ";".join(members)])

    # Sheet 5: 各國 Top 15 摘要
    ws5 = wb.create_sheet("top_per_country")
    ws5.append(["Rank", "Country", "Species", "Reads", "Pct_in_country"])
    for c in countries:
        sp_in_c = [(by_country[sp].get(c, 0), sp) for sp in by_country if by_country[sp].get(c, 0) > 0]
        sp_in_c.sort(reverse=True)
        for rank, (reads, sp) in enumerate(sp_in_c[:15], 1):
            pct = (reads / country_total[c] * 100) if country_total[c] > 0 else 0
            ws5.append([rank, f"{c}(n={country_counts[c]})", sp, reads, round(pct, 2)])

    # 調欄寬
    for ws in [ws1, ws2, ws3, ws4, ws5]:
        for col in ws.columns:
            letter = col[0].column_letter
            max_len = max(len(str(c.value or "")) for c in col[:200])
            ws.column_dimensions[letter].width = min(max_len + 2, 40)

    xlsx_out = OUT_DIR / "final_consolidated.xlsx"
    wb.save(xlsx_out)
    print(f"  寫: {xlsx_out}")


if __name__ == "__main__":
    main()

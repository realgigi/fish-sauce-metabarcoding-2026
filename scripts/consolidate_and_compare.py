"""
ASV 結果彙總 + 新舊比對 (含國別)

樣本對應：
  FS1/A1-A30 = 樣本代號 1-30
  FS2/B1-B30 = 樣本代號 31-60

流程：
1. 讀 Excel 的「樣本編號」sheet 取得 (代號 → 國別)
2. 讀新 ASV table，把歧義物種合併為 spp.
3. 讀舊 OTU 97% table
4. 依國別匯總、依物種彙總、新舊差異
"""
from __future__ import annotations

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
AUDIT_FILE = ROOT / "audit" / "multi_hit_ambiguous.tsv"
OUT_DIR = RESULTS / "consolidated"
OUT_DIR.mkdir(parents=True, exist_ok=True)

OLD_DIRS = {"FS1": PROJECT / "FS1", "FS2": PROJECT / "FS2"}
EXCEL = PROJECT / "魚露清單3 (2).xlsx"


def parse_table(path: Path) -> dict[str, int]:
    counts: dict[str, int] = {}
    if not path.exists():
        return counts
    with open(path, encoding="utf-8") as f:
        f.readline()
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 2:
                continue
            target = parts[0]
            try:
                n = int(parts[1])
            except ValueError:
                continue
            if n > 0:
                counts[target] = counts.get(target, 0) + n
    return counts


def target_to_species(target: str) -> str:
    return target.split("$", 1)[1] if "$" in target else target


def load_ambiguous_map() -> dict[str, str]:
    """讀 audit，把所有歧義物種對應到 'Genus_spp'。"""
    if not AUDIT_FILE.exists():
        return {}
    sp_to_spp: dict[str, str] = {}
    with open(AUDIT_FILE, encoding="utf-8") as f:
        f.readline()
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 7:
                continue
            sp_list = parts[6].split(";")
            if len(sp_list) < 2:
                continue
            genera = set(s.split("_")[0] for s in sp_list if "_" in s)
            spp = (genera.pop() + "_spp") if len(genera) == 1 else "/".join(sorted(genera)) + "_spp"
            for s in sp_list:
                sp_to_spp[s] = spp
    return sp_to_spp


def load_sample_country() -> dict[str, str]:
    """讀 Excel 樣本編號 sheet，回傳 {full_id: country}。
    full_id 形式: 'FS1/A1', 'FS2/B5' 等。
    A1-A30 對應代號 1-30；B1-B30 對應代號 31-60。
    """
    mapping: dict[str, str] = {}
    if not EXCEL.exists():
        print(f"⚠ 找不到 {EXCEL}", file=sys.stderr)
        return mapping

    wb = openpyxl.load_workbook(EXCEL, data_only=True)
    ws = wb["樣本編號"]

    # 讀第一欄(代號)、第二欄(產地)，跳過 header
    # 代號格式可能是純整數 1, 2, ... 或 "52(4)"（重跑樣本標記原號）
    import re
    code_to_country: dict[int, str] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 3:
            continue
        raw_code = row[1]
        country = row[2]
        if raw_code is None or country is None:
            continue
        # 抓出主代號（"52(4)" → 52；純整數也適用）
        m = re.match(r"^\s*(\d+)", str(raw_code))
        if not m:
            continue
        code = int(m.group(1))
        if country == "產地":
            continue
        code_to_country[code] = str(country).strip()

    # 對應到 A/B 編號
    for code, country in code_to_country.items():
        if 1 <= code <= 30:
            mapping[f"FS1/A{code}"] = country
        elif 31 <= code <= 60:
            mapping[f"FS2/B{code - 30}"] = country
    return mapping


def main():
    print("=== Step 1: 讀取對應表 ===")
    sp_map = load_ambiguous_map()
    sample_country = load_sample_country()

    print(f"  歧義物種對應數: {len(sp_map)}")
    print(f"  樣本→國別對應數: {len(sample_country)}")

    if sample_country:
        from collections import Counter
        cc = Counter(sample_country.values())
        for c, n in cc.most_common():
            print(f"    {c}: {n}")

    print("\n=== Step 2: 讀新 ASV tables (合併歧義為 spp.) ===")
    new_data = defaultdict(lambda: defaultdict(int))
    sample_list = []
    sample_total_new = {}

    for batch in ["FS1", "FS2"]:
        for tbl in sorted(RESULTS.joinpath(batch).glob("*_ASV_table.txt")):
            sample = tbl.stem.replace("_ASV_table", "")
            full_id = f"{batch}/{sample}"
            sample_list.append(full_id)
            counts = parse_table(tbl)
            sample_total_new[full_id] = sum(counts.values())
            for target, n in counts.items():
                sp = target_to_species(target)
                merged_sp = sp_map.get(sp, sp)
                new_data[merged_sp][full_id] += n

    print(f"  樣本: {len(sample_list)}")
    print(f"  新版物種數 (含 spp.): {len(new_data)}")

    print("\n=== Step 3: 讀舊 OTU 97% tables ===")
    old_data = defaultdict(lambda: defaultdict(int))
    sample_total_old = {}
    for batch in ["FS1", "FS2"]:
        for tbl in sorted(OLD_DIRS[batch].glob("*_table.txt")):
            sample = tbl.stem.replace("_table", "")
            full_id = f"{batch}/{sample}"
            counts = parse_table(tbl)
            sample_total_old[full_id] = sum(counts.values())
            for target, n in counts.items():
                sp = target_to_species(target)
                old_data[sp][full_id] += n
    print(f"  舊版物種數: {len(old_data)}")

    # === 寫 ASV 彙總 (species × sample) ===
    out_new = OUT_DIR / "ASV_consolidated_species_x_sample.tsv"
    write_table(out_new, new_data, sample_list, sample_country)
    print(f"  寫: {out_new.name}")

    out_old = OUT_DIR / "OLD_OTU97_species_x_sample.tsv"
    write_table(out_old, old_data, sample_list, sample_country)
    print(f"  寫: {out_old.name}")

    # === 國別匯總 ===
    print("\n=== Step 4: 國別匯總 ===")
    countries = sorted(set(sample_country.values()))
    new_country = aggregate_by_country(new_data, sample_country, countries)
    old_country = aggregate_by_country(old_data, sample_country, countries)

    out_new_c = OUT_DIR / "ASV_by_country.tsv"
    write_country_table(out_new_c, new_country, countries, sample_country)
    print(f"  寫: {out_new_c.name}")

    out_old_c = OUT_DIR / "OLD_OTU97_by_country.tsv"
    write_country_table(out_old_c, old_country, countries, sample_country)
    print(f"  寫: {out_old_c.name}")

    # === 新舊差異 ===
    print("\n=== Step 5: 新舊差異 ===")
    new_sp = set(new_data.keys())
    old_sp = set(old_data.keys())
    only_new = sorted(new_sp - old_sp)
    only_old = sorted(old_sp - new_sp)
    both = new_sp & old_sp

    print(f"  新版獨有: {len(only_new)}  舊版獨有: {len(only_old)}  共同: {len(both)}")

    diff_file = OUT_DIR / "diff_new_vs_old.tsv"
    with open(diff_file, "w", encoding="utf-8") as f:
        f.write("category\tspecies\tnew_total\told_total\n")
        for sp in only_new:
            f.write(f"new_only\t{sp}\t{sum(new_data[sp].values())}\t0\n")
        for sp in only_old:
            f.write(f"old_only\t{sp}\t0\t{sum(old_data[sp].values())}\n")
        for sp in sorted(both):
            f.write(f"both\t{sp}\t{sum(new_data[sp].values())}\t{sum(old_data[sp].values())}\n")
    print(f"  寫: {diff_file.name}")

    # === sample reads 對比 ===
    total_diff = OUT_DIR / "sample_total_reads_compare.tsv"
    with open(total_diff, "w", encoding="utf-8") as f:
        f.write("sample\tcountry\tnew_ASV_reads\told_OTU97_reads\tdiff\tretention_pct\n")
        for s in sample_list:
            n = sample_total_new.get(s, 0)
            o = sample_total_old.get(s, 0)
            pct = (n / o * 100) if o > 0 else 0
            country = sample_country.get(s, "?")
            f.write(f"{s}\t{country}\t{n}\t{o}\t{n - o}\t{pct:.1f}\n")
    print(f"  寫: {total_diff.name}")

    print("\n完成。輸出皆於：", OUT_DIR)


def write_table(path, data, sample_list, sample_country):
    """寫 species × sample table，附國家欄位。"""
    with open(path, "w", encoding="utf-8") as f:
        # header: country row
        f.write("Country\t" + "\t".join(sample_country.get(s, "?") for s in sample_list) + "\tTotal\n")
        f.write("Species\t" + "\t".join(sample_list) + "\tTotal\n")
        rows = sorted(
            [(sum(data[sp].values()), sp, data[sp]) for sp in data],
            reverse=True
        )
        for total, sp, samp_counts in rows:
            row = [sp] + [str(samp_counts.get(s, 0)) for s in sample_list] + [str(total)]
            f.write("\t".join(row) + "\n")


def aggregate_by_country(data, sample_country, countries):
    """{species: {country: reads}}"""
    out = defaultdict(lambda: defaultdict(int))
    for sp, samp_counts in data.items():
        for s, n in samp_counts.items():
            c = sample_country.get(s, "Unknown")
            out[sp][c] += n
    return out


def write_country_table(path, data, countries, sample_country):
    """rows = species, cols = countries (含 sample 數)，加總計欄。"""
    from collections import Counter
    cc = Counter(sample_country.values())
    with open(path, "w", encoding="utf-8") as f:
        f.write("Species\t" + "\t".join(f"{c}(n={cc.get(c,0)})" for c in countries) + "\tTotal\n")
        rows = sorted(
            [(sum(data[sp].values()), sp, data[sp]) for sp in data],
            reverse=True
        )
        for total, sp, country_counts in rows:
            row = [sp] + [str(country_counts.get(c, 0)) for c in countries] + [str(total)]
            f.write("\t".join(row) + "\n")


if __name__ == "__main__":
    main()

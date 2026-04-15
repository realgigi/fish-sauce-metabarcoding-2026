"""
Part A: 產出歧義 ASV 代表序列 FASTA，供手動 NCBI BLAST 審核

策略：
  - 對每組歧義物種對，選取讀數最高的 ASV 作為代表
  - Header 標註: 物種對、reads、檢出國別
  - 輸出可直接上傳 NCBI web BLAST 的 FASTA

用法：
  python extract_ambiguous_asvs.py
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

AUDIT = ROOT / "audit" / "multi_hit_ambiguous.tsv"
INTERMEDIATE = ROOT / "intermediate"
OUT_DIR = ROOT / "audit"
EXCEL = PROJECT / "魚露清單3 (2).xlsx"


def load_sample_country() -> dict[str, str]:
    """樣本代號 → 國別"""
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


def load_asv_sequence(batch: str, sample: str, asv_id: str) -> str | None:
    """從樣本的 ASV fasta 中抽出指定 ASV_id 的序列"""
    asv_fa = INTERMEDIATE / batch / f"{sample}_asv.fasta"
    if not asv_fa.exists():
        return None
    with open(asv_fa, encoding="utf-8") as f:
        capture = False
        seq = []
        for line in f:
            line = line.rstrip()
            if line.startswith(">"):
                if capture:
                    break
                head = line[1:].split(";")[0]
                if head == asv_id:
                    capture = True
                    continue
            elif capture:
                seq.append(line)
        return "".join(seq) if seq else None


def main():
    sample_country = load_sample_country()

    # 讀 audit，按物種對分組
    if not AUDIT.exists():
        print(f"✘ 找不到 {AUDIT}", file=sys.stderr)
        return 1

    # pair_key → [(size, sample, batch, asv_id, species_list), ...]
    pairs = defaultdict(list)
    with open(AUDIT, encoding="utf-8") as f:
        f.readline()  # header
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 7:
                continue
            sample, batch, asv_id, asv_size, hit_count, max_id, sp_list = parts[:7]
            pair_key = sp_list  # 以 species list 字串當 key
            pairs[pair_key].append({
                "size": int(asv_size),
                "sample": sample,
                "batch": batch,
                "asv_id": asv_id,
                "species": sp_list,
                "max_id": float(max_id),
            })

    print(f"總歧義物種對類別: {len(pairs)}")

    # 對每組 pair，選讀數最高的 ASV 作代表
    # 同一 pair 可能多個 ASV 序列不同（需區分），取前 2 個代表
    fasta_out = OUT_DIR / "ambiguous_ASVs_for_BLAST.fasta"
    info_out = OUT_DIR / "ambiguous_ASVs_info.tsv"

    n_written = 0
    info_rows = []

    with open(fasta_out, "w", encoding="utf-8") as fa:
        for pair_key, items in sorted(pairs.items(), key=lambda x: -sum(i["size"] for i in x[1])):
            items.sort(key=lambda x: -x["size"])
            # 取前 2 個代表（可能是不同序列）
            taken = 0
            seen_seqs = set()
            for item in items:
                if taken >= 2:
                    break
                seq = load_asv_sequence(item["batch"], item["sample"], item["asv_id"])
                if not seq or seq in seen_seqs:
                    continue
                seen_seqs.add(seq)
                taken += 1

                # 統計該 pair 在各國分布
                countries = defaultdict(int)
                for it in items:
                    full_id = f"{it['batch']}/{it['sample']}"
                    c = sample_country.get(full_id, "?")
                    countries[c] += it["size"]
                country_str = ";".join(f"{c}={n}" for c, n in sorted(countries.items(), key=lambda x: -x[1]))

                full_id = f"{item['batch']}/{item['sample']}"
                country = sample_country.get(full_id, "?")
                header = (
                    f">ambig_{n_written+1:03d}|{pair_key.replace(';', '_or_')}"
                    f"|top_reads={item['size']}|from={full_id}|country={country}"
                )
                fa.write(header + "\n")
                # wrap 60 chars
                for i in range(0, len(seq), 60):
                    fa.write(seq[i:i+60] + "\n")

                info_rows.append({
                    "rep_id": f"ambig_{n_written+1:03d}",
                    "species_pair": pair_key,
                    "top_reads_asv": item["size"],
                    "rep_from": full_id,
                    "rep_country": country,
                    "total_pair_reads": sum(i["size"] for i in items),
                    "country_distribution": country_str,
                    "num_samples": len(items),
                    "seq_length": len(seq),
                    "sequence": seq,
                })
                n_written += 1

    # 寫 info.tsv
    with open(info_out, "w", encoding="utf-8") as f:
        f.write("rep_id\tspecies_pair\ttop_reads_asv\trep_from\trep_country\ttotal_pair_reads\tcountry_distribution\tnum_samples\tseq_length\n")
        for r in info_rows:
            f.write(
                f"{r['rep_id']}\t{r['species_pair']}\t{r['top_reads_asv']}\t"
                f"{r['rep_from']}\t{r['rep_country']}\t{r['total_pair_reads']}\t"
                f"{r['country_distribution']}\t{r['num_samples']}\t{r['seq_length']}\n"
            )

    print(f"\n已寫入 {n_written} 條代表序列:")
    print(f"  FASTA: {fasta_out}")
    print(f"  資訊:  {info_out}")

    # 簡易統計：列出 top 10 pair
    print("\n=== 歧義物種對 (按總讀數排序) Top 10 ===")
    pair_totals = [(sum(i["size"] for i in items), pair) for pair, items in pairs.items()]
    pair_totals.sort(reverse=True)
    for i, (total, pair) in enumerate(pair_totals[:10], 1):
        print(f"  {i:2d}. [{total:>10,} reads] {pair}")

    return 0


if __name__ == "__main__":
    sys.exit(main())

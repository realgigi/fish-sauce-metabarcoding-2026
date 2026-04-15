"""
自動 NCBI BLAST 審核歧義 ASV

策略:
  1. 讀 audit/ambiguous_ASVs_for_BLAST.fasta 每條序列
  2. 提交 NCBI megablast (nt DB, Actinopterygii taxid=7898)
  3. 儲存 XML 結果（避免重跑）
  4. 解析：分 Tier 1 (mitochondrion, complete genome) 與 Tier 2 (其他)
  5. 產出分類報告：
     - 真 12S 無法分辨 (Tier 1 仍多物種 100%)
     - DB 可能誤鑑 (Tier 1 單物種 100%，但我們 DB 給多物種)
     - 數據不足 (無 Tier 1 hits)

注意: 每條約 1-2 分鐘，29 條預計 30-60 分鐘。會自動儲存避免重跑。
"""
from __future__ import annotations

import json
import re
import sys
import time
from collections import defaultdict
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

from Bio.Blast import NCBIWWW, NCBIXML
from Bio import SeqIO

ROOT = Path(__file__).resolve().parents[1]
FASTA_IN = ROOT / "audit" / "ambiguous_ASVs_for_BLAST.fasta"
BLAST_DIR = ROOT / "audit" / "blast_xml"
REPORT = ROOT / "audit" / "blast_report.tsv"
SUMMARY = ROOT / "audit" / "blast_summary.md"

BLAST_DIR.mkdir(parents=True, exist_ok=True)

# BLAST 參數
ENTREZ_QUERY = "Actinopterygii[Organism] OR Chondrichthyes[Organism]"
DB = "nt"
PROGRAM = "blastn"       # NCBIWWW 只接受 blastn/blastp/...
MEGABLAST = True         # 透過參數啟用 megablast
HITLIST = 50  # top 50 hits per query


def sanitize_filename(name: str) -> str:
    """Windows 不接受 | \\ / : * ? " < > 等字元。"""
    safe = re.sub(r'[|\\/:*?"<>]', "_", name)
    # 只保留 prefix ambig_XXX
    m = re.match(r"^(ambig_\d+)", name)
    return m.group(1) if m else safe[:60]


def run_blast(seq_id: str, seq: str) -> str | None:
    """對單一序列做 BLAST，回傳 XML 路徑。已做過就跳過。"""
    safe_id = sanitize_filename(seq_id)
    xml_path = BLAST_DIR / f"{safe_id}.xml"
    if xml_path.exists() and xml_path.stat().st_size > 1000:
        return str(xml_path)

    print(f"  → BLAST {safe_id} (len={len(seq)})...", flush=True)
    t0 = time.time()
    try:
        result = NCBIWWW.qblast(
            PROGRAM, DB, seq,
            entrez_query=ENTREZ_QUERY,
            hitlist_size=HITLIST,
            megablast=MEGABLAST,
        )
        xml_content = result.read()
        result.close()
        xml_path.write_text(xml_content, encoding="utf-8")
        dt = time.time() - t0
        print(f"    ✔ {dt:.0f}s → {xml_path.name}", flush=True)
        return str(xml_path)
    except Exception as e:
        print(f"    ✘ FAIL: {e}", flush=True)
        return None


def parse_hit_description(desc: str) -> dict:
    """解析 hit 描述，抽出物種名與是否為 whole mitogenome。"""
    # 典型 desc:
    # "Encrasicholina heteroloba mitochondrion, complete genome"
    # "Encrasicholina punctifer 12S ribosomal RNA gene, partial sequence"
    is_mitogenome = bool(re.search(r"mitochondrion.{0,10}complete.{0,10}genome", desc, re.I))
    # 抽物種名（前兩個字通常是 Genus species）
    m = re.match(r"([A-Z][a-z]+)\s+([a-z]+(?:\s+[a-z]+)?)", desc)
    if m:
        species = f"{m.group(1)}_{m.group(2).split()[0]}"
    else:
        species = "?"
    return {"species": species, "is_mitogenome": is_mitogenome, "desc": desc[:120]}


def parse_blast_xml(xml_path: str) -> dict:
    """解析 BLAST XML，分 Tier 1 (mitogenome) / Tier 2 hits。"""
    tier1 = []  # whole mitogenome hits
    tier2 = []
    try:
        with open(xml_path, encoding="utf-8") as f:
            records = list(NCBIXML.parse(f))
        if not records:
            return {"tier1": [], "tier2": [], "error": "no records"}
        record = records[0]
        for alignment in record.alignments:
            desc = alignment.hit_def
            info = parse_hit_description(desc)
            # 取最佳 HSP
            best = max(alignment.hsps, key=lambda h: h.identities / h.align_length if h.align_length else 0)
            identity_pct = (best.identities / best.align_length * 100) if best.align_length else 0
            entry = {
                "species": info["species"],
                "is_mitogenome": info["is_mitogenome"],
                "identity": identity_pct,
                "align_length": best.align_length,
                "query_coverage": best.align_length / record.query_length * 100 if record.query_length else 0,
                "desc": info["desc"],
                "accession": alignment.accession,
            }
            if info["is_mitogenome"]:
                tier1.append(entry)
            else:
                tier2.append(entry)
        return {"tier1": tier1, "tier2": tier2, "query_length": record.query_length}
    except Exception as e:
        return {"tier1": [], "tier2": [], "error": str(e)}


def classify(tier1: list, tier2: list, our_pair_species: list[str]) -> str:
    """分類結論"""
    # 只看 100% identity 的 hits
    t1_100 = [h for h in tier1 if h["identity"] >= 99.9]
    t2_100 = [h for h in tier2 if h["identity"] >= 99.9]

    t1_species = set(h["species"] for h in t1_100)
    t2_species = set(h["species"] for h in t2_100)

    if not tier1:
        return "NO_MITOGENOME_DATA"
    if len(t1_species) == 0:
        return "NO_TIER1_100%"
    if len(t1_species) == 1:
        sp = list(t1_species)[0]
        # 該單一物種是否在我們的歧義對中？
        our_set = set(s.strip() for s in our_pair_species)
        if sp in our_set:
            return f"TIER1_SINGLE_SPECIES→{sp}"
        else:
            return f"TIER1_UNEXPECTED→{sp}"
    # 多物種 100% in Tier 1
    return f"TIER1_AMBIGUOUS[{','.join(sorted(t1_species))}]"


def main():
    if not FASTA_IN.exists():
        print(f"✘ 找不到 {FASTA_IN}", file=sys.stderr)
        return 1

    # 讀全部序列 (指定 UTF-8 避免 Windows cp950 問題)
    with open(FASTA_IN, encoding="utf-8") as fh:
        records = list(SeqIO.parse(fh, "fasta"))
    print(f"讀入 {len(records)} 條代表序列")
    print(f"預計耗時: {len(records)} × 1-2 分鐘 = {len(records)}-{len(records)*2} 分鐘\n")

    # 逐條提交
    all_results = []
    for i, rec in enumerate(records, 1):
        safe = sanitize_filename(rec.id)
        print(f"[{i}/{len(records)}] {safe}")
        xml = run_blast(rec.id, str(rec.seq))
        if not xml:
            all_results.append({"id": rec.id, "error": "BLAST failed"})
            continue
        parsed = parse_blast_xml(xml)
        # 抽原 pair species
        # header format: ambig_XXX|SpeciesA_or_SpeciesB|...
        parts = rec.id.split("|")
        pair_text = parts[1] if len(parts) > 1 else ""
        pair_species = [s.strip() for s in pair_text.split("_or_")]
        classification = classify(parsed.get("tier1", []), parsed.get("tier2", []), pair_species)

        all_results.append({
            "id": rec.id,
            "pair": pair_text,
            "country": next((p.split("=")[1] for p in parts if p.startswith("country=")), "?"),
            "top_reads": next((p.split("=")[1] for p in parts if p.startswith("top_reads=")), "?"),
            "classification": classification,
            "tier1_count": len(parsed.get("tier1", [])),
            "tier2_count": len(parsed.get("tier2", [])),
            "tier1_100%_species": sorted(set(h["species"] for h in parsed.get("tier1", []) if h["identity"] >= 99.9)),
            "tier2_100%_species": sorted(set(h["species"] for h in parsed.get("tier2", []) if h["identity"] >= 99.9)),
            "top_tier1": parsed.get("tier1", [])[:3],
        })
        print(f"    → {classification}")

        # 每筆間隔以免被 rate limit
        if i < len(records):
            time.sleep(3)

    # 產出 TSV 報告
    with open(REPORT, "w", encoding="utf-8") as f:
        f.write("rep_id\tpair\tcountry\ttop_reads_asv\tclassification\ttier1_hits\ttier2_hits\ttier1_100_species\ttier2_100_species\n")
        for r in all_results:
            if "error" in r:
                f.write(f"{r['id']}\t\t\t\t{r['error']}\t0\t0\t\t\n")
                continue
            f.write(
                f"{r['id']}\t{r['pair']}\t{r['country']}\t{r['top_reads']}\t"
                f"{r['classification']}\t{r['tier1_count']}\t{r['tier2_count']}\t"
                f"{';'.join(r['tier1_100%_species'])}\t{';'.join(r['tier2_100%_species'])}\n"
            )

    # 產出 Markdown 摘要
    with open(SUMMARY, "w", encoding="utf-8") as f:
        f.write("# NCBI BLAST 歧義 ASV 審核報告\n\n")
        f.write(f"- 代表序列數: {len(all_results)}\n")
        from collections import Counter
        cls_count = Counter(r.get("classification", "ERROR") for r in all_results)
        f.write(f"- 分類統計:\n")
        for c, n in cls_count.most_common():
            f.write(f"  - `{c}`: {n}\n")
        f.write("\n## 詳細結果\n\n")
        for r in all_results:
            if "error" in r:
                continue
            f.write(f"### {r['id']}\n")
            f.write(f"- **物種對**: `{r['pair']}`\n")
            f.write(f"- **最高 reads**: {r['top_reads']}  /  **國別**: {r['country']}\n")
            f.write(f"- **Tier 1 (mitogenome)**: {r['tier1_count']} hits  /  Tier 2: {r['tier2_count']}\n")
            f.write(f"- **結論**: `{r['classification']}`\n")
            if r['tier1_100%_species']:
                f.write(f"- **Tier 1 100% 物種**: {', '.join(r['tier1_100%_species'])}\n")
            if r['top_tier1']:
                f.write("- Top Tier 1 hits:\n")
                for h in r['top_tier1']:
                    f.write(f"  - `{h['species']}` id={h['identity']:.1f}%, acc={h['accession']}\n")
            f.write("\n")

    print(f"\n=== 完成 ===")
    print(f"  TSV: {REPORT}")
    print(f"  摘要: {SUMMARY}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

"""
合併兩個 ref DB:
  Myfish_v6a (新, 1981 species) + Myfish_vF 中新版沒有的物種 (94 species)
  → Myfish_combined.fasta (給魚露分析用，不污染正式 eDNA pipeline)
"""
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
PROJECT = ROOT.parent
NEW_REF = Path("C:/Users/user/Desktop/AI/eDNA_Analysis/references/Myfish_v6a.fasta")
OLD_REF = PROJECT / "Myfish_vF.fasta"
OUT = ROOT / "refs" / "Myfish_combined.fasta"
LOG = ROOT / "refs" / "merge_log.txt"


def parse_fasta(path: Path):
    """yield (header, species, sequence) tuples."""
    if not path.exists():
        return
    with open(path, encoding="utf-8") as f:
        header = None
        seq_lines = []
        for line in f:
            line = line.rstrip()
            if line.startswith(">"):
                if header:
                    sp = header.split("$", 1)[1] if "$" in header else header
                    yield header, sp, "".join(seq_lines)
                header = line[1:]
                seq_lines = []
            else:
                seq_lines.append(line)
        if header:
            sp = header.split("$", 1)[1] if "$" in header else header
            yield header, sp, "".join(seq_lines)


def main():
    print("讀新 DB...")
    new_entries = list(parse_fasta(NEW_REF))
    new_species = set(sp for _, sp, _ in new_entries)
    print(f"  新版: {len(new_entries)} 序列, {len(new_species)} 物種")

    print("讀舊 DB...")
    old_entries = list(parse_fasta(OLD_REF))
    old_species = set(sp for _, sp, _ in old_entries)
    print(f"  舊版: {len(old_entries)} 序列, {len(old_species)} 物種")

    missing = sorted(old_species - new_species)
    print(f"\n舊版有但新版沒有: {len(missing)} 物種")

    # 從舊版抽出這些物種的所有序列
    OUT.parent.mkdir(parents=True, exist_ok=True)
    added = 0
    log_lines = []
    with open(OUT, "w", encoding="utf-8") as out:
        # 1) 寫入全部新 DB
        for h, _, seq in new_entries:
            out.write(f">{h}\n{seq}\n")
        # 2) 從舊 DB 補缺失物種
        added_species = set()
        for h, sp, seq in old_entries:
            if sp in missing:
                # 加 prefix 標示來源 (避免 ID 衝突)
                new_h = f"{h}|src=vF" if "src=" not in h else h
                out.write(f">{new_h}\n{seq}\n")
                added += 1
                added_species.add(sp)
        log_lines.append(f"合併完成: {OUT}")
        log_lines.append(f"  新版貢獻: {len(new_entries)} 序列")
        log_lines.append(f"  舊版補入: {added} 序列 ({len(added_species)} 物種)")
        log_lines.append(f"  合計: {len(new_entries) + added} 序列")
        log_lines.append("")
        log_lines.append("補入物種清單:")
        for sp in sorted(added_species):
            log_lines.append(f"  + {sp}")

    LOG.write_text("\n".join(log_lines), encoding="utf-8")
    for line in log_lines[:6]:
        print(line)
    print(f"\n詳細 log: {LOG}")


if __name__ == "__main__":
    main()

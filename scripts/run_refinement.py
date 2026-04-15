"""
魚露 eDNA 精修流程 (2026)
==========================

對 2023 年產出的 60 個樣本做 ASV-level 精修分析，加入嵌合體濾除、
UNOISE3 ASV 去噪、多 hit 歧義審核。

一次性獨立腳本 — 不依賴、不修改 AI\\eDNA_Analysis 正式流程。

用法:
    python run_refinement.py                  # 跑全部 60 樣本
    python run_refinement.py --batch FS1      # 只跑 FS1
    python run_refinement.py --sample A1      # 只跑 A1
    python run_refinement.py --dryrun         # 只列樣本不跑
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
import time
from collections import defaultdict
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ============================================================
# 路徑設定（唯讀引用外部資源）
# ============================================================

ROOT = Path(__file__).resolve().parents[1]         # refinement_2026/
PROJECT_ROOT = ROOT.parent                          # 魚露/

# 外部工具與資料（唯讀）
AI_ROOT = Path("C:/Users/user/Desktop/AI/eDNA_Analysis")
VSEARCH = AI_ROOT / "tools" / "vsearch.exe"
# 使用原本魚露專用 DB (印太物種覆蓋較好)，精修重點在 chimera + ASV，非 DB 替換
REF_DB = Path("C:/Users/user/Desktop/魚露/Myfish_vF.fasta")

# 輸入與輸出
INPUT_BATCHES = {
    "FS1": PROJECT_ROOT / "FS1",
    "FS2": PROJECT_ROOT / "FS2",
}
INTERMEDIATE = ROOT / "intermediate"
RESULTS = ROOT / "results"
AUDIT = ROOT / "audit"
LOGS = ROOT / "logs"

# ============================================================
# 工具函式
# ============================================================

def log(msg: str, logfile: Path | None = None) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line, flush=True)
    if logfile:
        with open(logfile, "a", encoding="utf-8") as f:
            f.write(line + "\n")


def run_cmd(cmd: str, description: str, logfile: Path) -> bool:
    with open(logfile, "a", encoding="utf-8") as f:
        f.write(f"\n[{datetime.now()}] {description}\n{cmd}\n")
        f.flush()
        try:
            subprocess.run(cmd, shell=True, check=True, stdout=f, stderr=subprocess.STDOUT)
            return True
        except subprocess.CalledProcessError as e:
            print(f"  ✘ {description} 失敗 (exit {e.returncode}) → 看 {logfile.name}", flush=True)
            return False


# ============================================================
# 單一樣本處理
# ============================================================

def process_sample(
    sample_id: str, batch: str, input_dir: Path, logfile: Path
) -> dict | None:
    """對一個樣本跑完整精修流程，回傳 ASV stats dict。"""
    input_fasta = input_dir / f"{sample_id}_trimlengh.fasta"
    if not input_fasta.exists():
        log(f"  ⚠ {sample_id}: 找不到 {input_fasta.name}，跳過", logfile)
        return None

    mid_dir = INTERMEDIATE / batch
    res_dir = RESULTS / batch
    mid_dir.mkdir(parents=True, exist_ok=True)
    res_dir.mkdir(parents=True, exist_ok=True)

    derep = mid_dir / f"{sample_id}_derep.fasta"
    nonchim = mid_dir / f"{sample_id}_nonchimera.fasta"
    asv = mid_dir / f"{sample_id}_asv.fasta"

    tbl_asv = res_dir / f"{sample_id}_ASV_table.txt"
    tbl_99 = res_dir / f"{sample_id}_OTU99_table.txt"
    tbl_97 = res_dir / f"{sample_id}_OTU97_table.txt"

    log(f"▶ {sample_id}", logfile)
    t0 = time.time()

    # Step 1: derep
    cmd = (
        f'"{VSEARCH}" --derep_fulllength "{input_fasta}" '
        f'--sizein --sizeout --minuniquesize 2 '
        f'--fasta_width 0 --output "{derep}"'
    )
    if not run_cmd(cmd, f"[{sample_id}] Step 1: derep", logfile):
        return None

    # Step 2: chimera removal (uchime3_denovo)
    cmd = (
        f'"{VSEARCH}" --uchime3_denovo "{derep}" '
        f'--sizein --sizeout --fasta_width 0 '
        f'--nonchimeras "{nonchim}"'
    )
    if not run_cmd(cmd, f"[{sample_id}] Step 2: uchime3", logfile):
        return None

    # Step 3: UNOISE3 ASV
    cmd = (
        f'"{VSEARCH}" --cluster_unoise "{nonchim}" '
        f'--minsize 4 --sizein --sizeout --fasta_width 0 '
        f'--centroids "{asv}"'
    )
    if not run_cmd(cmd, f"[{sample_id}] Step 3: UNOISE3", logfile):
        return None

    # Step 4: mapping (3 個 ID 閾值)
    for tag, identity, outpath in [
        ("ASV", "1.00", tbl_asv),
        ("OTU99", "0.99", tbl_99),
        ("OTU97", "0.97", tbl_97),
    ]:
        cmd = (
            f'"{VSEARCH}" --usearch_global "{asv}" '
            f'--db "{REF_DB}" --id {identity} '
            f'--otutabout "{outpath}" --threads 8 --fasta_width 0'
        )
        if not run_cmd(cmd, f"[{sample_id}] Step 4 mapping {tag}", logfile):
            return None

    # 統計 ASV 數量
    asv_count = 0
    total_size = 0
    try:
        with open(asv, encoding="utf-8") as f:
            for line in f:
                if line.startswith(">"):
                    asv_count += 1
                    m = re.search(r"size=(\d+)", line)
                    if m:
                        total_size += int(m.group(1))
    except Exception:
        pass

    elapsed = time.time() - t0
    log(f"  ✔ {sample_id} 完成 ({elapsed:.1f}s) — ASVs: {asv_count}, reads: {total_size}", logfile)

    return {
        "sample": sample_id,
        "batch": batch,
        "asv_count": asv_count,
        "total_size": total_size,
        "asv_fasta": asv,
        "tbl_asv": tbl_asv,
    }


# ============================================================
# 多 hit 審核：同 ASV 序列命中 >1 物種高 identity 的情況
# ============================================================

def multi_hit_audit(all_results: list[dict], logfile: Path) -> None:
    """對每個樣本的 ASV fasta 做 usearch_global --top_hits_only 0 --maxaccepts 10
    找出命中 ≥2 物種 ≥97% 的 ASV。"""
    log("\n=== 多 hit 審核 ===", logfile)
    audit_file = AUDIT / "multi_hit_ambiguous.tsv"
    with open(audit_file, "w", encoding="utf-8") as f:
        f.write("sample\tbatch\tasv_id\tasv_size\thit_count\tmax_identity\tspecies_list\n")

    for res in all_results:
        if not res:
            continue
        sample_id = res["sample"]
        batch = res["batch"]
        asv_fa = res["asv_fasta"]
        if not asv_fa.exists():
            continue

        # 呼叫 vsearch 輸出 blast-like (userout)
        userout = INTERMEDIATE / batch / f"{sample_id}_blastout.tsv"
        cmd = (
            f'"{VSEARCH}" --usearch_global "{asv_fa}" '
            f'--db "{REF_DB}" --id 0.97 '
            f'--maxaccepts 10 --maxrejects 32 --top_hits_only '
            f'--userout "{userout}" '
            f'--userfields "query+target+id+alnlen" '
            f'--threads 8'
        )
        run_cmd(cmd, f"[{sample_id}] multi-hit BLAST", logfile)

        # 解析 userout
        hits = defaultdict(list)
        if userout.exists():
            with open(userout, encoding="utf-8") as uf:
                for line in uf:
                    parts = line.rstrip().split("\t")
                    if len(parts) >= 4:
                        qid, target, ident, alen = parts[:4]
                        hits[qid].append((target, float(ident)))

        # 從 ASV fasta 取 query 的 size=
        asv_sizes = {}
        with open(asv_fa, encoding="utf-8") as af:
            for line in af:
                if line.startswith(">"):
                    head = line[1:].strip().split(";")[0]
                    m = re.search(r"size=(\d+)", line)
                    asv_sizes[head] = int(m.group(1)) if m else 0

        # 寫出歧義（命中 ≥2 distinct species）
        # 參考庫格式: "12S0435$Carcharhinus_sorrah"，以 $ 分隔 accession 與 species
        with open(audit_file, "a", encoding="utf-8") as f:
            for qid, hitlist in hits.items():
                qid_clean = qid.split(";")[0]
                species = set()
                for target, _ident in hitlist:
                    target_clean = target.split(";")[0]
                    if "$" in target_clean:
                        sp = target_clean.split("$", 1)[1]
                    else:
                        sp = target_clean
                    species.add(sp)
                species = sorted(species)
                if len(species) >= 2:
                    qsize = asv_sizes.get(qid_clean, 0)
                    max_id = max(h[1] for h in hitlist)
                    f.write(
                        f"{sample_id}\t{batch}\t{qid_clean}\t{qsize}\t{len(species)}\t{max_id:.2f}\t"
                        + ";".join(species[:8])
                        + "\n"
                    )

    log(f"  審核檔案：{audit_file}", logfile)


# ============================================================
# 主程式
# ============================================================

def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--batch", choices=["FS1", "FS2"], help="只跑指定批次")
    ap.add_argument("--sample", help="只跑指定樣本 (e.g. A1 or B5)")
    ap.add_argument("--dryrun", action="store_true", help="只列樣本不執行")
    ap.add_argument("--skip-audit", action="store_true", help="跳過多 hit 審核")
    args = ap.parse_args()

    # 工具檢查
    missing = []
    if not VSEARCH.exists():
        missing.append(f"VSEARCH: {VSEARCH}")
    if not REF_DB.exists():
        missing.append(f"REF_DB: {REF_DB}")
    if missing:
        print("✘ 找不到必要檔案：", file=sys.stderr)
        for m in missing:
            print(f"    {m}", file=sys.stderr)
        return 1

    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    logfile = LOGS / f"run_{ts}.log"
    LOGS.mkdir(parents=True, exist_ok=True)

    log(f"=== 魚露 eDNA 精修流程 ===", logfile)
    log(f"VSEARCH: {VSEARCH}", logfile)
    log(f"REF_DB:  {REF_DB}", logfile)
    log(f"OUTPUT:  {ROOT}", logfile)
    log("", logfile)

    # 蒐集樣本
    samples = []  # [(sample_id, batch, input_dir), ...]
    batches = [args.batch] if args.batch else ["FS1", "FS2"]
    for batch in batches:
        input_dir = INPUT_BATCHES[batch]
        if not input_dir.is_dir():
            log(f"⚠ 找不到批次資料夾：{input_dir}", logfile)
            continue
        for fa in sorted(input_dir.glob("*_trimlengh.fasta")):
            sid = fa.stem.replace("_trimlengh", "")
            if args.sample and sid != args.sample:
                continue
            samples.append((sid, batch, input_dir))

    log(f"待處理樣本：{len(samples)}", logfile)
    if args.dryrun:
        for sid, batch, _ in samples:
            print(f"  {batch}/{sid}")
        return 0

    if not samples:
        log("✘ 沒有可處理的樣本", logfile)
        return 1

    # 依序處理（vsearch 本身會多緒，不再並行）
    all_results = []
    t0 = time.time()
    for i, (sid, batch, input_dir) in enumerate(samples, 1):
        log(f"\n[{i}/{len(samples)}] {batch}/{sid}", logfile)
        res = process_sample(sid, batch, input_dir, logfile)
        all_results.append(res)

    # 多 hit 審核
    if not args.skip_audit:
        multi_hit_audit(all_results, logfile)

    # 總結
    ok = sum(1 for r in all_results if r)
    elapsed = time.time() - t0
    mins, secs = int(elapsed // 60), int(elapsed % 60)
    log(f"\n=== 完成 ===", logfile)
    log(f"  成功: {ok}/{len(samples)} 樣本", logfile)
    log(f"  耗時: {mins}m {secs}s", logfile)
    log(f"  結果: {RESULTS}", logfile)
    log(f"  審核: {AUDIT}", logfile)
    log(f"  日誌: {logfile}", logfile)

    return 0


if __name__ == "__main__":
    sys.exit(main())

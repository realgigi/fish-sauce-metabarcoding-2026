"""
最終產出：數據表 + 歧義 pair 的強證據/GBIF 推論標註
=====================================================

兩層標註:
  [STRONG] TIER1 BLAST 確認 (已於 audit_resolutions.tsv 為 RESOLVED_BY_TIER1)
  [LIKELY] GBIF 分布強烈偏向某物種 (檢出國 occurrence ratio >= 3:1)
  [UNCERTAIN] 兩物種分布相近 / 地理無法區分

產出:
  - final_consolidated_v2.xlsx
      sheet 1: by_sample (物種 × 60 樣本 reads)
      sheet 2: by_country_pct (物種 × 6 國 %)
      sheet 3: ambiguous_pair_inferences (每組歧義之 STRONG/LIKELY/UNCERTAIN)
      sheet 4: audit_full (原始 21 組 + BLAST + GBIF 合併)
"""
from __future__ import annotations

import re
import sys
from collections import defaultdict
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
PROJECT = ROOT.parent

RESULTS = ROOT / "results"
AUDIT = ROOT / "audit" / "multi_hit_ambiguous.tsv"
BLAST_REPORT = ROOT / "audit" / "blast_report.tsv"
GBIF_TSV = ROOT / "audit" / "gbif_distribution.tsv"
AUDIT_RES = RESULTS / "final" / "audit_resolutions.tsv"
OUT = RESULTS / "final" / "final_consolidated_v2.xlsx"
EXCEL = PROJECT / "魚露清單3 (2).xlsx"

# 國家對應
ISO_TO_CH = {
    "TH": "泰國", "VN": "越南", "PH": "菲律賓",
    "TW": "台灣", "JP": "日本", "KR": "韓國",
    "CN": "中國", "MY": "馬來西亞", "ID": "印尼",
}
CH_TO_ISO = {v: k for k, v in ISO_TO_CH.items()}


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


def load_pair_country_distribution() -> dict[str, dict[str, int]]:
    """從 multi_hit_ambiguous.tsv 算每個 pair 在各國的總 reads。"""
    sample_country = load_sample_country()
    pair_dist = defaultdict(lambda: defaultdict(int))
    if not AUDIT.exists():
        return pair_dist
    with open(AUDIT, encoding="utf-8") as f:
        f.readline()
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 7:
                continue
            sample, batch, asv_id, asv_size, hit_count, max_id, sp_list = parts[:7]
            pair_key = sp_list
            full_id = f"{batch}/{sample}"
            c = sample_country.get(full_id, "Unknown")
            pair_dist[pair_key][c] += int(asv_size)
    return pair_dist


def load_gbif_distribution() -> dict[str, dict[str, dict[str, int]]]:
    """{pair: {species: {iso_country: count}}}"""
    dist = defaultdict(lambda: defaultdict(dict))
    if not GBIF_TSV.exists():
        return dist
    with open(GBIF_TSV, encoding="utf-8") as f:
        header = f.readline().rstrip().split("\t")
        # header: pair, spp_label, member, gbif_key, TH(..), VN(..), ...
        # 取 ISO 碼
        iso_cols = []
        for h in header[4:]:
            m = re.match(r"^([A-Z]{2})", h)
            if m:
                iso_cols.append(m.group(1))
            else:
                iso_cols.append(h)
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 5:
                continue
            pair, spp_label, member, gbif_key = parts[:4]
            counts = {}
            for iso, val in zip(iso_cols, parts[4:]):
                try:
                    counts[iso] = int(val)
                except ValueError:
                    counts[iso] = 0
            dist[pair][member] = counts
    return dist


def load_audit_resolutions() -> dict[str, tuple[str, str]]:
    """{pair: (resolution, final_name)}"""
    out = {}
    if not AUDIT_RES.exists():
        return out
    with open(AUDIT_RES, encoding="utf-8") as f:
        f.readline()
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) >= 3:
                out[parts[0]] = (parts[1], parts[2])
    return out


def infer_likely_species(
    pair: str,
    pair_country_reads: dict[str, int],
    gbif_dist: dict[str, dict[str, int]],
    threshold: float = 3.0,
) -> tuple[str, str]:
    """以樣本檢出國為權重，對 GBIF occurrence 做加權比較，回傳 (classification, note)。
    classification: 'LIKELY_X' / 'UNCERTAIN'
    """
    if not gbif_dist or not pair_country_reads:
        return ("UNCERTAIN", "資料不足")

    members = list(gbif_dist.keys())
    if len(members) < 2:
        return ("UNCERTAIN", "僅單一成員")

    # 檢出國排序 (權重高者優先)
    detect_isos = []
    for c, reads in sorted(pair_country_reads.items(), key=lambda x: -x[1]):
        iso = CH_TO_ISO.get(c)
        if iso and reads > 0:
            detect_isos.append(iso)

    if not detect_isos:
        return ("UNCERTAIN", "無監測國 ISO 對應")

    # 每個 member 的加權 GBIF 分數 (用檢出國)
    scores = {}
    for m in members:
        m_counts = gbif_dist.get(m, {})
        score = sum(m_counts.get(iso, 0) for iso in detect_isos)
        scores[m] = score

    sorted_sc = sorted(scores.items(), key=lambda x: -x[1])
    top_m, top_s = sorted_sc[0]
    second_m, second_s = sorted_sc[1] if len(sorted_sc) > 1 else ("", 0)

    if top_s == 0 and second_s == 0:
        return ("UNCERTAIN", "檢出國在 GBIF 均無紀錄")

    if second_s == 0 and top_s > 0:
        return (f"LIKELY_{top_m}", f"僅 {top_m} 於檢出國有 GBIF 紀錄 ({top_s})")

    ratio = top_s / max(second_s, 1)
    top_country_str = ", ".join(f"{ISO_TO_CH.get(iso, iso)}" for iso in detect_isos[:3])
    if ratio >= threshold:
        return (
            f"LIKELY_{top_m}",
            f"檢出國 ({top_country_str}) GBIF: {top_m}={top_s} vs {second_m}={second_s} (ratio {ratio:.1f}×)",
        )
    else:
        return (
            "UNCERTAIN",
            f"檢出國 ({top_country_str}) GBIF: {top_m}={top_s} vs {second_m}={second_s} (ratio {ratio:.1f}×, 未達 3×)",
        )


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
    sp_to_spp, sp_to_pair = {}, {}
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
    print("=== 讀取所有審核資料 ===")
    sample_country = load_sample_country()
    audit_res = load_audit_resolutions()
    pair_country = load_pair_country_distribution()
    gbif_dist = load_gbif_distribution()
    sp_to_spp, sp_to_pair = load_ambiguous_map()

    # 對每個 KEPT_AS_SPP pair，做 GBIF 推論
    inferences = {}  # pair -> (STRONG/LIKELY/UNCERTAIN, final_name, note)
    for pair, (res, final_name) in audit_res.items():
        if res == "RESOLVED_BY_TIER1":
            inferences[pair] = ("STRONG", final_name, "TIER1 mitogenome BLAST 明確單一物種")
        elif res == "EXCLUDED":
            inferences[pair] = ("EXCLUDED", "(dropped)", "跨目混合低 reads，視為污染或誤鑑")
        else:
            # GBIF 推論
            pc = pair_country.get(pair, {})
            gd = gbif_dist.get(pair, {})
            cls, note = infer_likely_species(pair, pc, gd)
            if cls.startswith("LIKELY_"):
                inferences[pair] = ("LIKELY", cls.replace("LIKELY_", ""), note)
            else:
                inferences[pair] = ("UNCERTAIN", final_name, note)

    # 組合 final_data (絕對 reads)
    # 規則:
    #   STRONG   → 採用 Tier1 物種 (物種名純文字)
    #   LIKELY   → 採用 GBIF 推論物種 + 標註符號 †  (e.g., "Scomber japonicus†")
    #   UNCERTAIN→ 用 Genus spp. (保守)
    #   EXCLUDED → 從清單排除 (None)
    def resolve_species(sp: str) -> str | None:
        pair = sp_to_pair.get(sp)
        if pair:
            inf = inferences.get(pair)
            if inf:
                cls, final_name, _ = inf
                if cls == "EXCLUDED":
                    return None
                if cls == "STRONG":
                    return final_name  # 直接物種名
                if cls == "LIKELY":
                    return f"{final_name}†"  # GBIF 推論用 † 標註
                # UNCERTAIN → Genus spp.
                return sp_to_spp.get(sp, sp)
        return sp_to_spp.get(sp, sp)

    print("=== 彙總 ASV tables ===")
    final_data = defaultdict(lambda: defaultdict(int))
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
                    continue
                final_data[final_sp][full_id] += n

    from collections import Counter
    country_counts_n = Counter(sample_country.values())
    countries = sorted(country_counts_n.keys())
    by_country = defaultdict(lambda: defaultdict(int))
    for sp, d in final_data.items():
        for s, n in d.items():
            c = sample_country.get(s, "Unknown")
            by_country[sp][c] += n
    country_total = defaultdict(int)
    for sp, cd in by_country.items():
        for c, n in cd.items():
            country_total[c] += n

    # === 產出 xlsx ===
    print("=== 輸出 xlsx ===")
    wb = openpyxl.Workbook()

    bold = Font(bold=True)
    fill_strong = PatternFill("solid", fgColor="D5E3D5")  # 淡綠
    fill_likely = PatternFill("solid", fgColor="FFF3CC")  # 淡黃
    fill_uncertain = PatternFill("solid", fgColor="F2F2F2")  # 灰
    fill_excluded = PatternFill("solid", fgColor="F4CCCC")  # 淡紅
    fill_header = PatternFill("solid", fgColor="BDD7EE")

    # Sheet 1: by_sample
    ws1 = wb.active
    ws1.title = "by_sample"
    hdr1 = ["Country"] + [sample_country.get(s, "?") for s in sample_list] + ["Total"]
    hdr2 = ["Species"] + sample_list + ["Total"]
    ws1.append(hdr1)
    ws1.append(hdr2)
    for cell in ws1[1] + ws1[2]:
        cell.font = bold
        cell.fill = fill_header
    rows_ss = sorted([(sum(d.values()), sp, d) for sp, d in final_data.items()], reverse=True)
    for total, sp, d in rows_ss:
        ws1.append([sp] + [d.get(s, 0) for s in sample_list] + [total])

    # Sheet 2: by_country_pct
    ws2 = wb.create_sheet("by_country_pct")
    ws2.append(["Species"] + [f"{c}(n={country_counts_n[c]})" for c in countries] + ["Global%"])
    for cell in ws2[1]:
        cell.font = bold
        cell.fill = fill_header
    total_reads_all = sum(country_total.values())
    rows_c = sorted([(sum(d.values()), sp, d) for sp, d in by_country.items()], reverse=True)
    for total_sp, sp, d in rows_c:
        row = [sp]
        for c in countries:
            pct = (d.get(c, 0) / country_total[c] * 100) if country_total[c] > 0 else 0
            row.append(round(pct, 3))
        g_pct = (total_sp / total_reads_all * 100) if total_reads_all > 0 else 0
        row.append(round(g_pct, 4))
        ws2.append(row)

    # 在 Sheet 2 底部加註歧義物種推論
    ws2.append([])
    ws2.append(["=== 歧義物種推論說明 ==="])
    ws2[ws2.max_row][0].font = Font(bold=True, size=13)
    ws2.append(["分類", "Pair / 物種 spp.", "最終 / 最可能物種", "證據層級", "說明"])
    for cell in ws2[ws2.max_row]:
        cell.font = bold
        cell.fill = fill_header

    for pair, (cls, final_name, note) in sorted(inferences.items(), key=lambda x: (x[1][0], x[0])):
        row = [cls, pair, final_name, "", note]
        if cls == "STRONG":
            row[3] = "Tier1 mitogenome 單一 100% 匹配"
            row_idx = ws2.max_row + 1
            ws2.append(row)
            for c in ws2[row_idx]:
                c.fill = fill_strong
        elif cls == "LIKELY":
            row[3] = "GBIF 分布加權 ≥3× 偏向"
            row_idx = ws2.max_row + 1
            ws2.append(row)
            for c in ws2[row_idx]:
                c.fill = fill_likely
        elif cls == "EXCLUDED":
            row[3] = "跨目混合或低讀數污染"
            row_idx = ws2.max_row + 1
            ws2.append(row)
            for c in ws2[row_idx]:
                c.fill = fill_excluded
        else:
            row[3] = "無法以 GBIF 加權區分"
            row_idx = ws2.max_row + 1
            ws2.append(row)
            for c in ws2[row_idx]:
                c.fill = fill_uncertain

    # Sheet 3: ambiguous_pair_inferences (獨立完整的推論表)
    ws3 = wb.create_sheet("ambiguous_inferences")
    ws3.append([
        "Pair (original species)", "Genus_spp label", "Classification",
        "Final/Likely species", "Evidence", "Sample country dist", "GBIF country dist (top 3)",
    ])
    for cell in ws3[1]:
        cell.font = bold
        cell.fill = fill_header

    for pair, (cls, final_name, note) in sorted(inferences.items(), key=lambda x: (x[1][0], x[0])):
        spp_label = sp_to_spp.get(pair.split(";")[0], "?")
        # sample country 分布
        pc = pair_country.get(pair, {})
        sample_dist = ", ".join(f"{c}={n}" for c, n in sorted(pc.items(), key=lambda x: -x[1]) if n > 0)[:80]
        # GBIF 分布
        gd = gbif_dist.get(pair, {})
        gbif_str_parts = []
        for member, ccounts in gd.items():
            top = sorted(ccounts.items(), key=lambda x: -x[1])[:3]
            top_txt = ";".join(f"{ISO_TO_CH.get(c, c)}={n}" for c, n in top if n > 0) or "-"
            gbif_str_parts.append(f"{member}: {top_txt}")
        gbif_str = " || ".join(gbif_str_parts)

        row_data = [pair, spp_label, cls, final_name, note, sample_dist, gbif_str]
        ws3.append(row_data)
        row_idx = ws3.max_row
        fill = {"STRONG": fill_strong, "LIKELY": fill_likely,
                "UNCERTAIN": fill_uncertain, "EXCLUDED": fill_excluded}.get(cls, fill_uncertain)
        for c in ws3[row_idx]:
            c.fill = fill

    # === Sheet: main_top10_overall (論文主圖表候選) ===
    # Top 10 物種 (按全球總讀數)，顯示在六國的 %
    ws_top10 = wb.create_sheet("main_top10_overall")
    ws_top10.append(["論文主數據：全球 Top 10 物種 × 各國 % (排除低讀數 < 1%)"])
    ws_top10[1][0].font = Font(bold=True, italic=True, size=12)
    ws_top10.append([])
    ws_top10.append(["Rank", "Species"] + [f"{c}(n={country_counts_n[c]})" for c in countries] + ["Global %", "Evidence"])
    for cell in ws_top10[ws_top10.max_row]:
        cell.font = bold
        cell.fill = fill_header

    # 取全球 >=1% 的物種 (剛好 top 10-ish)
    top_species_rows = []
    for total_sp, sp, d in rows_c:
        g_pct = (total_sp / total_reads_all * 100) if total_reads_all > 0 else 0
        if g_pct < 1.0:
            break
        top_species_rows.append((total_sp, sp, d, g_pct))

    def species_evidence(sp_name: str) -> str:
        if sp_name.endswith("†"):
            return "LIKELY (GBIF)"
        if sp_name.endswith("_spp") or "_spp" in sp_name:
            return "UNCERTAIN (spp.)"
        for pair, (cls, fname, _) in inferences.items():
            if cls == "STRONG" and fname == sp_name:
                return "STRONG (Tier1)"
        return "Standard"

    for rank, (total_sp, sp, d, g_pct) in enumerate(top_species_rows, 1):
        row = [rank, sp]
        for c in countries:
            pct = (d.get(c, 0) / country_total[c] * 100) if country_total[c] > 0 else 0
            row.append(round(pct, 2))
        evi = species_evidence(sp)
        row.extend([round(g_pct, 3), evi])
        ws_top10.append(row)
        row_idx = ws_top10.max_row
        if evi.startswith("STRONG"):
            for cc in ws_top10[row_idx]: cc.fill = fill_strong
        elif evi.startswith("LIKELY"):
            for cc in ws_top10[row_idx]: cc.fill = fill_likely
        elif evi.startswith("UNCERTAIN"):
            for cc in ws_top10[row_idx]: cc.fill = fill_uncertain

    # === Sheet: main_top10_by_sample ===
    # Top 10 物種 × 60 樣本的 relative abundance (% within sample)
    ws_ts = wb.create_sheet("main_top10_by_sample")
    ws_ts.append(["論文主數據：Top 10 物種 × 60 樣本 (% within sample)"])
    ws_ts[1][0].font = Font(bold=True, italic=True, size=12)
    ws_ts.append([])
    # header: row 1 = country label; row 2 = sample ID
    ws_ts.append(["Species / Country →"] + [sample_country.get(s, "?") for s in sample_list] + [""])
    ws_ts.append(["↓"] + sample_list + ["Global %"])
    for cell in ws_ts[3] + ws_ts[4]:
        cell.font = bold
        cell.fill = fill_header

    # 先算每個樣本的總 reads (以算 within-sample %)
    sample_totals = {}
    for s in sample_list:
        sample_totals[s] = sum(final_data[sp].get(s, 0) for sp in final_data)

    top_species_set = [sp for _, sp, _, _ in top_species_rows]
    for rank, sp in enumerate(top_species_set, 1):
        row = [sp]
        for s in sample_list:
            n = final_data[sp].get(s, 0)
            st = sample_totals.get(s, 0)
            pct = (n / st * 100) if st > 0 else 0
            row.append(round(pct, 2))
        g_pct = (sum(final_data[sp].values()) / total_reads_all * 100) if total_reads_all > 0 else 0
        row.append(round(g_pct, 3))
        ws_ts.append(row)
        row_idx = ws_ts.max_row
        evi = species_evidence(sp)
        if evi.startswith("STRONG"):
            for cc in ws_ts[row_idx]: cc.fill = fill_strong
        elif evi.startswith("LIKELY"):
            for cc in ws_ts[row_idx]: cc.fill = fill_likely
        elif evi.startswith("UNCERTAIN"):
            for cc in ws_ts[row_idx]: cc.fill = fill_uncertain

    # 附 Others 合計一行
    others_row = ["Others (sum of non-top species)"]
    for s in sample_list:
        top_sum = sum(final_data[sp].get(s, 0) for sp in top_species_set)
        st = sample_totals.get(s, 0)
        others = st - top_sum
        others_pct = (others / st * 100) if st > 0 else 0
        others_row.append(round(others_pct, 2))
    others_row.append(round(100 - sum(g for _, _, _, g in top_species_rows), 3))
    ws_ts.append(others_row)
    for c in ws_ts[ws_ts.max_row]: c.font = Font(italic=True)

    # === Sheet: main_top10_by_country (原本的) ===
    ws_top = wb.create_sheet("main_top10_by_country")
    ws_top.append(["=== 各國 Top 10 物種（按國家內相對豐度）==="])
    ws_top[1][0].font = Font(bold=True, size=13)
    ws_top.append([])
    ws_top.append(["Rank", "Country", "Species", "Reads", "Pct_in_country", "Evidence"])
    for c in ws_top[ws_top.max_row]:
        c.font = bold
        c.fill = fill_header

    for c in countries:
        sp_in_c = [(by_country[sp].get(c, 0), sp) for sp in by_country if by_country[sp].get(c, 0) > 0]
        sp_in_c.sort(reverse=True)
        for rank, (reads, sp) in enumerate(sp_in_c[:10], 1):
            pct = (reads / country_total[c] * 100) if country_total[c] > 0 else 0
            evi = species_evidence(sp)
            row = [rank, f"{c}(n={country_counts_n[c]})", sp, reads, round(pct, 2), evi]
            ws_top.append(row)
            row_idx = ws_top.max_row
            if evi.startswith("STRONG"):
                for cc in ws_top[row_idx]: cc.fill = fill_strong
            elif evi.startswith("LIKELY"):
                for cc in ws_top[row_idx]: cc.fill = fill_likely
            elif evi.startswith("UNCERTAIN"):
                for cc in ws_top[row_idx]: cc.fill = fill_uncertain
        ws_top.append([])  # 分隔

    # === Sheet: appendix_full ===
    # 全部物種 × 60 樣本（論文附錄用）
    ws_app = wb.create_sheet("appendix_all_by_sample")
    ws_app.append(["附錄：全部物種 × 60 樣本絕對讀數（論文附錄表；主文僅呈現 Top 10）"])
    ws_app[1][0].font = Font(bold=True, italic=True)
    ws_app.append([])
    ws_app.append(["Country"] + [sample_country.get(s, "?") for s in sample_list] + ["Total"])
    ws_app.append(["Species"] + sample_list + ["Total"])
    for cell in ws_app[3] + ws_app[4]:
        cell.font = bold
        cell.fill = fill_header
    for total, sp, d in rows_ss:
        ws_app.append([sp] + [d.get(s, 0) for s in sample_list] + [total])

    # Sheet 4: legend
    ws4 = wb.create_sheet("legend")
    ws4.append(["標註顏色", "分類", "說明"])
    for cell in ws4[1]:
        cell.font = bold
        cell.fill = fill_header
    legends = [
        ("綠色", "STRONG", "Tier1 全粒線體 BLAST 100% 單一物種匹配。物種名直接採用（例: Sardinella_fijiensis）"),
        ("黃色", "LIKELY (†)", "BLAST 歧義但 GBIF 地理分布於樣本國別 ≥3× 偏向某物種。物種名加 † 標記（例: Scomber_japonicus†）。論文可寫「most likely X (based on geographic distribution)」"),
        ("灰色", "UNCERTAIN (spp.)", "BLAST 與 GBIF 均無強區分。物種名使用 Genus_spp 保守呈現"),
        ("紅色", "EXCLUDED", "跨目混合或低讀數視為製程污染 / DB metadata 誤。從物種清單中移除"),
    ]
    for color, cls, desc in legends:
        ws4.append([color, cls, desc])
        idx = ws4.max_row
        f = {"綠色": fill_strong, "黃色": fill_likely, "灰色": fill_uncertain, "紅色": fill_excluded}[color]
        for c in ws4[idx]:
            c.fill = f

    # 欄寬
    for ws in wb.worksheets:
        for col in ws.columns:
            letter = col[0].column_letter
            max_len = max((len(str(c.value or "")) for c in col[:300]), default=10)
            ws.column_dimensions[letter].width = min(max_len + 2, 50)

    wb.save(OUT)
    print(f"✓ 已輸出: {OUT}")

    # 印摘要
    print("\n=== 歧義物種推論統計 ===")
    from collections import Counter
    c = Counter(inf[0] for inf in inferences.values())
    for cls, n in c.most_common():
        print(f"  {cls}: {n}")


if __name__ == "__main__":
    main()

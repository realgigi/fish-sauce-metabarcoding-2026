"""
以 GBIF API 查歧義物種的地理分布，協助判斷最可能物種
========================================================

對每個 KEPT_AS_SPP 的 pair:
  1. 對每個成員物種查 GBIF speciesKey
  2. 查 occurrence count by country (ISO code)
  3. 對比魚露樣本之產地，判斷哪個最可能
  4. 輸出: 物種 × 國家 occurrence table + 推薦物種

樣本國家對應 ISO-2:
  泰國=TH, 越南=VN, 菲律賓=PH, 台灣=TW, 日本=JP, 韓國=KR
"""
from __future__ import annotations

import json
import re
import sys
import time
from pathlib import Path
from urllib.request import urlopen, Request
from urllib.parse import quote

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
AUDIT_RES = ROOT / "results" / "final" / "audit_resolutions.tsv"
OUT_TSV = ROOT / "audit" / "gbif_distribution.tsv"
OUT_MD = ROOT / "audit" / "gbif_distribution_report.md"

# 關注的國家 (魚露採樣國)
COUNTRIES = {
    "TH": "泰國",
    "VN": "越南",
    "PH": "菲律賓",
    "TW": "台灣",
    "JP": "日本",
    "KR": "韓國",
    "CN": "中國",  # 附加參考
    "MY": "馬來西亞",  # 附加參考
    "ID": "印尼",  # 附加參考
}


def gbif_request(url: str, retries: int = 3) -> dict | None:
    for attempt in range(retries):
        try:
            req = Request(url, headers={"User-Agent": "Python-refinement/1.0"})
            with urlopen(req, timeout=30) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception as e:
            if attempt < retries - 1:
                time.sleep(2)
            else:
                print(f"  ✘ GBIF request failed: {e}", flush=True)
                return None
    return None


def get_species_key(species_name: str) -> int | None:
    """GBIF species match."""
    name = species_name.replace("_", "+")
    url = f"https://api.gbif.org/v1/species/match?name={quote(species_name.replace('_', ' '))}"
    data = gbif_request(url)
    if not data:
        return None
    if data.get("matchType") in ("EXACT", "FUZZY"):
        return data.get("usageKey") or data.get("speciesKey")
    return None


def get_country_counts(species_key: int, country: str) -> int:
    """GBIF occurrence count in a country."""
    url = f"https://api.gbif.org/v1/occurrence/search?taxon_key={species_key}&country={country}&limit=0"
    data = gbif_request(url)
    if not data:
        return 0
    return data.get("count", 0)


def main():
    if not AUDIT_RES.exists():
        print(f"✘ 找不到 {AUDIT_RES}", file=sys.stderr)
        return 1

    # 讀 KEPT_AS_SPP pairs
    pairs = []
    with open(AUDIT_RES, encoding="utf-8") as f:
        f.readline()
        for line in f:
            parts = line.rstrip().split("\t")
            if len(parts) < 3:
                continue
            pair, resolution, final_name = parts[:3]
            if resolution == "KEPT_AS_SPP":
                members = pair.split(";")
                pairs.append({"pair": pair, "spp": final_name, "members": members})

    print(f"=== 待查詢 {len(pairs)} 組歧義物種對 ===\n")

    results = []  # [(pair, spp, member, {country: count})]
    for idx, p in enumerate(pairs, 1):
        print(f"[{idx}/{len(pairs)}] {p['spp']} — {'; '.join(p['members'])}")
        for member in p["members"]:
            # 跳過 non-species entries (e.g., "Ambassidae_sp")
            if member.endswith("_sp"):
                continue
            key = get_species_key(member)
            if not key:
                print(f"    ⚠ {member}: GBIF 無匹配")
                results.append({
                    "pair": p["pair"], "spp_label": p["spp"],
                    "member": member, "gbif_key": None, "counts": {}
                })
                continue
            counts = {}
            for cc in COUNTRIES:
                n = get_country_counts(key, cc)
                counts[cc] = n
                time.sleep(0.3)  # 避免過快
            total = sum(counts.values())
            top_countries = sorted(counts.items(), key=lambda x: -x[1])[:3]
            top_str = ", ".join(f"{COUNTRIES[c]}={n}" for c, n in top_countries if n > 0) or "(無紀錄)"
            print(f"    {member}: 主要分布 {top_str}, 監測國合計 {total}")
            results.append({
                "pair": p["pair"], "spp_label": p["spp"],
                "member": member, "gbif_key": key, "counts": counts
            })
        print()

    # 寫 TSV
    with open(OUT_TSV, "w", encoding="utf-8") as f:
        f.write("pair\tspp_label\tmember\tgbif_key\t" +
                "\t".join(f"{cc}({n})" for cc, n in COUNTRIES.items()) + "\n")
        for r in results:
            if r["gbif_key"] is None:
                f.write(f"{r['pair']}\t{r['spp_label']}\t{r['member']}\tN/A\t" +
                        "\t".join("0" for _ in COUNTRIES) + "\n")
            else:
                f.write(f"{r['pair']}\t{r['spp_label']}\t{r['member']}\t{r['gbif_key']}\t" +
                        "\t".join(str(r['counts'].get(cc, 0)) for cc in COUNTRIES) + "\n")

    # 寫 Markdown 報告
    with open(OUT_MD, "w", encoding="utf-8") as f:
        f.write("# GBIF 地理分布驗證報告\n\n")
        f.write("## 各 KEPT_AS_SPP pair 之成員物種分布\n\n")

        current_pair = None
        current_pair_members = []
        for r in results:
            if r["pair"] != current_pair:
                # flush previous
                if current_pair_members:
                    _write_pair_summary(f, current_pair, current_pair_members)
                current_pair = r["pair"]
                current_pair_members = []
            current_pair_members.append(r)
        if current_pair_members:
            _write_pair_summary(f, current_pair, current_pair_members)

    print(f"\n=== 完成 ===")
    print(f"  TSV: {OUT_TSV}")
    print(f"  MD:  {OUT_MD}")


def _write_pair_summary(f, pair: str, members: list[dict]):
    f.write(f"### {pair}\n\n")
    f.write(f"| 物種 | 監測國分布 | 最可能於哪國 |\n")
    f.write(f"|------|------------|-------------|\n")
    for m in members:
        if m["gbif_key"] is None:
            f.write(f"| *{m['member']}* | (GBIF 無紀錄) | - |\n")
            continue
        counts = m["counts"]
        dist_str = ", ".join(
            f"{COUNTRIES[c]}={n}" for c, n in sorted(counts.items(), key=lambda x: -x[1])
            if n > 0
        )[:80] or "(六國均無)"
        top_c = max(counts.items(), key=lambda x: x[1])
        top_label = COUNTRIES.get(top_c[0], top_c[0]) if top_c[1] > 0 else "無"
        f.write(f"| *{m['member']}* | {dist_str} | **{top_label}** ({top_c[1]} 筆) |\n")
    f.write("\n")


if __name__ == "__main__":
    sys.exit(main())

"""
產生「標示-檢出不一致樣本清單」獨立 Word 檔
"""
from __future__ import annotations

import sys
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "results" / "final" / "FishSauce_Mismatch_Samples_2026-04-15.docx"


def main():
    doc = Document()
    s = doc.styles["Normal"]
    s.font.name = "Times New Roman"; s.font.size = Pt(11)

    t = doc.add_heading("Fish sauce samples with label–detection mismatch", level=0)
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph(); sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("標示與檢出不一致樣本清單")
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(12); r.italic = True

    # 說明
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.add_run("Among the 16 species-declared samples, eight showed discordance "
              "between the declared category and the detected top-three taxa. "
              "These are listed below in two tiers: (A) UndeclaredDominant – "
              "the declared taxon is absent from the top-three; and "
              "(B) PartialConcordant – the declared taxon appears in the "
              "top-three but is not the most abundant.").font.size = Pt(10.5)
    p = doc.add_paragraph()
    r = p.add_run("16 件物種聲稱樣本中，有 8 件檢出 top-3 分類群與標示不一致，依不一致程度分為兩類："
                  "(A) UndeclaredDominant──標示物種不在 top-3；"
                  "(B) PartialConcordant──標示物種出現於 top-3 但非 top-1。")
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)

    # === A. UndeclaredDominant ===
    h = doc.add_heading("A. UndeclaredDominant – declared taxon absent from top-3 "
                         "(n = 6)", level=1)
    for rn in h.runs: rn.font.name = "Times New Roman"

    p = doc.add_paragraph()
    r = p.add_run("A. 完全不一致──標示物種於 top-3 均未出現（n = 6）")
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)

    tableA_header = ["Code", "Market", "Chinese label", "Label-declared", "Top-3 detected taxa (%)"]
    tableA_rows = [
        ("4",  "KR", "gomgom 金槍魚魚露", "Tuna",
         "Encrasicholina spp. (12.7%); Engraulis japonicus (10.0%); Sardinella hualiensis (9.9%)"),
        ("16", "KR", "SAJO 優質鮪魚魚露", "Tuna",
         "Sardinella hualiensis (56.4%); S. fijiensis (7.3%); Encrasicholina punctifer (4.4%)"),
        ("19", "KR", "DONGWON 鮪魚魚露", "Tuna",
         "Sardinella hualiensis (20.8%); Sphyraena japonica (10.1%); Alopias superciliosus (10.0%) †"),
        ("33", "TW", "萬家香鰹魚露", "Bonito (Katsuwonus)",
         "Thunnus orientalis (61.3%); Encrasicholina punctifer (25.4%); Encrasicholina spp. (3.5%)"),
        ("57", "KR", "SAJO 優質鮪魚魚露", "Tuna",
         "Encrasicholina punctifer (37.5%); Encrasicholina spp. (10.5%); Rastrelliger spp. (10.5%)"),
        ("60", "KR", "漢拿鮪魚魚露", "Tuna",
         "Encrasicholina spp. (34.0%); Tetrapturus angustirostris (20.8%) ‡; Selaroides leptolepis (9.5%)"),
    ]

    tA = doc.add_table(rows=1+len(tableA_rows), cols=5)
    tA.style = "Light Grid Accent 1"
    for j, h in enumerate(tableA_header):
        c = tA.rows[0].cells[j]; c.text = h
        for pp in c.paragraphs:
            for rr in pp.runs: rr.bold = True; rr.font.size = Pt(10)
    for i, row in enumerate(tableA_rows, 1):
        for j, v in enumerate(row):
            tA.rows[i].cells[j].text = v
            for pp in tA.rows[i].cells[j].paragraphs:
                for rr in pp.runs: rr.font.size = Pt(9)

    p = doc.add_paragraph()
    p.add_run("† #19 – Alopias superciliosus (bigeye thresher shark): "
              "CITES Appendix II; IUCN Vulnerable.\n"
              "‡ #60 – Tetrapturus angustirostris (shortbill spearfish, billfish).\n"
              "※ #33 – a genus-level mismatch within the same family "
              "(Scombridae): label Katsuwonus (bonito) vs detected "
              "Thunnus orientalis (Pacific bluefin tuna).").font.size = Pt(9)
    p = doc.add_paragraph()
    r = p.add_run("† #19 含黑邊鰭狐鮫（CITES 附錄 II、IUCN 易危）。"
                  "‡ #60 含短嘴旗魚。"
                  "※ #33 為屬層級錯位：標示「鰹魚」(Katsuwonus pelamis)，"
                  "實際偵測為同鯖科之「鮪屬」(Thunnus orientalis, 太平洋黑鮪)。")
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)

    # === B. PartialConcordant ===
    doc.add_paragraph()
    h = doc.add_heading("B. PartialConcordant – declared taxon appears in top-3 "
                         "but is not top-1 (n = 2)", level=1)
    for rn in h.runs: rn.font.name = "Times New Roman"

    p = doc.add_paragraph()
    r = p.add_run("B. 部分一致──標示物種出現於 top-3 但非 top-1（n = 2）")
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)

    tableB_rows = [
        ("6",  "KR", "白帶魚魚露", "Cutlassfish (Trichiurus)",
         "Engraulis japonicus (44.4%); Trichiurus japonicus (33.9%); Collichthys/Larimichthys spp. (16.4%)"),
        ("43", "KR", "漢拿鮪魚魚露", "Tuna",
         "Encrasicholina punctifer (26.1%); Selaroides leptolepis (14.2%); Katsuwonus pelamis (10.6%)"),
    ]
    tB = doc.add_table(rows=1+len(tableB_rows), cols=5)
    tB.style = "Light Grid Accent 1"
    for j, h in enumerate(tableA_header):
        c = tB.rows[0].cells[j]; c.text = h
        for pp in c.paragraphs:
            for rr in pp.runs: rr.bold = True; rr.font.size = Pt(10)
    for i, row in enumerate(tableB_rows, 1):
        for j, v in enumerate(row):
            tB.rows[i].cells[j].text = v
            for pp in tB.rows[i].cells[j].paragraphs:
                for rr in pp.runs: rr.font.size = Pt(9)

    # === 小結 ===
    doc.add_paragraph()
    h = doc.add_heading("Summary patterns", level=1)
    for rn in h.runs: rn.font.name = "Times New Roman"

    bullets_en = [
        "Tuna-labelled aekjeot show the highest mismatch rate: of the 7 Korean tuna aekjeot, 4 are fully discordant (#4, #16, #19, #57, #60) and 1 is partially discordant (#43); only 1 (#44) carries Katsuwonus pelamis as the top-1 taxon.",
        "The two SAJO products (#16 and #57, same brand sampled twice) are both discordant, suggesting a brand- or product-line-level pattern rather than a one-off sampling artefact.",
        "The Taiwanese '鰹魚' sauce (#33) shows a within-Scombridae genus mismatch (Katsuwonus → Thunnus orientalis), which is qualitatively different from the Korean tuna cases and may reflect raw-material substitution rather than extract addition.",
        "Shark (#19) and billfish (#60) reads at ≥10% relative abundance in Korean tuna aekjeot warrant targeted species-specific confirmation before any external reporting.",
        "Sand-lance and anchovy aekjeot categories showed no mismatch, which aligns with MFDS species-name-rule compliance for those categories.",
    ]
    bullets_zh = [
        "鮪魚標示 aekjeot 之不一致比例最高：韓國 7 件鮪魚 aekjeot 中 4 件完全不一致（#4/16/19/57/60）、1 件部分不一致（#43）；僅 #44 的 top-1 為 Katsuwonus pelamis。",
        "SAJO 兩件（#16 與 #57，同品牌重複採樣）皆不一致，暗示此為品牌或產品線層級之模式，而非單次採樣雜訊。",
        "台灣「鰹魚」魚露（#33）呈鯖科內屬層級錯位（Katsuwonus → Thunnus orientalis），性質不同於韓國鮪魚案例，可能反映原料替換而非萃取物添加。",
        "#19（鯊魚）與 #60（旗魚）於韓國鮪魚 aekjeot 中 ≥10% 相對豐度之讀序，對外報告前應先以物種特異方法正交確認。",
        "玉筋魚與鯷魚 aekjeot 類別均無不一致，與此等類別於 MFDS 物種命名規則下之合規情況相符。",
    ]
    for b_en in bullets_en:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(b_en); r.font.size = Pt(10.5)
    for b_zh in bullets_zh:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.left_indent = Cm(1.2)
        r = p.add_run(b_zh)
        r.font.name = "Microsoft JhengHei"; r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)

    doc.save(OUT)
    print(f"OUTPUT: {OUT}")


if __name__ == "__main__":
    main()

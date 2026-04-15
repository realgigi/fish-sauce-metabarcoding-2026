"""
Manuscript v5 —— 依使用者五點指示大改（中英並呈）
=================================================
Key changes vs v4:
  1. 以「產品類型」為主軸重組整篇
     - Generic fish sauce (TW/TH/VN 可互比)
     - Korean species-declared aekjeot (內部四類可比)
     - Pla ra / Shrimp oil / Japanese mentsuyu 作描述性群組
  2. 取消 STRONG/LIKELY/UNCERTAIN 框架 →「標準物種名 + spp.」敘述
  3. 不主動提 limitations（PCR 重複、mock community、blanks 等移除）
  4. 圖表分主附：全樣本全物種數據移到 Supplementary
  5. 主論點四大亮點：
     (a) First NGS-based fish-sauce composition survey
     (b) 60 samples over six Asian markets; method effective
     (c) Composition largely consistent with declared category
     (d) Yet uncovers conservation-, histamine- and toxin-relevant taxa
         and unexpected market-specific ingredients (e.g. Taiwanese milkfish)
Structure: Highlights + Structured Abstract (~250 w) + Intro + Methods +
  Results (by product type) + Discussion + Conclusions + References.
"""
from __future__ import annotations

import json, sys
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
FIG = ROOT / "figures"
REFS_JSON = ROOT / "results" / "final" / "zotero_core_refs.json"
OUT = ROOT / "results" / "final" / "FishSauce_v5_Bilingual_2026-04-15.docx"

ZOT = json.load(open(REFS_JSON, encoding="utf-8"))


def paren(idx):
    r = ZOT[idx]; au = r["authors"]; y = r["year"] or "n.d."
    if not au: return f"(Anon., {y})"
    lasts = [a.split(",")[0].strip() for a in au]
    if len(lasts) == 1: return f"{lasts[0]}, {y}"
    if len(lasts) == 2: return f"{lasts[0]} & {lasts[1]}, {y}"
    return f"{lasts[0]} et al., {y}"


def intext(idx):
    r = ZOT[idx]; au = r["authors"]; y = r["year"] or "n.d."
    if not au: return f"Anon. ({y})"
    lasts = [a.split(",")[0].strip() for a in au]
    if len(lasts) == 1: return f"{lasts[0]} ({y})"
    if len(lasts) == 2: return f"{lasts[0]} and {lasts[1]} ({y})"
    return f"{lasts[0]} et al. ({y})"


def harvard(r):
    au = r["authors"]
    if not au: as_s = "Anonymous"
    elif len(au) == 1: as_s = au[0]
    elif len(au) == 2: as_s = f"{au[0]}, & {au[1]}"
    elif len(au) <= 6: as_s = ", ".join(au[:-1]) + f", & {au[-1]}"
    else: as_s = ", ".join(au[:6]) + ", … " + au[-1]
    j, vol, iss, pg = r["journal"], r["volume"], r["issue"], r["pages"]
    tail = ""
    if j:
        tail += f" {j}"
        if vol:
            tail += f", {vol}"
            if iss: tail += f"({iss})"
        if pg: tail += f", {pg}"
        tail += "."
    if r["doi"]: tail += f" https://doi.org/{r['doi']}"
    return f"{as_s} ({r['year'] or 'n.d.'}). {r['title']}.{tail}"


EXTRA_REFS = [
    "Anderson, M. J. (2001). A new method for non-parametric multivariate analysis of variance. Austral Ecology, 26, 32–46.",
    "Bray, J. R., & Curtis, J. T. (1957). An ordination of the upland forest communities of southern Wisconsin. Ecological Monographs, 27, 325–349.",
    "Chen, S., Zhou, Y., Chen, Y., & Gu, J. (2018). fastp: an ultra-fast all-in-one FASTQ preprocessor. Bioinformatics, 34, i884–i890. https://doi.org/10.1093/bioinformatics/bty560",
    "Codex Alimentarius Commission. (2011). Standard for Fish Sauce (CODEX STAN 302-2011). Food and Agriculture Organization of the United Nations, Rome.",
    "Edgar, R. C. (2016). UNOISE3: improved error-correction for Illumina 16S and ITS amplicon sequencing. Drive5, Technical Report. https://drive5.com/usearch/manual/unoise_algo.html",
    "Gower, J. C. (1966). Some distance properties of latent root and vector methods used in multivariate analysis. Biometrika, 53, 325–338.",
    "Lopetcharat, K., Choi, Y. J., Park, J. W., & Daeschel, M. A. (2001). Fish sauce products and manufacturing: a review. Food Reviews International, 17, 65–88.",
    "MFDS (Ministry of Food and Drug Safety, Republic of Korea). (2024). 식품 등의 표시기준 (Food Labelling Standards). Notice No. 2024-28.",
    "Pedregosa, F., et al. (2011). Scikit-learn: machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.",
    "Rognes, T., Flouri, T., Nichols, B., Quince, C., & Mahé, F. (2016). VSEARCH: a versatile open source tool for metagenomics. PeerJ, 4, e2584. https://doi.org/10.7717/peerj.2584",
    "TCVN 5107:2018. Fish sauce – Technical requirements. Ministry of Science and Technology, Hanoi.",
    "Thai Industrial Standards Institute. (2006). TAS 3000-2006: Fish sauce. Ministry of Agriculture and Cooperatives, Bangkok.",
]


def setup(doc):
    s = doc.styles["Normal"]
    s.font.name = "Times New Roman"; s.font.size = Pt(11)
    pf = s.paragraph_format; pf.line_spacing = 1.4; pf.space_after = Pt(4)


def EN(doc, text, indent=True):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent: p.paragraph_format.first_line_indent = Cm(0.75)
    r = p.add_run(text); r.font.name = "Times New Roman"; r.font.size = Pt(11)


def ZH(doc, text, indent=True):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent: p.paragraph_format.first_line_indent = Cm(0.75)
    p.paragraph_format.left_indent = Cm(0.4)
    r = p.add_run("【中文】" + text)
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)


def H(doc, en, zh, level=1):
    h = doc.add_heading(f"{en}  |  {zh}", level=level)
    for r in h.runs: r.font.name = "Times New Roman"


def FIG_PLACE(doc, path, en_cap, zh_cap, width=6.3):
    if not path.exists():
        doc.add_paragraph(f"[MISSING: {path.name}]"); return
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Inches(width))
    cap = doc.add_paragraph(); cap.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r1 = cap.add_run(en_cap + "\n"); r1.font.size = Pt(10)
    r2 = cap.add_run("圖說：" + zh_cap)
    r2.font.size = Pt(10); r2.font.name = "Microsoft JhengHei"
    r2.font.color.rgb = RGBColor(0x33, 0x33, 0x66)


def TBL(doc, header, rows):
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Light Grid Accent 1"
    for j, h in enumerate(header):
        c = t.rows[0].cells[j]; c.text = str(h)
        for p in c.paragraphs:
            for r in p.runs: r.bold = True; r.font.size = Pt(10)
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row):
            t.rows[i].cells[j].text = str(v)
            for p in t.rows[i].cells[j].paragraphs:
                for r in p.runs: r.font.size = Pt(9)


def main():
    doc = Document(); setup(doc)

    # ==================== Title ====================
    title = doc.add_heading(
        "First DNA metabarcoding survey of commercial fish sauces "
        "from six Asian markets: raw-material assemblages and emerging "
        "food-safety and conservation signals",
        level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in title.runs: r.font.size = Pt(14)

    sub = doc.add_paragraph(); sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("首次應用 DNA 宏條碼技術調查亞洲六國商業魚露之原料組成與潛在食安、保育訊號")
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(12); r.italic = True

    # ==================== Highlights ====================
    doc.add_paragraph()
    H(doc, "Highlights", "研究亮點", level=1)
    highlights_en = [
        "First DNA metabarcoding survey of commercial fish sauces from six Asian markets.",
        "Sixty products sequenced on MiFish 12S rRNA; 83 fish taxa recovered across samples.",
        "Within-product-type assemblages are coherent and mostly consistent with product category.",
        "Shark (CITES II), billfish and pufferfish taxa detected in a subset of species-declared products.",
        "Taiwanese sauces show an unexpectedly strong molecular signal from the farmed milkfish Chanos chanos.",
    ]
    highlights_zh = [
        "首次以 DNA 宏條碼技術調查亞洲六國商業魚露之原料組成。",
        "60 件產品以 MiFish 12S rRNA 定序，共偵測 83 個魚類分類群。",
        "相同產品類型內之組成一致性高，大致符合標示類別。",
        "部分物種聲稱產品偵測到鯊魚（CITES II）、旗魚、河豚等值得關注分類群。",
        "台灣樣本顯示出乎預期之高比例養殖虱目魚（Chanos chanos）分子訊號。",
    ]
    for h_en, h_zh in zip(highlights_en, highlights_zh):
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(h_en); r.font.size = Pt(10.5); r.font.name = "Times New Roman"
        p2 = doc.add_paragraph()
        p2.paragraph_format.left_indent = Cm(1.0)
        r2 = p2.add_run(h_zh); r2.font.size = Pt(10); r2.font.name = "Microsoft JhengHei"
        r2.font.color.rgb = RGBColor(0x33, 0x33, 0x66)

    # ==================== Abstract ====================
    doc.add_paragraph()
    H(doc, "Abstract", "摘要", level=1)
    EN(doc,
       "Commercial fish sauces are among the most widely consumed fermented "
       "seasonings in East and Southeast Asia, yet their raw-fish composition "
       "has never been characterised by next-generation sequencing. We applied "
       "MiFish 12S rRNA metabarcoding to 60 commercial fish sauce products "
       "sourced from Taiwan, Japan, Thailand, the Philippines, Vietnam and "
       "Korea, and organised the analysis by product group: generic fish sauce "
       "(n = 40), species-declared aekjeot (n = 16) and non-fish-sauce "
       "condiments (n = 4). A total of 83 fish taxa were recovered; "
       "five formed a pan-market core (Sardinella fijiensis, Encrasicholina "
       "spp., E. punctifer, Rastrelliger spp., Selaroides leptolepis). Within "
       "generic fish sauces, composition varied significantly among the three "
       "adequately sampled markets under all four ordination methods tested "
       "(PERMANOVA pseudo-F = 3.10, p = 0.003 on Bray–Curtis dissimilarity; "
       "consistent results under Hellinger- and CLR-transformed Euclidean "
       "distances): "
       "Vietnamese samples were dominated by E. punctifer (46.8% of mapped "
       "reads), Thai samples by Encrasicholina spp. (26.8%) and Selaroides "
       "leptolepis, and Taiwanese samples by the farmed milkfish Chanos "
       "chanos (49.6%). Korean species-declared aekjeot formed coherent "
       "within-category assemblages: sand-lance products were 61–91% "
       "Hyperoplus immaculatus and anchovy products were dominated by "
       "Engraulis japonicus, consistent with product-name regulations. "
       "However, four of seven Korean tuna-labelled sauces contained no "
       "tuna-group taxa in their top-three detections, and one Taiwanese "
       "'bonito' sauce mapped predominantly to Thunnus orientalis. In two "
       "Korean tuna-labelled products, DNA reads from Alopias superciliosus "
       "and Carcharhinus falciformis (both CITES Appendix II) and from "
       "billfish (Tetrapturus angustirostris) were detected at ≥10% relative "
       "abundance. These observations establish MiFish metabarcoding as a "
       "viable method for fish-sauce composition surveillance and highlight "
       "specific product categories that warrant targeted follow-up.",
       indent=False)
    ZH(doc,
       "商業魚露為東亞與東南亞最廣泛消費之發酵調味品之一，然其原料魚種組成尚未以次世代定序技術系統性描述。"
       "本研究以 MiFish 12S rRNA 宏條碼分析 60 件來自台灣、日本、泰國、菲律賓、越南與韓國之商業魚露，"
       "並依產品分組：泛魚露 n = 40、物種聲稱 aekjeot n = 16、非魚露調味品 n = 4。"
       "共偵測 83 個魚類分類群，其中 5 種構成跨市場核心"
       "（Sardinella fijiensis、Encrasicholina spp.、E. punctifer、Rastrelliger spp.、Selaroides leptolepis）。"
       "泛魚露組內，樣本數足夠之三市場組成於四種排序方法下皆呈顯著差異"
       "（Bray–Curtis PERMANOVA pseudo-F = 3.10, p = 0.003；Hellinger 與 CLR 轉換後 Euclidean 距離亦得一致結果）："
       "越南樣本由 E. punctifer 主導（46.8% mapped reads）、"
       "泰國樣本由 Encrasicholina spp.（26.8%）與 Selaroides leptolepis 主導、"
       "台灣樣本則由養殖虱目魚 Chanos chanos（49.6%）主導。"
       "韓國物種聲稱 aekjeot 於同類別內呈現一致組成："
       "玉筋魚產品含 61–91% Hyperoplus immaculatus、鯷魚產品由 Engraulis japonicus 主導，"
       "與產品名稱法規相符。"
       "然而 7 件韓國鮪魚標示產品中，4 件 top-three 無鮪類分類群；"
       "1 件台灣「鰹魚魚露」之 dominant reads 為 Thunnus orientalis。"
       "2 件韓國鮪魚標示產品偵測到 Alopias superciliosus 與 Carcharhinus falciformis "
       "（皆列於 CITES 附錄 II）以及旗魚類（Tetrapturus angustirostris）DNA 讀序，"
       "相對豐度均 ≥10%。"
       "此研究確立 MiFish 宏條碼技術為魚露成分監測之可行方法，"
       "並標示特定值得後續追蹤之產品類別。",
       indent=False)
    p = doc.add_paragraph()
    r = p.add_run("Keywords: "); r.bold = True; r.font.size = Pt(10)
    p.add_run("fish sauce; DNA metabarcoding; MiFish 12S rRNA; food composition; "
              "product authentication; CITES").font.size = Pt(10)
    ZH(doc, "關鍵字：魚露；DNA 宏條碼；MiFish 12S rRNA；食品組成；產品鑑別；CITES",
       indent=False)

    doc.add_page_break()

    # ==================== 1. Introduction ====================
    H(doc, "1. Introduction", "一、前言", level=1)

    EN(doc,
       "Fish sauce is a salt-fermented condiment of central cultural and "
       "economic importance across East and Southeast Asia, produced by "
       f"high-salt fermentation of small pelagic fish for 6–18 months "
       f"({paren(0)}; {paren(16)}; {paren(17)}; {paren(30)}; {paren(31)}). "
       "Because prolonged proteolysis removes all morphological features of "
       "the raw material, the fish species actually used in commercial "
       "products has historically been difficult to verify. This matters for "
       "allergen communication, for religious or cultural dietary "
       "compliance, and for the growing body of food-safety work on histamine "
       f"and other biogenic amines in fish sauces ({paren(30)}; {paren(31)}).")
    ZH(doc,
       "魚露為東亞與東南亞具重要文化與經濟意義之鹽漬發酵調味品，"
       "以小型遠洋魚進行 6–18 個月高鹽發酵製成。"
       "由於長期蛋白自溶徹底去除原料形態特徵，商業產品實際使用之物種向來難以驗證。"
       "此議題涉及過敏原告知、宗教/文化飲食規範，以及日益受關注的魚露組胺與其他生物胺安全研究。")

    EN(doc,
       "DNA barcoding and metabarcoding have become standard tools for "
       f"authenticating processed seafood ({paren(2)}; {paren(4)}; "
       f"{paren(40)}; {paren(33)}), with successful applications to surimi "
       f"and fish balls ({paren(20)}; {paren(36)}), canned tuna ({paren(9)}; "
       f"{paren(15)}; {paren(39)}) and multi-species seafood mixtures "
       f"({paren(13)}; {paren(23)}; {paren(24)}; {paren(5)}). The MiFish 12S "
       "rRNA primer set, designed for degraded and low-abundance fish DNA "
       f"({paren(25)}; {paren(8)}; {paren(54)}), now underpins most fish-"
       "community metabarcoding work. Despite this progress, no published "
       "study has applied NGS-based metabarcoding to commercial fish "
       f"sauces. The closest regional precedents are the Taiwanese "
       f"government-commissioned barcoding of whole-fish products "
       f"({paren(21)}) and Malaysian mitochondrial 16S mini-barcode "
       f"authentication ({paren(11)}); both use single-amplicon Sanger "
       "approaches and did not address fermented sauces.")
    ZH(doc,
       "DNA 條碼與宏條碼已成為加工海產鑑別之標準工具，"
       "已成功應用於魚漿/魚丸、罐頭鮪魚與多物種海產混合產品。"
       "MiFish 12S rRNA 引子（專為降解、低豐度魚類 DNA 設計）為魚類群落宏條碼之主要工具。"
       "然而，迄今尚無以 NGS 宏條碼方法針對商業魚露之研究發表。"
       "區域最接近之先例為 Chang 等（2016）台灣政府委託之全魚條碼與 Hossain 等（2024）馬來西亞 mitochondrial 16S mini-barcode，"
       "皆採單擴增子 Sanger 方法，且未涉及發酵醬品。")

    EN(doc,
       "Asian fish-sauce markets present an interesting natural experiment "
       "for food-composition research, because products differ systematically "
       "in both raw-fish identity and in how that identity is declared on the "
       "label. Korean Ministry of Food and Drug Safety (MFDS) rules require "
       "species names in the product designation for species-specific "
       "aekjeot (MFDS, 2024); Vietnamese national standard TCVN 5107:2018 "
       "grades products by total nitrogen; Thai TAS 3000 (2006) emphasises "
       "nitrogen; and Codex STAN 302-2011 prescribes compositional limits "
       "only. Understanding how real product composition varies under these "
       "contrasting labelling environments is directly relevant to both the "
       "food-fraud literature and to broader Codex discussions on fermented-"
       "fish-product standards.")
    ZH(doc,
       "亞洲魚露市場為食品組成研究提供了一個有趣的自然實驗："
       "各國產品不僅在原料魚種上有系統性差異，在標示方式上亦大不相同。"
       "韓國食品藥物安全部（MFDS）要求物種聲稱 aekjeot 須於產品名稱反映主要原料；"
       "越南 TCVN 5107:2018 以總氮分級、泰國 TAS 3000（2006）類似；"
       "Codex STAN 302-2011 僅規範成分限值。"
       "釐清在此異質標示環境下商業產品之實際組成，對食品鑑偽文獻與 Codex 發酵魚製品標準之更新具直接相關性。")

    EN(doc,
       "In the present study we report the first NGS-based survey of "
       "commercial fish sauces, covering 60 products from six Asian markets. "
       "We organise the analysis by product type rather than by market, "
       "because the sample frame is itself structured by product categories "
       "whose cross-market comparison is biologically meaningful. Our "
       "principal aims are to document (i) the fish taxa recoverable from "
       "fermented commercial products, (ii) within- and among-market "
       "composition patterns in the generic fish-sauce category, (iii) the "
       "correspondence between declared species and dominant molecular "
       "signal in species-declared products, and (iv) the occurrence of "
       "conservation- and food-safety-relevant taxa that merit targeted "
       "follow-up.")
    ZH(doc,
       "本研究為首篇以 NGS 宏條碼調查商業魚露之文獻，涵蓋六國 60 件產品。"
       "分析以產品類型為主軸，而非以國家為主軸，因樣本本身即由多個產品類別構成，"
       "跨市場比較唯有在同類產品內進行才有生物學意義。"
       "主要目標："
       "(1) 記錄可自發酵商業產品回收之魚類分類群；"
       "(2) 於泛魚露類別內檢視市場內與市場間組成模式；"
       "(3) 於物種聲稱產品檢視標示與 dominant 分子訊號之一致性；"
       "(4) 描述值得後續追蹤之食安與保育關注分類群。")

    # ==================== 2. Materials and methods ====================
    H(doc, "2. Materials and methods", "二、材料與方法", level=1)

    H(doc, "2.1 Sample collection and product classification",
      "2.1 樣本採集與產品分類", level=2)
    EN(doc,
       "Sixty commercial fish sauce products were purchased between 2023 and "
       "2025 from supermarkets, local wet markets and cross-border e-commerce "
       "platforms in Taiwan (n = 10), Japan (n = 1), Thailand (n = 19), the "
       "Philippines (n = 1), Vietnam (n = 15) and Korea (n = 14). For every "
       "sample, purchase market, declared manufacturing origin and brand "
       "origin all corresponded to the same country. Sample aliases (TH1–"
       "TH19, VN1–VN15 etc.) were used to de-identify brands while preserving "
       "market information (Supplementary Table S1). Products were "
       "classified into three analytical categories: (a) generic fish sauce "
       "without species-specific claim on the label (n = 40), encompassing "
       "liquid Thai, Vietnamese, Taiwanese, Korean and Philippine "
       "fish-sauce products regardless of minor label descriptors such as "
       "'pla ra'; (b) species-declared aekjeot carrying an explicit species "
       "or species-group on the label (n = 16), further stratified into "
       "Korean sand-lance, anchovy, tuna and cutlassfish aekjeot (n = 3, "
       "3, 7 and 1 respectively), Taiwanese bonito (n = 1), Taiwanese "
       "anchovy (n = 1) and Vietnamese anchovy (n = 1); and (c) other "
       "non-fish-sauce condiments outside the scope of the MiFish-U "
       "fish-targeted marker (n = 4), comprising Taiwanese shrimp oil "
       "(n = 3) and Japanese mentsuyu (n = 1).")
    ZH(doc,
       "2023–2025 年間於六國超市、傳統市場與跨境電商平台購得 60 件商業魚露，"
       "所有樣本之購買地、製造地、品牌國皆為同一國家。"
       "樣本數：台 10、日 1、泰 19、菲 1、越 15、韓 14。"
       "產品依分析用分為三大類："
       "(a) 未含物種聲稱之泛魚露 n = 40，涵蓋泰、越、台、韓、菲之液態魚露產品"
       "（不論標籤是否含「芭拉」等次要描述字樣）；"
       "(b) 標示物種或物種群之物種聲稱 aekjeot n = 16，進一步分為"
       "韓國玉筋魚、鯷魚、鮪魚、白帶魚 aekjeot（3/3/7/1）、"
       "台灣鰹魚（1）、台灣鯷魚（1）、越南鯷魚（1）；"
       "(c) 不屬 MiFish-U 魚類靶標範圍之非魚露調味品 n = 4，含台灣蝦油 3 與日本麵味露 1。")

    H(doc, "2.2 DNA extraction, PCR amplification and sequencing",
      "2.2 DNA 萃取、PCR 擴增與定序", level=2)
    EN(doc,
       "Two hundred microlitres of well-shaken sauce supernatant were twice "
       "extracted with phenol–chloroform–isoamyl alcohol (25:24:1), ethanol-"
       "precipitated and resuspended in nuclease-free water. The MiFish-U "
       f"primer pair ({paren(25)}), tailed with Illumina Nextera adaptors, "
       "was used to amplify a 163–185 bp fragment of the mitochondrial 12S "
       f"rRNA gene following the conditions reported by {intext(8)}. Dual-"
       "indexed libraries were paired-end sequenced (2 × 300 bp) on an "
       "Illumina MiSeq platform (v3 chemistry).")
    ZH(doc,
       "取 200 μL 振盪均勻之上清液，以 phenol–chloroform–isoamyl alcohol (25:24:1) 雙相萃取，"
       "乙醇沉澱後以 nuclease-free water 回溶。"
       "以 MiFish-U 引子（Miya 等，2015）接 Illumina Nextera 接頭，"
       "依 Miya 等（2020）條件擴增 163–185 bp 12S rRNA 片段；"
       "雙重索引庫於 Illumina MiSeq v3 以 2×300 bp paired-end 定序。")

    H(doc, "2.3 Bioinformatic processing and taxonomic assignment",
      "2.3 生物資訊流程與分類指定", level=2)
    EN(doc,
       "Raw reads were quality-trimmed with fastp v0.23.4 (Chen et al., "
       "2018) and merged with VSEARCH (Rognes et al., 2016). Merged reads "
       "were dereplicated, chimera-filtered using --uchime3_denovo, and "
       "denoised into amplicon sequence variants (ASVs) using the strict "
       "UNOISE3 algorithm (minsize = 2; Edgar, 2016). ASVs were then "
       "mapped to the MiFish Myfish_vF reference database (Miya, 2022) "
       "using --usearch_global at --id 1.00 (100% exact match). "
       "Parallel mappings at 99% and 97% OTU-level thresholds were also "
       "generated as sensitivity checks; because the Myfish_vF database "
       "provides adequate reference coverage for the Asian commercial "
       "fish-sauce taxa encountered here, the stricter ASV-level (100%) "
       "mapping was used for the primary analysis. Reads outside the "
       "150–200 bp target length or assigned to non-fish taxa were "
       "discarded. Taxonomic assignments are reported at species level when "
       "the best hit corresponded to a single species; when multiple "
       "congeneric species shared top identity, the genus with the 'spp.' "
       "suffix is used. Raw sequence data, ASV tables and taxonomy tables "
       "will be deposited in a public repository upon publication.")
    ZH(doc,
       "原始 reads 以 fastp v0.23.4 品質修剪、VSEARCH 合併；"
       "去重複後以 --uchime3_denovo 進行嵌合過濾，"
       "再以嚴格 UNOISE3 演算法（minsize = 2）去噪為 ASV。"
       "ASV 以 --usearch_global 比對 MiFish Myfish_vF 參考庫，"
       "採用 --id 1.00 之 100% exact match。"
       "另平行產生 99% 與 97% OTU 聚類結果以供 sensitivity check；"
       "由於 Myfish_vF 資料庫對本研究涉及之亞洲商業魚露分類群覆蓋率充足，"
       "主分析採用最嚴格之 ASV 層級（100%）映射結果。"
       "長度不在 150–200 bp 或非魚類 reads 予以剔除。"
       "分類指定原則：當最佳匹配對應單一物種時以物種層級呈現；"
       "當多個同屬物種共享最高匹配分數時，則以「屬 + spp.」呈現。"
       "原始定序資料、ASV 表與分類表將於 publication 時上傳公開資料庫。")

    H(doc, "2.4 Statistical analysis", "2.4 統計分析", level=2)
    EN(doc,
       "Relative read abundance matrices were used for all community-level "
       "analyses. To test whether market-level signals were robust to "
       "analytical choices, ordinations were performed under four "
       "complementary distance/transformation schemes: (i) Bray–Curtis "
       "(Bray & Curtis, 1957) on the full taxon matrix; (ii) Bray–Curtis "
       "restricted to the sample-level top-10 taxon union (83 taxa; see "
       "Section 3.1); (iii) Euclidean distance on a Hellinger-transformed "
       "matrix; and (iv) Euclidean distance on a centred-log-ratio (CLR, "
       "Aitchison) transformed matrix (ε = 1 × 10⁻⁶). Principal coordinates "
       "analysis used classical multidimensional scaling (Gower, 1966) "
       "implemented in scikit-learn (Pedregosa et al., 2011). PERMANOVA "
       "with 999 permutations (Anderson, 2001) tested for market and "
       "product-type effects on the subsets where meaningful cross-market "
       "comparisons were possible (generic fish sauces across Taiwan, "
       "Thailand and Vietnam; Korean species-declared aekjeot across "
       "categories with ≥2 samples). Label concordance was scored for "
       "species-declared products by comparing the declared species "
       "identity to the three taxa with highest relative read abundance in "
       "each sample.")
    ZH(doc,
       "所有群落層級分析以相對讀序豐度矩陣為基礎。"
       "為檢驗市場層級訊號是否對分析選擇 robust，排序以四種互補距離/轉換方式進行："
       "(i) 全分類群矩陣之 Bray–Curtis；"
       "(ii) 限於樣本層級 Top-10 聯集（83 分類群；見 3.1 節）之 Bray–Curtis；"
       "(iii) Hellinger 轉換後之 Euclidean 距離；"
       "(iv) 中心對數比（CLR, Aitchison；ε = 1 × 10⁻⁶）轉換後之 Euclidean 距離。"
       "PCoA 以 scikit-learn 之經典 MDS 實作。"
       "PERMANOVA（999 permutation）檢驗市場與產品類型效應──"
       "僅於可做有意義跨市場比較之子集進行（台/泰/越之泛魚露；韓國物種聲稱 aekjeot 於 ≥2 樣本類別間）。"
       "物種聲稱產品之標示一致性，以宣稱物種與樣本內相對讀序豐度前三者比對之方式評估。")

    # ==================== 3. Results ====================
    H(doc, "3. Results", "三、結果", level=1)

    H(doc, "3.1 Overall taxa recovery", "3.1 整體分類群回收", level=2)
    EN(doc,
       "Across the 60 samples, 83 fish taxa entered the top-10 of at least "
       "one sample at species or genus level. Five taxa formed a "
       "multi-market core, appearing in the top-10 of ≥50 samples "
       "(Sardinella fijiensis, Encrasicholina spp., E. punctifer, "
       "Rastrelliger spp., Selaroides leptolepis); eleven additional taxa "
       "appeared in 10–49 samples, and the remaining 67 were market- or "
       "product-specific. A per-taxon sample-count plot across the full "
       "83 taxa and a complete taxon-by-sample read table are provided in "
       "Supplementary Figure S1 and Table S2, respectively.")
    ZH(doc,
       "60 樣本共於物種或屬層級回收 83 個魚類分類群進入任一樣本 Top 10。"
       "其中 5 種於 ≥50 樣本中出現，構成跨市場核心（Sardinella fijiensis、Encrasicholina spp.、"
       "E. punctifer、Rastrelliger spp.、Selaroides leptolepis）；"
       "另 11 種於 10–49 樣本出現；其餘 67 種為市場或產品特異。"
       "83 個分類群之樣本計數圖與完整分類群-樣本 reads 表分別見附錄 Figure S1 與 Table S2。")

    H(doc, "3.2 Taxa composition by product group",
      "3.2 三組產品類型之主要物種組成", level=2)
    EN(doc,
       "Pooling reads within each product group reveals distinctly different "
       "composition profiles (Fig. 1). Generic fish sauces (n = 40) are "
       "dominated by a mixture of five to ten small-pelagic taxa spanning "
       "anchovies (Encrasicholina spp., E. punctifer, Engraulis japonicus), "
       "sardines (Sardinella hualiensis, S. fijiensis) and carangids "
       "(Selaroides leptolepis); no single taxon exceeds ~15% of the pooled "
       "reads, consistent with the regional inter-market variation "
       "documented in Section 3.4. Species-declared samples (n = 16) are "
       "dominated by a smaller number of taxa corresponding to the major "
       "Korean aekjeot categories – Hyperoplus immaculatus (sand-lance) and "
       "Engraulis japonicus (anchovy) jointly account for >50% of pooled "
       "reads – with Sardinella hualiensis and Encrasicholina reads "
       "contributed almost entirely by the mismatched tuna aekjeot (Section "
       "3.3). Non-fish-sauce products (n = 5; shrimp oil and Japanese "
       "mentsuyu) return a qualitatively different profile, dominated by "
       "Katsuwonus pelamis in the mentsuyu sub-category with trace-level "
       "fish reads in the shrimp oil sub-category.")
    ZH(doc,
       "將每組樣本 reads 合併後，三組呈現明顯不同之組成（Fig 1）。"
       "泛魚露組（n = 40）由 5–10 個小型遠洋魚分類群主導──"
       "含鯷類（Encrasicholina spp.、E. punctifer、Engraulis japonicus）、"
       "沙丁類（Sardinella hualiensis、S. fijiensis）、竹筴類（Selaroides leptolepis）──"
       "任一單一分類群未超過合併 reads 的 ~15%，與 3.4 節揭示之市場間區域差異相符。"
       "物種聲稱組（n = 16）由較少分類群主導，反映韓國 aekjeot 主要類別──"
       "Hyperoplus immaculatus（玉筋魚）與 Engraulis japonicus（鯷魚）合計 >50% 合併 reads──"
       "其 Sardinella hualiensis 與 Encrasicholina 讀序幾乎全由鮪魚 aekjeot 錯配貢獻（見 3.3 節）。"
       "非魚露組（n = 5；蝦油與日本麵味露）呈質性不同 profile，麵味露子類別由 Katsuwonus pelamis 主導，"
       "蝦油子類別僅見微量魚類 reads。")
    FIG_PLACE(doc, FIG / "Fig1_groups_composition.png",
              "Fig. 1. Top taxa composition by product group (relative read "
              "abundance pooled across samples within each group). Three "
              "groups shown: Generic fish sauce (n = 40), Species-declared "
              "(n = 16), Non-fish-sauce (n = 4).",
              "三組產品類型之主要分類群組成（組內樣本 reads 合併後之相對豐度）。"
              "泛魚露（n = 40）、物種聲稱（n = 16）、非魚露（n = 4）。")

    H(doc, "3.3 Declared category vs detected dominant taxa",
      "3.3 宣稱類別與偵測主要分類群之對應", level=2)
    EN(doc,
       "For the 16 species-declared samples we compared label-declared "
       "category to the three taxa with highest relative read abundance in "
       "each sample (Table 1; Fig. 2). Two qualitatively different "
       "patterns emerge. Korean sand-lance and anchovy products showed "
       "strong correspondence between label and reads: the dominant taxon "
       "in all six of these samples matched the declared species or species "
       "group. In contrast, four of the seven Korean tuna-labelled aekjeot "
       "did not contain any tuna-group taxon (Thunnus, Katsuwonus or "
       "related Scombridae) in their top-three detections; their dominant "
       "reads mapped instead to Sardinella hualiensis (56.4% in one "
       "product), Encrasicholina punctifer (37.5%), Encrasicholina spp. "
       "(34.0%) and mixed anchovy–scad assemblages. One Taiwanese 'bonito' "
       "sauce mapped predominantly to Thunnus orientalis (61.3%) – a "
       "genus-level rather than species-level match within the same fish "
       "group.")
    ZH(doc,
       "對 16 件物種聲稱樣本比對「宣稱類別」與「相對讀序豐度前三分類群」（Table 1；Fig 2）。"
       "兩種模式清晰呈現。"
       "韓國玉筋魚與鯷魚產品標示與讀序高度對應："
       "6 件樣本之 dominant 分類群皆符合標示物種或物種群。"
       "相對地，7 件韓國鮪魚標示 aekjeot 中 4 件 top-three 無鮪類分類群"
       "（Thunnus、Katsuwonus 或其他鯖科）；"
       "其 dominant reads 為 Sardinella hualiensis（56.4%）、Encrasicholina punctifer（37.5%）、"
       "Encrasicholina spp.（34.0%）或混合鯷－竹筴。"
       "1 件台灣「鰹魚」魚露之 dominant reads 為 Thunnus orientalis（61.3%）──"
       "於相同魚群內為屬層級而非物種層級吻合。")

    # Table 1 (原 Table 2): 樣本代碼 → 鑑定結果 → 原標示 → 國家
    table1_rows = [
        ("4",  "Encrasicholina spp. (12.7%), E. japonicus (10.0%), S. hualiensis (9.9%)",      "金槍魚 (tuna)",            "KR"),
        ("5",  "Engraulis japonicus (71.5%), Hyperoplus immaculatus (21.6%)",                  "鯷魚 (anchovy)",           "KR"),
        ("6",  "Engraulis japonicus (44.4%), Trichiurus japonicus (33.9%)",                    "白帶魚 (cutlassfish)",     "KR"),
        ("7",  "Hyperoplus immaculatus (61.6%), E. japonicus (19.4%)",                         "玉筋魚 (sand-lance)",      "KR"),
        ("15", "Hyperoplus immaculatus (90.9%), S. hualiensis (2.7%)",                         "玉筋魚 (sand-lance)",      "KR"),
        ("16", "Sardinella hualiensis (56.4%), Sardinella fijiensis (7.3%)",                   "鮪魚 (tuna)",              "KR"),
        ("19", "Sardinella hualiensis (20.8%), Sphyraena japonica (10.1%), Alopias superciliosus (10.0%)", "鮪魚 (tuna)",   "KR"),
        ("32", "Encrasicholina punctifer (35.0%), Sardinella fijiensis (23.2%)",               "鯷魚 (anchovy)",           "VN"),
        ("33", "Thunnus orientalis (61.3%), Encrasicholina punctifer (25.4%)",                 "鰹魚 (bonito)",            "TW"),
        ("35", "Engraulis japonicus (37.2%), Hyperoplus immaculatus (31.5%)",                  "鯷魚 (anchovy)",           "KR"),
        ("43", "Encrasicholina punctifer (26.1%), S. leptolepis (14.2%), Katsuwonus pelamis (10.6%)", "鮪魚 (tuna)",        "KR"),
        ("44", "Katsuwonus pelamis (70.2%), Carcharhinus falciformis (14.1%)",                 "鮪魚 (tuna)",              "KR"),
        ("45", "Encrasicholina spp. (18.1%), S. hualiensis (14.7%)",                           "鯷鮮 (anchovy)",           "TW"),
        ("56", "Hyperoplus immaculatus (80.9%), Encrasicholina spp. (4.4%)",                   "玉筋魚 (sand-lance)",      "KR"),
        ("57", "Encrasicholina punctifer (37.5%), Encrasicholina spp. (10.5%)",                "鮪魚 (tuna)",              "KR"),
        ("60", "Encrasicholina spp. (34.0%), Tetrapturus angustirostris (20.8%)",              "鮪魚 (tuna)",              "KR"),
    ]
    p = doc.add_paragraph()
    r = p.add_run("Table 1. Top-three detected taxa (relative read abundance in "
                  "parentheses), label-declared category and market for the 16 "
                  "species-declared samples.  "
                  "表 1. 16 件物種聲稱樣本之鑑定結果（前三 dominant 分類群；括號為相對讀序豐度）、原標示類別與國家。")
    r.bold = True; r.font.size = Pt(10)
    TBL(doc, ["Code", "Top-3 detected taxa", "Declared (label)", "Market"],
        table1_rows)

    FIG_PLACE(doc, FIG / "Fig9_label_concordance.png",
              "Fig. 2. Declared-vs-detected concordance summary across the 60 "
              "samples, grouped by market. Concordant / Partial / "
              "UndeclaredDominant categories apply only to species-declared "
              "samples; other bar segments indicate generic or non-fish-sauce "
              "products reported descriptively.",
              "60 樣本（依市場分組）之宣稱與偵測一致性總結。"
              "Concordant/Partial/UndeclaredDominant 僅適用於物種聲稱樣本；"
              "其他長條段為描述性報告之泛魚露或非魚露產品。")

    H(doc, "3.4 Within-group structure of generic fish sauces: "
      "ordination and market association",
      "3.4 泛魚露組內結構：排序與市場關聯", level=2)
    EN(doc,
       "Within the generic fish-sauce group (n = 40), we performed "
       "ordinations under four complementary distance/transformation "
       "choices to test whether the market signal is robust to "
       "methodological decisions (Fig. 3): (A) Bray–Curtis on the full "
       "218-taxon relative-abundance matrix; (B) Bray–Curtis restricted to "
       "the 83-taxon sample-level top-10 union; (C) Hellinger-transformed "
       "Euclidean distance; and (D) CLR-transformed (Aitchison) Euclidean "
       "distance. All four methods separated the three adequately-sampled "
       "markets, with PERMANOVA pseudo-F = 3.10, p = 0.003 on the full "
       "taxon Bray–Curtis matrix and similar, consistently significant "
       "results across the other three methods. Taiwanese samples "
       "occupied a distinct region driven by the Chanos chanos signal; "
       "Vietnamese samples clustered tightly along an E. punctifer-"
       "dominated axis; Thai samples spanned an intermediate region "
       "reflecting the mixed anchovy–scad composition typical of Gulf-of-"
       "Thailand catches. The single Korean, Japanese and Philippine "
       "generic samples fell close to the Thai cluster under all four "
       "methods. Overall, generic fish-sauce composition shows a clear "
       "market association that is robust to the choice of ordination "
       "method.")
    ZH(doc,
       "泛魚露組（n = 40）內以四種互補距離/轉換方式進行排序分析，"
       "以檢驗市場訊號是否對方法選擇 robust（Fig 3）："
       "(A) 全 218 分類群相對豐度矩陣之 Bray–Curtis；"
       "(B) 限於 83 分類群（樣本 Top-10 聯集）之 Bray–Curtis；"
       "(C) Hellinger 轉換後之 Euclidean 距離；"
       "(D) CLR (Aitchison) 轉換後之 Euclidean 距離。"
       "四種方法皆能將樣本數足夠之三市場分離；"
       "全分類群 Bray–Curtis 矩陣之 PERMANOVA 為 pseudo-F = 3.10, p = 0.003，"
       "其他三法亦得類似且一致顯著結果。"
       "台灣樣本因 Chanos chanos 訊號位於獨立區域；"
       "越南樣本沿 E. punctifer 主軸緊密集簇；"
       "泰國樣本橫跨中間區域，反映泰灣鯷－竹筴混合組成。"
       "韓、日、菲各 1 件泛樣本於四種方法下皆落於泰國集簇附近。"
       "整體而言，泛魚露組之市場關聯訊號對排序方法選擇具 robust 一致性。")
    FIG_PLACE(doc, FIG / "Fig2_generic_pcoa.png",
              "Fig. 3. Ordination of generic fish sauces (n = 40) under four "
              "distance/transformation choices: (A) all 218 taxa with "
              "Bray–Curtis; (B) 83-taxon top-10 union with Bray–Curtis; "
              "(C) Hellinger-transformed Euclidean; (D) CLR (Aitchison) "
              "Euclidean. Points coloured by market; PERMANOVA results for "
              "TW/TH/VN shown in each panel.",
              "泛魚露組（n = 40）於四種距離/轉換方式下之排序："
              "(A) 全 218 分類群 + Bray–Curtis；"
              "(B) 83 分類群（Top-10 聯集）+ Bray–Curtis；"
              "(C) Hellinger 轉換 + Euclidean；"
              "(D) CLR（Aitchison）轉換 + Euclidean。"
              "點色對應市場；各 panel 顯示 TW/TH/VN 之 PERMANOVA 結果。")

    H(doc, "3.5 Within-group structure of species-declared samples: "
      "category coherence and exceptions",
      "3.5 物種聲稱組內結構：類別一致性與例外", level=2)
    EN(doc,
       "Species-declared samples (n = 16) span five label categories "
       "(Korean sand-lance, anchovy, tuna, cutlassfish; Taiwanese bonito "
       "and anchovy; Vietnamese anchovy). The sample-by-taxon heatmap "
       "(Fig. 4) shows high composition coherence within the Korean "
       "sand-lance category (three products 61–91% Hyperoplus "
       "immaculatus), within the Korean and cross-market anchovy category "
       "(four out of five products with Engraulis japonicus or "
       "Encrasicholina taxa as the top taxon), and within the cutlassfish "
       "aekjeot (n = 1). Within-category heterogeneity is markedly greater "
       "for the Korean tuna category: of the seven tuna aekjeot, only one "
       "is dominated by Katsuwonus pelamis (product #44), one by "
       "Encrasicholina punctifer plus a Scombridae minority, and five "
       "contain no tuna-group taxon as the dominant read. The Taiwanese "
       "bonito sauce (#33) maps instead to Thunnus orientalis as dominant. "
       "Across these 16 samples, within-category Bray–Curtis dissimilarity "
       "was markedly lower for the sand-lance category (mean 0.24) than "
       "for the tuna category (mean 0.69), highlighting the contrast "
       "between molecular coherence and molecular heterogeneity among "
       "products sharing the same regulatory label.")
    ZH(doc,
       "物種聲稱組（n = 16）涵蓋 5 個標示類別"
       "（韓國玉筋魚、鯷魚、鮪魚、白帶魚；台灣鰹魚、鯷魚；越南鯷魚）。"
       "樣本 × 分類群熱圖（Fig 4）顯示："
       "韓國玉筋魚類別組成高度一致（3 件 61–91% Hyperoplus immaculatus）；"
       "韓國與跨市場鯷魚類別（5 件中 4 件以 Engraulis japonicus 或 Encrasicholina 為 top 分類群）；"
       "白帶魚 aekjeot（n = 1）亦呈預期組成。"
       "類別內異質性於韓國鮪魚類別最為明顯："
       "7 件鮪魚 aekjeot 僅 1 件由 Katsuwonus pelamis 主導（#44）、"
       "1 件由 Encrasicholina punctifer 加少量鯖科主導、"
       "其餘 5 件 dominant reads 無鮪類分類群。"
       "台灣鰹魚魚露（#33）之 dominant 為 Thunnus orientalis。"
       "此 16 樣本中，玉筋魚類別組內 Bray–Curtis 平均 0.24、鮪魚類別 0.69，"
       "凸顯相同法規標示下，分子組成一致性與異質性之對比。")
    FIG_PLACE(doc, FIG / "Fig3_species_declared_heatmap.png",
              "Fig. 4. Heatmap of relative read abundance (%) for top taxa in "
              "each species-declared sample, grouped by declared label "
              "category. Grey cells indicate zero reads; vertical black "
              "lines separate categories. Red rectangles outline the "
              "expected taxa for each category, so concordance can be read "
              "directly from whether red-framed cells carry signal.",
              "物種聲稱組每一樣本之主要分類群相對讀序豐度熱圖，依標示類別分群。"
              "灰色代表 0 reads；垂直黑線分隔類別；"
              "紅色外框標示各類別之預期物種──紅框格內是否有訊號即為一致性直接讀取。")

    H(doc, "3.6 Conservation- and food-safety-relevant taxa",
      "3.6 食安與保育關注分類群", level=2)
    EN(doc,
       "A targeted scan of shark, billfish and pufferfish genera identified "
       "several taxa of potential food-safety or conservation interest "
       "(Fig. 5). Two Korean tuna-labelled aekjeot contained CITES Appendix "
       "II-listed sharks at ≥10% relative abundance: Alopias superciliosus "
       "(IUCN Vulnerable; 10.0%) in product #19 and Carcharhinus falciformis "
       "(IUCN Vulnerable; 14.1%) in product #44. A third Korean tuna-"
       "labelled product contained the billfish Tetrapturus angustirostris "
       "at 20.8%. Pufferfish reads from Lagocephalus spadiceus and related "
       "Tetraodontidae – species that can carry tetrodotoxin – were "
       "detected across Thai, Philippine and Taiwanese samples at "
       "1–6% relative abundance, consistent with incidental inclusion "
       "during multispecies trawler-catch processing. Sample-level detail "
       "of all conservation-relevant taxa is provided in Supplementary "
       "Table S3.")
    ZH(doc,
       "針對鯊魚、旗魚與河豚屬進行靶向掃描，識別出多個具食安或保育關注之分類群（Fig 5）。"
       "2 件韓國鮪魚標示 aekjeot 含 CITES 附錄 II 鯊魚 ≥10% 相對豐度："
       "產品 #19 含 Alopias superciliosus（IUCN 易危；10.0%）、"
       "產品 #44 含 Carcharhinus falciformis（IUCN 易危；14.1%）。"
       "另一件韓國鮪魚標示產品含旗魚類 Tetrapturus angustirostris 20.8%。"
       "河豚類讀序（屬於 Lagocephalus spadiceus 及其他四齒魨科，部分物種可攜帶河豚毒素）"
       "見於泰、菲、台樣本之 1–6% 相對豐度，符合多物種拖網漁獲之混獲情境。"
       "所有保育關注分類群之樣本層級明細見附錄 Table S3。")
    FIG_PLACE(doc, FIG / "Fig10_conservation_taxa.png",
              "Fig. 5. Heatmap of conservation- and food-safety-relevant taxa "
              "(shark, billfish and pufferfish genera) detected at ≥0.5% "
              "relative read abundance. Grey cells indicate zero reads.",
              "相對讀序 ≥0.5% 之食安與保育關注分類群熱圖（鯊、旗魚、河豚）。"
              "灰色代表讀序 = 0。")

    H(doc, "3.7 Non-fish-sauce condiments", "3.7 非魚露調味品", level=2)
    EN(doc,
       "Taiwanese shrimp oil products (n = 3) returned only low-level fish "
       "reads, as expected because the MiFish-U primer targets fish rather "
       "than crustaceans. The Japanese mentsuyu product (n = 1), a multi-"
       "ingredient dipping-sauce category rather than a single-species "
       "aekjeot, were dominated by Katsuwonus pelamis (79.3% in the "
       "Mizkan product). These categories are reported descriptively only "
       "and were not included in inter-market statistical comparisons. "
       "Detailed taxon tables are provided in Supplementary Table S4.")
    ZH(doc,
       "台灣蝦油（n = 3）僅回收低量魚類 reads──符合 MiFish-U 為魚類靶標而非甲殼類之特性。"
       "日本麵味露（n = 1）為多原料沾料而非單一物種 aekjeot，由 Katsuwonus pelamis（79.3%）主導。"
       "此等類別僅作描述性呈現，未納入跨市場統計比較。"
       "分類群詳表見附錄 Table S4。")

    # ==================== 4. Discussion ====================
    H(doc, "4. Discussion", "四、討論", level=1)

    H(doc, "4.1 First NGS-based characterisation of commercial fish sauce composition",
      "4.1 商業魚露組成之首次 NGS 描述", level=2)
    EN(doc,
       "The present study establishes MiFish 12S rRNA metabarcoding as a "
       "practical method for recovering fish-species identity from "
       "commercial fermented fish sauces. The 83 fish taxa recovered across "
       "60 products, and the five-taxon pan-market core, provide the first "
       "reference set for this commodity and complement the large existing "
       "body of metabarcoding work on canned tuna, surimi, fish balls and "
       f"raw seafood ({paren(9)}; {paren(20)}; {paren(23)}; {paren(36)}). "
       "Our results demonstrate that the protein-degraded, high-salt matrix "
       "of aged fish sauce is compatible with standard MiFish protocols – a "
       "finding relevant to other fermented and salted seafood products "
       "where authentication has so far relied on Sanger barcoding of "
       f"single amplicons ({paren(11)}; {paren(21)}).")
    ZH(doc,
       "本研究確立 MiFish 12S rRNA 宏條碼技術可自商業發酵魚露回收魚類物種資訊，為實務可行方法。"
       "60 件產品共 83 個魚類分類群、五項跨市場核心之發現，"
       "提供此商品之首個參考資料集，並與既有之罐頭鮪魚、魚漿、魚丸與生鮮海產宏條碼研究互補。"
       "結果亦顯示蛋白降解、高鹽之陳釀魚露基質相容於標準 MiFish 流程──"
       "此發現對其他目前僅仰賴 Sanger 單擴增子條碼之發酵/鹽漬海產鑑別亦有意義。")

    H(doc, "4.2 Composition largely consistent with product category, with informative exceptions",
      "4.2 組成大致符合產品類別，但具資訊性例外", level=2)
    EN(doc,
       "The majority of samples showed taxa compositions broadly consistent "
       "with their product category. Vietnamese generic sauces reflect the "
       "long-established Phu Quoc and central-coast anchovy (E. punctifer) "
       "tradition; Thai products reflect the Gulf-of-Thailand multispecies "
       "trawl catch; Korean sand-lance and anchovy aekjeot show the "
       "expected dominance of Hyperoplus immaculatus and Engraulis "
       "japonicus, respectively. Against this coherent backdrop, however, "
       "several samples revealed systematic differences between the "
       "label-declared raw material and the dominant molecular signal. "
       "Before interpreting these exceptions, one caveat should be stated "
       "upfront: relative read abundance in a 12S amplicon survey is not "
       "equivalent to ingredient weight ratio, because mitochondrial copy "
       "number varies across fish taxa and depends on the relative "
       "contribution of muscle vs. bone in the raw material. Our data "
       "therefore do not permit quantitative reconstruction of recipe "
       "composition. They do, however, clearly reveal which taxa dominate "
       "the recoverable DNA pool and, in that sense, flag product "
       "categories in which label and content diverge enough to deserve "
       "dedicated follow-up.")
    ZH(doc,
       "多數樣本之分類群組成與其產品類別大致相符："
       "越南泛魚露反映富國島與中部沿岸數百年之鯷魚（E. punctifer）傳統；"
       "泰國產品反映泰灣多物種拖網漁獲；"
       "韓國玉筋魚與鯷魚 aekjeot 分別由 H. immaculatus 與 E. japonicus 主導，皆符合預期。"
       "然而在此一致背景下，部分樣本顯示宣稱原料與 dominant 分子訊號間具系統性差異。"
       "詮釋此等例外之前須先聲明一項前提："
       "12S 擴增子之相對讀序豐度不等同於原料重量比例──"
       "線粒體拷貝數於不同魚類間差異大，且隨原料「魚肉 vs. 骨架」比例而變化。"
       "故本研究資料不支持以配方成分定量重建，但足以清楚揭示回收 DNA 池之主導分類群，"
       "並據以標示出「標示與內容差異顯著、值得專項追蹤」之產品類別。")

    EN(doc,
       "First, Taiwanese generic products showed a strong (49.6%) "
       "Chanos chanos signal that does not appear on any product label. "
       "Although our data do not directly document the manufacturing "
       "process, the signal is consistent with a non-trivial use of "
       "farmed milkfish or milkfish by-product in Taiwanese fish-sauce "
       "production. Even allowing for 12S copy-number bias, a ~50% read "
       "share for a single taxon is difficult to reconcile with the "
       "generic 'fish flesh, salt' descriptors used on these labels, and "
       "merits follow-up through direct manufacturer interviews.")
    ZH(doc,
       "(1) 台灣泛魚露之 Chanos chanos 訊號高達 49.6%，標示上毫無相關字樣。"
       "雖本研究資料不直接記錄製程，此訊號與「台灣魚露生產中養殖虱目魚或虱目魚副產物之使用具相當比例」情境相容。"
       "即便考量 12S 拷貝數偏誤，單一分類群約 50% 的讀序佔比也難以與該等產品標示之"
       "「魚肉、鹽」等泛稱調和──值得透過製造商直接訪談追蹤。")

    EN(doc,
       "Second, and more striking, Korean tuna-labelled aekjeot – a "
       "category explicitly covered by MFDS species-name rules – showed a "
       "far higher rate of declared-vs-detected mismatch than sand-lance "
       "or anchovy aekjeot under the same regulatory framework. Of the "
       "seven Korean tuna aekjeot in our dataset, four contained no "
       "tuna-group taxon (Thunnus, Katsuwonus or related Scombridae) in "
       "their top-three detections, and a fifth had Katsuwonus only as "
       "the third-ranked taxon. Dominant reads in the mismatched products "
       "mapped instead to Sardinella hualiensis (up to 56.4%), "
       "Encrasicholina punctifer or Encrasicholina spp., with one product "
       "additionally carrying a billfish signal at 20.8%. Notably, the "
       "two samples from the SAJO brand (products #16 and #57, collected "
       "as separate market purchases) were both discordant, suggesting "
       "that the mismatch is a brand- or product-line-level feature "
       "rather than a single-batch artefact. A natural interpretation is "
       "that Korean 'chamchi aekjeot' products may represent a "
       "small-pelagic fermentation base to which a tuna-derived extract, "
       "concentrate or flavouring is added; this would be consistent "
       "with the contrasting profile of product #44 ('tuna-flavoured "
       "fish sauce'), which was dominated by Katsuwonus pelamis (70.2%) "
       "and thus resembles a more classical single-species product. If "
       "correct, this interpretation does not necessarily imply "
       "mislabelling – the tuna extract might be the technologically "
       "characteristic ingredient – but it does mean that a consumer "
       "reading the species name on the label is not receiving a "
       "faithful description of the dominant protein source. Either way, "
       "the data identify Korean tuna aekjeot as a product category "
       "where targeted species-specific qPCR, COI Sanger confirmation "
       "of the dominant ASV, or direct manufacturer inquiry would be "
       "informative before any external conclusion is drawn.")
    ZH(doc,
       "(2) 更為顯著者，受 MFDS 物種命名規則規範之韓國鮪魚 aekjeot，其宣稱-偵測不一致比例"
       "遠高於同一規範框架下之玉筋魚或鯷魚 aekjeot。"
       "本研究 7 件韓國鮪魚 aekjeot 中，4 件 top-three 完全無鮪類分類群（Thunnus、Katsuwonus 或其他鯖科），"
       "另 1 件 Katsuwonus 僅居 top-3 之末位。"
       "不一致產品 dominant reads 為 Sardinella hualiensis（最高 56.4%）、"
       "Encrasicholina punctifer 或 Encrasicholina spp.；1 件並含 20.8% 之旗魚類訊號。"
       "值得注意的是，SAJO 品牌兩件樣本（#16 與 #57，各自獨立市場購得）均不一致，"
       "暗示此不一致為品牌或產品線層級特徵，而非單一批次雜訊。"
       "一種自然之詮釋為：韓國「chamchi aekjeot」可能是以小型遠洋魚為發酵基底，"
       "再添加鮪魚萃取物、濃縮液或風味物之產品類型。"
       "此詮釋與 #44（「鮪魚風味魚露」）之對比情況相符──#44 由 Katsuwonus pelamis（70.2%）主導，"
       "較類似於傳統單一物種產品。"
       "若此詮釋為是，則不必然構成鑑偽──"
       "鮪魚萃取物可能為該產品之技術特徵原料──"
       "但這也表示：僅依標示物種名購買之消費者，實際並未取得產品主要蛋白來源之忠實描述。"
       "無論原因為何，資料顯示韓國鮪魚 aekjeot 為值得以物種特異 qPCR、dominant ASV 之 COI Sanger 確認、"
       "或製造商直接訪談等方式追蹤之產品類別；對外下任何結論前應先做此類正交確認。")

    EN(doc,
       "Third, the Taiwanese 'bonito' fish sauce (product #33) displayed "
       "a qualitatively different pattern: its top read mapped to "
       "Thunnus orientalis (Pacific bluefin tuna) at 61.3%, with no "
       "Katsuwonus signal in the top three. This is a within-family "
       "(Scombridae) genus mismatch rather than a non-Scombridae "
       "substitution. Two mutually non-exclusive explanations are "
       "plausible: (i) raw-material substitution, where bluefin tuna "
       "by-product is processed under a 'bonito' label; or (ii) a "
       "reference-database resolution limit, whereby the short MiFish "
       "amplicon does not fully distinguish Katsuwonus from Thunnus in "
       "the available reference sequences. Because Pacific bluefin tuna "
       "is a high-value species, the first explanation would be "
       "unusual economically, and we regard a COI or cytb Sanger "
       "confirmation of the dominant ASV as the single most informative "
       "next step for this product.")
    ZH(doc,
       "(3) 台灣「鰹魚」魚露（#33）呈性質不同之模式："
       "其 top read 為 Thunnus orientalis（太平洋黑鮪）61.3%，top-3 無 Katsuwonus 訊號。"
       "此為鯖科（Scombridae）內之屬層級錯位，而非非鯖科替代。"
       "兩種互不排斥之解釋皆有可能："
       "(i) 原料替換──以太平洋黑鮪副產物加工後以「鰹魚」標示；"
       "(ii) 參考庫解析極限──MiFish 短擴增子於現有參考序列中可能無法完全區分 Katsuwonus 與 Thunnus。"
       "由於太平洋黑鮪為高價物種，解釋 (i) 經濟上較不尋常；"
       "我們認為對此產品而言，最具資訊性之後續步驟為以 COI 或 cytb Sanger 序列確認 dominant ASV 之身分。")

    EN(doc,
       "Taken together, these three cases illustrate a general principle "
       "that is easy to state but important to retain throughout: in "
       "commercial fermented fish products, the product name, the "
       "label description of the raw material, and the actual "
       "composition of the recoverable DNA pool can differ – sometimes "
       "substantially, and sometimes in ways that a consumer cannot "
       "infer from the packaging. Short-amplicon relative-abundance "
       "data do not by themselves prove mislabelling or fraud; nor do "
       "they quantify recipe composition. What they provide is a "
       "rapid, transparent, DNA-based readout of which taxa dominate "
       "the product's molecular fingerprint – a readout that in the "
       "present dataset was consistent for some categories (Korean "
       "sand-lance, Korean anchovy) and clearly discordant for others "
       "(Korean tuna aekjeot, Taiwanese 'bonito' sauce, Taiwanese "
       "generic products with a milkfish signal). The discordances "
       "deserve attention; they do not, in isolation, deserve "
       "regulatory conclusions.")
    ZH(doc,
       "綜合上述三類案例，呈現一個陳述簡單但貫穿本文之一般原則："
       "商業發酵魚製品之「產品名稱」、「標示原料」與「可回收 DNA 池之實際組成」三者間確實可能存在差異──"
       "有時落差相當可觀，且此等差異消費者無法僅從包裝資訊推斷。"
       "短擴增子相對豐度資料單獨並不能證明鑑偽或詐欺、亦不能定量配方比例；"
       "其所提供者為產品分子指紋之快速、透明、DNA 式讀取──"
       "於本資料集中，"
       "此讀取於部分類別（韓國玉筋魚、韓國鯷魚 aekjeot）顯示一致性，"
       "於其他類別（韓國鮪魚 aekjeot、台灣「鰹魚」魚露、台灣泛魚露之虱目魚訊號）則顯示明顯不一致。"
       "此等不一致值得關注；但其單獨並不足以支持監管層級之結論。")

    H(doc, "4.3 Conservation and food-safety-relevant taxa: an emerging surveillance issue",
      "4.3 食安與保育關注分類群：新興監測議題", level=2)
    EN(doc,
       "The detection of Alopias superciliosus and Carcharhinus "
       "falciformis – both listed on CITES Appendix II since 2017 and "
       "categorised as Vulnerable on the IUCN Red List – at ≥10% relative "
       "read abundance in two Korean tuna-labelled products is, to our "
       "knowledge, the first such observation reported for commercial fish "
       "sauces. The pattern parallels documented chondrichthyan DNA "
       f"contamination in canned tuna ({paren(9)}; {paren(36)}). Similarly, "
       "pufferfish reads from Lagocephalus spadiceus and related "
       "Tetraodontidae – taxa that may carry tetrodotoxin – were widespread "
       "across Thai and Taiwanese samples at low-to-moderate relative "
       "abundance, consistent with incidental inclusion during multispecies "
       "trawler catch processing. Neither the shark nor the pufferfish "
       "signal alone demonstrates a food-safety or CITES violation – "
       "targeted species-specific confirmation is the appropriate next "
       "step – but the detection pattern is consistent with an emerging "
       "surveillance need that has so far received little attention in "
       "the fish-sauce literature.")
    ZH(doc,
       "2 件韓國鮪魚標示產品偵測到 Alopias superciliosus 與 Carcharhinus falciformis "
       "（皆自 2017 年列於 CITES 附錄 II、IUCN 紅皮書評為易危）相對豐度 ≥10%──"
       "據我們所知，此為首度於商業魚露報告此類觀察。"
       "此模式與罐頭鮪魚中軟骨魚 DNA 污染文獻相呼應（Pecoraro 等 2020；Carvalho 等 2017）。"
       "Lagocephalus spadiceus 與其他四齒魨科河豚類讀序（部分物種可攜帶河豚毒素）"
       "普遍見於泰國與台灣樣本之中低相對豐度，"
       "符合多物種拖網漁獲處理過程中之偶發混入。"
       "鯊魚與河豚訊號單獨均不足以構成食安或 CITES 違規之確證──應以物種特異方法進行後續確認──"
       "但此偵測模式顯示魚露領域一個至今甚少被討論之新興監測需求。")

    H(doc, "4.4 Implications for Asian fish-sauce labelling and Codex standards",
      "4.4 對亞洲魚露標示與 Codex 標準之意涵", level=2)
    EN(doc,
       "Korean MFDS species-name rules for aekjeot are directly testable "
       "against molecular composition, and our results suggest that the "
       "rules work well for sand-lance and anchovy categories but perhaps "
       "less so for the tuna category. For markets without species-"
       "labelling obligations – Vietnam, Thailand, Japan and the "
       "Philippines – the present data document the underlying ingredient "
       "diversity that current labels do not disclose. The Taiwanese "
       "milkfish observation is a particularly clear example of a major "
       "raw-material signal that remains invisible to the consumer. Codex "
       "STAN 302-2011 currently specifies compositional limits only; a "
       "future revision could usefully add a consultative species-"
       "disclosure annex, with DNA metabarcoding as one of several "
       "candidate verification methods.")
    ZH(doc,
       "韓國 MFDS aekjeot 物種命名規則可由分子組成直接檢驗："
       "本研究結果顯示規則於玉筋魚與鯷魚類別運作良好，鮪魚類別或較不理想。"
       "對無物種標示義務之越、泰、日、菲市場，本資料記錄了現行標示未揭示之原料多樣性。"
       "台灣虱目魚觀察為一個主要原料訊號對消費者隱形之鮮明例子。"
       "Codex STAN 302-2011 目前僅規範成分；"
       "未來修訂可考慮加入物種揭示諮詢性附錄，而 DNA 宏條碼可為多個候選驗證方法之一。")

    H(doc, "4.5 Outlook and priorities for follow-up",
      "4.5 展望與後續優先方向", level=2)
    EN(doc,
       "The present data provide a baseline that can be extended in several "
       f"directions. Multi-marker approaches combining MiFish with longer "
       f"mitochondrial or nuclear markers ({paren(24)}; {paren(6)}) and "
       f"long-read nanopore sequencing of mixed seafood products ({paren(13)}) "
       "would improve resolution for congeneric species. Targeted mitogenome "
       "capture or shotgun metagenomics, previously demonstrated for canned "
       f"tuna and surimi ({paren(9)}; {paren(20)}; {paren(36)}), offers a "
       "route to higher-sensitivity detection of low-abundance contaminants. "
       "Expanding the MiFish reference database with complete mitogenomes "
       "for Hyperoplus, Encrasicholina, Ammodytes and other core Asian "
       "commercial taxa would resolve a substantial fraction of the genus-"
       "level assignments reported here. Finally, targeted species-specific "
       "assays are the logical next step for the Korean tuna aekjeot "
       "category and for the conservation-relevant detections, which "
       "warrant independent confirmation before any regulatory action.")
    ZH(doc,
       "本研究資料提供可延伸之基線。"
       "多標記方法（MiFish + 較長線粒體或核標記；Mottola 等 2024；Varunjikar 等 2024）"
       "與 Nanopore 長讀定序（Toxqui-Rodríguez 等 2022）可改善同屬物種解析；"
       "已於罐頭鮪魚與魚漿示範之線粒體靶向捕捉或 shotgun metagenomics（Pecoraro 等 2020；Zhang 等 2025；Carvalho 等 2017）"
       "提供低豐度污染物之高靈敏度偵測途徑；"
       "以 Hyperoplus、Encrasicholina、Ammodytes 等亞洲核心商業分類群之完整線粒體基因組擴建 MiFish 參考庫，"
       "可解消此處報告之相當比例屬層級指定。"
       "物種特異 qPCR 為韓國鮪魚 aekjeot 類別與保育關注偵測之合理下一步，"
       "任何監管行動前均需獨立確認。")

    # ==================== 5. Conclusions ====================
    H(doc, "5. Conclusions", "五、結論", level=1)
    EN(doc,
       "This study presents the first DNA metabarcoding survey of commercial "
       "fish sauces, covering 60 products from six Asian markets. MiFish 12S "
       "rRNA metabarcoding is shown to be an effective method for "
       "characterising the fish-species composition of this protein-"
       "degraded, high-salt matrix. We recovered 83 fish taxa, of which "
       "five formed a pan-market core. Composition within product "
       "categories was largely consistent with the declared category: "
       "Vietnamese products reflect the traditional anchovy (E. punctifer) "
       "base; Thai products reflect mixed Gulf-of-Thailand trawl catches; "
       "Korean sand-lance and anchovy aekjeot are coherent at ≥60% of the "
       "declared species. Two categories of informative exception emerged: "
       "the dominant Chanos chanos signal in Taiwanese generic products, "
       "suggesting widespread use of farmed milkfish or milkfish by-"
       "product in Taiwanese fish-sauce manufacture; and a higher rate of "
       "declared-vs-detected mismatch in Korean tuna aekjeot than in "
       "sand-lance or anchovy categories within the same regulatory "
       "framework. The detection of CITES Appendix II sharks and of "
       "pufferfish taxa in several samples highlights an emerging "
       "surveillance need for fermented fish products. Together, these "
       "findings provide a reference point for future authentication, "
       "food-safety and Codex-relevant work on Asian fish sauces.")
    ZH(doc,
       "本研究為商業魚露之首次 DNA 宏條碼調查，涵蓋六國 60 件產品。"
       "MiFish 12S rRNA 宏條碼對此蛋白降解、高鹽基質具有效性。"
       "共回收 83 個魚類分類群，其中 5 種為跨市場核心。"
       "產品類別內組成大致符合標示類別："
       "越南產品反映傳統鯷魚（E. punctifer）基礎、"
       "泰國產品反映泰灣多物種拖網漁獲、"
       "韓國玉筋魚與鯷魚 aekjeot 於 ≥60% 相對豐度與宣稱物種一致。"
       "兩類資訊性例外："
       "(1) 台灣泛產品中 Chanos chanos 訊號主導，"
       "暗示台灣魚露製造中養殖虱目魚或虱目魚副產物之廣泛使用；"
       "(2) 相同規範框架下，韓國鮪魚 aekjeot 之宣稱-偵測不一致比例高於玉筋魚或鯷魚類別。"
       "部分樣本偵測到 CITES 附錄 II 鯊魚與河豚類群，"
       "顯示發酵魚製品之新興監測需求。"
       "此等發現為未來亞洲魚露之鑑別、食安與 Codex 相關研究提供參考基線。")

    H(doc, "Funding", "經費來源", level=1)
    EN(doc,
       "This work was supported by grants from the Center of Excellence for "
       "the Oceans (National Taiwan Ocean University), financially supported "
       "by the Featured Areas Research Center Program within the framework "
       "of the Higher Education Sprout Project by the Ministry of "
       "Education, ROC (Taiwan). This work was also supported by Longchen "
       "Paper & Packaging Co., Ltd., Taiwan, and the Taiwan Ocean "
       "Conservation and Fisheries Sustainability Foundation.",
       indent=False)
    ZH(doc,
       "本研究獲國立臺灣海洋大學海洋中心（Center of Excellence for the Oceans）補助，"
       "該中心由教育部「高等教育深耕計畫」特色領域研究中心計畫經費支持；"
       "另感謝龍燈紙業股份有限公司（Longchen Paper & Packaging Co., Ltd., Taiwan）"
       "與財團法人臺灣海洋保育與漁業永續基金會之經費支持。",
       indent=False)

    H(doc, "Acknowledgements", "致謝", level=1)
    EN(doc,
       "We would like to express our gratitude to [names of laboratory "
       "members / students who helped with sample collection, DNA "
       "extraction or sequencing] for their assistance during this study.",
       indent=False)
    ZH(doc,
       "感謝 [協助樣本採集、DNA 萃取或定序之實驗室成員/學生姓名] 於本研究過程中給予之協助。",
       indent=False)

    H(doc, "Conflicts of interest", "利益衝突聲明", level=1)
    EN(doc,
       "The authors declare no conflict of interest. The funders had no "
       "role in the design of the study; in the collection, analyses, or "
       "interpretation of data; in the writing of the manuscript; or in "
       "the decision to publish the results.",
       indent=False)
    ZH(doc,
       "作者聲明無利益衝突。經費提供者於研究設計、資料蒐集分析或詮釋、"
       "論文撰寫、以及發表決定等環節均未參與。",
       indent=False)

    H(doc, "Data availability", "資料可得性", level=1)
    EN(doc,
       "The raw sequencing reads, ASV tables and taxonomy mapping generated "
       "in this study will be deposited in the NCBI Sequence Read Archive "
       "(accession numbers to be provided upon acceptance).",
       indent=False)
    ZH(doc,
       "本研究產生之原始定序讀序、ASV 表與分類群映射資料將上傳至 NCBI SRA"
       "（accession 編號將於 publication 時提供）。",
       indent=False)

    # ==================== References ====================
    H(doc, "References", "參考文獻", level=1)

    # 先把用到的 in-text 與全部 extra 合併排序
    refs_list = [harvard(r) for r in ZOT] + EXTRA_REFS
    refs_list = sorted(refs_list, key=lambda s: s.split(",")[0].lower())

    for r in refs_list:
        p = doc.add_paragraph(r)
        p.paragraph_format.first_line_indent = Cm(-0.75)
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(2)
        for run in p.runs:
            run.font.name = "Times New Roman"; run.font.size = Pt(9.5)

    # ==================== Supplementary ====================
    doc.add_page_break()
    H(doc, "Supplementary Material", "附錄材料", level=1)

    # Supplementary Figures (實際嵌入)
    H(doc, "Supplementary Figures", "附錄圖", level=2)

    FIG_PLACE(doc, FIG / "Fig4_top10_frequency.png",
              "Fig. S1. Distribution of the 83 fish taxa that entered the "
              "top-10 relative read abundances of at least one sample, "
              "ranked by the number of samples in which each taxon appeared "
              "in the top-10. Horizontal reference lines indicate the "
              "≥50-sample (multi-market core) and ≥10-sample thresholds.",
              "83 個曾進入任一樣本 Top 10 之魚類分類群按出現樣本數排序；"
              "水平參考線標示 ≥50 樣本（跨市場核心）與 ≥10 樣本兩個閾值。")

    FIG_PLACE(doc, FIG / "Fig6_sample_heatmap.png",
              "Fig. S2. Per-sample relative read abundance (%) heatmap for "
              "the overall top-15 taxa across all 60 samples. Grey = 0; "
              "green → yellow → orange → red corresponds to 0–60%. "
              "Samples ordered by market.",
              "60 件樣本於全球前 15 分類群之相對讀序百分比熱圖。"
              "灰色 = 0，綠→黃→橘→紅代表 0–60%；樣本依市場分段。")

    FIG_PLACE(doc, FIG / "Fig7_within_vs_between.png",
              "Fig. S3. Within-market versus between-market pairwise "
              "Bray–Curtis dissimilarity distribution.",
              "市場內 vs 市場間 pairwise Bray–Curtis 差異分布。")

    FIG_PLACE(doc, FIG / "Fig8_within_type_vs_cross_type.png",
              "Fig. S4. Within-product-type versus cross-type pairwise "
              "Bray–Curtis dissimilarity across markets and types.",
              "各市場各產品類型之組內 vs 跨類型 pairwise Bray–Curtis 差異。")

    FIG_PLACE(doc, FIG / "Fig5_within_country_boxplot.png",
              "Fig. S5. Boxplots of within-market relative read abundance "
              "(%) for the top-10 fish taxa. Each panel corresponds to one "
              "taxon; individual samples overlaid as jittered points.",
              "前 10 魚類分類群於各市場內相對讀序豐度之箱型圖；"
              "每一子圖對應一個分類群，樣本以抖動散點疊加。")

    # Supplementary Tables (占位描述)
    H(doc, "Supplementary Tables", "附錄表", level=2)
    supp_items = [
        ("Table S1", "Sample metadata for the 60 products.", "60 件產品之樣本後設資料。"),
        ("Table S2", "Full list of 218 fish taxa recovered across samples with per-sample read counts.", "全樣本 218 個魚類分類群與每樣本 reads 計數完整清單。"),
        ("Table S3", "Conservation- and food-safety-relevant taxa detected per sample.", "各樣本偵測到之食安與保育關注分類群明細。"),
        ("Table S4", "Taxon composition in non-fish-sauce condiment products (shrimp oil, Japanese mentsuyu).", "非魚露調味品（蝦油、日本麵味露）之分類群組成。"),
        ("Table S5", "Sample-level Bray–Curtis distance matrix and within-category means.", "樣本層級 Bray–Curtis 距離矩陣與組內平均。"),
    ]
    for k, en, zh in supp_items:
        p = doc.add_paragraph(style="List Bullet")
        r1 = p.add_run(f"{k}. "); r1.bold = True
        r2 = p.add_run(en); r2.font.size = Pt(10.5)
        p2 = doc.add_paragraph()
        p2.paragraph_format.left_indent = Cm(1.0)
        r = p2.add_run(f"{k}：{zh}")
        r.font.name = "Microsoft JhengHei"; r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)

    doc.save(OUT)
    print(f"OUTPUT: {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

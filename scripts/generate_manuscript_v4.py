"""
Manuscript v4 — 全面大修版（中英並呈）
======================================
整合：
  Step 1  結論降調（candidate tool, not mature reference method）
  Step 2  主分析限於 TW/TH/VN/KR 市場；JP/PH 為 exploratory singletons
          排除 shrimp oil / pla ra / mentsuyu（Core subset n=50）
  Step 3  Label concordance 分析 (新 Fig 9 + Table 3)
  Step 4  PERMANOVA + betadisper + Korean product_type test
  Step 5  修正所有 Fig caption 與內文一致性
          新增 Fig 10 食安/保育關注物種
          統一 tier naming (取消 Standard)
          修正歧義計數 19 = 14 STRONG + 3 LIKELY + 2 UNCERTAIN
  Step 6  語言打磨（去修辭、markets 代 countries、摘要去 in-text）
"""
from __future__ import annotations

import json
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
FIG = ROOT / "figures"
REFS_JSON = ROOT / "results" / "final" / "zotero_core_refs.json"
OUT = ROOT / "results" / "final" / "FishSauce_v4_Bilingual_2026-04-15.docx"

ZOT = json.load(open(REFS_JSON, encoding="utf-8"))


def paren(idx):
    r = ZOT[idx]
    au = r["authors"]; y = r["year"] or "n.d."
    if not au: return f"(Anon., {y})"
    lasts = [a.split(",")[0].strip() for a in au]
    if len(lasts) == 1: return f"{lasts[0]}, {y}"
    if len(lasts) == 2: return f"{lasts[0]} & {lasts[1]}, {y}"
    return f"{lasts[0]} et al., {y}"


def intext(idx):
    r = ZOT[idx]
    au = r["authors"]; y = r["year"] or "n.d."
    if not au: return f"Anon. ({y})"
    lasts = [a.split(",")[0].strip() for a in au]
    if len(lasts) == 1: return f"{lasts[0]} ({y})"
    if len(lasts) == 2: return f"{lasts[0]} and {lasts[1]} ({y})"
    return f"{lasts[0]} et al. ({y})"


def harvard(r):
    au = r["authors"]
    if not au:
        as_s = "Anonymous"
    elif len(au) == 1:
        as_s = au[0]
    elif len(au) == 2:
        as_s = f"{au[0]}, & {au[1]}"
    elif len(au) <= 6:
        as_s = ", ".join(au[:-1]) + f", & {au[-1]}"
    else:
        as_s = ", ".join(au[:6]) + ", … " + au[-1]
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
    "Consumer Affairs Agency (Japan). (2022). Food Labelling Standards under the Food Labelling Act. Tokyo.",
    "Edgar, R. C. (2016). UNOISE3: improved error-correction for Illumina 16S and ITS amplicon sequencing (unoise3 algorithm). Drive5, Technical Report. https://drive5.com/usearch/manual/unoise_algo.html",
    "FAO. (2022). Blue Transformation: Roadmap 2022–2030. Food and Agriculture Organization of the United Nations, Rome.",
    "GBIF Secretariat. (2024). GBIF Backbone Taxonomy. https://doi.org/10.15468/39omei",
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
    return p


def ZH(doc, text, indent=True):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent: p.paragraph_format.first_line_indent = Cm(0.75)
    p.paragraph_format.left_indent = Cm(0.4)
    r = p.add_run("【中文】" + text)
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)
    return p


def H(doc, en_text, zh_text, level=1):
    h = doc.add_heading(f"{en_text}  |  {zh_text}", level=level)
    for r in h.runs: r.font.name = "Times New Roman"
    return h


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
    return t


def main():
    doc = Document(); setup(doc)

    # ========== Title ==========
    title = doc.add_heading(
        "DNA metabarcoding of commercial fish sauces across Asian markets reveals "
        "label–content discordance and heterogeneity shaped by labelling regulations",
        level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in title.runs: r.font.size = Pt(14)

    sub = doc.add_paragraph(); sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("亞洲市場商業魚露之 DNA 宏條碼研究：標示-內容不一致與受標示法規形塑之異質性")
    r.font.name = "Microsoft JhengHei"; r.font.size = Pt(12); r.italic = True

    doc.add_paragraph()

    # ========== Abstract ==========
    H(doc, "Abstract", "摘要", level=1)
    EN(doc,
       "Fish sauce is a fermented condiment of major cultural and economic "
       "importance across East and Southeast Asia, yet its raw-fish composition "
       "is opaque to consumers because tissue integrity is lost during prolonged "
       "proteolysis. In the present exploratory market-level survey we applied "
       "MiFish 12S rRNA metabarcoding to sixty commercial fish sauce products "
       "purchased in Taiwan (n = 10), Japan (n = 1), Thailand (n = 19), the "
       "Philippines (n = 1), Vietnam (n = 15) and Korea (n = 14). We restricted "
       "quantitative inter-market comparisons to the four markets with adequate "
       "sample size (TW, TH, VN, KR) and to the 50-sample core fish-sauce subset "
       "obtained after excluding shrimp oil (n = 3, incompatible with the "
       "fish-targeted marker), Thai pla ra paste (n = 5) and Japanese mentsuyu "
       "(n = 1). Ambiguous taxa were scored by a four-tier evidence framework "
       "(STRONG Tier-1 mitogenome concordance; LIKELY GBIF biogeographic "
       "inference reported as provisional; UNCERTAIN genus-level spp.; EXCLUDED "
       "cross-order artefacts). PERMANOVA on Bray–Curtis dissimilarity indicated "
       "a significant market effect (pseudo-F = 5.01, p = 0.001); however, "
       "betadisper also rejected homogeneity of dispersion (F = 42.56, "
       "p = 0.001), indicating that the market signal is partly confounded with "
       "differences in within-market spread and should not be interpreted as a "
       "pure location effect. Eighty-three taxa entered at least one sample-"
       "level top-10; five constituted a multi-market core appearing in ≥50 "
       "samples (Sardinella fijiensis, Encrasicholina spp., E. punctifer, "
       "Rastrelliger spp., Selaroides leptolepis). Market-level relative read "
       "profiles differed markedly: Vietnamese sauces showed dominant molecular "
       "signals from E. punctifer (mean 46.8% of reads), Korean products from "
       "Hyperoplus immaculatus (38.8%) and Engraulis japonicus (29.2%), Thai "
       "products from Encrasicholina spp. (26.8%), and Taiwanese products from "
       "the farmed milkfish Chanos chanos (49.6%), the last suggesting – "
       "although not establishing – a contribution of milkfish material to some "
       "Taiwanese products. A label-concordance analysis of the 16 samples "
       "with species-specific label designations classified 8 as Concordant "
       "(predominantly Korean sand-lance and anchovy sauces, consistent with "
       "MFDS species-name rules), 2 as Partial, and 6 as Undeclared-Dominant – "
       "including four Korean tuna-labelled sauces whose dominant reads mapped "
       "instead to Sardinella hualiensis, Encrasicholina spp. or billfish, and "
       "a Taiwanese 'bonito' sauce whose dominant read mapped to Thunnus "
       "orientalis. Conservation- and food-safety-relevant taxa, including "
       "Alopias superciliosus and Carcharhinus falciformis, were detected at "
       "≥10% relative read abundance in two Korean tuna-labelled products, an "
       "observation that warrants orthogonal confirmation. Of nineteen "
       "ambiguous pairs flagged during reference mapping, fourteen were "
       "resolved at STRONG level by Tier-1 mitogenome concordance, three at "
       "LIKELY level by GBIF inference, and two remained UNCERTAIN. Our "
       "findings support DNA metabarcoding as a promising complementary tool "
       "for fish-sauce authentication and for regulator-oriented surveillance; "
       "however, inter-laboratory validation, mock-community benchmarking, "
       "explicit limit-of-detection reporting and orthogonal confirmation are "
       "still required before formal adoption as a reference method under "
       "CODEX STAN 302-2011.",
       indent=False)
    ZH(doc,
       "魚露為東亞與東南亞具重要文化與經濟意義的發酵調味品，因長期蛋白自溶，組織降解徹底，"
       "原料魚種對消費者不透明。本探索性市場調查以 MiFish 12S rRNA 宏條碼檢視六國 60 件商業魚露："
       "台灣 10、日本 1、泰國 19、菲律賓 1、越南 15、韓國 14。"
       "量化跨市場比較僅限樣本數足夠之四市場（TW、TH、VN、KR），"
       "並排除蝦油（3 件；fish-targeted marker 不適用）、泰式芭拉魚醬（5 件）、日式麵味露（1 件）後，"
       "以 50 件 core fish-sauce subset 為主分析對象。"
       "歧義物種以四層證據框架評分（STRONG：Tier-1 線粒體一致；LIKELY：GBIF 地理推論，暫定；"
       "UNCERTAIN：屬層級 spp.；EXCLUDED：跨目假陽性）。"
       "PERMANOVA（Bray–Curtis）檢驗顯示市場效應顯著（pseudo-F = 5.01, p = 0.001），"
       "但 betadisper 同樣拒絕離散度均質（F = 42.56, p = 0.001），"
       "代表市場訊號部分與群內分布差異混淆，不宜解讀為純地理效應。"
       "83 個物種曾進入任一樣本之 Top 10，其中 5 種在 ≥50 樣本中反覆出現。"
       "16 件具物種明確標示之樣本進行標示一致性分析："
       "8 件 Concordant（多為韓國玉筋魚/鯷魚醬油，與 MFDS 物種命名規則一致）、"
       "2 件 Partial、6 件 Undeclared-Dominant──"
       "包含 4 件韓國鮪魚標示產品其 dominant reads 其實為 Sardinella hualiensis、Encrasicholina spp. 或旗魚類，"
       "以及 1 件台灣「鰹魚」標示產品之 dominant reads 為 Thunnus orientalis。"
       "兩件韓國鮪魚標示產品中偵測到保育/食安關注物種 Alopias superciliosus 與 Carcharhinus falciformis reads ≥ 10%，"
       "此觀察需正交確認。"
       "19 組歧義對中，14 組為 STRONG、3 組為 LIKELY、2 組維持 UNCERTAIN。"
       "研究結果支持 DNA 宏條碼作為魚露鑑偽與監管監測之有前景輔助工具；"
       "惟正式納入 CODEX STAN 302-2011 參考方法前，尚需實驗室間驗證、已知組成 mock community 基準、"
       "明確 LOD/LOQ 報告與正交確認。")

    p = doc.add_paragraph()
    r = p.add_run("Keywords: "); r.bold = True; r.font.size = Pt(10)
    p.add_run("fish sauce; DNA metabarcoding; MiFish 12S rRNA; label concordance; "
              "food authentication; PERMANOVA; tiered evidence framework").font.size = Pt(10)
    ZH(doc, "關鍵字：魚露；DNA 宏條碼；MiFish 12S rRNA；標示一致性；食品鑑偽；PERMANOVA；分層證據框架",
       indent=False)

    doc.add_page_break()

    # ========== 1. Introduction ==========
    H(doc, "1. Introduction", "一、前言", level=1)

    EN(doc,
       "Fish sauce – Thai nam pla, Vietnamese nước mắm, Korean aekjeot, "
       "Japanese gyoshōyu – is among the oldest continuously consumed fermented "
       "seasonings, produced by high-salt fermentation (25–30% w/w NaCl) of "
       f"whole small pelagic fish for 6–18 months ({paren(0)}; {paren(16)}; "
       f"{paren(17)}; {paren(29)}; {paren(30)}; {paren(31)}). The process "
       "destroys morphological landmarks, rendering post-hoc identification of "
       f"raw fish virtually impossible by classical means ({paren(1)}; "
       f"{paren(12)}; {paren(33)}). This opacity has implications for "
       "consumers with fish allergy, for religious-dietary verification, and "
       "for regulators addressing economically motivated adulteration, which "
       "remains a recurrent issue across seafood supply chains with "
       f"mislabelling rates routinely reported at 20–30% ({paren(4)}; "
       f"{paren(19)}; {paren(28)}; {paren(40)}; {paren(41)}).")
    ZH(doc,
       "魚露（泰 nam pla、越 nước mắm、韓 aekjeot、日 gyoshōyu）為歷史悠久的發酵調味品，"
       "以 25–30% 鹽度對小型遠洋魚進行 6–18 個月發酵製成。"
       "發酵過程徹底破壞形態特徵，事後物種鑑定幾乎不可行。"
       "此不透明性對魚類過敏族群、宗教飲食驗證、以及打擊經濟動機摻偽的主管機關造成挑戰──"
       "海產供應鏈全球錯標率常達 20–30%。")

    EN(doc,
       "DNA barcoding and metabarcoding have matured into widely used tools for "
       f"seafood authentication ({paren(2)}; {paren(4)}; {paren(33)}; {paren(40)}). "
       "The MiFish 12S rRNA primer set was designed specifically for degraded "
       f"and low-abundance fish DNA ({paren(25)}; {paren(8)}; {paren(54)}) and "
       "has been applied to surimi and fish-ball products "
       f"({paren(20)}; {paren(36)}), canned tuna ({paren(9)}; {paren(15)}; "
       f"{paren(39)}) and other processed seafood ({paren(13)}; {paren(23)}; "
       f"{paren(24)}; {paren(5)}). Fermented fish sauces have received much "
       "less attention. The closest regional precedents are government-"
       f"commissioned Taiwanese barcoding of whole-fish products ({paren(21)}) "
       f"and Malaysian authentication via mitochondrial 16S mini-barcodes "
       f"({paren(11)}); neither integrated multiple markets into a harmonised "
       "design.")
    ZH(doc,
       "DNA 條碼與宏條碼已成為海產鑑偽的成熟工具。"
       "MiFish 12S rRNA 引子專為降解且低豐度魚 DNA 設計，已應用於魚漿/魚丸、罐頭鮪魚與其他加工海產。"
       "但發酵魚露之相關研究相對稀少──Chang 等（2016）台灣政府委託條碼、"
       "Hossain 等（2024）馬來西亞 16S 鑑定為區域先例，皆未進行跨市場協調設計。")

    EN(doc,
       "A harmonised cross-market perspective is necessary because Asian "
       "jurisdictions differ markedly in labelling philosophy. Korean MFDS "
       "rules mandate species names in the product designation for species-"
       "specific aekjeot (MFDS, 2024); Vietnamese national standard "
       "TCVN 5107:2018 grades products by total nitrogen rather than species; "
       "Thai TAS 3000 (2006) similarly emphasises nitrogen; Japanese Consumer "
       "Affairs Agency (2022) rules permit aggregate designations; and Codex "
       "STAN 302-2011 (Codex Alimentarius Commission, 2011) prescribes "
       "compositional limits only. Whether these heterogeneous frameworks "
       "produce detectable differences in the molecular composition of "
       "commercial products has not been examined quantitatively.")
    ZH(doc,
       "跨市場視角之必要性源於亞洲各國法規哲學差異："
       "韓國 MFDS 要求物種特定 aekjeot 之名稱須反映主要原料；"
       "越南 TCVN 5107:2018 以總氮分級而非物種；"
       "泰國 TAS 3000 類似；日本消費者廳（2022）允許籠統命名；"
       "Codex STAN 302-2011 僅規範成分。"
       "此異質法規框架是否在分子組成上產生可偵測差異，尚未量化。")

    EN(doc,
       "A second, methodological limitation compounds the regulatory patchwork. "
       "The MiFish amplicon spans only 163–185 bp of 12S rRNA and can leave "
       "congenerics unresolved when sequences differ by one or two "
       f"substitutions ({paren(33)}; {paren(38)}; {paren(52)}). Food-"
       "authentication studies typically either assign ambiguous reads at "
       "genus level – sacrificing information – or collapse them alphabetically "
       "– introducing systematic bias. Transparent, tiered reporting has been "
       f"advocated but not widely implemented ({paren(14)}; {paren(23)}).")
    ZH(doc,
       "此外還有方法學侷限：MiFish 擴增子僅 163–185 bp，近緣物種序列差異僅 1–2 bp 時常無法分辨。"
       "既有鑑偽研究多將歧義指至屬層級（犧牲資訊）或按字母折疊（引入偏誤）。"
       "Giusti 等（2023）與 Mottola 等（2024）已倡議透明分層報告，但尚未普及。")

    EN(doc,
       "We therefore conducted an exploratory cross-market metabarcoding "
       "survey of sixty commercial Asian fish sauces, asking: (i) are market-"
       "level differences in ingredient assemblages detectable after excluding "
       "products incompatible with the fish-targeted marker; (ii) is within-"
       "market heterogeneity driven by the co-existence of regulation-linked "
       "product types rather than by batch variation; (iii) can a four-tier "
       "evidence framework combining Tier-1 mitogenome concordance and GBIF "
       "biogeographic inference provide a transparent reporting protocol for "
       "ambiguous assignments; and (iv) how well do labelled species claims "
       "on commercial fish sauce products correspond to the dominant molecular "
       "signal. We emphasise throughout that the present study is exploratory: "
       "with small single-sample representation of Japan and the Philippines, "
       "without mock-community benchmarking, and with uni-replicate extraction "
       "per sample, our findings should be interpreted as hypotheses to be "
       "tested in validated follow-up work rather than as regulatory-grade "
       "determinations.")
    ZH(doc,
       "本研究為探索性跨市場宏條碼調查，欲回答："
       "(1) 排除不適用 fish marker 之產品後，市場間原料組成差異是否可偵測；"
       "(2) 市場內異質性是否由法規連動之產品類型共存所致，而非批次變異；"
       "(3) Tier-1 線粒體 + GBIF 之四層證據框架是否能為歧義指定提供透明化報告協議；"
       "(4) 商業魚露產品之物種標示與 dominant 分子訊號一致性如何。"
       "本研究明確為探索性：日、菲單樣本代表不足、未做 mock community 基準、每樣本未重複萃取；"
       "結果應視為待驗證之假說，而非監管級別之判定。")

    # ========== 2. Methods ==========
    H(doc, "2. Materials and methods", "二、材料與方法", level=1)

    H(doc, "2.1 Sample collection and product classification",
      "2.1 樣本採集與產品分類", level=2)
    EN(doc,
       "Sixty commercial fish sauce products were purchased between 2023 and "
       "2025 from supermarkets, local wet markets and cross-border e-commerce "
       "platforms. For every sample, purchase market, declared manufacturing "
       "origin and brand origin all indicated the same country. Sample counts "
       "were: Taiwan (n = 10), Japan (n = 1), Thailand (n = 19), the "
       "Philippines (n = 1), Vietnam (n = 15), Korea (n = 14). Sample "
       "aliases (TH1–TH19, VN1–VN15 etc.) were used to de-identify brands "
       "while preserving market information. Product labels were recorded in "
       "the original language and classified into five categories: "
       "(a) generic fish sauce without species-specific label claim (n = 34); "
       "(b) species-named sauce with an explicit species or species-group "
       "claim (n = 16, e.g. 'anchovy aekjeot', 'sand-lance aekjeot', 'tuna "
       "aekjeot', 'bonito fish sauce'); (c) shrimp oil (n = 3); (d) Thai "
       "pla ra paste (n = 5); and (e) Japanese mentsuyu (n = 2). For "
       "inter-market quantitative analyses we used a core fish-sauce subset "
       "of 50 samples comprising categories (a) and (b) only; shrimp oil "
       "was excluded because the MiFish-U primer is fish-targeted, pla ra "
       "because its taxonomic base is not a pelagic fish assemblage, and "
       "mentsuyu because it is an aggregate seasoning.")
    ZH(doc,
       "2023–2025 年間於六國超市、傳統市場與跨境電商購得 60 件商業魚露，"
       "所有樣本之購買地、製造地、品牌國皆為同一國家。"
       "樣本數：台 10、日 1、泰 19、菲 1、越 15、韓 14。"
       "產品標示依原文分為五類："
       "(a) 未指定物種之泛魚露 34 件；"
       "(b) 明確物種/物種群聲稱之標示 16 件（如鯷魚/玉筋魚/鮪魚/鰹魚魚露）；"
       "(c) 蝦油 3 件；(d) 泰式芭拉 5 件；(e) 日式麵味露 2 件。"
       "跨市場量化分析以 50 件 core fish-sauce subset 為對象──僅含 (a)(b) 兩類；"
       "蝦油（MiFish-U 為魚類靶標）、芭拉（分類基礎非遠洋魚群）與麵味露（綜合調味品）皆剔除。")

    H(doc, "2.2 DNA extraction, PCR and sequencing",
      "2.2 DNA 萃取、PCR 與定序", level=2)
    EN(doc,
       "Two hundred microlitres of well-shaken sauce supernatant were twice "
       "extracted with phenol–chloroform–isoamyl alcohol (25:24:1) and "
       "ethanol-precipitated using a protocol optimised for high-salt "
       f"matrices. MiFish-U primers ({paren(25)}) with Illumina Nextera "
       f"adaptor tails were used to amplify a 163–185 bp 12S rRNA fragment "
       f"under conditions reported by {intext(8)}. Paired-end sequencing "
       "(2 × 300 bp) was performed on an Illumina MiSeq using v3 chemistry. "
       "This exploratory design did not include extraction blanks, PCR blanks, "
       "positive controls, mock community standards or technical replicates; "
       "these gaps are acknowledged as important limitations (Section 4.4) "
       "and a priority for follow-up work.")
    ZH(doc,
       "取 200 μL 振盪均勻之上清液，以 phenol–chloroform–isoamyl alcohol (25:24:1) 雙相萃取、"
       "乙醇沉澱（高鹽優化流程）。以 MiFish-U 引子加 Illumina Nextera 接頭，"
       "依 Miya 等（2020）條件擴增 163–185 bp 片段；於 Illumina MiSeq v3 以 2×300 bp paired-end 定序。"
       "此探索性設計未含萃取空白、PCR 空白、陽性對照、已知組成 mock 標準或技術重複──"
       "此缺口為重要侷限（見 4.4）並列為後續研究優先事項。")

    H(doc, "2.3 Bioinformatic processing", "2.3 生物資訊流程", level=2)
    EN(doc,
       "Raw reads were quality-trimmed with fastp v0.23.4 (Chen et al., 2018) "
       "and merged with VSEARCH (Rognes et al., 2016). Merged reads were "
       "dereplicated, chimera-filtered (--uchime3_denovo), denoised into "
       "ASVs with UNOISE3 (minsize = 2; Edgar, 2016), and mapped to the "
       "MiFish Myfish_vF reference database (Miya, 2022) at 97% identity. "
       "Reads outside the 150–200 bp target length or assigned to non-fish "
       "taxa were discarded. Recent metabarcoding pipeline benchmarks "
       f"({paren(38)}; {paren(52)}) support this combination for fish-"
       "targeted analyses, although no consensus default pipeline currently "
       "exists. Raw FASTQ, ASV tables and the taxonomy mapping will be "
       "deposited in a public repository (SRA/Zenodo; accession numbers "
       "will be provided upon acceptance).")
    ZH(doc,
       "原始 reads 以 fastp v0.23.4 品質修剪、VSEARCH 合併；去重複、--uchime3_denovo 嵌合過濾、"
       "UNOISE3 (minsize = 2) 去噪為 ASV，並以 97% identity 比對 MiFish Myfish_vF 參考庫。"
       "長度不在 150–200 bp 或非魚類 reads 剔除。"
       "近期 metabarcoding 流程比較（Spatola 等 2024；Hakimzadeh 等 2024）支持 VSEARCH–UNOISE3 組合於魚類分析，"
       "但目前並無單一公認預設流程。"
       "原始 FASTQ、ASV 表與分類 mapping 將上傳 SRA/Zenodo（acceptance 後提供 accession）。")

    H(doc, "2.4 Tiered evidence framework for ambiguous assignments",
      "2.4 歧義指定之分層證據框架", level=2)
    EN(doc,
       "To mitigate the 12S resolution limit for congeneric species "
       f"({paren(33)}; {paren(38)}), we classified each ambiguous pair under "
       "a four-tier evidence scheme. "
       "(i) STRONG: representative ASVs were submitted to NCBI BLASTn "
       "(megablast) against nt, and hits restricted to mitochondrial complete "
       "genomes with 100% identity; pairs whose Tier-1 hits collapsed on a "
       "single species were STRONG. "
       "(ii) LIKELY: ambiguous pairs surviving Tier-1 were evaluated against "
       "country-level GBIF occurrence counts (GBIF Secretariat, 2024); a "
       "candidate with >80% of combined occurrences in the sampling country "
       "was retained as a provisional assignment flagged with a dagger (†). "
       "We emphasise that GBIF data carry sampling, database and detection "
       "biases, and commercial fish-sauce material is not necessarily sourced "
       "from the country of purchase; LIKELY assignments are therefore "
       "context-supported hypotheses rather than species-level confirmations. "
       "(iii) UNCERTAIN: pairs not resolvable by Tier-1 or GBIF are retained "
       "at genus level with the 'spp.' suffix. "
       "(iv) EXCLUDED: cross-order hits without a credible biological "
       "explanation are removed as likely database artefacts or chimera "
       "residues.")
    ZH(doc,
       "為緩解 12S 對近緣物種之分辨極限，本研究設計四層證據框架："
       "(1) STRONG──歧義 ASV 以 NCBI BLASTn (megablast) 比對 nt，"
       "僅保留線粒體完整基因組且 100% identity 之 top hits；指向單一物種即為 STRONG。"
       "(2) LIKELY──Tier-1 仍歧義者以 GBIF 採樣國 occurrence 查詢，"
       "單一物種佔 >80% 者保留為暫定指定並以 † 標註。"
       "**必須強調**：GBIF 受採樣、資料庫與偵測偏誤影響，商業魚露原料亦未必來自購買國──"
       "LIKELY 僅為「脈絡支持之假說」，非物種層級確認。"
       "(3) UNCERTAIN──以屬 spp. 保留。"
       "(4) EXCLUDED──無合理生物學解釋之跨目匹配剔除。")

    H(doc, "2.5 Statistical analysis", "2.5 統計分析", level=2)
    EN(doc,
       "Bray–Curtis dissimilarities (Bray & Curtis, 1957) were computed on "
       "per-sample relative abundance matrices. Principal coordinates analysis "
       "used classical multidimensional scaling (Gower, 1966) implemented in "
       "scikit-learn (Pedregosa et al., 2011). PERMANOVA (Anderson, 2001) "
       "with 999 permutations tested for market and label-category effects; "
       "a permutation-based test of homogeneity of multivariate dispersion "
       "(betadisper analogue) was performed in parallel because PERMANOVA is "
       "sensitive to heterogeneous within-group spread. Pairwise Bray–Curtis "
       "distances were further used descriptively but not as independent "
       "observations for significance statements. For the Korean within-"
       "market analysis, PERMANOVA on label-declared product type was "
       "performed on the subset with ≥2 replicates per type.")
    ZH(doc,
       "以相對豐度矩陣計算 Bray–Curtis 差異；PCoA 以 scikit-learn 之經典 MDS 實作。"
       "PERMANOVA (Anderson, 2001) 以 999 permutation 檢驗市場與標示類別效應；"
       "同時做 permutation 型之多變量離散度均質檢定（betadisper 類比），"
       "因 PERMANOVA 對群內離散度異質性敏感。"
       "pairwise Bray–Curtis 僅作描述性分析，不作為獨立觀測之顯著性依據。"
       "韓國市場內分析另以樣本數 ≥2 之產品類型做 PERMANOVA。")

    H(doc, "2.6 Label concordance analysis", "2.6 標示一致性分析", level=2)
    EN(doc,
       "For the 16 samples in the species-named category, the label-declared "
       "species or species-group (e.g. 'anchovy', 'tuna', 'sand-lance', "
       "'cutlassfish', 'bonito') was mapped to a set of expected candidate "
       "taxa covering common Asian commercial identities (Supplementary "
       "Table S2). Each sample was then classified as: Concordant (top-1 "
       "detected taxon ∈ expected set); PartialConcordant (expected taxon ∈ "
       "top-3 detected but not top-1); UndeclaredDominant (expected taxon "
       "absent from top-3); or reported descriptively for products whose "
       "labels did not make a species-specific claim.")
    ZH(doc,
       "對 16 件物種聲稱樣本，將標示物種/物種群（如「鯷魚」「鮪魚」「玉筋魚」「白帶魚」「鰹魚」）"
       "映射至涵蓋亞洲常見商業物種的候選物種集合（附錄 S2）。"
       "每樣本分類為："
       "Concordant（top-1 ∈ 候選集）、PartialConcordant（候選 ∈ top-3 但非 top-1）、"
       "UndeclaredDominant（候選不在 top-3），或對未做物種聲稱者僅作描述性彙報。")

    # ========== 3. Results ==========
    H(doc, "3. Results", "三、結果", level=1)

    H(doc, "3.1 Sequencing yield and core subset", "3.1 定序產出與 core subset", level=2)
    EN(doc,
       "After QC and reference mapping, 218 taxon-level features were "
       "retained across the 60 samples. The sample-level top-10 union "
       "comprised 83 taxa. Chimera and cross-order hits representing <0.3% "
       "of mapped reads in any sample were classified EXCLUDED. Throughout "
       "the Results we adopt the terminology 'taxa' rather than 'species' "
       "when referring to assignments that include genus-level spp. entries.")
    ZH(doc,
       "QC 與參考庫比對後，60 樣本共保留 218 個分類單元層特徵。"
       "每樣本 Top 10 聯集涵蓋 83 個分類單元。"
       "任一樣本佔 <0.3% 之嵌合與跨目假陽性列為 EXCLUDED。"
       "本節以後指稱含 spp. 項目之分類指定，一律以 taxa 取代 species。")

    H(doc, "3.2 Multi-market core taxa", "3.2 跨市場核心分類群", level=2)
    EN(doc,
       "Five taxa entered the top-10 of ≥50 samples: Sardinella fijiensis "
       "(59 samples; STRONG), Encrasicholina spp. (57; UNCERTAIN), "
       "Encrasicholina punctifer (55), Rastrelliger spp. (52; UNCERTAIN) "
       "and Selaroides leptolepis (51). Eleven taxa formed a secondary "
       "group appearing in 10–49 samples; 67 additional taxa were "
       "sample-specific or nearly so (Fig. 4).")
    ZH(doc,
       "5 個分類群進入 ≥50 樣本之 Top 10："
       "Sardinella fijiensis（59；STRONG）、Encrasicholina spp.（57；UNCERTAIN）、"
       "E. punctifer（55）、Rastrelliger spp.（52；UNCERTAIN）、Selaroides leptolepis（51）。"
       "11 個次要分類群出現於 10–49 樣本；其餘 67 個為樣本特異或近於特異（見 Fig 4）。")
    FIG_PLACE(doc, FIG / "Fig4_top10_frequency.png",
              "Fig. 4. Distribution of the 83 taxa that entered the top-10 of "
              "at least one sample, ranked by the number of samples in which "
              "they occurred in the top-10.",
              "83 個曾進入任一樣本 Top 10 之分類群按出現次數排序；水平線標示 ≥50 與 ≥10 樣本兩個閾值。")

    H(doc, "3.3 Market-level composition", "3.3 市場層級組成", level=2)
    EN(doc,
       "The top-10 profile of each market (Fig. 1) revealed pronounced "
       "differences in dominant molecular signals. Vietnamese samples were "
       "dominated by E. punctifer (46.8% of reads), consistent with the "
       "long-standing Phu Quoc and central-coast cá cơm tradition. Korean "
       "samples were co-dominated by Hyperoplus immaculatus (38.8%) and "
       "Engraulis japonicus (29.2%), consistent with the separation of "
       "kkanari-aekjeot and myeolchi-aekjeot product categories. Thai samples "
       "were dominated by Encrasicholina spp. (26.8%) and S. leptolepis "
       "(10.5%), consistent with mixed anchovy–scad Gulf-of-Thailand trawler "
       f"composition ({paren(21)}; data for Vietnam and Korea from published "
       "catch statistics cited therein). Taiwanese samples showed a "
       "distinctive pattern: 49.6% of reads mapped to the farmed milkfish "
       "Chanos chanos. Because our samples do not include production-records "
       "or processing documentation, this signal suggests – but does not "
       "establish – that milkfish-derived material contributes to some "
       "Taiwanese fish-sauce products.")
    ZH(doc,
       "各市場 Top 10 剖面（Fig 1）呈顯著分子訊號差異："
       "越南以 E. punctifer（46.8%）主導，符合富國島與中部沿岸 cá cơm 傳統；"
       "韓國由 H. immaculatus（38.8%）與 E. japonicus（29.2%）共主導，呼應 kkanari / myeolchi aekjeot 分立；"
       "泰國由 Encrasicholina spp.（26.8%）與 S. leptolepis（10.5%）主導，符合泰灣鯷－竹筴拖網結構；"
       "台灣呈獨特模式：49.6% reads 歸於養殖虱目魚 C. chanos。"
       "由於樣本不含製程紀錄或加工文件，此訊號暗示──但未證實──"
       "虱目魚來源原料貢獻於部分台灣魚露產品。")
    FIG_PLACE(doc, FIG / "Fig1_species_by_country.png",
              "Fig. 1. Stacked bar chart of the top-15 most abundant taxa per "
              "market. Bar colour corresponds to taxon; n per market is "
              "indicated on the x-axis.",
              "各市場前 15 高豐度分類群之堆疊長條圖；顏色對應分類群、x 軸顯示各市場樣本數。")

    top15_rows = [
        ("1", "Encrasicholina spp.", "7.9", "3.0", "26.8", "11.7", "6.1", "2.5", "23.9", "UNCERTAIN"),
        ("2", "Sardinella hualiensis", "11.3", "1.9", "17.3", "5.3", "1.6", "4.3", "15.4", "—"),
        ("3", "Selaroides leptolepis", "2.7", "2.1", "10.5", "5.1", "6.1", "1.0", "9.7", "—"),
        ("4", "Encrasicholina punctifer", "4.2", "3.2", "4.8", "2.4", "46.8", "1.8", "7.3", "—"),
        ("5", "Lagocephalus spadiceus", "1.4", "1.4", "5.9", "3.7", "0.2", "0.4", "5.2", "—"),
        ("6", "Sardinella fijiensis", "2.8", "1.3", "4.9", "2.3", "8.9", "1.3", "4.9", "STRONG"),
        ("7", "Rastrelliger spp.", "2.1", "0.9", "5.2", "2.4", "2.4", "0.7", "4.8", "UNCERTAIN"),
        ("8", "Siganus sutor", "0.5", "0.1", "2.5", "1.3", "0.3", "0.2", "2.2", "STRONG"),
        ("9", "Priacanthus tayenus", "0.5", "0.2", "2.4", "1.2", "0.1", "0.2", "2.1", "—"),
        ("10", "Photopectoralis bindus", "1.2", "0.3", "2.3", "1.4", "0.9", "0.4", "2.1", "—"),
        ("11", "Hyperoplus immaculatus", "0.7", "0.6", "0.03", "0.6", "0.2", "38.8", "1.7", "—"),
        ("12", "Engraulis japonicus", "0.6", "1.3", "0.04", "0.1", "1.4", "29.2", "1.3", "—"),
        ("13", "Upeneus sulphureus", "0.4", "0.4", "1.4", "1.0", "0.1", "0.1", "1.3", "—"),
        ("14", "Ilisha melastoma", "0.6", "0.1", "1.3", "0.7", "0.3", "0.3", "1.2", "—"),
        ("15", "Atule mate", "0.3", "0.1", "1.2", "0.4", "0.5", "0.1", "1.1", "—"),
    ]
    p = doc.add_paragraph()
    r = p.add_run("Table 1. Top-15 taxa with per-market percentages of mapped reads (%). "
                  "Evidence column reports the tiered assignment (STRONG = Tier-1 "
                  "mitogenome concordance; UNCERTAIN = genus-level spp.; — = "
                  "unambiguous at mapping stage). "
                  "表 1. 前 15 分類群於各市場所佔 reads 百分比（%）。"
                  "Evidence 欄為分層指定結果。")
    r.bold = True; r.font.size = Pt(10)
    TBL(doc, ["Rank", "Taxon", "TW", "JP", "TH", "PH", "VN", "KR", "Overall", "Evidence"],
        top15_rows)

    FIG_PLACE(doc, FIG / "Fig6_sample_heatmap.png",
              "Fig. 6. Heatmap of per-sample relative read abundance (%) for the "
              "overall top-15 taxa. Grey = 0; green → yellow → orange → red "
              "represents 0–60%. Samples ordered by market.",
              "60 樣本於全球前 15 分類群之相對讀序百分比熱圖；"
              "灰色 = 0，綠→黃→橘→紅對應 0–60%；樣本依市場分段。")

    H(doc, "3.4 Ordination and PERMANOVA", "3.4 排序與 PERMANOVA", level=2)
    EN(doc,
       "PCoA on the full taxon matrix explained 50.2% of Bray–Curtis variation "
       "on the first three axes (Fig. 2A); restricting to the 16 pan-market "
       "core taxa raised explained variance to 65.0% (Fig. 2B). PERMANOVA on "
       "the core fish-sauce subset (n = 49; TW/TH/VN/KR) indicated a "
       "significant market effect (pseudo-F = 5.01, p = 0.001, 999 "
       "permutations). However, a parallel permutation test of homogeneity of "
       "multivariate dispersion rejected equal spread among markets "
       "(F = 42.56, p = 0.001), with within-market Bray–Curtis means ranging "
       "from 0.46 (TH) to 0.74 (KR). Under such heterogeneous dispersion the "
       "PERMANOVA pseudo-F cannot be interpreted as a pure location effect, "
       "and we therefore present the market difference as one in composition "
       "and spread jointly, not as a pure centroid shift.")
    ZH(doc,
       "全矩陣 PCoA（Fig 2A）前三軸解釋 50.2% 變異；限於 16 個跨市場核心分類群後（Fig 2B）升至 65.0%。"
       "Core subset (n = 49；TW/TH/VN/KR) 之 PERMANOVA 顯示市場效應顯著"
       "（pseudo-F = 5.01, p = 0.001，999 permutation）。"
       "但同時進行之多變量離散度均質檢定亦顯示群內離散度不均"
       "（F = 42.56, p = 0.001；市場內 Bray–Curtis 平均由泰 0.46 至韓 0.74）。"
       "在此離散度異質下 PERMANOVA pseudo-F 不可解讀為純地理效應；"
       "市場差異應視為組成與離散度聯合呈現之結果，而非純群心偏移。")
    FIG_PLACE(doc, FIG / "Fig2A_PCoA_all.png",
              "Fig. 2A. PCoA ordination based on the full 218-taxon matrix (Bray–Curtis).",
              "全部 218 分類群之 PCoA 排序（Bray–Curtis 距離）。")
    FIG_PLACE(doc, FIG / "Fig2B_PCoA_tier_AB.png",
              "Fig. 2B. PCoA restricted to the 16 pan-market core taxa (≥10 samples).",
              "限於 16 個跨市場核心分類群之 PCoA；三軸變異解釋由 50.2% 升至 65.0%。")

    H(doc, "3.5 Per-taxon within-market distributions",
      "3.5 各分類群市場內分布", level=2)
    EN(doc,
       "Fig. 5 displays per-market boxplots of relative read abundance for "
       "the top-10 taxa, with individual samples overlaid as jittered points. "
       "The distributions corroborate the market-level findings in Section "
       "3.3: E. punctifer occupies a distinct high-abundance mode in "
       "Vietnamese samples, while H. immaculatus and E. japonicus occupy "
       "high-abundance modes restricted almost entirely to Korean samples.")
    ZH(doc,
       "Fig 5 顯示前 10 分類群於各市場之相對讀序百分比箱型圖（樣本以抖動散點疊加）。"
       "分布證實 3.3 節觀察：E. punctifer 於越南呈高豐度模態；"
       "H. immaculatus 與 E. japonicus 之高豐度模態幾乎僅見於韓國。")
    FIG_PLACE(doc, FIG / "Fig5_within_country_boxplot.png",
              "Fig. 5. Per-market boxplots of within-sample relative read "
              "abundance (%) for the top-10 taxa. Individual samples overlaid "
              "as jittered points.",
              "前 10 分類群於各市場內樣本相對讀序百分比之箱型圖，個別樣本以抖動散點疊加。")

    H(doc, "3.6 Within-market heterogeneity vs between-market variation",
      "3.6 市場內 vs 市場間異質性", level=2)
    EN(doc,
       "Within-market pairwise Bray–Curtis distances ranged from 0.46 in "
       "Thailand to 0.74 in Korea. The between-market mean (0.72) overlapped "
       "with the Korean and Taiwanese within-market distributions (Fig. 5, "
       "Fig. 7), consistent with the betadisper result reported in Section "
       "3.4.")
    ZH(doc,
       "市場內 pairwise Bray–Curtis 範圍為泰 0.46 至韓 0.74。"
       "跨市場平均 0.72 與韓、台市場內分布重疊（見 Fig 5、Fig 7），"
       "與 3.4 節 betadisper 結果相符。")
    FIG_PLACE(doc, FIG / "Fig7_within_vs_between.png",
              "Fig. 7. Pairwise Bray–Curtis distance comparison: within- vs "
              "between-market pairs.",
              "市場內 vs 市場間 pairwise Bray–Curtis 距離比較。")

    H(doc, "3.7 Within-Korea product-type stratification",
      "3.7 韓國市場內產品類型分層", level=2)
    EN(doc,
       "The elevated within-Korea dissimilarity prompted a product-type "
       "stratification. Korean samples with ≥2 replicates per label-declared "
       "product type (sand-lance, anchovy and tuna) were subjected to "
       "PERMANOVA (n = 12, three types; pseudo-F = 4.30, p = 0.001). "
       "Descriptive within-type Bray–Curtis means were 0.24 for sand-lance "
       "sauces (three pairs), 0.37 for anchovy (one pair) and 0.69 for tuna "
       "(21 pairs), compared with 0.78 for cross-type pairs (Fig. 8). Because "
       "batch-level replication was not performed, batch heterogeneity cannot "
       "be formally excluded; the observed within-Korea variation appears "
       "largely attributable to the coexistence of multiple label-defined "
       "product types rather than to batch variability, but this conclusion "
       "remains provisional.")
    ZH(doc,
       "韓國市場內 BC 偏高故做產品類型分層。"
       "對標示產品類型 ≥2 樣本者（玉筋魚、鯷魚、鮪魚）做 PERMANOVA（n = 12，三類；pseudo-F = 4.30, p = 0.001）。"
       "描述性組內 BC：玉筋魚 0.24、鯷魚 0.37、鮪魚 0.69；跨類型 0.78（Fig 8）。"
       "由於未做批次重複，批次異質性無法正式排除；"
       "韓國市場內變異**看起來主要**歸因於多個標示類型共存，"
       "但此結論仍為暫定。")
    FIG_PLACE(doc, FIG / "Fig8_within_type_vs_cross_type.png",
              "Fig. 8. (Left) Korean samples stratified by label-declared "
              "product type vs cross-type comparisons. (Right) Within-product-"
              "type Bray–Curtis dissimilarity across markets and types.",
              "左：韓國樣本依標示類型分層，與跨類型比較；右：各市場各產品類型組內 BC 分布。")

    H(doc, "3.8 Label concordance analysis",
      "3.8 標示一致性分析", level=2)
    EN(doc,
       "Among the 16 species-named samples, 8 were Concordant, 2 "
       "PartialConcordant and 6 UndeclaredDominant (Fig. 9; Table S3 for "
       "sample-level detail). The Concordant group was dominated by Korean "
       "sand-lance aekjeot (H. immaculatus = 61–91% of reads) and anchovy "
       "aekjeot (E. japonicus dominant, with a secondary H. immaculatus mode "
       "in some samples), consistent with MFDS product-designation rules. "
       "The UndeclaredDominant group included four Korean tuna-labelled "
       "sauces whose dominant reads mapped to Sardinella hualiensis (56.4% "
       "in one product), Encrasicholina punctifer (37.5%), Encrasicholina "
       "spp. (34.0%) or mixed anchovy/scad assemblages; a Taiwanese 'bonito "
       "fish sauce' whose top-1 read mapped to Thunnus orientalis (61.3%) – "
       "a genus-level rather than species-level mismatch; and a Korean "
       "'gomgom tuna fish sauce' with no tuna-group taxon in its top-3 "
       "(Encrasicholina spp. 12.7%, E. japonicus 10.0%, S. hualiensis 9.9%). "
       "Because the Korean tuna category is explicitly covered by MFDS "
       "species-name rules, these observations document a category of "
       "potential label–content discordance that warrants orthogonal "
       "confirmation (species-specific qPCR or Sanger barcoding of the "
       "dominant band) before regulatory action.")
    ZH(doc,
       "16 件物種聲稱樣本中：8 件 Concordant、2 件 Partial、6 件 UndeclaredDominant（Fig 9；樣本明細見 Table S3）。"
       "Concordant 組以韓國玉筋魚醬油（H. immaculatus 讀序 61–91%）與鯷魚醬油（E. japonicus 主導）為主，與 MFDS 命名規則一致。"
       "UndeclaredDominant 組包含："
       "4 件韓國鮪魚標示產品其 dominant reads 為 Sardinella hualiensis (56.4%)、E. punctifer (37.5%)、Encrasicholina spp. (34.0%) 或混合鯷－竹筴；"
       "1 件台灣「鰹魚魚露」其 top-1 為 Thunnus orientalis (61.3%)──為屬層級而非物種層級不匹配；"
       "1 件韓國「gomgom 鮪魚魚露」其 top-3 均無鮪類分類群"
       "（Encrasicholina spp. 12.7%、E. japonicus 10.0%、S. hualiensis 9.9%）。"
       "由於韓國鮪魚類別明確受 MFDS 物種命名規則規範，"
       "上述觀察紀錄了一批值得以正交方法（物種特異 qPCR 或主要 band Sanger 條碼）確認之標示-內容潛在不一致案例。"
       "在監管行動前應完成此確認。")
    FIG_PLACE(doc, FIG / "Fig9_label_concordance.png",
              "Fig. 9. Label concordance across the 60 samples grouped by market. "
              "Concordant / PartialConcordant / UndeclaredDominant apply only to "
              "samples with species-specific labels; NonSpecificLabel denotes "
              "generic fish-sauce products; NotFishProduct / PlaRa / Mentsuyu "
              "are excluded from the core subset.",
              "60 樣本按市場分組之標示一致性結果。"
              "Concordant/Partial/UndeclaredDominant 僅適用有物種聲稱者；"
              "NonSpecificLabel 為泛魚露；NotFishProduct/PlaRa/Mentsuyu 不在 core subset。")

    H(doc, "3.9 Conservation- and food-safety-relevant taxa",
      "3.9 食安與保育關注分類群", level=2)
    EN(doc,
       "A scan of the ASV table for shark, pufferfish and billfish genera "
       "identified reads of Alopias superciliosus at 10.0% relative abundance "
       "in one Korean tuna-labelled sample and Carcharhinus falciformis at "
       "14.1% in another; an additional Korean sample contained "
       "Tetrapturus angustirostris (billfish) at 20.8% (Fig. 10). Alopias "
       "superciliosus is listed as Vulnerable by the IUCN and included in "
       "CITES Appendix II (since 2017); C. falciformis is also listed in "
       "Appendix II. These detections are based on amplicon reads only and "
       "could reflect DNA-level contamination from shared-processing lines, "
       "reference-library mis-mapping or genuine incorporation of shark "
       "by-products; orthogonal confirmation is essential. We report them "
       "because the observation is directly relevant to the labelling-and-"
       "authentication focus of Food Control and because multiple published "
       "surveys of canned tuna have documented chondrichthyan DNA as a "
       f"contamination signal ({paren(9)}; {paren(36)}).")
    ZH(doc,
       "掃描 ASV 表中的鯊、河豚與旗魚屬，發現："
       "一件韓國鮪魚標示產品含 Alopias superciliosus reads 10.0%；"
       "另一件含 Carcharhinus falciformis 14.1%；"
       "第三件韓國樣本含 Tetrapturus angustirostris（旗魚類）20.8%（Fig 10）。"
       "A. superciliosus 為 IUCN 易危種（Vulnerable）且自 2017 年列入 CITES 附錄 II；"
       "C. falciformis 亦列於附錄 II。"
       "此訊號僅根據 amplicon reads，可能反映共用製程之 DNA 交叉污染、"
       "參考庫錯誤映射或真實軟骨魚副產物加入──**需正交確認**。"
       "因觀察與 Food Control 之鑑偽主題直接相關，且已有多篇罐頭鮪魚調查紀錄軟骨魚 DNA 汙染訊號（Pecoraro 等 2020；Carvalho 等 2017），"
       "故於此報告。")
    FIG_PLACE(doc, FIG / "Fig10_conservation_taxa.png",
              "Fig. 10. Conservation- and food-safety-relevant taxa (shark, "
              "pufferfish, billfish genera) detected at ≥0.5% relative read "
              "abundance across samples. Grey = 0; green → yellow → orange → "
              "red represents 0–30%.",
              "含保育/食安關注分類群 ≥0.5% 讀序之樣本熱圖（鯊、河豚、旗魚類）。"
              "灰色 = 0，綠→黃→橘→紅對應 0–30%。")

    H(doc, "3.10 Ambiguous-pair evidence ladder",
      "3.10 歧義對證據階梯", level=2)
    EN(doc,
       "Nineteen ambiguous pairs were flagged during reference mapping. "
       "Fourteen (73.7%) were resolved at STRONG level after Tier-1 "
       "mitogenome BLAST (representative cases: S. fijiensis, Siganus sutor, "
       "Decapterus maruadsi). Of the five unresolved at Tier-1 and carried "
       "forward to GBIF, three received a LIKELY assignment (e.g. Scomber "
       "japonicus†) and two remained UNCERTAIN and are reported as genus-"
       "level spp. throughout. In line with the transparent reporting "
       f"principles advocated by {intext(14)} and {intext(23)}, we present "
       "this as an evidence ladder rather than as a single species table.")
    ZH(doc,
       "參考庫比對共標記 19 組歧義對。"
       "14 組（73.7%）經 Tier-1 線粒體 BLAST 解消為 STRONG"
       "（如 S. fijiensis、Siganus sutor、Decapterus maruadsi）。"
       "5 組於 Tier-1 仍歧義並進入 GBIF：3 組指派為 LIKELY（如 Scomber japonicus†），2 組仍 UNCERTAIN 以屬 spp. 呈現。"
       "依 Giusti 等（2023）與 Mottola 等（2024）倡議之透明報告原則，以證據階梯形式呈現。")

    # ========== 4. Discussion ==========
    H(doc, "4. Discussion", "四、討論", level=1)

    H(doc, "4.1 Market-level signal, with caveats about dispersion",
      "4.1 市場層級訊號與離散度注意事項", level=2)
    EN(doc,
       "Our primary finding – a pseudo-F market effect in PERMANOVA combined "
       "with rejection of homogeneous dispersion – is not a clean geographical "
       "signal. Rather, fish-sauce assemblages differ among markets both in "
       "location (dominant taxa) and in spread (the breadth of "
       "label-declared product types co-existing in each market). This "
       "mixed signature is itself informative: it argues against a pure "
       "biogeographic interpretation of the metabarcoding pattern and in "
       "favour of a combined biogeography × regulation interpretation. "
       "Correspondingly, the Taiwanese 49.6% milkfish signal and the Korean "
       "sand-lance dominance should be read as complementary rather than "
       "competing explanations of the Asian fish-sauce landscape.")
    ZH(doc,
       "本研究主要發現（PERMANOVA 市場效應 + 離散度均質被拒絕）並非純地理訊號。"
       "魚露組成在市場間同時存在位置（主導分類群）與離散（各市場內共存之標示類別廣度）之差異。"
       "此混合訊號本身具資訊性：反對純生物地理詮釋，支持「生物地理 × 法規」聯合詮釋。"
       "因此台灣 49.6% 虱目魚訊號與韓國玉筋魚主導應視為互補詮釋，而非彼此競爭之亞洲魚露樣態。")

    H(doc, "4.2 Label concordance and the regulatory signal",
      "4.2 標示一致性與法規訊號", level=2)
    EN(doc,
       "Among species-named products, concordance was strongest for Korean "
       "sand-lance and anchovy aekjeot – categories explicitly regulated by "
       "MFDS species-name rules. Korean tuna-labelled products, also within "
       "the scope of those rules, showed an unexpected rate of "
       "UndeclaredDominant assignments (4/7 tuna-labelled Korean samples in "
       "our dataset). The sample of seven tuna-labelled Korean products is "
       "too small to generalise to the Korean market, and the DNA evidence "
       "alone is not sufficient for a regulatory conclusion on any individual "
       "product. What the data do suggest – and what justifies follow-up with "
       "larger sample sizes, orthogonal species-specific assays, and direct "
       "dialogue with product manufacturers – is that MFDS coverage may be "
       "less uniform across species-name categories than across product "
       "categories, and that Korean tuna aekjeot in particular deserves a "
       "dedicated validated survey.")
    ZH(doc,
       "物種聲稱產品中，Concordant 集中於 MFDS 明確規範之韓國玉筋魚與鯷魚 aekjeot。"
       "同受規範之鮪魚類產品卻呈現意外比例之 UndeclaredDominant（本研究 7 件中 4 件）。"
       "7 件樣本尚不足以推論整個韓國市場，單憑 DNA 證據亦不足以對任一產品作監管結論。"
       "資料所暗示、且支持加大樣本、正交物種特異檢測與製造商對話之後續研究的是："
       "MFDS 覆蓋在各物種類別間可能不均，韓國鮪魚 aekjeot 尤值得專項驗證調查。")

    H(doc, "4.3 Methodological limits",
      "4.3 方法學侷限", level=2)
    EN(doc,
       "The principal limitations of this exploratory study are: "
       "(i) absence of extraction and PCR blanks, positive controls and mock-"
       "community benchmarking – all standard elements of a validated "
       "authentication assay; (ii) single-sample representation of Japan and "
       "the Philippines; (iii) uni-replicate extraction and amplification "
       "per sample, precluding formal batch-variability analysis; "
       "(iv) inherent 12S amplicon resolution limits for congeneric species "
       f"({paren(38)}; {paren(52)}); (v) biases in GBIF occurrence data that "
       "limit the interpretive weight of LIKELY assignments; and (vi) "
       "unknown inhibition effects of the high-salt fish-sauce matrix that "
       "were not quantified here. Priority improvements for follow-up work "
       "include multi-marker metabarcoding combining MiFish with a longer "
       f"mitochondrial or nuclear marker ({paren(24)}; {paren(6)}), long-read "
       f"nanopore approaches demonstrated for mixed seafood ({paren(13)}), "
       "targeted mitochondrial capture or shotgun metagenomics "
       f"({paren(9)}; {paren(36)}; {paren(20)}), orthogonal species-specific "
       "qPCR for regulatory-consequential findings, and expansion of Asian-"
       "specific MiFish reference databases.")
    ZH(doc,
       "本探索性研究主要侷限："
       "(1) 未設萃取空白、PCR 空白、陽性對照與 mock community 基準──皆為已驗證鑑偽檢測之標準元件；"
       "(2) 日、菲僅單一樣本；"
       "(3) 每樣本未做萃取與擴增重複，無法正式分析批次變異性；"
       "(4) 12S 對近緣物種之固有分辨極限；"
       "(5) GBIF 資料偏誤限制 LIKELY 指定之解釋力；"
       "(6) 高鹽基質之抑制效應未量化。"
       "後續優先改進："
       "多標記宏條碼（MiFish + 較長粒線體或核標記）、已於混合海產展示之 Nanopore 長讀、"
       "線粒體靶向捕捉或 shotgun metagenomics、"
       "對監管有實質後果之發現做物種特異 qPCR 正交確認、擴建亞洲專屬 MiFish 參考庫。")

    H(doc, "4.4 Implications for consumer and public-health surveillance",
      "4.4 對消費者與公共衛生監測之意涵", level=2)
    EN(doc,
       "Three practical opportunities emerge from this work. First, accurate "
       "species labelling – where required by national rules – materially "
       "supports targeted allergen risk communication: our data show that "
       "consumer exposure via fish sauce in Asian markets is dominated by "
       "anchovies, sand-lance, sardines and scads, and – in Taiwan – by "
       "milkfish. Second, chondrichthyan DNA signals in tuna-labelled "
       "products, although reported here only at the ASV level and without "
       "orthogonal confirmation, align with documented contamination "
       f"pathways in canned tuna ({paren(9)}; {paren(36)}) and warrant "
       "targeted follow-up given the CITES Appendix II status of the "
       "implicated species. Third, species-level traceability is a necessary "
       "input for risk assessments that link origin-specific loads of heavy "
       f"metals or microplastics to specific fish-sauce products "
       f"({paren(9)}).")
    ZH(doc,
       "本研究帶出三項實務機會："
       "(1) 在法規要求之處，精確物種標示可實質支持過敏原風險告知──"
       "本研究顯示亞洲魚露消費暴露以鯷、玉筋魚、沙丁、竹筴為主，台灣另見虱目魚；"
       "(2) 雖僅止於 ASV 層級且未正交確認，"
       "鮪魚標示產品中之軟骨魚 DNA 訊號與罐頭鮪魚之污染路徑一致（Pecoraro 等 2020；Carvalho 等 2017），"
       "考量涉及物種之 CITES 附錄 II 保護狀態，後續值得專項追蹤；"
       "(3) 物種層級可追溯為連結原料原產地重金屬/微塑膠負載與特定魚露產品之風險評估必要輸入。")

    H(doc, "4.5 Position relative to Codex Alimentarius harmonisation",
      "4.5 相對於 Codex Alimentarius 協和化之定位", level=2)
    EN(doc,
       "CODEX STAN 302-2011 (Codex Alimentarius Commission, 2011) prescribes "
       "compositional limits but does not require species-level labelling. "
       "The present data suggest that metabarcoding could serve as a useful "
       "complementary tool for a future revision of the standard, but we do "
       "not consider the evidence sufficient for it to be adopted as an "
       "official reference method at this stage. Adoption requires, at a "
       "minimum, inter-laboratory ring trials with defined mock communities, "
       "published LOD/LOQ and robustness metrics, orthogonal benchmarking "
       "against species-specific assays, and a standardised tiered reporting "
       "protocol analogous to the STRONG / LIKELY / UNCERTAIN scheme "
       "introduced here.")
    ZH(doc,
       "CODEX STAN 302-2011 僅規範成分而不要求物種層級標示。"
       "本研究資料暗示宏條碼可作為未來標準修訂之實用輔助工具，"
       "但本研究證據尚不足以支持於現階段作為官方參考方法納入。"
       "採納之前提包括：已知組成 mock community 之實驗室間 ring trial、"
       "已公開之 LOD/LOQ 與 robustness 指標、"
       "物種特異檢測正交比對、"
       "以及類似本研究 STRONG/LIKELY/UNCERTAIN 之標準化分層報告協議。")

    # ========== 5. Conclusions ==========
    H(doc, "5. Conclusions", "五、結論", level=1)
    EN(doc,
       "This exploratory cross-market metabarcoding survey of sixty commercial "
       "Asian fish sauces yields three main contributions. First, market-level "
       "differences in dominant molecular signals are statistically detectable "
       "but entangled with marked heterogeneity of within-market dispersion, "
       "pointing to a combined biogeography × regulation interpretation of "
       "the fish-sauce landscape. Second, label concordance analysis of the "
       "16 species-named samples identifies a plausible discordance signal "
       "in Korean tuna-labelled aekjeot (4/7 UndeclaredDominant) and in "
       "Taiwanese 'bonito' fish sauce (top read = Thunnus orientalis), as "
       "well as confirmation of labelling integrity for sand-lance and "
       "anchovy aekjeot categories that are explicitly regulated by species-"
       "name rules. Third, a four-tier evidence framework combining Tier-1 "
       "mitogenome concordance and GBIF biogeographic inference offers a "
       "transparent way to publish ambiguous assignments with their "
       "confidence level, rather than collapsing them to alphabetical first "
       "hits or to genus-level spp. We therefore position DNA metabarcoding "
       "as a promising complementary tool for fish-sauce authentication and "
       "regulatory surveillance; inter-laboratory validation, mock-community "
       "benchmarking, explicit LOD/LOQ reporting and orthogonal confirmation "
       "remain required before formal adoption under CODEX STAN 302-2011.")
    ZH(doc,
       "本探索性跨市場宏條碼研究之三項主要貢獻："
       "(1) 市場間分子訊號差異可統計偵測但與市場內離散度異質性糾纏，"
       "支持「生物地理 × 法規」聯合詮釋；"
       "(2) 16 件物種聲稱樣本之標示一致性分析識別出潛在不一致訊號"
       "（韓國鮪魚 aekjeot 4/7 UndeclaredDominant；台灣「鰹魚魚露」top read = Thunnus orientalis），"
       "同時證實受物種命名規則規範之玉筋魚與鯷魚 aekjeot 類別之標示完整性；"
       "(3) Tier-1 線粒體 + GBIF 四層證據框架提供透明化歧義指定公開方式，"
       "避免按字母折疊或直接退回屬 spp.。"
       "據此將 DNA 宏條碼定位為魚露鑑偽與監管監測之有前景輔助工具；"
       "正式納入 CODEX STAN 302-2011 前尚需實驗室間驗證、mock community 基準、"
       "明確 LOD/LOQ 報告與正交確認。")

    H(doc, "Acknowledgements", "致謝", level=1)
    EN(doc, "[To be completed upon acceptance.]", indent=False)

    # ========== References ==========
    H(doc, "References", "參考文獻", level=1)

    refs_used_idx = set()  # 簡化：全部 Zotero ref 都列
    refs_used_idx.update(range(len(ZOT)))
    refs_list = [harvard(ZOT[i]) for i in sorted(refs_used_idx)] + EXTRA_REFS
    refs_list = sorted(refs_list, key=lambda s: s.split(",")[0].lower())

    for r in refs_list:
        p = doc.add_paragraph(r)
        p.paragraph_format.first_line_indent = Cm(-0.75)
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(2)
        for run in p.runs:
            run.font.name = "Times New Roman"
            run.font.size = Pt(9.5)

    doc.save(OUT)
    print(f"OUTPUT: {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

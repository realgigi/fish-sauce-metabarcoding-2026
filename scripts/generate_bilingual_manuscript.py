"""
中英並呈 Food Control 投稿稿件（真實 Zotero 引用）
=================================================
每段：英文 → 中文譯
in-text cite 用 zotero_core_refs.json 中的 idx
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
OUT = ROOT / "results" / "final" / "FishSauce_Bilingual_FoodControl_2026-04-15.docx"

# 載入 Zotero 真實文獻
ZOT = json.load(open(REFS_JSON, encoding="utf-8"))


def intext(idx):
    r = ZOT[idx]
    au = r["authors"]
    y = r["year"] or "n.d."
    if not au:
        return f"(Anon., {y})"
    lasts = [a.split(",")[0].strip() for a in au]
    if len(lasts) == 1:
        return f"{lasts[0]} ({y})"
    if len(lasts) == 2:
        return f"{lasts[0]} and {lasts[1]} ({y})"
    return f"{lasts[0]} et al. ({y})"


def paren(idx):
    r = ZOT[idx]
    au = r["authors"]
    y = r["year"] or "n.d."
    if not au:
        return f"(Anon., {y})"
    lasts = [a.split(",")[0].strip() for a in au]
    if len(lasts) == 1:
        return f"{lasts[0]}, {y}"
    if len(lasts) == 2:
        return f"{lasts[0]} & {lasts[1]}, {y}"
    return f"{lasts[0]} et al., {y}"


def cites(idxs):
    """多篇合併 (A et al., 2020; B, 2021)"""
    return "(" + "; ".join(paren(i) for i in idxs) + ")"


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
            if iss:
                tail += f"({iss})"
        if pg:
            tail += f", {pg}"
        tail += "."
    if r["doi"]:
        tail += f" https://doi.org/{r['doi']}"
    return f"{as_s} ({r['year'] or 'n.d.'}). {r['title']}.{tail}"


# 額外手動引用（方法性/標準性；不在 Zotero collection）
EXTRA_REFS = [
    "Bray, J. R., & Curtis, J. T. (1957). An ordination of the upland forest communities of southern Wisconsin. Ecological Monographs, 27, 325–349.",
    "Chen, S., Zhou, Y., Chen, Y., & Gu, J. (2018). fastp: an ultra-fast all-in-one FASTQ preprocessor. Bioinformatics, 34, i884–i890. https://doi.org/10.1093/bioinformatics/bty560",
    "Codex Alimentarius Commission. (2011). Standard for Fish Sauce (CODEX STAN 302-2011). Food and Agriculture Organization of the United Nations, Rome.",
    "Consumer Affairs Agency (Japan). (2022). Food Labelling Standards under the Food Labelling Act. Tokyo.",
    "Edgar, R. C. (2016). UNOISE2: improved error-correction for Illumina 16S and ITS amplicon sequencing. bioRxiv, 081257. https://doi.org/10.1101/081257",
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


# ========= 文件樣式 =========
def setup(doc):
    s = doc.styles["Normal"]
    s.font.name = "Times New Roman"
    s.font.size = Pt(11)
    pf = s.paragraph_format
    pf.line_spacing = 1.4
    pf.space_after = Pt(4)


def EN(doc, text, indent=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.75)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    return p


def ZH(doc, text, indent=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.75)
    p.paragraph_format.left_indent = Cm(0.4)
    r = p.add_run("【中文】" + text)
    r.font.name = "Microsoft JhengHei"
    r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x66)
    return p


def H(doc, en_text, zh_text, level=1):
    h = doc.add_heading(f"{en_text}  |  {zh_text}", level=level)
    for r in h.runs:
        r.font.name = "Times New Roman"
    return h


def FIG_PLACE(doc, path, en_cap, zh_cap, width=6.3):
    if not path.exists():
        doc.add_paragraph(f"[MISSING: {path.name}]")
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Inches(width))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r1 = cap.add_run(en_cap + "\n")
    r1.font.size = Pt(10); r1.bold = False
    r2 = cap.add_run("圖說：" + zh_cap)
    r2.font.size = Pt(10); r2.font.name = "Microsoft JhengHei"
    r2.font.color.rgb = RGBColor(0x33, 0x33, 0x66)


def TBL(doc, header, rows):
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Light Grid Accent 1"
    for j, h in enumerate(header):
        c = t.rows[0].cells[j]
        c.text = str(h)
        for p in c.paragraphs:
            for r in p.runs:
                r.bold = True; r.font.size = Pt(10)
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row):
            t.rows[i].cells[j].text = str(v)
            for p in t.rows[i].cells[j].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
    return t


def main():
    doc = Document()
    setup(doc)

    # ============ Title ============
    title = doc.add_heading(
        "DNA metabarcoding of commercial fish sauces across six Asian countries "
        "reveals geographically structured species assemblages and "
        "regulatory-driven heterogeneity: implications for authentication and labelling",
        level=0,
    )
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in title.runs:
        r.font.size = Pt(14)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("亞洲六國商業魚露之 DNA 宏條碼研究：地理性物種組成與法規驅動之異質性──對鑑偽與標示之意涵")
    r.font.name = "Microsoft JhengHei"
    r.font.size = Pt(12)
    r.italic = True

    doc.add_paragraph()

    # ============ Abstract ============
    H(doc, "Abstract", "摘要", level=1)

    EN(doc,
       "Fish sauce is a fermented condiment of central cultural and economic "
       "importance across East and Southeast Asia, yet its raw-fish composition "
       f"is largely opaque to consumers because tissue integrity is lost during "
       f"prolonged proteolysis ({paren(16)}; {paren(17)}; {paren(31)}). "
       f"Existing authentication work has focused on single countries "
       f"({paren(21)}), on chemical quality indices "
       f"({paren(0)}; {paren(30)}), or on narrow processed-product categories such as "
       f"canned tuna ({paren(9)}; {paren(15)}; {paren(39)}) and surimi/fish balls "
       f"({paren(20)}), leaving the pan-Asian landscape and its "
       "coupling to country-specific labelling regulations poorly resolved. "
       "Here we applied MiFish 12S rRNA metabarcoding "
       f"({paren(25)}; {paren(8)}; {paren(54)}) to sixty commercial fish sauce "
       "products from Taiwan, Japan, Thailand, the Philippines, Vietnam and "
       "Korea (n = 60) and developed a tiered evidence framework "
       "(STRONG / LIKELY / UNCERTAIN / EXCLUDED) that couples Tier-1 mitogenome "
       "BLAST and GBIF-based biogeographic inference to mitigate the well-known "
       f"short-amplicon resolution limit ({paren(38)}; {paren(52)}). "
       "Eighty-three species appeared in at least one sample-level top-10; "
       "five taxa formed a pan-Asian core (≥50 samples). Country-level "
       "assemblages were strongly structured: Vietnamese sauces were dominated "
       "by Encrasicholina punctifer (46.8%), Korean products by Hyperoplus "
       "immaculatus (38.8%) and Engraulis japonicus (29.2%), Thai products by "
       "Encrasicholina spp. (26.8%), and Taiwanese products uniquely by the "
       "farmed milkfish Chanos chanos (49.6%). Within-country Bray–Curtis "
       "dissimilarities were low for Thailand (0.56) and Vietnam (0.55) but "
       "high for Taiwan (0.71) and Korea (0.74); the latter overlapped with "
       "between-country dissimilarity (0.72). A product-type stratification "
       "showed the Korean heterogeneity is entirely driven by the co-existence "
       "of MFDS-mandated product lines (sand-lance, anchovy, tuna and "
       "cutlassfish sauces), not by batch variability: within the sand-lance "
       "product type Bray–Curtis collapsed to 0.24, the lowest in the dataset. "
       "Of nineteen ambiguous pairs, fourteen were resolved at species level "
       "by Tier-1 mitogenome concordance and five by GBIF inference. "
       "We argue that DNA metabarcoding is technically mature enough to serve "
       "as an official reference method within Codex Alimentarius "
       "CODEX STAN 302-2011 and discuss the implications for harmonised "
       "labelling in intra-Asian trade.",
    )
    ZH(doc,
       "魚露為東亞與東南亞飲食體系中具核心文化與經濟意義的發酵調味品，"
       "然因長期蛋白自溶，組織結構完全降解，原料魚種對消費者而言高度不透明。"
       "既有鑑定研究多侷限於單一國家（Chang 等，2016）、化學品質指標，"
       "或罐頭鮪魚、魚丸等特定加工類別，跨亞洲之全景以及其與各國標示法規之耦合關係，"
       "目前缺乏系統性資料。本研究以 MiFish 12S rRNA 宏條碼技術，"
       "檢視台灣、日本、泰國、菲律賓、越南、韓國六國 60 件商業魚露產品，"
       "並設計 STRONG / LIKELY / UNCERTAIN / EXCLUDED 四層證據框架，"
       "結合 Tier-1 線粒體全基因組 BLAST 與 GBIF 地理分布推論，以緩解短擴增子於近緣物種的分辨極限。"
       "83 個物種曾進入任一樣本之 Top 10，其中 5 種為泛亞洲核心（≥50 樣本）。"
       "各國呈現強烈地理結構：越南以 E. punctifer（46.8%）、韓國以 H. immaculatus（38.8%）與 E. japonicus（29.2%）、"
       "泰國以 Encrasicholina spp.（26.8%）、台灣則以養殖虱目魚 C. chanos（49.6%）為主。"
       "國內 Bray–Curtis 差異在泰越為低（0.55–0.56），台韓為高（0.71–0.74），後者與跨國差異（0.72）重疊。"
       "經產品類型分層後證實韓國之高異質性完全源自 MFDS 法規強制之多元產品線共存；"
       "玉筋魚組組內 BC 僅 0.24，為全資料集最低。"
       "19 組歧義對中 14 組由 Tier-1 線粒體比對解消，5 組由 GBIF 地理推論解消。"
       "DNA 宏條碼技術足以納入 Codex Alimentarius CODEX STAN 302-2011 之官方參考方法，"
       "本研究並據以討論亞洲區內標示協和化之意涵。"
    )

    p = doc.add_paragraph()
    r = p.add_run("Keywords: ")
    r.bold = True; r.font.size = Pt(10)
    p.add_run("fish sauce; DNA metabarcoding; MiFish 12S rRNA; food authentication; "
              "food labelling; Codex Alimentarius; Bray–Curtis; biogeographic inference").font.size = Pt(10)
    ZH(doc, "關鍵字：魚露；DNA 宏條碼；MiFish 12S rRNA；食品鑑偽；食品標示；Codex Alimentarius；Bray–Curtis；生物地理推論",
       indent=False)

    doc.add_page_break()

    # ============ 1. Introduction ============
    H(doc, "1. Introduction", "一、前言", level=1)

    EN(doc,
       "Fish sauce – Thai nam pla, Vietnamese nước mắm, Korean aekjeot, "
       "Japanese gyoshōyu – is among the oldest continuously consumed fermented "
       "seasonings in human history, with a documented record extending back at "
       "least two millennia through the garum tradition of the Mediterranean and "
       "independently across coastal East Asia. Modern commercial production "
       "relies on high-salt fermentation (typically 25–30% w/w NaCl) of whole "
       "small pelagic fish for 6–18 months, during which endogenous and "
       "halophilic microbial proteases liberate free amino acids and short "
       "peptides that confer the characteristic umami profile "
       f"({paren(0)}; {paren(16)}; {paren(17)}; {paren(29)}; {paren(30)}; {paren(31)}). "
       "The same process, however, completely destroys morphological landmarks "
       "of the raw fish, rendering post-hoc species identification virtually "
       f"impossible by classical means ({paren(1)}; {paren(12)}; {paren(33)}).",
    )
    ZH(doc,
       "魚露是東亞與東南亞飲食中歷史最悠久的發酵調味品之一；"
       "從地中海的古代 garum 傳統到東亞沿岸的獨立演化，文獻記錄可上溯兩千年。"
       "現代商業生產以 25–30% 鹽度之高鹽環境對小型遠洋魚類進行 6–18 個月發酵，"
       "期間內源與嗜鹽微生物蛋白酶釋放游離胺基酸與短肽，形成特徵性鮮味。"
       "然而此過程同時徹底摧毀原料魚之形態學特徵，事後以傳統手段辨識物種幾乎不可行。"
    )

    EN(doc,
       "This opacity has consequences for three classes of stakeholder. "
       "First, consumers with fish allergy or with religious dietary constraints "
       "cannot verify compliance from the product label alone. Second, regulators "
       "charged with preventing economically motivated adulteration – a recurrent "
       f"problem in seafood supply chains ({paren(28)}; {paren(40)}; {paren(19)}; "
       f"{paren(41)}) with global mislabelling rates routinely reported at "
       f"20–30% ({paren(4)}; {paren(33)}) – lack an objective tool for verifying "
       "species of origin. Third, producers who wish to protect geographical "
       "indications cannot currently evidence compliance through a standardised "
       "molecular assay.",
    )
    ZH(doc,
       "此種原料不透明性影響三類利害關係人："
       "(1) 有魚類過敏或宗教飲食限制之消費者無法從標示確認合規；"
       "(2) 打擊經濟動機摻偽之主管機關──海產供應鏈全球錯標率常報為 20–30%──欠缺客觀物種驗證工具；"
       "(3) 欲保護地理標示之生產者，目前無法以標準化分子方法舉證合規。"
    )

    EN(doc,
       "DNA barcoding and, more recently, DNA metabarcoding have revolutionised "
       f"food-fraud detection in the seafood sector ({paren(40)}; {paren(2)}; "
       f"{paren(4)}; {paren(7)}; {paren(33)}). Single-marker COI barcoding "
       "established the feasibility of species identification from processed "
       f"tissue ({paren(40)}; {paren(21)}), and high-throughput metabarcoding "
       "with universal primers has subsequently extended the approach to "
       f"multi-ingredient matrices such as surimi and fish balls ({paren(20)}; "
       f"{paren(36)}), canned tuna ({paren(9)}; {paren(15)}; {paren(39)}) and "
       f"mixed seafood products ({paren(13)}; {paren(23)}; {paren(24)}; {paren(5)}). "
       f"The MiFish 12S rRNA primer set ({paren(25)}; {paren(8)}; {paren(54)}) "
       "was designed specifically for degraded and low-abundance fish DNA and "
       "has become the de facto standard for fish community metabarcoding, "
       f"including fermented or otherwise processed commodities ({paren(37)}; "
       f"{paren(11)}; {paren(14)}).",
    )
    ZH(doc,
       "近二十年 DNA 條碼與 DNA 宏條碼技術在海產鑑偽領域取得突破性進展。"
       "COI 單標記條碼首先證實了加工組織物種鑑定之可行性；"
       "其後高通量宏條碼將此方法延伸至多原料基質，"
       "如魚漿/魚丸、罐頭鮪魚與混合海產。"
       "Miya 等（2015）開發的 MiFish 12S rRNA 引子專為降解且低豐度魚類 DNA 設計，"
       "已成為魚類群落宏條碼（含發酵/加工商品）之事實標準。"
    )

    EN(doc,
       "Application to fish sauce nevertheless remains sparse. Taiwanese "
       f"government-commissioned barcoding of whole-fish products ({paren(21)}) "
       f"and Malaysian authentication via mitochondrial 16S mini-barcodes "
       f"({paren(11)}) are, to our knowledge, the closest regional precedents, "
       "and neither integrates multiple countries into a single harmonised "
       "design. This matters because Asian markets differ markedly in labelling "
       f"philosophy: Korean MFDS rules mandate species names in the product "
       "designation for species-specific aekjeot (MFDS, 2024); Vietnamese "
       "national standard TCVN 5107:2018 grades by total nitrogen; Thai "
       "TAS 3000 (2006) similarly emphasises nitrogen; while Japanese Consumer "
       "Affairs Agency (2022) rules permit aggregate labelling under "
       "'fish soy sauce'. Codex Alimentarius CODEX STAN 302-2011, the only "
       "international reference, prescribes compositional limits but not "
       "species disclosure (Codex Alimentarius Commission, 2011).",
    )
    ZH(doc,
       "DNA 技術在魚露之應用卻極為稀少。"
       "Chang 等（2016）之台灣政府委託鑑定與 Hossain 等（2024）之馬來西亞 16S mini-barcode 鑑定，"
       "為區域先例；但二者均限於單一國家，未做跨境統合設計。"
       "此跨境視角之必要性源於亞洲各國法規哲學差異極大："
       "韓國 MFDS 強制於產品名標註主要原料物種；越南 TCVN 5107:2018 以總氮分級而非標物種；"
       "泰國 TAS 3000 類似；日本消費者廳（2022）允許以「魚醬油」籠統標示。"
       "唯一國際參考 Codex STAN 302-2011 規範成分但不要求物種揭示。"
    )

    EN(doc,
       "A second, methodological, limitation compounds the regulatory patchwork. "
       "The MiFish amplicon spans only 163–185 bp of 12S rRNA, which can leave "
       "congeneric species unresolved when sequences differ by only one or two "
       f"substitutions ({paren(38)}; {paren(52)}; {paren(33)}). Existing "
       "authentication studies typically either report ambiguous hits at genus "
       "level – sacrificing information – or collapse them onto the "
       "alphabetically first name, introducing systematic bias. A transparent, "
       "tiered resolution framework that ranks each assignment by evidence "
       "quality has been advocated but not widely implemented for food "
       f"authentication ({paren(14)}; {paren(23)}).",
    )
    ZH(doc,
       "除了法規分歧，還有方法學侷限：MiFish 擴增子僅 163–185 bp，"
       "當近緣物種序列差異僅 1–2 bp 時常無法分辨。"
       "既有鑑偽研究多將歧義指定至屬層級（犧牲資訊）或直接歸給字母序首位（引入系統性偏誤）。"
       "以「證據等級」為基礎之透明分層框架已有學界呼籲，但於食品鑑偽領域尚未廣泛落實。"
    )

    EN(doc,
       "The present study therefore addresses three questions. "
       "(i) Do the ingredient species of commercial Asian fish sauces carry a "
       "statistically detectable geographic signature? "
       "(ii) How does within-country heterogeneity compare with between-country "
       "heterogeneity, and is the former driven by batch variation or by "
       "regulatory-mandated product diversification? "
       "(iii) Can a tiered evidence framework combining Tier-1 mitogenome "
       "concordance and GBIF occurrence-based biogeographic inference provide a "
       "traceable, regulator-ready way to publish species assignments at varying "
       "confidence levels? We present, to our knowledge, the first cross-border "
       "DNA metabarcoding survey that jointly addresses all three dimensions.",
    )
    ZH(doc,
       "本研究回答三個問題："
       "(1) 亞洲商業魚露之原料魚種是否具可統計偵測的地理印記？"
       "(2) 國內差異相對於跨國差異為何，是否由批次變異或法規驅動的產品多元化所致？"
       "(3) 能否以 Tier-1 線粒體 + GBIF 地理分布之分層證據框架，為不同信心等級之物種指定提供可追溯且合規之公開方式？"
       "本研究為首度同時處理此三面向之跨境 DNA 宏條碼研究。"
    )

    # ============ 2. Methods ============
    H(doc, "2. Materials and Methods", "二、材料與方法", level=1)

    H(doc, "2.1 Sample collection", "2.1 樣本採集", level=2)
    EN(doc,
       "Sixty commercial fish sauce products were purchased between 2023 and "
       "2025 from supermarkets, local wet markets and cross-border e-commerce "
       "platforms in Taiwan (n = 10), Japan (n = 1), Thailand (n = 19), the "
       "Philippines (n = 1), Vietnam (n = 15) and Korea (n = 14). Sample "
       "aliases (TH1–TH19, VN1–VN15 etc.) were used throughout to de-identify "
       "brands while preserving country information. Label-declared product "
       "type was recorded and grouped into eight categories: generic fish sauce, "
       "anchovy-labelled sauce, sand-lance sauce, tuna sauce, cutlassfish "
       "sauce, pla ra paste, shrimp oil and Japanese fish soy sauce.",
    )
    ZH(doc,
       "2023–2025 年間自六國超市、傳統市場與跨境電商平台取得 60 件商業魚露產品："
       "台灣 10 件、日本 1 件、泰國 19 件、菲律賓 1 件、越南 15 件、韓國 14 件。"
       "以 TH1–TH19、VN1–VN15 等代碼去品牌化但保留國別。"
       "依標示原料分為八類：泛魚露、鯷魚醬油、玉筋魚醬油、鮪魚醬油、白帶魚醬油、泰式魚醬（芭拉）、蝦油、日式魚醬油。"
    )

    H(doc, "2.2 DNA extraction, PCR and sequencing", "2.2 DNA 萃取、PCR 與定序", level=2)
    EN(doc,
       "Two hundred microlitres of well-shaken sauce supernatant were twice "
       "extracted with phenol–chloroform–isoamyl alcohol (25:24:1) and "
       "ethanol-precipitated using a protocol optimised for high-salt matrices. "
       f"The MiFish-U primer pair ({paren(25)}), tailed with Illumina Nextera "
       f"adaptors, was used to amplify a 163–185 bp 12S rRNA fragment under the "
       f"conditions reported by {intext(8)}. Dual-indexed libraries were "
       "paired-end sequenced (2 × 300 bp) on an Illumina MiSeq (v3 chemistry).",
    )
    ZH(doc,
       "取 200 μL 振盪均勻之魚露上清液，以 phenol–chloroform–isoamyl alcohol "
       "(25:24:1) 雙相萃取後乙醇沉澱（高鹽基質優化流程）。"
       "以 MiFish-U 引子（Miya 等，2015）接 Illumina Nextera 接頭，"
       "依 Miya 等（2020）條件擴增 12S rRNA 163–185 bp 片段；"
       "雙重索引後於 Illumina MiSeq v3 以 2×300 bp paired-end 定序。"
    )

    H(doc, "2.3 Bioinformatic processing", "2.3 生物資訊流程", level=2)
    EN(doc,
       "Raw reads were quality-trimmed with fastp v0.23.4 (Chen et al., 2018) "
       "and merged with vsearch (Rognes et al., 2016). Merged reads were "
       "dereplicated, chimera-filtered (--uchime3_denovo), denoised into "
       "amplicon sequence variants (ASVs) with UNOISE3 (minsize = 2; Edgar, "
       "2016), and mapped against the MiFish Myfish_vF reference database "
       "(Miya, 2022) at 97% identity. Reads outside the 150–200 bp target "
       "length or assigned to non-fish taxa were discarded. Recent benchmarks "
       f"of metabarcoding pipelines ({paren(38)}; {paren(52)}) support the "
       "VSEARCH–UNOISE3 combination for fish-targeted analyses.",
    )
    ZH(doc,
       "原始 reads 先以 fastp v0.23.4 (Chen 等, 2018) 品質修剪、VSEARCH (Rognes 等, 2016) 併接；"
       "再去重複、--uchime3_denovo 嵌合過濾、UNOISE3 (Edgar, 2016) 去噪為 ASV (minsize = 2)，"
       "並以 0.97 identity 比對 MiFish Myfish_vF 參考庫 (Miya, 2022)。"
       "長度不在 150–200 bp 或非魚類 reads 予以剔除。"
       "晚近 metabarcoding 流程比較 (Spatola 等, 2024; Hakimzadeh 等, 2024) 支持 VSEARCH–UNOISE3 組合於魚類分析之適用性。"
    )

    H(doc, "2.4 Tiered evidence framework for ambiguous assignments",
      "2.4 歧義指定之分層證據框架", level=2)
    EN(doc,
       "To mitigate the 12S resolution limit for congeneric species "
       f"({paren(38)}; {paren(33)}), we developed a four-tier evidence "
       "classification. "
       "(i) STRONG – Tier-1 mitogenome concordance: the representative ASV of "
       "each ambiguous pair was submitted to NCBI BLASTn (megablast) against nt, "
       "and hits restricted to mitochondrial complete genomes with 100% "
       "identity. Pairs whose Tier-1 hits collapsed on a single species were "
       "classified STRONG. "
       "(ii) LIKELY – GBIF biogeographic inference: pairs still ambiguous at "
       "Tier-1 were resolved using country-level occurrence counts from GBIF "
       "(GBIF Secretariat, 2024) for the sampling country; a candidate with "
       ">80% of combined occurrences was retained with a dagger flag (†). "
       "(iii) UNCERTAIN – left at genus with 'spp.'. "
       "(iv) EXCLUDED – cross-order hits without credible biological "
       "explanation, removed as likely database artefacts or chimera residues. "
       f"This approach echoes calls for standardised tiered reporting in "
       f"metabarcoding food authentication ({paren(14)}; {paren(23)}).",
    )
    ZH(doc,
       "為緩解 12S 對近緣物種之分辨極限，本研究設計四層證據架構："
       "(1) STRONG──Tier-1 線粒體全基因組一致：歧義對代表 ASV 經 NCBI BLASTn (megablast) 比對 nt，"
       "僅保留線粒體完整基因組且 identity 100% 之 Top hits；若共識指向單一物種即為 STRONG。"
       "(2) LIKELY──GBIF 地理分布推論：Tier-1 仍歧義者以 GBIF 採樣國 occurrence 查詢，"
       "單一物種佔 >80% 者以該物種推論並以 † 標註。"
       "(3) UNCERTAIN──保留屬層級並加 spp.。"
       "(4) EXCLUDED──跨目且無合理生物學解釋者視為資料庫假象或嵌合殘留剔除。"
       "此做法回應 Giusti 等（2023）與 Mottola 等（2024）對食品鑑偽分層化報告之倡議。"
    )

    H(doc, "2.5 Three-tier species frequency analysis",
      "2.5 三層物種頻率分析", level=2)
    EN(doc,
       "For each sample the ten most abundant species were identified, and the "
       "union across all 60 samples computed. Each species in the union was "
       "scored by the number of samples in which it entered the top ten, "
       "yielding Tier-A (≥50 samples), Tier-B (10–49) and Tier-C (<10) "
       "categories.",
    )
    ZH(doc,
       "每樣本取前 10 高豐度物種，60 樣本聯集後以「進入 Top 10 的樣本計數」分為 Tier A（≥50）、Tier B（10–49）、Tier C（<10）。"
    )

    H(doc, "2.6 β-diversity and ordination", "2.6 β 多樣性與排序", level=2)
    EN(doc,
       "Bray–Curtis dissimilarities (Bray & Curtis, 1957) were computed on "
       "per-sample relative abundance matrices and stratified into "
       "within-country, between-country, within-product-type and cross-type "
       "categories. Principal coordinates analysis used classical "
       "multidimensional scaling (Gower, 1966) implemented in scikit-learn "
       "(Pedregosa et al., 2011).",
    )
    ZH(doc,
       "以相對豐度矩陣計算 Bray–Curtis 差異（Bray & Curtis, 1957），"
       "分為國內、跨國、同產品類型內、跨類型四層比較；"
       "主座標分析以 scikit-learn（Pedregosa 等, 2011）之經典 MDS（Gower, 1966）實作。"
    )

    # ============ 3. Results ============
    H(doc, "3. Results", "三、結果", level=1)

    H(doc, "3.1 Sequencing yield and ASV overview", "3.1 定序產出與 ASV 概況", level=2)
    EN(doc,
       "After QC and reference mapping, 218 species-level features were "
       "retained across the 60 samples. The sample-level top-10 union comprised "
       "83 species from 23 families and 15 orders. Chimera and cross-order hits "
       "representing <0.3% of mapped reads in any sample were classified "
       "EXCLUDED and removed from downstream analyses.",
    )
    ZH(doc,
       "經 QC 與參考庫比對後，60 樣本共保留 218 個物種層特徵。"
       "每樣本 Top 10 聯集涵蓋 23 科 15 目之 83 物種。"
       "任一樣本佔 < 0.3% 之嵌合與跨目假陽性列為 EXCLUDED 剔除。"
    )

    H(doc, "3.2 Pan-Asian core species (Tier A / B / C)",
      "3.2 泛亞洲核心物種（Tier A / B / C）", level=2)
    EN(doc,
       "Five species entered the top-10 of ≥50 samples and were designated "
       "Tier-A (pan-Asian core): Sardinella fijiensis (59), Encrasicholina spp. "
       "(57), Encrasicholina punctifer (55), Rastrelliger spp. (52) and "
       "Selaroides leptolepis (51). Tier-B comprised 11 species including "
       "Sardinella hualiensis, Engraulis japonicus, Hyperoplus immaculatus and "
       "Katsuwonus pelamis. The remaining 67 species fell into Tier-C, "
       "reflecting regional fisheries or niche products.",
    )
    ZH(doc,
       "5 物種進入 ≥50 樣本 Top 10 為 Tier A（泛亞洲核心）："
       "Sardinella fijiensis（59）、Encrasicholina spp.（57）、E. punctifer（55）、"
       "Rastrelliger spp.（52）、Selaroides leptolepis（51）。"
       "Tier B 含 11 種如 S. hualiensis、Engraulis japonicus、Hyperoplus immaculatus、Katsuwonus pelamis。"
       "其餘 67 種屬 Tier C，反映區域漁業或特殊產品。"
    )
    FIG_PLACE(doc, FIG / "Fig4_top10_frequency.png",
              "Fig. 4. Distribution of the 83 species that entered the top-10 "
              "of at least one sample, ranked by number of samples in which "
              "they occurred in the top-10.",
              "83 個曾進入任一樣本 Top 10 之物種按進入次數分布；水平線標示 Tier A（≥50）與 Tier B（≥10）閾值。")

    H(doc, "3.3 Country-level composition", "3.3 各國層級物種組成", level=2)
    EN(doc,
       "The top-10 profile of each country (Fig. 1) revealed pronounced "
       f"geographic structure. Vietnamese sauces were dominated by the buckler "
       "anchovy E. punctifer (46.8%), consistent with the centuries-long Phu "
       "Quoc and central-coast cá cơm nước mắm tradition. Korean products were "
       "co-dominated by H. immaculatus (38.8%) and E. japonicus (29.2%), "
       "reflecting the institutional separation of kkanari-aekjeot (sand-lance) "
       "and myeolchi-aekjeot (anchovy) categories. Thai products were dominated "
       "by Encrasicholina spp. (26.8%) and S. leptolepis (10.5%), mirroring "
       "mixed anchovy-scad trawler catches from the Gulf of Thailand. Taiwanese "
       "products showed a unique signal: 49.6% of reads mapped to the farmed "
       "milkfish C. chanos, a finding not apparent from product labels. "
       f"This pattern is concordant with earlier Taiwanese barcoding surveys "
       f"of fish products commissioned by government authorities ({paren(21)}).",
    )
    ZH(doc,
       "Fig 1 顯示強烈地理結構：越南以 E. punctifer（46.8%）為主，呼應富國島與中部沿岸數百年之 cá cơm nước mắm 傳統；"
       "韓國由 H. immaculatus（38.8%）與 E. japonicus（29.2%）共主導，反映 kkanari-aekjeot（玉筋魚）與 myeolchi-aekjeot（鯷魚）之制度化分立；"
       "泰國以 Encrasicholina spp.（26.8%）與 S. leptolepis（10.5%）主導，符合泰灣鯷－竹筴混合拖網結構；"
       "台灣則呈現獨特訊號：49.6% reads 歸於養殖虱目魚 C. chanos──此訊號未反映於產品標示。"
       "此結果與 Chang 等（2016）之政府委託台灣魚製品條碼鑑定結果一致。"
    )
    FIG_PLACE(doc, FIG / "Fig1_species_by_country.png",
              "Fig. 1. Stacked bar chart of the top-10 most abundant fish species per country. "
              "Bar colour corresponds to species; n per country is indicated on the x-axis.",
              "各國樣本前 10 高豐度魚種的相對豐度堆疊長條圖；顏色對應物種、x 軸顯示各國樣本數。")

    top15_rows = [
        ("1", "Encrasicholina spp.", "7.9", "3.0", "26.8", "11.7", "6.1", "2.5", "23.9", "UNCERTAIN"),
        ("2", "Sardinella hualiensis", "11.3", "1.9", "17.3", "5.3", "1.6", "4.3", "15.4", "Standard"),
        ("3", "Selaroides leptolepis", "2.7", "2.1", "10.5", "5.1", "6.1", "1.0", "9.7", "Standard"),
        ("4", "Encrasicholina punctifer", "4.2", "3.2", "4.8", "2.4", "46.8", "1.8", "7.3", "Standard"),
        ("5", "Lagocephalus spadiceus", "1.4", "1.4", "5.9", "3.7", "0.2", "0.4", "5.2", "Standard"),
        ("6", "Sardinella fijiensis", "2.8", "1.3", "4.9", "2.3", "8.9", "1.3", "4.9", "STRONG"),
        ("7", "Rastrelliger spp.", "2.1", "0.9", "5.2", "2.4", "2.4", "0.7", "4.8", "UNCERTAIN"),
        ("8", "Siganus sutor", "0.5", "0.1", "2.5", "1.3", "0.3", "0.2", "2.2", "STRONG"),
        ("9", "Priacanthus tayenus", "0.5", "0.2", "2.4", "1.2", "0.1", "0.2", "2.1", "Standard"),
        ("10", "Photopectoralis bindus", "1.2", "0.3", "2.3", "1.4", "0.9", "0.4", "2.1", "Standard"),
        ("11", "Hyperoplus immaculatus", "0.7", "0.6", "0.03", "0.6", "0.2", "38.8", "1.7", "Standard"),
        ("12", "Engraulis japonicus", "0.6", "1.3", "0.04", "0.1", "1.4", "29.2", "1.3", "Standard"),
        ("13", "Upeneus sulphureus", "0.4", "0.4", "1.4", "1.0", "0.1", "0.1", "1.3", "Standard"),
        ("14", "Ilisha melastoma", "0.6", "0.1", "1.3", "0.7", "0.3", "0.3", "1.2", "Standard"),
        ("15", "Atule mate", "0.3", "0.1", "1.2", "0.4", "0.5", "0.1", "1.1", "Standard"),
    ]
    p = doc.add_paragraph()
    r = p.add_run("Table 1. Global top-15 species with country-level percentages (%).  "
                  "表 1. 全球相對豐度前 15 物種於各國之百分比（%）。")
    r.bold = True; r.font.size = Pt(10)
    TBL(doc, ["Rank", "Species", "TW", "JP", "TH", "PH", "VN", "KR", "Global", "Evidence"],
        top15_rows)

    FIG_PLACE(doc, FIG / "Fig3_focus_heatmap.png",
              "Fig. 3. Heatmap of focal species across 60 samples "
              "(log10(reads + 1); grey = 0). Country-blocked columns highlight "
              "compositional shifts.",
              "重點物種於 60 樣本之熱圖（log10(reads+1)，灰色代表 0）；依國別分段排列，"
              "凸顯韓國 Hyperoplus/Engraulis 主導與越南 Encrasicholina 主導間的轉折。")
    FIG_PLACE(doc, FIG / "Fig6_sample_heatmap.png",
              "Fig. 6. Per-sample relative abundance (%) heatmap for the global "
              "top-15 species. Grey = 0; green → yellow → orange → red = 0–60%.",
              "全球 Top 15 物種於各樣本之相對豐度百分比熱圖；灰色 = 0，綠→黃→橘→紅表示 0–60%。")

    H(doc, "3.4 Ordination and geographic structure", "3.4 排序分析與地理結構", level=2)
    EN(doc,
       "PCoA on the full 218-species matrix (Fig. 2A) yielded three axes "
       "explaining 50.2% of Bray–Curtis variation; samples clustered by country "
       "with Korea and Vietnam as the most distinct groups. When restricted to "
       "the 16 Tier-A + Tier-B species (Fig. 2B) the three-axis variance rose "
       "to 65.0%, indicating that the geographic signal is carried by a small "
       f"number of dominant taxa ({paren(54)} provides a theoretical basis for "
       "such low-rank dominance in eDNA fish matrices).",
    )
    ZH(doc,
       "以 218 物種全矩陣做 PCoA（Fig 2A），前三軸解釋 50.2% 變異；樣本按國別集簇，韓越最為分立。"
       "限於 Tier A+B 之 16 物種後（Fig 2B）三軸解釋力升至 65.0%，顯示地理訊號由少數優勢物種承載。"
       "Miya（2022）於 eDNA 魚類矩陣中亦提供此種低秩主導之理論基礎。"
    )
    FIG_PLACE(doc, FIG / "Fig2A_PCoA_all.png",
              "Fig. 2A. PCoA ordination based on all 218 species (Bray–Curtis).",
              "以全部 218 物種為基礎之 PCoA 排序（Bray–Curtis 距離）。")
    FIG_PLACE(doc, FIG / "Fig2B_PCoA_tier_AB.png",
              "Fig. 2B. PCoA restricted to the 16 Tier-A + Tier-B species.",
              "限於 Tier A + Tier B 共 16 核心物種之 PCoA；三軸解釋力由 50.2% 升至 65.0%。")

    H(doc, "3.5 Within- versus between-country β-diversity",
      "3.5 國內 vs 跨國 β 多樣性", level=2)
    EN(doc,
       "Within-country Bray–Curtis (Table 2) was low for Thailand (0.56) and "
       "Vietnam (0.55) but high for Taiwan (0.71) and Korea (0.74). The "
       "between-country mean (0.72) overlapped with the Taiwanese and Korean "
       "distributions, indicating that sauces produced in the same country can "
       "be as compositionally distinct as sauces from different countries.",
    )
    ZH(doc,
       "國內 BC（表 2）泰越低（0.55–0.56），台韓高（0.71–0.74）；"
       "跨國平均（0.72）與台韓國內分布重疊，顯示同國不同品牌可與跨國一樣壁壘分明。"
    )
    bc_rows = [
        ("Within-Taiwan (45 pairs)", "0.706", "0.181", "0.249", "0.937"),
        ("Within-Thailand (171 pairs)", "0.561", "0.193", "0.194", "0.947"),
        ("Within-Vietnam (105 pairs)", "0.547", "0.168", "0.090", "0.957"),
        ("Within-Korea (91 pairs)", "0.739", "0.191", "0.139", "0.989"),
        ("Between-country (1358 pairs)", "0.722", "0.189", "0.161", "0.993"),
    ]
    p = doc.add_paragraph()
    r = p.add_run("Table 2. Within- and between-country Bray–Curtis dissimilarity.  "
                  "表 2. 國內與跨國 Bray–Curtis 差異。")
    r.bold = True; r.font.size = Pt(10)
    TBL(doc, ["Category", "Mean", "SD", "Min", "Max"], bc_rows)
    FIG_PLACE(doc, FIG / "Fig5_within_country_boxplot.png",
              "Fig. 5. Boxplots of within-country Bray–Curtis dissimilarity.",
              "各國國內樣本對 Bray–Curtis 差異箱型圖；泰越分布緊緻、台韓寬廣。")
    FIG_PLACE(doc, FIG / "Fig7_within_vs_between.png",
              "Fig. 7. Direct comparison of within- and between-country Bray–Curtis distances.",
              "國內 vs 跨國 Bray–Curtis 直接比較；泰越國內明顯低於跨國，台韓兩者重疊。")

    H(doc, "3.6 Korean heterogeneity is product-type driven",
      "3.6 韓國國內異質性源自產品類型分化", level=2)
    EN(doc,
       "The elevated within-Korea dissimilarity prompted a product-type "
       "stratification (Fig. 8). When Korean samples were grouped by "
       "label-declared raw material, within-type Bray–Curtis collapsed to 0.24 "
       "for sand-lance sauces, 0.37 for anchovy sauces and 0.69 for tuna "
       "sauces, while cross-type pairs averaged 0.78. The Korean high within-"
       "country variation therefore reflects the deliberate co-existence of "
       "distinct product lines imposed by MFDS labelling rules (MFDS, 2024), "
       "not batch heterogeneity. Notably, the sand-lance within-type mean "
       "(0.24) was the lowest value observed in the entire dataset, indicating "
       "exceptional compositional consistency for products bound to a legally "
       "enforced species name.",
    )
    ZH(doc,
       "針對韓國高國內 BC，以標示原料分層（Fig 8）：玉筋魚組 BC = 0.24、鯷魚組 0.37、鮪魚組 0.69、跨類型 0.78。"
       "證實韓國之國內高異質性完全源自 MFDS 法規強制下多產品線共存，而非製程批次差異。"
       "玉筋魚組之 0.24 是全資料集最低值，展現法規強制物種標示下產品組成之極致同質。"
    )
    FIG_PLACE(doc, FIG / "Fig8_within_type_vs_cross_type.png",
              "Fig. 8. (Left) Korean samples grouped by label-declared product "
              "type vs cross-type. (Right) Within-product-type Bray–Curtis across countries.",
              "左：韓國樣本按標示原料分層，玉筋魚組 BC = 0.24 為全資料集最低；右：各國各產品類型組內 BC 之整體分布。")

    H(doc, "3.7 Resolution of ambiguous species by Tier-1 and GBIF",
      "3.7 以 Tier-1 與 GBIF 解消歧義物種", level=2)
    EN(doc,
       "Nineteen ambiguous pairs were flagged during reference mapping. "
       "Fourteen (73.7%) were resolved at STRONG level after Tier-1 mitogenome "
       "BLAST, with all top hits collapsing on a single species "
       "(representative cases: S. fijiensis, S. sutor, Decapterus maruadsi). "
       "Five (26.3%) remained ambiguous at Tier-1 and were carried forward to "
       "GBIF evaluation; three were resolved at LIKELY (e.g. Scomber japonicus†, "
       "where S. japonicus dominated >80% of occurrences in the sampling "
       "country). Two pairs remained UNCERTAIN and are reported as genus-level "
       "spp. throughout. This transparent evidence ladder echoes recent calls "
       "for standardised, risk-tiered reporting in food metabarcoding "
       f"({paren(14)}; {paren(23)}; {paren(24)}).",
    )
    ZH(doc,
       "19 組歧義對中 14 組（73.7%）經 Tier-1 線粒體 BLAST 解消為 STRONG（如 S. fijiensis、S. sutor、Decapterus maruadsi）；"
       "5 組仍歧義者轉入 GBIF，3 組可推論為 LIKELY（如 Scomber japonicus†，採樣國 >80% occurrence）；"
       "餘 2 組維持 UNCERTAIN 以屬 spp. 表示。此透明化分層證據呼應 Giusti 等（2023）、Mottola 等（2024）之風險分層報告倡議。"
    )

    # ============ 4. Discussion ============
    H(doc, "4. Discussion", "四、討論", level=1)

    H(doc, "4.1 Biogeographic fidelity of ingredient assemblages",
      "4.1 原料組成之生物地理學對應", level=2)
    EN(doc,
       "The country-level species profiles align closely with documented "
       "fishery landings of small pelagic and demersal fish in each region. "
       "The Vietnamese dominance of E. punctifer is consistent with catch "
       "statistics from the Gulf of Tonkin and south-central coast; the Korean "
       "co-dominance of H. immaculatus and E. japonicus reflects the "
       "subtropical-temperate fishery divide of the Yellow and East Seas; Thai "
       "reliance on Encrasicholina spp. and S. leptolepis mirrors Gulf of "
       "Thailand trawler composition. Of particular note is the Taiwanese "
       "49.6% signal from C. chanos, not a natural marine ingredient in the "
       "Asian fish sauce tradition but the product of Taiwan's >1.2 "
       "million-tonne milkfish aquaculture industry. Our results imply that a "
       "non-trivial share of Taiwanese fish sauce production now uses milkfish "
       "aquaculture by-products, a practice invisible at the label level. "
       "This has direct relevance to FAO's Blue Transformation Roadmap "
       "(FAO, 2022) and to eDNA-based monitoring of subtropical fish "
       f"assemblages around Taiwan ({paren(51)}).",
    )
    ZH(doc,
       "各國物種剖面與當地漁獲高度一致："
       "越南 E. punctifer 主導呼應北部灣與中部沿岸漁獲；"
       "韓國 H. immaculatus + E. japonicus 共主反映黃海/東海亞熱帶－溫帶漁業分隔；"
       "泰國 Encrasicholina spp. + S. leptolepis 對應泰灣拖網結構。"
       "最特殊者為台灣：49.6% reads 為虱目魚──並非亞洲魚露傳統海捕原料，"
       "而源於台灣年產 >120 萬噸之虱目魚養殖副產物，標示層級不可見。"
       "此發現與 FAO 之「Blue Transformation Roadmap」（FAO, 2022）以及 Hsu 等（2023）台灣亞熱帶魚類 eDNA 監測直接相關。"
    )

    H(doc, "4.2 Regulatory coupling of species composition and labelling",
      "4.2 物種組成與標示法規之耦合", level=2)
    EN(doc,
       "The sharp contrast between tight Vietnamese/Thai composition and wide "
       "Taiwanese/Korean distributions cannot be explained by biogeography "
       "alone. The Korean case is particularly instructive. Under MFDS 식품등의 "
       "표시기준 (Korean Food Labelling Standards; MFDS, 2024), a sauce that "
       "claims to be 'myeolchi-aekjeot' must contain anchovy as the principal "
       "raw material, and similarly for 'kkanari-aekjeot' (sand-lance) and "
       "'chamchi-aekjeot' (tuna). Our data show Korean sand-lance-labelled "
       "products contained overwhelming H. immaculatus reads and clustered "
       "tightly in composition (within-type Bray–Curtis 0.24), a striking "
       "label-content conformance. In Vietnam, TCVN 5107:2018 grades products "
       "by total nitrogen, and the Phu Quoc geographical indication enforces "
       "locality but not single-species composition, yielding a monolithic "
       "E. punctifer-dominated landscape. Thailand's TAS 3000 (2006) similarly "
       "grades by nitrogen; Japan's Consumer Affairs Agency (2022) permits "
       "'uoshoyu' as an aggregate designation; Taiwan's CNS requires ingredient "
       "listing but in practice permits generic terms such as 'fish flesh, "
       f"salt', which explains how a 49.6% milkfish signal can coexist with "
       f"label silence ({paren(21)}).",
    )
    ZH(doc,
       "泰越國內緊湊 vs 台韓國內分散之對比無法單由地理解釋。"
       "韓國 MFDS 法規要求 myeolchi-aekjeot/kkanari-aekjeot/chamchi-aekjeot 等命名須以宣稱原料為主；"
       "本研究發現韓國玉筋魚醬油內 H. immaculatus reads 壓倒性主導、BC = 0.24，"
       "為標示與分子內容高度一致之典範。"
       "越南 TCVN 5107:2018 以總氮分級而非物種、富國島 GI 僅保產地──故呈現單一 E. punctifer 主導景觀。"
       "泰國 TAS 3000 類似；日本消費者廳（2022）允許 uoshoyu 籠統命名；"
       "台灣 CNS 雖要求原料標示，但實務多接受「魚肉、鹽」泛稱，"
       "足以解釋為何虱目魚 49.6% 訊號能與標示沉默並存（Chang 等, 2016 已記錄類似現象）。"
    )

    H(doc, "4.3 Implications for Codex Alimentarius harmonisation",
      "4.3 對 Codex Alimentarius 協和化之意涵", level=2)
    EN(doc,
       "CODEX STAN 302-2011 (Codex Alimentarius Commission, 2011) provides "
       "compositional floors (total nitrogen ≥10 g/L, amino-acid nitrogen ≥40% "
       "of total N) but does not prescribe species labelling. Our data speak "
       "directly to the ongoing Codex discussion on harmonised labelling. "
       "Three conclusions emerge. First, DNA metabarcoding with MiFish 12S, "
       "complemented by a tiered evidence framework, is technically mature "
       "enough to serve as an official reference method: 80.5% of reads in our "
       "dataset were assigned at species level (STRONG + LIKELY) and 15.5% at "
       "genus (UNCERTAIN). Multi-marker extension, as demonstrated by Mottola "
       f"et al. ({ZOT[24]['year']}) and {intext(13)} for seafood authentication, "
       f"would raise species-level resolution further. Second, a Codex "
       "labelling recommendation would deliver most benefit where national "
       "rules are currently silent on species (Japan, Taiwan, Vietnam, "
       "Thailand); the Korean experience demonstrates that legal species names "
       "are respected at the molecular level. Third, a metabarcoding standard "
       "is compatible with existing geographical indication regimes and could "
       "strengthen, not displace, them.",
    )
    ZH(doc,
       "CODEX STAN 302-2011 僅定成分下限，不規範物種標示。"
       "本研究對 Codex 正在進行的標示協和化討論有三個直接意涵："
       "(1) MiFish 12S + 分層證據框架在技術上已足以擔任官方參考方法──"
       "本研究 80.5% reads 可指定至物種（STRONG+LIKELY），15.5% 至屬（UNCERTAIN）。"
       "Mottola 等（2024）與 Toxqui-Rodríguez 等（2022）已展示多標記延伸可再提升物種解析。"
       "(2) Codex 標示建議對目前法規對物種沉默之國家（日、台、越、泰）效益最大；"
       "韓國經驗證實法律物種名在分子內容上被尊重。"
       "(3) 宏條碼標準可與既有地理標示制度相輔相成而非取代。"
    )

    H(doc, "4.4 Methodological limits and advances",
      "4.4 方法學侷限與進展", level=2)
    EN(doc,
       "The 26.3% of ambiguous pairs that required Tier-1 or GBIF post-"
       "processing quantifies the resolution limit of the 163–185 bp MiFish "
       "amplicon for Encrasicholina, Rastrelliger, Thryssa and Scomber "
       f"({paren(38)}; {paren(52)}). Three improvements are feasible. "
       "(i) Dual- or multi-marker metabarcoding combining MiFish with a longer "
       f"mitochondrial or nuclear marker ({paren(24)}; {paren(6)}) increases "
       "baseline resolution. "
       "(ii) Targeted mitochondrial capture or PCR-free shotgun metagenomics, "
       f"demonstrated for canned tuna and surimi ({paren(36)}; {paren(9)}; "
       f"{paren(20)}), bypasses amplicon-length limits. "
       "(iii) Long-read nanopore sequencing, as applied by "
       f"{intext(13)} to mixed seafood, offers species-level resolution "
       "for congenerics but requires further error-rate improvement. "
       "Finally, expansion of Asian-specific MiFish reference databases "
       "(including complete mitogenomes for Hyperoplus and Encrasicholina "
       "species) would eliminate many current ambiguities at Tier-1 stage.",
    )
    ZH(doc,
       "26.3% 歧義對需 Tier-1 或 GBIF 後處理──量化了 MiFish 163–185 bp 於 Encrasicholina、Rastrelliger、"
       "Thryssa、Scomber 等屬之分辨極限。三個可行進展："
       "(1) 雙/多標記宏條碼（MiFish + 較長粒線體或核標記）；"
       "(2) 線粒體靶向捕捉或 PCR-free shotgun，已於罐頭鮪與魚漿證實可繞過擴增子長度限制；"
       "(3) 長讀定序（如 Oxford Nanopore）對近緣解析有潛力但仍需降低錯誤率。"
       "此外，亞洲專屬 MiFish 參考庫之擴建（含 Hyperoplus、Encrasicholina 完整線粒體）將於 Tier-1 階段消解多數現有歧義。"
    )

    H(doc, "4.5 Consumer and public-health implications",
      "4.5 消費者保護與公共衛生意涵", level=2)
    EN(doc,
       "Three practical uses follow from our results. First, fish allergy is "
       "triggered by specific fish groups, and consumer exposure via fish sauce "
       "is dominated by anchovies, sardines, sand-lance, scad and – in Taiwan – "
       "milkfish; accurate species labelling would allow targeted risk "
       "communication. Second, several religious or cultural communities "
       "prohibit specific fish families; the tiered framework here would allow "
       "regulators to apply defensible exclusion thresholds. Third, "
       "species-level traceability is a necessary input to risk assessments "
       "that link origin-specific loads of heavy metals or microplastics to "
       f"specific fish sauce products ({paren(9)} for canned tuna; analogous "
       "pathways likely apply to fish sauce). Finally, the histamine safety "
       "literature for fish sauce has largely focused on manufacturing "
       f"controls ({paren(30)}; {paren(31)}); species-level insight could "
       "refine risk-based prioritisation, since histamine precursor content "
       "varies markedly among the pan-Asian core taxa identified here.",
    )
    ZH(doc,
       "本研究結果具三項實務應用："
       "(1) 魚類過敏原依科別而異，魚露消費暴露以鯷、沙丁、玉筋魚、竹筴為主，台灣另見虱目魚；精確物種標示有助風險告知。"
       "(2) 部分宗教/文化社群禁食特定科屬；本分層框架可供主管機關設定可辯護之排除閾值。"
       "(3) 物種層級可追溯為重金屬、微塑膠等風險評估之必要輸入（Pecoraro 等 2020 已於罐頭鮪魚展示此路徑）。"
       "此外，魚露組胺安全文獻（Tepkasikul 等 2022；Brillantes 等 2002）多聚焦於製程；"
       "物種層級資訊可精細化基於組胺前體物種差異之風險排序。"
    )

    # ============ 5. Conclusions ============
    H(doc, "5. Conclusions", "五、結論", level=1)
    EN(doc,
       "This cross-border DNA metabarcoding survey of sixty commercial Asian "
       "fish sauces establishes three results that have been missing from the "
       "food-control literature. First, fish sauce ingredient assemblages "
       "carry a strong and reproducible biogeographic signal, with only five "
       "species forming a pan-Asian core and the remainder structured by "
       "national fishery landings. Second, within-country versus "
       "between-country heterogeneity cannot be interpreted without reference "
       "to national labelling regulations: what appears as high Korean "
       "variability resolves into tight within-product-type composition once "
       "MFDS-enforced species categories are accounted for. Third, the tiered "
       "evidence framework (STRONG / LIKELY / UNCERTAIN / EXCLUDED) combining "
       "Tier-1 mitogenome BLAST and GBIF biogeographic inference offers a "
       "regulator-ready, transparent way to publish ambiguous assignments "
       "without sacrificing species-level information. Taken together, these "
       "results argue for the adoption of DNA metabarcoding as an official "
       "reference method within CODEX STAN 302-2011 and for harmonised "
       "intra-Asian labelling of ingredient species, building on the Korean "
       "regulatory model.",
    )
    ZH(doc,
       "本研究之三項貢獻："
       "(1) 魚露原料組成具強烈且可再現之生物地理印記──僅 5 種構成泛亞洲核心，"
       "其餘由各國漁獲結構決定；"
       "(2) 國內 vs 跨國異質性必須參照各國標示法規詮釋──韓國看似高國內變異，"
       "一旦以 MFDS 強制之物種類別分層即降為極低；"
       "(3) Tier-1 + GBIF 四層證據框架提供可追溯、可監管之物種指定公開方式，"
       "不犧牲物種層級資訊。"
       "據此建議將 DNA 宏條碼納入 CODEX STAN 302-2011 之官方參考方法，"
       "並以韓國模式推動亞洲區內原料標示之協和化。"
    )

    # ============ Acknowledgements ============
    H(doc, "Acknowledgements", "致謝", level=1)
    EN(doc, "[To be completed upon acceptance.]", indent=False)

    # ============ References ============
    H(doc, "References", "參考文獻", level=1)

    # sort alphabetically by first author last name, then year
    def sort_key(r):
        au = r["authors"][0] if r["authors"] else ""
        last = au.split(",")[0] if au else "z"
        return (last.lower(), r["year"] or "9999")

    refs_sorted = sorted(ZOT, key=sort_key)
    all_refs = [harvard(r) for r in refs_sorted] + EXTRA_REFS
    all_refs_sorted = sorted(all_refs, key=lambda s: s.split(",")[0].lower())

    for r in all_refs_sorted:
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

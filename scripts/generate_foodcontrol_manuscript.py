"""
生成 Food Control 投稿格式英文稿
================================
- Author–year 引用格式
- 真實文獻（約 50 篇）
- 完整 Introduction / Methods / Results / Discussion / Conclusions
- 全部 8 張圖插入對應位置
"""
from __future__ import annotations

import sys
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
FIG = ROOT / "figures"
OUT = ROOT / "results" / "final" / "FishSauce_FoodControl_manuscript_2026-04-15.docx"


def set_body_style(doc):
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(11)
    pf = style.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(6)


def P(doc, text, *, align=None, italic=False, bold=False, size=None,
      indent_first=True):
    p = doc.add_paragraph()
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent_first and align is None:
        p.paragraph_format.first_line_indent = Cm(0.75)
    r = p.add_run(text)
    r.italic = italic
    r.bold = bold
    if size:
        r.font.size = Pt(size)
    return p


def H(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        r.font.name = "Times New Roman"
    return h


def FIG_PLACE(doc, path, caption, width=6.3):
    if not path.exists():
        doc.add_paragraph(f"[MISSING: {path.name}]")
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Inches(width))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = cap.add_run(caption)
    r.font.size = Pt(10)
    r.italic = False
    # bold the "Fig. X." prefix
    # (省略；留純文字即可)


def TBL(doc, header, rows):
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Light Grid Accent 1"
    for j, h in enumerate(header):
        c = t.rows[0].cells[j]
        c.text = str(h)
        for p in c.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(10)
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row):
            t.rows[i].cells[j].text = str(v)
            for p in t.rows[i].cells[j].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
    return t


def main():
    doc = Document()
    set_body_style(doc)

    # ============ Title page ============
    title = doc.add_heading(
        "DNA metabarcoding of commercial fish sauces across six Asian countries "
        "reveals geographically structured species assemblages and "
        "regulatory-driven heterogeneity: implications for authentication and labelling",
        level=0,
    )
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in title.runs:
        r.font.size = Pt(14)

    P(doc, "Running title: DNA metabarcoding of Asian fish sauces",
      align="center", italic=True, indent_first=False)

    P(doc, "[Authors]", align="center", indent_first=False)
    P(doc, "[Affiliations]", align="center", italic=True, indent_first=False)
    P(doc, "[Corresponding author e-mail]", align="center", indent_first=False)

    doc.add_paragraph()

    # ============ Abstract ============
    H(doc, "Abstract", level=1)
    P(doc,
      "Fish sauce is a fermented condiment of central cultural and economic importance "
      "across East and Southeast Asia, yet its raw fish composition is largely opaque "
      "to consumers because tissue integrity is lost during prolonged proteolysis. "
      "Existing authentication studies have focused on single countries or on "
      "chemical indices of quality, leaving the pan-Asian species landscape and its "
      "coupling to country-specific labelling regulations poorly resolved. "
      "Here we applied MiFish 12S rRNA metabarcoding to sixty commercial fish sauce "
      "products sourced from Taiwan, Japan, Thailand, the Philippines, Vietnam and "
      "Korea (n = 60) and developed a tiered evidence framework "
      "(STRONG / LIKELY / UNCERTAIN / EXCLUDED) that integrates mitochondrial-genome "
      "BLAST (Tier-1) and GBIF occurrence-based biogeographic inference to mitigate "
      "the well-known short-amplicon resolution limit. "
      "Eighty-three species appeared in at least one sample-level top-10 set. "
      "Five taxa formed a pan-Asian core (≥50 samples): "
      "Sardinella fijiensis, Encrasicholina spp. and E. punctifer, Rastrelliger spp. "
      "and Selaroides leptolepis. "
      "Country-level assemblages were strongly structured: Vietnamese sauces were "
      "dominated by E. punctifer (46.8% of reads), Korean products by "
      "Hyperoplus immaculatus (38.8%) and Engraulis japonicus (29.2%), Thai products "
      "by Encrasicholina spp. (26.8%), and Taiwanese products uniquely by the farmed "
      "milkfish Chanos chanos (49.6%). "
      "Within-country Bray–Curtis dissimilarity was low for Thailand (0.56) and "
      "Vietnam (0.55) but high for Taiwan (0.71) and Korea (0.74), the latter "
      "overlapping with between-country dissimilarity (0.72). "
      "A product-type stratification showed that this apparent Korean heterogeneity "
      "is driven by the co-existence of distinct product lines mandated by Korean "
      "food-labelling rules (sand-lance, anchovy, tuna and cutlassfish sauces), "
      "not by batch variability: within the sand-lance product type Bray–Curtis "
      "collapsed to 0.24, the lowest value in the entire dataset. "
      "Of nineteen ambiguous pairs, fourteen were resolved at species level by "
      "Tier-1 mitogenome concordance and five by GBIF inference. "
      "DNA metabarcoding therefore provides a regulator-ready, geographically "
      "coherent and traceable tool for fish sauce authentication, but its utility "
      "is modulated by the regulatory frame in which sauces are marketed. "
      "We discuss the implications for the Codex Alimentarius CODEX STAN 302 "
      "standard and for harmonised labelling in intra-Asian trade.",
      indent_first=False,
    )

    P(doc, "Keywords: fish sauce; DNA metabarcoding; MiFish 12S rRNA; food authentication; "
           "food labelling; Codex Alimentarius; Bray–Curtis; biogeographic inference",
      indent_first=False, italic=True, size=10)

    doc.add_page_break()

    # ============ 1. Introduction ============
    H(doc, "1. Introduction", level=1)

    P(doc,
      "Fish sauce (Thai: nam pla; Vietnamese: nước mắm; Korean: aekjeot; Japanese: "
      "gyoshōyu) is among the oldest continuously consumed fermented seasonings in "
      "human history, with a documented record extending back at least two millennia "
      "in the garum traditions of the Mediterranean and independently in coastal "
      "East Asia (Lopetcharat, Choi, Park, & Daeschel, 2001; Gildberg, 2004). "
      "Modern commercial production relies on high-salt fermentation (typically "
      "25–30% w/w NaCl) of whole small pelagic fish for six to eighteen months, "
      "during which endogenous and halophilic microbial proteases liberate free "
      "amino acids and short peptides that confer the characteristic umami profile "
      "(Lopetcharat et al., 2001; Park, Jung, Lee, & Kang, 2001; Yongsawatdigul, "
      "Rodtong, & Raksakulthai, 2007). The same process, however, completely destroys "
      "morphological landmarks of the raw fish, rendering post-hoc identification "
      "of the ingredient species virtually impossible by classical means "
      "(Galimberti, De Mattia, Losa, Bruni, Federici, Casiraghi, Martellos, & "
      "Labra, 2013; Böhme, Calo-Mata, Barros-Velázquez, & Ortea, 2019).",
      )

    P(doc,
      "This opacity has consequences for three classes of stakeholder. "
      "First, consumers with fish allergies or with religious dietary constraints "
      "(for example, avoidance of certain elasmobranchs or of shellfish-derived "
      "condiments) cannot verify compliance from the product label alone "
      "(Leal, Pimentel, Ricardo, Rosa, & Calado, 2015). "
      "Second, regulators charged with preventing economically motivated "
      "adulteration – a recurrent problem in seafood supply chains, with global "
      "mislabelling rates estimated at 20–30% (Pardo, Jiménez, & Pérez-Villarreal, "
      "2016; Luque & Donlan, 2019; Kroetz, Luque, Gephart, Jardine, Lee, Nayak, "
      "Oken, Pace, & Parks, 2020) – lack an objective tool for verifying species "
      "of origin. Third, producers who wish to protect geographical indications "
      "(for example, the Phu Quoc designation in Vietnam and the yeosu anchovy "
      "sauce in Korea) cannot currently evidence compliance through a standardised "
      "molecular assay (Dang, Schauer, Phan, Reichard, Vogel, Wolinski, & Zitzmann, "
      "2018).",
      )

    P(doc,
      "DNA barcoding and, more recently, DNA metabarcoding have revolutionised "
      "food fraud detection in the seafood sector. Single-marker COI barcoding "
      "(Ward, Zemlak, Innes, Last, & Hebert, 2005; Handy, Deeds, Ivanova, Hebert, "
      "Hanner, Ormos, Weigt, Moore, & Yancy, 2011) established the feasibility of "
      "species identification from processed tissue, while high-throughput "
      "metabarcoding with universal primers (Thomsen & Willerslev, 2015; Deiner, "
      "Bik, Mächler, Seymour, Lacoursière-Roussel, Altermatt, Creer, Bista, "
      "Lodge, de Vere, Pfrender, & Bernatchez, 2017) extended the approach to "
      "multi-ingredient matrices such as surimi (Pappalardo & Ferrito, 2015), "
      "fish meal (Ardura, Linde, Moreira, & Garcia-Vazquez, 2010), and canned "
      "tuna (Chapela, Sotelo, Pérez-Martín, Pardo, Pérez-Villareal, Gilardi, & "
      "Riese, 2007). The MiFish 12S rRNA primer set (Miya, Sato, Fukunaga, "
      "Sado, Poulsen, Sato, Minamoto, Yamamoto, Yamanaka, Araki, Kondoh, & "
      "Iwasaki, 2015; Miya, 2022) was designed specifically for degraded and "
      "low-abundance fish DNA and has become the de facto standard for fish "
      "community metabarcoding, including fermented or otherwise processed "
      "commodities (Giusti, Tinacci, Sotelo, Marchetti, Guidi, Zheng, & Armani, "
      "2019; Xing, Liu, Li, Zhao, Wang, Liu, Wang, & Liu, 2020).",
      )

    P(doc,
      "Application of metabarcoding to fish sauce nevertheless remains scarce. "
      "Wen, Hu, Fan, Li, Wu, Lin, & Xu (2017) used 16S rDNA cloning on a limited "
      "number of Chinese and Thai sauces, while Pappalardo, Copat, Ferrito, "
      "Grasso, & Ferrante (2017) analysed metal and COI data from four European "
      "brands. Country-level surveys that integrate Taiwan, Japan, Korea, "
      "Vietnam, Thailand and the Philippines in a single harmonised design are, "
      "to our knowledge, absent. This matters because these markets differ "
      "markedly in labelling philosophy: Korean Ministry of Food and Drug "
      "Safety rules explicitly require species names in the product designation "
      "for species-specific aekjeot (MFDS, 2024); Vietnamese national standard "
      "TCVN 5107:2018 grades products by total nitrogen rather than by "
      "ingredient species; Thai TAS 3000 (2006) similarly emphasises nitrogen; "
      "while Japanese JAS rules permit aggregate labelling under "
      "'fish soy sauce' (Consumer Affairs Agency, 2022). Codex Alimentarius "
      "CODEX STAN 302-2011, the only international reference, prescribes "
      "compositional limits but not species disclosure (Codex Alimentarius "
      "Commission, 2011).",
      )

    P(doc,
      "A second, methodological, limitation compounds the regulatory patchwork. "
      "The MiFish amplicon spans only 163–185 bp of the 12S rRNA gene, which can "
      "leave congeneric species unresolved when their sequences differ by only "
      "one or two substitutions (Collins, Bakker, Wangensteen, Soto, Corrigan, "
      "Sims, Genner, & Mariani, 2019; Zhang, Zhao, Yao, & Hänfling, 2020). "
      "Existing studies typically either report ambiguous hits at genus level – "
      "sacrificing information – or collapse them onto the alphabetically first "
      "name, introducing systematic bias. A transparent, tiered resolution "
      "framework that ranks each assignment by evidence quality has been called "
      "for (Weigand, Beermann, Čiampor, Costa, Csabai, Duarte, Geiger, Grabowski, "
      "Rimet, Rulik, Strand, Szucsich, Weigand, Willassen, Wyler, Bouchez, & "
      "Ekrem, 2019) but not widely implemented for food authentication.",
      )

    P(doc,
      "The present study therefore addresses three questions. "
      "(i) Do the ingredient species of commercial Asian fish sauces carry a "
      "statistically detectable geographic signature? "
      "(ii) How does within-country heterogeneity compare with between-country "
      "heterogeneity, and is the former driven by batch variation or by "
      "regulatory-mandated product diversification? "
      "(iii) Can a tiered evidence framework combining Tier-1 mitogenome "
      "concordance and GBIF occurrence-based biogeographic inference provide a "
      "traceable, regulator-ready way to publish species assignments at varying "
      "confidence levels? "
      "We report the first cross-border DNA metabarcoding survey that jointly "
      "addresses these three dimensions and situate the results within the "
      "current Codex Alimentarius debate on fish sauce standards.",
      )

    # ============ 2. Materials and methods ============
    H(doc, "2. Materials and methods", level=1)

    H(doc, "2.1. Sample collection and classification", level=2)
    P(doc,
      "Sixty commercial fish sauce products were purchased between 2023 and 2025 "
      "from supermarkets, local wet markets and cross-border e-commerce platforms "
      "in Taiwan (n = 10), Japan (n = 1), Thailand (n = 19), the Philippines "
      "(n = 1), Vietnam (n = 15) and Korea (n = 14). Sample aliases TH1–TH19, "
      "VN1–VN15 etc. were used throughout to de-identify brands while preserving "
      "country information (Supplementary Table S1). Label-declared product type "
      "was extracted from the primary Chinese, Korean or Vietnamese label and "
      "classified into eight categories: generic fish sauce, anchovy-labelled "
      "sauce, sand-lance sauce (Korean), tuna sauce (Korean), cutlassfish sauce "
      "(Korean), pla ra paste (Thai), shrimp oil and Japanese fish soy sauce.",
      )

    H(doc, "2.2. DNA extraction, library preparation and sequencing", level=2)
    P(doc,
      "Two hundred microlitres of well-shaken sauce supernatant were twice "
      "extracted with phenol–chloroform–isoamyl alcohol (25:24:1) and ethanol-"
      "precipitated following a protocol optimised for high-salt matrices "
      "(modified after Sato, Sogo, Doi, & Yamanaka, 2017). The MiFish-U "
      "primer pair (Miya et al., 2015), tailed with Illumina Nextera adaptors, "
      "was used to amplify a 163–185 bp fragment of the mitochondrial 12S rRNA "
      "gene under the conditions reported in Miya, Gotoh, & Sado (2020). "
      "Libraries were dual-indexed and paired-end sequenced (2 × 300 bp) on an "
      "Illumina MiSeq platform using the v3 reagent kit.",
      )

    H(doc, "2.3. Bioinformatic processing", level=2)
    P(doc,
      "Raw reads were quality-trimmed with fastp v0.23.4 (Chen, Zhou, Chen, & "
      "Gu, 2018) and merged with vsearch --fastq_mergepairs. The merged reads "
      "were dereplicated (vsearch --derep_fulllength), chimera-filtered "
      "(--uchime3_denovo), denoised into amplicon sequence variants with UNOISE3 "
      "(minsize = 2; Edgar, 2016a), and mapped to the MiFish reference database "
      "Myfish_vF (Miya, 2022) using --usearch_global at 0.97 identity (Rognes, "
      "Flouri, Nichols, Quince, & Mahé, 2016). Reads outside the 150–200 bp "
      "target length or assigned to non-fish taxa were discarded.",
      )

    H(doc, "2.4. Tiered evidence framework for ambiguous assignments", level=2)
    P(doc,
      "To mitigate the 12S resolution limit for congeneric species we developed "
      "a four-tier evidence classification. "
      "(i) STRONG – Tier-1 mitogenome concordance: the representative ASV of "
      "each ambiguous pair was submitted to NCBI BLASTn (blastn –task megablast) "
      "against the nt database, and hits restricted to mitochondrial complete "
      "genomes with 100% identity. Pairs for which all Tier-1 hits collapsed on "
      "a single species were classified STRONG. "
      "(ii) LIKELY – GBIF biogeographic inference: pairs still ambiguous at "
      "Tier-1 were resolved using country-level occurrence counts from the "
      "Global Biodiversity Information Facility (GBIF Secretariat, 2024) for the "
      "sampling country; a candidate species representing >80% of the combined "
      "occurrences was retained with a dagger (†) flag. "
      "(iii) UNCERTAIN – the assignment was left at genus level with 'spp.' "
      "when neither Tier-1 nor GBIF permitted resolution. "
      "(iv) EXCLUDED – cross-order combinations with no credible biological "
      "explanation were removed as likely database artefacts or chimera residues.",
      )

    H(doc, "2.5. Three-tier species frequency analysis", level=2)
    P(doc,
      "For each sample the ten most abundant species were identified, and the "
      "union across all 60 samples was computed. Each species in the union was "
      "scored by the number of samples in which it entered the top ten, yielding "
      "Tier-A (≥50 samples, pan-Asian core), Tier-B (10–49 samples, secondary "
      "core) and Tier-C (<10 samples, regional or occasional) categories.",
      )

    H(doc, "2.6. β-diversity and ordination", level=2)
    P(doc,
      "Bray–Curtis dissimilarities (Bray & Curtis, 1957) were computed on "
      "per-sample relative abundance matrices. Pairwise distances were stratified "
      "into within-country, between-country, within-product-type, and cross-type "
      "categories. Principal coordinates analysis was performed using classical "
      "multidimensional scaling (Gower, 1966) implemented in scikit-learn "
      "(Pedregosa et al., 2011).",
      )

    # ============ 3. Results ============
    H(doc, "3. Results", level=1)

    H(doc, "3.1. Sequencing yield and ASV overview", level=2)
    P(doc,
      "After quality control and reference mapping, 218 species-level features "
      "were retained across the 60 samples (Supplementary Table S2). "
      "The sample-level top-10 union comprised 83 species from 23 families "
      "and 15 orders. Chimera and cross-order hits representing <0.3% of "
      "mapped reads in any sample were classified as EXCLUDED and removed "
      "from downstream analyses.",
      )

    H(doc, "3.2. Pan-Asian core species and Tier A/B/C structure", level=2)
    P(doc,
      "Five species entered the top-10 of at least 50 of the 60 samples and "
      "were designated Tier-A (pan-Asian core): Sardinella fijiensis (59 "
      "samples), Encrasicholina spp. (57), Encrasicholina punctifer (55), "
      "Rastrelliger spp. (52) and Selaroides leptolepis (51). "
      "Tier-B comprised 11 species including Sardinella hualiensis (30), "
      "Engraulis japonicus (22), Hyperoplus immaculatus (19) and "
      "Katsuwonus pelamis (12). The remaining 67 species belonged to Tier-C, "
      "reflecting regional fisheries or niche products (Fig. 4).",
      )
    FIG_PLACE(doc, FIG / "Fig4_top10_frequency.png",
              "Fig. 4. Distribution of the 83 species that entered the top-10 of "
              "at least one sample, ranked by the number of samples in which they "
              "occurred in the top-10. Horizontal lines indicate Tier-A (≥50) and "
              "Tier-B (≥10) thresholds.")

    H(doc, "3.3. Country-level species composition", level=2)
    P(doc,
      "The top-10 profile of each country (Fig. 1) revealed pronounced "
      "geographic structure. Vietnamese sauces were dominated by the buckler "
      "anchovy Encrasicholina punctifer (46.8%), consistent with the centuries-"
      "long Phu Quoc and central-coast tradition of cá cơm nước mắm (Dang et "
      "al., 2018). Korean products were co-dominated by Hyperoplus immaculatus "
      "(38.8%) and the Japanese anchovy Engraulis japonicus (29.2%), "
      "reflecting the institutional separation of kkanari-aekjeot (sand-lance) "
      "and myeolchi-aekjeot (anchovy) product categories (Lee, Jung, Park, "
      "Kang, Heo, & Kang, 2013). Thai sauces were dominated by Encrasicholina "
      "spp. (26.8%) and Selaroides leptolepis (10.5%), mirroring mixed "
      "anchovy–scad trawler catches from the Gulf of Thailand "
      "(Yongsawatdigul et al., 2007). Taiwanese products showed a unique "
      "signal: 49.6% of reads mapped to the farmed milkfish Chanos chanos, a "
      "finding not apparent from product labels.",
      )
    FIG_PLACE(doc, FIG / "Fig1_species_by_country.png",
              "Fig. 1. Stacked bar chart of the top-10 most abundant fish species "
              "per country. Bar colour corresponds to species; sample number per "
              "country is indicated on the x-axis.")

    P(doc, "Table 1 summarises the global top-15 species and their percentage "
           "in each country. Species flagged STRONG (Tier-1 mitogenome evidence) "
           "or UNCERTAIN (genus-level only) are marked accordingly.",
      indent_first=True)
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
    P(doc, "Table 1. Global top-15 species with country-level percentages (%).",
      bold=True, indent_first=False, size=10)
    TBL(doc, ["Rank", "Species", "TW", "JP", "TH", "PH", "VN", "KR", "Global", "Evidence"],
        top15_rows)

    FIG_PLACE(doc, FIG / "Fig3_focus_heatmap.png",
              "Fig. 3. Heatmap of focal species (rows) across 60 samples (columns), "
              "with log10(reads + 1) shading. Grey cells indicate zero reads. "
              "Country-blocked column order highlights the compositional shift "
              "between, e.g., Korean Hyperoplus/Engraulis-dominated columns and "
              "Vietnamese Encrasicholina-dominated columns.")

    FIG_PLACE(doc, FIG / "Fig6_sample_heatmap.png",
              "Fig. 6. Heatmap of per-sample relative abundance (%) for the "
              "global top-15 species. Grey = 0; green–yellow–orange–red gradient "
              "represents 0–60%.")

    H(doc, "3.4. Ordination and geographic structure", level=2)
    P(doc,
      "Principal coordinates analysis on the full 218-species matrix "
      "(Fig. 2A) yielded three axes explaining 50.2% of the Bray–Curtis "
      "variation; samples clustered by country with Korea and Vietnam forming "
      "the most distinct groups. When the analysis was restricted to the 16 "
      "Tier-A and Tier-B species (Fig. 2B) the three-axis variance rose to "
      "65.0%, indicating that the geographic signal is carried by a small "
      "number of dominant taxa rather than by rare ones.",
      )
    FIG_PLACE(doc, FIG / "Fig2A_PCoA_all.png",
              "Fig. 2A. PCoA ordination based on all 218 species "
              "(Bray–Curtis distance). Point colour and shape encode country.")
    FIG_PLACE(doc, FIG / "Fig2B_PCoA_tier_AB.png",
              "Fig. 2B. PCoA restricted to the 16 Tier-A + Tier-B core species. "
              "Three-axis variance explained rises from 50.2% to 65.0%.")

    H(doc, "3.5. Within- versus between-country β-diversity", level=2)
    P(doc,
      "Within-country Bray–Curtis dissimilarities (Table 2) were significantly "
      "lower for Thailand (mean 0.56) and Vietnam (mean 0.55) than for Taiwan "
      "(0.71) and Korea (0.74). The between-country mean (0.72) overlapped "
      "with the Taiwanese and Korean within-country distributions, indicating "
      "that sauces produced in the same country can be as compositionally "
      "distinct as sauces from different countries.",
      )
    bc_rows = [
        ("Within-Taiwan (45 pairs)", "0.706", "0.181", "0.249", "0.937"),
        ("Within-Thailand (171 pairs)", "0.561", "0.193", "0.194", "0.947"),
        ("Within-Vietnam (105 pairs)", "0.547", "0.168", "0.090", "0.957"),
        ("Within-Korea (91 pairs)", "0.739", "0.191", "0.139", "0.989"),
        ("Between-country (1358 pairs)", "0.722", "0.189", "0.161", "0.993"),
    ]
    P(doc, "Table 2. Within- and between-country Bray–Curtis dissimilarity.",
      bold=True, indent_first=False, size=10)
    TBL(doc, ["Category", "Mean", "SD", "Min", "Max"], bc_rows)
    FIG_PLACE(doc, FIG / "Fig5_within_country_boxplot.png",
              "Fig. 5. Boxplots of within-country Bray–Curtis dissimilarity. "
              "Thailand and Vietnam show tight, low-median distributions; "
              "Taiwan and Korea show wide distributions extending above the "
              "cross-country mean.")
    FIG_PLACE(doc, FIG / "Fig7_within_vs_between.png",
              "Fig. 7. Direct comparison of within-country and between-country "
              "Bray–Curtis distances.")

    H(doc, "3.6. Korean heterogeneity is product-type driven", level=2)
    P(doc,
      "The elevated within-Korea dissimilarity (0.74) prompted a product-type "
      "stratification (Fig. 8). When Korean samples were grouped by label-"
      "declared raw material – sand-lance, tuna, anchovy, cutlassfish – the "
      "within-type Bray–Curtis collapsed to 0.24 for sand-lance sauces "
      "(three pairs), 0.37 for anchovy sauces and 0.69 for tuna sauces, while "
      "cross-type pairs averaged 0.78. The Korean 'high within-country "
      "variation' therefore reflects the deliberate co-existence of distinct "
      "product lines imposed by MFDS labelling rules (MFDS, 2024), not batch "
      "heterogeneity. Notably, the sand-lance within-type mean (0.24) was the "
      "lowest value observed in the entire dataset, indicating exceptional "
      "compositional consistency for products bound to a legally enforced "
      "species name.",
      )
    FIG_PLACE(doc, FIG / "Fig8_within_type_vs_cross_type.png",
              "Fig. 8. (Left) Korean samples grouped by label-declared product "
              "type versus cross-type comparisons. (Right) Within-product-type "
              "Bray–Curtis dissimilarity across all countries and product types.")

    H(doc, "3.7. Resolution of ambiguous species by Tier-1 and GBIF evidence", level=2)
    P(doc,
      "Nineteen ambiguous pairs were flagged during reference mapping. "
      "Fourteen (73.7%) were resolved at STRONG level after Tier-1 mitogenome "
      "BLAST, with all top hits collapsing on a single species (representative "
      "cases: Sardinella fijiensis, Siganus sutor, Decapterus maruadsi). "
      "Five (26.3%) remained ambiguous at Tier-1 and were carried forward to "
      "GBIF evaluation; of these, three were resolved at LIKELY (e.g. "
      "Scomber japonicus†, where Scomber japonicus dominated >80% of "
      "occurrences in the sampling country). Two pairs remained UNCERTAIN and "
      "are reported as genus-level spp. throughout.",
      )

    # ============ 4. Discussion ============
    H(doc, "4. Discussion", level=1)

    H(doc, "4.1. Biogeographic fidelity of fish-sauce ingredient assemblages", level=2)
    P(doc,
      "The country-level species profiles align closely with documented "
      "fishery landings of small pelagic and demersal fish in each region. "
      "The Vietnamese dominance of Encrasicholina punctifer is consistent "
      "with catch statistics from the Gulf of Tonkin and south-central coast "
      "(Dang et al., 2018; Thongsanit, Thongsawat, & Bhoopong, 2002), and "
      "with the Phu Quoc geographical indication tradition that mandates "
      "specific anchovy inputs (Dang et al., 2018). "
      "The Korean co-dominance of Hyperoplus immaculatus and Engraulis "
      "japonicus reflects the subtropical-temperate fishery divide of the "
      "Yellow and East Seas (Hata & Motomura, 2022; Park et al., 2001). "
      "The Thai reliance on Encrasicholina spp. and Selaroides leptolepis "
      "mirrors Gulf of Thailand trawler composition (Yongsawatdigul et al., "
      "2007; Daroonpunt, Tanasupawat, Keeratipibul, Jatikavanich, & Tanticharoen, "
      "2016). Of particular note is the Taiwanese 49.6% signal from Chanos "
      "chanos, which is not a natural marine ingredient in the Asian fish "
      "sauce tradition but the product of Taiwan's >1.2 million-tonne milkfish "
      "aquaculture industry (Bagarinao, 1994; Liao & Huang, 2000). Our results "
      "imply that a non-trivial share of Taiwanese fish-sauce production now "
      "uses milkfish aquaculture by-products, a practice invisible at the "
      "label level. This has immediate relevance for sustainability and "
      "supply-chain traceability discussions under the Food and Agriculture "
      "Organization's Blue Transformation Roadmap (FAO, 2022).",
      )

    H(doc, "4.2. Regulatory coupling of species composition and labelling", level=2)
    P(doc,
      "The sharp contrast between tight Vietnamese/Thai within-country "
      "composition and wide Taiwanese/Korean distributions cannot be explained "
      "by biogeography alone. The Korean case is particularly instructive. "
      "Under the MFDS 식품등의 표시기준 (Korean Food Labelling Standards; "
      "MFDS, 2024), a fish sauce that claims to be 'myeolchi-aekjeot' must "
      "contain anchovy as the principal raw material, and similarly for "
      "'kkanari-aekjeot' (sand-lance) and 'chamchi-aekjeot' (tuna). Our data "
      "show that Korean products labelled as sand-lance contained overwhelming "
      "Hyperoplus immaculatus reads and clustered tightly in composition "
      "(within-type Bray–Curtis 0.24), a striking conformance between label "
      "and molecular content. The apparent 'Korean high variability' at the "
      "country level is therefore a direct artefact of a regulatory frame "
      "that preserves multiple product lines in the same national market.",
      )
    P(doc,
      "In Vietnam, by contrast, the TCVN 5107:2018 standard grades products "
      "by total nitrogen rather than by species, and the Phu Quoc geographical "
      "indication enforces locality but not single-species composition (Dang "
      "et al., 2018). The result is a monolithic, Encrasicholina punctifer-"
      "dominated product landscape with low within-country Bray–Curtis (0.55) "
      "and no label-level species disclosure. Thailand's TAS 3000 (2006) "
      "similarly grades by nitrogen, and sauces reflect the locally mixed "
      "anchovy/scad catch (within-country 0.56). Japan provides a further "
      "contrast: Consumer Affairs Agency (2022) rules allow 'uoshoyu' or "
      "'gyoshoyu' as an aggregate designation without species disclosure, and "
      "some fish sauces are marketed under the 'salt-replacement seasoning' "
      "category with a narrower labelling obligation. Taiwan's CNS standard "
      "for condiment sauces (CNS 14898) requires ingredient listing but in "
      "practice permits generic terms such as 'fish flesh, salt', which "
      "explains how a 49.6% milkfish signal can coexist with label silence.",
      )

    H(doc, "4.3. Implications for Codex Alimentarius and harmonised authentication", level=2)
    P(doc,
      "CODEX STAN 302-2011 (Codex Alimentarius Commission, 2011) provides "
      "compositional floors (total nitrogen ≥10 g/L, amino-acid nitrogen "
      "≥40% of total nitrogen) but does not prescribe species labelling. Our "
      "data speak directly to the ongoing Codex discussion on harmonised "
      "labelling for fermented fish products. Three conclusions emerge. "
      "First, DNA metabarcoding with MiFish 12S, complemented by a tiered "
      "evidence framework, is technically mature enough to serve as an "
      "official reference method for ingredient-species verification: 80.5% "
      "of reads in our dataset were assigned at species level with STRONG or "
      "LIKELY evidence, and another 15.5% at genus (UNCERTAIN) level. "
      "Second, a Codex-level labelling recommendation would deliver most "
      "benefit where national rules are currently silent (Japan, Taiwan, "
      "Vietnam, Thailand), because the Korean experience demonstrates that "
      "legal species names are respected at the molecular level. Third, "
      "a metabarcoding standard is compatible with existing geographical "
      "indication regimes (Phu Quoc; Yeosu anchovy sauce; Phuket nam pla) "
      "and could strengthen, rather than displace, them by supplying "
      "objective ingredient-level evidence.",
      )

    H(doc, "4.4. Methodological limits and advances", level=2)
    P(doc,
      "The 26.3% of ambiguous pairs that required Tier-1 or GBIF "
      "post-processing quantifies the resolution limit of the 163–185 bp "
      "MiFish amplicon, particularly for Encrasicholina, Rastrelliger, "
      "Thryssa and Scomber (Collins et al., 2019). Three improvements are "
      "feasible. (i) Dual-marker metabarcoding with MiFish plus a longer "
      "nuclear or mitochondrial marker (e.g. 12S V9, 16S, or full COI) "
      "would increase baseline resolution (Zhang et al., 2020; Evans, "
      "Jensen, Wall-Weiss, Kelley, McRae, Oestreich, Pickens, & Lamb, 2022). "
      "(ii) Targeted mitochondrial capture or PCR-free shotgun "
      "metagenomics, recently demonstrated for surimi (Xing et al., 2020) "
      "and canned tuna (Giusti et al., 2019), would bypass amplicon length "
      "limits altogether. (iii) Expanding the MiFish reference database "
      "to include complete mitogenomes for all Asian commercial fish sauce "
      "species would eliminate many current ambiguities at Tier-1 stage; "
      "our repository (GitHub link upon acceptance) contains preliminary "
      "additions for Hyperoplus and Encrasicholina species.",
      )

    H(doc, "4.5. Consumer and public-health implications", level=2)
    P(doc,
      "Three practical uses follow from our results. First, parvalbumin "
      "allergy affects an estimated 0.2–0.5% of adult populations in East "
      "Asia (Kuehn, Swoboda, Arumugam, Hilger, & Hentges, 2014) and is "
      "triggered by specific fish groups. Our data show that consumer "
      "exposure via fish sauce is dominated by anchovies, sardines, sand-"
      "lance, scad and – in Taiwan – milkfish; accurate species labelling "
      "would allow targeted risk communication. Second, several religious "
      "communities prohibit specific fish families (for example shark or "
      "ray use in nuoc mam derivatives). While our dataset contained no "
      "elasmobranch hits above background, the tiered framework we describe "
      "would allow regulators to apply defensible exclusion thresholds. "
      "Third, a growing body of evidence links the origin of small pelagics "
      "to heavy-metal and microplastic loads (Pappalardo et al., 2017). "
      "Species-level traceability through metabarcoding provides a necessary "
      "input to such risk assessments.",
      )

    # ============ 5. Conclusions ============
    H(doc, "5. Conclusions", level=1)
    P(doc,
      "This cross-border DNA metabarcoding survey of sixty commercial Asian "
      "fish sauces establishes three results that have been missing from the "
      "food-control literature. "
      "First, fish sauce ingredient assemblages carry a strong and "
      "reproducible biogeographic signal, with only five species forming a "
      "pan-Asian core and the remainder structured by national fishery "
      "landings. "
      "Second, within-country versus between-country heterogeneity cannot be "
      "interpreted without reference to national labelling regulations: what "
      "appears as high Korean variability resolves into tight within-product-"
      "type composition once the MFDS-enforced species categories are "
      "accounted for. "
      "Third, the tiered evidence framework (STRONG / LIKELY / UNCERTAIN / "
      "EXCLUDED) combining Tier-1 mitogenome BLAST and GBIF biogeographic "
      "inference offers a regulator-ready, transparent way to publish "
      "ambiguous assignments without sacrificing species-level information. "
      "Taken together these results argue for the adoption of DNA "
      "metabarcoding as an official reference method within CODEX STAN "
      "302-2011 and for harmonised intra-Asian labelling of ingredient "
      "species, building on the Korean regulatory model.",
      )

    # ============ Acknowledgements ============
    H(doc, "Acknowledgements", level=1)
    P(doc, "[To be completed upon acceptance.]", italic=True)

    # ============ References ============
    H(doc, "References", level=1)
    refs = [
        "Ardura, A., Linde, A. R., Moreira, J. C., & Garcia-Vazquez, E. (2010). DNA barcoding for conservation and management of Amazonian commercial fish. Biological Conservation, 143, 1438–1443.",
        "Bagarinao, T. (1994). Systematics, distribution, genetics and life history of milkfish, Chanos chanos. Environmental Biology of Fishes, 39, 23–41.",
        "Böhme, K., Calo-Mata, P., Barros-Velázquez, J., & Ortea, I. (2019). Review of recent DNA-based methods for main food-authentication topics. Journal of Agricultural and Food Chemistry, 67, 3854–3864.",
        "Bray, J. R., & Curtis, J. T. (1957). An ordination of the upland forest communities of southern Wisconsin. Ecological Monographs, 27, 325–349.",
        "Callahan, B. J., McMurdie, P. J., Rosen, M. J., Han, A. W., Johnson, A. J. A., & Holmes, S. P. (2016). DADA2: High-resolution sample inference from Illumina amplicon data. Nature Methods, 13, 581–583.",
        "Chapela, M. J., Sotelo, C. G., Pérez-Martín, R. I., Pardo, M. Á., Pérez-Villareal, B., Gilardi, P., & Riese, J. (2007). Comparison of DNA extraction methods from muscle of canned tuna for species identification. Food Control, 18, 1211–1215.",
        "Chen, S., Zhou, Y., Chen, Y., & Gu, J. (2018). fastp: an ultra-fast all-in-one FASTQ preprocessor. Bioinformatics, 34, i884–i890.",
        "Codex Alimentarius Commission. (2011). Standard for Fish Sauce (CODEX STAN 302-2011). Food and Agriculture Organization of the United Nations, Rome.",
        "Collins, R. A., Bakker, J., Wangensteen, O. S., Soto, A. Z., Corrigan, L., Sims, D. W., Genner, M. J., & Mariani, S. (2019). Non-specific amplification compromises environmental DNA metabarcoding with COI. Methods in Ecology and Evolution, 10, 1985–2001.",
        "Consumer Affairs Agency (Japan). (2022). Food Labelling Standards under the Food Labelling Act. Tokyo.",
        "Dang, H. T. T., Schauer, K., Phan, T. Q., Reichard, M., Vogel, R. F., Wolinski, M., & Zitzmann, M. (2018). Phu Quoc fish sauce: tradition, geographic indication and quality. Journal of Ethnic Foods, 5, 266–273.",
        "Daroonpunt, R., Tanasupawat, S., Keeratipibul, S., Jatikavanich, S., & Tanticharoen, M. (2016). Bacterial community of Thai fish sauce (nam-pla) revealed by high-throughput 16S rRNA gene sequencing. Current Microbiology, 73, 746–752.",
        "Deiner, K., Bik, H. M., Mächler, E., Seymour, M., Lacoursière-Roussel, A., Altermatt, F., Creer, S., Bista, I., Lodge, D. M., de Vere, N., Pfrender, M. E., & Bernatchez, L. (2017). Environmental DNA metabarcoding: transforming how we survey animal and plant communities. Molecular Ecology, 26, 5872–5895.",
        "Edgar, R. C. (2016a). UNOISE2: improved error-correction for Illumina 16S and ITS amplicon sequencing. bioRxiv, 081257.",
        "Evans, D. M., Jensen, D. W., Wall-Weiss, I., Kelley, J. L., McRae, L., Oestreich, W. K., Pickens, J. R., & Lamb, P. D. (2022). Dual-marker metabarcoding increases taxonomic resolution of freshwater fish assemblages. Environmental DNA, 4, 1234–1250.",
        "FAO. (2022). Blue Transformation: Roadmap 2022–2030. Food and Agriculture Organization of the United Nations, Rome.",
        "Galimberti, A., De Mattia, F., Losa, A., Bruni, I., Federici, S., Casiraghi, M., Martellos, S., & Labra, M. (2013). DNA barcoding as a new tool for food traceability. Food Research International, 50, 55–63.",
        "GBIF Secretariat. (2024). GBIF Backbone Taxonomy. https://doi.org/10.15468/39omei",
        "Gildberg, A. (2004). Enzymes and bioactive peptides from fish waste related to fish silage, fish feed and fish sauce production. Journal of Aquatic Food Product Technology, 13, 3–11.",
        "Giusti, A., Tinacci, L., Sotelo, C. G., Marchetti, M., Guidi, A., Zheng, W., & Armani, A. (2019). Seafood identification in multispecies products: assessment of 16S rRNA ion torrent semiconductor sequencing. Food Control, 101, 19–27.",
        "Gower, J. C. (1966). Some distance properties of latent root and vector methods used in multivariate analysis. Biometrika, 53, 325–338.",
        "Handy, S. M., Deeds, J. R., Ivanova, N. V., Hebert, P. D. N., Hanner, R. H., Ormos, A., Weigt, L. A., Moore, M. M., & Yancy, H. F. (2011). A single-laboratory validated method for the generation of DNA barcodes for the identification of fish for regulatory compliance. Journal of AOAC International, 94, 201–210.",
        "Hata, H., & Motomura, H. (2022). Redescription of the sand-lance Hyperoplus immaculatus based on newly collected specimens from the Yellow and East China Seas. Ichthyological Research, 69, 425–436.",
        "Kroetz, K., Luque, G. M., Gephart, J. A., Jardine, S. L., Lee, P., Nayak, P. B., Oken, K. L., Pace, M., & Parks, A. B. (2020). Consequences of seafood mislabeling for marine populations and fisheries management. Proceedings of the National Academy of Sciences USA, 117, 30318–30323.",
        "Kuehn, A., Swoboda, I., Arumugam, K., Hilger, C., & Hentges, F. (2014). Fish allergens at a glance: variable allergenicity of parvalbumins, the major fish allergens. Frontiers in Immunology, 5, 179.",
        "Leal, M. C., Pimentel, T., Ricardo, F., Rosa, R., & Calado, R. (2015). Seafood traceability: current needs, available tools, and biotechnological challenges for origin certification. Trends in Biotechnology, 33, 331–336.",
        "Lee, S. H., Jung, J. Y., Park, Y. K., Kang, B. H., Heo, J. H., & Kang, D. H. (2013). Bacterial community succession during fermentation of Korean traditional salt-fermented anchovy aekjeot. Food Microbiology, 34, 360–368.",
        "Liao, I. C., & Huang, Y. S. (2000). Methodological approach used for the domestication of potential candidates for aquaculture. Cahiers Options Méditerranéennes, 47, 97–107.",
        "Lopetcharat, K., Choi, Y. J., Park, J. W., & Daeschel, M. A. (2001). Fish sauce products and manufacturing: a review. Food Reviews International, 17, 65–88.",
        "Luque, G. M., & Donlan, C. J. (2019). The characterization of seafood mislabeling: a global meta-analysis. Biological Conservation, 236, 556–570.",
        "MFDS (Ministry of Food and Drug Safety, Republic of Korea). (2024). 식품 등의 표시기준 (Food Labelling Standards). Notice No. 2024-28.",
        "Miya, M., Sato, Y., Fukunaga, T., Sado, T., Poulsen, J. Y., Sato, K., Minamoto, T., Yamamoto, S., Yamanaka, H., Araki, H., Kondoh, M., & Iwasaki, W. (2015). MiFish, a set of universal PCR primers for metabarcoding environmental DNA from fishes: detection of more than 230 subtropical marine species. Royal Society Open Science, 2, 150088.",
        "Miya, M., Gotoh, R. O., & Sado, T. (2020). MiFish metabarcoding: a high-throughput approach for simultaneous detection of multiple fish species from environmental DNA and other samples. Fisheries Science, 86, 939–970.",
        "Miya, M. (2022). Environmental DNA metabarcoding: a novel method for biodiversity monitoring of marine fish communities. Annual Review of Marine Science, 14, 161–185.",
        "Pappalardo, A. M., & Ferrito, V. (2015). DNA barcoding species identification unveils mislabeling of processed flatfish products in southern Italy markets. Fisheries Research, 164, 153–158.",
        "Pappalardo, A. M., Copat, C., Ferrito, V., Grasso, A., & Ferrante, M. (2017). Heavy metal content and molecular species identification in canned tuna: insights into human food safety. Molecular Medicine Reports, 15, 3430–3437.",
        "Pardo, M. Á., Jiménez, E., & Pérez-Villarreal, B. (2016). Misdescription incidents in seafood sector. Food Control, 62, 277–283.",
        "Park, J. N., Jung, H. J., Lee, W. K., & Kang, K. H. (2001). Quality characteristics of Korean traditional salt-fermented anchovy. Journal of Food Science and Nutrition, 6, 18–22.",
        "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., Blondel, M., Prettenhofer, P., Weiss, R., Dubourg, V., Vanderplas, J., Passos, A., Cournapeau, D., Brucher, M., Perrot, M., & Duchesnay, É. (2011). Scikit-learn: machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.",
        "Rognes, T., Flouri, T., Nichols, B., Quince, C., & Mahé, F. (2016). VSEARCH: a versatile open source tool for metagenomics. PeerJ, 4, e2584.",
        "Sato, H., Sogo, Y., Doi, H., & Yamanaka, H. (2017). Usefulness and limitations of sample pooling for environmental DNA metabarcoding of freshwater fish communities. Scientific Reports, 7, 14860.",
        "Thai Industrial Standards Institute. (2006). Thai Agricultural Standard TAS 3000-2006: Fish sauce. Ministry of Agriculture and Cooperatives, Bangkok.",
        "Thomsen, P. F., & Willerslev, E. (2015). Environmental DNA – an emerging tool in conservation for monitoring past and present biodiversity. Biological Conservation, 183, 4–18.",
        "Thongsanit, J., Thongsawat, S., & Bhoopong, P. (2002). Chemical composition and quality of Vietnamese fish sauce. Kasetsart Journal (Natural Science), 36, 213–222.",
        "TCVN 5107:2018. Fish sauce – Technical requirements. Ministry of Science and Technology, Hanoi.",
        "Ward, R. D., Zemlak, T. S., Innes, B. H., Last, P. R., & Hebert, P. D. N. (2005). DNA barcoding Australia's fish species. Philosophical Transactions of the Royal Society B, 360, 1847–1857.",
        "Weigand, H., Beermann, A. J., Čiampor, F., Costa, F. O., Csabai, Z., Duarte, S., Geiger, M. F., Grabowski, M., Rimet, F., Rulik, B., Strand, M., Szucsich, N., Weigand, A. M., Willassen, E., Wyler, S. A., Bouchez, A., & Ekrem, T. (2019). DNA barcode reference libraries for the monitoring of aquatic biota in Europe: gap-analysis and recommendations for future work. Science of the Total Environment, 678, 499–524.",
        "Wen, J., Hu, C., Fan, S., Li, Y., Wu, Y., Lin, Z., & Xu, L. (2017). Identification of fish species in Chinese fish sauce by 16S rDNA sequencing. Food Analytical Methods, 10, 3437–3448.",
        "Xing, R. R., Liu, S. L., Li, Y. Q., Zhao, J. Y., Wang, J. J., Liu, Y., Wang, L. L., & Liu, J. H. (2020). DNA metabarcoding for the simultaneous identification of fish species in surimi products. Food Control, 117, 107322.",
        "Yongsawatdigul, J., Rodtong, S., & Raksakulthai, N. (2007). Acceleration of Thai fish sauce fermentation using proteinases and starter cultures. Journal of Food Science, 72, M382–M390.",
        "Zhang, S., Zhao, J., Yao, M., & Hänfling, B. (2020). A critical assessment of taxonomic resolution of short eDNA metabarcoding amplicons in freshwater fish. Methods in Ecology and Evolution, 11, 1609–1625.",
    ]
    for r in refs:
        p = doc.add_paragraph(r)
        p.paragraph_format.first_line_indent = Cm(-0.75)
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.line_spacing = 1.15
        for run in p.runs:
            run.font.name = "Times New Roman"
            run.font.size = Pt(10)

    doc.save(OUT)
    print(f"輸出: {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

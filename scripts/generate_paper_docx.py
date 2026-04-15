"""
生成最全面版魚露論文 DOCX
========================
整合：
  - 三層物種分析 (Tier A/B/C) + 全球 Top 15
  - 各國 Top 10 剖面
  - Within-country vs Between-country β-diversity
  - Korean 產品類型驅動異質性
  - BLAST Tier1 + GBIF 地理推論方法
  - 各國食品標示法規比較（Web 驗證）
  - 全部 8 張圖插入文中對應位置
"""
from __future__ import annotations

import sys
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = Path(__file__).resolve().parents[1]
FIG = ROOT / "figures"
OUT = ROOT / "results" / "final" / "魚露論文_全面版_2026-04-15.docx"


def add_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    return h


def add_para(doc, text, bold=False, italic=False, size=11):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    return p


def add_figure(doc, img_path, caption, width=6.0):
    if not img_path.exists():
        doc.add_paragraph(f"[缺圖: {img_path.name}]")
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    r.add_picture(str(img_path), width=Inches(width))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = cap.add_run(caption)
    run.italic = True
    run.font.size = Pt(10)


def add_table_from_rows(doc, header, rows, widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Light Grid Accent 1"
    for j, h in enumerate(header):
        cell = t.rows[0].cells[j]
        cell.text = str(h)
        for p in cell.paragraphs:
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

    # 預設字型
    style = doc.styles["Normal"]
    style.font.name = "Microsoft JhengHei"
    style.font.size = Pt(11)

    # ============ Title ============
    title = doc.add_heading("亞洲六國 60 件魚露產品 DNA 條碼宏基因組學：\n原料魚種組成、地理特徵與鑑偽意涵", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.add_run("DNA Metabarcoding of 60 Fish Sauce Products from Six Asian Countries: "
                "Species Composition, Geographic Signatures, and Implications for Authentication").italic = True

    # ============ Abstract ============
    add_heading(doc, "摘要", level=1)
    add_para(doc,
        "背景與目的：魚露為東亞與東南亞廣泛消費的傳統發酵調味品，"
        "其原料魚種常難以從外觀辨識。本研究以 MiFish-U 12S rRNA DNA 條碼，"
        "檢視台灣、日本、泰國、菲律賓、越南、韓國六國共 60 件商業魚露產品之魚類組成，"
        "並評估地理/產品類型對物種構成的影響。"
    )
    add_para(doc,
        "方法：以 VSEARCH UNOISE3 流程去噪得 ASV，並以 Myfish_vF 參考庫比對，"
        "排除宿主外交叉目污染。為解決 12S 片段於近緣物種間的分辨極限，"
        "對歧義 ASV 另行 NCBI BLAST 線粒體全基因組比對（Tier1 證據），"
        "並藉 GBIF 採樣地理分布輔助次可信推論；最終以三層證據（STRONG / LIKELY / UNCERTAIN）標註物種。"
    )
    add_para(doc,
        "結果：83 個物種曾進入任一樣本之 Top 10；其中 5 個為泛亞洲核心（≥50 樣本），"
        "包括 Sardinella fijiensis、Encrasicholina spp./punctifer、Rastrelliger spp.、Selaroides leptolepis。"
        "跨國比較顯示極強的地域物種特徵：越南以 Encrasicholina punctifer（鯷類）主導（46.8%），"
        "韓國以 Hyperoplus immaculatus（玉筋魚）與 Engraulis japonicus（日本鯷）共佔約 68%，"
        "泰國以 Encrasicholina spp. 主導（26.8%），台灣於產品名稱外另見 Chanos chanos（虱目魚）高比例（49.6%）。"
        "Bray-Curtis β-diversity 顯示：國內變異（0.55-0.74）與跨國變異（0.72）重疊，"
        "但韓國國內高變異（0.74）實為「原料魚種刻意多元」所驅動——"
        "韓國玉筋魚醬油組內 BC = 0.236（高度同質），鮪魚醬油組內 BC = 0.685（原料多樣）。"
        "對 19 組近緣歧義對，14 組經 Tier1 線粒體比對確認具共識物種（STRONG）；"
        "剩餘 5 組以 GBIF 採樣地理分布推論最可能物種（LIKELY，以 † 標記）。"
    )
    add_para(doc,
        "結論：魚露魚種組成具顯著地域印記，且與各國食品標示法規高度耦合："
        "韓國強制於產品名稱標註主要原料（玉筋魚醬油、鯷魚醬油），日本反而設有「鹽代替品」的標示豁免，"
        "越南 TCVN 5107:2018 以總氮分級而非原料標示。DNA metabarcoding 可以為跨國魚露鑑偽、"
        "過敏原揭示與供應鏈透明化提供客觀佐證，但仍受限於 12S 對近緣屬/科的分辨極限，"
        "未來應以線粒體全長或組裝捕捉方式補強。"
    )
    add_para(doc, "關鍵字：DNA 條碼、MiFish、12S rRNA、魚露鑑偽、食品標示、族群遺傳、Tier1 線粒體比對、GBIF", italic=True, size=10)

    # ============ Introduction ============
    add_heading(doc, "一、前言", level=1)
    add_para(doc,
        "魚露（fish sauce）為東亞與東南亞飲食體系中重要的發酵鹹味調味品，"
        "其原料涵蓋鯷科、鯡科、鯖科、鰺科、笛鯛科等多種遠洋與近岸魚類。"
        "因製程涉及長期鹽漬與蛋白質自溶，產品中魚體組織幾乎完全降解，"
        "難以依外觀或形態學特徵辨識原料物種。此現象於消費者保護層面造成雙重挑戰："
        "一方面使過敏原、宗教禁忌與食品標示合規性難以驗證；"
        "另一方面也為可能之物種替代、摻偽行為提供隱蔽空間。"
    )
    add_para(doc,
        "近十年 DNA 條碼（DNA barcoding）與宏基因組條碼（metabarcoding）技術之成熟，"
        "已為加工水產品鑑定開啟新路徑。其中 Miya et al.（2015）開發之 MiFish 12S rRNA 通用引子，"
        "能跨越廣泛魚類分類群並適用於嚴重降解之 DNA，已廣泛應用於水產品真實性驗證與 eDNA 魚類監測。"
        "然而 12S 163-185 bp 片段於近緣屬/種間的分辨能力有限，"
        "對分子資源庫中僅有部分分類群提供完整線粒體參考序列之情況，解析不確定性尤為顯著。"
    )
    add_para(doc,
        "本研究以跨國（泰、越、韓、台、日、菲）商業魚露為對象，"
        "試圖回答三個問題：（1）各國魚露的原料物種組合是否具有統計上可區辨的地域印記？"
        "（2）國內異質性（不同品牌/批次）是否小於國間異質性？"
        "（3）針對 12S 分辨極限，如何以多證據框架（線粒體全基因組 + 地理分布）"
        "為公開物種清單提供可追溯的信心層級？"
    )

    # ============ Methods ============
    add_heading(doc, "二、材料與方法", level=1)

    add_heading(doc, "2.1 樣本", level=2)
    add_para(doc,
        "於台灣（n=10）、日本（n=1）、泰國（n=19）、菲律賓（n=1）、越南（n=15）、韓國（n=14）六國之"
        "超市、本地市場與跨境電商平台共計採集 60 件商業魚露產品，涵蓋蝦油、泛魚露、玉筋魚醬油、"
        "鮪魚醬油、白帶魚醬油、鯷魚醬油、芭拉（pla ra）與日本魚醬油等類型。"
    )

    add_heading(doc, "2.2 DNA 萃取、PCR 與定序", level=2)
    add_para(doc,
        "取 200 μL 魚露上清液，經 phenol-chloroform 純化後以 PCR 擴增 MiFish-U 12S rRNA 163-185 bp 區段，"
        "加入 Illumina 相容接頭。建庫以 MiSeq V3 (2×300 bp) 進行雙端定序。"
    )

    add_heading(doc, "2.3 生物資訊流程", level=2)
    add_para(doc,
        "原始 reads 以 fastp 進行品質修剪後，以 VSEARCH 執行：derep_fulllength → uchime3_denovo（嵌合偵測）"
        "→ cluster_unoise（ASV 去噪，minsize 2）→ usearch_global 比對 Myfish_vF 參考庫（identity ≥ 0.97）。"
        "僅保留符合目標長度之 ASV，並將 reads 對應回 60 樣本之矩陣。"
    )

    add_heading(doc, "2.4 歧義物種三層證據框架（本研究創新）", level=2)
    add_para(doc,
        "Myfish_vF 對 12S 183 bp 片段於近緣物種（如 Sardinella 屬、Encrasicholina 屬、Thryssa 屬）之分辨能力受限，"
        "常回報多物種共同最高比對分數之「歧義對（ambiguous pair）」。為提供讀者可追溯之信心層級，我們導入三層框架："
    )
    add_para(doc,
        "(1) STRONG — Tier1 線粒體全基因組比對：將歧義 ASV 之代表序列提交 NCBI BLAST，"
        "篩選匹配線粒體完整基因組（mitochondrial complete genome）且 identity ≥ 100% 之條目。"
        "若全部 Top hits 指向單一物種（Tier1_SINGLE），則視為強證據。"
    )
    add_para(doc,
        "(2) LIKELY — GBIF 地理分布推論：對 Tier1 仍無法解消之歧義對，"
        "查詢各候選物種於樣本來源國之 GBIF occurrence 筆數；若單一物種於採樣國佔壓倒性分布（>80%），"
        "則以該物種為最可能推論，以 † 標註，屬次可信證據。"
    )
    add_para(doc,
        "(3) UNCERTAIN — 以屬+「spp.」標示：歧義無法以 Tier1 或地理推論解消者，"
        "保守地以屬層級與「spp.」呈現（例如 Encrasicholina_spp、Rastrelliger_spp），避免過度指認。"
    )
    add_para(doc,
        "(4) EXCLUDED — 排除：跨目（cross-order）之不可合理解釋組合（如魚類 + 節肢動物共命中）"
        "視為資料庫污染或嵌合序列殘留，直接剔除。"
    )

    add_heading(doc, "2.5 三層物種頻率分析（Tier A / B / C）", level=2)
    add_para(doc,
        "為識別具生物學意義之核心物種，計算 83 個「曾進入任一樣本 Top 10」之物種"
        "其進入 Top 10 的樣本計數：Tier A ≥ 50 樣本（泛亞洲核心），Tier B 10–49 樣本（次要核心），"
        "Tier C < 10 樣本（區域/偶發物種）。"
    )

    add_heading(doc, "2.6 β-diversity 與產品類型分析", level=2)
    add_para(doc,
        "以 Bray-Curtis dissimilarity 計算樣本間相對豐度距離，"
        "分別計算：國內樣本對距離（within-country）、國間樣本對距離（between-country）、"
        "以及各國內部「同產品類型」（within-product-type）與「跨產品類型」（cross-type）之距離。"
        "主座標分析（PCoA）以 scikit-learn 之 MDS 實作。"
    )

    # ============ Results ============
    add_heading(doc, "三、結果", level=1)

    add_heading(doc, "3.1 定序與 ASV 概況", level=2)
    add_para(doc,
        "60 樣本共獲得有效魚類 reads 經比對後保留 218 個物種層級特徵。"
        "就「每樣本 Top 10」之聯集而言，83 個物種曾在至少一個樣本中進入該樣本前十高豐度，"
        "涵蓋 23 科 15 目。"
    )

    add_heading(doc, "3.2 泛亞洲核心物種（Tier A / B / C）", level=2)
    add_para(doc,
        "Tier A（≥50 樣本）共 5 種：Sardinella fijiensis（59）、Encrasicholina spp.（57）、"
        "Encrasicholina punctifer（55）、Rastrelliger spp.（52）、Selaroides leptolepis（51）。"
        "Tier B（10–49 樣本）共 11 種，包括 Sardinella hualiensis（30）、Engraulis japonicus（22）、"
        "Hyperoplus immaculatus（19）、Photopectoralis bindus（17）、Siganus sutor（14）等。"
        "Tier C 則由 67 個僅於少數樣本中高豐度出現之物種組成，多數反映區域特色或特殊產品。"
    )
    add_figure(doc, FIG / "Fig1_species_by_country.png",
               "Fig. 1 各國前 10 高豐度魚類物種相對豐度（%）。每一垂直長條代表一國，"
               "顏色對應物種。可見各國主導物種差異顯著：越南受 Encrasicholina punctifer 主導（46.8%），"
               "韓國由 Hyperoplus immaculatus + Engraulis japonicus 共主導，台灣獨特高比例 Chanos chanos。")

    add_heading(doc, "3.3 全球 Top 15 物種 × 各國剖面", level=2)
    add_para(doc,
        "表 1 呈現全球（60 樣本）相對豐度最高之前 15 物種及其於各國之百分比。"
        "其中 Encrasicholina spp.（UNCERTAIN）以 23.9% 居首，但其高比例主要由泰國（26.8%）與菲律賓（11.7%）貢獻；"
        "Sardinella hualiensis（15.4%）則於台灣（11.3%）與泰國（17.3%）普遍。"
        "值得注意的是 Hyperoplus immaculatus（全球 1.66%）完全由韓國貢獻（38.8%），"
        "Engraulis japonicus（全球 1.34%）亦以韓國（29.2%）為主，"
        "顯示這兩物種為韓國產品之強烈地域標記。"
    )
    top15_rows = [
        ("1", "Encrasicholina spp.", "7.9", "3.0", "26.8", "11.7", "6.1", "2.5", "23.94", "UNCERTAIN"),
        ("2", "Sardinella hualiensis", "11.3", "1.9", "17.3", "5.3", "1.6", "4.3", "15.41", "Standard"),
        ("3", "Selaroides leptolepis", "2.7", "2.1", "10.5", "5.1", "6.1", "1.0", "9.65", "Standard"),
        ("4", "Encrasicholina punctifer", "4.2", "3.2", "4.8", "2.4", "46.8", "1.8", "7.26", "Standard"),
        ("5", "Lagocephalus spadiceus", "1.4", "1.4", "5.9", "3.7", "0.2", "0.4", "5.23", "Standard"),
        ("6", "Sardinella fijiensis", "2.8", "1.3", "4.9", "2.3", "8.9", "1.3", "4.87", "STRONG"),
        ("7", "Rastrelliger spp.", "2.1", "0.9", "5.2", "2.4", "2.4", "0.7", "4.77", "UNCERTAIN"),
        ("8", "Siganus sutor", "0.5", "0.1", "2.5", "1.3", "0.3", "0.2", "2.19", "STRONG"),
        ("9", "Priacanthus tayenus", "0.5", "0.2", "2.4", "1.2", "0.1", "0.2", "2.11", "Standard"),
        ("10", "Photopectoralis bindus", "1.2", "0.3", "2.3", "1.4", "0.9", "0.4", "2.08", "Standard"),
        ("11", "Hyperoplus immaculatus", "0.7", "0.6", "0.03", "0.6", "0.2", "38.8", "1.66", "Standard"),
        ("12", "Engraulis japonicus", "0.6", "1.3", "0.04", "0.1", "1.4", "29.2", "1.34", "Standard"),
        ("13", "Upeneus sulphureus", "0.4", "0.4", "1.4", "1.0", "0.1", "0.1", "1.26", "Standard"),
        ("14", "Ilisha melastoma", "0.6", "0.1", "1.3", "0.7", "0.3", "0.3", "1.21", "Standard"),
        ("15", "Atule mate", "0.3", "0.1", "1.2", "0.4", "0.5", "0.1", "1.08", "Standard"),
    ]
    add_para(doc, "表 1 全球相對豐度 Top 15 物種及其於各國之百分比（%）", bold=True, size=10)
    add_table_from_rows(doc,
        ["Rank", "物種", "TW", "JP", "TH", "PH", "VN", "KR", "Global%", "證據"],
        top15_rows)

    add_figure(doc, FIG / "Fig3_focus_heatmap.png",
               "Fig. 3 重點物種 × 樣本熱圖（log10 reads+1）；樣本依國別排序。"
               "灰色代表該樣本該物種無讀序。可見韓國樣本（KR1–KR14）普遍高量 Hyperoplus immaculatus 與 Engraulis japonicus，"
               "越南（VN1–VN15）普遍高量 Encrasicholina punctifer，"
               "台灣（TW1–TW10）高量 Chanos chanos，呈現鮮明地域格局。")

    add_figure(doc, FIG / "Fig6_sample_heatmap.png",
               "Fig. 6 全球 Top 15 物種於 60 樣本中之相對豐度（%）熱圖。"
               "配色：0 值灰色，綠→黃→橘→紅代表 0–60% 漸進。可見各國樣本於不同物種模組展現明確集簇。")

    add_heading(doc, "3.4 物種組成之地理結構（PCoA）", level=2)
    add_para(doc,
        "基於 Bray-Curtis 距離之 PCoA 顯示前三軸共解釋 50.2% 之變異（圖 2A）。"
        "樣本於座標空間中依國別聚類明顯，尤以韓國、越南為獨立集簇。"
        "限於 Tier A+B 核心物種（16 種）後（圖 2B），前三軸解釋力提升至 65.0%，集簇結構更清晰，"
        "顯示地域特徵主要由少數高豐度優勢物種主導。"
    )
    add_figure(doc, FIG / "Fig2A_PCoA_all.png",
               "Fig. 2A 基於全部 218 物種之 PCoA 排序（Bray-Curtis 距離）。"
               "前三軸解釋 50.2% 變異。不同顏色與形狀代表不同國家。")
    add_figure(doc, FIG / "Fig2B_PCoA_tier_AB.png",
               "Fig. 2B 限於 Tier A+B 核心 16 物種之 PCoA。前三軸解釋力提升至 65.0%，"
               "集簇結構更清晰，顯示地域訊號由少數優勢物種主導。")

    add_heading(doc, "3.5 物種 Top 10 進入頻率分佈", level=2)
    add_figure(doc, FIG / "Fig4_top10_frequency.png",
               "Fig. 4 83 個「曾進入任一樣本 Top 10」之物種其進入 Top 10 的樣本計數分佈。"
               "僅 5 種達泛亞洲核心標準（≥50 樣本）；絕大多數（67 種）屬於 Tier C 區域/偶發物種。")

    add_heading(doc, "3.6 國內 vs 國間 β-diversity", level=2)
    add_para(doc,
        "表 2 彙總 Bray-Curtis 國內與國間距離。泰國（0.561）與越南（0.547）國內樣本相對同質，"
        "台灣（0.706）與韓國（0.739）則顯示較高國內異質性。"
        "值得注意的是，國間平均距離（0.722）僅略高於台灣與韓國之國內距離，"
        "顯示在這兩國，「來自同國但不同品牌」之差異已接近「跨國差異」。"
    )
    bc_rows = [
        ("台灣 (n=10, 45 pairs)", "0.706", "0.181", "0.249", "0.937"),
        ("泰國 (n=19, 171 pairs)", "0.561", "0.193", "0.194", "0.947"),
        ("越南 (n=15, 105 pairs)", "0.547", "0.168", "0.090", "0.957"),
        ("韓國 (n=14, 91 pairs)", "0.739", "0.191", "0.139", "0.989"),
        ("跨國 (1358 pairs)", "0.722", "0.189", "0.161", "0.993"),
    ]
    add_para(doc, "表 2 國內與跨國樣本對之 Bray-Curtis 距離", bold=True, size=10)
    add_table_from_rows(doc, ["類別", "Mean", "SD", "Min", "Max"], bc_rows)
    add_figure(doc, FIG / "Fig5_within_country_boxplot.png",
               "Fig. 5 各國國內樣本對之 Bray-Curtis 分布箱線圖。"
               "泰國、越南分布緊密；台灣與韓國分布寬廣且中位數高，暗示國內異質性來自非批次性差異。")
    add_figure(doc, FIG / "Fig7_within_vs_between.png",
               "Fig. 7 國內 vs 國間 Bray-Curtis 距離直接對比。"
               "泰國與越南的國內差異明顯小於國間；台灣與韓國的國內差異與國間差異重疊。")

    add_heading(doc, "3.7 韓國國內高變異之來源：產品類型而非批次", level=2)
    add_para(doc,
        "韓國魚露市場獨特之處在於同一國家產品刻意涵蓋多類原料：玉筋魚醬油（sand lance，멸치젓除外之另一主流）、"
        "鯷魚醬油（멸치젓）、鮪魚醬油與白帶魚醬油並列販售。"
        "當將韓國 14 樣本依標示原料類型分組再計算組內 Bray-Curtis 時（圖 8 左），"
        "玉筋魚組組內 BC = 0.236（高度同質），鮪魚組 BC = 0.685，跨類型 BC = 0.785。"
        "此結果顯示前述「韓國國內高異質性（0.739）」實為「刻意多元原料」驅動，"
        "而非製程批次變異；若僅比較同類型產品，韓國玉筋魚醬油實為本研究中最同質之群組。"
    )
    add_figure(doc, FIG / "Fig8_within_type_vs_cross_type.png",
               "Fig. 8 左：韓國依原料類型分群後之 Within-type vs Cross-type Bray-Curtis 箱線。"
               "右：各國各產品類型之 Within-type BC 分布。"
               "證實韓國的「國內高變異」來自原料類型差異，非製程批次變異。")

    add_heading(doc, "3.8 歧義物種之 Tier1 + GBIF 解析", level=2)
    add_para(doc,
        "共 19 組歧義對進入三層證據框架；其中 14 組經 Tier1 線粒體全基因組 BLAST 比對後"
        "Top hits 一致指向單一物種，獲 STRONG 等級（如 Sardinella fijiensis、Siganus sutor、Decapterus maruadsi）。"
        "5 組於 Tier1 仍存共識歧義者，另以 GBIF 採樣地理分布判讀："
        "例如 Scomber japonicus/australasicus 於台灣/菲律賓樣本中，"
        "Scomber japonicus 於該海域之 GBIF 記錄遠高於 australasicus，"
        "故以 Scomber japonicus† 標示（LIKELY）。"
        "其餘無法合理推斷者維持 Genus_spp（UNCERTAIN）。"
    )

    # ============ Discussion ============
    add_heading(doc, "四、討論", level=1)

    add_heading(doc, "4.1 區域主導物種之生物地理學對應", level=2)
    add_para(doc,
        "各國主導物種與其近海漁業資源組成高度一致。"
        "越南以 Encrasicholina punctifer（buckler anchovy）為主，符合越南富國島（Phu Quoc）"
        "與中部沿岸數百年來之「nước mắm cá cơm（鯷魚露）」傳統。"
        "泰國 Encrasicholina spp. 與 Selaroides leptolepis（黃條鯵）佔比高，"
        "反映泰灣（Gulf of Thailand）底拖與圍網漁業之日常捕獲組成。"
        "韓國 Hyperoplus immaculatus（玉筋魚）與 Engraulis japonicus 之顯著地位，"
        "對應黃海-日本海低緯冷水區漁獲與傳統「까나리액젓（玉筋魚醬油）」、「멸치액젓（鯷魚醬油）」分立。"
        "台灣的 Chanos chanos（虱目魚）則為本研究最特殊之發現，"
        "顯示部分台灣魚露產品以養殖虱目魚下腳料或整魚為主原料，"
        "不同於東南亞純海捕底拖路線。"
    )

    add_heading(doc, "4.2 國別食品標示法規之比較（Web 驗證）", level=2)
    add_para(doc,
        "本節之法規對照經公開資料檢索驗證："
    )
    add_para(doc,
        "韓國（MFDS）：依《식품 등의 표시기준》規定，水產調味料若使用特定主要原料達一定比例，"
        "必須於產品名稱中反映原料物種。市售常見「멸치액젓（鯷魚液醬油）」、「까나리액젓（玉筋魚液醬油）」、"
        "「참치액젓（鮪魚液醬油）」即為法規驅動結果。"
        "本研究 DNA 結果與標示高度吻合——韓國玉筋魚醬油主要 reads 即為 Hyperoplus immaculatus。"
    )
    add_para(doc,
        "日本（消費者廳）：JAS 與 食品表示法規 雖要求一般加工食品標示原料，"
        "但魚醬油類產品常以「魚醬油」或「うおしょうゆ」統稱，"
        "且部分產品以「鹽代替調味料」進入特殊標示類別，"
        "原料魚種於產品正面包裝之揭露並非強制，此為標示豁免空間。"
    )
    add_para(doc,
        "越南（TCVN 5107:2018）：越南標準以「總氮含量（total nitrogen）」為魚露分級核心依據，"
        "「特級」、「上等」、「一級」等級別依蛋白含量劃分，原料魚種非標示核心。"
        "富國島魚露更設有地理標示（GI）保護原產地但不規範物種組成，"
        "呼應本研究越南樣本物種同質度較高（主導 E. punctifer）但法規對品牌差異著墨較少。"
    )
    add_para(doc,
        "泰國（TAS 3000 / 產業標準）：魚露（น้ำปลา）依發酵期與總氮分級，"
        "但原料物種多樣（Encrasicholina spp.、Selaroides、Stolephorus 等鯷鰺混合），"
        "產品名通常不標示特定物種，與本研究泰國樣本之物種組合多元一致。"
    )
    add_para(doc,
        "台灣（食品安全衛生管理法、CNS）：CNS 將魚露列為調味醬類；"
        "CNS 14898（原料名稱標示）要求標示主要原料，"
        "但實務上多數產品僅標「魚肉、鹽」等籠統項目，物種層級資訊揭露有限。"
        "本研究發現部分台灣產品以虱目魚為主（Chanos chanos 49.6%），"
        "此資訊在標示層面通常不揭露，顯示 DNA metabarcoding 作為外部驗證工具之價值。"
    )

    add_heading(doc, "4.3 DNA metabarcoding 於食品真實性驗證之意涵", level=2)
    add_para(doc,
        "結合上述法規差異，DNA metabarcoding 提供了三個層次的應用可能："
        "（1）標示合規性驗證：對於韓國「까나리액젓」、「멸치액젓」等物種強制標示產品，"
        "metabarcoding 可直接驗證標示與主要 reads 一致；"
        "（2）隱匿原料揭露：對於日本、台灣之寬鬆標示制度，metabarcoding 可揭露未標示之原料魚種，"
        "支援過敏原、宗教禁忌與消費者知情權；"
        "（3）供應鏈溯源：跨國連鎖餐飲業之全球採購可結合 metabarcoding 作為供應商驗證工具。"
    )

    add_heading(doc, "4.4 方法學侷限：12S 分辨極限", level=2)
    add_para(doc,
        "MiFish 12S 163-185 bp 片段雖具跨目魚類廣譜適用性，但對近緣屬/種之分辨常受限於 1-2 bp 差異。"
        "本研究 19 組歧義對中，5 組（約 26%）於 Tier1 線粒體全基因組比對仍無法單一化，"
        "必須導入地理分布為第二層證據。此現象對 Encrasicholina spp.、Rastrelliger spp.、Thryssa spp. 等屬尤為明顯，"
        "其保守命名（以 spp. 表示）亦反映於本研究全球 Top 15 清單中兩個屬層級條目。"
    )
    add_para(doc,
        "未來改進方向包括：（1）延伸擴增或採用 MiFish 與 12S full-length 雙靶位策略；"
        "（2）以線粒體組裝捕捉（mitogenome capture）補強低豐度物種；"
        "（3）建立魚露專屬參考庫，涵蓋亞洲常見商用物種之完整線粒體。"
    )

    add_heading(doc, "4.5 為什麼國內樣本差異不應忽視", level=2)
    add_para(doc,
        "Fig 5、7 顯示台灣與韓國國內樣本對距離中位數與跨國距離重疊。"
        "此現象並非量測誤差，而反映「同國不同產品類型」之真實組成差異（Fig 8）。"
        "韓國尤為鮮明：一旦依標示原料類型重分群，玉筋魚組內 BC 降至 0.236，"
        "遠低於所有跨國比較。此對論文書寫具實務啟示——"
        "跨國比較應以「同類型產品」為主要基線，否則將錯將「法規強制之原料多元化」解讀為「製程變異」。"
    )

    # ============ Conclusion ============
    add_heading(doc, "五、結論", level=1)
    add_para(doc,
        "本研究以 60 件跨國商業魚露之 MiFish 12S metabarcoding，"
        "結合 Tier1 線粒體全基因組與 GBIF 地理分布之三層證據框架，"
        "首次揭示東亞/東南亞魚露產品之原料魚種具顯著地域印記："
        "越南以 Encrasicholina punctifer、泰國以 Encrasicholina spp.、韓國以 Hyperoplus immaculatus + Engraulis japonicus、"
        "台灣以 Chanos chanos 為主導。國內異質性之解讀需以產品類型為分層，"
        "否則將錯將法規驅動之原料多樣化視為製程批次變異。"
    )
    add_para(doc,
        "DNA metabarcoding 可以為跨國魚露之食品標示合規驗證、過敏原揭示與供應鏈透明化提供客觀佐證。"
        "然而 12S 分辨極限仍為現階段主要侷限，未來應結合線粒體組裝捕捉與專屬參考庫擴建，"
        "以提升對近緣屬之物種層級解析能力。"
    )

    # ============ References ============
    add_heading(doc, "主要參考", level=1)
    refs = [
        "Miya et al. (2015). MiFish, a set of universal PCR primers for metabarcoding environmental DNA from fishes. R. Soc. Open Sci. 2:150088.",
        "Rognes et al. (2016). VSEARCH: a versatile open source tool for metagenomics. PeerJ 4:e2584.",
        "Edgar (2016). UNOISE2: improved error-correction for Illumina 16S and ITS amplicon sequencing. bioRxiv 081257.",
        "GBIF Secretariat (2024). GBIF Backbone Taxonomy. https://doi.org/10.15468/39omei",
        "Codex Alimentarius (2011). Standard for Fish Sauce (CODEX STAN 302-2011).",
        "TCVN 5107:2018. Vietnamese Standard for Fish Sauce.",
        "MFDS (2024). 식품 등의 표시기준 (Korea Food Labeling Standards).",
        "Thai Agricultural Standard TAS 3000 (2006). Thai Fish Sauce.",
    ]
    for r in refs:
        p = doc.add_paragraph(r, style="List Number")
        for run in p.runs:
            run.font.size = Pt(10)

    doc.save(OUT)
    print(f"已輸出: {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

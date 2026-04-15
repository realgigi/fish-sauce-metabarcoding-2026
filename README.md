# 魚露 eDNA 精修分析 2026

**目的**：對 2023 年產出的魚露 OTU 資料做精緻化，加入嵌合體濾除、ASV 層級解析、多 hit 審核。

**定位**：**一次性獨立分析**，完全不修改 `AI\eDNA_Analysis\` 正式流程與 `魚露\FS1\`, `魚露\FS2\` 原始資料。

---

## 流程

```
輸入：魚露\FS1\A*_trimlengh.fasta (30) + 魚露\FS2\B*_trimlengh.fasta (30)
 （已完成 demultiplex + primer trim + 長度濾 160 bp）

Step 1: vsearch derep_fulllength         去冗餘 (minuniquesize=2)
Step 2: vsearch uchime3_denovo           嵌合體移除       <- 新增
Step 3: vsearch cluster_unoise           UNOISE3 ASV 去噪 <- 新增
Step 4: vsearch usearch_global           對最新參考庫比對
         (ID 1.00 / 0.99 / 0.97 三種閾值)
Step 5: multi_hit_audit (Python)         歧義 ASV 標記    <- 新增
```

---

## 依賴工具（唯讀引用，不修改）

- `AI\eDNA_Analysis\tools\vsearch.exe`
- `AI\eDNA_Analysis\references\Myfish_v6a.fasta` （最新參考庫）

---

## 與舊流程的差異

| 步驟 | 2023 舊流程 | 2026 精修流程 |
|------|-------------|-------------|
| 輸入 | _trimlengh.fasta | _trimlengh.fasta（同）|
| 嵌合體移除 | ❌ 無 | ✅ uchime3_denovo |
| ASV 解析 | ❌ 只有 OTU 97% | ✅ UNOISE3 產生 ASV |
| 參考庫 | `Myfish_vF.fasta` | `Myfish_v6a.fasta` |
| ID 閾值 | 0.97 | 1.00 / 0.99 / 0.97（三種並列）|
| 多 hit 審核 | ❌ 無 | ✅ 自動標記歧義 |

---

## 目錄結構

```
refinement_2026/
├── README.md                    (本檔)
├── scripts/
│   └── run_refinement.py        主腳本
├── intermediate/
│   ├── FS1/
│   │   ├── A1_derep.fasta
│   │   ├── A1_nonchimera.fasta
│   │   └── A1_asv.fasta
│   └── FS2/ ...
├── results/
│   ├── FS1/
│   │   ├── A1_ASV_table.txt     (ID 1.00)
│   │   ├── A1_OTU99_table.txt
│   │   └── A1_OTU97_table.txt
│   └── FS2/ ...
├── audit/
│   └── multi_hit_ambiguous.tsv  (同序列匹配多物種的 ASV 清單)
└── logs/
    └── run_YYYY-MM-DD.log
```

---

## 執行

```powershell
# 單路跑全部 60 樣本（預估 30-60 分鐘）
python scripts\run_refinement.py

# 只跑 FS1 批次
python scripts\run_refinement.py --batch FS1

# 指定單一樣本測試
python scripts\run_refinement.py --sample A1
```

---

## 產出檔案用途

1. **A*_ASV_table.txt** — ID 1.00 嚴格 ASV 比對結果（最可信層級）
2. **A*_OTU99_table.txt** — ID 0.99 中等嚴格（與 ASV 對照）
3. **A*_OTU97_table.txt** — ID 0.97 寬鬆（延續舊流程，可比較）
4. **multi_hit_ambiguous.tsv** — 同一 ASV 序列命中 >1 物種 ≥97% 的歧義清單
   欄位: `sample, asv_id, asv_size, hit_count, species_list, max_identity`

---

## 注意事項

- 本流程**僅讀取** `FS1/` 與 `FS2/` 之既有檔案，不寫回、不修改
- 所有新產出放在 `refinement_2026/` 之下
- `AI\eDNA_Analysis\` 仍是正式 pipeline，不受影響
- 未來論文若要採用本次精修結果，引用時請標註「2026 refinement pipeline」以區分

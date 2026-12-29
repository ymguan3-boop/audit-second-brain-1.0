# 審計第二大腦 1.0

OpenCode 審計輔助技能集，共 **17 支技能**、29 個檔案（339 KB）。

技能目錄置於 [`審計第二大腦1.0/`](審計第二大腦1.0)，結構與 OpenCode 的 `skills/` 相同，可直接整包複製安裝。

## 安裝

```powershell
# 1. 取得本倉庫
git clone https://github.com/ymguan3-boop/audit-second-brain-1.0.git

# 2. 複製技能到 OpenCode 技能目錄（Windows）
Copy-Item -Recurse -Force ".\audit-second-brain-1.0\審計第二大腦1.0\*" "$env:USERPROFILE\.config\opencode\skills\"

# 3. 重啟 OpenCode，技能依 description 關鍵字自動觸發
```

## 技能清單

### 核心產出（文書生成）

| 技能 | 用途 | 檔案 |
|---|---|---|
| [`audit-secondbrain`](審計第二大腦1.0/audit-secondbrain/SKILL.md) | 第二大腦建置與知識管理：Obsidian + MCP Vault 設定、批次轉換分類、四層歸檔、六類產出歸檔鐵則 | 4 / 69 KB |
| [`audit-working-paper`](審計第二大腦1.0/audit-working-paper/SKILL.md) | 工作底稿與查核意見：四階段結構、金額認定、罰則取捨、表1 缺失明細、交稿檢核 | 1 / 27 KB |
| [`audit-investigation-plan`](審計第二大腦1.0/audit-investigation-plan/SKILL.md) | 調查計畫：11 章節計畫 + 法規連結、調閱清單、缺失評估問卷三份配套（MD + DOCX） | 1 / 8 KB |
| [`audit-report-builder`](審計第二大腦1.0/audit-report-builder/SKILL.md) | 調查報告彙整 v2（設定檔模式，先骨架後出稿、表號管理、清稿與 QA 檢核；保留舊版萃取後備模式） | 5 / 196 KB |
| [`audit-judgment-draft`](審計第二大腦1.0/audit-judgment-draft/SKILL.md) | 申訴審議判斷書簽文：判斷書 PDF OCR 後產出簽辦公文 | 1 / 12 KB |
| [`final-accounts-audit-opinion`](審計第二大腦1.0/final-accounts-audit-opinion/SKILL.md) | 總決算審核意見：報告 + 核復檔案彙整為「重要審核意見」WORD | 2 / 18 KB |
| [`audit-info-publish`](審計第二大腦1.0/audit-info-publish/SKILL.md) | 重要政府審計資訊：比對審計部近 2 年案例後撰寫發布稿 | 1 / 7 KB |

### 資料處理與蒐集

| 技能 | 用途 | 檔案 |
|---|---|---|
| [`ocr-scanned-files`](審計第二大腦1.0/ocr-scanned-files/SKILL.md) | 掃描件轉 Markdown：Tesseract、PP-OCRv6 與 MinerU 依文件分流；批次前列時間估算與品質證據供使用者選擇，按硬體估算工數並保護記憶體 | 2 / 20 KB |
| [`pccsearch`](審計第二大腦1.0/pccsearch/SKILL.md) | 政府電子採購網（PCC）標案查詢 | 1 / 4 KB |
| [`ezbid-bidders`](審計第二大腦1.0/ezbid-bidders/SKILL.md) | ezbid.tw 投標廠商資料抓取 | 5 / 18 KB |
| [`pcic-export`](審計第二大腦1.0/pcic-export/SKILL.md) | 公共工程雲端服務網（PCIC）標案資料匯出 Excel | 2 / 17 KB |
| [`fjudsearch`](審計第二大腦1.0/fjudsearch/SKILL.md) | 司法院裁判書系統（FJUD）判決查詢 | 1 / 3 KB |
| [`lvrlandmoigov`](審計第二大腦1.0/lvrlandmoigov/SKILL.md) | 內政部實價登錄不動產交易查詢 | 1 / 5 KB |
| [`twgovsearch`](審計第二大腦1.0/twgovsearch/SKILL.md) | 政府資料搜尋：PCC 標案 + FJUD 判決整合查詢 | 1 / 6 KB |
| [`gov-intelligence`](審計第二大腦1.0/gov-intelligence/SKILL.md) | 政府地方情資分析：每日巡查、事件追蹤與風險辨識 | 1 / 14 KB |

### 日常同步

| 技能 | 用途 | 檔案 |
|---|---|---|
| [`startup`](審計第二大腦1.0/startup/SKILL.md) | 開工自動同步：接續上次進度 | 1 / 0 KB |
| [`shutdown`](審計第二大腦1.0/shutdown/SKILL.md) | 收工自動同步：沉澱成果與待辦 | 1 / 0 KB |

## 共通規則：六類產出完成後歸檔並開啟 Obsidian

工作底稿、調查計畫、分析報告、資訊發布、資料處理、資料蒐集六類產出，完成後一律：

1. 歸檔至 Obsidian vault `D:\opencode_0519\2ndbrain` 對應目錄（不得只留來源資料夾）
2. 更新 `資料庫建置及產出/分析報告/審計技能成果索引.md`
3. 自 vault 回讀核對頁數、表格、引註
4. 以 `audit-secondbrain/scripts/open_in_obsidian.ps1` 開啟本次產出筆記，帶到前景、最大化
5. 回報 vault 實際路徑，並註明已在 Obsidian 開啟本次產出

其他產出（臨時查詢、測試、程式碼、單次轉檔）不自動歸檔、不自動開啟。

## 環境需求

- Windows 10/11、PowerShell
- Python 3.10+（`python-docx`、`PyMuPDF`、`openpyxl`、`pandas`）
- Microsoft Word / Excel（COM 轉檔與排版）
- Obsidian 1.15+（第二大腦 vault）
- GitHub CLI `gh`（部分查詢技能需已登入帳號）

## 更新紀錄

| 日期 | 版本 | 內容 |
|---|---|---|
| 2026-12-03 | 1.0 | 首次建立：自 OpenCode 使用中技能整理 17 支，含六類產出歸檔鐵則與 `open_in_obsidian.ps1` |
| 2026-12-04 | 1.1 | 同步 OpenCode 現行版：資料處理技能改回 PaddleOCR PP-OCRv5 mobile 單一流程（移除 Tesseract／MinerU 路由與 ocr-routing.md）；工作底稿技能補第拾貳節（v1.6） |

| 2026-12-04 | 1.2 | 修正 OCR 技能：恢復 Tesseract／PP-OCRv6／MinerU 方案選擇、估時與精確度證據規則、繁中模型驗證及動態工數與記憶體保護；舊腳本保留為相容單工工具 |

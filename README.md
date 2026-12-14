# hk-ai-job-hunt

_中文版；English version: [README-EN.md](README-EN.md)._

香港求職流水線技能（WorkBuddy Skill）。把「收職缺郵件 → 去重分類 → Excel 追蹤表 → 按 JD 定制英文 CV → 投遞登記 → 下架檢查」標準化成一套可重複執行的流程。

- 技能格式：`SKILL.md`（WorkBuddy / Claude Skills 通用開放格式）
- 產出位置：技能會在你當前專案下建立 `output/hk-job-hunt/`，所有職缺 JSON、Excel 追蹤表、CV、PDF 都放這裡
- 語言：香港求職語境；CV 一律英文

> ⚠️ **這是作者個人工作流的公開版。** `SKILL.md` 內保留了作者本人的篩選偏好（建築地產優先、獵頭公司排除、已投遞公司整家跳過等）。這些規則**不適用於你**，使用前請按第 4 節逐項改寫，否則你會得到一份按別人的偏好排序的職缺清單。

---

## 1. 它能做什麼

| 步驟 | 內容 |
|---|---|
| 1. 匯入 | 解析求職訂閱郵件（`.eml` / `.mbox` / 資料夾）與 JobsDB 儲存網頁（`.html`），轉成 `jobs.json` |
| 2. 匯總 | 只留 30 天內發佈的職位，逐筆判定行業與優先級 |
| 3. 去重 | 按「公司＋職位」去重；支援公司層級排除（已投遞／已排除的公司不再收錄） |
| 4. 追蹤表 | 生成／合併 `output/hk-job-hunt/job-tracker.xlsx`，三個獨立維度：優先級、CV 狀態、投遞狀態 |
| 5. 定制 CV | 對照 JD 從基礎 CV 模板改寫，輸出 `公司名-職位名.md` ＋ `_CV.docx`（檔名由 `scripts/cv_naming.py` 統一計算） |
| 6. 投遞登記 | 投遞確認郵件（回執）自動登記為「已投遞」 |
| 7. 下架檢查 | 逐筆訪問追蹤表連結，職位已下架則標「已下架」 |
| 8. 收尾 | 輸出本週摘要（新增／去重／優先級分佈／CV 狀態／可投遞清單） |

**它不會做的事**：不直接讀你的 Gmail（郵件由你導出後交給技能）、不代你投遞、不代你改 Excel 裡的狀態值。

---

## 2. 目錄結構

```
hk-ai-job-hunt/
├── SKILL.md                        # 技能主體：觸發詞、8 步流程、規則（含作者個人偏好）
├── README.md                       # 本文件（中文）
├── README-EN.md                    # 英文版
├── LICENSE                         # MIT
├── .gitignore                      # 擋掉個人 CV 底稿、output/、__pycache__
├── .gitattributes                  # 統一 LF 換行（mac / Linux 使用者）
├── skill.png                       # 技能圖示
├── scripts/
│   ├── parse_emails.py             # 郵件 / HTML → jobs.json（僅標準庫）
│   ├── build_tracker.py            # jobs.json → Excel 追蹤表（去重、分類、排序、標註）
│   ├── cv_naming.py                # CV 檔名計算與合規檢查（僅標準庫）
│   └── build_cv.py                 # md → docx
├── references/
│   ├── base-cv-template.example.md # 基礎 CV 佔位模板（複製成 base-cv-template.md 後填寫）
│   └── base-cv-template.md         # 你的真實底稿（本 repo 不含，且已被 .gitignore 忽略）
└── examples/
    └── sample-jobs.json            # jobs.json 結構示例
```

---

## 3. 安裝

### 前置

- Python **3.10+**
- 依賴：`pip install openpyxl python-docx`（`pypdf` 選裝，只影響 PDF 改名校驗）

### 方式 A：上傳 ZIP（圖形介面，最省事）

```powershell
# 在技能資料夾內執行；用 git archive 打包可自動排除 __pycache__ 與未追蹤檔案
git archive --format=zip --prefix=hk-ai-job-hunt/ HEAD -o ..\hk-ai-job-hunt.zip
```

WorkBuddy →「技能」→「添加技能」→「上傳技能」→ 選 ZIP → 啟用 → 開新任務。
若上傳時回報找不到 `SKILL.md`，改用攤平版本（`SKILL.md` 直接位於 ZIP 根目錄）：

```powershell
git archive --format=zip HEAD -o ..\hk-ai-job-hunt-flat.zip
```

### 方式 B：直接放置資料夾

```bash
git clone https://github.com/<your-account>/hk-ai-job-hunt.git
# 個人級（所有專案可用）
cp -r hk-ai-job-hunt ~/.workbuddy/skills/hk-ai-job-hunt
# 或 專案級（只在該專案生效）
cp -r hk-ai-job-hunt <project>/.workbuddy/skills/hk-ai-job-hunt
```

Windows 對應路徑：`%USERPROFILE%\.workbuddy\skills\` 或 `<project>\.workbuddy\skills\`。

### 觸發

```
@skill:hk-ai-job-hunt 整理香港本週職缺
/hk-ai-job-hunt 更新職缺追蹤
```

---

## 4. 必須自定義的地方（重要）

`SKILL.md` 與兩個腳本裡有**作者個人設定**。以下每一項都請改成你自己的情況；只改文件不改腳本，會出現「規則寫了但腳本不認」的不一致。

### 4.1 基礎 CV 模板（必做，否則定制 CV 這步無法執行）

`SKILL.md` 第 5 步會讀 `references/base-cv-template.md`，本 repo **不含此檔**（避免個資外洩）。

```bash
cp references/base-cv-template.example.md references/base-cv-template.md
```

然後把佔位內容換成你的真實資料：姓名、聯絡方式、CARER SUMMARY、CORE COMPETENCIES、WORK EXPERIENCE（逐段任職與 bullet）、EDUCATION、LANGUAGES。
`references/base-cv-template.md` 已在 `.gitignore` 中，**不會被 commit**——請保持這樣。

### 4.2 求職方向與優先級（SKILL.md）

| 位置 | 作者的設定 | 你通常要改成 |
|---|---|---|
| `SKILL.md` frontmatter `description`（第 3 行） | 「建築地產等行業的內部數字化／IT 崗位列為優先」 | 你的目標行業 |
| `SKILL.md` 前置依賴（約第 19 行） | 追蹤表三維度說明，含建築地產優先 | 同上 |
| `SKILL.md` 第 2 步「目標畫像與優先級篩選」（約第 64–68 行） | 優先＝建築／地產／物業管理／基建／工程的內部 IT 崗；一般＝其他行業與 IT 顧問／外包／系統整合商 | 換成你要投的行業與「甲方內部崗位 vs 乙方顧問崗位」的偏好 |
| `SKILL.md` 第 3 步「去重與分類」（約第 95–96 行） | 行業分桶清單、優先級推導規則 | 你的行業分桶（如金融／醫療／零售） |

### 4.3 排除規則（個人偏好）

| 位置 | 作者的設定 | 說明 |
|---|---|---|
| `SKILL.md` 第 1 步「公司層級去重」 | 已投遞過的公司整家不再收錄 | 若你能接受同公司多個職位，請刪掉這段 |
| `SKILL.md` 第 1 步「合約少於 1 年不考慮」 | <1 年合約標「不考慮」 | 按你的接受度調整 |
| `SKILL.md` 追蹤表「標識」欄說明（約第 110 行） | `EXCLUDE_MARKERS` 排除關鍵字：不考慮／忽略／不投／已下架… | 可增刪關鍵字 |
| `SKILL.md` 第 1 步「招聘／獵頭公司自動標註」（約第 111 行） | 獵頭、人力派遣公司一律標「暫不」 | 若你接受獵頭推薦，請刪掉這段 |

### 4.4 腳本內的硬編碼清單（改了文件要同步改這裡）

| 檔案 | 常數 | 作用 |
|---|---|---|
| `scripts/build_tracker.py`（約第 81 行） | `EXCLUDE_MARKERS` | 「標識」欄命中即視為排除職缺 |
| `scripts/build_tracker.py`（約第 98 行） | `KNOWN_RECRUITER_COMPANIES` | 獵頭／派遣公司清單，命中自動標「暫不」 |
| `scripts/build_tracker.py`（約第 155 行起） | `INDUSTRY_RULES` | 公司名／關鍵詞 → 行業分桶（含 `新鴻基` 等地產商名單，需按你的目標行業改寫） |
| `scripts/parse_emails.py`（約第 86 行） | `KNOWN_COMPANY_KEYWORDS` | 無匹配度標籤也收錄的知名公司白名單 |

### 4.5 可選調整

- **CV 匿名化規則**：`SKILL.md` 第 5 步要求 CV 不出現具體客戶名與金額（作者的做法）。你要寫客戶名就刪掉該段。
- **CV 工作流**：`SKILL.md` 5.0 有「不逐職生成 CV，先從既有 6 份裡挑」的規則——那是作者已累積 6 份定稿後的做法，第一次使用請忽略，直接按 5.1 生成。
- **記憶／證據庫路徑**：文中提到 `output/career-evidence/evidence-base.md`、`.workbuddy/memory/` 等路徑，屬作者本地檔案；沒有這些檔案時相關步驟會退化為空跑，不影響主流程。
- **CV 狀態流程**：`待生成 → 待確認 → 已確認` 是作者的分工（AI 生成、本人確認）。可改成你要的狀態名（需同步改追蹤表腳本預設值）。

---

## 5. 資料與隱私

- 技能**不讀 Gmail**：訂閱郵件由你導出（Gmail → 下載郵件得 `.eml`）後交給技能。
- 產出全部落在 `output/hk-job-hunt/`（已被 `.gitignore` 忽略）：內含你的 CV、追蹤表、職缺連結，**不要 commit**。
- 想分享改進：只提交 `SKILL.md`／`scripts/`／`README.md` 的通用部分，個人模板與輸出目錄留在本機。

---

## 6. 常見問題

| 現象 | 原因與處理 |
|---|---|
| 上傳 ZIP 後提示找不到 `SKILL.md` | ZIP 多包了一層資料夾；改用「攤平」版本（見 3. 方式 A） |
| 技能沒被自動觸發 | 描述（frontmatter `description`）與你的說法不匹配；改用 `/hk-ai-job-hunt` 或 `@skill:hk-ai-job-hunt` 顯式呼叫 |
| `ModuleNotFoundError: openpyxl` | `pip install openpyxl python-docx` |
| 匯入後職缺全被標「暫不」 | 命中 `KNOWN_RECRUITER_COMPANIES` 或 `EXCLUDE_MARKERS`；按 4.3／4.4 調整 |
| Excel 寫入失敗 | 追蹤表正被 Excel 獨佔鎖定（存在 `~$job-tracker.xlsx`），關閉後重跑 |
| 中文亂碼（Windows） | 終端用 UTF-8（`chcp 65001`）或 PowerShell 7 |

---

## 7. 授權與免責

本技能以 **MIT License** 發佈，© 2026 teitai916，全文見 [`LICENSE`](LICENSE)。可自由使用、修改、再發佈，保留版權聲明即可。
腳本按「所見即所審」原則保持可讀、無壓縮／混淆程式碼，但**不保證**對任何招聘平台的解析結果正確——平台改版會導致解析失效，請自行核對匯入結果。

使用本技能投遞職位時，請自行確認職位真實性與個資披露範圍。

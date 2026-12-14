---
name: hk-ai-job-hunt
description: 香港 AI Solution 職位每週求職流水線。當使用者說「整理香港本週職缺」「更新職缺追蹤」「生成定制CV」「CV確認」「更新投遞狀態」「可投遞清單」「優先職缺」「解析求職郵件」「登記投遞確認郵件」「下架檢查」時使用。流程：把 JobsDB／LinkedIn 訂閱的求職郵件（.eml／.mbox／貼文）匯入並解析成職缺（只收錄發佈時間 30 天內；建築地產等行業的內部數字化／IT 崗位列為優先）→ 去重分類 → Excel 追蹤表 → 按 JD 深度定制英文 CV（CV 檔名一律「公司名-職位名_CV.docx」，中間檔「公司名-職位名.md」，由 scripts/cv_naming.py 統一計算，md 與 docx 一對一配對）→ 人工確認（CV 狀態：待生成→待確認→已確認）→ 使用者投遞後更新投遞狀態；投遞確認郵件（申請成功回執）直接解析登記為「已投遞」；每週收尾逐一訪問追蹤表的 JobsDB 連結做下架檢查（已下架 → 標識欄標「已下架」）。
---

# 香港 AI Solution 每週求職流水線

把每週求職動作標準化為七步，所有產出集中在 `output/hk-job-hunt/`。
觸發方式：說出意圖即自動載入本技能；亦可輸入斜槓命令 `/hk-ai-job-hunt` 手動呼叫。

## 前置依賴

- Python 3.10+；首次使用先安裝：`pip install openpyxl python-docx`
- 郵件解析腳本 `scripts/parse_emails.py` 只用標準庫，無需額外安裝
- **CV 檔名規範工具 `scripts/cv_naming.py`**（唯一真相來源）：計算合規檔名、檢查追蹤表合規性、批次改名。僅需標準庫；`--apply` 另需 openpyxl（PDF 內容比對需 `pypdf`，缺 pypdf 時只跳過 PDF 改名，不影響 docx／md）
- 個人基礎 CV 模板（英文底稿）：`references/base-cv-template.md`——香港求職 CV 以英文為準；第一次使用前，把個人資訊與經歷補齊
- 本技能為專案級技能（`.workbuddy/skills/`）；要跨專案使用，把整個資料夾複製到 `~/.workbuddy/skills/`
- Excel 產出亦可改用內建 xlsx 技能、CV 改用內建 workbuddy-docx 技能；腳本為確定性首選，兩者結果應一致
- 追蹤表有三個維度：**優先級**（優先／一般，建築地產等行業的內部數字化／IT 崗位為優先）、**CV 狀態**（待生成→待確認→已確認）與**投遞狀態**（未投遞→已投遞→…），各自獨立、互不覆寫；匯入後按「優先級→薪資段→公司」排序，優先職缺恆在最上方

## 步驟

### 1. 匯入訂閱郵件（職缺主要來源）

- **兩種郵件的區分**（解析前先判斷）：
  - **職缺訂閱郵件**（jobs alert / 職缺推薦）：內容是新職缺的 JD，用於「發現新職缺」，走後續的匯總／去重／追蹤表流程；
  - **投遞確認郵件**（如 JobsDB「Your application was successfully submitted」、LinkedIn「Your application was sent」）：內容是「你已投遞某職位」的回執，用於「登記已投遞」，直接對應到既有職缺並標記投遞狀態，**不走新職缺收錄流程**（見步驟 6）。
- **來源**：使用者已訂閱 JobsDB 與 LinkedIn 的相關職位，訂閱郵件寄到其 Gmail。本技能**不直接讀取 Gmail**——由使用者把訂閱郵件匯出後交給技能解析。
- **輸入形式**（任選其一）：
  - 一或多個 **`.eml` 檔**（Gmail「下載郵件」得來，最推薦，保留主旨／寄件人／接收時間等中繼資料）；
  - 一個 **`.mbox` 檔**（把一批郵件匯出為 mbox）；
  - 一個**資料夾**，內含多個 `.eml`／`.mbox`／純文字檔；
  - **JobsDB 儲存網頁（`.html`／`.htm`）**：瀏覽器打開 hk.jobsdb.com 推薦職缺頁後「另存新檔 → 網頁，僅 HTML」得來的檔案（含首頁推薦卡片）；
  - 直接把郵件文字**貼到對話**（技能會整理成同一結構）。
- **解析**：執行腳本把郵件批次轉成 `output/hk-job-hunt/jobs.json`：

```
python scripts/parse_emails.py <郵件檔或資料夾> -o output/hk-job-hunt/jobs.json
```

- 腳本支援三種郵件形態（對應上面的兩種郵件區分，外加單筆職缺郵件）：
  - **單筆職缺郵件**（jobs alert）：主旨即職位標題 → 解析成一筆；
  - **JobsDB「職缺推薦」推送**（job recommendations digest，主旨形如「<職位> [Very strong applicant] + N new jobs」）：一封郵件內含多個職缺，正文以「logo」行切分，逐筆提取標題／公司／匹配度標籤（Very strong / Strong applicant）／地點／薪資／要求 bullets／Recently posted／職缺連結；匹配度標籤會寫入該筆 `jd_requirements` 首條（`JobsDB match rating: …`）；正文只有 Recently posted、無明確日期時，`date_found` 以郵件接收日期回推；
  - **投遞確認郵件**（application submitted receipt）：腳本自動識別並跳過（印出提示），不走新職缺收錄流程，改按步驟 6.1 以 `--status` 登記已投遞。
- **JobsDB 儲存網頁（.html）的收錄規則**（2026-10-27 用戶指定）：
  - 只收錄帶**匹配度標籤**的推薦卡片（Very strong applicant／Strong applicant）；
    但**知名公司／上市公司免標籤收錄**（2026-10-27 用戶追加）：無標籤但公司命中
    `parse_emails.py` 內 `KNOWN_COMPANY_KEYWORDS` 白名單的卡片照樣收錄，
    優先級不強制、按行業規則自動推導；要補充知名公司時在白名單加關鍵詞；
  - **Saved jobs 區塊**（使用者自存職缺）**不收錄**；
  - 卡片無「Xd ago」發佈時間標記**照樣收錄**，`date_found` 以**網頁儲存日期**（檔案 mtime）回退；有標記則回推；
  - 帶匹配度標籤的職位一律**優先級＝優先**（腳本寫入 JSON `"priority": "優先"` 欄，`build_tracker.py` 支援 `priority` 覆蓋自動推導）；
  - 卡片**有薪資就取、沒有留空**（不猜）；多數首頁推薦卡片不含薪資，完整 JD 需打開連結補充。
- **公司層級去重**（2026-11-02 用戶指定）：**已向某公司投遞過任何職位的，該公司其餘新職位一律不再收錄**（用戶不想重複接觸同一雇主）；已適用：新鴻基、新世界、恒基、恒隆、信和。收錄前先查追蹤表該公司（或其關聯公司）是否已有「已投遞／已面試」紀錄，有則整家公司跳過。合併去重按 `build_tracker.py` 的 `company_key` 計算（已支援公司名含使用者加的中文標註，如「Hang Lung Properties Limited 恒隆」）。
- **使用者自訂狀態原樣保留**：追蹤表中使用者自設的投遞狀態（如「已面試」）、CV 狀態、Remark 等值不合併重置、不強制歸入受控詞彙；腳本只在缺值時補預設。
- 訂閱郵件中出現的職位**全部抓取**，不在此步做關鍵字過濾；是否與 AI 相關、是否在地域範圍內，交由下一步「匯總」逐筆判斷。
- 腳本會自動提取：來源平台（JobsDB／LinkedIn）、發佈日期、薪資、地點、連結、職位標題；digest 郵件的公司名從正文提取（單筆郵件若主旨含「職位 at 公司」亦會提取），**公司名與 JD 關鍵要求解析後仍建議逐筆檢查補齊**（郵件正文排版不一，digest 只含 2–4 條精簡要求，完整 JD 需打開連結或由使用者補充）。

### 2. 匯總本週職缺

- 來源：JobsDB、LinkedIn 的訂閱郵件（經上一步解析），或使用者貼上的搜尋結果、匯出檔、連結。
- **關鍵字**：以 AI（人工智慧）為核心關鍵字收錄，地域限香港；與 AI 無關的崗位不收錄。
- **發佈時效**：只收錄**發佈時間 30 天內**的職缺（以當下日期回推 30 天為界）；張貼超過 30 天的舊職缺直接剔除，不進 jobs.json。**發佈日期判斷優先取郵件正文標註的發佈日期，取不到再以郵件接收日期回推**；兩者都無法判斷的職缺不收錄。
- **目標畫像與優先級篩選**（匯總時逐筆判斷，決定追蹤表的「行業」與「優先級」兩欄）：
  - **優先**：建築、地產、物業管理、基建、工程等行業的公司，其**內部數字化轉型／IT 崗位**——即甲方企業內部的科技團隊（如地產商／發展商的 Digital & Technology 部門、港鐵的數據與科技團隊）；
  - **一般**：其他行業的 AI/IT 崗位；雇主為 IT 顧問、外包或系統整合商的職位（服務對象是誰不改變雇主行業，一律「一般」）；
  - 建築地產公司若招聘非數字化／IT 崗位（如租賃、銷售），不屬於本技能範圍，不要收錄。
- 行業與優先級由腳本按公司名＋職位／JD 關鍵詞自動判定；公司名看不出行業時（如控股公司），在 JSON 中加 `"industry": "建築地產"` 手動指定。
- 無論輸入是網頁文字、CSV 還是自然語言，都整理成 `output/hk-job-hunt/jobs.json`：

```json
[
  {
    "company": "HSBC",
    "title": "AI Solution Architect",
    "salary": "HK$45,000-60,000/月",
    "location": "中環",
    "visa": "",
    "url": "https://...",
    "jd_requirements": ["設計企業級 AI/ML 方案架構", "熟悉 LLM/RAG 與 AWS/Azure"],
    "source": "JobsDB",
    "date_found": "2026-10-20"
  }
]
```

- 薪資保留原文；沒寫就留空字串，不要猜。簽證贊助沒寫就留空。
- `date_found` 填職缺的**發佈日期**（YYYY-MM-DD）；「30 天內」時效規則以這個字段判斷——發現當天的舊職缺不因發現時間新而收錄，發佈日期無法判斷的職缺不收錄。
- **屏蔽收費投遞型網站**：凡來源為「收費投遞型求職網站」——即不付費就無法看／投遞職位、或抓取第三方舊職位再收費的平台（如 beBee、JobLeads）——整筆剔除，不收錄、不進追蹤表。腳本 `build_tracker.py` 已內建黑名單（`BLOCKED_SOURCE_KEYWORDS`／`BLOCKED_DOMAINS`），依 `source` 欄位或 `url` 域名比對，命中即屏蔽並在輸出中提示；要新增屏蔽網站時，把域名或來源關鍵字加進對應清單即可。匯總時若看到來源為這類網站，直接在 jobs.json 剔除或改為「用戶提供 JD 文本」後再走正規管道投遞。

### 3. 去重與分類

- 去重鍵：公司正規化名＋職位正規化名（忽略大小寫、空格及 Limited／Ltd／有限公司 等後綴）；同一職位在 JobsDB 和 LinkedIn 重複出現只保留一筆，來源欄合併（如 `JobsDB+LinkedIn`）。
- 職位族：AI/ML Engineer、Solution Architect、Solution Consultant、Data Scientist、MLOps/Platform Engineer、Data Engineer、Product Manager (AI)、Researcher、其他。
- 行業：按雇主公司名分桶（建築地產／金融／醫療保健／能源公用／科技互聯網／零售消費／物流運輸／政府公營／教育／專業服務／其他）；建築地產桶含物業管理、基建、工程、REITs 等行業。
- 優先級：行業＝建築地產 且 崗位屬內部數字化／IT → 優先；其餘 → 一般。JSON 中可用 `"priority": "優先"` 手動覆蓋（JobsDB 儲存網頁中帶 Very strong／Strong applicant 匹配度標籤的職位由腳本自動如此標記）。
- 薪資段（HKD 月薪，取範圍中位數；年薪自動換算）：<30k、30-45k、45-60k、60k+、未註明。

### 4. 輸出／更新 Excel 追蹤表

執行：

```
python scripts/build_tracker.py output/hk-job-hunt/jobs.json -o output/hk-job-hunt/job-tracker.xlsx
```

- 追蹤表已存在時為合併更新：舊列的「CV 狀態／CV 檔案／投遞狀態／投遞日期／更新日期」一律保留（使用者在 Excel 裡手動改的值不會被覆蓋），只補空白欄位；**既有列的「更新日期」不因匯入合併而改動**（2026-11-06 用戶指定，該欄只反映真實的狀態變動與新增）。
- **批次回填時必須逐筆序列執行**（一條命令跑完再跑下一條）：多個 `build_tracker.py` 進程同時讀寫同一個 xlsx 會交錯寫入、損壞 zip（2026-10-25 踩坑，靠原始位元組解析雙寫入流才救回 40 行資料）。
- 欄位：公司、職位、優先級、職位族、行業、薪資、薪資段、地點、簽證贊助、來源、連結、JD 關鍵要求、CV 狀態、CV 檔案、投遞狀態、標識、投遞日期、更新日期。
- **「標識」欄（2026-11-03 用戶指定）**：位於「投遞狀態」右側，由使用者自由標註（Excel 直接填，或 `--mark "公司|職位|標識文字"`，第三段留空即清除）。標註含**不考慮／忽略／不投**等排除關鍵字（`build_tracker.py` 的 `EXCLUDE_MARKERS`）即視為**使用者不準備投遞此職缺**：自動從 pending／priority／unconfirmed／cv-todo 等清單剔除，不再生成 CV、不進入投遞環節；標註會在表中灰底顯示，其他標註文字原樣保留、不影響流程。可用 `--query excluded` 列出全部排除職缺。**「已下架」（2026-11-11 用戶指定）**：由步驟 7 下架檢查自動標註，同屬排除標識。
- **招聘／猎頭公司自動標註（2026-11-03 用戶指定）**：人才招聘服務、猎頭、人力派遣類公司發布的職缺，匯入時自動在「標識」欄標「暫不」（不算投遞對象）。判定靠公司名關鍵字（recruit／staffing／headhunt／人才等）＋已知獵頭清單（`KNOWN_RECRUITER_COMPANIES`：Ambition、Robert Walters、TEKsystems、PERSOL、Seamatch、Venturenix、Pinpoint Asia 等）；發現新獵頭時加入該清單。既有列由使用者指示時批量補標。
- **使用者可自行在追蹤表加欄或調整欄序**（例如 `Remark` 備註欄、「投遞狀態」移到 D 欄）：腳本讀取按欄名取值不受欄序影響；寫回時偵測既有表頭——若為同一組欄位的重新排列，**照使用者自訂的欄序輸出**，不強制內建順序；額外欄位與其內容原樣保留，不會因合併更新而遺失。
- 新職位匯入時預設：優先級按規則推導、CV 狀態=待生成、投遞狀態=未投遞。
- **寫入前先確認檔案未被鎖定**：若追蹤表正被 Excel／WPS 開啟，`wb.save` 會拋 `PermissionError`；此時**不可硬寫或覆蓋**，應請使用者關閉該檔後再重跑（目錄可寫但檔案被獨佔鎖定時，`os.replace` 也會被拒）。

### 5. 按 JD 定制 CV（每個職位一份，核心步驟）

這一步不是改檔名，是針對 JD 重新組織 CV 內容，讓篩選者與 ATS 一眼看到匹配。

> **檔名硬性規定**：每份 CV 一律命名為 `<公司>-<職位>_CV.docx`（中間 md 為 `<公司>-<職位>.md`），中間檔與正式檔一對一配對。新增職位時**直接照新規則產出**，不要沿用任何舊式命名；命名用 `scripts/cv_naming.py` 計算，不要手拼。詳見 5.4 節。

#### 5.1 讀懂 JD

讀取該職位 JD（追蹤表「JD 關鍵要求」欄或原始貼文），先列出四張清單：

- **硬性要求**：學歷、年資、必須具備的技能／證照——缺一不可的項；
- **核心職責**：這個岗位每天做什麼——CV 的經歷要能回應；
- **關鍵詞**：重複出現的技術、工具、方法論、領域詞——ATS 關鍵字篩選與人工快掃都靠它們；
- **公司背景**：行業、規模、文化線索——影響摘要的措辭與側重。

#### 5.2 匹配度對照

把 JD 要求與 `references/base-cv-template.md` 逐項對照，分三類處理：

| 類別 | 含義 | 處理方式 |
|---|---|---|
| 直接命中 | CV 已有對應內容 | 保留並提前，用 JD 的語言重新表述 |
| 可改寫 | 相關但不完全對應 | 換措辭、換重點，凸顯與 JD 的關聯 |
| 缺失 | JD 要求但 CV 沒有 | **不編造**；從相關經歷就近遷移合理對應，或留白 |

#### 5.3 改寫規則

- **語言：CV 全文以英文撰寫**（香港求職慣例——香港簡歷應為英文）；結構標題、tagline、摘要、技能、經歷全部英文，僅證書的中文原名可括注保留；
- 專業摘要前兩行嵌入 JD 領域關鍵詞，直接回應岗位核心職責；
- 核心技能按 JD 強調度重排，JD 明確要求的前三項放最前；
- 經歷 bullet 用 JD 語言重寫：動詞開頭、保留真實成果數字，不編造；
- 專業證書與課程把與 JD 相關的提前，無關的可刪；
- 刪除與本職位明顯無關的內容，全文控制在一至兩頁；
- 移除模板中的使用說明與「（填寫）」佔位提示。

#### 5.4 生成與回填

**CV 檔名規範（硬性規定，一律遵守）**

所有正式 CV 與中間檔一律用 **`<公司>-<職位>`** 前綴命名，公司名放前面方便識別；同名職位不再需要追加公司後綴。

| 檔案種類 | 檔名 | 位置 |
|---|---|---|
| 定制 CV 中間 Markdown | `<公司>-<職位>.md` | `output/hk-job-hunt/cv-tailored/` |
| 正式 CV（docx） | `<公司>-<職位>_CV.docx` | `output/hk-job-hunt/cv/` |
| 正式 CV 的 PDF 匯出 | `<公司>-<職位>_CV.pdf` | `output/hk-job-hunt/cv-pdf/` |

- **不變量**：md 檔名 = docx 檔名去掉「_CV」，兩者一對一配對；不可出現有 docx 沒 md（或反之）的情況。
- 公司名過長時用公認簡稱（如 Industrial and Commercial Bank of China (Asia) → `ICBCAsia`）；職位名去掉空格與 `, / | & - – .` 等分隔符。
- **命名不是靠手拼**，一律用 `scripts/cv_naming.py` 計算（唯一真相來源）：

```
python scripts/cv_naming.py "<公司>" "<職位>"     # 印出 docx／md／pdf 三個檔名
```

**生成流程**

1. 定制版 Markdown 存到 `output/hk-job-hunt/cv-tailored/`（檔名可先用任意暫存名，轉換時會自動改名）；
2. 執行轉換，**用 `--company`／`--title` 讓腳本自動依規範命名**（md 會一併改名，保持配對不變量）：

```
python scripts/build_cv.py output/hk-job-hunt/cv-tailored/<暫存名>.md --company "<公司>" --title "<職位>" --root output/hk-job-hunt
```

輸出 `output/hk-job-hunt/cv/<公司>-<職位>_CV.docx`。若要指定路徑，仍可用舊的 `-o` 參數。

**PDF 匯出**（有安裝 MS Word 時，用 COM 自動化最穩定）：

```
python -c "
import os, win32com.client as w
src=os.path.abspath('output/hk-job-hunt/cv/<公司>-<職位>_CV.docx')
dst=os.path.abspath('output/hk-job-hunt/cv-pdf/<公司>-<職位>_CV.pdf')
app=w.Dispatch('Word.Application'); app.Visible=False; app.DisplayAlerts=0
try:
    doc=app.Documents.Open(src, ReadOnly=True); doc.SaveAs(dst, FileFormat=17); doc.Close(False)
finally:
    app.Quit()
print('PDF exported:', dst)
"
```

（需 `pip install pywin32`；PDF 檔名同樣依「公司-職位_CV」規則。PDF 產出後 `cv-pdf/` 內的檔名仍可用 `cv_naming.py --apply` 統一校正。）

3. **回填 CV 檔案並把 CV 狀態設為「待確認」**——第四段省略即可，腳本會依追蹤表該筆的公司／職位自動帶出合規檔名：

```
python scripts/build_tracker.py --cv-status "<公司>|<職位>|待確認" -o output/hk-job-hunt/job-tracker.xlsx
```

**命名合規檢查與批次改名**

```
python scripts/cv_naming.py --check output/hk-job-hunt/job-tracker.xlsx        # 檢查哪些 CV 檔名不合規
python scripts/cv_naming.py --apply output/hk-job-hunt/job-tracker.xlsx --root output/hk-job-hunt
python scripts/build_tracker.py --rename-cvs -o output/hk-job-hunt/job-tracker.xlsx --root output/hk-job-hunt
```

- `--apply`／`--rename-cvs` 會同時改名 `cv/*.docx`、`cv-tailored/*.md`、`cv-pdf/*.pdf`，並回填追蹤表「CV 檔案」欄。
- **只改「CV 檔案」欄；CV 狀態、投遞狀態、投遞日期完全不動。**
- 批次操作必須**單一進程**完成（腳本已內建為單一 workbook 開啟→修改→儲存流程），**不可並行執行多個實例**，否則會交錯寫入損壞 xlsx（2026-10-25 踩坑）。
- `cv-pdf/` 內的 PDF 以**文字內容比對**對應到 docx（檔名可能不規則），不是靠檔名；已存在同內容檔案時保留既有檔並跳過。
- `cv-archive/` 存放已被取代或歷史版本的 CV，不參與改名。

#### 5.5 人工確認（必經環節，不可跳過）

- 生成後必須停下來，向使用者匯報**改動摘要**：改了哪些區塊（摘要／技能／經歷／證書）、每處改動對應 JD 的哪條要求、「可改寫」類的取捨與「缺失」類的處理方式。
- 等使用者明確確認（例如「CV 確認 OK」）後，才執行：

```
python scripts/build_tracker.py --cv-status "<公司>|<職位>|已確認" -o output/hk-job-hunt/job-tracker.xlsx
```

- 使用者要求修改 → 改完重新生成、重新設為「待確認」，再等確認。
- **只有 CV 狀態＝已確認的 CV 才進入投遞環節。** 腳本另有第二道防線：標記「已投遞」時若 CV 未確認會發出警告。

### 6. 投遞（只投「已確認 × 未投遞」）

- 先看優先職缺清單（本週主打目標）：

```
python scripts/build_tracker.py --query priority -o output/hk-job-hunt/job-tracker.xlsx
```

優先職缺中若本週為空，再考慮一般職缺。

- 隨時列出可投遞清單：

```
python scripts/build_tracker.py --query pending -o output/hk-job-hunt/job-tracker.xlsx
```

標識欄被標註「不考慮／忽略」等的職缺不會出現在本清單（也不進入 CV 生成與優先清單）。

- 投遞動作由使用者本人在瀏覽器完成（JobsDB／LinkedIn／公司官網，自行登錄）；技能只做準備與記錄，不自動提交申請。
- 使用者回報「已投遞 <公司> <職位>」時執行：

```
python scripts/build_tracker.py --status "<公司>|<職位>|已投遞" -o output/hk-job-hunt/job-tracker.xlsx
```

第四段可帶日期（如 `2026-10-21`），省略則取今天；**「投遞日期」只補空值**——使用者手動在 Excel 填的日期不會被覆寫（2026-11-06 用戶指定），要改日期直接改 Excel。

#### 6.1 登記投遞確認郵件（自動回執 → 標記已投遞）

- **觸發**：使用者把「投遞確認郵件」（JobsDB／LinkedIn 的申請成功回執，.eml／.mbox／貼文）交給技能，說「登記到追蹤表／這些是我已投遞的」。
- **解析**：從每封回執提取三要素——**公司名**、**職位標題**、**投遞日期**（郵件 Date 或正文「Applied on」）。JobsDB 回執格式固定：「Your application for <職位> was successfully submitted to <公司>」。
- **匹配與登記**（逐筆處理）：
  - 若公司＋職位已在追蹤表 → 直接標記「已投遞」＋投遞日期（`--status`）；
  - 若公司已在表但**職位標題與表內不同**（如回執寫「AI Transformation Lead」、表內「AI Strategy and Governance Lead」）→ 向使用者確認以哪個標題為準，改標題後**繼承原有 CV／投遞狀態**（標題是去重鍵，改鍵會造成重複行，須先繼承再刪舊行）；
  - 若公司＋職位**都不在表**（使用者用通用簡歷直接投的新職缺）→ 新增一筆（source=JobsDB／LinkedIn、date_found=投遞日、CV 狀態=待生成、投遞狀態=已投遞、投遞日期=當日）。**這類新職缺的 CV 是否補做由使用者決定，不自動生成**。
- **注意**：投遞確認郵件**不套用**「30 天內發佈」與「屏蔽收費網站」等收錄規則——那是「發現新職缺」的門檻，已投遞的事實照實登記。

### 7. 下架檢查（每週收尾的最後一步）

逐一訪問追蹤表中 JobsDB 職缺連結；頁面顯示「This job is no longer advertised」等下架提示的，在「標識」欄標「已下架」：

```
python scripts/build_tracker.py --check-expired -o output/hk-job-hunt/job-tracker.xlsx
```

- **判定訊號（2026-11-11 實測驗證）**：JobsDB 已下架職缺頁仍回 HTTP 200，但正文含 "This job is no longer advertised"（在架頁 0 次出現）；**不可用 "Expired" 字串判斷**——它在架／下架兩種頁面的 JS bundle 都會出現，必誤判。
- 只查 JobsDB 連結；其他來源（LinkedIn 等）不在此步範圍。
- 標識已含「已下架」的列自動跳過（重跑不重複查）；標識為空或「暫不」→ 直接標「已下架」；有使用者其他手動標註 → 不覆寫、只提示。
- 網路失敗／逾時的筆數**不標記**（避免誤判），下一輪再查。
- 「已下架」屬排除標識：該職缺自動從 pending／priority／unconfirmed／cv-todo 清單剔除，不再生成 CV。
- 全表約 170 筆時執行約 5–6 分鐘（每筆間隔 0.8s 禮貌抓取）；測試時用 `--limit N` 只查前 N 筆。
- **測試必須在臨時副本上跑**（同其他寫入指令，見踩坑記錄）。

### 8. 收尾

- 匯報：本週新增幾筆、去重幾筆、各薪資段分佈、優先級分佈（優先／一般各幾筆，優先職缺逐一點名）、CV 狀態分佈（待生成／待確認／已確認各幾份）、目前可投遞清單、下架檢查結果（新標幾筆已下架）。
- 把本週摘要追加到專案工作日誌 `.workbuddy/memory/<今天日期>.md`，一行即可：新增／去重／優先級分佈／各 CV 狀態數／可投遞數。

## 輸出結構

```
output/hk-job-hunt/
├── jobs.json          # 本週原始職缺（結構化；由 parse_emails.py 或人工整理生成）
├── job-tracker.xlsx   # 追蹤表（唯一真相來源）
├── cv-tailored/       # 定制 CV 的中間 Markdown：<公司>-<職位>.md
├── cv/                # 正式 CV docx：<公司>-<職位>_CV.docx
├── cv-pdf/            # 正式 CV 的 PDF 匯出：<公司>-<職位>_CV.pdf
└── cv-archive/        # 已被取代／歷史版本的 CV（不參與改名）
```

**檔名一律是 `<公司>-<職位>` 前綴**（詳見 5.4 節；由 `scripts/cv_naming.py` 統一計算，不可手拼）。

## 邊界

- 只準備到「待投遞」為止，不代替使用者提交申請。
- **不索取、不儲存任何平台賬號密碼**；若使用者談及 JobsDB 自動投遞或主動提供賬號密碼：拒絕接收密碼，說明風險（對話與日誌會留存明文、純文字儲存等於永久洩漏、平台條款禁止自動化存取且有凍結賬號風險），並以本技能的手動投遞流程（`--query pending` ＋ 使用者 30 秒／份親投）作為替代方案。
- CV 未經使用者明確確認，不得標記「已確認」，不得進入投遞環節。
- 不編造 JD 沒有的要求、不編造經歷與數字；職缺資訊以使用者提供的內容為準。
- 不把身份證號等敏感個人資訊寫進任何產出。

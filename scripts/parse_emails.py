#!/usr/bin/env python3
"""hk-ai-job-hunt 技能：訂閱職缺郵件／JobsDB 儲存網頁解析器。

把 JobsDB／LinkedIn 的職缺訂閱郵件（.eml／.mbox／純文字檔）或
JobsDB 儲存的推薦職缺網頁（.html）批次解析成
output/hk-job-hunt/jobs.json，供 build_tracker.py 匯入。

輸入
  - 單一 .eml 檔
  - 一個 .mbox 檔（含多封郵件）
  - 一個資料夾（遞迴讀取其中所有 .eml／.mbox／.txt／.md 檔）
  - 純文字檔（把郵件內容直接貼上存檔亦可）
  - JobsDB 儲存網頁（.html／.htm，瀏覽器「另存新檔→網頁，僅 HTML」
    儲存的推薦職缺頁，如 hk.jobsdb.com 首頁推薦卡片頁）

支援的郵件形態（對應 SKILL.md 步驟 1 的兩種郵件區分）
  1. 單筆職缺郵件（jobs alert）：主旨即職位標題 → 解析成一筆；
  2. JobsDB「職缺推薦」推送（job recommendations digest）：
     一封郵件內含多個職缺（標題／公司／匹配度標籤／地點／薪資／要求
     bullets／Recently posted／連結）→ 逐筆解析成多筆職缺；
  3. 投遞確認郵件（application submitted receipt）：
     內容是「你已投遞某職位」的回執 → 識別後跳過，不走新職缺收錄流程
     （按 SKILL.md 步驟 6.1 以 --status 登記已投遞）。

輸出欄位（與 jobs.json 結構一致）：
  company / title / salary / location / visa / url /
  jd_requirements（list）/ source（JobsDB／LinkedIn）/
  date_found（YYYY-MM-DD，職缺發佈日期）

發佈日期判斷規則（與 SKILL.md 一致）：
  1. 優先取郵件正文內明確標註的「發佈日期／Posted／Date posted」等字樣；
  2. 取不到再以郵件接收日期（Date 標頭）回推；
  3. 兩者都取不到，date_found 留空（匯入時由 build_tracker 依 30 天時效規則處理）。

digest 郵件的發佈日期：正文只有「Recently posted」而無明確日期，
依規則 2 以郵件接收日期回推。

JobsDB 儲存網頁（.html）的收錄規則（2026-10-27 用戶指定）：
  1. 只收錄帶匹配度標籤的卡片（Very strong applicant／Strong applicant）；
  2. Saved jobs 區塊（savedJobLink）不收錄；
  3. 卡片無「Xd ago」發佈時間標記也照樣收錄，date_found 以網頁儲存日期
    （檔案 mtime）回退；
  4. 帶匹配度標籤的職位一律 priority=優先（寫入 JSON 的 "priority" 欄，
    由 build_tracker.py 的 priority 覆蓋機制落表）；
  5. 卡片有薪資就取，沒有留空（不猜）；多數首頁推薦卡片不含薪資，
     完整 JD 與薪資需打開連結補充；
  6. 無匹配度標籤但公司為知名公司／上市公司（命中 KNOWN_COMPANY_KEYWORDS
     白名單）的卡片照樣收錄，優先級不強制、按行業規則自動推導；
     日後要補充知名公司時在白名單加關鍵詞即可。

用法
  python parse_emails.py 訂閱郵件資料夾 -o output/hk-job-hunt/jobs.json
  python parse_emails.py job-alert.eml -o output/hk-job-hunt/jobs.json
  python parse_emails.py inbox.mbox -o output/hk-job-hunt/jobs.json
  python parse_emails.py jobsdb-homepage.html -o output/hk-job-hunt/jobs.json

依賴：純標準庫，無需 pip 安裝。
"""
from __future__ import annotations

import argparse
import email
import email.policy
import html as html_lib
import mailbox
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

# 可接受的郵件／文字檔副檔名
FILE_EXTS = {".eml", ".mbox", ".txt", ".md", ".text"}
# JobsDB 儲存網頁副檔名
HTML_EXTS = {".html", ".htm"}

# 匹配度標籤 → data-automation 標記名（值為呈現給用戶的標籤文字）
RATING_BADGES = [
    ("veryTopApplicantBadge", "Very strong applicant"),
    ("topApplicantBadge", "Strong applicant"),
]

# 知名公司／上市公司關鍵詞白名單（2026-10-27 用戶指定規則 6）：
# JobsDB 儲存網頁中，無匹配度標籤但公司命中白名單的卡片照樣收錄
# （優先級不強制，仍按行業規則自動推導；日後要補充知名公司時在此加關鍵詞，
#   匹配方式：正規化公司名含關鍵詞即命中，建議用可靠片段、避免 2-3 字母短縮寫）
KNOWN_COMPANY_KEYWORDS = [
    # 香港：金融
    "hsbc", "hang seng bank", "bank of china", "bank of east asia",
    "dah sing bank", "chong hing bank", "shanghai commercial bank",
    "public bank", "dbs bank", "standard chartered", "citibank",
    "jpmorgan", "morgan stanley", "goldman sachs", "ubs",
    "bnp paribas", "societe generale", "state street", "northern trust",
    "blackrock", "aia", "manulife", "prudential", "axa",
    "zurich", "generali", "sun hung kai financial",
    # 香港：地產／基建／公用／交通
    "mtr corporation", "mass transit railway", "airport authority",
    "ngong ping 360", "sun hung kai properties", "new world development",
    "henderson land", "sino land", "wharf", "wheelock",
    "swire", "jardine", "kerry properties", "great eagle", "link reit",
    "cheung kong", "ck asset", "hong kong and china gas", "towngas",
    "clp power", "clp holdings", "hongkong electric",
    # 香港：電訊／科技／公營
    "pccw", "hong kong telecommunications", "hkt trust", "smartone",
    "china mobile", "china telecom", "china unicom", "citic telecom",
    "hutchison telecommunications", "hong kong productivity",
    "vocational training council", "applied science and technology research",
    "astri", "cyberport", "hong kong science park",
    "independent commission against corruption",
    "hong kong monetary authority",
    # 內地／國際科技大廠
    "huawei", "alibaba", "tencent", "baidu", "bytedance", "xiaomi",
    "lenovo", "samsung", "sony", "panasonic", "hitachi", "fujitsu",
    "toshiba", "ricoh", "canon", "epson", "mitsubishi", "konica minolta",
    "microsoft", "google", "amazon", "apple", "oracle", "ibm",
    "dell", "hewlett", "cisco", "intel", "nvidia", "openai",
    "tesla", "siemens", "philips",
    # 諮詢／專業服務
    "accenture", "deloitte", "pricewaterhousecoopers", "pwc",
    "kpmg", "ernst & young", "ernst and young",
    # 物流／運輸／消費／其他知名
    "yusen logistics", "nippon yusen", "maersk", "dhl", "fedex", "ups parcel",
    "cathay pacific", "tech data", "jebsen", "dah chong hong",
    "kerry logistics", "sf express",
]

# 來源平台判定關鍵字（出現於主旨／寄件人／正文首段時）
SOURCE_MARKERS = [
    ("LinkedIn", ["linkedin", "jobs you may", "linkedin job"]),
    ("JobsDB", ["jobsdb", "job alert", "職位", "職缺", "jobs db"]),
]

# 發佈日期在郵件正文中的標註關鍵字（依序比對，取第一個命中）
POSTED_DATE_PATTERNS = [
    r"(?:posted|date posted|posted on|發佈|发布|刊登|張貼|published)[\s:：]*"
    r"(?P<d>\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})",
    r"(?P<d>\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})",
]

# 職缺連結樣式（提取 url；抓不到就留空）
URL_RE = re.compile(r"https?://[^\s\)\]\"<>]+", re.IGNORECASE)

# 薪資樣式（HK$ 或 月薪／年薪 標註；保留原文，抓不到就留空）
SALARY_RE = re.compile(
    r"(?:(?:HK\s*\$|HKD|月薪|年薪|每月|每年)[^\n]{0,60}?\d[\d,]*"
    r"|salary\s*[:\-]?\s*([^\n]{0,60}?\d[\d,]*))",
    re.IGNORECASE,
)

# 地點樣式（香港常見地區／區域）
LOCATION_RE = re.compile(
    r"(?:地點|位置|location)[\s:：]*([^\n，。,]{1,30})", re.IGNORECASE
)

# ---------------------------------------------------------------------------
# JobsDB「職缺推薦」推送（job recommendations digest）專用規則
# 一封郵件含多個職缺，正文以獨立「logo」行切分，每個區塊結構：
#   [圖片追蹤 URL]
#   <職位標題>
#   <公司名>
#   [匹配度標籤：Very strong applicant / Strong applicant]
#   [地點]
#   [薪資：$60,000 – $90,000 per month]
#   [ * 要求 bullet 1
#     * 要求 bullet 2（過長會換行續行）]
#   [Recently posted]
#   [職缺追蹤 URL]
# ---------------------------------------------------------------------------

# 匹配度標籤（JobsDB 對登入用戶的匹配評級）
MATCH_LABEL_RE = re.compile(r"^(?:very\s+)?strong\s+applicant$", re.IGNORECASE)
# 「Recently posted」發佈標記（無明確日期）
RECENTLY_POSTED_RE = re.compile(r"^recently\s+posted$", re.IGNORECASE)
# digest 薪資行（HK$／$ 區間 + per month/year/annum/hour）
DIGEST_SALARY_RE = re.compile(
    r"^(?:HK\$|HKD|\$)?\s*[\d,]+\s*(?:–|—|-|to)\s*(?:HK\$|HKD|\$)?\s*[\d,]+"
    r".*per\s*(?:month|year|annum|hour)",
    re.IGNORECASE,
)
# 投遞確認郵件特徵（回執，不走新職缺收錄流程）
RECEIPT_RE = re.compile(
    r"your application (?:for .+?)?\s*was\s+(?:successfully\s+)?(?:submitted|sent)",
    re.IGNORECASE,
)
# 推送郵件頁腳標記行（最後一個職缺區塊會黏到頁腳，需先截斷）
DIGEST_FOOTER_RE = re.compile(
    r"^(?:view more jobs|these recommendations|rate your recent employer"
    r"|was this email useful|download jobsdb app|edit frequency|unsubscribe"
    r"|privacy|contact\s+us|this email was sent to you)",
    re.IGNORECASE,
)


def is_application_receipt(text: str) -> bool:
    """判斷是否為投遞確認郵件（申請成功回執）。"""
    return bool(RECEIPT_RE.search(text))


def is_jobsdb_digest(text: str) -> bool:
    """判斷是否為 JobsDB「職缺推薦」多職缺推送郵件。

    特徵：正文含「recommendation」字樣且出現 2 個以上「logo」區塊標記。
    單筆職缺郵件與投遞確認郵件（含 Similar jobs 附欄）都不會命中。
    """
    low = text.lower()
    if "recommendation" not in low:
        return False
    logo_count = sum(1 for l in text.splitlines() if l.strip() == "logo")
    return logo_count >= 2


def _is_url_line(line: str) -> bool:
    s = line.strip()
    return s.startswith("http") or (s.startswith("[") and "http" in s)


def _split_digest_chunks(text: str) -> list:
    """以獨立「logo」行切分推送正文；第一個 logo 之前的郵件頭丟棄。"""
    chunks, current = [], None
    for raw in text.splitlines():
        if raw.strip() == "logo":
            if current is not None:
                chunks.append(current)
            current = []
        elif current is not None:
            current.append(raw)
    if current is not None:
        chunks.append(current)
    return chunks


def _parse_digest_chunk(chunk: list, receive_date: str | None) -> dict | None:
    """解析推送郵件中的單個職缺區塊；結構不完整時回傳 None。"""
    # 最後一個區塊會黏到郵件頁腳（View more jobs／Unsubscribe 等），先截斷
    for i, raw in enumerate(chunk):
        if DIGEST_FOOTER_RE.match(raw.strip()):
            chunk = chunk[:i]
            break
    url_lines = [l.strip().strip("[]") for l in chunk if _is_url_line(l)]
    lines = [l for l in chunk if l.strip() and not _is_url_line(l)]
    if len(lines) < 2:
        return None
    title = lines[0].strip()
    company = lines[1].strip()
    match_label = ""
    salary = ""
    location = ""
    posted = False
    bullets: list[str] = []
    for raw in lines[2:]:
        t = raw.strip()
        if MATCH_LABEL_RE.match(t):
            match_label = t
        elif RECENTLY_POSTED_RE.match(t):
            posted = True
        elif raw.lstrip().startswith("*"):
            bullets.append(raw.lstrip()[1:].strip())
        elif raw[:1] in (" ", "\t") and bullets:
            bullets[-1] = f"{bullets[-1]} {t}"  # bullet 換行續行併回上一條
        elif DIGEST_SALARY_RE.match(t):
            salary = t
        elif not location:
            location = t
        # 其餘無法識別的行忽略
    if not title or not company:
        return None
    job_url = url_lines[-1] if url_lines else ""
    reqs = ([f"JobsDB match rating: {match_label}"] if match_label else []) + bullets
    return {
        "company": company,
        "title": title,
        "salary": salary,
        "location": location,
        "visa": "",
        "url": job_url,
        "jd_requirements": reqs,
        "source": "JobsDB",
        # digest 只有 Recently posted、無明確日期 → 依規則 2 取郵件接收日期
        "date_found": receive_date or "",
        "_posted_marker": posted,
    }


def parse_jobsdb_digest(text: str, receive_date: str | None) -> list:
    """把 JobsDB 職缺推薦推送解析成職缺 dict 清單（一封多筆）。"""
    jobs = []
    for chunk in _split_digest_chunks(text):
        job = _parse_digest_chunk(chunk, receive_date)
        if job:
            jobs.append(job)
    return jobs


def parse_date_token(token: str) -> str | None:
    """把多種日期格式正規化成 YYYY-MM-DD，無法判斷時回傳 None。"""
    token = token.strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d",
                "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y",
                "%d-%m-%y", "%d/%m/%y", "%d.%m.%y"):
        try:
            return datetime.strptime(token, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def extract_posted_date(text: str) -> str | None:
    """在正文中尋找職缺發佈日期，找不到回傳 None。"""
    for pat in POSTED_DATE_PATTERNS:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            d = parse_date_token(m.group("d"))
            if d:
                return d
    return None


def detect_source(text: str) -> str:
    """依關鍵字判斷來源平台，預設「JobsDB」。"""
    low = text.lower()
    for name, markers in SOURCE_MARKERS:
        if any(k in low for k in markers):
            return name
    return "JobsDB"


def clean_text(raw: str) -> str:
    """把 HTML 實體、多餘空白粗略清理，供正則比對。"""
    t = re.sub(r"<[^>]+>", " ", raw)
    t = t.replace("&nbsp;", " ").replace("&amp;", "&")
    t = re.sub(r"[ \t\r]+", " ", t)
    t = re.sub(r"\n\s*\n+", "\n", t)
    return t


def parse_email_body(msg) -> str:
    """抽取郵件純文字正文（優先 text/plain，缺則 html）。"""
    if msg.is_multipart():
        html = ""
        for part in msg.walk():
            ctype = part.get_content_type()
            if ctype == "text/plain":
                payload = part.get_payload(decode=True)
                if payload:
                    return clean_text(payload.decode(part.get_content_charset() or "utf-8",
                                                    errors="replace"))
            if ctype == "text/html" and not html:
                payload = part.get_payload(decode=True)
                if payload:
                    html = payload.decode(part.get_content_charset() or "utf-8",
                                          errors="replace")
        return clean_text(html)
    payload = msg.get_payload(decode=True)
    if not payload:
        return ""
    return clean_text(payload.decode(msg.get_content_charset() or "utf-8", errors="replace"))


def extract_url(body: str) -> str:
    m = URL_RE.search(body)
    return m.group(0) if m else ""


def extract_salary(body: str) -> str:
    m = SALARY_RE.search(body)
    if not m:
        return ""
    return (m.group(1) or m.group(0)).strip()


def extract_location(body: str) -> str:
    m = LOCATION_RE.search(body)
    return m.group(1).strip() if m else ""


def title_from_subject(subject: str) -> str:
    """從郵件主旨剝掉平台前綴／裝飾，還原職位標題。"""
    s = subject or ""
    s = re.sub(r"^\s*(?:\[[^\]]*\]|re:|fw:|fwd:)\s*", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"\s*[-–—]\s*(jobsdb|linkedin).*$", "", s, flags=re.IGNORECASE)
    return s.strip()


def company_from_subject(subject: str) -> str:
    """從主旨「職位 at 公司」模式提取公司名，抓不到回傳空字串。"""
    m = re.search(r"\b(?:at|@)\s+([A-Za-z0-9&.\-\s]{2,40})$", (subject or "").strip(),
                  re.IGNORECASE)
    return m.group(1).strip() if m else ""


def email_to_job(msg, source: str, receive_date: str | None) -> dict | None:
    """把一封單筆職缺郵件轉成一筆職缺 dict；內容不足以判定為職缺時回傳 None。"""
    subject = msg.get("Subject", "") or ""
    body = parse_email_body(msg)
    if not subject and not body:
        return None
    title = title_from_subject(subject)
    if not title or len(title) < 3:
        title = subject.strip()
    # 主旨含「at 公司」時，把公司名剝離職位標題
    company = company_from_subject(subject)
    if company:
        title = re.sub(rf"\s+(?:at|@)\s+{re.escape(company)}\s*$", "", title,
                       flags=re.IGNORECASE).strip()
    text = f"{subject}\n{body}"
    src = source or detect_source(text)
    date_found = extract_posted_date(text) or receive_date or ""
    # 判斷是否為職缺郵件：至少要有公司或職位資訊
    if not title and not body.strip():
        return None
    return {
        "company": company,     # 主旨「at 公司」能抓到就填，否則留空待人工補齊
        "title": title,
        "salary": extract_salary(text),
        "location": extract_location(text),
        "visa": "",
        "url": extract_url(body),
        "jd_requirements": [],   # JD 全文由使用者貼上或後續補齊
        "source": src,
        "date_found": date_found,
    }


def email_to_jobs(msg, source: str, receive_date: str | None) -> tuple:
    """把一封郵件解析成職缺清單。

    回傳 (jobs, kind)；kind 為 "digest"／"single"／"receipt"／"empty"。
    - digest：JobsDB 職缺推薦推送，一封多筆；
    - single：單筆職缺郵件；
    - receipt：投遞確認郵件（回傳空清單，呼叫端應跳過並提示走步驟 6.1）；
    - empty：無內容。
    """
    subject = msg.get("Subject", "") or ""
    body = parse_email_body(msg)
    if not subject and not body:
        return [], "empty"
    text = f"{subject}\n{body}"
    if is_application_receipt(text):
        return [], "receipt"
    src = source or detect_source(text)
    if is_jobsdb_digest(body):
        jobs = parse_jobsdb_digest(body, receive_date)
        for j in jobs:
            j["source"] = src
        return jobs, "digest"
    job = email_to_job(msg, src, receive_date)
    return ([job] if job else []), "single"


def read_eml(path: Path) -> list:
    """讀單一 .eml 檔，回傳郵件物件清單（通常一封）。"""
    raw = path.read_bytes()
    msg = email.message_from_bytes(raw, policy=email.policy.default)
    return [msg]


def read_mbox(path: Path) -> list:
    """讀 .mbox 檔，回傳其中所有郵件。"""
    mbox = mailbox.mbox(path)
    return list(mbox)


def iter_emails(path: Path):
    """把輸入路徑（檔案或資料夾）展開成郵件物件清單。"""
    if path.is_file():
        if path.suffix.lower() in HTML_EXTS:
            return  # .html 走 parse_jobsdb_html，不走郵件解析
        if path.suffix.lower() == ".mbox":
            yield from read_mbox(path)
        else:
            yield from read_eml(path)
        return
    # 資料夾：遞迴收集檔案
    for f in sorted(path.rglob("*")):
        if f.is_file() and f.suffix.lower() in FILE_EXTS:
            if f.suffix.lower() == ".mbox":
                yield from read_mbox(f)
            elif f.suffix.lower() == ".eml":
                yield from read_eml(f)
            else:
                # 純文字檔：直接當成一封郵件的正文
                txt = f.read_text(encoding="utf-8", errors="replace")
                m = email.message.EmailMessage()
                m["Subject"] = f.stem
                m.set_content(txt)
                yield m


# ---------------------------------------------------------------------------
# JobsDB 儲存網頁（.html）解析
# ---------------------------------------------------------------------------

def collect_html_files(path: Path) -> list:
    """收集輸入路徑中的 .html／.htm 檔（單檔或資料夾遞迴）。"""
    if path.is_file():
        return [path] if path.suffix.lower() in HTML_EXTS else []
    return [f for f in sorted(path.rglob("*"))
            if f.is_file() and f.suffix.lower() in HTML_EXTS]


def _html_text(seg: str) -> str:
    """去標籤、解 HTML 實體、壓空白。"""
    seg = re.sub(r"<[^>]+>", " ", seg)
    return html_lib.unescape(re.sub(r"\s+", " ", seg)).strip()


def _html_span(seg: str, marker: str) -> str:
    """取 data-automation="<marker>" 的 span 內文字。"""
    m = re.search(r'data-automation="' + marker + r'"[^>]*>([^<]+)<', seg)
    return html_lib.unescape(m.group(1)).strip() if m else ""


def _posted_to_date(posted: str, fallback: str, today: date) -> str:
    """把卡片上的「Xd ago」等相對時間換算成日期；無標記用 fallback。"""
    if not posted:
        return fallback
    m = re.search(r"(\d+)\s*d ago", posted)
    if m:
        return (today - timedelta(days=int(m.group(1)))).isoformat()
    m = re.search(r"(\d+)\s*h ago", posted)
    if m:  # 當天內 → 回推一天以策安全？不，數小時內視為今天
        return today.isoformat()
    return today.isoformat()  # Just posted / Posted today


def _norm_co(name: str) -> str:
    """公司名正規化：小寫、&→and、非字母數字轉空格、壓空白。"""
    s = str(name).lower().replace("&", " and ")
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9\u4e00-\u9fff]+", " ", s)).strip()


_KNOWN_COMPANY_RES = [
    re.compile(r"\b" + re.escape(_norm_co(k)) + r"\b")
    for k in KNOWN_COMPANY_KEYWORDS
]


def is_known_company(company: str) -> bool:
    """公司名是否命中知名公司／上市公司白名單（規則 6）。"""
    n = _norm_co(company)
    return any(p.search(n) for p in _KNOWN_COMPANY_RES)


def _html_nested(seg: str, marker: str) -> str:
    """取 data-automation="<marker>" 後第一段文字（容許巢狀 span）。"""
    m = re.search(
        r'data-automation="' + marker + r'"[^>]*>(?:<[^>]+>)*([^<]+)<', seg)
    return html_lib.unescape(m.group(1)).strip() if m else ""


def _parse_jobsdb_search_page(raw: str, save_date: str, t_today: date) -> list:
    """解析 JobsDB 搜尋結果頁（2026-11 新版版面，卡片錨點 normalJob）。

    與舊版推薦頁的差異：卡片以 data-automation="normalJob" 切分；
    匹配度標籤為 veryStrongApplicantAdBadge／strongApplicantAdBadge；
    公司欄為 jobCompany；發佈時間在 jobListingDate 巢狀 span（如「3d ago」）；
    連結為 https://hk.jobsdb.com/job/<id>?...&origin=cardTitle。
    收錄規則不變：只收帶 Very strong／Strong applicant 標籤的卡片（＋知名公司免標籤）。
    """
    jobs, seen = [], set()
    parts = re.split(r'data-automation="normalJob"', raw)[1:]
    for seg in parts:
        card = seg.split('data-automation="normalJob"')[0]
        title = _html_span(card, "jobTitle")
        company = _html_span(card, "jobCompany")
        if not title or not company:
            continue
        key = (company.lower(), title.lower())
        if key in seen:
            continue
        seen.add(key)

        # 匹配度標籤（新版為兩個獨立 badge 標記，互斥）
        rating = ""
        if "veryStrongApplicantAdBadge" in card:
            rating = "Very strong applicant"
        elif "strongApplicantAdBadge" in card:
            rating = "Strong applicant"
        if not rating and not is_known_company(company):
            continue

        location = _html_nested(card, "jobLocation") or _html_nested(card, "jobCardLocation")
        salary = _html_nested(card, "jobSalary")
        posted = _html_nested(card, "jobListingDate")
        date_found = _posted_to_date(posted, save_date, t_today)

        # 職缺連結：卡片內第一個 job/<id> href
        um = re.search(r'https://hk\.jobsdb\.com/job/(\d+)', card)
        url = f"https://hk.jobsdb.com/job/{um.group(1)}" if um else ""

        # JD 摘要：jobShortDescription 巢狀內容
        desc = ""
        dm = re.search(r'data-automation="jobShortDescription"(.*)', card, re.S)
        if dm:
            desc = _html_text(dm.group(1)[:2000])

        jd_requirements = ([f"JobsDB match rating: {rating}"] if rating else [])
        if desc:
            jd_requirements.append(desc[:300])
        job = {
            "company": company,
            "title": title,
            "salary": salary,
            "location": location,
            "visa": "",
            "url": url,
            "jd_requirements": jd_requirements,
            "source": "JobsDB",
            "date_found": date_found,
        }
        if rating:
            job["priority"] = "優先"
        else:
            job["known_company"] = True
        jobs.append(job)
    return jobs


def parse_jobsdb_html(path: Path, today: str | None = None) -> list:
    """解析 JobsDB 儲存網頁（首頁／推薦頁／搜尋結果頁 .html）為職缺清單。

    規則（2026-10-27 用戶指定，詳見模組 docstring）：
    - 只收錄帶匹配度標籤（Very strong／Strong applicant）的推薦卡片；
    - Saved jobs 區塊不收錄；無發佈時間標記照樣收錄（date_found 用檔案 mtime）；
    - 匹配度職位 priority=優先；薪資留空。
    支援兩種版面：舊版推薦頁（recommendedJobLink 錨點）與
    2026-11 新版搜尋結果頁（normalJob 錨點，自動偵測）。
    """
    t_today = date.fromisoformat(today) if today else date.today()
    try:
        save_date = date.fromtimestamp(path.stat().st_mtime).isoformat()
    except OSError:
        save_date = t_today.isoformat()
    raw = path.read_text(encoding="utf-8", errors="replace")

    # 新版搜尋結果頁（2026-11 版面偵測）：normalJob 卡片錨點
    if 'data-automation="normalJob"' in raw:
        return _parse_jobsdb_search_page(raw, save_date, t_today)

    # 每張卡以 recommendedJobLink_<id>／savedJobLink_<id> 錨點切開
    # （連結在前、jobTitle 等欄位在後，分段後欄位歸屬即正確）
    parts = re.split(
        r'data-automation="(recommendedJobLink|savedJobLink)_(\d+)"', raw)
    jobs, seen = [], set()
    for i in range(1, len(parts) - 2, 3):
        kind, jid, seg = parts[i], parts[i + 1], parts[i + 2]
        if kind != "recommendedJobLink":
            continue  # Saved jobs 區塊不收錄
        if jid in seen:
            continue
        seen.add(jid)
        # 卡片有效區域：錨點後到下一個錨點前，截掉卡片尾端按鈕之後的頁面元素
        end = seg.find("hide-job-button")
        card = seg[:end] if end != -1 else seg

        title = _html_span(card, "jobTitle")
        company = _html_span(card, "jobAdvertiser")
        if not title or not company:
            continue

        # 匹配度標籤（規則 1：只收錄帶標籤的卡片；規則 6：知名公司免標籤收錄）
        rating = ""
        for badge, label in RATING_BADGES:
            if badge in card:
                rating = label
                break
        if not rating and not is_known_company(company):
            continue

        # 工作類型／地點／薪資：解析 badges 之後到 <ul> 之前的 meta 區段，
        # 逐 span 取文字後按內容分類（JobsDB 卡片 meta 順序：工作類型→地點→薪資）。
        # 注意：地點 span 內常含巢狀 span，用「span 開標籤後的文字」方式取值。
        work_type = location = salary = ""
        badge_last = 0
        for badge, _ in RATING_BADGES:
            p = card.rfind(f'data-automation="{badge}"')
            if p != -1:
                badge_last = max(badge_last, p)
        meta_src = card[badge_last:]
        ul_pos = meta_src.find("<ul")
        if ul_pos != -1:
            meta_src = meta_src[:ul_pos]
        noise = ("New to you", "Very strong applicant", "Strong applicant",
                 "Expires soon", "Expired")
        for t in (html_lib.unescape(x).strip()
                  for x in re.findall(r"<span[^>]*>([^<]{2,120})", meta_src)):
            if not t or t in noise or re.fullmatch(r"\d+\s*[dh]\s*ago|Just posted|Posted today", t):
                continue
            if (not work_type and re.fullmatch(
                    r"Full time( / Flexible hours)?|Part time|Permanent|Contract"
                    r"|Contract/Temp|Casual|Temporary|Internship|Freelance"
                    r"|Flexibly remote|Volunteer", t)):
                work_type = t
            elif (not location
                  and not re.search(r"Limited|Ltd|Co\.|Company", t)
                  and (t.endswith("District")
                       or t in ("Hong Kong", "Kowloon", "New Territories",
                                "Hong Kong Island", "Hong Kong SAR"))):
                location = t
            elif not salary and re.search(r"\$\s*\d", t):
                salary = t

        # JD 摘要 bullets：卡片內 <ul> 的 <li> 文字（最多取 5 條）
        bullets = []
        ul_m = re.search(r"<ul[^>]*>(.*?)</ul>", card, re.S)
        if ul_m:
            for li in re.findall(r"<li[^>]*>(.*?)</li>", ul_m.group(1), re.S):
                txt = _html_text(li)
                if txt:
                    bullets.append(txt)
        bullets = bullets[:5]

        # 發佈時間：「3d ago」等（規則 3：無標記也收錄，用儲存日期回退）
        posted = ""
        pm = re.search(r">(\d+\s*[dh]\s*ago|Just posted|Posted today)<", card)
        if pm:
            posted = pm.group(1)
        date_found = _posted_to_date(posted, save_date, t_today)

        jd_requirements = ([f"JobsDB match rating: {rating}"] if rating else []) + bullets
        job = {
            "company": company,
            "title": title,
            "salary": salary,  # 卡片有薪資就取，沒有留空（不猜）
            "location": location,
            "visa": "",
            "url": f"https://hk.jobsdb.com/job/{jid}",
            "jd_requirements": jd_requirements,
            "source": "JobsDB",
            "date_found": date_found,
        }
        if rating:
            job["priority"] = "優先"  # 規則 4：匹配度職位一律優先
        else:
            job["known_company"] = True  # 規則 6：知名公司免標籤收錄（優先級自動推導）
        jobs.append(job)
    return jobs


def main() -> None:
    ap = argparse.ArgumentParser(description="解析職缺訂閱郵件／JobsDB 儲存網頁為 jobs.json")
    ap.add_argument("input", help=".eml／.mbox／資料夾／純文字檔／JobsDB 儲存網頁 .html 路徑")
    ap.add_argument("-o", "--output", default="output/hk-job-hunt/jobs.json",
                    help="輸出 jobs.json 路徑")
    ap.add_argument("--source", help="手動指定來源平台（JobsDB／LinkedIn）")
    args = ap.parse_args()

    src_path = Path(args.input)
    if not src_path.exists():
        sys.exit(f"找不到輸入路徑：{src_path}")

    jobs = []
    seen = set()
    receipts = digests = 0
    html_count = 0

    # JobsDB 儲存網頁（.html）分支（詳見模組 docstring 的收錄規則）
    for f in collect_html_files(src_path):
        got = parse_jobsdb_html(f)
        html_count += len(got)
        print(f"HTML 網頁解析：{f.name} → 收錄 {len(got)} 筆"
              f"（Very strong／Strong applicant 卡片＋知名公司卡片；Saved jobs 不收錄）")
        for job in got:
            key = (job["title"].strip().lower(), job["url"])
            if key in seen:
                continue
            seen.add(key)
            jobs.append(job)

    # 郵件分支（單一 .html 檔輸入時跳過；資料夾混用時兩者皆解析）
    is_html_file = src_path.is_file() and src_path.suffix.lower() in HTML_EXTS
    for msg in ([] if is_html_file else iter_emails(src_path)):
        receive = None
        if msg.get("Date"):
            try:
                receive = email.utils.parsedate_to_datetime(msg["Date"]).strftime("%Y-%m-%d")
            except (TypeError, ValueError):
                receive = None
        parsed, kind = email_to_jobs(msg, args.source or "", receive)
        if kind == "receipt":
            receipts += 1
            print(f"提示：「{str(msg.get('Subject', ''))[:60]}」為投遞確認郵件，已跳過"
                  f"（請按 SKILL.md 步驟 6.1 以 --status 登記已投遞）。")
            continue
        if kind == "digest":
            digests += 1
        for job in parsed:
            key = (job["title"].strip().lower(), job["url"])
            if key in seen:
                continue
            seen.add(key)
            jobs.append(job)

    if not jobs:
        print("未從輸入解析出任何職缺郵件／網頁卡片；請確認檔案為 .eml／.mbox／.html，"
              "或內容含職缺資訊（網頁需含匹配度標籤卡片才會收錄）。")
        return

    # 內部輔助欄位不寫入 jobs.json
    for j in jobs:
        j.pop("_posted_marker", None)

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(
        json_dumps_pretty(jobs), encoding="utf-8"
    )
    print(f"已解析 {len(jobs)} 筆職缺，寫入：{out}")
    if html_count:
        print(f"其中 {html_count} 筆來自 JobsDB 儲存網頁"
              f"（匹配度職位已標記 priority=優先；多數卡片不含薪資，需打開連結補充）。")
    if digests:
        print(f"其中 {digests} 封為 JobsDB 職缺推薦推送（一封多筆已逐筆拆出）。")
    if receipts:
        print(f"已跳過 {receipts} 封投遞確認郵件（回執不進新職缺收錄流程）。")
    if not html_count:
        print("提醒：digest 郵件的公司名已從正文提取，仍建議逐筆檢查；"
              "發佈日期已優先取正文標註，其次回推到郵件接收日期。")


def json_dumps_pretty(data) -> str:
    import json
    return json.dumps(data, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()

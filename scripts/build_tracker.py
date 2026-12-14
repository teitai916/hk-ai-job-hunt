#!/usr/bin/env python3
"""hk-ai-job-hunt 技能：職缺追蹤表工具。

功能
  1. 匯入職缺 JSON：去重、分類（職位族／行業／優先級），建立或合併更新 Excel 追蹤表
  2. 更新指定職缺的投遞狀態（--status）
  3. 更新指定職缺的 CV 狀態（--cv-status）：待生成→待確認→已確認
  4. 查詢清單（--query）：
       pending     可投遞（CV 已確認 × 投遞未投遞）
       priority    優先職缺（建築地產等行業 × 內部數字化／IT 崗位）
       unconfirmed 待使用者確認的 CV（CV 待確認）
       cv-todo     尚未生成 CV 的職缺（CV 待生成）
       excluded    標識排除清單（使用者標註不考慮／忽略等，不準備投遞）
       all         全部職缺
  5. 下架檢查（--check-expired）：逐一訪問追蹤表中 JobsDB 職缺連結，
     頁面顯示「This job is no longer advertised」等下架提示 → 標識欄標「已下架」

優先級規則
  - 行業按雇主公司名分類；「建築地產」桶含地產、物業管理、建築、基建、工程、REITs 等行業；
  - 行業＝建築地產 且 職位／JD 屬內部數字化／IT → 優先；其餘 → 一般；
  - JSON 可用 "industry" 欄位手動指定行業（公司名看不出行業時使用）；
  - JSON 可用 "priority" 欄位手動指定優先級（如 JobsDB 儲存網頁中帶
    Very strong／Strong applicant 匹配度標籤的職位一律優先，2026-10-27 用戶指定）。

用法
  python build_tracker.py jobs.json -o job-tracker.xlsx
  python build_tracker.py --status "HSBC|AI Solution Architect|已投遞|2026-10-21" -o job-tracker.xlsx
  python build_tracker.py --cv-status "HSBC|AI Solution Architect|待確認|HSBC-AISolutionArchitect_CV.docx" -o job-tracker.xlsx
  python build_tracker.py --cv-status "HSBC|AI Solution Architect|已確認" -o job-tracker.xlsx
  python build_tracker.py --query pending -o job-tracker.xlsx
  python build_tracker.py --query priority -o job-tracker.xlsx
  python build_tracker.py --mark "HSBC|AI Solution Architect|不考慮" -o job-tracker.xlsx
  python build_tracker.py --check-expired -o job-tracker.xlsx          # 下架檢查（每週收尾）
  python build_tracker.py --check-expired --limit 3 -o job-tracker.xlsx  # 只查前 3 筆（測試用）
  python build_tracker.py --rename-cvs -o job-tracker.xlsx --root output/hk-job-hunt

CV 檔名規範
  CV 檔名一律為「<公司>-<職位>_CV.docx」（唯一真相來源：cv_naming.py）。
  --cv-status 省略第四段時，腳本會依追蹤表該筆的公司／職位自動帶出合規檔名；
  批次改名用 --rename-cvs（只改「CV 檔案」欄，CV 狀態／投遞狀態完全不動）。

依賴：openpyxl（pip install openpyxl）
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依賴：請先執行 pip install openpyxl")

sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    from cv_naming import cv_filename
except ImportError:  # pragma: no cover
    sys.exit("缺少 scripts/cv_naming.py，無法套用 CV 命名規範。")

COLUMNS = ["公司", "職位", "優先級", "職位族", "行業", "薪資", "薪資段", "地點", "簽證贊助", "來源",
           "連結", "JD 關鍵要求", "CV 狀態", "CV 檔案", "投遞狀態", "標識", "投遞日期", "更新日期"]
# 使用者可在既有追蹤表自行加欄（如 Remark 備註欄）。這些額外欄位不在技能的固定
# 欄位清單內，但必須在合併／寫回時原樣保留，否則會遺失使用者手動輸入的內容。
# 「指定 CV 檔名」供獨立 Quick Apply 工具核對 JobsDB 帳號內已儲存的 CV 名稱；
# 它不是本機 CV 檔名，也不影響技能原本的 CV 生成與手動投遞流程。
EXTRA_COLUMNS = ["Remark", "指定 CV 檔名"]
CV_STATUS_VOCAB = ["待生成", "待確認", "已確認"]
APPLY_VOCAB = ["未投遞", "已投遞", "面試中", "拒絕", "Offer", "已擱置"]
PRIORITY_ORDER = {"優先": 0, "一般": 1}
# 「標識」欄（2026-11-03 用戶指定）：投遞狀態右側的使用者自由標註欄。標註文字含下列
# 任一關鍵字（不考慮／忽略等）即視為「不準備投遞」：該職缺從 pending／priority／
# unconfirmed／cv-todo 等清單剔除，不再生成 CV、不進入投遞環節；其他標註文字
# 原樣保留、不影響流程。要新增排除關鍵字時，往清單裡加即可。
EXCLUDE_MARKERS = ["不考慮", "不考虑", "忽略", "不投", "不投遞", "不投递",
                   "不申請", "不申请", "暫不", "暂不", "skip", "pass",
                   "已下架"]  # 已下架（2026-11-11 用戶指定）：職缺已從 JobsDB 撤下，
                              # 由 --check-expired 自動標註，同樣從各清單剔除

# 下架頁面偵測標記（2026-11-11 實測驗證）：JobsDB 已下架職缺頁仍回 HTTP 200，
# 但正文含 "This job is no longer advertised"（在架頁實測 0 次出現，可靠訊號）。
# 注意：JS bundle 中的 "Expired" 字串在架／下架兩種頁面都會出現，不可作判斷依據。
EXPIRED_MARKERS = ["no longer advertised", "this job is no longer",
                   "no longer available", "job has expired"]

# 人才招聘／猎頭／人力派遣類公司（2026-11-03 用戶指定）：此類公司發布的職缺
# 匯入時自動在「標識」欄標「暫不」（視為不投遞，從 pending／priority／CV 清單剔除）。
# 命中方式有二：公司名含招聘關鍵字，或命中已知招聘公司清單（名稱看不出來的知名獵頭）。
# 要補充新發現的獵頭時，往 KNOWN_RECRUITER_COMPANIES 加即可。
RECRUITER_NAME_KEYWORDS = ["recruit", "recruitment", "staffing", "headhunt",
                           "executive search", "search partners", "人才", "猎头", "獵頭"]
KNOWN_RECRUITER_COMPANIES = [
    "Ambition", "Cornerstone Global Partners", "PERSOL", "Pinpoint Asia",
    "Robert Walters", "Seamatch", "Taylor Coulter", "TEKsystems",
    "Tenth Revolution", "Venturenix", "WallStone Partners",
    "JNL Consulting", "Leadership Solutions", "CL Technical Services",
    "DJRecruit", "JustOneGalaxy", "Don Nelson", "Newrecs",
    "Michael Page", "ADECCO", "Morgan McKinley", "Peoplebank",
    "KOS International", "Aquis Search", "Spinnaker IT", "The Bridge Direct",
    # 2026-11-15 business-ict-fulltime-14d-strong 批次新發現（JD 明寫
    # "We are a recruitment company" / "Our client ..."，或既有列已標「暫不」）
    "INRO HONG KONG", "Lloyd Karson", "Global Executive Consultants",
    "Eternity Consultants", "Ikas International", "Sanderson-Ikas",
]


def is_recruiter_company(company: str) -> bool:
    low = str(company).lower()
    return (any(k in low for k in RECRUITER_NAME_KEYWORDS)
            or any(k.lower() in low for k in KNOWN_RECRUITER_COMPANIES))
# 合併更新時一律保留、不因新匯入資料而覆寫的欄位
PRESERVED_ON_MERGE = ["CV 狀態", "CV 檔案", "投遞狀態", "投遞日期", "指定 CV 檔名"]
COL_WIDTHS = {"公司": 22, "職位": 30, "優先級": 8, "職位族": 20, "行業": 14, "薪資": 20,
              "薪資段": 10, "地點": 12, "簽證贊助": 18, "來源": 14, "連結": 34, "JD 關鍵要求": 46,
              "CV 狀態": 10, "CV 檔案": 32, "投遞狀態": 10, "標識": 12, "投遞日期": 12, "更新日期": 12}
BAND_ORDER = {"60k+": 0, "45-60k": 1, "30-45k": 2, "<30k": 3, "未註明": 4}

# 屏蔽的求職來源：收費投遞型網站（不付費就無法看／投遞職位，或抓取第三方舊職位再收費）。
# 依 source 欄位或 url 域名比對；命中任一項即整筆剔除，不進追蹤表。
# 要新增屏蔽網站時，把域名或 source 關鍵字加進對應清單即可。
BLOCKED_SOURCE_KEYWORDS = [
    "bebee",     # beBee.com — 看／投遞職位要 Premium 會員，大量詐騙／過期職位警示
    "jobleads",  # JobLeads.com — 不付費不能投遞，常轉跳過期 LinkedIn 舊貼
]
BLOCKED_DOMAINS = [
    "bebee.com",
    "bebee.net",
    "jobleads.com",
    "jobleads.net",
]

COMPANY_SUFFIXES = ["limited", "ltd", "llc", "inc", "corporation", "corp",
                    "有限公司", "股份有限公司", "集團", "香港", "hk", "hongkong"]

POSITION_RULES = [
    ("Solution Architect", ["solution architect", "解決方案架構", "方案架构", "解决方案架构"]),
    ("Solution Consultant", ["solution consultant", "pre-sales", "售前", "解決方案顧問", "方案顾问"]),
    ("Data Scientist", ["data scientist", "數據科學", "数据科学", "資料科學"]),
    ("MLOps/Platform Engineer", ["mlops", "platform engineer", "平台工程"]),
    ("Data Engineer", ["data engineer", "數據工程", "数据工程", "資料工程", "etl"]),
    ("Product Manager (AI)", ["product manager", "產品經理", "产品经理"]),
    ("Researcher", ["research scientist", "研究員", "研究员"]),
    ("AI/ML Engineer", ["ai engineer", "ml engineer", "machine learning engineer",
                        "人工智能工程", "機器學習工程", "ai 工程", "解決方案工程",
                        "方案工程", "ai 工程師", "算法工程師", "深度学习工程师", "深度學習工程師"]),
]

# 行業分類規則（依序比對，第一個命中的桶生效；公司名為主要判斷依據）
INDUSTRY_RULES = [
    ("建築地產", ["地產", "地产", "置業", "置业", "物業", "物业", "房地產", "房地产",
                 "建築", "建筑", "建設", "建设", "工程", "基建", "property", "realestate",
                 "estate", "construction", "building", "infrastructure", "reit", "linkreit",
                 "proptech", "mtr", "港鐵", "港铁", "領展", "领展", "新鴻基", "新鸿基",
                 "sunhungkai", "新世界", "newworld", "長實", "长实", "長江實業", "长江实业",
                 "恒基", "henderson", "太古", "swire", "信和", "嘉里", "kerry",
                 "希慎", "hysan", "九龍倉", "九龙仓", "wharf", "會德豐", "会德丰", "wheelock",
                 "華人置業", "华人置业", "chineseestates", "冠君", "champion",
                 "鷹君", "鹰君", "greateagle", "遠東發展", "远东发展", "fareast",
                 "中國海外", "中国海外", "chinaoverseas", "華潤置地", "华润置地",
                 "chinaresources", "保利", "中海", "莊士", "庄士", "chuang",
                 "香港置業", "香港置业", "hongkongland", "sinoland"]),
    ("金融", ["bank", "銀行", "银行", "insurance", "保險", "保险", "financial", "finance",
             "hsbc", "滙豐", "汇丰", "渣打", "standardchartered", "中銀", "中银", "hangseng",
             "boc", "octopus", "八達通", "八达通", "資本", "资本", "capital",
             "assetmanagement", "資產管理", "资产管理", "基金管理", "securities", "證券",
             "证券", "aia", "manulife", "宏利", "prudential", "bocom", "交通銀行", "交通银行",
             "futu", "富途", "tiger", "老虎"]),
    ("醫療保健", ["health", "醫療", "医疗", "hospital", "醫院", "医院", "medical", "醫務",
                 "医务", "healthcare", "pharma", "藥", "药", "biotech", "medtech", "clinic",
                 "診所", "诊所", "dental", "牙科", "genomics", "中藥", "中药"]),
    ("能源／公用", ["energy", "能源", "power", "電力", "电力", "electric", "電業", "电业",
                  "utility", "公用", "gas", "煤氣", "煤气", "petroleum", "petro", "石油",
                  "oil", "renewable", "再生", "clp", "中電", "中电", "hkelectric", "water",
                  "水務", "水务"]),
    ("科技／互聯網", ["tech", "科技", "digital", "software", "軟件", "软件",
                     "informationtechnology", "資訊科技", "信息科技", "cyberport", "數碼港",
                     "数码港", "sciencepark", "科學園", "科学园", "科技園", "科技园", "hkstp",
                     "internet", "網絡", "网络", "cloud", "雲", "云", "semiconductor",
                     "半導體", "半导体", "telecom", "電訊", "电讯", "robot", "機器人",
                     "机器人", "blockchain", "區塊鏈", "区块链", "web3", "game", "遊戲",
                     "游戏", "智能", "智慧", "創新", "创新"]),
    ("零售／消費", ["retail", "零售", "consumer", "消費", "消费", "brand", "品牌", "fashion",
                   "時裝", "时装", "luxury", "奢侈品", "supermarket", "超市", "restaurant",
                   "餐飲", "餐饮", "fnb", "dairyfarm", "watsons", "屈臣氏", "sasa", "莎莎",
                   "guardian", "百貨", "百货", "departmentstore"]),
    ("物流／運輸", ["logistics", "物流", "shipping", "航運", "航运", "freight", "貨運",
                   "货运", "airline", "航空", "aviation", "airport", "機場", "机场",
                   "cathay", "國泰", "国泰", "courier", "速遞", "速递", "順豐", "顺丰",
                   "港口"]),
    ("政府／公營", ["government", "政府", "政務", "政务", "authority", "機管局", "机管局",
                   "市建局", "urbanrenewal", "市區重建", "市区重建", "房屋", "房委",
                   "房協", "房协", "housingauthority", "公營", "公营", "bureau", "署"]),
    ("教育", ["university", "大學", "大学", "college", "學院", "学院", "school", "學校",
             "学校", "polyu", "理工", "vocational", "職業訓練", "职业训练", "vtc",
             "kindergarten", "幼稚園", "幼稚园", "education", "教育", "academy",
             "書院", "书院"]),
    ("專業服務", ["consulting", "顧問", "顾问", "advisory", "consultancy", "law", "律師",
                 "律师", "solicitor", "會計", "会计", "accounting", "deloitte", "德勤",
                 "pwc", "普華永道", "普华永道", "ey", "kpmg", "畢馬威", "毕马威", "安永",
                 "accenture", "mckinsey", "麥肯錫", "麦肯锡", "bcg", "bain", "羅兵咸",
                 "罗兵咸", "audit", "審計", "审计"]),
]
INDUSTRY_NAMES = [name for name, _ in INDUSTRY_RULES] + ["其他"]

# 短 ASCII 關鍵字只作整詞比對，避免子誤判（如 "Ireland" 命中 "land"、"portfolio" 命中 "port"）
TOKEN_ONLY = {"mtr", "reit", "boc", "aia", "clp", "ey", "fnb", "oil", "law", "sasa",
              "bcg", "vtc", "web3", "bain", "futu", "tiger", "hysan", "polyu"}

# 「內部數字化／IT 崗位」判定關鍵字（比對職位名稱＋JD 關鍵要求）
ROLE_DIGITAL_KEYWORDS = ["數字化", "数码化", "數字轉型", "数字化转型", "digital",
                        "transformation", "it", "資訊科技", "信息科技", "資訊", "信息",
                        "科技", "technology", "系統", "系统", "軟件", "软件", "software",
                        "開發", "开发", "developer", "engineer", "工程師", "工程师",
                        "data", "數據", "数据", "ai", "人工智能", "ml", "機器學習",
                        "机器学习", "architect", "架構", "架构", "product", "產品",
                        "产品", "cloud", "雲", "云", "security", "網絡安全", "网络安全",
                        "cyber", "innovation", "創新", "创新", "智能", "智慧",
                        "solution", "解決方案", "解决方案", "方案", "devops", "database",
                        "數據庫", "数据库", "erp", "crm", "sap", "salesforce", "manager",
                        "經理", "经理"]


def normalize(text) -> str:
    if not text:
        return ""
    t = unicodedata.normalize("NFKC", str(text)).lower()
    return re.sub(r"[\s\-_/|·、，,.]", "", t)


def _kw_match(keyword: str, text_lower: str, text_norm: str) -> bool:
    k = keyword.lower()
    if len(k) <= 3 or k in TOKEN_ONLY:
        return bool(re.search(rf"(?<![a-z0-9]){re.escape(k)}(?![a-z0-9])", text_lower))
    return k in text_norm


def _any_kw(keywords: list, text_lower: str, text_norm: str) -> bool:
    return any(_kw_match(k, text_lower, text_norm) for k in keywords)


def company_key(company: str) -> str:
    t = normalize(company)
    # 使用者可能在公司名後加中文標註（如「Hang Lung Properties Limited 恒隆」）；
    # 只要原名含 ASCII 字母，先去掉中文等非 ASCII 字元，再剝法律形式後綴，避免合併重複
    stripped = re.sub(r"[^0-9a-z]", "", t)
    if re.search(r"[a-z]", t) and stripped:
        t = stripped
    changed = True
    while changed:
        changed = False
        for suf in COMPANY_SUFFIXES:
            s = normalize(suf)
            if s and t.endswith(s):
                t = t[: -len(s)]
                changed = True
    return t


def job_key(company: str, title: str) -> str:
    return company_key(company) + "||" + normalize(title)


def classify_position(title: str) -> str:
    t = normalize(title)
    for family, keys in POSITION_RULES:
        if any(normalize(k) in t for k in keys):
            return family
    return "其他"


def classify_industry(company: str) -> str:
    low, norm = str(company).lower(), normalize(company)
    for name, keys in INDUSTRY_RULES:
        if _any_kw(keys, low, norm):
            return name
    return "其他"


def is_digital_role(title: str, jd: str) -> bool:
    low = f"{title} {jd}".lower()
    norm = normalize(f"{title} {jd}")
    return _any_kw(ROLE_DIGITAL_KEYWORDS, low, norm)


def classify_priority(industry: str, title: str, jd: str) -> str:
    if industry == "建築地產" and is_digital_role(title, jd):
        return "優先"
    return "一般"


def salary_numbers(salary) -> list:
    if not salary:
        return []
    s = str(salary).lower().replace(",", "")
    nums = []
    for m in re.finditer(r"(\d+(?:\.\d+)?)\s*(k|千)?", s):
        val = float(m.group(1))
        if m.group(2) in ("k", "千"):
            val *= 1000
        if val >= 1000:
            nums.append(val)
    return nums


def salary_band(salary) -> str:
    if not salary or not str(salary).strip():
        return "未註明"
    s = str(salary).lower()
    nums = salary_numbers(s)
    if not nums:
        return "未註明"
    annual = ("年" in s) or ("annual" in s) or ("annum" in s) or (
        max(nums) > 100000 and "月" not in s and "month" not in s)
    mid = (min(nums) + max(nums)) / 2
    monthly = mid / 12 if annual else mid
    if monthly < 30000:
        return "<30k"
    if monthly < 45000:
        return "30-45k"
    if monthly < 60000:
        return "45-60k"
    return "60k+"


def is_blocked_source(job: dict) -> bool:
    """判斷職缺是否來自收費投遞型網站（source 欄位或 url 域名命中黑名單）。"""
    source = str(job.get("source", "") or "").lower()
    url = str(job.get("url", "") or "").lower()
    if any(kw in source for kw in BLOCKED_SOURCE_KEYWORDS):
        return True
    # 從 url 抽取主機名比對（避免「bebee」出現在路徑等誤判）
    host = ""
    m = re.search(r"https?://([^/\s]+)", url)
    if m:
        host = m.group(1).lower()
    if any(host == d or host.endswith("." + d) for d in BLOCKED_DOMAINS):
        return True
    return False


def load_jobs(path: Path) -> list:
    data = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(data, dict):
        data = data.get("jobs", [])
    jobs = []
    blocked = 0
    for i, j in enumerate(data):
        company = str(j.get("company", "")).strip()
        title = str(j.get("title", "")).strip()
        if not company or not title:
            print(f"警告：第 {i + 1} 筆缺少 company/title，已跳過。")
            continue
        if is_blocked_source(j):
            print(f"已屏蔽收費投遞來源：{company}｜{title}（source={j.get('source', '')}，url={j.get('url', '')}）")
            blocked += 1
            continue
        jobs.append(j)
    if blocked:
        print(f"共屏蔽 {blocked} 筆收費投遞型網站職缺。")
    return jobs


def is_excluded(row: dict) -> bool:
    """「標識」欄含排除關鍵字（不考慮／忽略等）→ 使用者不準備投遞此職缺。"""
    m = normalize(str(row.get("標識", "") or ""))
    if not m:
        return False
    return any(normalize(k) in m for k in EXCLUDE_MARKERS)


def normalize_row(row: dict) -> dict:
    """補齊缺失欄位、遷移舊值，回傳符合現行 COLUMNS 的列（使用者自加欄位原樣保留）。"""
    out = {col: "" for col in COLUMNS}
    for k, v in row.items():
        if k in out or k in EXTRA_COLUMNS:
            out[k] = v
    if out["投遞狀態"] == "待投遞":  # 舊版詞彙
        out["投遞狀態"] = "未投遞"
    # 使用者自設狀態（如「已面試」）原樣保留，只在缺值時補預設
    if not out["CV 狀態"]:
        out["CV 狀態"] = "待確認" if out["CV 檔案"] else "待生成"
    if not out["投遞狀態"]:
        out["投遞狀態"] = "未投遞"
    if out["行業"] not in INDUSTRY_NAMES:  # 舊表無此欄或手動值不合法 → 重新分類
        out["行業"] = classify_industry(out["公司"])
    if out["優先級"] not in PRIORITY_ORDER:  # 舊表無此欄 → 重新推導
        out["優先級"] = classify_priority(out["行業"], out["職位"], out.get("JD 關鍵要求", ""))
    return out


def migrate_legacy(header: list, rows: list, path: Path):
    """舊版追蹤表（缺少新欄位、「狀態」未改名）自動遷移；使用者自加的額外欄位原樣保留。"""
    renamed = {"狀態": "投遞狀態"}
    new_header = [renamed.get(h, h) for h in header]
    known = set(COLUMNS) | set(EXTRA_COLUMNS)
    if not set(new_header) <= known:
        sys.exit(f"既有追蹤表欄位與本技能不符（{path.name}），請檢查或改用新檔案。")
    missing = [c for c in COLUMNS if c not in new_header]
    if missing:
        print(f"提示：偵測到舊版追蹤表，已自動遷移（缺少欄位：{'、'.join(missing)}，以預設值補齊）。")
    extra = [c for c in new_header if c not in COLUMNS]
    if extra:
        print(f"提示：偵測到使用者自加欄位 {'、'.join(extra)}，將原樣保留。")
    return new_header, rows


def read_existing_rows(path: Path, sheet: str) -> list:
    if not path.exists():
        return []
    wb = load_workbook(path)
    ws = wb[sheet] if sheet in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    # 使用者調整欄序／移欄後可能殘留空白欄頭的欄位：讀取時略過這些欄
    keep = [i for i, h in enumerate(header) if h]
    if len(keep) != len(header):
        header = [header[i] for i in keep]
        rows = [[r[i] if i < len(r) else None for i in keep] for r in rows]
    extra = [c for c in header if c not in COLUMNS]
    if header != COLUMNS:
        header, rows = migrate_legacy(header, rows, path)
    out = []
    for r in rows[1:]:
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        row = {header[i]: ("" if r[i] is None else str(r[i])) for i in range(len(header))}
        out.append(normalize_row(row))
    return out


def find_rows(rows: list, company: str, title: str) -> list:
    """先精確匹配（公司＋職位），再退化為模糊匹配。"""
    hit = [r for r in rows if job_key(r["公司"], r["職位"]) == job_key(company, title)]
    if not hit:
        ck, nt = company_key(company), normalize(title)
        hit = [r for r in rows
               if (ck and (ck in company_key(r["公司"]) or company_key(r["公司"]) in ck))
               and (nt and (nt in normalize(r["職位"]) or normalize(r["職位"]) in nt))]
    return hit


def merge_rows(existing: list, incoming: list):
    by_key = {job_key(r["公司"], r["職位"]): r for r in existing}
    today = date.today().isoformat()
    added = updated = 0
    for job in incoming:
        key = job_key(job["company"], job["title"])
        reqs = job.get("jd_requirements") or []
        if isinstance(reqs, str):
            reqs = [reqs]
        jd_text = "；".join(reqs)
        # 派生欄位每次重新計算；industry／priority 欄位可手動覆寫自動分類
        industry = str(job.get("industry", "")).strip() or classify_industry(job["company"])
        if industry not in INDUSTRY_NAMES:
            print(f"警告：industry「{industry}」不在受控行業 {INDUSTRY_NAMES}，改用自動分類。")
            industry = classify_industry(job["company"])
        priority = str(job.get("priority", "")).strip()
        if priority not in PRIORITY_ORDER:  # JSON 未指定或值不合法 → 自動推導
            priority = classify_priority(industry, job["title"], jd_text)
        if key in by_key:
            row = by_key[key]
            patch = {
                "薪資": job.get("salary", "") or row.get("薪資", ""),
                "地點": job.get("location", "") or row.get("地點", ""),
                "簽證贊助": job.get("visa", "") or row.get("簽證贊助", ""),
                "連結": job.get("url", "") or row.get("連結", ""),
                "JD 關鍵要求": jd_text or row.get("JD 關鍵要求", ""),
            }
            for col, val in patch.items():
                if val and not row.get(col):
                    row[col] = val
            src = job.get("source", "")
            if src and src not in row.get("來源", ""):
                row["來源"] = f"{row['來源']}+{src}" if row.get("來源") else src
            row["職位族"] = classify_position(job["title"])
            row["行業"] = industry
            row["優先級"] = priority
            # 既有列的「更新日期」不因匯入合併而改動（2026-11-06 用戶指定）：
            # 該欄反映真實的手動／狀態變動，匯入只補空白欄位，不碰日期
            updated += 1
        else:
            by_key[key] = {
                "公司": str(job["company"]).strip(),
                "職位": str(job["title"]).strip(),
                "優先級": priority,
                "職位族": classify_position(job["title"]),
                "行業": industry,
                "薪資": job.get("salary", "") or "",
                "薪資段": salary_band(job.get("salary", "")),
                "地點": job.get("location", "") or "",
                "簽證贊助": job.get("visa", "") or "",
                "來源": job.get("source", "") or "",
                "連結": job.get("url", "") or "",
                "JD 關鍵要求": jd_text,
                "CV 狀態": "待生成",
                "CV 檔案": "",
                "投遞狀態": "未投遞",
                "標識": "暫不" if is_recruiter_company(str(job["company"])) else "",
                "投遞日期": "",
                "更新日期": today,
            }
            if by_key[key].get("標識"):
                print(f"招聘／猎頭公司自動標註「暫不」：{job['company']}｜{job['title']}")
            added += 1
    rows = sorted(by_key.values(),
                  key=lambda r: (PRIORITY_ORDER.get(r.get("優先級"), 9),
                                 BAND_ORDER.get(r.get("薪資段"), 99), r.get("公司", "")))
    return rows, added, updated


CV_FILLS = {"待生成": "F2F2F2", "待確認": "FFF2CC", "已確認": "E2EFDA"}
STATUS_FILLS = {"已投遞": "E2EFDA", "面試中": "DDEBF7", "拒絕": "FCE4E4",
                "Offer": "FFF2CC", "已擱置": "F2F2F2"}
PRIORITY_FILLS = {"優先": "DDEBF7"}


def existing_header(path: Path, sheet: str) -> list | None:
    """讀既有追蹤表的表頭（欄名列表）；檔案不存在或讀不到時回傳 None。"""
    if not path.exists():
        return None
    try:
        wb = load_workbook(path, read_only=True)
        ws = wb[sheet] if sheet in wb.sheetnames else wb.active
        rows = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        wb.close()
        if not rows:
            return None
        return [str(c).strip() if c is not None else "" for c in rows[0]]
    except Exception:
        return None


def write_xlsx(rows: list, path: Path, sheet: str) -> None:
    # 既有追蹤表若含使用者自加欄位（如 Remark），寫回時一併保留，避免遺失手動輸入
    extra_cols: list[str] = []
    for r in rows:
        for c in r:
            if c not in COLUMNS and c not in extra_cols:
                extra_cols.append(c)
    extra_cols.sort(key=lambda c: EXTRA_COLUMNS.index(c) if c in EXTRA_COLUMNS else 999)
    canonical = COLUMNS + extra_cols
    # 使用者可能自行調整欄序、刪欄或留下空白欄（2026-11-02 用戶指定保留其佈局）：
    # 若既有表頭的所有非空欄名都受控、且含「公司」「職位」兩個必需欄，
    # 就照既有表頭原樣寫回（含欄序與空白欄）；否則退回內建欄序。
    hdr = existing_header(path, sheet)
    known = set(COLUMNS) | set(EXTRA_COLUMNS)
    if hdr and "公司" in hdr and "職位" in hdr and all(h in known for h in hdr if h):
        all_cols = list(hdr)
        # 「標識」欄（2026-11-03 用戶指定）：既有表頭缺此欄時，自動插到「投遞狀態」右側
        if "標識" not in all_cols and "投遞狀態" in all_cols:
            all_cols.insert(all_cols.index("投遞狀態") + 1, "標識")
    else:
        all_cols = canonical

    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(all_cols)
    header_fill = PatternFill("solid", fgColor="1F4E79")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", size=11)
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
    pri_col = all_cols.index("優先級") + 1 if "優先級" in all_cols else None
    cv_col = all_cols.index("CV 狀態") + 1 if "CV 狀態" in all_cols else None
    st_col = all_cols.index("投遞狀態") + 1 if "投遞狀態" in all_cols else None
    mark_col = all_cols.index("標識") + 1 if "標識" in all_cols else None
    for row in rows:
        ws.append([row.get(col, "") for col in all_cols])
        r = ws.max_row
        for idx, col in enumerate(all_cols, start=1):
            ws.cell(row=r, column=idx).alignment = Alignment(
                vertical="top", wrap_text=col in ("JD 關鍵要求", "連結", "Remark"))
        pri, cv, st = row.get("優先級", ""), row.get("CV 狀態", ""), row.get("投遞狀態", "")
        if pri in PRIORITY_FILLS and pri_col:
            ws.cell(row=r, column=pri_col).fill = PatternFill("solid", fgColor=PRIORITY_FILLS[pri])
        if cv in CV_FILLS and cv_col:
            ws.cell(row=r, column=cv_col).fill = PatternFill("solid", fgColor=CV_FILLS[cv])
        if st in STATUS_FILLS and st_col:
            ws.cell(row=r, column=st_col).fill = PatternFill("solid", fgColor=STATUS_FILLS[st])
        if mark_col and is_excluded(row):
            # 標識含不考慮／忽略等 → 灰底提示此職缺不投遞
            ws.cell(row=r, column=mark_col).fill = PatternFill("solid", fgColor="D9D9D9")
    for col, width in COL_WIDTHS.items():
        if col in all_cols:
            ws.column_dimensions[get_column_letter(all_cols.index(col) + 1)].width = width
    for col in extra_cols:
        ws.column_dimensions[get_column_letter(all_cols.index(col) + 1)].width = 32
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def cmd_status(spec: str, path: Path, sheet: str) -> None:
    parts = [p.strip() for p in spec.split("|")]
    if len(parts) < 3:
        sys.exit('格式："公司|職位|投遞狀態[|日期]"，例如 "HSBC|AI Solution Architect|已投遞"')
    company, title, status = parts[0], parts[1], parts[2]
    when = parts[3] if len(parts) > 3 and parts[3] else date.today().isoformat()
    if status not in APPLY_VOCAB:
        print(f"警告：投遞狀態「{status}」不在受控詞彙 {APPLY_VOCAB}，仍將寫入。")
    rows = read_existing_rows(path, sheet)
    if not rows:
        sys.exit(f"追蹤表不存在或為空：{path}")
    hit = find_rows(rows, company, title)
    if not hit:
        sys.exit(f"找不到匹配職缺：{company} / {title}")
    for r in hit:
        if status == "已投遞" and r.get("CV 狀態") != "已確認":
            print(f"警告：{r['公司']}／{r['職位']} 的 CV 狀態為「{r.get('CV 狀態') or '未填'}」，"
                  f"尚未經使用者確認，仍標記為已投遞。")
        r["投遞狀態"] = status
        # 投遞日期只補空值（2026-11-06 用戶指定）：使用者手動填的日期不覆寫；
        # 需改日期時直接在 Excel 改
        if status == "已投遞" and not r.get("投遞日期"):
            r["投遞日期"] = when
        r["更新日期"] = date.today().isoformat()
    write_xlsx(rows, path, sheet)
    print(f"已更新 {len(hit)} 筆：{company} / {title} → 投遞狀態「{status}」（{when}）")


def cmd_mark(spec: str, path: Path, sheet: str) -> None:
    """設定／清除「標識」欄。標識含不考慮／忽略等關鍵字即視為不投遞。"""
    parts = [p.strip() for p in spec.split("|")]
    if len(parts) < 3:
        sys.exit('格式："公司|職位|標識文字"（第三段留空即清除標註），例如 '
                 '"HSBC|AI Solution Architect|不考慮"')
    company, title, mark = parts[0], parts[1], parts[2]
    rows = read_existing_rows(path, sheet)
    if not rows:
        sys.exit(f"追蹤表不存在或為空：{path}")
    hit = find_rows(rows, company, title)
    if not hit:
        sys.exit(f"找不到匹配職缺：{company} / {title}")
    for r in hit:
        r["標識"] = mark
        r["更新日期"] = date.today().isoformat()
    write_xlsx(rows, path, sheet)
    excluded = bool(mark) and any(normalize(k) in normalize(mark) for k in EXCLUDE_MARKERS)
    print(f"已更新 {len(hit)} 筆：{company} / {title} → 標識"
          + (f"「{mark}」" if mark else "（已清除）")
          + ("（視為不投遞，已從可投遞／優先／CV 清單剔除）" if excluded else ""))


def _fetch_url(url: str, timeout: int = 15) -> str:
    """抓取網頁原文（僅標準庫）。帶瀏覽器 UA，避免被 JobsDB 前置閘道擋下。"""
    import urllib.request
    req = urllib.request.Request(url, headers={
        "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                       "(KHTML, like Gecko) Chrome/130.0 Safari/537.36"),
        "Accept-Language": "en-US,en;q=0.9",
    })
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8", errors="replace")


def cmd_check_expired(path: Path, sheet: str, limit: int | None, pause: float = 0.8) -> None:
    """下架檢查（2026-11-11 用戶指定，每週收尾的最後一步）：
    逐一訪問追蹤表中 JobsDB 職缺連結；頁面顯示 "This job is no longer advertised"
    等下架提示 → 標識欄標「已下架」（同時更新該列更新日期）。
    - 只查 JobsDB 連結；其他來源（LinkedIn 等）不在此步範圍
    - 標識已含「已下架」的列跳過（重跑不重複查）
    - 標識為空或「暫不」（獵頭自動標）→ 直接標「已下架」；
      標識有使用者其他手動標註 → 不覆寫，只提示
    - 網路失敗／逾時 → 該筆跳過不標記（避免誤判）
    - 「已下架」屬 EXCLUDE_MARKERS：自動從 pending／priority／unconfirmed／cv-todo 剔除
    """
    import time
    rows = read_existing_rows(path, sheet)
    if not rows:
        sys.exit(f"追蹤表不存在或為空：{path}")
    today = date.today().isoformat()
    targets = [r for r in rows
               if "jobsdb" in str(r.get("連結", "") or "").lower()
               and "已下架" not in str(r.get("標識", "") or "")]
    skipped = sum(1 for r in rows if "已下架" in str(r.get("標識", "") or ""))
    if limit:
        targets = targets[:limit]
    print(f"待檢查 {len(targets)} 筆 JobsDB 職缺（已標「已下架」跳過 {skipped} 筆；"
          f"每筆間隔 {pause}s，預計約 {round(len(targets) * (pause + 1.2))} 秒）")
    marked, unknown = [], []
    for i, r in enumerate(targets, 1):
        url = str(r["連結"]).strip()
        try:
            html = _fetch_url(url)
        except Exception:
            try:  # 網路抖動重試一次
                time.sleep(2)
                html = _fetch_url(url)
            except Exception as e:
                unknown.append(r)
                print(f"[{i}/{len(targets)}] ？ 無法存取，不標記：{r['公司']}｜{r['職位']}（{type(e).__name__}）")
                continue
        if any(m in html.lower() for m in EXPIRED_MARKERS):
            cur = str(r.get("標識", "") or "")
            if cur and cur != "暫不":
                print(f"[{i}/{len(targets)}] ⚠ 已下架，但標識已有「{cur}」不覆寫：{r['公司']}｜{r['職位']}")
            else:
                r["標識"] = "已下架"
                r["更新日期"] = today
                marked.append(r)
                print(f"[{i}/{len(targets)}] ✗ 已下架：{r['公司']}｜{r['職位']}")
        else:
            print(f"[{i}/{len(targets)}] ✓ 在架：{r['公司']}｜{r['職位']}")
        if i < len(targets):
            time.sleep(pause)
    if marked or unknown:
        write_xlsx(rows, path, sheet)
    print(f"檢查完成：在架 {len(targets) - len(marked) - len(unknown)}、新標「已下架」{len(marked)}、"
          f"無法存取 {len(unknown)}（不標記）")
    if marked:
        print("已下架清單：")
        for r in marked:
            print(f"  - {r['公司']}｜{r['職位']}｜投遞：{r['投遞狀態']}｜CV：{r['CV 狀態']}")


def cmd_cv_status(spec: str, path: Path, sheet: str) -> None:
    parts = [p.strip() for p in spec.split("|")]
    if len(parts) < 3:
        sys.exit('格式："公司|職位|CV狀態[|CV檔案名]"，例如 '
                 '"HSBC|AI Solution Architect|待確認"（CV檔案名可省略，會依「公司-職位_CV」規範自動帶出）')
    company, title, cv_status = parts[0], parts[1], parts[2]
    cv_file = parts[3] if len(parts) > 3 else ""
    if cv_status not in CV_STATUS_VOCAB:
        print(f"警告：CV 狀態「{cv_status}」不在受控詞彙 {CV_STATUS_VOCAB}，仍將寫入。")
    rows = read_existing_rows(path, sheet)
    if not rows:
        sys.exit(f"追蹤表不存在或為空：{path}")
    hit = find_rows(rows, company, title)
    if not hit:
        sys.exit(f"找不到匹配職缺：{company} / {title}")
    for r in hit:
        if cv_file:
            r["CV 檔案"] = cv_file
        elif cv_status in ("待確認", "已確認") and not r["CV 檔案"]:
            # 第四段省略 → 依「公司-職位_CV」規範自動帶出（名稱由 cv_naming 唯一決定）
            r["CV 檔案"] = cv_filename(r["公司"], r["職位"])
        if cv_status in ("待確認", "已確認") and not r["CV 檔案"]:
            sys.exit(f"「{cv_status}」需要 CV 檔案名（第四段），或直接省略由腳本依命名規範自動帶出，例如 "
                     f"--cv-status \"{company}|{title}|{cv_status}\"")
        r["CV 狀態"] = cv_status
        r["更新日期"] = date.today().isoformat()
    write_xlsx(rows, path, sheet)
    print(f"已更新 {len(hit)} 筆：{company} / {title} → CV 狀態「{cv_status}」"
          + (f"（CV 檔案：{hit[0]['CV 檔案']}）" if hit and hit[0]["CV 檔案"] else ""))


def cmd_query(mode: str, path: Path, sheet: str) -> None:
    queries = {
        "pending": ("可投遞清單（CV 已確認 × 投遞未投遞）",
                    lambda r: r["投遞狀態"] == "未投遞" and r["CV 狀態"] == "已確認"
                    and not is_excluded(r)),
        "priority": ("優先職缺清單（建築地產等行業 × 內部數字化／IT）",
                     lambda r: r["優先級"] == "優先" and not is_excluded(r)),
        "unconfirmed": ("待確認 CV 清單（等使用者審閱）",
                        lambda r: r["CV 狀態"] == "待確認" and not is_excluded(r)),
        "cv-todo": ("待生成 CV 清單", lambda r: r["CV 狀態"] == "待生成" and not is_excluded(r)),
        "excluded": ("標識排除清單（標註不考慮／忽略等，不準備投遞）", is_excluded),
        "all": ("全部職缺", lambda r: True),
    }
    if mode not in queries:
        sys.exit(f"未知查詢模式：{mode}（可選：{'／'.join(queries)}）")
    label, pred = queries[mode]
    rows = read_existing_rows(path, sheet)
    if not rows:
        sys.exit(f"追蹤表不存在或為空：{path}")
    sel = [r for r in rows if pred(r)]
    if not sel:
        print(f"{label}：（無）")
        return
    print(f"{label}：{len(sel)} 筆")
    for r in sel:
        line = (f"- {r['公司']}｜{r['職位']}｜{r['行業']}｜{r['優先級']}｜{r['薪資段']}"
                f"｜投遞：{r['投遞狀態']}｜CV：{r['CV 狀態']}")
        if r["CV 檔案"]:
            line += f"｜{r['CV 檔案']}"
        print(line)


def main() -> None:
    ap = argparse.ArgumentParser(description="香港 AI Solution 職缺追蹤表工具")
    ap.add_argument("jobs", nargs="?", help="職缺 JSON 檔路徑")
    ap.add_argument("-o", "--output", default="job-tracker.xlsx", help="輸出 Excel 路徑")
    ap.add_argument("--sheet", default="職缺追蹤", help="工作表名稱")
    ap.add_argument("--status", help='更新投遞狀態，格式 "公司|職位|狀態[|日期]"')
    ap.add_argument("--cv-status", help='更新 CV 狀態，格式 "公司|職位|CV狀態[|CV檔案名]"')
    ap.add_argument("--query", help="查詢清單：pending／priority／unconfirmed／cv-todo／excluded／all")
    ap.add_argument("--mark", help='設定「標識」欄，格式 "公司|職位|標識文字"（第三段留空即清除）')
    ap.add_argument("--check-expired", action="store_true",
                    help="下架檢查：逐一訪問 JobsDB 職缺連結，已下架 → 標識欄標「已下架」（每週收尾執行）")
    ap.add_argument("--limit", type=int, help="--check-expired 搭配：只檢查前 N 筆（測試用）")
    ap.add_argument("--rename-cvs", action="store_true",
                    help="批次把 CV 檔名改為「公司-職位_CV」並回填追蹤表（需搭配 --root）")
    ap.add_argument("--root", help="輸出根目錄（含 cv/、cv-tailored/、cv-pdf/），--rename-cvs 時必填")
    args = ap.parse_args()
    out = Path(args.output)
    if args.rename_cvs:
        if not args.root:
            ap.error("--rename-cvs 需要搭配 --root <輸出目錄>")
        from cv_naming import apply_rename
        apply_rename(out, Path(args.root))
        return
    if args.status:
        cmd_status(args.status, out, args.sheet)
        return
    if args.cv_status:
        cmd_cv_status(args.cv_status, out, args.sheet)
        return
    if args.mark is not None:
        cmd_mark(args.mark, out, args.sheet)
        return
    if args.check_expired:
        cmd_check_expired(out, args.sheet, args.limit)
        return
    if args.query:
        cmd_query(args.query, out, args.sheet)
        return
    if not args.jobs:
        ap.error("需要職缺 JSON 檔，或使用 --status／--cv-status／--mark／--query")
    jobs = load_jobs(Path(args.jobs))
    if not jobs:
        sys.exit("職缺 JSON 為空或全部缺少必要欄位。")
    existing = read_existing_rows(out, args.sheet)
    rows, added, updated = merge_rows(existing, jobs)
    write_xlsx(rows, out, args.sheet)
    print(f"追蹤表已寫入：{out}")
    print(f"新增 {added} 筆，合併更新 {updated} 筆，共 {len(rows)} 筆。")
    bands = {}
    for r in rows:
        bands[r["薪資段"]] = bands.get(r["薪資段"], 0) + 1
    print("薪資段分佈：" + "、".join(f"{b} {n} 筆" for b, n in
          sorted(bands.items(), key=lambda kv: BAND_ORDER.get(kv[0], 99))))
    pri = {}
    for r in rows:
        pri[r["優先級"]] = pri.get(r["優先級"], 0) + 1
    print("優先級分佈：" + "、".join(f"{k} {n} 筆" for k, n in
          sorted(pri.items(), key=lambda kv: PRIORITY_ORDER.get(kv[0], 9))))


if __name__ == "__main__":
    main()

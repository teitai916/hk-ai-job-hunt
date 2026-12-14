#!/usr/bin/env python3
"""hk-ai-job-hunt 技能：CV 檔名規範化工具。

命名規則（唯一真相來源）
------------------------
正式 CV（docx）：`<公司>-<職位>_CV.docx`
定制中間檔（md）：`<公司>-<職位>.md`
正式 CV 的 PDF 匯出：`<公司>-<職位>_CV.pdf`

即「公司名-職位名」前綴式命名，公司名放前面方便識別；同名職位不再需要追加公司後綴。
md 檔名 = docx 檔名去掉「_CV」，兩者一對一配對。

公司名處理
----------
1. 公司有公認簡稱時用簡稱（例：Industrial and Commercial Bank of China (Asia) → ICBCAsia）；
2. 其餘用公司英文名，去掉中文（公司中文名只是附加註記）、法律形式後綴（Limited／Ltd…）與
   括號內的全大寫代碼，保留大小寫、合併成一個字串；
3. 公司名過長（> 28 字元）時優先用公認簡稱。

職位名處理
----------
1. 括號內容為薪資（over 60K）、部門代碼（GEO/CEDD）等非職稱資訊 → 整段丟棄；
2. 其他括號（SAP／Junior／Senior／Contract／Logistics…）保留內容、去掉括號；
3. 去掉空格與 , / | & - – . 等分隔符，只保留英數字元（中文職稱保留）；
4. 少數既有 CV 的職稱字串比追蹤表更精確（例：AI Solution Associate - AI Adoption），
   以 POSITION_OVERRIDES 明列沿用，不自動改寫。

用法
----
python scripts/cv_naming.py "公司" "職位"          # 印出 docx／md／pdf 檔名
python scripts/cv_naming.py --check <xlsx>         # 檢查追蹤表 CV 檔名是否符合規範
python scripts/cv_naming.py --apply <xlsx> --root <輸出目錄>   # 批次改名並回填追蹤表

--apply 會做三件事（全部在同一個 xlsx 開啟→寫入流程內完成，避免並行寫壞檔案）：
  1. 依追蹤表的公司／職位算出新檔名，rename 磁碟上的 cv/*.docx 與 cv-tailored/*.md；
  2. 追蹤表「CV 檔案」欄更新為新檔名——**CV 狀態、投遞狀態、投遞日期一律不動**；
  3. cv-pdf/ 內可對應到同一份 CV 的 PDF 一併改名（依內容比對，非檔名）。
"""
from __future__ import annotations

import argparse
import re
import shutil
import sys
import unicodedata
from pathlib import Path

# ── 公司公認簡稱（鍵 = 公司英文名的識別片段，以「包含」比對）──────────────────
# 比對鍵刻意取英文名的識別片段而非完整正規化字串：追蹤表的公司名帶中文附註、
# 法律形式後綴與括號（如「Industrial and Commercial Bank of China (Asia) Limited」），
# 用識別片段比對最穩。同一公司有多個片段時以較長者優先命中。
COMPANY_ALIASES: dict[str, str] = {
    "appliedscienceandtechnologyresearch": "ASTRI",
    "constructionindustrycouncil": "CIC",
    "hendersonland": "HendersonLand",
    "jardineengineering": "JardineEngineeringCorporationJEC",
    "midlandholdings": "MidlandHoldings",
    "sunhungkaiproperties": "SunHungKaiProperties",
    "cltechnicalservices": "CLTechnicalServices",
    "seamatch": "SeamatchAsia",
    "apjsoftware": "APJSoftware",
    "hsbc": "HSBC",
    "nvdasialogistics": "NVDAsiaLogistics",
    "setsailventure": "SetSailVenture",
    "axahongkongandmacau": "AXAHongKongandMacau",
    "amicorpgroup": "AmicorpGroup",
    "asiainfrastructuresolutions": "AsiaInfrastructureSolutions",
    "bocgrouplifeassurance": "BOCGroupLifeAssurance",
    "citicsecurities": "CITICSecurities",
    "caravel": "Caravel",
    "chonghingbank": "ChongHingBank",
    "circlek": "CircleK",
    "fundpark": "FundPark",
    "hongkongbaptisthospital": "HongKongBaptistHospital",
    "hongkongproductivitycouncil": "HongKongProductivityCouncil",
    "industrialandcommercialbankofchina": "ICBCAsia",
    "innohealth": "InnoHealth",
    "invesco": "Invesco",
    "manulife": "Manulife",
    "maxims": "MaximsGroup",
    "ngongping360": "NgongPing360",
    "okx": "OKX",
    "prudential": "Prudential",
    "ricoh": "Ricoh",
    "schoolofcontinuingeducation": "HKBUSCE",
    "sensetime": "SenseTime",
    "susquehannainternationalgroup": "SusquehannaInternationalGroup",
    "systex": "Systex",
    "timemanagementservices": "TimeManagementServices",
    "tradelink": "TradeLink",
    "vinci": "VinciAI",
    "vitagreen": "VitaGreenGroup",
    "zlashy": "Zlashy",
}

# 少數既有 CV 的職稱字串比追蹤表更精確 → 沿用既有字串，不自動改寫。
# 鍵 = 追蹤表職位正規化後的字串；值 = 實際沿用的職位字串。
POSITION_OVERRIDES: dict[str, str] = {
    # 追蹤表記為兩職位並列；該份 CV 實際投遞的是 Henderson Land 的「AI Adoption」方向
    "AISolutionAssociateAISolutionSpecialist": "AISolutionAssociateAIAdoption",
}

# 公司名的法律形式後綴（比對前先剝除）
COMPANY_LEGAL_SUFFIXES = [
    "limited", "ltd", "llc", "plc", "inc", "corp", "corporation", "company",
    "co", "group", "holdings", "international",
]
# 括號內屬代碼／薪資 → 整段丟棄（公司名用不到，職位名用得到）
CODE_PAREN_RE = re.compile(r"\(([^()]*)\)")


def _strip_cjk(text: str) -> str:
    return "".join(ch for ch in text if not ("一" <= ch <= "鿿"))


def _norm_company_key(company: str) -> str:
    """公司名的比對鍵：去中文 → 只留小寫英數字（保留數字，供 360／HK 等識別）。"""
    t = unicodedata.normalize("NFKC", str(company)).strip()
    t = _strip_cjk(t)
    t = re.sub(r"[^a-zA-Z0-9]+", "", t)
    return t.lower()


def company_token(company: str) -> str:
    """公司名 → 檔名用的公司段。

    先比對公認簡稱表（識別片段以「包含」比對，較長片段優先）；
    沒有簡稱時用英文全名去括號、去法律後綴、合併成一個字串。
    """
    key = _norm_company_key(company)
    # 較長的識別片段優先，避免「circlek」誤被「c」之類的短片段蓋掉
    for frag in sorted(COMPANY_ALIASES, key=len, reverse=True):
        if frag and frag in key:
            return COMPANY_ALIASES[frag]
    # 備援：英文名去括號、去標點、合併
    t = unicodedata.normalize("NFKC", str(company)).strip()
    t = _strip_cjk(t)
    t = CODE_PAREN_RE.sub(" ", t)
    t = re.sub(r"[^\w]+", "", t, flags=re.UNICODE)
    for suf in ("Limited", "Ltd", "LLC", "PLC", "Inc", "Corporation", "Company"):
        if t.endswith(suf) and len(t) > len(suf):
            t = t[: -len(suf)]
    return t or key


def _is_code_paren(content: str) -> bool:
    """括號內容是否為薪資或部門代碼（非職稱資訊）→ 應丟棄。"""
    c = content.strip()
    if not c:
        return True
    if re.search(r"\d", c):
        return True
    letters = [ch for ch in c if ch.isalpha()]
    if "/" in c and letters and all(ch.isupper() for ch in letters):
        return True
    return False


def position_token(title: str) -> str:
    """職位名 → 檔名用的職位段。"""
    t = unicodedata.normalize("NFKC", str(title)).strip()
    # 丟棄薪資／代碼類括號
    t = CODE_PAREN_RE.sub(lambda m: " " if _is_code_paren(m.group(1)) else m.group(1), t)
    # 只保留英數字與中文（中文職稱保留），去掉其餘標點與空格
    out = []
    for ch in t:
        if ch.isascii() and ch.isalnum():
            out.append(ch)
        elif not ch.isascii() and ("一" <= ch <= "鿿"):
            out.append(ch)
    token = "".join(out)
    return POSITION_OVERRIDES.get(token, token)


def cv_filename(company: str, title: str) -> str:
    """正式 CV 的 docx 檔名。"""
    return f"{company_token(company)}-{position_token(title)}_CV.docx"


def md_filename(company: str, title: str) -> str:
    """定制 CV 的中間 Markdown 檔名（= docx 去掉「_CV」）。"""
    return f"{company_token(company)}-{position_token(title)}.md"


def pdf_filename(company: str, title: str) -> str:
    """CV 的 PDF 匯出檔名。"""
    return f"{company_token(company)}-{position_token(title)}_CV.pdf"


def is_conforming(filename: str, company: str, title: str) -> bool:
    """檔名是否符合規範（允許 PDF 匯出檔）。"""
    if not filename:
        return True
    stem = re.sub(r"\.(docx|pdf)$", "", filename, flags=re.IGNORECASE)
    if stem.endswith("_CV"):
        stem = stem[:-3]
    return stem == f"{company_token(company)}-{position_token(title)}"


# ── 追蹤表讀寫（與 build_tracker.py 共用同一套欄位定義）────────────────────
TRACKER_COLUMNS = ["公司", "職位", "優先級", "職位族", "行業", "薪資", "薪資段", "地點",
                   "簽證贊助", "來源", "連結", "JD 關鍵要求", "CV 狀態", "CV 檔案",
                   "投遞狀態", "投遞日期", "更新日期"]


def _load_tracker(path: Path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    ws = wb["職缺追蹤"] if "職缺追蹤" in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    hdr = [str(c).strip() if c is not None else "" for c in rows[0]]
    idx = {h: i for i, h in enumerate(hdr)}
    missing = [c for c in TRACKER_COLUMNS if c not in idx]
    if missing:
        sys.exit(f"追蹤表缺少欄位：{'、'.join(missing)}")
    return wb, ws, idx


def _match_pdf_to_docx(pdf_path: Path, docx_texts: dict[str, str]) -> str | None:
    """以文字內容比對，判斷 PDF 對應哪一份 docx（PDF 檔名可能不規則）。"""
    try:
        import pypdf
    except ImportError:
        return None
    try:
        reader = pypdf.PdfReader(str(pdf_path))
        text = " ".join((p.extract_text() or "") for p in reader.pages)
    except Exception:
        return None
    text = re.sub(r"\s+", " ", text)[:1200]
    if not text:
        return None
    import difflib
    best, best_ratio = None, 0.0
    for name, dtext in docx_texts.items():
        ratio = difflib.SequenceMatcher(None, dtext, text).ratio()
        if ratio > best_ratio:
            best, best_ratio = name, ratio
    return best if best_ratio >= 0.80 else None


def apply_rename(tracker: Path, root: Path, do_pdf: bool = True) -> None:
    """批次把 CV 檔名改為「公司-職位_CV」並回填追蹤表。

    重要：只在同一個 workbook 開啟→修改→儲存的流程內完成，
    不啟動多個進程並行讀寫同一個 xlsx（否則會損壞 zip 結構）。
    """
    wb, ws, idx = _load_tracker(tracker)
    cv_dir = root / "cv"
    md_dir = root / "cv-tailored"
    pdf_dir = root / "cv-pdf"

    renamed = []
    for r in list(ws.iter_rows(min_row=2)):
        company = str(r[idx["公司"]].value or "")
        title = str(r[idx["職位"]].value or "")
        cur = str(r[idx["CV 檔案"]].value or "")
        if not company or not title or not cur:
            continue
        if cur.lower().endswith(".pdf"):
            continue  # 通用 CV（PDF）不屬於職缺定制 CV，不改名
        new_docx = cv_filename(company, title)
        new_md = md_filename(company, title)
        if cur == new_docx:
            continue

        old_stem = re.sub(r"\.docx$", "", cur, flags=re.IGNORECASE)
        old_md_stem = old_stem[:-3] if old_stem.endswith("_CV") else old_stem

        src_docx = cv_dir / cur
        dst_docx = cv_dir / new_docx
        if src_docx.exists() and not dst_docx.exists():
            src_docx.rename(dst_docx)
            renamed.append((cur, new_docx, "docx"))

        src_md = md_dir / f"{old_md_stem}.md"
        dst_md = md_dir / new_md
        if src_md.exists() and not dst_md.exists():
            src_md.rename(dst_md)
            renamed.append((src_md.name, dst_md.name, "md"))

        # 只改「CV 檔案」欄；CV 狀態／投遞狀態／投遞日期完全不動
        r[idx["CV 檔案"]].value = new_docx

    # 改名完成後再收集 docx 全文（此時檔名已是最終命名），
    # 供 PDF 內容比對使用；對應關係以追蹤表的「CV 檔案」欄為準。
    docx_texts: dict[str, str] = {}
    try:
        from docx import Document
        for f in sorted(cv_dir.glob("*.docx")):
            d = Document(str(f))
            t = re.sub(r"\s+", " ", " ".join(p.text for p in d.paragraphs))[:1200]
            docx_texts[f.name] = t
    except Exception:
        pass

    # 追蹤表：CV 檔案 → (公司, 職位)
    job_of: dict[str, tuple[str, str]] = {}
    for r in ws.iter_rows(min_row=2):
        cvf = str(r[idx["CV 檔案"]].value or "")
        if cvf:
            job_of[cvf] = (str(r[idx["公司"]].value or ""), str(r[idx["職位"]].value or ""))

    skipped: list[str] = []

    def _rename_pdf(pdf: Path) -> None:
        target = _match_pdf_to_docx(pdf, docx_texts)
        if not target or target not in job_of:
            skipped.append(f"{pdf.name}（無法對應到追蹤表的 CV）")
            return
        company, title = job_of[target]
        new_pdf = pdf_filename(company, title)
        dst_pdf = pdf_dir / new_pdf
        if pdf.name == new_pdf:
            return
        if dst_pdf.exists():
            skipped.append(f"{pdf.name}（目標名稱 {new_pdf} 已存在，內容重複，保留既有檔）")
            return
        pdf.rename(dst_pdf)
        renamed.append((pdf.name, new_pdf, "pdf"))

    if do_pdf and pdf_dir.exists():
        # 先處理檔名已接近規範的 PDF，確保它們取得正規化檔名；
        # 重複內容的第二份（舊命名）再處理時會因目標已存在而被跳過。
        for pdf in sorted(pdf_dir.glob("*.pdf")):
            _rename_pdf(pdf)
        for pdf in sorted(pdf_dir.glob("*.pdf")):
            _rename_pdf(pdf)
        # cv-pdf/ 內偶爾會有誤植的 docx，一併正規化
        for docx in sorted(pdf_dir.glob("*.docx")):
            job = job_of.get(docx.name)
            if not job:
                continue
            new_docx = cv_filename(*job)
            dst = pdf_dir / new_docx
            if docx.name != new_docx and not dst.exists():
                docx.rename(dst)
                renamed.append((docx.name, new_docx, "docx"))

    wb.save(tracker)
    print(f"已改名 {len(renamed)} 個檔案；追蹤表「CV 檔案」欄已回填。")
    for old, new, kind in renamed:
        print(f"  [{kind}] {old}  →  {new}")
    if skipped:
        print(f"略過 {len(skipped)} 個檔案：")
        for s in skipped:
            print(f"  - {s}")


def main() -> None:
    ap = argparse.ArgumentParser(description="hk-ai-job-hunt：CV 檔名規範化工具")
    ap.add_argument("company", nargs="?", help="公司名")
    ap.add_argument("title", nargs="?", help="職位名")
    ap.add_argument("--check", metavar="XLSX", help="檢查追蹤表的 CV 檔案欄是否合規")
    ap.add_argument("--apply", metavar="XLSX", help="批次改名並回填追蹤表")
    ap.add_argument("--root", help="輸出目錄（含 cv/、cv-tailored/、cv-pdf/）")
    ap.add_argument("--no-pdf", action="store_true", help="不處理 cv-pdf/ 內的 PDF")
    args = ap.parse_args()

    if args.apply:
        if not args.root:
            ap.error("--apply 需要搭配 --root <輸出目錄>")
        apply_rename(Path(args.apply), Path(args.root), do_pdf=not args.no_pdf)
        return

    if args.check:
        try:
            from openpyxl import load_workbook
        except ImportError:
            sys.exit("缺少依賴：pip install openpyxl")
        wb = load_workbook(args.check)
        ws = wb["職缺追蹤"] if "職缺追蹤" in wb.sheetnames else wb.active
        rows = list(ws.iter_rows(values_only=True))
        hdr = [str(c).strip() if c is not None else "" for c in rows[0]]
        idx = {h: i for i, h in enumerate(hdr)}
        bad = 0
        for r in rows[1:]:
            if all(c is None or str(c).strip() == "" for c in r):
                continue
            comp = str(r[idx["公司"]] or "")
            title = str(r[idx["職位"]] or "")
            cvf = str(r[idx["CV 檔案"]] or "")
            if not cvf:
                continue
            if not is_conforming(cvf, comp, title):
                bad += 1
                print(f"不合規：{comp}｜{title}\n  現有：{cvf}\n  應為：{cv_filename(comp, title)}")
        print(f"檢查完成：{bad} 筆不合規。")
        return

    if not args.company or not args.title:
        ap.error("請提供公司名與職位名，或用 --check／--apply 指定追蹤表")
    print(f"docx：{cv_filename(args.company, args.title)}")
    print(f"md　：{md_filename(args.company, args.title)}")
    print(f"pdf ：{pdf_filename(args.company, args.title)}")


if __name__ == "__main__":
    main()

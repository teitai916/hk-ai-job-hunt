#!/usr/bin/env python3
"""hk-ai-job-hunt 技能：定制 CV Markdown → docx 轉換器。

輸入：遵循 references/base-cv-template.md 結構的定制 CV Markdown
輸出：正式排版的 .docx（繁體中文、香港求職格式：A4、微軟正黑體、區塊式排版）

CV 檔名規範（唯一真相來源：cv_naming.py）
------------------------------------------
  正式 CV（docx）：<公司>-<職位>_CV.docx
  定制中間檔（md）：<公司>-<職位>.md
  PDF 匯出：<公司>-<職位>_CV.pdf

用法
  # 手動指定輸出路徑（舊用法，仍支援）
  python build_cv.py tailored.md -o "公司-職位_CV.docx"

  # 自動依新規則命名（推薦；md 與 docx 會一併改名並維持一對一配對）
  python build_cv.py output/hk-job-hunt/cv-tailored/任意名.md \
      --company "Industrial and Commercial Bank of China (Asia)" \
      --title "AI Engineer - Industry Development" \
      --root output/hk-job-hunt

  # 先算檔名（不產生檔案）
  python cv_naming.py "公司" "職位"

依賴：python-docx（pip install python-docx）
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    from cv_naming import cv_filename, md_filename
except ImportError:  # pragma: no cover
    sys.exit("缺少 scripts/cv_naming.py，無法套用 CV 命名規範。")

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    sys.exit("缺少依賴：請先執行 pip install python-docx")

EA_FONT = "Microsoft JhengHei"
LATIN_FONT = "Calibri"
ACCENT = RGBColor(0x1F, 0x4E, 0x79)


def set_east_asian(run, font: str = EA_FONT) -> None:
    rpr = run._element.get_or_add_rPr()
    rpr.get_or_add_rFonts().set(qn("w:eastAsia"), font)


def add_runs(par, text: str) -> None:
    for i, seg in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not seg:
            continue
        run = par.add_run(seg)
        run.bold = i % 2 == 1


def add_bottom_border(par, color: str = "1F4E79") -> None:
    ppr = par._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    ppr.append(pbdr)


def build(md_path: Path, out_path: Path) -> None:
    lines = md_path.read_text(encoding="utf-8").splitlines()
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = LATIN_FONT
    normal.font.size = Pt(10.5)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), EA_FONT)
    for section in doc.sections:
        section.top_margin = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    for raw in lines:
        line = raw.rstrip()
        if not line.strip() or line.startswith("> "):
            continue
        if line.startswith("# "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(line[2:].strip())
            r.bold = True
            r.font.size = Pt(20)
            r.font.name = LATIN_FONT
            set_east_asian(r)
            p.paragraph_format.space_after = Pt(2)
        elif line.startswith("## "):
            p = doc.add_paragraph()
            r = p.add_run(line[3:].strip())
            r.bold = True
            r.font.size = Pt(13)
            r.font.color.rgb = ACCENT
            r.font.name = LATIN_FONT
            set_east_asian(r)
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            add_bottom_border(p)
        elif line.startswith("### "):
            p = doc.add_paragraph()
            add_runs(p, line[4:].strip())
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(11)
            p.paragraph_format.space_before = Pt(8)
        elif re.match(r"^\d+\.\s", line):
            p = doc.add_paragraph(style="List Number")
            add_runs(p, re.sub(r"^\d+\.\s+", "", line))
            p.paragraph_format.space_after = Pt(2)
        elif line.startswith("- "):
            p = doc.add_paragraph(style="List Bullet")
            add_runs(p, line[2:].strip())
            p.paragraph_format.space_after = Pt(2)
        else:
            p = doc.add_paragraph()
            add_runs(p, line.strip())

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    print(f"CV 已生成：{out_path}")


def resolve_target(md_path: Path, company: str | None, title: str | None,
                  output: str | None, root: str | None) -> tuple[Path, Path]:
    """決定最終的 md 路徑與 docx 路徑。

    - 指定 --company/--title：依 cv_naming 規範自動命名，
      md 落到 <root>/cv-tailored/<公司>-<職位>.md，
      docx 落到 <root>/cv/<公司>-<職位>_CV.docx。
    - 只給 -o：沿用舊用法，md 路徑不動。
    """
    if not company or not title:
        if not output:
            sys.exit("請提供 -o/--output，或提供 --company 與 --title 以依命名規範自動輸出。")
        return md_path, Path(output)

    if output:
        docx_path = Path(output)
    else:
        base = Path(root) if root else md_path.parent.parent
        docx_path = base / "cv" / cv_filename(company, title)
    md_target = (Path(root) if root else md_path.parent.parent) / "cv-tailored" / md_filename(company, title)
    return md_target, docx_path


def main() -> None:
    ap = argparse.ArgumentParser(description="定制 CV Markdown 轉 docx（檔名依「公司-職位_CV」規範）")
    ap.add_argument("markdown", help="定制 CV Markdown 檔")
    ap.add_argument("-o", "--output", help="輸出 docx 路徑（省略時由 --company/--title 自動推導）")
    ap.add_argument("--company", help="公司名（與 --title 一起用，依命名規範自動輸出）")
    ap.add_argument("--title", help="職位名（與 --company 一起用，依命名規範自動輸出）")
    ap.add_argument("--root", help="輸出根目錄（含 cv/、cv-tailored/），預設為 Markdown 上層目錄")
    args = ap.parse_args()

    md_path = Path(args.markdown)
    if not md_path.exists():
        sys.exit(f"找不到 Markdown 檔：{md_path}")

    md_final, docx_final = resolve_target(md_path, args.company, args.title, args.output, args.root)

    # md 檔名同步成規範名（維持 md 與 docx 一對一配對不變量：md = docx 去掉「_CV」）
    if md_final != md_path:
        md_final.parent.mkdir(parents=True, exist_ok=True)
        if md_final.exists():
            print(f"提示：目標檔已存在，保留原檔不覆寫：{md_final}")
        else:
            md_path.rename(md_final)
            print(f"已改名：{md_path.name} → {md_final.name}")

    build(md_final, docx_final)


if __name__ == "__main__":
    main()

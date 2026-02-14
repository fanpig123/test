#!/usr/bin/env python3
"""整理病历与发票文件并生成报销汇总表（基于文件内容识别）。"""

from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import shutil
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.sax.saxutils import escape

MEDICAL_KEYWORDS = ("病历", "门诊", "住院", "出院记录", "诊断", "患者")
INVOICE_KEYWORDS = ("发票", "票据", "收据", "金额", "价税", "税额")
PERSON_PATTERNS = [
    re.compile(r"(?:姓名|患者姓名|患者|就诊人)\s*[:：]\s*([\u4e00-\u9fff]{2,8})"),
]
DATE_PATTERNS = [
    re.compile(r"(20\d{2})[-_.年/](\d{1,2})[-_.月/](\d{1,2})"),
    re.compile(r"(20\d{2})(\d{2})(\d{2})"),
]
CONTENT_EXTENSIONS = {
    ".pdf",
    ".png", ".jpg", ".jpeg", ".jfif", ".bmp", ".gif", ".webp",
    ".tif", ".tiff",
    ".heic", ".heif", ".heix",
}


@dataclass
class GroupStat:
    date: str
    person: str
    medical_count: int = 0
    invoice_count: int = 0


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def detect_type_from_text(text: str) -> str | None:
    medical_score = sum(1 for k in MEDICAL_KEYWORDS if k in text)
    invoice_score = sum(1 for k in INVOICE_KEYWORDS if k in text)
    if medical_score == 0 and invoice_score == 0:
        return None
    return "病历" if medical_score >= invoice_score else "发票"


def parse_date_from_text(text: str) -> str | None:
    for pattern in DATE_PATTERNS:
        for m in pattern.finditer(text):
            year, month, day = (int(m.group(1)), int(m.group(2)), int(m.group(3)))
            try:
                parsed = dt.date(year, month, day)
                return parsed.strftime("%Y-%m-%d")
            except ValueError:
                continue
    return None


def parse_person_from_text(text: str) -> str | None:
    for pattern in PERSON_PATTERNS:
        m = pattern.search(text)
        if m:
            return m.group(1)

    # 回退：提取首个疑似中文姓名（2-4 字）
    for m in re.finditer(r"(?<![\u4e00-\u9fff])([\u4e00-\u9fff]{2,4})(?![\u4e00-\u9fff])", text):
        token = m.group(1)
        if token not in {"门诊", "住院", "病历", "发票", "收据", "医院", "金额", "税额", "项目"}:
            return token
    return None


def sanitize_filename(name: str) -> str:
    return re.sub(r"[\\/:*?\"<>|]", "_", name).strip() or "未命名"


def resolve_duplicate(dest: Path) -> Path:
    if not dest.exists():
        return dest
    stem = dest.stem
    suffix = dest.suffix
    idx = 1
    while True:
        candidate = dest.with_name(f"{stem}_{idx}{suffix}")
        if not candidate.exists():
            return candidate
        idx += 1


def iter_files(root: Path, excluded_roots: Iterable[Path]) -> Iterable[Path]:
    excluded = {p.resolve() for p in excluded_roots}
    for dirpath, dirnames, filenames in os.walk(root):
        current = Path(dirpath).resolve()
        dirnames[:] = [d for d in dirnames if (current / d).resolve() not in excluded]
        for filename in filenames:
            yield current / filename


def extract_pdf_text(path: Path) -> str:
    texts: list[str] = []

    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(path))
        for page in reader.pages:
            texts.append(page.extract_text() or "")
    except Exception:
        pass

    if not any(t.strip() for t in texts):
        try:
            import pdfplumber  # type: ignore

            with pdfplumber.open(str(path)) as pdf:
                for page in pdf.pages:
                    texts.append(page.extract_text() or "")
        except Exception:
            pass

    return normalize_text("\n".join(texts))


def extract_image_text(path: Path) -> str:
    try:
        from PIL import Image  # type: ignore
        import pytesseract  # type: ignore

        image = Image.open(path)
        text = pytesseract.image_to_string(image, lang="chi_sim+eng")
        return normalize_text(text)
    except Exception:
        return ""


def extract_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return extract_pdf_text(path)
    if suffix in CONTENT_EXTENSIONS:
        return extract_image_text(path)
    return ""


def write_simple_xlsx(path: Path, headers: list[str], rows: list[list[str]]) -> None:
    def col_name(index: int) -> str:
        name = ""
        while index:
            index, r = divmod(index - 1, 26)
            name = chr(65 + r) + name
        return name

    shared: list[str] = []
    shared_map: dict[str, int] = {}

    def shared_idx(value: str) -> int:
        if value in shared_map:
            return shared_map[value]
        shared_map[value] = len(shared)
        shared.append(value)
        return shared_map[value]

    all_rows = [headers] + rows
    row_xml = []
    for r_idx, row in enumerate(all_rows, start=1):
        cells = []
        for c_idx, val in enumerate(row, start=1):
            ref = f"{col_name(c_idx)}{r_idx}"
            idx = shared_idx(str(val))
            cells.append(f'<c r="{ref}" t="s"><v>{idx}</v></c>')
        row_xml.append(f'<row r="{r_idx}">{"".join(cells)}</row>')

    worksheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetData>' + "".join(row_xml) + '</sheetData></worksheet>'
    )
    sst_items = "".join(f"<si><t>{escape(s)}</t></si>" for s in shared)
    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared)}" uniqueCount="{len(shared)}">{sst_items}</sst>'
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="汇总" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        '</Relationships>'
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '</Types>'
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/worksheets/sheet1.xml", worksheet_xml)
        zf.writestr("xl/sharedStrings.xml", shared_xml)


def main() -> None:
    parser = argparse.ArgumentParser(description="扫描图片/PDF中的文本，按就诊日期+就诊人归档并生成报销汇总表。")
    parser.add_argument("source", nargs="?", default=".", help="要扫描的根目录，默认当前目录")
    parser.add_argument("--output", default=".", help="输出目录根路径，默认当前目录")
    args = parser.parse_args()

    source_root = Path(args.source).resolve()
    output_root = Path(args.output).resolve()
    reimburse_root = output_root / "报销"
    unresolved_root = reimburse_root / "待人工确认"
    reimburse_root.mkdir(parents=True, exist_ok=True)
    unresolved_root.mkdir(parents=True, exist_ok=True)

    stats: dict[tuple[str, str], GroupStat] = {}
    unresolved_count = 0

    for file_path in iter_files(source_root, excluded_roots=[reimburse_root]):
        if (not file_path.is_file()) or (file_path.suffix.lower() not in CONTENT_EXTENSIONS):
            continue

        text = extract_text(file_path)
        kind = detect_type_from_text(text)
        date = parse_date_from_text(text)
        person = parse_person_from_text(text)

        if not (kind and date and person):
            dest = resolve_duplicate(unresolved_root / file_path.name)
            shutil.copy2(file_path, dest)
            unresolved_count += 1
            continue

        folder_name = sanitize_filename(f"{date}_{person}")
        target_dir = reimburse_root / folder_name / kind
        target_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(file_path, resolve_duplicate(target_dir / file_path.name))

        key = (date, person)
        if key not in stats:
            stats[key] = GroupStat(date=date, person=person)
        if kind == "病历":
            stats[key].medical_count += 1
        else:
            stats[key].invoice_count += 1

    rows = []
    for key in sorted(stats.keys(), key=lambda x: (x[0], x[1])):
        group = stats[key]
        folder_name = sanitize_filename(f"{group.date}_{group.person}")
        reimbursable = "是" if group.medical_count > 0 and group.invoice_count > 0 else "否"
        rows.append([folder_name, group.date, group.person, str(group.medical_count), str(group.invoice_count), reimbursable])

    rows.append(["待人工确认", "-", "-", "-", str(unresolved_count), "否"])
    summary_path = reimburse_root / "报销汇总.xlsx"
    headers = ["目录名", "就诊日期", "就诊人", "病历文件数", "发票文件数", "是否可报销"]
    write_simple_xlsx(summary_path, headers, rows)

    print(f"已完成整理，共创建 {len(stats)} 个就诊目录。")
    print(f"待人工确认文件：{unresolved_count} 个")
    print(f"报销目录：{reimburse_root}")
    print(f"汇总表：{summary_path}")


if __name__ == "__main__":
    main()

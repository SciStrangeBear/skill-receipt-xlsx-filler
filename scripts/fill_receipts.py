#!/usr/bin/env python3
"""Fill a Chinese reimbursement workbook from PDF invoice files."""

from __future__ import annotations

import argparse
import copy
import datetime as dt
import re
import shutil
import sys
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterable

try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
except ModuleNotFoundError as exc:
    raise SystemExit("Missing dependency: openpyxl. Use the bundled Codex Python runtime.") from exc

try:
    from pypdf import PdfReader
except ModuleNotFoundError as exc:
    raise SystemExit("Missing dependency: pypdf. Use the bundled Codex Python runtime.") from exc


CATEGORIES = ["生活用品", "教学资料", "办公用品", "膳食", "培训费用", "交通", "招待", "杂费"]

CATEGORY_KEYWORDS = {
    "教学资料": ["教学资料", "书籍", "图书", "教材", "教学", "课程", "印刷品"],
    "办公用品": ["办公用品", "工具", "办公", "文具", "耗材", "打印", "胶水", "卡尺", "收纳", "垃圾桶"],
    "生活用品": ["生活用品", "生活", "日用", "家居", "清洁"],
    "膳食": ["膳食", "餐", "饭", "食品", "外卖"],
    "培训费用": ["培训费用", "培训", "报名", "课程费"],
    "交通": ["交通", "车票", "高铁", "机票", "打车", "地铁"],
    "招待": ["招待", "接待", "宴请"],
}


@dataclass
class Invoice:
    pdf: Path
    text: str
    description: str
    category: str
    amount: Decimal
    invoice_date: dt.datetime
    company: str


def normalize(value: object) -> str:
    return re.sub(r"\s+", "", str(value or ""))


def extract_pdf_text(path: Path) -> str:
    reader = PdfReader(str(path))
    return "\n".join(page.extract_text() or "" for page in reader.pages)


def parse_amount(text: str) -> Decimal:
    amounts = re.findall(r"[¥￥]\s*([0-9]+(?:\.[0-9]{1,2})?)", text)
    if not amounts:
        raise ValueError("no RMB amount found")
    try:
        return Decimal(amounts[-1]).quantize(Decimal("0.01"))
    except InvalidOperation as exc:
        raise ValueError(f"invalid amount: {amounts[-1]}") from exc


def parse_date(text: str) -> dt.datetime:
    match = re.search(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", text)
    if not match:
        raise ValueError("no invoice date found")
    year, month, day = map(int, match.groups())
    return dt.datetime(year, month, day)


def parse_company(text: str) -> str:
    compact_lines = [normalize(line) for line in text.splitlines() if normalize(line)]
    for line in compact_lines:
        companies = re.findall(r"[\u4e00-\u9fffA-Za-z0-9（）()]+?公司", line)
        if len(companies) >= 2:
            return companies[0]
    for line in compact_lines:
        match = re.search(r"([\u4e00-\u9fffA-Za-z0-9（）()]+?公司)", line)
        if match:
            return match.group(1)
    raise ValueError("no seller company found")


def split_filename(stem: str) -> tuple[str, str]:
    for sep in ("_", "-", "－", "—"):
        if sep in stem:
            prefix, rest = stem.split(sep, 1)
            return prefix.strip(), rest.strip() or stem
    return "", stem.strip()


def detect_category(pdf: Path, text: str, default_category: str | None = None) -> str:
    prefix, _ = split_filename(pdf.stem)
    haystacks = [prefix, pdf.stem, text]
    for haystack in haystacks:
        normalized = normalize(haystack)
        if normalized in CATEGORIES:
            return normalized
        for category, keywords in CATEGORY_KEYWORDS.items():
            if any(keyword in normalized for keyword in keywords):
                return category
    if default_category:
        return default_category
    raise ValueError("category not detected")


def parse_invoice(pdf: Path, default_category: str | None) -> Invoice:
    text = extract_pdf_text(pdf)
    _, description = split_filename(pdf.stem)
    return Invoice(
        pdf=pdf,
        text=text,
        description=description,
        category=detect_category(pdf, text, default_category),
        amount=parse_amount(text),
        invoice_date=parse_date(text),
        company=parse_company(text),
    )


def find_workbook(folder: Path, explicit: Path | None = None) -> Path:
    if explicit:
        return explicit
    candidates = [
        path
        for path in folder.glob("*.xlsx")
        if not path.name.startswith("~$") and not path.name.endswith(".filled.xlsx") and not path.name.endswith(".bak.xlsx")
    ]
    if len(candidates) != 1:
        names = ", ".join(path.name for path in candidates) or "none"
        raise SystemExit(f"Expected exactly one .xlsx workbook, found {len(candidates)}: {names}")
    return candidates[0]


def find_header(ws) -> tuple[int, dict[str, int]]:
    required = {"下单日期", "说明", "开票公司", "开票日期"}
    for row in range(1, ws.max_row + 1):
        mapping = {}
        for col in range(1, ws.max_column + 1):
            value = normalize(ws.cell(row, col).value)
            if value:
                mapping[value] = col
        if required.issubset(mapping):
            return row, mapping
    raise SystemExit("Could not find reimbursement header row.")


def find_data_end(ws, header_row: int, header: dict[str, int]) -> int:
    total_col = header.get("合计") or header.get("总计")
    for row in range(header_row + 1, ws.max_row + 1):
        row_values = [normalize(ws.cell(row, col).value) for col in range(1, ws.max_column + 1)]
        if "小计" in row_values or "总计" in row_values:
            return row - 1
        if total_col and normalize(ws.cell(row, total_col).value) in {"小计", "总计"}:
            return row - 1
    return ws.max_row


def is_empty_data_row(ws, row: int, columns: Iterable[int]) -> bool:
    return all(ws.cell(row, col).value in (None, "") for col in columns)


def copy_row_style(ws, source_row: int, target_row: int) -> None:
    for col in range(1, ws.max_column + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy.copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy.copy(source.alignment)
        if source.border:
            target.border = copy.copy(source.border)
        if source.fill:
            target.fill = copy.copy(source.fill)
        if source.font:
            target.font = copy.copy(source.font)


def ensure_rows(ws, header_row: int, data_end: int, needed: int) -> list[int]:
    key_cols = list(range(1, ws.max_column + 1))
    empty_rows = [row for row in range(header_row + 1, data_end + 1) if is_empty_data_row(ws, row, key_cols)]
    if len(empty_rows) >= needed:
        return empty_rows[:needed]

    insert_at = data_end + 1
    template_row = empty_rows[-1] if empty_rows else header_row + 1
    missing = needed - len(empty_rows)
    ws.insert_rows(insert_at, missing)
    for offset in range(missing):
        row = insert_at + offset
        copy_row_style(ws, template_row, row)
        empty_rows.append(row)
    return empty_rows


def clear_existing(ws, header_row: int, data_end: int, header: dict[str, int]) -> None:
    columns = {
        header.get("下单日期"),
        header.get("说明"),
        header.get("开票公司"),
        header.get("开票日期"),
        header.get("合计"),
        header.get("发票数量"),
        *[header.get(category) for category in CATEGORIES],
    }
    columns.discard(None)
    for row in range(header_row + 1, data_end + 1):
        for col in columns:
            ws.cell(row, col).value = None


def update_subtotal_formula(ws, header_row: int, header: dict[str, int]) -> None:
    total_col = header.get("合计")
    if not total_col:
        return
    total_letter = get_column_letter(total_col)
    for row in range(header_row + 1, ws.max_row + 1):
        row_values = [normalize(ws.cell(row, col).value) for col in range(1, ws.max_column + 1)]
        if "小计" in row_values:
            ws.cell(row, total_col).value = f"=SUM({total_letter}{header_row + 1}:{total_letter}{row - 1})"
            return


def fill_workbook(workbook: Path, invoices: list[Invoice], output: Path, clear: bool) -> list[tuple[Invoice, int]]:
    wb = load_workbook(workbook)
    ws = wb.active
    header_row, header = find_header(ws)
    data_end = find_data_end(ws, header_row, header)
    if clear:
        clear_existing(ws, header_row, data_end, header)
    rows = ensure_rows(ws, header_row, data_end, len(invoices))
    category_cols = [header[category] for category in CATEGORIES if category in header]
    filled: list[tuple[Invoice, int]] = []

    for invoice, row in zip(invoices, rows):
        ws.cell(row, header["下单日期"]).value = invoice.invoice_date
        ws.cell(row, header["说明"]).value = invoice.description
        ws.cell(row, header["开票公司"]).value = invoice.company
        ws.cell(row, header["开票日期"]).value = invoice.invoice_date
        if invoice.category not in header:
            raise SystemExit(f"Workbook has no category column for {invoice.category}.")
        for col in category_cols:
            ws.cell(row, col).value = None
        ws.cell(row, header[invoice.category]).value = float(invoice.amount)
        if "合计" in header and category_cols:
            start = get_column_letter(min(category_cols))
            end = get_column_letter(max(category_cols))
            ws.cell(row, header["合计"]).value = f"=SUM({start}{row}:{end}{row})"
        if "发票数量" in header:
            ws.cell(row, header["发票数量"]).value = 1
        filled.append((invoice, row))

    update_subtotal_formula(ws, header_row, header)
    wb.save(output)
    return filled


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", nargs="?", default=".", help="Folder containing one .xlsx workbook and PDF invoices.")
    parser.add_argument("--workbook", type=Path, help="Specific workbook path if the folder has multiple .xlsx files.")
    parser.add_argument("--output", type=Path, help="Output workbook path. Defaults to <workbook>.filled.xlsx.")
    parser.add_argument("--in-place", action="store_true", help="Overwrite the source workbook after creating a .bak.xlsx backup.")
    parser.add_argument("--default-category", choices=CATEGORIES, help="Category to use when a PDF cannot be categorized.")
    parser.add_argument("--clear-existing", action="store_true", help="Clear existing reimbursement data rows before filling.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    folder = Path(args.folder).resolve()
    workbook = find_workbook(folder, args.workbook.resolve() if args.workbook else None)
    pdfs = sorted(folder.glob("*.pdf"))
    if not pdfs:
        raise SystemExit("No PDF invoices found.")

    invoices = []
    errors = []
    for pdf in pdfs:
        try:
            invoices.append(parse_invoice(pdf, args.default_category))
        except Exception as exc:  # noqa: BLE001 - print all parse failures together for the operator.
            errors.append((pdf, exc))
    if errors:
        for pdf, exc in errors:
            print(f"ERROR {pdf.name}: {exc}", file=sys.stderr)
        raise SystemExit(f"Could not parse {len(errors)} PDF(s).")

    if args.in_place:
        backup = workbook.with_suffix(".bak.xlsx")
        shutil.copy2(workbook, backup)
        output = workbook
    else:
        output = args.output or workbook.with_name(f"{workbook.stem}.filled.xlsx")

    filled = fill_workbook(workbook, invoices, output, args.clear_existing)
    print(f"Workbook: {workbook}")
    print(f"Output:   {output}")
    for invoice, row in filled:
        date_text = invoice.invoice_date.strftime("%Y-%m-%d")
        print(f"row {row}: {invoice.pdf.name} | {invoice.category} | {invoice.amount} | {invoice.company} | {date_text}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

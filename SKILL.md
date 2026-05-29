---
name: receipt-xlsx-filler
description: Read PDF invoices in a folder and fill a reimbursement Excel workbook. Use when Codex needs to process Chinese electronic invoice PDFs and populate .xlsx reimbursement columns such as 下单日期, 说明, 开票公司, 开票日期, and category amount columns including 生活用品, 教学资料, 办公用品, 膳食, 培训费用, 交通, 招待, or 杂费.
---

# Receipt XLSX Filler

## Workflow

Use `scripts/fill_receipts.py` for deterministic filling instead of rewriting extraction code.

1. Identify the target folder. Default to the current working directory unless the user names another folder.
2. Confirm the folder contains one reimbursement `.xlsx` workbook and one or more `.pdf` invoice files. Ignore temporary Excel lock files whose names start with `~$`.
3. Run the script with the bundled Codex Python when available, because it includes `openpyxl` and `pypdf`:

```powershell
& 'C:\Users\Zhang Xudong\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\Zhang Xudong\.codex\skills\receipt-xlsx-filler\scripts\fill_receipts.py' 'C:\path\to\folder'
```

4. Review the printed summary. It should list each PDF, parsed amount, category, company, date, and destination Excel row.
5. Deliver the generated `.filled.xlsx` file unless the user explicitly asked to overwrite. Use `--in-place` only when overwrite is requested; the script creates a `.bak.xlsx` backup first.

## What The Script Fills

The script finds the header row by looking for `下单日期`, `说明`, `开票公司`, and `开票日期`, then fills:

- `下单日期`: invoice date by default, because many JD invoice PDFs expose 开票日期 but not a separate order date.
- `说明`: PDF filename stem with a leading category prefix removed, for example `书籍_认识电影.pdf` becomes `认识电影`.
- `开票公司`: seller company parsed from the invoice text.
- `开票日期`: invoice date parsed from `YYYY年MM月DD日`.
- Category amount column: fills the total price into the detected category column.
- `合计`: writes a row-level `SUM` formula across category columns when the workbook has a `合计` column.
- `发票数量`: writes `1` when that column exists.

## Category Rules

Prefer explicit category cues from the filename before invoice text. If the filename starts with `类别_说明.pdf`, use the prefix as the strongest signal.

Built-in mappings:

- `书籍`, `图书`, `教材`, `教学`, `课程`, `印刷品` -> `教学资料`
- `工具`, `办公`, `文具`, `耗材`, `打印`, `胶水`, `卡尺`, `收纳`, `垃圾桶` -> `办公用品`
- `生活`, `日用`, `家居`, `清洁` -> `生活用品`
- `餐`, `饭`, `食品`, `外卖`, `膳食` -> `膳食`
- `培训`, `报名`, `课程费` -> `培训费用`
- `交通`, `车票`, `高铁`, `机票`, `打车`, `地铁` -> `交通`
- `招待`, `接待`, `宴请` -> `招待`

If a category is ambiguous, rerun with `--default-category <列名>` or rename the PDF with an explicit prefix such as `办公用品_订书机.pdf`.

## Useful Options

```powershell
# Write to a chosen output file
python scripts/fill_receipts.py . --output 报销单_已填写.xlsx

# Overwrite the source workbook after creating a .bak.xlsx backup
python scripts/fill_receipts.py . --in-place

# Force uncategorized PDFs into one column
python scripts/fill_receipts.py . --default-category 办公用品

# Start by clearing previously filled data rows
python scripts/fill_receipts.py . --clear-existing
```

## Verification

After running, open the filled workbook with `openpyxl` or Excel-facing inspection:

- Check that all PDFs appear in the script summary.
- Check that each amount went into exactly one category column.
- Check that `合计` formulas cover the category columns and that subtotal formulas still refer to the filled data range.
- Tell the user if any PDF could not be parsed or categorized.

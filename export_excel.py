"""
export_excel.py — Step 5: Excel 导出
对应规格：docs/SPEC_02_excel_export.md
"""

import argparse
import json
import re
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 样式常量 ───────────────────────────────────────────────────────────────────

FILL_YELLOW  = PatternFill("solid", fgColor="FFFF00")   # requires_review
FILL_ORANGE  = PatternFill("solid", fgColor="FFA500")   # confidence < 0.6
FILL_RED     = PatternFill("solid", fgColor="FF6666")   # ERROR
FILL_GRAY    = PatternFill("solid", fgColor="DDDDDD")   # N/A
FILL_HEADER  = PatternFill("solid", fgColor="1F4E79")
FONT_HEADER  = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
FONT_GRAY    = Font(color="999999")
FONT_NORMAL  = Font(name="微软雅黑", size=10)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

THIN = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ── Sheet 1 列定义（顺序与 SPEC_02 §2.2 一致）──────────────────────────────────

COLUMNS = [
    ("凭证编号",    "doc_id",             12),
    ("源文件名",    "source_file",        20),
    ("页码",        "page",                6),
    ("凭证类型",    "document_type",      14),
    ("开票日期",    "issue_date",         14),
    ("费用类型",    "expense_category",   12),
    ("商户/酒店名称","merchant_name",      22),
    ("出行城市",    "city",               10),
    ("发票代码",    "invoice_code",       16),
    ("发票号码",    "invoice_number",     16),
    ("金额(不含税)","subtotal_amount",    14),
    ("税额",        "tax_amount",         10),
    ("合计金额",    "total_amount",       14),
    ("货币",        "currency",            8),
    ("明细说明",    "line_items_summary", 40),
    ("备注",        "remarks",            16),
    ("OCR置信度",   "ocr_confidence",     12),
    ("需人工核查",  "requires_review",    12),
    ("核查原因",    "review_reason",      30),
]


def _row_fill(record: dict):
    """决定整行的背景色（优先级：ERROR > requires_review）。"""
    if any(str(v) == "ERROR" for v in record.values()):
        return FILL_RED
    if record.get("requires_review"):
        conf = record.get("ocr_confidence", 1.0)
        if isinstance(conf, float) and conf < 0.6:
            return FILL_ORANGE
        return FILL_YELLOW
    return None


def _cell_fill(field: str, val):
    """特定字段的单元格色（N/A 灰色）。"""
    if val == "N/A":
        return FILL_GRAY
    return None


def write_sheet1(ws, records: list[dict]):
    ws.title = "费用汇总表"

    # 标题行
    ws.row_dimensions[1].height = 28
    for col_idx, (header, _, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(1, col_idx, header)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # 数据行
    for row_idx, record in enumerate(records, start=2):
        row_fill = _row_fill(record)
        for col_idx, (_, field, _) in enumerate(COLUMNS, start=1):
            raw = record.get(field, "")
            val = raw if raw != "" else "—"

            # 布尔值本地化
            if field == "requires_review":
                val = "是" if raw else "否"

            # 置信度保留2位小数
            if field == "ocr_confidence" and isinstance(raw, float):
                val = f"{raw:.2%}"

            cell = ws.cell(row_idx, col_idx, val)
            cell.font = FONT_NORMAL
            cell.border = BORDER
            cell.alignment = (ALIGN_CENTER
                              if field in ("page", "currency", "ocr_confidence",
                                           "requires_review", "doc_id")
                              else ALIGN_LEFT)

            # 优先用行色，再看单元格色
            fill = _cell_fill(field, val) or row_fill
            if fill:
                cell.fill = fill
            if val == "N/A":
                cell.font = FONT_GRAY

        ws.row_dimensions[row_idx].height = 18

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{len(records)+1}"


def write_sheet2(ws, records: list[dict]):
    ws.title = "统计摘要"

    def _amt(v):
        try:
            return float(str(v).replace("*", "").replace(",", ""))
        except Exception:
            return 0.0

    # 按费用类型汇总
    cat_totals: dict[str, list] = {}
    for r in records:
        cat = r.get("expense_category", "其他")
        cat_totals.setdefault(cat, []).append(_amt(r.get("total_amount", 0)))

    headers = ["费用类型", "笔数", "合计金额(CNY)"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(1, ci, h)
        c.fill = FILL_HEADER
        c.font = FONT_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER

    row = 2
    grand_total = 0.0
    grand_count = 0
    for cat, amts in sorted(cat_totals.items()):
        s = sum(amts)
        grand_total += s
        grand_count += len(amts)
        for ci, val in enumerate([cat, len(amts), f"{s:,.2f}"], 1):
            c = ws.cell(row, ci, val)
            c.font = FONT_NORMAL
            c.border = BORDER
            c.alignment = ALIGN_CENTER
        row += 1

    # 合计行
    for ci, val in enumerate(["合计", grand_count, f"{grand_total:,.2f}"], 1):
        c = ws.cell(row, ci, val)
        c.font = Font(bold=True, name="微软雅黑", size=10)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.border = BORDER
        c.alignment = ALIGN_CENTER
    row += 2

    # 需人工核查列表
    review_records = [r for r in records if r.get("requires_review")]
    if review_records:
        ws.cell(row, 1, "需人工核查凭证").font = Font(bold=True)
        row += 1
        for ci, h in enumerate(["凭证编号", "源文件名", "核查原因"], 1):
            c = ws.cell(row, ci, h)
            c.fill = FILL_HEADER
            c.font = FONT_HEADER
            c.border = BORDER
        row += 1
        for r in review_records:
            for ci, field in enumerate(["doc_id", "source_file", "review_reason"], 1):
                c = ws.cell(row, ci, r.get(field, ""))
                c.font = FONT_NORMAL
                c.border = BORDER
            row += 1

    # OCR 整体置信度
    confs = [r["ocr_confidence"] for r in records
             if isinstance(r.get("ocr_confidence"), float)]
    if confs:
        row += 1
        ws.cell(row, 1, "OCR整体平均置信度").font = Font(bold=True)
        ws.cell(row, 2, f"{sum(confs)/len(confs):.2%}")

    for col in ["A", "B", "C"]:
        ws.column_dimensions[col].width = 28


def write_sheet3(ws, records: list[dict]):
    ws.title = "原始OCR数据"
    ws.cell(1, 1, "原始OCR文本（供排查用）").font = Font(bold=True)
    for row_idx, r in enumerate(records, start=2):
        ws.cell(row_idx, 1, r.get("source_file", ""))
        ws.cell(row_idx, 2, r.get("page", ""))
        raw_lines = r.get("_raw_lines", [])
        ws.cell(row_idx, 3, " | ".join(raw_lines))
        ws.cell(row_idx, 4, str(r.get("ocr_confidence", "")))
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["C"].width = 80


def export_excel(records: list[dict], output_path: str,
                 employee_name: str = "unknown",
                 include_raw: bool = True):
    wb = openpyxl.Workbook()
    # 删除默认 sheet
    wb.remove(wb.active)

    ws1 = wb.create_sheet()
    write_sheet1(ws1, records)

    ws2 = wb.create_sheet()
    write_sheet2(ws2, records)

    if include_raw:
        ws3 = wb.create_sheet()
        write_sheet3(ws3, records)

    wb.save(output_path)
    print(f"Excel 已保存: {output_path}  ({len(records)} 条记录)")


# ── CLI ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="PDF/图片批量 OCR → Excel")
    parser.add_argument("--input", "-i", required=True,
                        help="输入文件夹或单个 PDF/图片")
    parser.add_argument("--output", "-o", default="reports",
                        help="输出文件夹（默认 reports/）")
    parser.add_argument("--employee", default="unknown",
                        help="员工姓名，用于文件命名")
    parser.add_argument("--date-from", default=None)
    parser.add_argument("--date-to",   default=None)
    parser.add_argument("--no-red-seal", action="store_true")
    args = parser.parse_args()

    from extractor import process_file
    from auditor import audit_batch

    input_path = Path(args.input)
    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    # 收集文件
    if input_path.is_file():
        files = [input_path]
    else:
        exts = {".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".tiff"}
        files = sorted(p for p in input_path.iterdir()
                       if p.suffix.lower() in exts)

    if not files:
        print("未找到可处理的文件。")
        return

    all_records = []
    doc_counter = 1
    for f in files:
        print(f"处理: {f.name} ...", end=" ", flush=True)
        try:
            recs = process_file(str(f),
                                doc_id=f"DOC-{doc_counter:03d}",
                                remove_red_seal=not args.no_red_seal)
            recs = audit_batch(recs)
            all_records.extend(recs)
            doc_counter += len(recs)
            print(f"完成 ({len(recs)} 页)")
        except Exception as e:
            print(f"失败: {e}")

    if not all_records:
        print("没有成功处理任何记录。")
        return

    # 日期过滤
    if args.date_from or args.date_to:
        from dateutil.parser import parse as dp
        date_from = dp(args.date_from) if args.date_from else None
        date_to   = dp(args.date_to)   if args.date_to   else None
        def in_range(r):
            d = r.get("issue_date", "")
            if not d or d in ("—", "N/A", "ERROR"):
                return True
            try:
                dt = dp(d)
                if date_from and dt < date_from:
                    return False
                if date_to   and dt > date_to:
                    return False
            except Exception:
                pass
            return True
        all_records = [r for r in all_records if in_range(r)]

    date_str = datetime.now().strftime("%Y%m%d")
    out_file = output_dir / f"expense_report_{args.employee}_{date_str}.xlsx"
    export_excel(all_records, str(out_file), employee_name=args.employee)


if __name__ == "__main__":
    main()

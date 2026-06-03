"""
json_to_excel.py — 新管道：Umi-OCR 输出(.txt/.jsonl) → DeepSeek 抽取 → 审计底稿 Excel

跳过 OCR（Umi-OCR 已产出文本），用 DeepSeek API 从混乱文本中抽取结构化字段。

数据库设计（星型模型，对齐 某员工出差记录_格式模板.xlsx）：
  事实表「费用明细」= 单笔交易粒度（一张票/一段行程/一晚住宿 = 一行）
    - 唯一真相，规范化存储
    - 类型分表（机票/火车票/出租车/酒店）和数透图由代码自动派生
  本轮抽取核心字段；时间/里程/车号 与 审计判断列（行程判断/问题类型/问题发现）留待下游。

数据结构认知：
  1 个 PDF = 1 张报销单
    - 第 1 页：上汽通用报销封面（报销单号 SZZQ...、姓名、工号、合计金额）
    - 后续页：堆叠拍摄的票据（高铁/出租车/过路费/酒店…）

用法：
  python json_to_excel.py --input 售后拍凭 --output excel_result --employee 连辰芪
  python json_to_excel.py --input 售后拍凭 --no-llm --limit 3      # 降级/调试
"""

import os
import re
import json
import argparse
from pathlib import Path
from datetime import datetime

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    import colorama
    from colorama import Fore, Style
    colorama.init(autoreset=True)
except ImportError:
    class _N:
        def __getattr__(self, _): return ""
    Fore = Style = _N()


# ══ 1. 读取 Umi-OCR 输出 ══════════════════════════════════════════════════════

def parse_source_name(ocr_filename: str) -> str:
    """[OCR]_66100_20260603_1228.txt → 66100.pdf"""
    m = re.match(r"\[OCR\]_(.+?)_\d{8}_\d{4}", ocr_filename)
    base = m.group(1) if m else Path(ocr_filename).stem
    return f"{base}.pdf"


def load_text(txt_path: Path) -> str:
    raw = txt_path.read_text(encoding="utf-8", errors="ignore")
    lines = raw.splitlines()
    while lines and re.match(r"^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}\s*$", lines[0]):
        lines = lines[1:]
    return "\n".join(lines).strip()


def load_mean_confidence(jsonl_path: Path) -> float:
    if not jsonl_path.exists():
        return 0.0
    scores = []
    for line in jsonl_path.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
        except json.JSONDecodeError:
            continue
        for item in obj.get("data", []):
            if "score" in item:
                scores.append(float(item["score"]))
    return round(sum(scores) / len(scores), 4) if scores else 0.0


def collect_inputs(input_dir: Path) -> list[dict]:
    inputs = []
    for txt in sorted(input_dir.glob("*.txt")):
        jsonl = txt.with_suffix(".jsonl")
        inputs.append({
            "source_file": parse_source_name(txt.name),
            "text":        load_text(txt),
            "confidence":  load_mean_confidence(jsonl),
        })
    return inputs


# ══ 2. DeepSeek 交易级抽取 ════════════════════════════════════════════════════

# 类型枚举（与模板一致）
TYPE_ENUM = ["住宿费", "出租车", "火车票", "飞机票", "高速费", "加油费", "其他"]

SYSTEM_PROMPT = """你是一名差旅报销审计的信息抽取专家。
用户给你一份「报销单」的 OCR 文本（来自一个 PDF，多页，用 ≦ N ≧ 分隔页码）。
第 1 页通常是上汽通用汽车(SAIC-GM)报销封面，含：报销单号(形如 SZZQ24F228)、员工姓名、工号、合计金额。
后续页是堆叠拍摄的票据（高铁票/出租车发票/过路费发票/酒店水单等），OCR 文字混乱、有错字、可能多张挤在一起。

你的任务：把这份报销单拆成【单笔交易】列表。每张票/每段行程/每晚住宿 = 一笔交易。

严格输出以下 JSON（只输出 JSON，不要解释）：
{
  "report_no": "报销单号 SZZQ...；无则 null",
  "employee_name": "员工姓名(中文)；无则 null",
  "employee_id": "工号；无则 null",
  "total_amount": 封面合计金额(数字，无千分位逗号)；无则 null,
  "transactions": [
    {
      "type": "类型，必须是以下之一: 住宿费|出租车|火车票|飞机票|高速费|加油费|其他",
      "start_date": "开始/出行日期 YYYY-MM-DD；无则 null",
      "end_date": "结束日期(住宿为离店日)YYYY-MM-DD；非住宿一般等于start_date；无则 null",
      "amount": 该笔金额(数字)；无则 null,
      "from_place": "出发地城市；出租车/住宿可填所在城市；无则 null",
      "to_place": "目的地城市；出租车填所在城市；无则 null",
      "company": "公司名称：出租车公司/航空公司/酒店名/收费公司；无则 null",
      "remark": "简短备注，如票面模糊、车号遮挡等；无则空字符串"
    }
  ],
  "notes": "整单异常或不确定说明；无则空字符串"
}

规则：
- 金额一律数字类型，去掉 ¥ 和千分位逗号。
- 日期统一 YYYY-MM-DD。2024年12月13日 / 24-12-10 / 12/13/2024 都要正确归一到 2024 年。
- 类型只能用枚举值；过路费/通行费归为「高速费」；机票归「飞机票」；火车/高铁归「火车票」。
- 尽量逐张拆分交易；堆叠拍摄实在无法区分时，宁可合并成一笔并在 remark 注明，也不要编造。
- 不确定的字段填 null，绝不虚构发票号、金额、车号。"""


def call_deepseek(text: str, model: str = "deepseek-chat") -> dict:
    import requests
    key = os.environ.get("DEEPSEEK_API_KEY")
    if not key:
        raise RuntimeError("环境变量 DEEPSEEK_API_KEY 未设置")
    resp = requests.post(
        "https://api.deepseek.com/chat/completions",
        headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
        json={
            "model": model,
            "messages": [
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": text[:14000]},
            ],
            "response_format": {"type": "json_object"},
            "temperature": 0,
        },
        timeout=180,
    )
    resp.raise_for_status()
    return json.loads(resp.json()["choices"][0]["message"]["content"])


def _year_month(date_str):
    """从 YYYY-MM-DD 派生 (年, 月)。"""
    if not date_str:
        return None, None
    m = re.match(r"(\d{4})-(\d{1,2})-\d{1,2}", str(date_str))
    if m:
        return int(m.group(1)), int(m.group(2))
    return None, None


def extract_facts(inp: dict, use_llm: bool) -> list[dict]:
    """对单份报销单抽取，返回【交易级事实行】列表。"""
    src = inp["source_file"]
    conf = inp["confidence"]

    def make_row(report_no, emp, emp_id, tx, review, reason):
        y, mth = _year_month(tx.get("start_date"))
        return {
            "源文件":      src,
            "报销单号":    report_no,
            "员工姓名":    emp,
            "工号":        emp_id,
            "类型":        tx.get("type"),
            "年份":        y,
            "月份":        mth,
            "开始日期":    tx.get("start_date"),
            "结束日期":    tx.get("end_date"),
            "报销金额":    tx.get("amount"),
            "出发地":      tx.get("from_place"),
            "目的地":      tx.get("to_place"),
            "公司名称":    tx.get("company"),
            # ── 第二轮补充列（先留空，对齐模板）──
            "出发时间":    None,
            "结束时间":    None,
            "公里数/里程数": None,
            "车号/航班号":  None,
            # ── 下游审计列（先留空）──
            "行程判断":    None,
            "问题类型":    None,
            "问题发现":    None,
            # ── 备注 & 质量列 ──
            "备注":        tx.get("remark", ""),
            "OCR置信度":   conf,
            "需复核":      review,
            "复核原因":    reason,
        }

    if not use_llm:
        return [make_row(None, None, None, {"type": "其他"}, True, "未调用LLM(--no-llm)")]

    try:
        data = call_deepseek(inp["text"])
    except Exception as e:
        return [make_row(None, None, None, {"type": "其他"}, True, f"LLM抽取失败: {e}")]

    report_no = data.get("report_no")
    emp = data.get("employee_name")
    emp_id = data.get("employee_id")
    txs = data.get("transactions") or []

    if not txs:
        return [make_row(report_no, emp, emp_id, {"type": "其他"}, True,
                         "未抽取到任何交易")]

    rows = []
    extracted_total = 0.0
    for tx in txs:
        reasons = []
        if tx.get("type") not in TYPE_ENUM:
            reasons.append("类型异常")
        if tx.get("amount") is None:
            reasons.append("金额缺失")
        if conf and conf < 0.6:
            reasons.append(f"OCR低置信({conf:.2f})")
        try:
            extracted_total += float(tx.get("amount") or 0)
        except (TypeError, ValueError):
            pass
        rows.append(make_row(report_no, emp, emp_id, tx,
                             bool(reasons), "; ".join(reasons)))

    # 交叉校验：明细加总 vs 封面合计（仅标注在报销单首行）
    #   - 明细 < 封面：可接受（部分票据未进OCR / 该单本就只含部分费用类型）→ 仅备注，不报警
    #   - 明细 > 封面：明细超出封面合计，属真异常 → 报警需复核
    total = data.get("total_amount")
    if total and rows:
        try:
            cover = float(total)
            diff = extracted_total - cover
            if diff > 1.0:  # 明细超出封面 → 异常
                note = f"明细合计{extracted_total:.2f}>封面{cover:.2f}(超支{diff:.2f})"
                rows[0]["需复核"] = True
                rows[0]["复核原因"] = (rows[0]["复核原因"] + "; " + note).strip("; ")
            elif diff < -1.0:  # 明细少于封面 → 可接受，仅记录差额供核对
                note = f"明细合计{extracted_total:.2f}/封面{cover:.2f}(差{-diff:.2f}，部分票据可能未录)"
                rows[0]["复核原因"] = (rows[0]["复核原因"] + "; " + note).strip("; ")
        except (TypeError, ValueError):
            pass
    return rows


# ══ 3. Excel 导出（事实表 + 派生视图）═══════════════════════════════════════════

FILL_HEADER = PatternFill("solid", fgColor="1F4E79")
FILL_YELLOW = PatternFill("solid", fgColor="FFF2CC")
FILL_SUBTOT = PatternFill("solid", fgColor="DCE6F1")
FONT_HEADER = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
FONT_BODY   = Font(name="微软雅黑", size=10)
FONT_BOLD   = Font(name="微软雅黑", bold=True, size=10)
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_L = Alignment(horizontal="left",   vertical="center", wrap_text=True)
THIN = Side(style="thin", color="CCCCCC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# 事实表列顺序（对齐模板）
FACT_COLUMNS = [
    ("源文件", 14), ("报销单号", 14), ("员工姓名", 10), ("工号", 9),
    ("类型", 9), ("年份", 7), ("月份", 6), ("开始日期", 12), ("结束日期", 12),
    ("报销金额", 11), ("出发地", 9), ("目的地", 9), ("公司名称", 24),
    ("出发时间", 9), ("结束时间", 9), ("公里数/里程数", 11), ("车号/航班号", 12),
    ("行程判断", 8), ("问题类型", 16), ("问题发现", 16),
    ("备注", 18), ("OCR置信度", 10), ("需复核", 7), ("复核原因", 22),
]
CENTER_COLS = {"工号","类型","年份","月份","开始日期","结束日期","报销金额",
               "出发地","目的地","出发时间","结束时间","公里数/里程数",
               "行程判断","OCR置信度","需复核"}


def _v(val):
    return "" if val in (None, "", []) else val


def _write_header(ws, headers):
    for ci, (title, width) in enumerate(headers, 1):
        c = ws.cell(1, ci, title)
        c.fill, c.font, c.alignment, c.border = FILL_HEADER, FONT_HEADER, ALIGN_C, BORDER
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"


def write_fact_sheet(wb, rows):
    ws = wb.create_sheet("费用明细")
    _write_header(ws, FACT_COLUMNS)
    for ri, row in enumerate(rows, 2):
        for ci, (col, _) in enumerate(FACT_COLUMNS, 1):
            val = row.get(col)
            if col == "需复核":
                val = "是" if val else "否"
            elif col == "OCR置信度":
                val = f"{val:.2%}" if val else ""
            else:
                val = _v(val)
            c = ws.cell(ri, ci, val)
            c.font, c.border = FONT_BODY, BORDER
            c.alignment = ALIGN_C if col in CENTER_COLS else ALIGN_L
            if row.get("需复核"):
                c.fill = FILL_YELLOW
    ws.auto_filter.ref = f"A1:{get_column_letter(len(FACT_COLUMNS))}{len(rows)+1}"
    return ws


# 派生类型分表的列子集
VIEW_COLUMNS = [
    ("源文件",14),("报销单号",14),("类型",9),("开始日期",12),("结束日期",12),
    ("报销金额",11),("出发地",9),("目的地",9),("公司名称",26),("备注",20),
]

def write_type_view(wb, rows, sheet_name, type_value):
    sub = [r for r in rows if r.get("类型") == type_value]
    if not sub:
        return
    ws = wb.create_sheet(sheet_name)
    _write_header(ws, VIEW_COLUMNS)
    ri = 2
    total = 0.0
    for row in sub:
        for ci, (col, _) in enumerate(VIEW_COLUMNS, 1):
            c = ws.cell(ri, ci, _v(row.get(col)))
            c.font, c.border = FONT_BODY, BORDER
            c.alignment = ALIGN_C if col in CENTER_COLS else ALIGN_L
        try:
            total += float(row.get("报销金额") or 0)
        except (TypeError, ValueError):
            pass
        ri += 1
    # 合计行
    for ci in range(1, len(VIEW_COLUMNS)+1):
        c = ws.cell(ri, ci)
        c.fill, c.border = FILL_SUBTOT, BORDER
    ws.cell(ri, 5, "合计").font = FONT_BOLD
    c = ws.cell(ri, 6, round(total, 2)); c.font = FONT_BOLD


def write_summary_pivot(wb, rows):
    """费用汇总：按类型、按年月。"""
    ws = wb.create_sheet("费用汇总", 0)  # 放最前
    # 按类型
    by_type = {}
    by_month = {}
    grand = 0.0
    for r in rows:
        amt = 0.0
        try:
            amt = float(r.get("报销金额") or 0)
        except (TypeError, ValueError):
            pass
        t = r.get("类型") or "其他"
        by_type.setdefault(t, [0, 0.0])
        by_type[t][0] += 1
        by_type[t][1] += amt
        y, m = r.get("年份"), r.get("月份")
        if y and m:
            key = f"{y}-{m:02d}"
            by_month[key] = by_month.get(key, 0.0) + amt
        grand += amt

    ws.cell(1, 1, "费用汇总（按类型）").font = FONT_BOLD
    for ci, h in enumerate(["费用类型", "笔数", "金额(CNY)", "占比"], 1):
        c = ws.cell(2, ci, h); c.fill, c.font, c.border, c.alignment = FILL_HEADER, FONT_HEADER, BORDER, ALIGN_C
    ri = 3
    for t in TYPE_ENUM:
        if t not in by_type:
            continue
        cnt, amt = by_type[t]
        pct = f"{amt/grand:.1%}" if grand else "0%"
        for ci, val in enumerate([t, cnt, round(amt, 2), pct], 1):
            c = ws.cell(ri, ci, val); c.font, c.border = FONT_BODY, BORDER; c.alignment = ALIGN_C
        ri += 1
    for ci, val in enumerate(["合计", sum(v[0] for v in by_type.values()), round(grand,2), "100%"], 1):
        c = ws.cell(ri, ci, val); c.font, c.border, c.fill = FONT_BOLD, BORDER, FILL_SUBTOT; c.alignment = ALIGN_C

    # 按月
    ri += 2
    ws.cell(ri, 1, "费用汇总（按月）").font = FONT_BOLD
    ri += 1
    for ci, h in enumerate(["年月", "金额(CNY)"], 1):
        c = ws.cell(ri, ci, h); c.fill, c.font, c.border, c.alignment = FILL_HEADER, FONT_HEADER, BORDER, ALIGN_C
    ri += 1
    for key in sorted(by_month):
        for ci, val in enumerate([key, round(by_month[key], 2)], 1):
            c = ws.cell(ri, ci, val); c.font, c.border = FONT_BODY, BORDER; c.alignment = ALIGN_C
        ri += 1

    for col, w in [("A",16),("B",10),("C",14),("D",8)]:
        ws.column_dimensions[col].width = w


def export(rows, out_path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_fact_sheet(wb, rows)                       # 事实表（唯一真相）
    write_type_view(wb, rows, "飞机票", "飞机票")     # 派生视图
    write_type_view(wb, rows, "火车票", "火车票")
    write_type_view(wb, rows, "出租车", "出租车")
    write_type_view(wb, rows, "酒店住宿", "住宿费")
    write_summary_pivot(wb, rows)                    # 数透（插到最前）
    wb.save(out_path)


# ══ 4. CLI ════════════════════════════════════════════════════════════════════

def main():
    ap = argparse.ArgumentParser(description="Umi-OCR输出 → DeepSeek交易级抽取 → 审计底稿Excel")
    ap.add_argument("--input", "-i", default="售后拍凭", help="含 .txt/.jsonl 的文件夹")
    ap.add_argument("--output", "-o", default="excel_result", help="Excel 输出文件夹")
    ap.add_argument("--employee", default="", help="员工姓名（文件命名用）")
    ap.add_argument("--no-llm", action="store_true", help="降级：不调 DeepSeek")
    ap.add_argument("--limit", type=int, default=0, help="只处理前 N 份（调试）")
    args = ap.parse_args()

    input_dir = Path(args.input)
    if not input_dir.exists():
        print(f"{Fore.RED}错误：找不到输入目录 {input_dir}{Style.RESET_ALL}")
        return

    inputs = collect_inputs(input_dir)
    if args.limit:
        inputs = inputs[:args.limit]
    if not inputs:
        print(f"{Fore.RED}未找到 .txt 文件{Style.RESET_ALL}")
        return

    use_llm = not args.no_llm
    if use_llm and not os.environ.get("DEEPSEEK_API_KEY"):
        print(f"{Fore.YELLOW}警告：DEEPSEEK_API_KEY 未设置，切换到 --no-llm{Style.RESET_ALL}")
        use_llm = False

    print(f"\n{Fore.CYAN}=== Umi-OCR → 审计底稿 管道 ==={Style.RESET_ALL}")
    print(f"输入: {input_dir}  报销单数: {len(inputs)}  LLM抽取: {'开' if use_llm else '关'}\n")

    all_rows = []
    for idx, inp in enumerate(inputs, 1):
        print(f"  [{idx}/{len(inputs)}] {inp['source_file']} ...", end=" ", flush=True)
        rows = extract_facts(inp, use_llm)
        all_rows.extend(rows)
        n_review = sum(1 for r in rows if r["需复核"])
        if n_review:
            print(f"{Fore.YELLOW}{len(rows)}笔交易, {n_review}笔需复核{Style.RESET_ALL}")
        else:
            print(f"{Fore.GREEN}{len(rows)}笔交易 OK{Style.RESET_ALL}")

    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    out_path = out_dir / f"audit_workpaper_{args.employee or 'all'}_{stamp}.xlsx"
    export(all_rows, str(out_path))

    n_review = sum(1 for r in all_rows if r["需复核"])
    print(f"\n{Fore.GREEN}已保存: {out_path}{Style.RESET_ALL}")
    print(f"  交易总数 {len(all_rows)} 笔，需复核 {n_review} 笔")


if __name__ == "__main__":
    main()

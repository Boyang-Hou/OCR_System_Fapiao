"""
main.py — CLI 总入口
用法：
  python main.py samples/66100.pdf              # 单文件
  python main.py 售后拍凭/ --save               # 批量处理整个文件夹
  python main.py 售后拍凭/ --employee 张三 --save
"""

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

import colorama
from colorama import Fore, Style

colorama.init(autoreset=True)

SUPPORTED_EXT = {".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".tiff"}
OUTPUT_DIR = Path("excel_result")


def collect_files(input_path: Path) -> list[Path]:
    if input_path.is_file():
        return [input_path]
    return sorted(p for p in input_path.iterdir()
                  if p.suffix.lower() in SUPPORTED_EXT)


def print_record(r: dict):
    flag = (Fore.RED   if any(str(v) == "ERROR" for v in r.values()) else
            Fore.YELLOW if r.get("requires_review") else
            Fore.GREEN)
    status = ("❌ ERROR"  if any(str(v) == "ERROR" for v in r.values()) else
              "⚠ 需复核" if r.get("requires_review") else
              "✓ 通过")
    print(f"  {flag}{status}{Style.RESET_ALL}  "
          f"[{r.get('document_type','?')}]  "
          f"金额={r.get('total_amount','—')}  "
          f"日期={r.get('issue_date','—')}  "
          f"置信度={r.get('ocr_confidence',0):.2%}")
    if r.get("review_reason"):
        print(f"    {Fore.YELLOW}→ {r['review_reason']}{Style.RESET_ALL}")


def main():
    parser = argparse.ArgumentParser(
        description="OCR 发票提取系统 — 自动识别凭证并导出 Excel")
    parser.add_argument("input", help="输入文件或文件夹路径")
    parser.add_argument("--save", action="store_true",
                        help="保存 Excel 到 excel_result/ 目录")
    parser.add_argument("--employee", default="unknown",
                        help="员工姓名（用于 Excel 文件命名）")
    parser.add_argument("--no-red-seal", action="store_true",
                        help="跳过红章去除")
    parser.add_argument("--deskew", action="store_true",
                        help="开启倾斜矫正")
    parser.add_argument("--enhance", action="store_true",
                        help="开启对比度增强（热敏纸）")
    parser.add_argument("--json-out", metavar="FILE",
                        help="同时将结果输出为 JSON 文件")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"{Fore.RED}错误：路径不存在: {input_path}{Style.RESET_ALL}")
        sys.exit(1)

    files = collect_files(input_path)
    if not files:
        print(f"{Fore.RED}未找到可处理的文件（支持: PDF/JPG/PNG/BMP/TIFF）{Style.RESET_ALL}")
        sys.exit(1)

    print(f"\n{Fore.CYAN}=== OCR 发票提取系统 ==={Style.RESET_ALL}")
    print(f"输入: {input_path}  |  文件数: {len(files)}")
    print(f"红章去除: {'关' if args.no_red_seal else '开'}  "
          f"倾斜矫正: {'开' if args.deskew else '关'}  "
          f"对比度增强: {'开' if args.enhance else '关'}\n")

    from extractor import process_file
    from auditor import audit_batch

    all_records: list[dict] = []
    doc_counter = 1
    ok_count = 0
    err_count = 0

    for f in files:
        print(f"{Fore.CYAN}▶ {f.name}{Style.RESET_ALL}")
        try:
            recs = process_file(
                str(f),
                doc_id=f"DOC-{doc_counter:03d}",
                remove_red_seal=not args.no_red_seal,
                deskew=args.deskew,
                enhance=args.enhance,
            )
            recs = audit_batch(recs)
            for r in recs:
                print_record(r)
            all_records.extend(recs)
            doc_counter += len(recs)
            ok_count += 1
        except Exception as e:
            print(f"  {Fore.RED}处理失败: {e}{Style.RESET_ALL}")
            err_count += 1

    # 汇总
    total = len(all_records)
    review_n = sum(1 for r in all_records if r.get("requires_review"))
    avg_conf = (sum(r.get("ocr_confidence", 0) for r in all_records) / total
                if total else 0)

    print(f"\n{Fore.CYAN}─── 汇总 ───{Style.RESET_ALL}")
    print(f"  成功文件: {ok_count}  失败: {err_count}  总记录: {total}")
    print(f"  需人工复核: {review_n} ({review_n/total*100:.1f}%)" if total else "")
    print(f"  平均置信度: {avg_conf:.2%}")

    # 去掉内部字段再输出
    def clean(r: dict) -> dict:
        return {k: v for k, v in r.items() if not k.startswith("_")}

    clean_records = [clean(r) for r in all_records]

    # JSON 输出
    if args.json_out:
        with open(args.json_out, "w", encoding="utf-8") as f:
            json.dump(clean_records, f, ensure_ascii=False, indent=2)
        print(f"\n{Fore.GREEN}JSON 已保存: {args.json_out}{Style.RESET_ALL}")

    # Excel 输出
    if args.save:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        date_str = datetime.now().strftime("%Y%m%d_%H%M")
        out_file = OUTPUT_DIR / f"expense_report_{args.employee}_{date_str}.xlsx"

        from export_excel import export_excel
        export_excel(all_records, str(out_file), employee_name=args.employee)
        print(f"{Fore.GREEN}Excel 已保存: {out_file}{Style.RESET_ALL}")
    else:
        print(f"\n提示：加 --save 参数可将结果导出到 excel_result/ 文件夹")


if __name__ == "__main__":
    main()

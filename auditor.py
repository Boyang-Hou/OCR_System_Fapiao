"""
auditor.py — 字段校验 & audit flags
对记录做业务规则检查，补充 review_reason。
"""

from typing import Optional
import re


def _is_placeholder(val) -> bool:
    return val in ("—", "N/A", "ERROR", None, "")


def _parse_amount(val) -> Optional[float]:
    if _is_placeholder(val):
        return None
    s = str(val).replace("*", "").replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def audit_record(record: dict) -> dict:
    """
    对单条记录做业务规则检查。
    在 record["review_reason"] 中追加 audit flag 描述。
    返回更新后的 record（in-place 修改并返回）。
    """
    flags = []

    total = _parse_amount(record.get("total_amount"))
    subtotal = _parse_amount(record.get("subtotal_amount"))
    tax = _parse_amount(record.get("tax_amount"))

    # 1. 合计金额必须存在
    if total is None:
        flags.append("[AUDIT] total_amount 缺失")

    # 2. 金额三角校验（若三者都有）
    if total is not None and subtotal is not None and tax is not None:
        if abs(total - subtotal - tax) > 0.02:
            flags.append(
                f"[AUDIT] 金额不平衡: {subtotal}+{tax}≠{total}"
            )

    # 3. 金额合理性（报销场景，单张不超过 50000）
    if total is not None and total > 50000:
        flags.append(f"[AUDIT] 金额异常偏大: {total}")

    # 4. 日期格式校验
    date_val = record.get("issue_date", "")
    if not _is_placeholder(date_val):
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", str(date_val)):
            flags.append("[AUDIT] 日期格式非标准")

    # 5. 出租车票特定校验（置信度阈值更严）
    if record.get("document_type") == "taxi_invoice":
        conf = record.get("ocr_confidence", 1.0)
        if conf < 0.50:
            flags.append("[AUDIT] 出租车票置信度 < 0.50，强制人工核查")
            record["requires_review"] = True

    if flags:
        existing = record.get("review_reason", "")
        record["review_reason"] = (existing + "; " + "; ".join(flags)).strip("; ")
        record["requires_review"] = True

    return record


def audit_batch(records: list[dict]) -> list[dict]:
    return [audit_record(r) for r in records]

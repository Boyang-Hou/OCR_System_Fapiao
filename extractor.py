"""
extractor.py — Steps 3-4: OCR 识别 + 字段结构化提取
对应规格：docs/SPEC_02_excel_export.md §2
"""

import re
import json
import logging
from pathlib import Path
from typing import Optional

import numpy as np

logger = logging.getLogger(__name__)

# ── OCR 初始化（懒加载，避免导入时耗时）────────────────────────────────────────

_ocr = None

def get_ocr():
    global _ocr
    if _ocr is None:
        import logging
        logging.getLogger("ppocr").setLevel(logging.ERROR)
        from paddleocr import PaddleOCR
        # 关闭 UVDoc 展平和方向分类：
        #   这两个模型在 Windows CPU/oneDNN 下有 PIR kernel bug，
        #   且对已扫描/拍摄的发票 PDF 收益有限。
        _ocr = PaddleOCR(
            lang="ch",
            use_doc_orientation_classify=False,
            use_doc_unwarping=False,
            use_textline_orientation=False,
        )
    return _ocr


# ── PDF/图片 → numpy 转换 ──────────────────────────────────────────────────────

def pdf_page_to_image(pdf_path: str, page_index: int = 0,
                      dpi: int = 150) -> np.ndarray:
    import fitz
    import cv2
    doc = fitz.open(pdf_path)
    page = doc[page_index]
    pix = page.get_pixmap(dpi=dpi)
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
        pix.height, pix.width, pix.n)
    if pix.n == 4:
        img = cv2.cvtColor(img, cv2.COLOR_RGBA2RGB)
    elif pix.n == 1:
        img = cv2.cvtColor(img, cv2.COLOR_GRAY2RGB)
    return img


def load_image(path: str) -> np.ndarray:
    import cv2
    if path.lower().endswith(".pdf"):
        return pdf_page_to_image(path)
    img_bgr = cv2.imread(path)
    if img_bgr is None:
        raise FileNotFoundError(f"无法读取图片: {path}")
    return cv2.cvtColor(img_bgr, cv2.COLOR_BGR2RGB)


def count_pdf_pages(pdf_path: str) -> int:
    import fitz
    return len(fitz.open(pdf_path))


# ── OCR 调用 ───────────────────────────────────────────────────────────────────

def run_ocr(img: np.ndarray) -> list[dict]:
    """
    返回列表，每项：
      {"text": str, "confidence": float, "bbox": [[x,y]×4]}

    PaddleOCR 3.x predict() 返回每页一个 dict，key 为：
      rec_texts, rec_scores, dt_polys
    """
    ocr = get_ocr()
    results = ocr.predict(img)   # 3.x API，返回 list[dict]
    lines = []
    for page_result in results:
        if page_result is None:
            continue
        texts  = page_result.get("rec_texts",  [])
        scores = page_result.get("rec_scores", [])
        boxes  = page_result.get("dt_polys",   [])
        for text, conf, bbox in zip(texts, scores, boxes):
            if text and text.strip():
                lines.append({
                    "text":       text.strip(),
                    "confidence": float(conf),
                    "bbox":       bbox,
                })
    return lines


# ── 凭证类型识别 ────────────────────────────────────────────────────────────────

_TYPE_RULES: list[tuple[str, list[str]]] = [
    ("taxi_invoice",   ["出租车", "的士", "TAXI", "打车", "计程"]),
    ("toll_invoice",   ["过路费", "过桥费", "通行费", "高速"]),
    ("hotel_bill",     ["酒店", "宾馆", "HOTEL", "住宿", "客房", "万豪",
                        "喜来登", "希尔顿", "洲际", "皇冠假日"]),
    ("laundry_receipt",["洗衣", "洗涤", "LAUNDRY"]),
    ("vat_invoice",    ["增值税", "专用发票", "普通发票", "发票代码", "发票号码"]),
]

def classify_document(lines: list[dict]) -> str:
    text_all = " ".join(l["text"] for l in lines)
    for doc_type, keywords in _TYPE_RULES:
        for kw in keywords:
            if kw in text_all:
                return doc_type
    return "other"


# ── 字段提取 ───────────────────────────────────────────────────────────────────

def _first_match(patterns: list[str], text_all: str) -> Optional[str]:
    for pat in patterns:
        m = re.search(pat, text_all)
        if m:
            return m.group(1).strip()
    return None


def _extract_date(text_all: str) -> Optional[str]:
    from dateutil import parser as dparser
    patterns = [
        r"(\d{4}年\d{1,2}月\d{1,2}日)",
        r"(\d{4}[-/]\d{1,2}[-/]\d{1,2})",
        r"(\d{2}[-/]\d{2}[-/]\d{4})",
        r"(\d{1,2}/\d{1,2}/\d{2,4})",
    ]
    for pat in patterns:
        m = re.search(pat, text_all)
        if m:
            raw = m.group(1).replace("年", "-").replace("月", "-").replace("日", "")
            try:
                return dparser.parse(raw, dayfirst=False).strftime("%Y-%m-%d")
            except Exception:
                pass
    return None


def _extract_amount(text_all: str) -> Optional[float]:
    # 优先匹配"合计"或"总计"后面的数字
    for pat in [
        r"[合总][计额][：:\s]*￥?\s*([\d,]+\.\d{2})",
        r"TOTAL[：:\s]*￥?\s*([\d,]+\.\d{2})",
        r"实收[：:\s]*￥?\s*([\d,]+\.\d{2})",
        r"金额[：:\s]*￥?\s*([\d,]+\.\d{2})",
    ]:
        m = re.search(pat, text_all, re.IGNORECASE)
        if m:
            return float(m.group(1).replace(",", ""))
    # fallback: 最大金额
    amounts = re.findall(r"￥?\s*([\d,]{1,8}\.\d{2})", text_all)
    if amounts:
        vals = [float(a.replace(",", "")) for a in amounts]
        return max(vals)
    return None


def _extract_invoice_code(text_all: str) -> Optional[str]:
    return _first_match([
        r"发票代码[：:\s]*(\d{10,12})",
        r"代码[：:\s]*(\d{10,12})",
    ], text_all)


def _extract_invoice_number(text_all: str) -> Optional[str]:
    return _first_match([
        r"发票号码[：:\s]*(\d{6,10})",
        r"号码[：:\s]*(\d{6,10})",
        r"NO[.．]?\s*(\d{6,12})",
    ], text_all)


def _extract_merchant(lines: list[dict], doc_type: str) -> Optional[str]:
    """取第一行文字作为商户名（通常是抬头最醒目的一行）。"""
    if not lines:
        return None
    # 按 bbox 顶部 y 坐标排序，取最上面几行
    sorted_lines = sorted(lines, key=lambda l: min(pt[1] for pt in l["bbox"]))
    for line in sorted_lines[:5]:
        text = line["text"].strip()
        # 过滤纯数字、单字、常见标题词
        if len(text) >= 4 and not text.isdigit():
            return text
    return None


def _extract_city(text_all: str, merchant: Optional[str]) -> Optional[str]:
    cities = ["北京", "上海", "广州", "深圳", "成都", "重庆", "杭州",
              "南京", "武汉", "西安", "苏州", "天津", "青岛", "厦门"]
    for city in cities:
        if city in text_all:
            return city
    return None


def _mean_confidence(lines: list[dict]) -> float:
    if not lines:
        return 0.0
    return float(np.mean([l["confidence"] for l in lines]))


# ── 费用类型推断 ───────────────────────────────────────────────────────────────

def _infer_expense_category(doc_type: str, text_all: str) -> str:
    if doc_type == "hotel_bill":
        if any(kw in text_all for kw in ["餐", "饮", "食", "早餐", "晚餐"]):
            return "餐饮费"
        return "住宿费"
    if doc_type in ("taxi_invoice", "toll_invoice"):
        return "交通费"
    if doc_type == "laundry_receipt":
        return "洗衣服务"
    if doc_type == "vat_invoice":
        return "综合服务费"
    return "其他"


# ── 主解析函数 ─────────────────────────────────────────────────────────────────

def parse_fields(lines: list[dict], source_file: str,
                 page: int = 1, doc_id: str = "DOC-001") -> dict:
    """
    给定 OCR 行列表，返回符合 SPEC_02 §2.2 schema 的字典。
    置信度阈值与占位符规则见 SPEC_01 §7 / SPEC_02 §3。
    """
    text_all = "\n".join(l["text"] for l in lines)
    doc_type = classify_document(lines)
    confidence = _mean_confidence(lines)

    issue_date     = _extract_date(text_all)
    total_amount   = _extract_amount(text_all)
    invoice_code   = _extract_invoice_code(text_all)
    invoice_number = _extract_invoice_number(text_all)
    merchant_name  = _extract_merchant(lines, doc_type)
    city           = _extract_city(text_all, merchant_name)
    expense_cat    = _infer_expense_category(doc_type, text_all)

    # 占位符规则
    PH_MISSING = "—"   # OCR 未识别
    PH_NA      = "N/A" # 该类型无此字段

    def ph(val, applicable=True):
        if not applicable:
            return PH_NA
        if val is None:
            return PH_MISSING
        return val

    # 出租车票 / 过路费没有增值税发票代码
    has_invoice_code = doc_type in ("taxi_invoice", "toll_invoice", "vat_invoice")

    # 低置信度数值加 * 后缀
    def amt_str(val):
        if val is None:
            return PH_MISSING
        s = f"{val:.2f}"
        if confidence < 0.6:
            return s + "*"
        return s

    review_reasons = []
    threshold_low = 0.50 if doc_type == "taxi_invoice" else 0.60
    threshold_auto = 0.85

    if confidence < threshold_low:
        review_reasons.append("置信度过低")
    elif confidence < threshold_auto:
        review_reasons.append(f"置信度 {confidence:.2f}，建议复核")

    if total_amount is None:
        review_reasons.append("合计金额未识别")

    requires_review = bool(review_reasons)

    return {
        "doc_id":             doc_id,
        "source_file":        source_file,
        "page":               page,
        "document_type":      doc_type,
        "issue_date":         ph(issue_date),
        "expense_category":   expense_cat,
        "merchant_name":      ph(merchant_name),
        "city":               ph(city),
        "invoice_code":       ph(invoice_code, has_invoice_code),
        "invoice_number":     ph(invoice_number, has_invoice_code),
        "subtotal_amount":    PH_MISSING,
        "tax_amount":         PH_MISSING,
        "total_amount":       amt_str(total_amount),
        "currency":           "CNY",
        "line_items_summary": text_all[:300].replace("\n", " | "),
        "remarks":            "",
        "ocr_confidence":     round(confidence, 4),
        "requires_review":    requires_review,
        "review_reason":      "; ".join(review_reasons),
        # 内部字段（不输出到 Excel 主表）
        "_raw_lines":         [l["text"] for l in lines],
        "_ocr_line_count":    len(lines),
    }


# ── 处理单个文件 ───────────────────────────────────────────────────────────────

def process_file(path: str, doc_id: str = "DOC-001",
                 remove_red_seal: bool = True,
                 deskew: bool = False,
                 enhance: bool = False) -> list[dict]:
    """
    处理一个 PDF（多页）或图片，返回每页的 parse_fields 结果列表。
    """
    from preprocess import preprocess as pp, _load_image

    results = []
    source_file = Path(path).name

    if path.lower().endswith(".pdf"):
        page_count = count_pdf_pages(path)
    else:
        page_count = 1

    for page_idx in range(page_count):
        if path.lower().endswith(".pdf"):
            img = pdf_page_to_image(path, page_index=page_idx)
        else:
            img = load_image(path)

        img_clean = pp(img, remove_red_seal=remove_red_seal,
                       deskew_img=deskew, enhance=enhance)
        lines = run_ocr(img_clean)

        if not lines:
            # OCR 完全失败
            record = {k: "ERROR" for k in [
                "doc_id","source_file","page","document_type","issue_date",
                "expense_category","merchant_name","city","invoice_code",
                "invoice_number","subtotal_amount","tax_amount","total_amount",
                "currency","line_items_summary","remarks"]}
            record.update({"doc_id": doc_id, "source_file": source_file,
                           "page": page_idx + 1, "ocr_confidence": 0.0,
                           "requires_review": True,
                           "review_reason": "OCR完全失败",
                           "_raw_lines": [], "_ocr_line_count": 0})
        else:
            record = parse_fields(lines, source_file,
                                  page=page_idx + 1, doc_id=doc_id)

        results.append(record)

    return results

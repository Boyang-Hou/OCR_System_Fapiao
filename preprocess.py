"""
preprocess.py — Step 2: 图像预处理
负责红章去除、倾斜矫正、对比度增强。
对应规格：docs/SPEC_00_preprocessing.md
"""

import sys
import argparse
import numpy as np
import cv2


def _remove_red_seal(img: np.ndarray) -> np.ndarray:
    """将图片中的红色公章像素置为白色。

    HSV 红色区间（OpenCV: H 0-179, S 0-255, V 0-255）：
      低红区：H 0-10,   S 153-255, V 102-255
      高红区：H 160-179, S 153-255, V 102-255
    """
    hsv = cv2.cvtColor(img, cv2.COLOR_RGB2HSV)

    # 60% * 255 ≈ 153, 40% * 255 ≈ 102
    s_lo, v_lo = 153, 102

    mask1 = cv2.inRange(hsv, (0,   s_lo, v_lo), (10,  255, 255))
    mask2 = cv2.inRange(hsv, (160, s_lo, v_lo), (179, 255, 255))
    mask = cv2.bitwise_or(mask1, mask2)

    # 形态学膨胀，填补公章边缘残留像素
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
    mask = cv2.dilate(mask, kernel, iterations=1)

    result = img.copy()
    result[mask > 0] = 255
    return result


def deskew(img: np.ndarray) -> np.ndarray:
    """Hough 直线检测倾斜角，仿射变换矫正（< 30°）。"""
    gray = cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
    edges = cv2.Canny(gray, 50, 150, apertureSize=3)
    lines = cv2.HoughLines(edges, 1, np.pi / 180, threshold=100)

    if lines is None:
        return img

    angles = []
    for rho, theta in lines[:, 0]:
        angle = (theta - np.pi / 2) * 180 / np.pi
        if abs(angle) < 30:
            angles.append(angle)

    if not angles:
        return img

    median_angle = float(np.median(angles))
    if abs(median_angle) < 0.5:
        return img

    h, w = img.shape[:2]
    M = cv2.getRotationMatrix2D((w / 2, h / 2), median_angle, 1.0)
    rotated = cv2.warpAffine(img, M, (w, h),
                             flags=cv2.INTER_LINEAR,
                             borderValue=(255, 255, 255))
    return rotated


def enhance_contrast(img: np.ndarray) -> np.ndarray:
    """CLAHE 自适应直方图均衡化，适用于热敏纸发票。"""
    lab = cv2.cvtColor(img, cv2.COLOR_RGB2LAB)
    l, a, b = cv2.split(lab)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    l_eq = clahe.apply(l)
    lab_eq = cv2.merge([l_eq, a, b])
    return cv2.cvtColor(lab_eq, cv2.COLOR_LAB2RGB)


def preprocess(img: np.ndarray,
               remove_red_seal: bool = True,
               deskew_img: bool = False,
               enhance: bool = False) -> np.ndarray:
    """
    输入: RGB numpy array (H, W, 3)
    输出: 处理后的 RGB numpy array，可直接传给 PaddleOCR
    """
    result = img.copy()
    if remove_red_seal:
        result = _remove_red_seal(result)
    if deskew_img:
        result = deskew(result)
    if enhance:
        result = enhance_contrast(result)
    return result


# ── CLI ──────────────────────────────────────────────────────────────────────

def _load_image(path: str) -> np.ndarray:
    """加载图片或 PDF 第一页，返回 RGB numpy array。"""
    if path.lower().endswith(".pdf"):
        import fitz
        doc = fitz.open(path)
        page = doc[0]
        pix = page.get_pixmap(dpi=200)
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
            pix.height, pix.width, pix.n)
        if pix.n == 4:
            img = cv2.cvtColor(img, cv2.COLOR_RGBA2RGB)
        return img
    else:
        img_bgr = cv2.imread(path)
        if img_bgr is None:
            raise FileNotFoundError(f"无法读取图片: {path}")
        return cv2.cvtColor(img_bgr, cv2.COLOR_BGR2RGB)


def _save_preview(original: np.ndarray, processed: np.ndarray,
                  output_path: str):
    """左右拼接对比图并保存。"""
    h = max(original.shape[0], processed.shape[0])
    # pad to same height
    def pad(img, target_h):
        ph = target_h - img.shape[0]
        if ph > 0:
            img = np.vstack([img, np.full((ph, img.shape[1], 3), 255,
                                          dtype=np.uint8)])
        return img

    left = pad(original, h)
    right = pad(processed, h)
    combined = np.hstack([left, right])
    combined_bgr = cv2.cvtColor(combined, cv2.COLOR_RGB2BGR)
    cv2.imwrite(output_path, combined_bgr)
    print(f"预览图已保存: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="图像预处理工具（红章去除 + 矫正）")
    parser.add_argument("input", help="输入图片或 PDF 路径")
    parser.add_argument("--preview", action="store_true",
                        help="输出前后对比图（不运行 OCR）")
    parser.add_argument("--no-red-seal", action="store_true",
                        help="跳过红章去除")
    parser.add_argument("--deskew", action="store_true",
                        help="开启倾斜矫正")
    parser.add_argument("--enhance", action="store_true",
                        help="开启对比度增强（热敏纸）")
    args = parser.parse_args()

    img = _load_image(args.input)
    processed = preprocess(img,
                           remove_red_seal=not args.no_red_seal,
                           deskew_img=args.deskew,
                           enhance=args.enhance)

    if args.preview:
        stem = args.input.rsplit(".", 1)[0]
        _save_preview(img, processed, f"{stem}_preview.jpg")
    else:
        print("预处理完成（使用 --preview 查看对比图）")


if __name__ == "__main__":
    main()

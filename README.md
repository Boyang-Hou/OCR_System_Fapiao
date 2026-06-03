# OCR Invoice Extraction System — Demo

> 企业差旅报销凭证 OCR 识别与结构化导出系统
> OCR 引擎：**PaddleOCR 3.x (PP-OCRv5)**
> 状态：**重构中（v2）**

---

## 安装 PaddleOCR

```bash
# 克隆源码（可选，用于查看模型配置和二次开发）
git clone https://github.com/PaddlePaddle/PaddleOCR.git
cd PaddleOCR

# 安装 CPU 版 PaddlePaddle（无 GPU 环境）
pip install paddlepaddle -i https://pypi.tuna.tsinghua.edu.cn/simple

# 安装 PaddleOCR 3.x
pip install paddleocr -i https://pypi.tuna.tsinghua.edu.cn/simple

# 安装项目其余依赖
pip install -r requirements.txt
```

> GPU 用户将 `paddlepaddle` 替换为对应 CUDA 版本的 `paddlepaddle-gpu`，参考官方文档：
> https://www.paddlepaddle.org.cn/install/quick

---

## 项目背景

审计底稿中包含大量手机拍摄的报销凭证（出租车发票、酒店水单、过路费票等），当前依赖人工录入，效率低且易出错。本项目目标是搭建一条自动化数据管道：

```
手机拍摄的 PDF / 图片
        ↓
Step 1: PDF → 图片（PyMuPDF）
        ↓
Step 2: 图像预处理（OpenCV）
        — 红色公章去除（HSV 颜色分离）← 关键步骤，解决公章压字问题
        — 透视矫正 / 去歪斜
        — 对比度增强（热敏纸）
        ↓
Step 3: OCR 文字识别（PaddleOCR PP-OCRv5）
        ↓
Step 4: 字段结构化提取（regex + 表单模板匹配）
        ↓
Step 5: 输出 JSON 存档 + Excel 底稿
        ↓
Step 6: 交叉验证（OCR结果 vs 人工底稿，量化准确率）
```

---

## 为什么要做红章去除

中国企业报销凭证上的公章为**红色油墨**，印刷数字为**黑色**。当公章覆盖金额字段时，OCR 引擎看到的是红黑混叠的像素，导致：

- 数字缺失：`1196` → `196`（首位被遮）
- 数字误读：`0` 被识别为 `8`（防伪斜线零）

解法：在 OCR 之前，将图片转换到 **HSV 色彩空间**，将红色像素（H: 0–10° 或 160–180°）置为白色。公章消失，黑色数字完整保留，再交给 OCR 处理。

详见：`docs/SPEC_00_preprocessing.md`

---

## 项目结构

```
OCR_System_Demo/
│
├── README.md
│
├── docs/
│   ├── SPEC_00_preprocessing.md  # 图像预处理规格（红章去除、矫正等）
│   ├── SPEC_01_validation.md     # 交叉验证模块需求
│   └── SPEC_02_excel_export.md   # PDF → Excel 管道需求
│
├── preprocess.py     # Step 2: 图像预处理（待 Claude Code 实现）
├── extractor.py      # Step 3–4: OCR + 字段解析（待重构）
├── auditor.py        # 字段校验 & audit flags
├── export_excel.py   # Step 5: Excel 导出（待实现）
├── validate.py       # Step 6: 交叉验证（待实现）
├── main.py           # CLI 总入口
│
├── requirements.txt
└── samples/
```

---

## requirements.txt 关键依赖

```
paddlepaddle>=3.0.0
paddleocr>=3.6.0
pymupdf>=1.23.0       # PDF → 图片
opencv-python>=4.8.0  # 图像预处理（红章去除）
numpy>=1.24.0
Pillow>=10.0.0
openpyxl>=3.1.0       # Excel 导出
colorama>=0.4.6
```

---

## Umi-OCR 说明

前期使用 Umi-OCR v2.1.5 进行批量测试，已产出 131 份 PDF 的 `.jsonl` 和 `.txt` 输出文件，保存于 `samples/` 目录。这批文件可作为：
1. 交叉验证的 OCR 基准输出（与新管道结果对比）
2. 字段解析器的开发测试数据

新管道不再依赖 Umi-OCR，直接调用 PaddleOCR 3.x。

---

## 快速运行

```bash
# 单文件测试
python main.py samples/66100.pdf

# 批量处理整个文件夹
python main.py samples/ --save

# 仅看预处理效果（去红章前后对比）
python preprocess.py samples/taxi_invoice.jpg --preview
```

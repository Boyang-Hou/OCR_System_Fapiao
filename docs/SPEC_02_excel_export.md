# SPEC 02 — PDF → Excel 导出管道需求规格

> 目标：将一份包含多张凭证的 PDF（或图片文件夹）自动解析，输出标准化的 Excel 差旅费用底稿。
> OCR 引擎：**PaddleOCR 3.x PP-OCRv5**（直接调用，不经过 Umi-OCR）
> 前置依赖：**SPEC_00_preprocessing.md**（图像预处理，含红章去除，必须在 OCR 前执行）

---

## 1. 问题定义

每位员工的报销材料包含多种凭证类型，字段结构不同，但最终需要归入一张统一的 Excel 表格供审计使用。系统需要：

1. **图像预处理**：去除红色公章遮挡、矫正倾斜（见 SPEC_00）
2. 识别每张凭证的类型
3. 提取对应的核心字段
4. 未能识别的字段用占位符填充，并标记待核查
5. 输出格式符合审计底稿规范（对照 `行程时间点检查` sheet 的字段结构）

---

## 2. 凭证类型与字段映射

### 2.1 支持的凭证类型

| 类型 ID | 中文名称 | 典型来源 |
|---|---|---|
| `hotel_bill` | 酒店账单 | 万豪、喜来登等酒店打印账单 |
| `taxi_invoice` | 出租车发票 | 北京/上海等城市出租车专用发票 |
| `toll_invoice` | 过路/过桥费发票 | 北京市税务局过路费专用发票 |
| `vat_invoice` | 增值税发票（专用/普通） | 标准增值税发票 |
| `laundry_receipt` | 洗衣服务单 | 酒店洗衣表单（含手写内容） |
| `other` | 其他 / 未识别 | 无法归类，全部标记人工核查 |

---

### 2.2 统一字段 Schema

Excel 每行对应一张凭证，列定义如下：

| 列名 | 字段 ID | 类型 | 说明 |
|---|---|---|---|
| 凭证编号 | `doc_id` | 自动生成 | 格式：`DOC-001`, `DOC-002`… |
| 源文件名 | `source_file` | string | 原始 PDF / 图片文件名 |
| 页码 | `page` | int | PDF 中的页码（图片填 1） |
| 凭证类型 | `document_type` | enum | 见 2.1 |
| 开票日期 | `issue_date` | date | 统一格式 `YYYY-MM-DD` |
| 费用类型 | `expense_category` | enum | 见 2.3 |
| 商户/酒店名称 | `merchant_name` | string | — |
| 出行城市 | `city` | string | 从商户地址或酒店名推断 |
| 发票代码 | `invoice_code` | string | 仅增值税发票 / 出租车票有效 |
| 发票号码 | `invoice_number` | string | 同上 |
| 金额（不含税） | `subtotal_amount` | float | 无则留占位符 |
| 税额 | `tax_amount` | float | 无则留占位符 |
| 合计金额 | `total_amount` | float | **核心字段，必填** |
| 货币 | `currency` | string | 默认 `CNY` |
| 明细说明 | `line_items_summary` | string | 多行明细合并为一行文本 |
| 备注 | `remarks` | string | — |
| OCR置信度 | `ocr_confidence` | float | 0.00–1.00，各字段置信度均值 |
| 需人工核查 | `requires_review` | boolean | `TRUE` / `FALSE` |
| 核查原因 | `review_reason` | string | 低置信度 / 字段缺失 / 金额异常 等 |

---

### 2.3 费用类型枚举

| 值 | 含义 |
|---|---|
| `住宿费` | 酒店账单中的房费部分 |
| `餐饮费` | 酒店账单中的餐饮消费 |
| `交通费` | 出租车、过路费、机票等 |
| `洗衣服务` | 酒店洗衣单 |
| `综合服务费` | 酒店账单包含多种服务 |
| `其他` | 无法归类 |

> 费用类型由系统根据凭证类型 + 明细描述自动推断；如无法确定，填 `其他` 并标记 `requires_review = TRUE`。

---

## 3. 占位符规则

未识别字段不留空，一律使用以下占位符：

| 场景 | 占位符 | 颜色标记（Excel） |
|---|---|---|
| OCR 未识别到该字段 | `—` | 黄色背景 |
| 该凭证类型不含此字段（如酒店账单无发票代码） | `N/A` | 无标记（灰色字体） |
| 识别到但置信度 < 0.6 | 填入识别值，加 `*` 后缀 | 橙色背景 |
| 整张凭证识别失败 | 所有字段填 `ERROR` | 红色背景 |

示例：

| 合计金额 | 发票代码 | OCR置信度 | 需人工核查 |
|---|---|---|---|
| 1326.02 | N/A | 0.91 | FALSE |
| 92.00* | 111002081003 | 0.58 | TRUE |
| — | — | 0.12 | TRUE |

---

## 4. Excel 文件结构

```
expense_report_<姓名>_<日期>.xlsx
│
├── Sheet 1: 费用汇总表
│   └── 所有凭证，每行一张，按日期升序排列
│
├── Sheet 2: 统计摘要
│   ├── 按费用类型汇总金额
│   ├── 按日期汇总金额
│   ├── 需人工核查条目列表
│   └── OCR 整体置信度评分
│
└── Sheet 3: 原始 OCR 数据（可选）
    └── 完整 JSON 字段转储，供技术排查用
```

---

## 5. 文件命名与元数据

### 5.1 文件命名

```
expense_report_{employee_name}_{YYYYMMDD}.xlsx
```

`employee_name` 从以下位置依次查找：
1. 酒店账单中的 Loyalty Name / 宾客姓名
2. 洗衣单手写姓名字段
3. 命令行参数 `--employee`
4. 无法确定时填 `unknown`

### 5.2 Sheet 2 统计摘要示例

| 费用类型 | 笔数 | 合计金额(CNY) |
|---|---|---|
| 住宿费 | 2 | 1,200.02 |
| 交通费 | 6 | 734.10 |
| 洗衣服务 | 1 | 126.00 |
| **合计** | **9** | **2,060.12** |

---

## 6. 命令行接口

```bash
# 基础用法（PaddleOCR 直调，自动执行预处理）
python export_excel.py --input samples/ --output reports/

# 指定员工姓名（用于文件命名和 Sheet 2 抬头）
python export_excel.py --input 售后拍凭/ --employee "张三" --output reports/

# 指定日期范围（仅处理此范围内的凭证）
python export_excel.py --input samples/ --date-from 2024-12-01 --date-to 2024-12-31

# 预览预处理效果（去红章前后对比，不跑 OCR）
python preprocess.py samples/taxi.jpg --preview
```

## 7. 管道执行顺序

```
export_excel.py
    │
    ├── preprocess.preprocess(img, remove_red_seal=True)   ← SPEC_00
    │
    ├── PaddleOCR PP-OCRv5  ocr.predict(img_clean)
    │
    ├── extractor.parse_fields(ocr_result)
    │
    └── openpyxl  写入 Excel
```

---

## 7. 验收标准

| 项目 | 标准 |
|---|---|
| `total_amount` 必填 | 绝对不允许为 `—`；识别失败则整行标红 `ERROR` |
| 占位符规则一致性 | `—` / `N/A` / `*` 规则严格遵守，不混用 |
| 日期格式 | 所有日期统一 `YYYY-MM-DD`，Excel 单元格格式为日期类型 |
| 金额精度 | 两位小数，Excel 单元格格式为货币类型 |
| `requires_review` 列 | 高亮显示所有 `TRUE` 行（黄色行背景），便于审计人员定位 |
| 文件可直接用 Excel 打开 | 不依赖宏，不需要特殊字体 |

---

## 8. 已知边界情况

| 情况 | 处理方式 |
|---|---|
| 同一张照片含多张发票（堆叠拍摄） | 当前版本：作为一条记录处理，`line_items_summary` 记录所有识别文字；后续版本升级为分割后各自成行 |
| 洗衣单手写金额 | 若置信度 < 0.6，强制标记 `requires_review = TRUE` |
| 酒店账单跨多天明细 | 合并为一行，`line_items_summary` 记录每天明细，`total_amount` 取账单合计 |
| 全英文凭证（境外差旅） | 当前版本暂不支持；`document_type = other`，全字段 `—` + `requires_review = TRUE` |

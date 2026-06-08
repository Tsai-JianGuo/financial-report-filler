# Financial Report Filler

银行授信财务分析 Excel 模板自动填充工具 — 从财报数据源（Excel / 文字型PDF / 扫描件PDF）提取三年及一期财务报表数据，填入银行授信财务分析模板，并计算 27 项财务指标。

## 功能特性

- **多格式数据源**：支持 Excel（多 Sheet）、文字型 PDF、扫描件 PDF（RapidOCR 高精度中文识别）
- **三张报表全覆盖**：资产负债表（含双栏布局）、利润表、现金流量表
- **自动单位换算**：元 → 万元（`round(v/10000, 2)`）
- **勾稽关系验证**：资产=负债+权益、流动资产合计、现金勾稽、跨期验证等
- **27 项财务指标**：偿债能力(10项)、盈利能力(5项)、营运能力(5项)、成长能力(4项)、现金流分析(3项)
- **多模板支持**：合并报表 + 本部报表并行填充
- **单期数据兼容**：仅有一期数据时可正常填充，成长指标自动跳过

## 目录结构

```
financial-report-filler/
├── SKILL.md                        # Skill 定义文件（完整工作流程）
├── scripts/
│   ├── fill_report.py              # 核心脚本：数据填充 + 指标计算 + 勾稽验证
│   └── pdf_to_images.py            # 扫描件 PDF 转 PNG + RapidOCR 识别
└── references/
    └── indicators_formulas.md      # 27 项财务指标公式参考
```

## 核心模块

### fill_report.py

| 函数 | 功能 |
|------|------|
| `fill_financial_data()` | 填充财务报表数据到模板（支持单期/多期） |
| `calc_and_fill_indicators()` | 计算并填充 27 项财务指标（单期自动跳过成长指标） |
| `verify_checks()` | 验证勾稽关系（资产=负债+权益等） |
| `cross_period_verify()` | 跨期验证：下年期初 = 上年期末 |
| `read_excel_source()` | 从多 Sheet Excel 数据源读取（自动识别 Sheet 类型） |
| `read_bs_excel_double_column()` | 双栏布局资产负债表读取 |
| `read_single_column_sheet()` | 单栏布局利润表/现金流量表读取 |
| `fill_multi_templates()` | 多模板并行填充（合并+本部） |
| `parse_template_headers()` | 解析模板列头（含 Excel 日期序列号处理） |
| `excel_date_to_py()` | Excel 日期序列号转 Python 日期 |

### pdf_to_images.py

| 函数 | 功能 |
|------|------|
| `pdf_to_images()` | 将 PDF 每页渲染为 PNG（300 DPI） |
| `ocr_images()` | RapidOCR 识别图片文字（置信度过滤） |
| `split_double_column()` | 双栏布局按 x 坐标分栏 |
| `extract_financial_numbers()` | 从 OCR 结果提取财务数字 |
| `check_pdf_is_scanned()` | 检测 PDF 是否为扫描件 |

## 依赖

```
openpyxl
pymupdf
pdfplumber
rapidocr-onnxruntime
```

安装：
```bash
pip install openpyxl pymupdf pdfplumber rapidocr-onnxruntime
```

## 使用方式

此项目设计为 [WorkBuddy](https://www.codebuddy.cn/) Skill 使用，也可作为独立 Python 库调用。

### 作为 WorkBuddy Skill

在 WorkBuddy 中安装后，通过对话触发：
- 提供财报文件（PDF/Excel）+ 模板文件
- 说"填入财务数据"或"计算财务指标"

### 作为独立库

```python
from fill_report import fill_financial_data, calc_and_fill_indicators, verify_checks

# 填充数据
fill_financial_data(
    template_path="模板.xlsx",
    bs_data={2023: {"货币资金": 100000, ...}, ...},
    pl_data={2023: {"营业总收入": 500000, ...}, ...},
    cf_data={2023: {"经营活动净现金流": 80000, ...}, ...},
    year_map={2023: 2, 2024: 3, 2025: 4, "2026Q1": 5}
)

# 验证勾稽关系
verify_checks("模板.xlsx", year_map)

# 计算指标
calc_and_fill_indicators("模板.xlsx", year_map)
```

## License

MIT

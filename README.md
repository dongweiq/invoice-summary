# 发票汇总工具 (Invoice Summary Tool)

[![Python](https://img.shields.io/badge/Python-3.7+-blue.svg)](https://www.python.org/)
[![License](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

从发票压缩包中批量提取信息，生成 Excel 汇总表，方便报销。

Extract invoice information from ZIP archives and generate Excel summary for reimbursement.

## ✨ 功能特性

- 🚄 **火车票** - 自动提取出行日期（非开票日期）和路线
- 🚇 **地铁/公交** - 支持亿通行、一卡通等
- 📄 **电子发票** - 增值税普通发票
- 🔄 **自动去重** - 按发票号码去重，支持多格式（PDF/XML/OFD）
- 📅 **日期过滤** - 可按年份或日期范围筛选
- 📊 **Excel输出** - 生成包含序号、发票号、金额等的汇总表

## 🚀 快速开始

### 安装

```bash
# 克隆仓库
git clone https://github.com/dongweiq/invoice-summary.git
cd invoice-summary

# 安装依赖
pip install -r requirements.txt
```

### 使用

```bash
# 基本用法 - 处理发票目录
python extract_invoices.py /path/to/发票目录

# 指定输出目录
python extract_invoices.py /path/to/发票目录 -o /path/to/输出目录

# 只保留2026年的发票
python extract_invoices.py /path/to/发票目录 -y 2026

# 指定日期范围
python extract_invoices.py /path/to/发票目录 --min-date 2026-01-01 --max-date 2026-06-30

# 火车票使用开票日期（默认使用出行日期）
python extract_invoices.py /path/to/发票目录 --no-train-date
```

### 输出结果

```
报销材料/
├── 26117000000143394129.pdf
├── 26117000000143394138.pdf
├── ...
└── 发票汇总.xlsx
```

Excel 汇总表包含：

| 序号 | 发票号码 | 类型 | 日期 | 金额 | 路线/销方 | 项目 |
|------|----------|------|------|------|-----------|------|
| 1 | 26117... | 火车票 | 2026-01-12 | 255.00 | 北京西→保定东 | 火车票 |
| 2 | 26119... | 地铁/公交 | 2026-01-15 | 50.00 | 北京地铁 | *运输服务* |

## 📖 工作原理

### PDF 信息提取

使用 [pdfplumber](https://github.com/jsvine/pdfplumber) 提取文本，通过正则匹配关键信息：

```python
# 火车票出行日期
re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日\s+\d{1,2}:\d{2}开', text)

# 火车票金额
re.search(r'[￥¥](\d+\.\d{2})\s*\n票价', text)

# 路线
re.search(r'^([\u4e00-\u9fa5]+)\s+([A-Z]?\d{2,5})\s+([\u4e00-\u9fa5]+)$', text, re.MULTILINE)
```

### XML 信息提取

XML 包含更准确的结构化数据：

```python
inv_num = root.findtext('.//InvoiceNumber') or root.findtext('.//EIid')
amount = float(root.findtext('.//TotalTax-includedAmount') or 0)
seller = root.findtext('.//SellerName')
```

### 去重策略

1. XML 信息优先（更准确）
2. PDF 补充缺失信息（如火车票的出行日期和路线）
3. 金额取较大值（避免提取错误）

## ❓ 常见问题

**Q: 金额提取不对？**

A: 脚本会优先使用 XML 数据（更准确），PDF 提取可能有误差。火车票 PDF 中包含身份证号等大数字，可能被误识别。

**Q: 压缩包解压乱码？**

A: 部分 zip 文件名使用 GBK 编码，脚本会自动尝试转换 `cp437 → gbk`。

**Q: 火车票日期不对？**

A: 默认使用出行日期（实际乘车时间），如需开票日期请加 `--no-train-date` 参数。

## 🤝 贡献

欢迎提交 Issue 和 Pull Request！

## 📄 License

[MIT License](LICENSE)

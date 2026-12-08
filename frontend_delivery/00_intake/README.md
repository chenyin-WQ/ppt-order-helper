# 00_intake：客户杂乱资料一键清洗为 Markdown

## 业务职责
真实接单时，客户常直接发来 Word 论文、PDF 报告、Excel 数据表。本模块零依赖（PDF 用 `pymupdf`，DOCX/XLSX 内置标准库 XML 解析兜底）将其统一洗成干净 Markdown，直接喂给大纲生成。

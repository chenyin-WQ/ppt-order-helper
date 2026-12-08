# ppt-order-helper

模块化、可独立迭代的 AI PPT 接单策划与自动化生成 Skill。

## 目录结构

- `SKILL.md`：总控路由（强类型隔离 + 双模式防偷懒规范）
- `00_stability_qa/`：独立稳定性保障中心
  - `01_contract_guards/`：交接契约校验
  - `02_unit_smoke_tests/`：冒烟单测与端到端全链路测试
  - `03_golden_regression/`：黄金样本回归考题
- `frontend_delivery/`：前台接单交付区
  - `00_intake/`：客户杂乱资料（PDF/DOCX/XLSX）一键清洗为 Markdown
  - `01_router/`：前台分诊
  - `02_profiles/`：四大互不干涉的 PPT 类型规则与量化指标（工科答辩 / 竞赛路演 / 商业 BP / 职场述职）
  - `03_extractors/`：样本拆解、去水印、主题色与图片量化
  - `04_renderer/`：样稿试跑（`.png`/`.pptx` 自选）、皮肤卡延续批生成、文字防溢出、高阶版式扩展（两栏对比/四宫格/数据图表/过渡页）与东亚字体补丁
  - `05_gate/`：交稿质检门禁、OpenXML 完整性校验补丁与 PNG 预览导出
- `backend_kb_ops/`：后端样板库运维区
  - `01_ingestor/`：入库安检与结构哈希去重
  - `02_consolidator/`：同类聚类与唯一标准母体合并
  - `03_retriever/`：元数据硬过滤 + 双路检索与 RAG 切片

## 快速运行稳定性测试

```powershell
python 00_stability_qa/01_contract_guards/contract_validator.py
python 00_stability_qa/02_unit_smoke_tests/test_smoke.py
python 00_stability_qa/03_golden_regression/run_golden_regression.py
python 00_stability_qa/02_unit_smoke_tests/run_e2e_test.py
```

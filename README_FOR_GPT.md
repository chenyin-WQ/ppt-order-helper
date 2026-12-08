# ppt-order-helper（ChatGPT / Custom GPTs 安装包使用指南）

## 一、如何导入 ChatGPT / Custom GPTs
1. **方式 A（Custom GPTs 知识库 + 代码解释器）**：
   - 在 ChatGPT 后台创建 GPT → **Configure** → 开启 **Code Interpreter & Data Analysis**。
   - 上传本压缩包 `ppt-order-helper-gpt-bundle.zip`（或解压后上传核心文件）到 **Knowledge**。
   - 在 **Instructions** 中填入：
     > 严格遵循 `SKILL.md` 的四分类互斥路由与接单流程：先锁定 `ppt_type`（`01_engineering_defense` / `02_competition_pitch` / `03_business_bp` / `04_workplace_report`），仅读取对应 `frontend_delivery/02_profiles/<type>/metrics.json` 与 `rules.md`，优先调用 `frontend_delivery/04_renderer/template_clone_patch/template_cloner.py`（克隆母版）或 `sample_preview/render_sample.py`（单页样稿）+ `batch_expand/render_deck.py`（全套生成），再通过 `frontend_delivery/05_gate/` 完成质检与九宫格水印预览。
2. **方式 B（普通 ChatGPT 对话直接上传）**：
   - 在对话中直接把 `ppt-order-helper-gpt-bundle.zip` 拖入输入框，并附上指令：“请解压 `ppt-order-helper-gpt-bundle.zip`，按 `SKILL.md` 规范帮我制作本次 PPT。”

## 二、目录结构速查
- `SKILL.md`：总控路由与交付前审美复核规范
- `frontend_delivery/00_intake/`：客户文档（DOCX/MD/TXT）清洗
- `frontend_delivery/02_profiles/`：4 类独立 PPT 规范与量化参数（`metrics.json` / `rules.md` / `badcases.md`）
- `frontend_delivery/04_renderer/`：单页样稿、整套扩展与模板克隆替换引擎（`template_clone_patch/`，支持文本/表格/图表/图片替换与 `flipH` 去镜像）
- `frontend_delivery/05_gate/`：OOXML 完整性、越界质检、COM/LibreOffice/Pillow 预览导出与可逆水印九宫格（`05_grid_watermark_patch/`）
- `00_stability_qa/`：契约校验、冒烟单测与金标回归

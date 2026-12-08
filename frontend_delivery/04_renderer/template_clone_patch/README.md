# template_clone_patch（母版/模板克隆与槽位精准替换引擎）

- **业务目的**：解决从零画矩形导致样稿缺乏视觉质感的问题，直接复用高完成度参考 `.pptx` 模板的母版、背景图、装饰图形、阴影卡片与图文混排结构。
- **核心能力**：
  1. `inspect_template_slots()`：基于 `iter_leaf_shapes` 递归扫描 GroupShape 内的所有文本框坐标与字号。
  2. `clone_and_fill_deck()`：按需裁剪并重排真实模板页，在 Run 层级原地替换客户文案，100% 保留原模板字体、颜色、阴影与装饰资产，并通过 OOXML 完整性校验。

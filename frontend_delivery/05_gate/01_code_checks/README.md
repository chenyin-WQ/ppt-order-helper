# 01_code_checks：确定性代码硬查

## 检查内容
- 边界越界（`left + width > slide_width` 等）
- 框体交集碰撞（文本框与文本框/未加蒙版的图片重叠）
- 整套模式防偷懒检查（页数齐全、禁用省略词）
- 严格对照 `02_profiles/<类型>/metrics.json` 的字数、色板与亲密性数值

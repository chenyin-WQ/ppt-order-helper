# 02_render_to_png：PPTX 转高清 PNG 预览图

## 业务职责
1. 把生成的 `.pptx` 转为逐页高清 PNG 图片（如通过本地 PowerPoint / LibreOffice + PDF 转图）；
2. **双用途**：
   - 在 **样稿阶段**：如果客户选“看图片防白嫖”，直接输出此图；
   - 在 **质检阶段**：把整套图递给 `03_vlm_judge/` 做视觉看图审查。

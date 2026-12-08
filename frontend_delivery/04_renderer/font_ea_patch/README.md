# font_ea_patch：WPS / PowerPoint 东亚中文字体兼容补丁

## 作用
OOXML 标准中，西文字体（`<a:latin>`）与东亚中文字体（`<a:ea>`）分开存储。本补丁在 `run` 级别设置字体与颜色，并强制写入 `<a:ea typeface="..."/>`，防止客户用 WPS 打开时中文字体退化成宋体。

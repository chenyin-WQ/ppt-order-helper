# 04_ooxml_integrity_patch：OpenXML ZIP 与 XML 完整性校验补丁

## 作用
在交付 `.pptx` 前检查底层 ZIP 归档无重复文件名（防 `Duplicate name` 报错），且所有 `.xml`/`.rels` 文件均能正常解析，避免客户打开时弹出“发现无法读取的内容，是否修复”。

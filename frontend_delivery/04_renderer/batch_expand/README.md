# 04_renderer/batch_expand：母版与皮肤卡延续批生成模块

## 业务职责
在样稿拍板通过后，锁定样稿留存的 `.pptx` 母版底片与 `theme_tokens.json`（皮肤卡），从样板仓库调取带间距规矩的纯线框骨架，强行套用同一套皮肤卡批量生成第 2～N 页原生可编辑 `.pptx`。

## 工科答辩试点

样稿与整套共用渲染器。每个页面可用安放证据的版式来表达自己的结论。

- 实物证据页使用 `layout: image_evidence`，传入 `image_path`、`image_alt`、`points` 和 `caption`。
- 对比页使用 `layout: data_evidence`，同图指标使用统一单位，通过 `chart.unit` 标注。用 `caption` 写清来源或对照基准。遇到多个单位时拆成多张图。
- 结果页使用 `layout: kpi_hero`，每页容纳 1～3 项指标。超过容量时另起一页。
- 可编辑终稿使用 `render_full_deck(..., final_delivery=True)`。先检查自动门禁，再在客户目标软件里导图，逐页确认文字、图表和对比度。

在仓库根目录运行以下命令，用模拟素材复现三页并输出 PPTX 和 PNG。

```powershell
python 00_stability_qa/02_unit_smoke_tests/test_engineering_slide_trial.py --out-dir _demo_out
```

[同一份素材的改前改后预览](../../../00_stability_qa/02_unit_smoke_tests/engineering-slide-trial-comparison.jpg)

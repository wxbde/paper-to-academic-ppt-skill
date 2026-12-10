# 最小调用示例（示例输出，非正式案例答案）

本目录提供一组**合成的示例输入**，用于说明接口与完整流程。示例输出（示例运行目录中的文件）不是平台正式案例结果，也不作为任何评分答案。

## 输入

- `paper_sample.txt`：合成短文，含摘要/引言/方法/结果/局限/结论与一个图题注；
- 模板：由脚本现场生成，不随提交包提供二进制文件。

## 命令

在项目根目录执行：

```bash
# 1) 生成示例模板（运行时才产生 .pptx）
python scripts/make_demo_template.py --out examples/minimal_example/demo_template.pptx

# 2) 运行完整流水线
python scripts/run_pipeline.py \
  --paper examples/minimal_example/paper_sample.txt \
  --template examples/minimal_example/demo_template.pptx \
  --out-dir examples/minimal_example/run_demo \
  --max-figures 1
```

无导出器时可加 `--skip-export`；此时 `export_report.json.status=skipped`，不得据此声称导出一致。

## 示意输出（示例）

提交包内已删除运行产生的二进制文件（`.pptx`/`.pdf`/`.png`），仅保留文本记录。本地复跑后应能在 `examples/minimal_example/run_demo/` 看到：

- `deck.pptx`：约 8 页（封面、主线、问题、方法、结果、局限、结论，按实际抽取结果）；
- `deck_plan.json`：每页含 `claim`、`bullets`、`figure_refs`、`notes`、`sources`；
- `evidence_map.json`：示例页 5 的来源指向 `paper_sample.txt` 第 1 页第 N 块，原文片段为「在公开数据集上，本文方法的结构准确率达到 91.4%…」；
- `chart_manifest.json`：图号 `图1` 的容器尺寸与缩放比；因示例未提供图片目录，源文件标记为 `placeholder_generated` 并在偏差报告中说明；
- `inheritance_report.json`：每页含 `layout_part`、`master_part`、`placeholder_idx_in_slide_xml`；
- `self_check.json`：逐页检查结果；
- `deviation_report.md`：列出示例中的不确定性（研究问题抽取置信度、图表占位图等）；
- `version_log.json`：输入/模板/配置/脚本哈希与各步耗时。

以上文件名与字段是接口示意；具体页数、文本与数值以实际运行为准。

实际自测的文本记录见 `self_test_record.md` 与 `run_demo/*.json`（示例输出，非正式案例答案）。

## 复核方式

1. 打开 `deck.pptx`，在 PowerPoint 中查看每页版式是否为模板版式；
2. 对照 `evidence_map.json` 的 `locator.block` 与 `paper_sample.txt` 段落；
3. 复跑同一命令，比对 `version_log.json` 的哈希是否一致。

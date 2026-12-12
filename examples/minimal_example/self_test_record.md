# 最小示例自测记录（文本记录，示例输出，非正式案例答案）

## v2.1.0 新增自测（按评分标准多轮优化）

| 自测项 | 输入 | 结果 |
|---|---|---|
| 增益对照 | 同一 paper_sample.txt，naive 按段落翻页 vs Skill 主线重组 | `compare_report.json` 9/9 维度客观改善（模板继承率修正后为 1.0） |
| 稳定性 | 2 论文样本×2 次运行 | `stability_report.json` 2/2 stable，页数一致、页规划指纹一致 |
| 全量编译 | 17 个脚本 py_compile | 全部通过 |
| 回归 | 最小样例全流水线 | 98/98 自检 pass，status=completed |

（以下为 v2.0.0 基线自测记录）

本记录对应 `paper_sample.txt` 与由 `scripts/make_demo_template.py` 现场生成的示例模板。
提交包只含文本文件；运行产生的 `.pptx` / `.pdf` / `.png` / `.log` 已按提交规范删除，
仅保留可复核的 JSON/MD 文本记录于 `run_demo/`。

## 运行命令

```bash
python scripts/make_demo_template.py --out examples/minimal_example/demo_template.pptx
python scripts/run_pipeline.py \
  --paper examples/minimal_example/paper_sample.txt \
  --template examples/minimal_example/demo_template.pptx \
  --out-dir examples/minimal_example/run_demo --max-figures 1
```

## 结果摘要

| 项目 | 结果 |
|---|---|
| `version_log.json.status` | `completed` |
| 页数 | 7（封面、主线、问题、方法、结果、局限、结论） |
| 模板真实继承 | 7/7 页 `layout_inherited=true` |
| 一致性自检 | 98/98 项通过（含单句主张、跨页不复读、备注不与页面文字重复、图号在正文出现与封面题名检查） |
| 导出 | `powerpoint_com`；PDF 7 页，PNG 7 页，状态 `ok` |
| 最终复核 | `verification.overall=pass` |
| 回退项 | 15 项（示例模板无页脚/页码占位符，按规则改用文本框并记录） |
| 图号 | `图1`，正文引用与清单一致 |
| 不可追溯数值 | 0 |
| 图表来源 | `图1` 无源文件 → 标注占位图（占位图写明原因，不伪造图形） |

## 输入哈希（用于复跑比对）

- 示例论文：`180dfd84af94793132e0f585…`
- 示例模板：现场生成，哈希随运行时间变化（见 `run_demo/version_log.json`）
- 配置与脚本哈希见 `run_demo/version_log.json`。

## 各阶段耗时（秒，最近一次复跑，机器不同会有差异）

| 阶段 | 耗时 |
|---|---|
| analyze_template | 0.85 |
| extract_paper | 0.28 |
| plan_deck | 0.29 |
| chart_adapter | 0.50 |
| build_pptx | 1.00 |
| consistency_check | 0.77 |
| export_render | 11.51 |
| verify | 0.58 |

## 文本记录索引

- `run_demo/template_profile.json`：模板母版/版式/占位符；
- `run_demo/paper_profile.json`：论文主线与定位；
- `run_demo/deck_plan.json`：页级主张与来源；
- `run_demo/chart_manifest.json`：图号、缩放与哈希；
- `run_demo/inheritance_report.json`：逐页继承关系与回退；
- `run_demo/self_check.json`：逐页检查明细；
- `run_demo/export_report.json`：导出命令、页数、哈希与告警；
- `run_demo/evidence_map.json`：逐页证据映射；
- `run_demo/deviation_report.md`：逐页偏差报告；
- `run_demo/verification.json`、`run_demo/version_log.json`：最终状态与版本记录（`run.log` 为运行产物，已按提交规范从提交包移除，复跑时会自动重建）。

## 补充：PDF 输入端到端自测

另用合成单页 PDF（含中英混合章节标题与 `Figure 1` 题注）以 `pypdf` 后端复跑完整流水线：

- `version_log.status = completed`；
- 章节识别：abstract / introduction / methods / results / limitations / conclusion；
- 图号 `图1` 与正文引用一致；
- 一致性自检 67/67 通过；导出 PDF 7 页、PNG 7 页；
- `verification.overall = pass`，不可追溯数值 0。

说明：上述自测使用合成示例与现场生成模板，证明接口与流程可运行；平台固定案例的质量与增益以平台对照结果为准。

## 补充：真实中文期刊 PDF 回归（v2.0.0）

用真实中文期刊排版稿（ADHD 系统评价，9 页，含图 1–3）端到端复跑：

- `version_log.status = completed`；一致性自检 **128/128**，`verification.overall=pass`；
- 主线页 claim 取论文"本研究对…研究数据进行统计"贡献分句，问题页取"缺乏全国流调数据"，结论页取论文"小结"中的"研究对我国儿童近 ADHD 患病率进行了更新，通过定量合并揭示了…风险因素"，三页互不复读；
- 每页 claim 均为单句；图 1–3 的编号、正文引用、图片嵌入与图注均通过自检；备注四段式且不复述页面文字；
- 修复过程中由真检查抓出并修掉的具体缺陷见 `docs/CHANGELOG.md` 2.0.0 节。

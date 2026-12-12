# 使用与方法说明

## 1. 安装

```bash
python -m pip install python-pptx Pillow
# PDF 抽取后端（任选其一）
python -m pip install pymupdf
# 导出器（任选其一）
#   A. 安装 LibreOffice，确保 soffice 在 PATH 中
#   B. Windows 上确认 PowerPoint COM 可用
```

无需联网、无需 API Key、无需作者个人路径。所有路径通过命令行参数传入。

## 2. 一次完整调用

```bash
python scripts/run_pipeline.py \
  --paper "/path/to/paper.pdf" \
  --template "/path/to/template.pptx" \
  --out-dir "./run/case-01" \
  --figures-dir "./figures/case-01" \
  --max-figures 3
```

参数含义：

| 参数 | 必填 | 含义 |
|---|---|---|
| `--paper` | 是 | 论文材料，支持 pdf/docx/txt/md |
| `--template` | 是 | 指定 PPTX 模板 |
| `--out-dir` | 是 | 运行目录；所有产物写入此处 |
| `--figures-dir` | 否 | 按图号命名的图片目录 |
| `--rules` | 否 | 版式规则 JSON，默认 `config/layout_rules.json` |
| `--font-config` | 否 | 字体对 JSON，默认 `config/font_pairs.json` |
| `--max-figures` | 否 | 最多生成几页结果图，默认 3 |
| `--skip-export` | 否 | 无导出器时使用；导出一致性将标注未验证 |

## 3. 输出解释

| 文件 | 用途 |
|---|---|
| `deck.pptx` | 可编辑演示文件；母版/版式继承真实存在；手工排版型模板的封面、正文页与图表页均为套版生成（模板校徽/色块/装饰线保留在页内）；图表页的图带图注（图号 + 原题名 + 原文页码） |
| `deck.pdf` / `render/slide-*.png` | 导出件，用于逐页比对 |
| `template_profile.json` | 模板母版/版式/占位符清单与主题信息 |
| `paper_profile.json` | 论文主线、章节、图表题注与定位 |
| `deck_plan.json` | 页级主张、要点、图号引用、讲稿、来源；`quality` 记录被丢弃的残片（`fragments_dropped`） |
| `chart_manifest.json` | 图号、源文件、缩放比、留白、哈希 |
| `inheritance_report.json` | 每页 slide→layout→master 关系、占位符记录；套版页另有 `stencil` 字段（来源页、复制形状数、图片数、模板视觉是否保留）；图页在 `decisions[].images[].caption` 记录图注文本与位置 |
| `self_check.json` | 逐页一致性检查明细 |
| `evidence_map.json` | 逐页证据映射与不可追溯数值 |
| `deviation_report.md` | 人可读偏差/回退/不确定性汇总 |
| `version_log.json` / `run.log` | 哈希、命令、耗时、状态与失败阶段 |
| `compare_report.json` | 使用增益客观对照（naive 按段落翻页 vs Skill 主线重组，9 维） |

## 4. 关键方法

1. **占位符真实继承**：用模板版式建页并写占位符；自检重新打开成品验证关系。
2. **证据映射**：页内文字只截断不改写，每条带 `locator.page/block` 与原文 `quote`；PDF 跨块切断的句子先拼回，残片丢弃并记入 `deck_plan.quality.fragments_dropped`。
3. **字号阶梯**：Pillow 实测文本高度，在 16–30pt 阶梯内取最大可行值，逐档记录；run 标 `lang="zh-CN"` 以触发中文避头尾，句末 `。`/`…` 写入前剥掉。
4. **图表 contain 缩放**：等比缩放、居中留白，哈希校验图片已嵌入；图页之间不复读同一句证据。
5. **整册一致性**：页脚/页码/标题位置/留白由规则统一施加，逐页检查。
6. **导出闭环**：导出器探测、PDF 页数校验、PNG 渲染、告警记录。

## 5. 适用场景

- 科研组会/年会汇报：论文转 PPT，要求图号准确、来源可查；
- 学术写作课程：按统一模板批量生成学生汇报骨架；
- 需要交付「可编辑 + 可复核」产物的自动化流程。

## 6. 限制

- 只做截断与保守表述，不补写论文没有的数据；
- 图表矢量源与复杂组合图可能无法从 PDF 抽取，需提供 `--figures-dir`；
- 多母版模板的页型映射依赖启发式，必要时需人工指定；
- PDF/PNG 字体替换的检查依赖导出器是否报告，取不到时明确标注为未验证；
- 本 Skill 不修改模板母版，也不生成正式测试案例或白板。

## 7. 失败处理

| 现象 | 处理 |
|---|---|
| 模板无可用版式 | 回退 `slide_layouts[0]`，偏差记录 `layout_missing` |
| 占位符缺失 | 规则坐标文本框替代，记录 `*_placeholder_missing` |
| 文本溢出 | 阶梯内缩字号；仍溢出则保留最小字号并记录，不硬塞 |
| 字体文件缺失 | 测量退化为估算，记录降级 |
| 图表源失效 | 生成标注占位图，记录 `chart_placeholder_generated` |
| 导出失败 | 保留 PPTX，记录 `export_report.warnings`，状态 failed/skipped |
| 步骤异常 | 保留已完成产物，`version_log.status=failed` 并定位失败步骤 |

## 8. 自查方法

1. 读 `version_log.json.status`，应为 `completed` 或 `completed_with_review`；
2. 读 `deviation_report.md` 总体状态，确认已列全部回退与不确定性；
3. 打开 `deck.pptx`，在 PowerPoint 中查看「开始 → 版式」，确认每页套用了模板版式；
4. 比对 `evidence_map.json` 的来源页码与论文原文；
5. 用相同输入复跑，比对 `version_log.json` 中的哈希与 `self_check.json` 的逐页结果。

## 9. 评测环境（Playground / Harbor）调用

平台评测时用官方 Harness 加载本 Skill，实际输入为 `/input/case.json` 与 `task.md`，产物须写到 `/app/output/`。

```bash
python /skills/weekly-skill/scripts/harbor_run.py \
  --case-json /input/case.json --out-dir /app/output
```

脚本自动从 `case.json` 探测论文材料、模板、图目录与 `output_contract`，调用 `run_pipeline.py`，把可编辑 PPTX、PDF、逐页 PNG 与证据 JSON 汇总到 `/app/output/`，并生成 `result.json`（含 `case_id`、`output_contract` 全部字段、`sources`、`uncertainty`、`change_records` 与 `status`）。若字段结构无法识别，读 `/app/output/case_probe.json` 后用 `--paper` / `--template` / `--case-id` 手动指定重跑。

执行预算：64 模型请求、900 秒、每次响应 16384 tokens。不要编造分数或论文中没有的数据；材料缺失时如实写入 `result.json.status=failed` 与 `uncertainty`。

## 10. 最小示例

见 `examples/minimal_example/README.md`。示例中的输入、命令与输出均为**示例**，不是平台正式案例答案。

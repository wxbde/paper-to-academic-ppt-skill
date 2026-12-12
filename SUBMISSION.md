# 提交说明：论文转学术 PPT Skill

## 一、好任务：解决什么真实问题

论文是连续叙述，PPT 是页级离散表达。把段落切成行不是"论文转 PPT"，结构重写才是。常见失败包括：主线变成"问题→方法→结果→限制"的流程约定，而非论文自己的贡献；一页主张把两三个句子拼在一起；跨页复读同一句；备注把页面文字原样念一遍；结论页拿讨论中转述的他人结果冒充本文结论；图号与正文引用错位；长句溢出或压成小字；模板视觉被覆盖；导出后字体被替换。

本作品聚焦一个可收敛的问题：**让论文到 PPT 的转换同时满足主线成立、页级主张单句、证据可回溯、备注不复读，并把模板套用与导出渲染固化为可复核的事实**。

为什么值得做：这三个判断都能被结构化证据直接支撑或推翻，且覆盖题面要求的六类要素（论文主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染），同时把「导出渲染」作为横切关注点贯穿始终。

## 二、好作品：方案怎么用

作品是一个可被 Agent 加载的 Skill，本体为 `SKILL.md`，配套 13 个可执行脚本（含 `harbor_run.py` 评测入口与 `check_env.py` 依赖体检）、2 份规则配置、2 份参考文档、1 份使用说明和 1 个最小示例。提交包只含文本文件；`.pptx`/`.pdf`/`.png` 均为运行时产物，不随包提交。

**调用方式**（本地一次完整流程）：

```bash
python scripts/run_pipeline.py \
  --paper <论文材料> --template <指定模板.pptx> \
  --out-dir <项目内运行目录> [--figures-dir <图目录>] [--max-figures 3]
```

**评测环境调用**（Playground/Harbor）：`harbor_run.py` 读取 `/input/case.json`，自动探测材料、模板与 `output_contract`，调用同一流水线，把可编辑 PPTX、PDF/PNG 与全部证据汇总到 `/app/output/`，并生成含 `case_id` 与 `output_contract` 全部字段的 `result.json`。若字段结构特殊，`case_probe.json` 会列出候选路径供 `--paper`/`--template` 手动指定。这保证平台固定案例无需预制答案即可运行。

**关键流程**：

1. `analyze_template.py` 解析母版/版式/占位符与主题字体色，输出 `template_profile.json`；
2. `extract_paper.py` 抽取研究问题、方法、结果、限制、小结与图表题注，每条带页码/块号/原文引用；先做排版稿噪声清洗（页眉/作者单位/题注/外文摘要），清洗后为空则回退并标注；
3. `plan_deck.py` 生成页级主张、要点、图号引用、讲稿与来源：主线页锚定论文的贡献句/贡献分句，结论页取论文自己的小结句，每页主张只保留一句且跨页不复读，备注按「承上启下 / 口头强调 / 讲述提示 / 证据定位」生成，不复述页面文字；
4. `chart_adapter.py` 按图号定位图源（`--figures-dir` → PDF 内嵌位图 → PDF 题注区域矢量图栅格化），跳过跨页重复 logo，同页多图按内容流坐标与题注坐标配对，按容器 `contain` 等比缩放并记录缩放比与留白；
5. `build_pptx.py` 用模板版式建页并写入占位符，按字号阶梯处理溢出，统一施加页脚/页码；
6. `consistency_check.py` 重新打开成品逐页检查继承关系、图号、图片哈希、越界、字号与备注；
7. `export_render.py` 导出 PDF/PNG 并记录导出器、命令、页数与告警；
8. `verify.py` 生成逐页证据映射、不可追溯数值清单与偏差报告。

**输入输出**：输入为论文材料（PDF/DOCX/TXT/MD）、指定模板（PPTX）、可选图片目录与配置；输出为 `deck.pptx`、`deck.pdf`、`render/*.png`，以及 `evidence_map.json`、`inheritance_report.json`、`chart_manifest.json`、`self_check.json`、`deviation_report.md`、`version_log.json`、`run.log`。

**适用条件**：存在指定模板且要求继承；需要可编辑与可复核产物；不补写论文中没有的数据。

**异常处理**：版式缺失回退并记录；占位符缺失按安全区规则替代；文本溢出不压到不可读，而是标记待人工拆页；字体缺失降级测量并记录；图源失效生成标注占位图（占位图上直接写明原因）；同页多图无法可靠对应时**不硬套**，改出占位图并记录；导出失败保留 PPTX 并标注未验证。

**针对真实排版稿的加固**（由一次中文期刊排版稿实测暴露的问题驱动，均已写成脚本规则与自检项）：
- 页眉/栏目名/作者单位/通信作者行在拼段前剔除，中文文献中的成段英文不作为主张；
- 章节标题判定加"短、无句读、关键词覆盖率 ≥55%"约束，避免「结果。若出现…」这类正文句切成假章节；中文标题用 `(?![A-Za-z])` 替代失效的 `\b`；
- 标题按排版拆行合并，取以"研究/分析/评价/综述/Meta 分析"结尾的拼接结果；
- 位图抽取改走 `pypdf`（不依赖 PyMuPDF），跨页重复 logo 按"同图出现在 ≥50% 页面"识别并跳过；
- 封面题名进标题占位符、副标题进正文，新增 `cover_title_is_real`、`cover_no_title_duplicate` 两项自检；
- 模板自带空白页在 OOXML 包层面剔除（含 notesSlide 反向引用），避免产出损坏 PPTX。

## 三、好效果：对比与证据

**对比设计**（与平台固定案例一致）：基础 Agent 与加载本 Skill 的 Agent 使用相同论文、相同模板、相同导出环境；相对比较使用组织方白板。本作品不提交正式案例答案，官方分数由平台运行后给出。

**可复核的增益证据由每次运行自动产出**，不依赖文字自述：

| 维度 | 基础 Agent 常见表现 | 本 Skill 的机器可查证据 |
|---|---|---|
| 模板真实套用 | 常生成空白页 + 自由文本框；或把模板示例页删光、只剩白纸 | 骨架型看 slideLayout/master/占位符关系；手工排版型看 `inheritance_report.json` 的 `stencil.template_visual_preserved` 与 `stencil.pictures/non_text_shapes`；`self_check` 的 `slide_layout_relation`、`template_visual_preserved`、`placeholder_inheritance` |
| 内容与来源对齐 | 整段粘贴、数字失配 | `evidence_map.json` 逐页 locator + quote；`verify` 的不可追溯数值清单 |
| 图表适配 | 拉伸变形、图号错位 | `chart_manifest.json` 的 scale/letterbox/哈希；`chart_embedded_*` 检查 |
| 主线与页级主张 | 按段落顺序搬运；多句拼成一条；主线/问题/结论复读同一句 | `claim_single_sentence`、`claims_not_duplicated`；主线页 claim 带论文贡献 locator；结论页取论文"小结"原文 |
| 讲解备注 | 缺失，或把页面文字原样念一遍 | 逐页 `notes_separated_from_page`、`notes_no_verbatim_page_text`；四段式备注含承上启下与证据定位 |
| 批量一致性 | 只修前几页 | 逐页 `page_number`、`shapes_within_page`、`font_size_floor`、`notes_present` |
| 导出渲染 | 字体替换/丢图且无记录 | `export_report.json` 的导出器、命令、页数、哈希、告警 |

**本地自测**：见 `examples/minimal_example/README.md` 的合成示例。示例明确标注为示意输出，不是正式案例结果。自测记录（页数、自检通过率、导出状态、回退项）在 `examples/minimal_example/run_demo/` 中运行后可见；提交包内不包含该运行目录的二进制产物。

**创新点边界**：基础工具能生成 PPT，但不能同时给出「继承关系可查 + 页级证据可查 + 图表哈希可查 + 导出记录可查」这四层证据；本 Skill 的价值在于把四层证据固化为标准输出，使质量与效率增益可被独立复跑验证。

## 四、GitHub 链接说明

作品公开仓库：**https://github.com/wxbde/paper-to-academic-ppt-skill**。`GITHUB_URL.txt` 第一行已填写该链接，第二行指向 `SKILL.md`。已用未登录方式验证仓库主页与 `raw` 文件均返回 200，评审无需登录即可打开。

## 五、提交包与运行时产物边界

提交包只含文本文件（当前 37 个，远低于 50 文件 / 2MB 限制），不含任何 `.pptx`/`.pdf`/`.png`/`.log` 二进制或运行产物。可编辑演示文件、PDF/PNG 预览与逐页证据是**运行时产物**，按 Harbor 约定写入 `/app/output/`，不随 Skill 包提交，也不作为预制答案。

## 六、逐分对齐、增益证据与创新边界（v2.1.0 新增）

- `SCORE_ALIGNMENT.md`：按 task.md 评分维度逐分列出"得分点→负责脚本→自检项→产物证明"，如实写边界。
- `compare_report.json`：`baseline_compare.py` 在同一论文材料上对照 naive 按段落翻页 vs Skill 主线重组，从实际文件算 9 维差异（本地实测 9/9 改善），作为使用增益的可核验证据；不伪造平台对照分数。
- `stability_report.json`：`stability_test.py` 2 样本×2 次验证确定性（本地实测 2/2 stable）。
- `docs/innovation_evidence.md`：逐项写清相对通用 PPT 工具/手工排版的边界与反证。
- `examples/case_bank/README.md`：6 类可复用题集与判分映射。

## 七、可靠体验与异常处理的具体设计

- **触发**：`SKILL.md` 的 `name`/`description` 明确「论文转 PPT / 模板套用 / 图表适配 / 导出渲染」触发场景；评测入口 `harbor_run.py` 优先一次跑完全流程。
- **运行稳定**：论文路径、模板路径、图目录支持绝对路径与相对路径多种基准；探测不到时触发输入目录递归扫描；`case_probe.json` 记录所有候选供人工/ Agent 修正。`output_contract` 字段即使名称未知，也按语义与扩展名推断填入真实产物路径，避免契约字段留空。
- **渲染兜底**：脚本按 LibreOffice → PowerPoint COM 探测；Linux 沙箱两者皆无时，`SKILL.md` 指引 Agent 用平台预装的 office-renderer / pdf-render-tool 补齐真实 PDF/PNG，并逐项核对页数；确实不可用则标注 `partial`，绝不伪造渲染证据。
- **异常可定位**：每一步的耗时、命令、返回码、回退项写入 `version_log.json` 与 `run.log`；`deviation_report.md` 汇总所有不确定性与导出告警。

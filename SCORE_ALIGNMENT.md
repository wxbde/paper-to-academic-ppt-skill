# 评分点逐分对齐表（SCORE_ALIGNMENT）

按 `task.md` 评分维度逐条列出：得分点 → 负责脚本/规则 → 自检项 → 产物证明。
原则：每一分写清"谁负责、怎么验、哪份文件证明"；做不到的如实写边界，不假装覆盖。
本表随版本更新；本地实测见 `examples/minimal_example/self_test_record.md`。

---

## 一、实际效果（40 分）

| 得分点 | 分值 | 负责脚本/规则 | 自检项 | 产物证明 |
|---|---|---|---|---|
| 任务完成度 | 15 | `run_pipeline.py` 串起 分析模板→抽论文→规划页→图表适配→建 PPTX→一致性自检→导出→验证→增益对照 全闭环；`harbor_run.py` 适配平台 case | 流水线每阶段 log；`status=completed/completed_with_review` | `run.log`、`version_log.json`（steps）、`result.json.status` |
| 结果正确性 | 15 | `extract_paper.py` 噪声剔/断句拼回/统计符号修复；`plan_deck.py` 贡献锚点主线+单句主张+结论取小结+备注四段分离；`build_pptx.py` 证据原文截断不补数；`consistency_check.py` 逐页真检查 | `claim_single_sentence`、`claims_not_duplicated`、`cover_title_is_real`、`figure_numbering`、`notes_no_verbatim_page_text`、`font_size_floor` | `self_check.json`（98 项）、`evidence_map.json`（locator+quote）、`deviation_report.md` |
| 结果完整性 | 5 | 封面/主线/问题/方法/结果/限制/结论页型规划；图表适配；导出 PNG/PDF | `slide_count`、`figure_cited_in_text`、`chart_embedded_*`、`page_count` | `deck.pptx`、`deck_plan.json`、`chart_manifest.json`、`render/slide-*.png` |
| 结果可核验性 | 5 | 每页 claim/bullet 带原文 locator(page/block)+quote；版本+哈希+导出参数；偏差报告 | `claim_present`、`evidence_map` 每页有页码块号 | `evidence_map.json`、`version_log.json`、`export_report.json`、`inheritance_report.json` |

## 二、使用增益（25 分）

| 得分点 | 分值 | 负责脚本/规则 | 自检项 | 产物证明 |
|---|---|---|---|---|
| 质量增益 | 15 | 贡献锚点主线、单句主张、跨页去重、备注分离、图表引用对齐、模板真继承 | `baseline_compare.py` 9 维客观对照 | `compare_report.json`（本地实测 9/9 改善） |
| 效率增益 | 5 | 一键出全套产物；字号阶梯自动测量+压缩要点优先于删减；规则化批量一致性免逐页手调 | `version_log.steps` 耗时；字号 attempts 记录 | `version_log.json`、`deviation_report.md`、`layout_rules.json` |
| 增益可验证性 | 5 | `baseline_compare.py` 在同一论文材料上生成 naive 按段落翻页基线 vs Skill 产物，从实际文件算差异 | 对照逐维度 baseline/skill/improved | `compare_report.json`（含 baseline_note/honesty_note） |

> 边界：质量/效率增益最终分数由平台固定案例 + 对照白板判定；本 Skill 提供客观对照工具与实测证据，不伪造平台分数。

## 三、创新增益（15 分）

| 得分点 | 分值 | 负责脚本/规则 | 自检项 | 产物证明 |
|---|---|---|---|---|
| 新增能力 | 5 | 论文贡献锚点主线抽取、页级单句主张、图表题注↔正文引用对齐、备注与页面分离生成、手工排版型模板套版克隆 | 能力各有对应校验项 | `docs/innovation_evidence.md` + `self_check.json` |
| 方法改进 | 5 | 中英文断行禁则、字号阶梯+压缩优先、跨块断句拼回、统计符号修复、图页证据去重、模板套版形状树克隆 | 98 项真检查 | `references/methods.md`、`consistency_check.py`、`stencil.py` |
| 创新证据 | 5 | 逐项写清相对通用 PPT 工具/手工排版的边界与价值 | 边界声明 + 实测反例 | `docs/innovation_evidence.md` |

## 四、可靠体验（10 分）

| 得分点 | 分值 | 负责脚本/规则 | 自检项 | 产物证明 |
|---|---|---|---|---|
| 调用与易用性 | 3 | SKILL frontmatter 写清触发条件；一键入口 + 分步复核 | 按说明能否独立跑通最小样例 | `SKILL.md`、`docs/usage.md`、`examples/minimal_example/README.md` |
| 运行稳定性 | 4 | 确定性页规划与证据映射 | `stability_test.py` 2 样本×2 次，完成态+自检 pass+页数一致+指纹一致 | `stability_report.json`（2/2 通过） |
| 异常处理 | 3 | 模板缺版式/占位符缺失/溢出/字体缺失/图表失效/导出失败/扫描版 PDF 均有识别与处置 | 各回退写入 fallbacks/deviation；非法场景实测 | `deviation_report.md`、`version_log.review_reasons`、`result.json.uncertainty` |

## 五、生态贡献（10 分）

| 得分点 | 分值 | 负责脚本/规则 | 自检项 | 产物证明 |
|---|---|---|---|---|
| 文档完整性 | 3 | SKILL.md(207行) + references(2) + docs(usage/CHANGELOG/innovation_evidence) + SUBMISSION.md | 使用/依赖/模板要求/示例/范围/限制/维护齐全 | 上述文件 |
| 资源可复用性 | 4 | 版式规则、字体对、套版模块、页级大纲、证据映射表、校验脚本、题集、增益对照与稳定性脚本 | 他人能否按模板构造新论文并复用 | `config/`、`scripts/stencil.py`、`examples/case_bank/`、`SCORE_ALIGNMENT.md` |
| 分享推广价值 | 3 | GitHub 公开仓库 + 沉淀案例/方法/题集 | 免登录可打开、可复用 | `GITHUB_URL.txt`、`examples/case_bank/README.md` |

## 六、GitHub 公开链接（附加 5 分）

- 负责：`GITHUB_URL.txt` 第一行写公开仓库链接。
- 自检：匿名 API 核验 `private=false`、文件可读。
- 证明：`https://github.com/wxbde/paper-to-academic-ppt-skill`（提交前匿名确认可打开）。

---

## 覆盖缺口与诚实边界

1. **平台固定案例未本地实测**：数据集因本机缺 bohr 登录态未下载，本地仅用仓库自带样例 + 自建变体验证；正式案例效果由平台下发后决定。
2. **主观质量归属**：主线/主张是否"讲得好"由 Agent/LLM Judge 依论文判断；本 Skill 保证结构、证据、版式可核验，不代替学术判断。
3. **增益分数归属**：平台对照白板判定，本 Skill 提供可核验对照工具，不伪造分数。
4. **扫描版 PDF**：不含 OCR，标记 `completed_with_review` 并明确提示先 OCR，不把残缺内容伪装成功。

# 创新证据与边界（innovation_evidence）

逐项说明相对"基础 Agent / 通用 PPT 工具 / 手工排版"的新增能力与价值，给出可复现证据。
原则：只陈述真实实现并能现场验证的差异，不夸大为平台评分。

## 创新点 1：论文贡献锚点主线（而非流程约定）
- **通用方案**：按摘要→引言→方法→结果顺序把段落贴页，主线是"流程约定"而非论文自身贡献。
- **本 Skill**：`plan_deck.py` 优先取"提出/构建/验证/通过…方法"的贡献分句作主线页主张，排除"研究表明/角标/局限性/伦理"句；结论页取论文自己的"小结/结论"章节，不把他人结果转述当本文结论。
- **证据**：`deck_plan.pages[].claim` + `evidence_map` locator；`SKILL.md` 四条硬规则。

## 创新点 2：一页一句主张 + 跨页不复读
- **通用方案**：一页塞多句长主张，图页之间复读同一句结果。
- **本 Skill**：`split_sentences` 对中文无空格标点也切句；`self_check.claim_single_sentence` 逐页拒绝多句；`claims_not_duplicated` 跨页拒绝复读；图页证据去重。
- **反证**：把两页 claim 改成同一句，`claims_not_duplicated` fail；一页放两句，`claim_single_sentence` fail。

## 创新点 3：备注与页面文字分离生成
- **通用方案**：备注缺失，或把页面文字原样复制到备注。
- **本 Skill**：备注只写"承上启下/口头强调/讲述提示/证据定位"四段；`notes_separated_from_page` 与 `notes_no_verbatim_page_text` 逐页检查（封面同样适用）。
- **反证**：把 claim 原样塞进备注，`notes_no_verbatim_page_text` fail（实测）。

## 创新点 4：真实模板继承与手工排版型套版
- **通用方案**：空白页+自由文本框冒充模板套用；手工排版型模板删页退化成白纸。
- **本 Skill**：骨架型走版式+占位符继承；手工排版型走 `stencil.py` 克隆模具页形状树（复制装饰、重绑图片关系）；`inheritance_report` 每页记 slide→layout→master 与 stencil 标记；`template_visual_preserved=false` 判交付失败。
- **证据**：`inheritance_report.json`（9/9 页 layout_inherited=true）、`self_check` 继承相关项全 pass。

## 创新点 5：真实中文期刊 PDF 的文本治理（本版既有能力）
- **通用方案**：页眉/单位/题注与正文粘成一片，栏/页边界切断句子，统计符号被上标拆散。
- **本 Skill**：行级+句级噪声剔除（清洗后为空自动回退并标注）；跨块断句拼回；I²/χ² 修复；高置信残片丢弃并记 `fragments_dropped`。
- **证据**：`paper_profile.preprocessing`、`deck_plan.quality.fragments_dropped`、`deviation_report.md`。

## 创新点 6：使用增益客观对照 + 稳定性自测（本版新增）
- **通用方案**：增益靠文字自述。
- **本 Skill**：`baseline_compare.py` 在同一论文上对照 naive 按段落翻页 vs Skill 主线重组，从实际文件算 9 维差异；`stability_test.py` 2 样本×2 次验证确定性与产物完整。
- **证据**：`compare_report.json`（本地 9/9 改善）、`stability_report.json`（2/2 stable）。

## 边界与诚实声明
- 本 Skill 保证"图面/页面与论文原文一致、可回溯、版式合规"，不代替学术质量判断。
- 增益对照量化方法能力差异，不伪造平台分数；最终得分由平台固定案例对照白板判定。
- 平台固定案例本地不可得，本地以仓库样例 + 自建变体验证能力与真检查有效性。
- 扫描版 PDF 不含 OCR，明确标记需先 OCR，不把残缺内容伪装成功。

详见 `SCORE_ALIGNMENT.md` 与 `examples/minimal_example/self_test_record.md`。

---
name: paper-to-academic-ppt
description: 论文转学术 PPT：把固定科研论文/研究材料重组为主线成立、页级主张清晰、图表引用可回溯的可编辑学术演示文件，并生成与页面文字分离的讲解备注、逐页证据映射、PDF/PNG 导出件与可复跑记录。用于论文转 PPT、学术汇报、页级大纲与讲稿生成、图表引用对齐、模板套用与导出渲染一致性检查场景。输入为论文材料与模板文件，输出为结构化运行目录。
---

# 论文转学术 PPT Skill

## 用途与核心主张

把「论文 + 模板」转成**主线成立、每页可讲、每页可回溯**的学术汇报册。论文是连续叙述，PPT 是页级离散表达；转换不是把段落切成行，而是结构重写。现有 Agent 最常见的失败是：按段落顺序搬运导致主线丢失；图表编号与正文引用错位；把示意图当实验数据；长句溢出或压成小字；模板视觉被覆盖；备注缺失或把页面文字重念一遍。本 Skill 用五个可机器核验的约束解决：论文贡献锚点、单句页级主张、原文证据定位、图表编号对齐、备注与页面文字分离。

判定做对的三件事：**主线与论文自身贡献一致**（主线页取论文的"本研究…通过…方法…"贡献分句，而不是"问题→方法→结果→限制"的流程约定）；**每页内容能回溯到论文图/表/章节/页码**（`evidence_map.json` 的 locator + quote）；**成品在指定模板中可打开、可编辑、可复跑**（继承关系、哈希、导出件齐全）。

### 本题特有：主线与主张的四条硬规则

1. **一页一句主张**：`split_sentences` 对中文标点无空格也切句（"…问题。我们提出…"必须切成两句）；`self_check.claim_single_sentence` 逐页拒绝多句拼接；跨页 `claims_not_duplicated` 拒绝主线页/问题页/结论页复读同一句。
2. **主线页锚定论文贡献，不写流程约定**：优先取"提出/构建/验证/旨在/通过…方法"的贡献句；整句过长时取含"通过/采用…方法…"的分句，保留原文 locator。带"研究表明/［数字］角标/局限性/注册号/伦理"的句子一律不是贡献句。
3. **结论页引用论文自己的小结**：章节识别覆盖"结论/小结/总结与展望"；无独立小结章节时才回退讨论末段。讨论中转述他人结果的"研究表明…［83］"在结论池降权，不能冒充本文结论。
4. **备注不与页面文字重复**：备注只写「承上启下 / 口头强调（短语而非整句）/ 讲述提示 / 证据定位」四段，`notes_no_verbatim_page_text` 与 `notes_separated_from_page` 逐页检查，封面同样适用。

### 模板分两类，套法不同（关键）

- **骨架型**：颜色、字体、背景、装饰都在母版/版式上。删掉模板示例页、按版式新建即可。
- **手工排版型**：设计画在具体页面上（校徽、吉祥物、色块、装饰线、校训文字），母版只有空占位符、版式内 0 张图片。**整包删页会让成品退化成白纸**——此时必须套版：克隆模板自带页的形状树，只替换文字。

`inheritance_report.json` 中 `stencil` 字段标记套版页；`stencil.template_visual_preserved=false` 即代表模板外观没进成品，属交付失败，不得以「生成成功」上报。

**含图页同样套版**：不能因为「这页有图」就退回版式新建——那会让图表页变成白底，与前后页明显割裂。做法是把模板正文框按 `44% : 56%` 切成"文字列 + 图区"，改实际框宽后再写文字，图放右侧图区并按 `contain` 等比缩放，图下方补一行图注（`图N + 原题名 + 原文第 N 页`）。图注位置夹在「图区下方 ~ 页脚上边界」之间，模板正文框本身贴近页底时也不会写出页面。

**认不出模具页时兜底**：分类靠页内文案标记，纯图片/纯装饰模板可能一页都认不出。此时按「首页当封面、文字形状最多的一页当正文」兜底，避免整套退化成白纸。

### 针对真实排版稿的四条硬规则

真实中文期刊 PDF 不是干净的 Markdown：页眉、作者单位、图表题注、英文摘要会和正文粘成一片；文本块还会在栏/页边界把句子切断。本 Skill 对此有四条硬规则，均由脚本强制执行、并在产物中留下证据：

1. **噪声必剔、但不清空材料**：行级剔除页眉/栏目名/作者行/单位行/题注行，句级剔除题注句、编号小标题、检索式、中文文献中的成段英文；某字段清洗后为空则自动回退并标注 `preprocessing.noise_fallback_fields`——宁可漏删，不可把正文删空。
2. **图表要真抽、不许张冠李戴**：位图抽取走 `pypdf`（不依赖 PyMuPDF），跨页重复的期刊 logo 自动跳过；同页多图时用内容流坐标 + 题注坐标按"图在题注上方"配对。流程图/线框图等**矢量图**在装了 PyMuPDF 时按题注区域栅格化（题注按行定位、须有成形图形、裁后做墨迹检测），装不上或无把握就出**写明原因的占位图**，绝不用顺序硬套或伪造图形。
3. **封面就是真题名**：题名进标题占位符、副标题进正文，正文不重复题名；`cover_title_is_real` 与 `cover_no_title_duplicate` 两项自检兜住回归。
4. **句子必须整**：跨块切断的句子先拼回，被上标拆散的统计符号（`I²`、`χ²`）先修回，剥不掉的残片整条丢弃并记入 `deck_plan.quality.fragments_dropped`。判据只取高置信信号（句首「则/而/并且」、句首「2<」「2≥」、句尾孤立「I」、「［4，10-29］」角标开头），不靠猜测——漏判只影响可读性，误判会丢真实证据。

## 适用条件与不适用条件

适用：
- 输入包含一份科研材料（PDF / DOCX / TXT / MD）与一份 PPTX 模板；
- 需要覆盖封面、主线、问题、方法、结果、限制、结论等主要页型；
- 需要图号与正文引用一致、图表等比适配、备注讲稿、PDF/PNG 导出与偏差记录。

不适用：
- 扫描版/图片版 PDF（文本层几乎为空）——本 Skill 不含 OCR。这类输入会被判定为 `scanned_pdf_likely`，在 `paper.warnings`、`uncertainties` 与 `version_log.review_reasons` 里写明"请先 OCR"，运行态记为 `completed_with_review`（仍正常退出 0、仍交付可编辑文件与导出件），**不把内容残缺伪装成 `completed`**，也不因缺文本层直接中止整例；
- 无模板且明确要求「自由设计视觉风格」——本 Skill 的输出以继承模板为前提；
- 要求虚构数据或补写论文中没有的实验结果——本 Skill 只做截断与保守表述；
- 提交物本身要求二进制文件打包——本 Skill 的提交包只含文本；运行产物在运行时生成。

## Harbor / Playground 评测运行时（评测时优先遵守）

平台用官方 DeepSeek Harness 在固定案例上运行本 Skill。评测环境约定：

- 实际输入：`/input/case.json` 与 `task.md`。**必须读取实际文件及其指向的论文/模板材料**，不得依据题目标签或示例假设内容；PDF 解析拿到的是原始 PDF，没有预抽取答案层。
- 中间工作：`/app/work`。
- 最终产物：`/app/output/`，其中必须有 `result.json`。
- 本 Skill 评测时位于 `/skills/weekly-skill/`（脚本在 `/skills/weekly-skill/scripts/`）。

一键入口：

```bash
python /skills/weekly-skill/scripts/harbor_run.py \
  --case-json /input/case.json --out-dir /app/output
```

脚本每次运行都会写出 `/app/output/case_probe.json`，记录从 `case.json` 探测到的论文/模板/图目录候选与 `output_contract`，便于复核"用了哪份材料"。若自动探测失败（`case.json` 字段结构不同），`result.json.status` 记为 `failed`，此时按 `case.json` 的实际字段手动指定：

```bash
python /skills/weekly-skill/scripts/harbor_run.py \
  --case-json /input/case.json --out-dir /app/output \
  --paper <case.json 中论文材料的实际路径> \
  --template <case.json 中模板的实际路径> \
  [--figures-dir <图目录>] [--case-id <case_id>]
```

`result.json` 必须包含：
- `case_id`（来自 `case.json`）；
- `output_contract` 中的**全部字段**（已自动展开到顶层）；
- `status`：`completed` / `completed_with_review` / `partial` / `failed`；
- `sources`：论文、模板、`case.json` 的路径与 SHA-256；
- `uncertainty`：不确定性与导出告警；
- `change_records`：偏差报告与版本日志索引。

可编辑 PPTX、PDF、逐页 PNG 与全部 JSON 证据会由 `harbor_run.py` 复制到 `/app/output/`。**提交包本身只含文本；不要把运行产物写回 Skill 目录。**

### 导出渲染兜底（重要：Linux 沙箱通常没有 LibreOffice / PowerPoint）

脚本导出器按 LibreOffice → PowerPoint COM 顺序探测；若两者都不可用，`export_report.json` 的 `status` 会是 `failed`，此时**不要因此判定整册失败，也不要用 Pillow 自行拼图冒充渲染**。评测环境预装了渲染工具，按下面顺序补齐真实预览：

1. 用平台提供的 **office-renderer** 工具（或命令行 `soffice --headless --convert-to pdf`）把 `/app/output/deck.pptx` 导出为 `/app/output/deck.pdf`；
2. 用 **pdf-render-tool**、PyMuPDF（`fitz`）或 `pdftoppm -png -r 120` 把 PDF 逐页转成 `/app/output/render/slide-01.png`、`slide-02.png` …；
3. 核对 PDF 页数 == PPTX 页数、PNG 数 == 页数；把实际使用的导出器/命令/页数写回 `export_report.json` 与 `result.json.uncertainty`；
4. 若渲染工具确实不可用，保留 PPTX 与明确说明，把 `result.json.status` 记为 `partial`，绝不伪造 PDF/PNG 或声称渲染一致。

无论走哪条路径，`result.json` 的 `output_contract` 每个字段都必须有真实值或明确的缺失说明，不能留空占位。

执行预算：64 模型请求、900 秒、每次响应 16384 tokens。优先一次调用 `harbor_run.py` 完成全流程；失败时按 `result.json` 提示修正参数后重跑，不重复生成整册。三个案例、每个条件三次重复；真实服务故障单独暂停，不得编造分数或科学数据。

## 环境与依赖准备

**评测环境第一步必须先安装依赖**：`python -m pip install -r /skills/weekly-skill/requirements.txt`（至少 `python -m pip install python-pptx Pillow`）。缺少依赖时脚本会明确报错，此时先安装再运行，不要跳过。

1. 检查 Python 3.10+，执行 `python -m pip install python-pptx Pillow`。
2. 导出器二选一：安装 LibreOffice（`soffice`），或在 Windows 上确认 PowerPoint COM 可用。两者皆无时**先按上文「导出渲染兜底」用平台渲染工具补齐真实 PDF/PNG**；确实无法渲染时才传 `--skip-export` 并在报告中标注导出一致性未验证。
3. PDF 文本抽取后端任一：pypdf（`python -m pip install pypdf`，体积最小）、PyMuPDF、pdfplumber，或 poppler 的 `pdftotext`。
4. 不需要联网；不依赖任何作者个人路径。
5. 可先执行 `python scripts/check_env.py` 做依赖体检，输出 `minimum_ok` / `pdf_text_backend` / `exporter` 三项状态。

## 输入输出契约

输入：
- `--paper`：论文/研究材料路径；
- `--template`：指定 PPTX 模板路径；
- `--out-dir`：运行目录（不得指向个人目录，建议放在当前项目下）；
- 可选 `--figures-dir`：按图号命名的图片目录（如 `图1.png`、`fig2.png`）；
- 可选 `--rules`、`--font-config`、`--max-figures`、`--skip-export`。

输出（位于 `--out-dir`）：
- `deck.pptx`：可编辑演示文件；
- `deck.pdf`、`render/slide-*.png`：导出件（未跳过导出时）；
- `evidence_map.json`：逐页主张、来源定位、图号、备注与不可追溯数值；
- `inheritance_report.json`：每页 slide→layout→master 关系与占位符清单；
- `chart_manifest.json`：图号、来源、缩放比、留白、哈希；
- `self_check.json`：批量一致性自检逐页结果；
- `deviation_report.md`：人可读的偏差、回退、不确定性汇总；
- `version_log.json`、`run.log`：输入/配置/脚本哈希、各步耗时与状态。

## 标准调用流程

以下命令假定当前工作目录为 Skill 根目录；若平台在别处加载本 Skill，请把 `scripts/` 与 `config/` 换成绝对路径（脚本内部已用自身所在目录解析公共模块与总入口）。

**优先使用总入口一次完成全部步骤**：

```bash
python scripts/run_pipeline.py \
  --paper "<论文材料路径>" \
  --template "<模板.pptx路径>" \
  --out-dir "<项目内运行目录>" \
  --figures-dir "<可选图片目录>" \
  --max-figures 3
```

若需单独复核某一步，按顺序调用（参数详见各脚本 `--help`）：

```bash
python scripts/analyze_template.py --template <tpl> --out <dir>/template_profile.json
python scripts/extract_paper.py --paper <paper> --out <dir>/paper_profile.json
python scripts/plan_deck.py --paper-profile <dir>/paper_profile.json --template-profile <dir>/template_profile.json --out <dir>/deck_plan.json
python scripts/chart_adapter.py --paper-profile <dir>/paper_profile.json --template-profile <dir>/template_profile.json --deck-plan <dir>/deck_plan.json --out-dir <dir>
python scripts/build_pptx.py --template <tpl> --deck-plan <dir>/deck_plan.json --chart-manifest <dir>/chart_manifest.json --out <dir>/deck.pptx --run-dir <dir> --template-profile <dir>/template_profile.json
python scripts/consistency_check.py --pptx <dir>/deck.pptx --deck-plan <dir>/deck_plan.json --chart-manifest <dir>/chart_manifest.json --inheritance <dir>/inheritance_report.json --out <dir>/self_check.json
python scripts/export_render.py --pptx <dir>/deck.pptx --out-dir <dir>
python scripts/verify.py --deck-plan <dir>/deck_plan.json --pptx <dir>/deck.pptx --self-check <dir>/self_check.json --export-report <dir>/export_report.json --inheritance <dir>/inheritance_report.json --out-dir <dir>
```

调用前先确认输入文件存在；调用后必须读取 `version_log.json` 的 `status` 与 `deviation_report.md` 的总体状态，不得只凭「生成了 pptx」判定成功。

## 关键方法与不可退让的规则

1. **真实继承与真实套版**：骨架型模板通过 `Presentation(template).slides.add_slide(layout)` 建页并优先写占位符；手工排版型模板必须走 `stencil.py` 克隆模具页（复制形状树 + 重绑 `r:embed`/`r:id`），只替换文字、保留全部装饰。`inheritance_report.json` 每页必须记录 slideLayout 关系与目标 part，套版页另记 `stencil`；`self_check.json` 的 `slide_layout_relation`、`template_visual_preserved`（或非套版页的 `placeholder_inheritance`）不得失败。禁止用空白页+自由文本框冒充模板套用。
2. **文本必须按容器换行，且按中文禁则断行**：写文本前强制 `word_wrap=True`，否则模板文本框的"不自动换行"会让文字横向溢出、与下方元素叠字；字号上限取模板原设计字号，不得擅自放大。每个 run 还要标 `lang="zh-CN"`（见 `_set_east_asian_font`）：不标语言时 PowerPoint 按拉丁规则断行，会出现以「（」结尾、以「、」或「）」开头的行（中文避头尾失效），标了才套用中文行首/行尾禁则。句末句号与省略号在写入前剥掉——它们最容易被挤成单独一行（「…（P<0.05）」换行后只剩「。」）。
3. **证据优先，但不上半截句**：每页 claim 与 bullet 都来自 `paper_profile` 的原文句子，只做截断（`transform=truncate_only`），保留 `locator.page` / `locator.block` / `quote`。不得补写论文没有的数字。不可追溯数值会由 `verify.py` 标红。真实 PDF 的文本块会在栏/页边界切断句子，因此抽取阶段必须做**跨块拼接**：上一块没有句末标点、下一块以汉字开头（「…，注意」+「力障碍型…」）就拼回整句；上一块以 I/χ/R 结尾、下一块以「2<」开头（上标 ² 丢失）也拼回并修正为 I²/χ²。拼不回的续句（以「则」「而」「软件中，」开头）剥掉续接词后使用；剥不动、或句尾只剩「，注意」「结果显示」这类残片，就整条丢弃并记入 `deck_plan.quality.fragments_dropped`——宁可少一条要点，也不让页面出现读不通的半句话。参考文献角标开头（「［4，10-29］，共有样本…」）与表头行（「2 值（%） P 值 t 值 P 值」）同样不得当主张。
4. **字号阶梯**：正文与标题字号从 `config/layout_rules.json` 的字号阶梯中取最大可行值，正文不低于 `min_font_pt`（默认 16），标题不低于 `title_min_font_pt`（默认 22）。测量用 Pillow 实测字体文件，逐档结果写入 `text_fits.attempts`。溢出时按「阶梯内缩小 → **压缩要点** → 删减条目 → 拆页 → 标记未解决」处理，**绝不把字号压到不可读**。压缩优先于删除：先把超长要点截到首个分句（完整表述仍在该页备注里），只有压完仍放不下才删，删了什么写入 `body_items_dropped`。字号另有上限 `body_max_font_pt`（默认 24）、图页再压到 `figure_page_max_font_pt`（默认 20）——窄栏里选到 28pt 会把 `95%CI=5.1%~7.2%` 这类串挤成三行。测量前先把可用高度收紧到页脚上边界以上（`_clamp_box_height` + `_footer_band_top`）：图表页等窄栏版式的占位符常延伸到页底，只按占位符自身高度测量，文字会压到页脚并写出页面。被删减的要点写入 `body_items_dropped`，含被删文案片段。
5. **图表适配**：图号统一取论文题注编号，正文引用由 `deck_plan.figure_refs` 生成。图片按容器 `contain` 等比缩放，记录 scale 与 letterbox；哈希必须能在**该页挂着的图片**里找到（只查包内 media 会误判：占位符插图失败时媒体已入包、页上却没有图）。占位符插图失败要降级为按占位符几何直接插图，并删除残留的空图片框。套版图页另加图注（编号、原题名、原文页码），使图可被逐页核对。缺图时生成明确标注的占位图并写入偏差，绝不静默丢图或拉伸变形。图页之间**证据去重**：前面图页已当主张或要点讲过的原句，后面的图页不再复读；结果句讲完时宁可少一条要点，也不要三张图页挂同一句话。
6. **批量一致性与讲解分离**：页脚、页码、标题位置、留白与字号层级由规则统一施加到**整册每一页**；`consistency_check.py` 逐页检查页码文本、形状越界、字号下限、`claim_single_sentence`、`claims_not_duplicated`、`notes_separated_from_page`、`notes_no_verbatim_page_text`。只写「备注非空」不算合格——把页面 claim 原样塞进备注直接判失败。
7. **字体颜色**：默认继承模板主题字体与主题色，仅在规则显式要求时设置字号与东亚字体；`config/font_pairs.json` 提供中英搭配与测量字体回退，字体文件缺失时记录为测量降级，不得据此改动正文。
8. **导出渲染**：优先 LibreOffice，回退 PowerPoint COM；记录导出器、命令、PDF 页数、PNG 数与告警。PDF 页数必须等于 PPTX 页数；不一致时状态置为 `page_count_mismatch` 并进入偏差报告。字体替换报告取不到时明确写「导出器未报告」，不得声称一致。
9. **使用增益客观对照**（`baseline_compare.py`）：同一论文材料上生成 naive 按段落翻页基线 vs Skill 主线重组产物，从实际文件算 9 维差异（页型覆盖/单句主张/跨页去重/证据定位/备注分离/图号对齐/模板继承/文本合规/字号阶梯），产出 `compare_report.json`（含诚实边界，不伪造平台分数）。
10. **运行稳定性自测**（`stability_test.py`）：2 样本×2 次运行，验证完成态 + 自检 pass + 页数一致 + 页规划指纹一致。

## 异常处理

- 模板缺版式：回退到 `slide_layouts[0]`，写入 `fallbacks.type=layout_missing`；
- 占位符缺失：按安全区规则添加文本框，写入 `*_placeholder_missing`；
- 标题/正文仍溢出：先删减末尾次要要点（`body_items_dropped`，写明删了什么）；只剩主张仍放不下时保留最小字号原样，写入 `title_overflow` / `body_overflow`，不硬塞；
- 字体文件缺失：测量退化为字符数估算，写入 `measurement_font_missing`；
- 图表源文件失效：生成标注占位图，写入 `chart_placeholder_generated`；
- 导出失败或导出器缺失：保留 PPTX，写入 `export_report.warnings`，状态标注 skipped/failed；
- 任一步骤异常：`run_pipeline.py` 保留已完成产物，`version_log.status=failed` 并记录失败步骤。

## 自查清单（交付前必须逐项确认）

- 评测环境下 `/app/output/result.json` 存在，含 `case_id`、`output_contract` 全部字段、`sources`、`uncertainty`、`change_records`，且 `status` 与流水线状态一致；
- `version_log.json` 存在且 `status` 为 `completed` 或 `completed_with_review`；
- `deck.pptx` 可打开、可编辑，页数等于 `deck_plan.page_count`；
- `inheritance_report.json` 中所有页 `layout_inherited=true`；
- `self_check.json` 无 `slide_layout_relation` / `template_visual_preserved` / `stencil_text_replaced` / `placeholder_inheritance` / `chart_embedded_*` / `no_empty_picture_placeholder` 失败；
- 新增四项逐页真检查全过：`claim_single_sentence`（每页一句）、`claims_not_duplicated`（跨页不复读）、`notes_separated_from_page`（备注有独立结构）、`notes_no_verbatim_page_text`（备注不复述页面文字）；
- `deck_plan.json` 的主线页 claim 不是"汇报沿…展开"这类流程约定（除非材料确实无可抽取贡献且已标 uncertainty）；结论页 claim 带论文自己的"小结/结论"来源，不是他人结果转述；
- 套版页 `stencil.pictures` 与 `non_text_shapes` 之和大于 0（模板视觉确实进了成品）；
- `evidence_map.json` 每页至少有一条带页码与块号的来源；
- 逐页读过 `render/slide-*.png`：页面上没有半截句（「则各研究间…，I」「2 ≥50%」「力障碍型」）、没有只剩标点的一行、没有以「（」结尾或以「、」开头的行；`deck_plan.quality.fragments_dropped` 已说明被丢弃的残片；
- 图页之间没有重复同一句要点；
- `deviation_report.md` 已列出所有回退、不确定性与导出告警；
- 若未跳过导出，`deck.pdf` 页数等于 PPTX 页数，`render/` 中有逐页 PNG。

## 资源索引

- `scripts/`：全部可执行脚本（本地总入口 `run_pipeline.py`，评测运行时总入口 `harbor_run.py`）；`stencil.py` 是模板页克隆（套版）模块；
- `config/layout_rules.json`：字号阶梯、安全区、页脚页码、页型映射；
- `config/font_pairs.json`：中英文字体对与测量字体文件；
- `references/methods.md`：方法细节、检查项定义与判定阈值；
- `references/template_preparation.md`：模板准备规范与版式命名约定；
- `examples/minimal_example/`：最小可运行示例（示例输出，非正式案例答案）；
- `examples/case_bank/README.md`：可复用题集与判分映射；
- `SCORE_ALIGNMENT.md`：评分点逐分对齐表（得分点→脚本→自检→产物证明）；
- `docs/innovation_evidence.md`：创新点相对已有方案的边界与反证；
- `docs/usage.md`：完整调用说明、限制与故障处理。

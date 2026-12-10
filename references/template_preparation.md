# 模板准备规范

本 Skill 不修改模板母版；它读取模板并使用其中的版式。模板质量直接决定套用效果，因此提交/使用时按以下规范准备。

## 1. 文件要求

- 格式为 `.pptx`（OOXML）。旧版 `.ppt` 需先另存为 `.pptx`。
- 页面比例建议 16:9（13.333 × 7.5 in）。4:3 模板可用，但需同步修改 `config/layout_rules.json` 的 `slide_area_in` 与安全区。
- 模板中至少包含以下版式之一（名称可自定义，Skill 通过占位符组合与名称启发式识别）：
  - 封面：title + subtitle；
  - 内容：title + body；
  - 图表：picture/chart 占位符，或名称含 picture/figure/图；
  - 空白：无占位符（作回退用）。
- 主题字体与主题色在模板的 theme 中定义，Skill 默认继承，不硬编码覆盖。

## 2. 版式命名约定（用于提高识别准确性）

| 页型 | 建议版式名 | 关键占位符 |
|---|---|---|
| cover | Title Slide / 封面 | title, subtitle |
| section | Section Header / 节标题 | title, body |
| content | Title and Content / 标题和内容 | title, body |
| two_column | Two Content / 两栏内容 | title, body ×2 |
| figure | Picture with Caption / 图片 | title, picture/chart |
| table | Table / 表格 | title, table |
| blank | Blank / 空白 | 无 |

识别结果写入 `template_profile.json.page_type_suggestions`。若自动映射不符合预期，可在调用前把自定义映射注入 `layout_rules.json._layout_suggestions`（高级用法），或在 `deck_plan.json` 中直接改 `layout_key` 后从 `build_pptx.py` 开始重跑。

## 3. 占位符要求

- 占位符 `idx` 必须唯一；`build_pptx.py` 用 idx 作为角色映射键；
- 标题占位符不要放在页脚位置；正文占位符高度应留出至少 3 行 20pt 文本空间；
- 图片占位符若存在，`insert_picture` 会按占位符尺寸放入；若不存在，按 `config/layout_rules.json.chart` 的容器规则放到安全区右侧；
- 页脚/页码占位符可选；缺失时按规则坐标添加文本框，并在偏差报告中标记 `*_placeholder_missing`。

## 4. 字体准备

- 主题字体建议：中文微软雅黑 / 思源黑体，英文 Arial / Calibri；
- 测量字体文件路径在 `config/font_pairs.json.font_files` 中声明；缺失时退化为估算并记录，不影响主题继承；
- 导出环境需安装所需字体，否则 PDF/PNG 可能发生替换；替换报告取不到时会在 `export_report.json` 中明确标注。

## 5. 图表准备

- 将论文中的图导出为 PNG/JPG，按图号命名后放进 `--figures-dir`，例如 `图1.png`、`fig2.png`、`figure_3.png`；
- 若未提供图片目录，Skill 会尝试从论文 PDF 的题注所在页抽取位图；矢量图或复杂组合图可能抽取失败，此时生成标注占位图并写入偏差；
- 不要在 PPTX 模板里预先嵌入图表并指望 Skill 复用——Skill 按图号重新适配，保证图号与正文引用一致。

## 6. 与评分维度的对应

| 维度 | 本规范提供的证据 |
|---|---|
| 模板套用 | `template_profile.json` + `inheritance_report.json` + `self_check.slide_layout_relation` |
| 版式约束 | `layout_rules.json` + `text_fits.attempts` + `shapes_within_page` |
| 字体颜色 | `font_pairs.json` + 主题继承策略 + 字号下限检查 |
| 图表适配 | `chart_manifest.json` + `chart_embedded_*` 哈希检查 |
| 批量一致性 | 逐页 `page_number` / `footer` / `notes_present` 检查 |
| 导出渲染 | `export_report.json` + `render/*.png` + 页数一致性 |

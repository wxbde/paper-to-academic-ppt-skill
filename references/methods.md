# 方法与判定阈值

本文件是 SKILL.md 的展开说明，供 Agent 在需要精确判定或排查问题时读取。

## 1. 模板真实继承的判定

模板分两类，判定方式不同：

- **骨架型**：设计在母版/版式里（颜色、字体、背景、装饰都在 layout 上）。这类模板可以「删掉示例页 + 用版式新建」。
- **手工排版型**：设计画在具体页面上（校徽、吉祥物、色块、装饰线、校训文字）。这类模板的母版只有空占位符，版式里 0 张图片。**整包删页会让成品变成白纸**，此时必须走「套版」。

### 1.1 套版（stencil）

`stencil.py` + `build_pptx.py` 的套版路径：

1. 按页内文案给模板自带页分类：`cover`（演示标题/单位名称/姓名）、`toc`（目录）、`section`（章节名称）、`content`（页面标题/正文内容）、`ending`（谢谢）。匹配前去空白转小写。
2. 在同一个包里克隆模具页：`add_slide(模具页自己的 layout)` → 清空由版式带进来的占位符 → 深拷贝模具页形状树（`p:sp/p:pic/p:graphicFrame/p:cxnSp/p:grpSp`）。
3. 重新绑定 `r:embed` / `r:id`：逐个关系取 `src_part.rels[old_rid]`，用 `dst_slide.part.relate_to(target_part, reltype)` 换新 rId。不重绑会指向旧页的关系，图片在成品里丢失。
4. 按文案给文本框分配角色（`attribution` / `body` / `title`），只替换这些框的文字，其余装饰原样保留；`attribution`（"请输入单位名称/科室/姓名"）清空并记录 `stencil_attribution_cleared`。
5. 字号上限取模板原字号（`text_fits` 中 `max_pt`），不得超过模板设计；文本框强制 `word_wrap=True`，否则模板的"不自动换行"会让文字横向溢出、与下方元素叠字。
6. 全部内容页生成完毕后才移除模具页（`stencil.drop_slides`，按 `sldId` 移除并 `drop_rel` 断开关系），页数记入 `inheritance_report.json.template_slides_removed`。

含图页同样套版（`layout_key=figure → content` 模具）。此前的做法是"含图页走版式新建"，结果是图表页白底、与前后页割裂。现在改为：

- 把模板正文框切成 `44% : 56%`：`text_w = body_w * 0.44`，并**改模板正文框的实际宽度**（`body_target.width`），使测量与渲染同一口径；模板正文框常是整页宽（实测 11.67in / 13.33in），不收窄文字必然压到图上；
- 图区 = 正文框右侧剩余部分，高度夹到页脚上边界以上并预留 0.46in 给图注；
- 图按 `contain` 等比缩放后在图区内居中，不拉伸；
- 图下方补一行图注：`图N + 原题名 + （原文第 N 页）`，字号 `caption_font_pt`（默认 12），位置夹在「图区底部 ~ 页脚上边界」之间——模板正文框本身贴近页底时，直接按图区底部加会写出页面（示例模板曾出现 top=7.53 / 页高 7.5）；
- 图注字号按 `caption_font_pt` 单独判定，不套正文 16pt 下限。

`stencil.pick_stencils` 在分类失败时兜底：首页当封面、文字形状最多的一页当正文。纯图片/纯装饰模板靠文案标记一页都认不出，没有兜底就整套退化成白纸。

`inheritance_report.json` 中每页记录：

- `layout_part`：slide 的 slideLayout 关系目标 part 名；
- `master_part`：该 layout 的 slideMaster part 名；
- `placeholder_idx_in_slide_xml`：slide XML 中 `p:ph` 的 idx 列表；
- `stencil`：套版页才有，含 `kind`、`cloned_from_slide`、`shapes_copied`、`rels_rebound`、`pictures`、`non_text_shapes`、`template_visual_preserved`、`preserved_texts`；
- `layout_inherited`：存在 slideLayout 关系，且「占位符数 > 0」或「模板图形已复制」至少一项成立。

`consistency_check.py` 重新打开成品 PPTX，独立验证：

- 每页 slideLayout 关系存在且 target part 与构建记录相同；
- 套版页：`template_visual_preserved`（图片 + 非文本形状 > 0）与 `stencil_text_replaced`（不残留"请输入…"）必须通过；
- 非套版页：slide XML 中 `p:ph` 数量与构建记录相同；
- 因此「套用模板」不是自述，而是可由他人复跑的 XML 关系 + 形状清单事实。

只查占位符会空转：空白页同样可以挂满占位符而丢失全部模板外观，`template_visual_preserved` 就是为堵这个空转加的。

若模板只有 1 个母版，`prs.slide_layouts` 与 `master.slide_layouts` 的索引一致；若多母版，以 `template_profile.layouts[].global_index` 为准，避免索引错位。

## 2. 论文主线的抽取边界

`extract_paper.py` 逐页逐块读取文本，按章节标题正则归类。每条主线条目保留：

- `text`：原文句子（按中英文句末标点切分）；
- `locator.page`、`locator.block`：PDF 页号与块号（DOCX/TXT 统一为第 1 页，块号为段落序号）；
- `quote`：原文片段（最长 160 字）；
- `confidence`：启发式命中数 ≥2 为 high，否则 medium/low；
- `section`：所属章节类型。
- 封面标题兜底：若 `title_guess` 落在期刊页眉/投稿信息（含 http、E-mail、排版稿等），回退到材料文件名；封面题名中的年份不是实验结果数值，不纳入不可追溯数值检查。

### 2.1 排版稿噪声清洗（宁可漏删，不可错删）

中文期刊排版稿经 pypdf / pdftotext 抽取后，页眉、栏目名、作者单位、通信作者、图表题注、英文摘要会与正文粘成一片。直接进入汇报页会产生三类硬伤：封面写成期刊页眉、结果页把「统计学方法」当结论、中文页混入英文摘要。

清洗分三层，并**始终保留兜底**：

1. **行级**：含 `http/DOI/E-mail/排版稿/通信作者/基金项目/引用本文` 等标记、纯页码（`·1·`）、栏目名（`·医学循证·`）、作者行（`张三，李四`）、单位行（`1.100700 北京市，…医院`）、题注行（`图1/表1/Figure 1`）不进段落；
2. **句级**：题注句、编号小标题（`2.4 统计学方法`）、检索式（`［Mesh］/［TIAB］`）、小标题串联句（一行里 ≥2 个 `2.3.1` 编号）、以及**中文文献中的成段英文**（CJK 占比 <15% 且字母 ≥20）不作为主张；
3. **兜底**：某字段清洗后为空时，自动回退到未清洗句并写入 `preprocessing.noise_fallback_fields` 与 `uncertainties`，避免"越清洗越空"。

中文/英文文献判定用 `cjk > latin/3`：英文字母数天然是汉字数倍，直接比较会把中文期刊误判为英文文献而清空正文。

#### 2.1.1 句子级修补（清洗后再修一次）

抽出来的句子常带排版残留，直接上页会读起来像乱码。`extract_paper.py` 在过滤前做五件事，顺序不能反（先拼块、再剥小标题、后清空格，否则 `回归 亚组分析` 被粘成一串就剥不干净）：

1. **跨块拼接**：PDF 文本块会在栏/页边界切断句子，`_can_stitch` 只认两种高置信情形——上一段无句末标点且以汉字结尾、下一段以汉字开头（`…，注意` + `力障碍型（ADHD-I）…` → `…，注意力障碍型…`）；或上一段以 `I/χ/R` 结尾、下一段以 `2<`/`2≥` 开头（上标 ² 丢失）。含 `AND/OR/Mesh/#n` 的检索式行一律不拼，避免整段检索策略被粘成一坨。
2. **表格/公式残片**：`strip_leading_fragments` 剥掉句首"纯数字 + 比较符 + 逗号"的片段（`2=97.9%，`——中文期刊 `I²=97.9%` 的上标丢失所致）。剥完不足 12 字就保留原句，交给噪声判定；剥不掉的由 `TABLE_FRAGMENT_HEAD_RE` 直接判噪声。
3. **续接词/工具短语**：`strip_leading_particles` 剥掉句首 `则/而/并且/且/故/亦/仍/以及/及` 与 `软件中，`/`系统中，` 这类残头（前一句被块边界截断留下的），剥完主体仍是完整陈述；剩余不足 12 字则不动。
4. **编号小标题链**：`2.3.3 患病率亚组分析和Meta 回归 亚组分析结果显示…` 前面的目录标题不是句子成分，贪婪匹配到最后一个空格后剥掉。
5. **多余空格**：PDF 双栏拼接会留下 `（ 95%CI` / `患病率 ，` / `合 并` / `频率高） （OR=…`。空格是断行点，会让 `（` 甩到行尾、逗号甩到行首。`normalize_inline_spaces` 清括号内侧、标点前后与相邻括号之间的空格，并去掉汉字之间的单空格（汉字↔英文之间的空格保留，`Meta 分析` 不能粘成 `Meta分析`）。

另有四类直接判噪声、不进主张：表格表头（多个括号单元串联且无句读，或 `2 值（%） P 值 t 值 P 值` 这种统计量名堆叠）、参考文献角标开头（`［4，10-29］，共有样本…`）、检索式整行、以及**拼不回的残片**（句首 `则/而`、句首 `2<`、句尾孤立 `I`）。残片由 `common.is_fragment` 判定，`plan_deck.py` 丢弃并记入 `deck_plan.quality.fragments_dropped`——宁可少一条要点，也不让页面出现读不通的半句话。

切句用 `common.truncate` 截断时**优先落在完整分句**上，并保证括号闭合：截断点落在括号内时补右括号（已有省略号时补括号比删掉整段更保信息），括号顺序错乱（`…等）（OR=2.305`）时先删错位的右括号再补。截断后还要清句尾残片（`，注意`/`，其中`/孤立 `I`）与"只剩引子"的尾巴（`…合并效应量。Meta 分析结果显示` → 回退到上一个句末标点），在词中间收尾时补 `…` 明示节选。

上标修复 `repair_superscripts` 把 `I2<50%`、`χ2=…` 还原为 `I²<50%`、`χ²=…`；只匹配统计符号后的 `2`，其他数字不动。

### 2.1.2 扫描版 PDF 的判定边界

`chars_per_page = 全文字符数 / 页数 < 60` 时判为 `scanned_pdf_likely`：这类文件没有文本层，本 Skill 不含 OCR，继续跑只会得到空壳。处理方式是**明确报边界**而不是假装成功：

- `paper_profile.preprocessing.scanned_pdf_likely = true`，`chars_per_page` 一并记录；
- `paper.warnings` 与 `uncertainties` 各写一条"请先 OCR / 改用原始排版稿"；
- `run_pipeline` 的 `version_log.status = completed_with_review`（不是 `completed`），退出码 0，`review_reasons` 写明原因。仍照常产出可编辑 PPTX、证据映射与导出件，避免外部 harness 把非零退出当成整例失败、导致该案例零交付；内容残缺由状态与不确定性字段负责说明，不靠中止流程来表达。


### 2.2 章节标题判定

`_match_section_header` 只接受**短、无句读、关键词覆盖该行大部分内容**的行：

- 长度 ≤48 字，且不含 `。！？；，`；
- 关键词匹配长度 ≥ 该行的 55%（防止「结果。若出现重复发表…」这类正文句被当成「结果」章节）；
- `【摘要】`/`Abstract`/`参考文献` 作为强标题，即使与正文粘成一行也能切出。

中文标题后的词边界用 `(?![A-Za-z])` 而非 `\b`：`\b` 在「4 讨论与局限」这类标题上不成立，会导致章节识别失败、讨论内容并进结果页。

### 2.3 标题合并

期刊标题常被排版拆成 2~3 行，只取"第一行长度 >8"会得到半截标题。`_guess_title` 逐行累积到作者行/摘要标记/句末标点为止，优先取以「研究/分析/评价/综述/调查/试验/Meta 分析」等结尾的拼接结果，并跳过页眉、单位、题注行。

`plan_deck.py` 只做 `truncate_only` 变换：把原文句子截断到指定字数并在前面加「主张：」或「•」。因此任何页内事实都可回溯到 `quote`。`verify.py` 会抽取页内所有数值，若某数值不在该页来源 quote 中且不是图号，则记入 `untraceable_numbers`，总体状态降为 `needs_review`。

封面页单独处理：`page.title` 放真题名（进 CENTER_TITLE 占位符），`claim` 放副标题；`build_pptx.py` 对 `page_type=cover` 不加「主张：」前缀、不重复题名，避免题名与副标题在同一区域叠字。

## 3. 字号与间距阶梯

规则来源：`config/layout_rules.json`。

- 字号阶梯：30/28/26/24/22/20/18/16 pt；
- 正文下限 16 pt，标题下限 22 pt；
- 行距 1.18，段间距 10 pt；
- 测量 DPI 144；文本行数用 Pillow `getlength` 按像素宽度贪心换行（中文按单字断行，拉丁按词断行）；
- 逐档记录 `attempts: [{size_pt, height_in, fits, line_counts}]`。

溢出处理顺序（`overflow_policy.order`）：

1. `shrink_within_ladder`：在下限以上选最大可行字号。字号另有上限 `body_max_font_pt`（默认 24），图页再压到 `figure_page_max_font_pt`（默认 20）——窄栏里选到 28pt 会把 `95%CI=5.1%~7.2%` 这类串挤成两三行；
2. `condense_bullets`：**先压缩、后删除**。`build_pptx._condense_bullets` 把超长要点截到首个分句（`bullet_condense_chars`，默认 26），完整表述仍留在该页备注里；压缩记录 `fallbacks[type=body_items_condensed]`。压完仍放不下，`_fit_or_trim` 才从末尾逐条删除并重测，删掉的写入 `fallbacks[type=body_items_dropped]`（含被删文案前 16 字），保证"删了什么"可复核；
3. `split_to_next_page`：拆页（本版本通过 `plan_deck.py` 的图分页与 `max_bullets` 实现，不在生成阶段隐式拆）；
4. `mark_unresolved`：写入偏差报告，不压缩到不可读。

**可写区域先收紧再测量**：正文容器的可用高度取 `min(占位符高度, 页脚上边界 − 0.08in − 容器上边界)`（`_clamp_box_height` + `_footer_band_top`）。图表页等窄栏版式的占位符常常一直延伸到页面底部，若不收紧，文字会压到页脚并写出页面下边界——只按占位符自身高度测量是量不出来的。

字体测量文件缺失时，`layout_engine.py` 退化为 CJK 1em / ASCII 0.55em 的估算，并在 `FontResolver.missing_files` 中记录；该降级只影响溢出预测，不改变 PPTX 中的字体设置。

### 3.1 中文断行与句末标点

- **中文禁则靠语言标记触发**：`_write_paragraphs` 给每个 run 设 `lang="zh-CN"`（`altLang=en-US`）。不标语言时 PowerPoint 按拉丁规则断行，页面上会出现以 `（` 结尾、以 `、` 或 `）` 开头的行；标了才套用中文行首/行尾禁则。这是唯一可靠的开关——`U+2060`（WORD JOINER）只能粘数值串，PowerPoint 不认它做避头尾。
- **句末标点在写入前剥掉**：`。` 与 `…` 在行宽临界时会被挤成单独一行（`…（P<0.05）` 换行后只剩 `。`；`…患儿…` 换行后只剩 `…`）。写入时 `rstrip("。…")`，页面上不再出现只剩标点的一行。
- 数值串保护仍在：`=` `<` `>` `~` `%` `±` 后插 `U+2060`，配合字号上限（正文 24pt、图页 20pt）避免 `95%CI=5.1%~7.2%` 被拆行。

## 4. 图表适配与编号

- 图号优先取论文题注中的 `图N` / `Figure N`，保存在 `paper_profile.figures[].id`；
- `deck_plan.figure_refs` 与 `chart_manifest.charts[].id` 必须完全相等，否则 `figure_numbering` 检查失败；
- **图号与正文引用一致**：结果页的 claim 文本以 `[图N]` 前缀显式标注图号，首条 bullet 也带 `figure_citation`；`plan_deck.py` 在结果句不含图号时按图序轮转分配不同结果句，避免多张图页引用同一句；`consistency_check.py` 的 `figure_cited_in_text_<id>` 逐页验证图号确实出现在页内文本中；
- **图页证据去重**：`plan_deck.py` 维护 `used_evidence`（主张与要点的原文 key），后面图页优先选未讲过的句子；结果句讲完时该页只复用一条，而不是两页复读同一段——三张图页挂同一句「家庭经济条件差（OR=2.233…）」看起来像没换页；
- **图页与正文页同套版**：图表页此前走版式新建，结果是白底页与前后页割裂。现在按 `figure → content` 套版，正文框切 44% 作文字列、其余作图区，图等比缩放居中，图下补图注 `图N + 原题名 + （原文第 N 页）`（`caption_font_pt`，默认 12）。图注位置夹在「图区底部 ~ 页脚上边界」，模板正文框贴页底时也不会写出页面；
- **图注即证据**：`chart_manifest.charts[].caption` 与 `caption_locator.page` 都来自原论文题注，图注不另行改写，评审可据页码回原文核对；
- 源文件查找顺序：`--figures-dir` 按图号匹配 → PDF 按题注页码抽取内嵌位图 → PDF 按题注区域**栅格化矢量图**（需 PyMuPDF）→ 标注占位图；
- **不依赖 PyMuPDF**：位图抽取走 `pypdf`（声明依赖），环境里没有 PyMuPDF 也能拿到真实位图图表；`chart_manifest.pdf_image_scan` 记录扫描页数、跳过的水印张数与错误；
- **矢量图按题注区域栅格化**（可选增强，需 PyMuPDF）：流程图、线框图等无内嵌位图的图，按「题注上方、与题注同列、且边界不被与题注重叠的脚注块污染」的窗口取矢量路径与位图 bbox 的并集作为裁剪框，渲染为 PNG。防错配三道闸：① 题注按**行**定位（中文期刊常把「注：…」与题注排进同一块，按块会找不到）；② 窗口内必须有成形图形（无位图时矢量路径需 ≥3 条），只零星几条边线的区域不判为图；③ 裁切后做墨迹检测，近乎空白则丢弃。任一闸不通过就回退占位图并写明原因，宁可不出图也不错配；
- **水印/期刊 logo 过滤**：同一张图（名称+字节数+尺寸）出现在 ≥50% 页面时判定为页眉 logo，不参与图号匹配；
- **同页多图按坐标配对**：解析内容流 `cm`/`Do` 得到每张位图在页面上的坐标，结合 `extract_text` 的题注坐标，按"图在题注上方且横向重叠"配对。中文期刊常见同页"矢量流程图 + 位图森林图"，若按顺序硬套会张冠李戴；配不上时明确不配，产出占位图并写明原因（`该页有 2 张图但只抽到 1 张位图…`）；
- 矢量图无位图可抽时，占位图**在图上直接写明原因**（`第 N 页未找到可用位图（可能为矢量图或表格）`），并进入 `chart_manifest.warnings`，绝不伪造图形；
- 容器尺寸优先取 figure 版式的 picture/chart 占位符尺寸，否则按安全区比例推导；
- `fit_image_contain` 以 `contain` 模式等比缩放并居中留白，记录 `scale` 与 `letterbox_px`，`aspect_ratio_preserved=true`；
- `consistency_check.py` 计算适配 PNG 的 SHA-256，并在**该页实际挂着的图片**（`slide.shapes[].image`）中查找相同哈希，确认图真的出现在页上。不能只查 PPTX 包内 `ppt/media/`：`insert_picture` 在占位符继承异常时会先把 image part 写进包、再抛错，媒体哈希完全对得上，但页面上并没有图——这种"包里有、页上无"的假通过会掩盖图表页空白。检查同时验证不存在仍为 `p:sp` 形态的空图片占位符（被图片占据的占位符 XML 是 `p:pic`，不算空）。

## 5. 批量一致性检查项

`consistency_check.py` 对**每一页**执行 14 类检查（套版页与非套版页的第 4 项不同），任何一项失败都会进入 `deviation_report.md`：

1. `slide_count`
2. `slide_layout_relation`
3. `layout_matches_record`
4. 套版页：`template_visual_preserved`（模板图片/装饰形状已真实复制）+ `stencil_text_replaced`（不残留"请输入…"）；非套版页：`placeholder_inheritance`
5. `title_present`
6. `claim_present`
7. `cover_title_is_real` / `cover_no_title_duplicate`（仅封面页：题名不能是「封面」占位词，正文不得重复题名）
8. `chart_embedded_<id>`（按页内图片哈希判定，不是包内媒体哈希）
9. `no_empty_picture_placeholder`（不留"单击插入图片"的空框）
10. `figure_cited_in_text_<id>`（图号出现在页内正文）
11. `shapes_within_page`
12. `font_size_floor`（模板自带的装饰文案按原设计字号豁免）
13. `notes_present`
14. `page_number`

自检返回码 0 表示全通过，2 表示存在失败项但流程可继续（供 `run_pipeline.py` 区分「执行失败」与「检查未通过」）。

自检之外还有两项**只能靠人眼**的复核（`SKILL.md` 自查清单已列）：逐页看 `render/slide-*.png` 是否有半截句与孤立标点行；看 `deck_plan.quality.fragments_dropped` 是否说明了被丢弃的残片。前者是渲染器行为（断行、禁则），脚本测量不到；后者是抽取召回与可读性的取舍，必须显式记录而不是静默丢弃。

## 6. 导出渲染一致性

- 导出器探测顺序：LibreOffice（含 soffice/office-renderer/unoconv 等别名）→ PowerPoint COM → skipped；
- Linux 沙箱两者皆无时，`SKILL.md` 指引 Agent 用平台预装的 office-renderer / pdf-render-tool 补齐真实 PDF/PNG 并写回 `export_report.json`；不得用 Pillow 自行拼图冒充渲染一致性；
- PDF 页数获取顺序：PyMuPDF → pypdf → PDF 字节正则 `/Type /Page`；
- PNG 获取：LibreOffice 路径用 PyMuPDF 或 pdftoppm 从 PDF 渲染；PowerPoint COM 路径直接用 `Slide.Export`；
- PDF 页数必须等于 PPTX 页数，否则状态 `page_count_mismatch`；
- 字体替换：导出器未提供结构化报告时，明确写「导出器未提供字体替换报告；需人工比对 render/*.png 与 pptx 渲染」，不得声称已验证。

## 7. 不确定性与主观判断的呈现

涉及主观判断（如研究问题、限制、结论回扣）时：

- 在 `plan_deck.json` 的 `claim.uncertainty` 与 `plan.uncertainties` 中写明；
- 在 `evidence_map.json` 中保留接受范围说明：仅截断不改写，原文见 `quote`；
- 在 `deviation_report.md` 中列出，供人工复核。

涉及数值、结构或操作结果时：

- 保留 `version_log.json` 的输入/配置/脚本哈希与各步状态；
- 保留 `chart_manifest.json` 的缩放比与图片哈希；
- 保留 `self_check.json` 的逐页检查明细；
- 保留 `export_report.json` 的导出命令、页数与哈希。

## 8. 参考金标准的构成

本 Skill 不预置正式案例答案。金标准由平台固定案例与运行记录共同构成：

- 输入哈希（论文、模板、配置、脚本）；
- 页级金标准 = `deck_plan.json` 的 claim/bullets/figure_refs + `evidence_map.json` 的 locator；
- 结构金标准 = `inheritance_report.json` 的 layout/master/placeholder 关系；
- 渲染金标准 = `export_report.json` 的页数/哈希 + `render/*.png`。

因此任何人可用相同输入复跑并逐项 diff，而不是依赖文字自述。

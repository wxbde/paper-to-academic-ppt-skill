# 题集（case bank）与复用指引

沉淀可复用的"论文 + 模板 → PPT"场景题集，供他人按同样输入契约构造新案例。
这些都是**合成示例**，不是平台固定案例；平台案例由评测时下发。

## 题集分类

| 编号 | 场景 | 论文输入 | 模板类型 | 关注页型 / 检查点 |
|---|---|---|---|---|
| CB-01 | 有限样本表格识别 | TXT（含摘要/方法/结果/结论） | 骨架型 | 主线贡献锚点、单句主张、结论取小结 |
| CB-02 | 有真实图的论文 | PDF + 图目录 | 骨架型 | 图号↔正文引用、图等比缩放、图注 |
| CB-03 | 手工排版型校徽模板 | DOCX | 手工排版型 | stencil 套版、模板视觉保留、不退化白纸 |
| CB-04 | 长标题/溢出风险 | TXT（长题名+长要点） | 骨架型 | 字号阶梯、压缩优先于删减、文本不越界 |
| CB-05 | 扫描版 PDF | 扫描 PDF | 任意 | 识别 scanned_pdf_likely、标 completed_with_review |
| CB-06 | 跨块断句/统计符号 | PDF（栏边界断句、I²/χ²） | 任意 | 断句拼回、符号修复、残片丢弃记录 |

## 复用方式

1. 准备论文材料（pdf/docx/txt/md）与 PPTX 模板。
2. 运行 `python scripts/run_pipeline.py --paper P --template T --out-dir OUT`。
3. 检查 `OUT/self_check.json`（overall=pass，98 项）、`OUT/compare_report.json`（增益对照）、
   `OUT/stability_report.json`（另跑 stability_test.py）、`OUT/deviation_report.md`。
4. 评测环境用 `python scripts/harbor_run.py --case-json /input/case.json --out-dir /app/output`。

## 判分要点映射

见根目录 `SCORE_ALIGNMENT.md`（逐分：得分点→脚本→自检→产物证明）。

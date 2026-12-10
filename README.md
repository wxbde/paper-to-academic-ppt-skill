# 论文转学术 PPT Skill

一个可被 Agent 加载的技能：把固定科研论文/研究材料重组为**主线成立、页级主张清晰、图表引用可回溯、备注与页面文字分离**的可编辑学术演示文件。

## 核心能力

- 论文主线提取：研究问题 / 方法 / 结果 / 限制 / 小结，每条带页码与块号
- 一页一句主张：中文无空格标点正确切句，跨页不复读
- 主线页锚定论文贡献句（长句取"通过/采用…方法"分句），不写流程约定
- 结论页取论文自己的"小结/结论"，讨论中转述他人结果的句子降权
- 图表编号、正文引用、图片哈希、图注逐页对齐
- 四段式讲稿备注：承上启下 / 口头强调 / 讲述提示 / 证据定位，不复述页面文字
- 模板占位符真实继承、字号阶梯、导出 PDF/PNG 与逐页证据映射

## 使用

```bash
python -m pip install -r requirements.txt
python scripts/run_pipeline.py \
  --paper <论文.pdf/.docx/.txt> \
  --template <模板.pptx> \
  --out-dir <项目内运行目录> \
  --max-figures 3
```

评测环境入口：

```bash
python /skills/weekly-skill/scripts/harbor_run.py \
  --case-json /input/case.json --out-dir /app/output
```

## 交付物

`deck.pptx`、`deck.pdf`、`render/slide-*.png`、`evidence_map.json`、`inheritance_report.json`、`chart_manifest.json`、`self_check.json`、`deviation_report.md`、`version_log.json`、`result.json`（评测入口）。

## 自测

`examples/minimal_example/` 含最小示例与文本自测记录。最近一次复跑：最小样例 98/98 自检通过；真实中文期刊 PDF（9 页）128/128 通过，`verification.overall=pass`。

## 版本

2.0.0 — 详见 `docs/CHANGELOG.md`。提交包只含纯文本文件，不含预生成 PPT/PDF/PNG。

# 逐页偏差与复核记录

- 总体状态：**pass**
- PPTX：`D:\workbuddy\2026-12-09-15-27-39\local-test\c7b80f0d\run_demo-refresh\deck.pptx`
- 自检：98/98 项通过
- 导出：ok，导出器 powerpoint_com

## 逐页来源与偏差

| 页 | 类型 | 主张 | 来源定位 | 图号 | 不可追溯数值 |
|---|---|---|---|---|---|
| 1 | cover | 基于固定科研材料的证据可追溯汇报 | 无 | - | - |
| 2 | outline | 实验采用公开数据集，按 7:1:2 划分训练、验证与测试集。 | p1/b3、p1/b1、p1/b3 | - | - |
| 3 | question | 本文研究有限样本条件下表格结构识别的稳定性问题。 | p1/b1、p1/b2 | - | - |
| 4 | methods | 本文提出一种轻量对齐方法。 | p1/b3、p1/b3、p1/b3 | - | - |
| 5 | results | [图1] 在公开数据集上，本文方法的结构准确率达到 91.4%，比基线方法提升 8.3%。 | p1/b4、p1/b4、p1/b4 | 图1 | - |
| 6 | limitations | 本文方法的局限在于对跨页表格的处理仍不充分，且在极小样本条件下提升有限。 | p1/b6、p1/b6 | - | - |
| 7 | conclusion | 本文针对有限样本条件下的表格结构识别提出轻量对齐方法，在公开数据集上取得稳定提升，验证了位置 | p1/b7、p1/b4、p1/b4 | - | - |

## 自检失败项

- 无

## 生成阶段回退与替代

- p1 `stencil_unavailable`：模板中没有可识别的 cover 模具页，回退到版式新建
- p1 `body_placeholder_missing`：使用规则定位文本框替代正文占位符
- p2 `stencil_unavailable`：模板中没有可识别的 content 模具页，回退到版式新建
- p2 `footer_placeholder_missing`：按规则位置添加页脚文本框
- p2 `page_number_placeholder_missing`：按规则位置添加页码文本框
- p3 `stencil_unavailable`：模板中没有可识别的 content 模具页，回退到版式新建
- p3 `footer_placeholder_missing`：按规则位置添加页脚文本框
- p3 `page_number_placeholder_missing`：按规则位置添加页码文本框
- p4 `stencil_unavailable`：模板中没有可识别的 content 模具页，回退到版式新建
- p4 `footer_placeholder_missing`：按规则位置添加页脚文本框
- p4 `page_number_placeholder_missing`：按规则位置添加页码文本框
- p5 `stencil_unavailable`：模板中没有可识别的 content 模具页，回退到版式新建
- p5 `body_items_condensed`：正文超出容器，1 条要点压缩到首个分句（完整表述仍在该页备注里）
- p5 `body_items_dropped`：正文在最小字号 16.0pt 下仍超出容器，删减 2 条次要条目以保可读：• 消融实验显示，位置嵌入贡献了 / • 单元格级 F1 达到 0.8
- p5 `footer_placeholder_missing`：按规则位置添加页脚文本框
- p5 `page_number_placeholder_missing`：按规则位置添加页码文本框
- p6 `stencil_unavailable`：模板中没有可识别的 content 模具页，回退到版式新建
- p6 `footer_placeholder_missing`：按规则位置添加页脚文本框
- p6 `page_number_placeholder_missing`：按规则位置添加页码文本框
- p7 `stencil_unavailable`：模板中没有可识别的 content 模具页，回退到版式新建
- p7 `footer_placeholder_missing`：按规则位置添加页脚文本框
- p7 `page_number_placeholder_missing`：按规则位置添加页码文本框

## 抽取与汇报不确定性

- 页级主张仅做截断，未改写事实；所有原文见 sources.quote。

## 导出告警

- 无

## 复跑提示

1. 按 README 的安装步骤准备 python-pptx / Pillow 与导出器。
2. 使用 `run_pipeline.py` 以相同输入与配置重跑，比对 version_log.json 中的输入哈希。
3. 打开 deck.pptx 检查母版/版式继承；打开 render/*.png 与 PDF 逐页比对。

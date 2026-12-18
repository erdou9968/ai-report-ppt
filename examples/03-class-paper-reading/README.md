# 03｜课上文献汇报（16 页 · 5 分钟讲 + 5 分钟讨论）

本案例演示一篇英文期刊论文的“选文 → 精读 → v2 诊断推倒重来 → 外部 AI 评审 → 脚本逐页生成”完整链路（共迭代 6 版），重点解决文献汇报最常见的跑偏问题：**主角不是论文、为显丰富塞入过多无关背景**。

## 文件清单

| 阶段 | 文件 | 看什么 |
|---|---|---|
| 一、选文精读 | [`paper-selection.md`](paper-selection.md) / [`reading-prompt.md`](reading-prompt.md) | 文献筛选硬门槛，以及如何用联网 AI 一步一停地核对论文数字 |
| 一、推倒诊断 | [`v2-diagnosis.md`](v2-diagnosis.md) | 为什么第二版“不像文献汇报”以及按原文结构重构的 v3 方案 |
| 二、逐页文稿 | [`slide-script-v3.md`](slide-script-v3.md) | 中间版本的逐页文稿（最终上屏文字以 `scripts/build_deck.py` 为准） |
| 三、脚本生成 | [`scripts/build_deck.py`](scripts/build_deck.py) | 全篇逐页生成脚本，版式变化丰富（共享调用 `skills/ai-report-ppt/scripts/pptlib.py`） |
| 四、外部评审 | [`external-review-prompt.md`](external-review-prompt.md) | 把预览 PDF 与论文原文发给另一个 AI 做独立评审的提示词模板 |

## 成品总览

![课上文献汇报成品总览](images/overview.jpg)

> **说明**：本仓库不分发 `.pptx`、母版及论文原图；复用脚本时请替换为自己的母版与素材目录。

# 02｜课程总结汇报（19 页 · 8 分钟重度打磨全流程）

本案例展示一次完整的课程学习总结汇报打磨全过程（架构 9 版、逐页文稿 4 版、PPT 3 版），适合用来参考：**如何从骨架定稿、分段联网核查、样式表量化到脚本逐页生成与视觉迭代**。

## 文件清单

| 阶段 | 文件 | 看什么 |
|---|---|---|
| 一、定架构 | [`outline.md`](outline.md) | 架构文件怎么写：主线、各页作用、课内与补充材料分工 |
| 二、写文稿 | [`slide-script-final.md`](slide-script-final.md) | 逐页文字稿终审版：上屏原文、配图要求、来源口径与口播备注 |
| 二、查依据 | [`search-prompts.md`](search-prompts.md) | 按主题分段的联网检索提示词与缺图补查清单 |
| 三、定样式 | [`style-spec.md`](style-spec.md) | 从既有参考 PPT 统计出来的色值、字号与组件样式表 |
| 三、跑脚本 | [`scripts/build_master.py`](scripts/build_master.py) / [`scripts/build_deck.py`](scripts/build_deck.py) | 母版换色脚本与全篇逐页生成脚本（共享调用仓库 `skills/ai-report-ppt/scripts/pptlib.py`） |

## 第一版 vs 最终版对比

第一版的典型毛病：待放图的占位框、框内大片空白、结尾体会页堆砌四个色块卡片；终稿改用真实照片与紧凑信息层级。

![第一版与最终版对比](images/before-after.jpg)

## 成品总览

![课程总结汇报成品总览](images/overview.jpg)

> **说明**：本仓库不分发 `.pptx` 原件与学校模板文件；运行脚本前请自行准备母版与配图素材。

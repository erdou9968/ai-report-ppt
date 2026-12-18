<div align="center">

**中文** | [English](README.en.md)

# ai-report-ppt

**先立观点串故事，再由脚本生成原生可编辑 `.pptx` 并跨平台视觉自检——彻底告别 AI 模板味。**

面向大学生、研究生、高校教师与职场人的汇报 PPT 全流程 Agent Skill（学术组会 · 课程总结 · 论文精读 · 项目答辩 · 专题调研）

[![Agent Skills Standard](https://img.shields.io/badge/Agent_Skills-Standard-1f6feb?style=flat-square)](skills/ai-report-ppt/SKILL.md)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-3776ab?style=flat-square&logo=python&logoColor=white)](requirements.txt)
[![Cross-Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-2ea44f?style=flat-square)](skills/ai-report-ppt/scripts/README.md)
[![License: MIT](https://img.shields.io/badge/License-MIT-f59e0b?style=flat-square)](LICENSE)

</div>

---

同一批论文与材料，左边是 AI 直接生成的常见版本，右边是经由 `ai-report-ppt` 工作流重构并渲染自检后的终稿：

### 内容页前后对比：从堆砌卡片到高清原图 + 克制三色

![内容页前后对比](docs/images/hero-before-after-content.png)

### 封面与架构对比：告别模板装饰，标题连读成故事

![封面与架构前后对比](docs/images/hero-before-after-cover.png)

### 旗舰案例 10 页全览（大组会文献汇报）

![大组会文献汇报 10 页全览](docs/images/flagship-overview.png)

---

## 30 秒极速上手

提供 3 种使用方式，按你的工具习惯任选其一：

### 方式 1：一行命令安装（推荐）

支持 **Claude Code / Codex / Antigravity / Cursor / WorkBuddy** 等兼容 Agent Skills 标准的 AI 助手：

```bash
npx skills add erdou9968/ai-report-ppt
```

### 方式 2：直接丢仓库链接给你的 AI

如果你习惯在对话里直接调用，把下面 3 行复制给你的 AI 即可开工：

```text
请先阅读 https://github.com/erdou9968/ai-report-ppt 里的 skills/ai-report-ppt/SKILL.md，按这套工作流帮我做一份汇报 PPT。
场景：大组会文献汇报，10 分钟，听众为同课题组师生；材料与参照成品见本地目录：<你的目录路径>。
先写场景卡并给我 2–3 套大纲方案，缺的信息一次只问我一个问题。
```

> **关键提醒**：给 AI 喂样式参考时，**请顺手喂一份你自己认可的真实成品 PPT，不要只喂“空心模板”**。网上下载的模板外壳可以用于配色和页眉，但内容字号、留白节奏和排版密度，只有真实成品才靠得住；如果手头暂时没有，直接复用本仓库 `examples/` 的基准即可。

### 方式 3：手动安装 + 安装跨平台 Python 依赖

1. 将本仓库中的 `skills/ai-report-ppt/` 目录复制到你的本地 AI 工具 `skills/` 目录（保持文件夹名为 `ai-report-ppt`）。
2. 在仓库根目录安装 Python 依赖：

```bash
pip install -r requirements.txt
```

> **跨平台渲染与导 PDF 说明**：工具箱内置 **Windows PowerPoint COM → Windows WPS COM → macOS / Linux / 无 Office 环境的 LibreOffice (`soffice --headless`) + PyMuPDF** 三级自动降级，无需手动改脚本即可在三端完成逐页渲染与视觉自检。详见 [跨平台脚本工具箱](skills/ai-report-ppt/scripts/README.md)。

---

## 核心差异：我们到底是怎么系统化“去 AI 味”的？

大多数人以为“去 AI 味”只是换个配色或删几个词，但实战证明：**AI 味是从上下文、叙事逻辑、文字表达、版面视觉四个环节一路渗出来的**。`ai-report-ppt` 把去 AI 味拆成四道硬关卡，写进了每一阶段的规则与脚本巡检里：

| 去味维度 | 典型 AI 味病灶（一眼假） | `ai-report-ppt` 的硬解法 | 对应细则 |
|---|---|---|---|
| **1. 上下文去味（源头隔离）** | 把前期文献调研、聊天总结里油腻浮夸的原文直接喂进做 PPT 对话，AI 顺着油腻调调继续写 | **主动信息隔离**：只把提炼干净的核心观点、原始数据和高清原图送进制作线程；开场一句大白话定调（“直接讲内容，不要搞成娱乐节目”） | [01-content-and-storyline.md](skills/ai-report-ppt/references/01-content-and-storyline.md) |
| **2. 叙事与选材去味** | 机械硬拆“简介—方法—结果”八股、满屏零散精度数字、把随口想法放大成满屏口号标语 | **先立观点再选材 + 标题连读成故事**：顺着原故事线先抛最抓人的发现/原图，每页只留 **2–3 个关键数字**；日常组会把观点藏在选材和顺序里，不硬挂大标语 | [01-content-and-storyline.md](skills/ai-report-ppt/references/01-content-and-storyline.md) |
| **3. 文字与句式去味** | 满屏“不仅……而且……/值得关注的是/综上所述/赋能/抓手”；堆砌空形容词和防御性假让步 | **五类 AI 味清理 + 防御性写作终审**：强制短句、动词驱动、事实说话，把“显著提升”改成具体数值，把空洞过渡句和自我防卫句直接砍掉 | [02-writing-and-anti-ai.md](skills/ai-report-ppt/references/02-writing-and-anti-ai.md) |
| **4. 版面与视觉去味** | 顶边装饰彩条、右上角小标签、大号 `01/02` 网页风列表、四字蓝字冒号小标题、每页底部机械挂灰色“来源：…” | **版面去味硬红线 + 脚本巡检**：零装饰彩条/角标/网页列表；克制三色 + 极简白底居中封面 + 学术三线表 + 55%–75% 高清原图优先；**页底来源按实质必要性决定**，并用 `check_deck.py` 自动扫描溢出与 AI 套话 | [03-layout-and-style.md](skills/ai-report-ppt/references/03-layout-and-style.md) |

---

## 4 阶段工作流（含 3 处人工拍板节点）

分工边界很明确：**讲什么、什么重要、删什么，由你拍板；查证、搭线、写稿、脚本排版与视觉自检，由 AI 执行。**

```mermaid
flowchart LR
    S1["Stage 1: 想清楚 · 场景卡与大纲"] --> G1{"★ 拍板 1: 确认大纲与标题连读"}
    G1 --> S2["Stage 2: 写内容 · 查证与去 AI 味 MD"]
    S2 --> G2{"★ 拍板 2: 冻结逐页文稿"}
    G2 --> S3["Stage 3: 做页面 · 脚本生成与渲染自检"]
    S3 --> G3{"★ 拍板 3: 审第一版总览图"}
    G3 --> S4["Stage 4: 交付沉淀 · 备注压缩与 PDF"]
```

| 阶段 | 核心动作 | 必读规范 | 人工拍板点 |
|---|---|---|---|
| **Stage 1：想清楚** | 补齐场景卡 → 信息隔离读材料 → 给 2–3 套大纲并做“标题连读”自查 | [01-content-and-storyline.md](skills/ai-report-ppt/references/01-content-and-storyline.md) | **★ 拍板 1**：定核心主线、页数与观点呈现方式 |
| **Stage 2：写内容** | 缺数据列检索问题（不编造）→ 产逐页 Markdown → 去 AI 味与防御性终审 | [02-writing-and-anti-ai.md](skills/ai-report-ppt/references/02-writing-and-anti-ai.md) | **★ 拍板 2**：冻结逐页上屏文字 |
| **Stage 3：做页面** | 提取参照样式 → 脚本生成原生 `.pptx` → 跨平台渲染 PNG + 拼总览图 + 自动巡检 | [03-layout-and-style.md](skills/ai-report-ppt/references/03-layout-and-style.md) | **★ 拍板 3**：看总览图与渲染图定点修订 |
| **Stage 4：交付与沉淀** | 补写演讲备注 → 改动审查 → 无损观感压缩图片 + 导出 PDF → 沉淀个人偏好 | [04-delivery-and-review.md](skills/ai-report-ppt/references/04-delivery-and-review.md) | 终稿核验交付 |

---

## 精选案例画廊

挑选 4 张不同场景、统一宽幅比例的代表性成品展示（完整 6 个脱敏案例的过程文稿、对比图与参考脚本见下方索引表或 [examples/README.md](examples/README.md)）：

### 1. 大组会文献汇报 · 高清论文原图内容页（⭐ 01 号旗舰案例）
[![01 大组会文献汇报 高清论文原图页](examples/01-literature-group-meeting/images/04-final-paper-figure-slide.png)](examples/01-literature-group-meeting/)
> 信息隔离 + 先立观点 + 原图占视觉主体 + 克制三色 + 页底来源按需标注 → [查看 01 号完整案例与脚本](examples/01-literature-group-meeting/)

### 2. 课上文献汇报 · 16 页完整成品总览（03 号案例）
[![03 课上文献汇报 16 页成品总览](examples/03-class-paper-reading/images/overview.jpg)](examples/03-class-paper-reading/)
> 选文硬门槛 + 一步一停精读 + v2 问题诊断推倒重来 + 外部 AI 评审 → [查看 03 号完整案例与脚本](examples/03-class-paper-reading/)

### 3. 极速文献汇报 · 数据图表精选单页（05 号案例）
[![05 极速文献汇报 数据图表精选页](examples/05-minimal-prompt-paper/images/highlight-chart.jpg)](examples/05-minimal-prompt-paper/)
> 极简提示词 9 分钟成稿的数据图表页效果展示 → [查看 05 号完整案例](examples/05-minimal-prompt-paper/)

### 4. 老模板复刻去 AI 味 · 技术路线精选单页（06 号案例）
[![06 老模板复刻去 AI 味 技术路线页](examples/06-legacy-template-redesign/images/highlight-roadmap.jpg)](examples/06-legacy-template-redesign/)
> 严格复刻学术老模板视觉语言、零花哨装饰的科研技术路线骨架 → [查看 06 号完整案例](examples/06-legacy-template-redesign/)

#### 全部 6 个脱敏案例快速索引

| 编号 | 案例目录 | 场景 / 规模 | 核心看点 |
|---|---|---|---|
| **01** ⭐ | [`examples/01-literature-group-meeting/`](examples/01-literature-group-meeting/) | 大组会文献汇报 · 10 页（旗舰） | 信息隔离、标题串故事、原图优先、去 AI 味前后对比与完整脚本 |
| 02 | [`examples/02-course-summary/`](examples/02-course-summary/) | 课程总结汇报 · 19 页（8 分钟） | 架构定稿、分段联网检索、量化样式表与母版换色全流程 |
| 03 | [`examples/03-class-paper-reading/`](examples/03-class-paper-reading/) | 课上文献汇报 · 16 页（5+5 分钟） | 选文门槛、精读提示词、v2 推倒重来与外部 AI 独立评审 |
| 04 | [`examples/04-team-research-report/`](examples/04-team-research-report/) | 团队专题调研 · 5 页（5 分钟） | 多轮联网调研提示词，筛选漏斗/覆盖矩阵/时间线复杂版式 |
| 05 | [`examples/05-minimal-prompt-paper/`](examples/05-minimal-prompt-paper/) | 极速文献汇报 · 11 页（9 分钟） | 2 句大白话提示词真实下限与未去 AI 味反面对照 |
| 06 | [`examples/06-legacy-template-redesign/`](examples/06-legacy-template-redesign/) | 老模板复刻去 AI 味 · 5 页骨架 | 严格复刻既有学术模板的高频科研页型 |

---

## 项目结构总览

```text
ai-report-ppt/
├── README.md                              # 中文主站说明
├── README.en.md                           # English README
├── requirements.txt                       # 跨平台 Python 依赖
├── CHANGELOG.md                           # 版本更新日志
├── LICENSE                                # MIT 开源协议
├── docs/images/                           # 首页前后对比图与总览图
├── skills/ai-report-ppt/                  # Agent Skills 标准目录（可直接安装）
│   ├── SKILL.md                           # Skill 主入口与四阶段状态机
│   ├── references/                        # 按需读取的 4 份核心方法论规范
│   │   ├── 01-content-and-storyline.md    # 场景卡、信息隔离、先立观点、标题连读、反八股
│   │   ├── 02-writing-and-anti-ai.md      # 去 AI 味写作规范与防御性写作终审
│   │   ├── 03-layout-and-style.md         # 样式提取、版式红线、视觉自检与个人偏好
│   │   └── 04-delivery-and-review.md      # 演讲备注、外部评审、改动审查与交付复盘
│   └── scripts/                           # 跨平台自动化工具箱（9 个脚本 + 文档）
│       ├── README.md                      # 完整工具箱说明与三端兼容矩阵
│       ├── _converter.py                  # PowerPoint / WPS / LibreOffice 三级降级转换核心
│       ├── extract_style.py               # 从参照 PPT 提取字体、字号、配色与密度
│       ├── pptlib.py                      # python-pptx 公共绘图与排版函数库
│       ├── build_from_md.py               # 按 Markdown YAML 块保留模板外壳生成 .pptx
│       ├── render_slides.py               # 跨平台逐页渲染为 PNG
│       ├── export_pdf.py                  # 跨平台导出 PDF 备份
│       ├── make_sheet.py                  # 拼接全篇总览图
│       ├── check_deck.py                  # 自动巡检溢出、留白、小字、AI 套话与占位框
│       └── compress_pptx.py               # 无损观感压缩内嵌大图
└── examples/                              # 6 个真实脱敏实战案例（01–06）
    └── README.md                          # 案例画廊与快速导航
```

👉 **脚本参数、YAML 语法与三端安装详情**：查看 [跨平台脚本工具箱文档 (`skills/ai-report-ppt/scripts/README.md`)](skills/ai-report-ppt/scripts/README.md)。

---

## 更新日志与开源协议

- 版本演进见 [CHANGELOG.md](CHANGELOG.md)。
- 本仓库的脚本与工具采用 [MIT License](LICENSE) 开源；文档方法论转载时请注明出处，案例展示图中的第三方学术图表版权归原作者所有。

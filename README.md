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

## 为什么这套工作流做出来的 PPT 像人做的？

市面上大多数 AI 做 PPT 工具，要么输出无法修改的整页贴图，要么套着等大三栏卡片、巨型数字色块和“赋能/助力/全方位”的模板腔。`ai-report-ppt` 把人的汇报逻辑与脚本工程拆清，核心做对了 7 件事：

1. **主动信息隔离**：严禁把前期文献检索、闲聊调研里 AI 味极重的脏原文直接塞进做 PPT 的上下文；只提炼核心观点、原始数据与高清原图进入制作线程。
2. **先立观点，再选材**：动笔前先回答“我要说什么”和“听众想听什么”，PPT 是服务表达的素材提醒，不是把文档逐段搬上屏的复读机。
3. **只看标题连读成故事**：大纲自查铁律——只把每页标题顺着读一遍，必须能串成清晰逻辑线；只剩“方法 / 结果 / 讨论”类标签的一律推倒重写。
4. **反“简介—方法—结果”硬拆八股**：顺着材料原有故事线推进，优先抛出最抓人的现象、发现或高清原图，再顺带补必要方法，每页只留 **2–3 个绕不开的关键数字**。
5. **分场景处理观点外显 / 隐含**：专题综述与答辩可在页顶或要点句直接亮立场；日常组会与常规进度汇报则把观点藏在**选材取舍、顺序编排与主图放大**里，避免满屏口号标语。
6. **页底来源按需标注**：开头已交代所讲文献或尾页已有参考文献表时，正文页默认不加满屏“来源：…”小灰字；仅当单页混用多源数据/政策且必须当页区分出处时才标注。
7. **原生可编辑 `.pptx` + 跨平台渲染自检**：先定 Markdown 文稿，再用 Python 脚本按参照样式生成原生可编辑幻灯片，自动逐页渲染成 PNG、拼总览图并跑脚本巡检，修掉溢出、留白失衡与 AI 味后再交给人看。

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

## 案例画廊（6 个真实脱敏案例）

所有案例均已完成隐私脱敏，不含 `.pptx`/`.pdf` 版权原件；点击任意预览图或标题即可进入对应案例，查看完整过程文稿、前后对比图与参考脚本。完整导览见 [examples/README.md](examples/README.md)。

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="examples/01-literature-group-meeting/">
        <img src="examples/01-literature-group-meeting/images/07-final-overview-full.png" alt="01 大组会文献汇报 10 页终稿总览" width="100%">
      </a>
      <br>
      <strong>⭐ 01 · <a href="examples/01-literature-group-meeting/">大组会文献汇报（10 页 · 旗舰案例）</a></strong><br>
      <sub>信息隔离 + 先立观点 + 标题串故事 + 原图优先 + 页底来源按需标注；含前后对比、反面教材与完整脚本</sub>
    </td>
    <td width="50%" valign="top">
      <a href="examples/02-course-summary/">
        <img src="examples/02-course-summary/images/overview.jpg" alt="02 课程总结汇报 19 页成品总览" width="100%">
      </a>
      <br>
      <strong>02 · <a href="examples/02-course-summary/">课程总结汇报（19 页 · 8 分钟）</a></strong><br>
      <sub>从架构定稿、分段联网检索、量化样式表到母版换色与脚本生成的重度打磨全流程</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="examples/03-class-paper-reading/">
        <img src="examples/03-class-paper-reading/images/overview.jpg" alt="03 课上文献汇报 16 页成品总览" width="100%">
      </a>
      <br>
      <strong>03 · <a href="examples/03-class-paper-reading/">课上文献汇报（16 页 · 5+5 分钟）</a></strong><br>
      <sub>选文硬门槛、一步一停精读提示词、v2 问题诊断推倒重来与外部 AI 独立评审</sub>
    </td>
    <td width="50%" valign="top">
      <a href="examples/04-team-research-report/">
        <img src="examples/04-team-research-report/images/layout-02-coverage.png" alt="04 团队专题调研 研究覆盖矩阵版式" width="100%">
      </a>
      <br>
      <strong>04 · <a href="examples/04-team-research-report/">团队专题调研（5 页 · 5 分钟）</a></strong><br>
      <sub>多轮联网调研提示词，以及筛选漏斗、研究覆盖矩阵与时间线类复杂版式落地</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="examples/05-minimal-prompt-paper/">
        <img src="examples/05-minimal-prompt-paper/images/overview.jpg" alt="05 极速文献汇报 11 页成品总览" width="100%">
      </a>
      <br>
      <strong>05 · <a href="examples/05-minimal-prompt-paper/">极速文献汇报（11 页 · 9 分钟成稿）</a></strong><br>
      <sub>只用 2 句大白话提示词的真实下限，以及“未做去 AI 味”时的典型反面照镜子</sub>
    </td>
    <td width="50%" valign="top">
      <a href="examples/06-legacy-template-redesign/">
        <img src="examples/06-legacy-template-redesign/images/overview.jpg" alt="06 老模板复刻去 AI 味 5 页版式总览" width="100%">
      </a>
      <br>
      <strong>06 · <a href="examples/06-legacy-template-redesign/">老模板复刻去 AI 味（5 页版式参考）</a></strong><br>
      <sub>严格复刻既有学术老模板视觉语言、零花哨装饰的 5 种高频科研页型骨架</sub>
    </td>
  </tr>
</table>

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

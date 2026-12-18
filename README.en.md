<div align="center">

[中文](README.md) | **English**

# ai-report-ppt

**Shape the argument first, build native editable `.pptx` slides by script, and visually inspect every slide cross-platform — zero AI template smell.**

An end-to-end Agent Skill for students, researchers, faculty, and professionals building academic, lab-meeting, course, defense, and research report presentations.

[![Agent Skills Standard](https://img.shields.io/badge/Agent_Skills-Standard-1f6feb?style=flat-square)](skills/ai-report-ppt/SKILL.md)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-3776ab?style=flat-square&logo=python&logoColor=white)](requirements.txt)
[![Cross-Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-2ea44f?style=flat-square)](skills/ai-report-ppt/scripts/README.md)
[![License: MIT](https://img.shields.io/badge/License-MIT-f59e0b?style=flat-square)](LICENSE)

</div>

---

Same papers, same source material. Left: what a typical AI produces out of the box. Right: the final deck produced through the `ai-report-ppt` workflow and visual self-check:

### Content Slide Before vs. After: From Cluttered Cards to High-Res Figures & Restrained Colors

![Content slide before and after](docs/images/hero-before-after-content.png)

### Cover & Structure Before vs. After: Ditching Template Clutter for a Storyline That Reads Cleanly

![Cover and structure before and after](docs/images/hero-before-after-cover.png)

### Flagship Showcase: 10-Slide Lab Group Meeting Deck Overview

![Flagship 10-slide overview](docs/images/flagship-overview.png)

---

## 30-Second Quick Start

Pick whichever setup fits your workflow:

### Option 1: One-Line Install (Recommended)

Works with **Claude Code, Codex, Antigravity, Cursor, WorkBuddy**, and any agent supporting the Agent Skills standard:

```bash
npx skills add erdou9968/ai-report-ppt
```

### Option 2: Paste the Repo URL Directly to Your AI

Copy these 3 lines into your AI assistant to start immediately:

```text
Please read skills/ai-report-ppt/SKILL.md from https://github.com/erdou9968/ai-report-ppt and follow that workflow to build my presentation.
Context: 10-minute lab group meeting paper report for graduate peers and faculty; source materials and my reference deck are in <your-local-folder>.
Start by drafting the scenario card and 2–3 outline options, and ask me only one question at a time if anything is missing.
```

> **Pro Tip**: Always give your AI **one real finished PPT you genuinely like** as a style reference — don't rely solely on a blank "hollow template". Downloaded templates are fine for outer shells (colors, headers, cover), but typography, margins, and density should come from a real deck. If you don't have one handy, start with the cases in `examples/`.

### Option 3: Manual Install + Cross-Platform Python Dependencies

1. Copy `skills/ai-report-ppt/` into your agent's local `skills/` directory (keep the folder name `ai-report-ppt`).
2. Install Python dependencies from the repo root:

```bash
pip install -r requirements.txt
```

> **Cross-Platform Rendering & PDF Export**: The toolbox automatically cascades across **Windows PowerPoint COM → Windows WPS COM → LibreOffice (`soffice --headless`) + PyMuPDF on macOS / Linux / Office-free Windows**. No manual script edits needed. See the [Cross-Platform Script Toolbox](skills/ai-report-ppt/scripts/README.md).

---

## Core Difference: How We Systematically Eliminate "AI Slop"

Most people assume "de-AI-ing" slides just means tweaking colors or deleting a few buzzwords. In practice, **AI slop leaks through four consecutive layers: context, storyline, prose, and visual layout**. `ai-report-ppt` builds four hard gates directly into the skill rules and automated QA scripts:

| De-AI Layer | Typical "Instant-AI" Symptoms | How `ai-report-ppt` Fixes It | Reference Guide |
|---|---|---|---|
| **1. Context Isolation** | Feeding bloated, hype-heavy research chat logs straight into the slide session so the AI keeps mimicking that tone | **Active context isolation**: pass only distilled claims, raw data, and original figures; set a plain-spoken tone upfront ("just present the substance, not a show") | [01-content-and-storyline.md](skills/ai-report-ppt/references/01-content-and-storyline.md) |
| **2. Storyline & Selection** | Mechanically slicing papers into "Intro–Method–Results", cramming scattered decimals, turning casual remarks into giant slogans | **Claim-first selection + title-only storyline check**: lead with the sharpest finding/figure, cap at **2–3 essential numbers per slide**, and in routine lab updates hide your point in selection & ordering rather than banners | [01-content-and-storyline.md](skills/ai-report-ppt/references/01-content-and-storyline.md) |
| **3. Prose & Phrasing** | Cliché transitions ("not only... but also", "notably", "in summary"), hollow buzzwords, and defensive hedging sentences | **5-category de-AI editing + defensive-writing audit**: short action-driven phrases, concrete numbers instead of vague adjectives ("significant"), zero filler transitions | [02-writing-and-anti-ai.md](skills/ai-report-ppt/references/02-writing-and-anti-ai.md) |
| **4. Visual Layout & QA** | Top color bars, corner badges, giant `01/02` web cards, 4-char blue colon subheadings, mechanical gray `Source:` footers on every slide | **Hard visual red lines + automated script audit**: zero decorative bars/badges/web lists; restrained 3-color palette, minimal centered cover, academic three-line tables, 55%–75% original figures, **on-demand footer citations**, plus `check_deck.py` scanning | [03-layout-and-style.md](skills/ai-report-ppt/references/03-layout-and-style.md) |

---

## 4-Stage Workflow (With 3 Human Checkpoints)

Clear division of labor: **you decide what matters, what to keep, and what to cut; the AI handles fact-checking, structuring, drafting, scripted layout, and visual QA.**

```mermaid
flowchart LR
    S1["Stage 1: Clarify · Card & Outline"] --> G1{"★ Gate 1: Approve Outline & Titles"}
    G1 --> S2["Stage 2: Draft · Verify & De-AI MD"]
    S2 --> G2{"★ Gate 2: Freeze Slide Script"}
    G2 --> S3["Stage 3: Build · Script .pptx & Render QA"]
    S3 --> G3{"★ Gate 3: Review First Overview"}
    G3 --> S4["Stage 4: Deliver · Notes, Compress & PDF"]
```

| Stage | Key Actions | Reference Guide | Human Checkpoint |
|---|---|---|---|
| **Stage 1: Clarify** | Build scenario card → isolate clean inputs → propose 2–3 outlines & pass title-only read test | [01-content-and-storyline.md](skills/ai-report-ppt/references/01-content-and-storyline.md) | **★ Gate 1**: Confirm storyline, slide count & claim style |
| **Stage 2: Draft** | Flag missing data (no fabrication) → write slide-by-slide Markdown → de-AI & defensive-writing audit | [02-writing-and-anti-ai.md](skills/ai-report-ppt/references/02-writing-and-anti-ai.md) | **★ Gate 2**: Freeze on-screen copy |
| **Stage 3: Build** | Extract reference styles → script native `.pptx` → render PNGs + contact sheet + automated QA | [03-layout-and-style.md](skills/ai-report-ppt/references/03-layout-and-style.md) | **★ Gate 3**: Inspect overview & request targeted tweaks |
| **Stage 4: Deliver** | Write speaker notes → diff audit → compress embedded images + export PDF → log personal preferences | [04-delivery-and-review.md](skills/ai-report-ppt/references/04-delivery-and-review.md) | Final delivery sign-off |

---

## Selected Showcase Gallery

Four representative widescreen outputs with consistent visual proportions across distinct talk types (see the compact table below or [examples/README.md](examples/README.md) for all 6 anonymized cases, process notes, and build scripts):

### 1. Lab Group Meeting Paper Talk · Figure-First Content Slide (⭐ Flagship Case 01)
[![01 Lab Group Meeting figure-first slide](examples/01-literature-group-meeting/images/04-final-paper-figure-slide.png)](examples/01-literature-group-meeting/)
> Context isolation + claim-first storyline + figure-dominant layout + restrained 3-color palette + on-demand citations → [Inspect Case 01 & build script](examples/01-literature-group-meeting/)

### 2. Seminar Paper Reading · 16-Slide Complete Overview (Case 03)
[![03 Seminar Paper Reading 16-slide overview](examples/03-class-paper-reading/images/overview.jpg)](examples/03-class-paper-reading/)
> Paper-selection gates + step-by-step reading prompts + v2 diagnosis & rebuild + independent external AI review → [Inspect Case 03 & build script](examples/03-class-paper-reading/)

### 3. Rapid Paper Talk · Data Chart Highlight Slide (Case 05)
[![05 Rapid Paper Talk data chart highlight](examples/05-minimal-prompt-paper/images/highlight-chart.jpg)](examples/05-minimal-prompt-paper/)
> Clean data-chart slide built in a 9-minute turnaround with minimal prompts → [Inspect Case 05](examples/05-minimal-prompt-paper/)

### 4. Legacy Template Redesign · Technical Roadmap Highlight Slide (Case 06)
[![06 Legacy Template Redesign roadmap highlight](examples/06-legacy-template-redesign/images/highlight-roadmap.jpg)](examples/06-legacy-template-redesign/)
> Strictly matching an older academic template's restrained visual language with zero decorative clutter → [Inspect Case 06](examples/06-legacy-template-redesign/)

#### Quick Index of All 6 Anonymized Cases

| # | Directory | Scenario & Scale | Highlights |
|---|---|---|---|
| **01** ⭐ | [`examples/01-literature-group-meeting/`](examples/01-literature-group-meeting/) | Lab Group Meeting · 10 slides (Flagship) | Context isolation, title-only storyline, figure-first layout, before/after & full script |
| 02 | [`examples/02-course-summary/`](examples/02-course-summary/) | Graduate Course Summary · 19 slides (8 min) | Outline, staged web research, quantified style sheet & master recoloring |
| 03 | [`examples/03-class-paper-reading/`](examples/03-class-paper-reading/) | Seminar Paper Reading · 16 slides (5+5 min) | Selection gates, reading prompts, v2 rebuild & external AI review |
| 04 | [`examples/04-team-research-report/`](examples/04-team-research-report/) | Team Topic Survey · 5 slides (5 min) | Multi-round research prompts + funnel/matrix/timeline layouts |
| 05 | [`examples/05-minimal-prompt-paper/`](examples/05-minimal-prompt-paper/) | Rapid Paper Talk · 11 slides (9 min) | 2-sentence baseline & un-de-AI'd anti-pattern comparison |
| 06 | [`examples/06-legacy-template-redesign/`](examples/06-legacy-template-redesign/) | Legacy Template Redesign · 5 archetypes | Restrained academic template redesign across 5 common slide types |

---

## Project Structure

```text
ai-report-ppt/
├── README.md                              # Chinese README
├── README.en.md                           # English README
├── requirements.txt                       # Cross-platform Python dependencies
├── CHANGELOG.md                           # Release history
├── LICENSE                                # MIT License
├── docs/images/                           # Hero before/after & overview visuals
├── skills/ai-report-ppt/                  # Agent Skills standard package
│   ├── SKILL.md                           # Main skill entry & 4-stage state machine
│   ├── references/                        # 4 on-demand methodology guides
│   │   ├── 01-content-and-storyline.md    # Scenario card, isolation, claims & storyline
│   │   ├── 02-writing-and-anti-ai.md      # De-AI writing & defensive-writing audit
│   │   ├── 03-layout-and-style.md         # Style extraction, layout red lines & visual QA
│   │   └── 04-delivery-and-review.md      # Speaker notes, review, diff audit & delivery
│   └── scripts/                           # Cross-platform Python toolbox (9 scripts + docs)
│       ├── README.md                      # Full CLI reference & 3-tier backend matrix
│       ├── _converter.py                  # PowerPoint / WPS / LibreOffice auto-fallback core
│       ├── extract_style.py               # Extract fonts, sizes, colors & density from reference PPTX
│       ├── pptlib.py                      # Shared python-pptx layout & styling helpers
│       ├── build_from_md.py               # Generate editable .pptx from Markdown YAML + template shell
│       ├── render_slides.py               # Cross-platform slide-to-PNG renderer
│       ├── export_pdf.py                  # Cross-platform PPTX-to-PDF exporter
│       ├── make_sheet.py                  # Contact-sheet overview generator
│       ├── check_deck.py                  # Automated QA (overflow, margins, tiny text, AI clichés)
│       └── compress_pptx.py               # Visually lossless embedded-image compressor
└── examples/                              # 6 real anonymized case studies (01–06)
    └── README.md                          # Gallery index & quick navigation
```

👉 **Full CLI flags, YAML syntax, and OS backend matrix**: see [Cross-Platform Script Toolbox (`skills/ai-report-ppt/scripts/README.md`)](skills/ai-report-ppt/scripts/README.md).

---

## Changelog & License

- See [CHANGELOG.md](CHANGELOG.md) for release notes.
- Scripts and tooling in this repository are licensed under the [MIT License](LICENSE). Please credit the source when redistributing methodology docs; third-party academic figures shown in anonymized previews remain the copyright of their respective authors.

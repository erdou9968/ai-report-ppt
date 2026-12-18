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

## Why Do Decks From This Workflow Look Human-Made?

Most AI slide generators either spit out uneditable flat images or drown your content in three-column cards, giant KPI boxes, and empty buzzwords. `ai-report-ppt` separates human editorial judgment from scripted slide engineering through 7 core rules:

1. **Active Context Isolation**: Never dump noisy, AI-bloated research transcripts into your slide-building context. Bring only distilled claims, raw numbers, and original figures into the deck session.
2. **Claim First, Material Second**: Clarify *what you want to say* and *what the audience cares about* before touching layouts. Slides are visual anchors for your talk, not a copy-paste of your notes.
3. **Title-Only Storyline Check**: Read only the slide titles from start to finish. If they don't form a coherent argument — and instead read like "Intro / Method / Results" labels — rebuild the outline.
4. **No Mechanical "Intro–Method–Results" Slicing**: Follow the natural narrative of the work. Lead with the sharpest finding or original figure, fold in methods where needed, and cap each slide at **2–3 essential numbers**.
5. **Context-Aware Claim Visibility**: For literature reviews or defenses, state your takeaway explicitly at the top of each slide; for routine lab updates, keep slides clean and let **selection, ordering, and figure scale** carry your judgment.
6. **Footer Citations Only When Needed**: If the opening slide already identifies the paper or the final slide lists references, don't clutter every slide with gray `Source: ...` footers. Add per-slide citations only when mixing multiple external sources on the same slide.
7. **Native Editable `.pptx` + Visual Self-Check**: Freeze the slide-by-slide Markdown first, generate native editable PowerPoint elements via Python scripts, render every slide to PNG, assemble an overview contact sheet, and run automated checks before handing the deck to you.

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

## Case Gallery (6 Real Anonymized Examples)

All examples are anonymized and exclude copyrighted `.pptx`/`.pdf` originals. Click any preview image or title to inspect the full process notes, before/after comparisons, and build scripts. See [examples/README.md](examples/README.md).

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="examples/01-literature-group-meeting/">
        <img src="examples/01-literature-group-meeting/images/07-final-overview-full.png" alt="01 Lab Group Meeting Paper Talk 10-slide overview" width="100%">
      </a>
      <br>
      <strong>⭐ 01 · <a href="examples/01-literature-group-meeting/">Lab Group Meeting Paper Talk (10 slides · Flagship)</a></strong><br>
      <sub>Context isolation + claim-first outline + title-only storyline + figure-first layout + on-demand citations</sub>
    </td>
    <td width="50%" valign="top">
      <a href="examples/02-course-summary/">
        <img src="examples/02-course-summary/images/overview.jpg" alt="02 Graduate Course Summary 19-slide overview" width="100%">
      </a>
      <br>
      <strong>02 · <a href="examples/02-course-summary/">Graduate Course Summary (19 slides · 8 min)</a></strong><br>
      <sub>Full deep-polish run from outline, staged web research, and quantified style sheet to scripted generation</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="examples/03-class-paper-reading/">
        <img src="examples/03-class-paper-reading/images/overview.jpg" alt="03 Seminar Paper Reading 16-slide overview" width="100%">
      </a>
      <br>
      <strong>03 · <a href="examples/03-class-paper-reading/">Seminar Paper Reading (16 slides · 5+5 min)</a></strong><br>
      <sub>Paper-selection gates, step-by-step reading prompts, v2 failure diagnosis & rebuild, and external AI review</sub>
    </td>
    <td width="50%" valign="top">
      <a href="examples/04-team-research-report/">
        <img src="examples/04-team-research-report/images/layout-02-coverage.png" alt="04 Team Topic Survey coverage matrix layout" width="100%">
      </a>
      <br>
      <strong>04 · <a href="examples/04-team-research-report/">Team Topic Survey (5 slides · 5 min)</a></strong><br>
      <sub>Multi-round research prompts plus complex information layouts (screening funnel, coverage matrix, timeline)</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="examples/05-minimal-prompt-paper/">
        <img src="examples/05-minimal-prompt-paper/images/overview.jpg" alt="05 Rapid Paper Talk 11-slide overview" width="100%">
      </a>
      <br>
      <strong>05 · <a href="examples/05-minimal-prompt-paper/">Rapid Paper Talk (11 slides · 9-min turnaround)</a></strong><br>
      <sub>Real baseline from just 2 plain-language sentences — plus a mirror of typical flaws when de-AI rules are skipped</sub>
    </td>
    <td width="50%" valign="top">
      <a href="examples/06-legacy-template-redesign/">
        <img src="examples/06-legacy-template-redesign/images/overview.jpg" alt="06 Legacy Template Redesign 5 layout archetypes" width="100%">
      </a>
      <br>
      <strong>06 · <a href="examples/06-legacy-template-redesign/">Legacy Template Redesign (5 layout archetypes)</a></strong><br>
      <sub>Strictly matching an older academic template's restrained visual language across 5 common research slide patterns</sub>
    </td>
  </tr>
</table>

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

# 跨平台 PPT 工具箱（`scripts/`）

本目录提供汇报 PPT 全流程的跨平台 Python 工具链（覆盖样式提取、代码/Markdown 生成、逐页渲染、PDF 导出、质量自检、总览图拼接与交付压缩）。

## 安装依赖

在仓库根目录执行：

```bash
pip install -r requirements.txt
```

> Windows 用户如需加速 PowerPoint / WPS COM 调用，可额外安装 `pip install pywin32`；不安装也能通过内置 PowerShell COM 或 LibreOffice 自动降级运行。

---

## 工具总索引（共 8 个脚本 + 1 个公共转换模块）

| 脚本 | 用途 | 典型命令 |
|---|---|---|
| `extract_style.py` | 从参照 PPT 提取字号、字体、颜色、圆角、线宽与逐页密度 | `python extract_style.py ref.pptx style_report.md --pages 4-15` |
| `pptlib.py` | `python-pptx` 公共函数库（样式常量、面板、标签、表格、图框裁切、框高估算） | 复制到项目目录改顶部样式常量后 `from pptlib import *` |
| `build_from_md.py` | 按 Markdown 里的 `ppt-layout` YAML 块，基于自有模板生成可编辑页 | `python build_from_md.py --template tpl.pptx --md design.md --out v1.pptx` |
| `render_slides.py` | 跨平台将 PPTX 逐页渲染为 `s01.png`、`s02.png`…（替代 `render.ps1`） | `python render_slides.py v1.pptx render_out --width 1600 --backend auto` |
| `export_pdf.py` | 跨平台将 PPTX 导出为 PDF（替代 `topdf.ps1`） | `python export_pdf.py v1.pptx v1.pdf --backend auto` |
| `check_deck.py` | 交付前自动检查（越界、小字、溢出/空框、连续无图、AI 套话、占位符、留白、水印） | `python check_deck.py v1.pptx render_out --min-font 12 --out check.md` |
| `make_sheet.py` | 将逐页渲染图目录或 PDF 拼成总览图（方便一眼看全篇） | `python make_sheet.py render_out sheet.jpg 4 "初稿总览"` |
| `compress_pptx.py` | 无损/有损压缩 PPTX 内超大图片（禁止覆盖原文件） | `python compress_pptx.py v1.pptx v1_compressed.pptx` |
| `_converter.py` | 内部公共模块：实现 3 级后端自动降级（供 `render_slides.py` / `export_pdf.py` 调用） | 由上述脚本自动导入 |

> 所有命令行脚本均支持 `--help` 查看完整参数说明。

---

## 三端兼容矩阵（`render_slides.py` & `export_pdf.py`）

默认 `--backend auto` 自动按优先级降级；也可通过 `--backend powerpoint|wps|libreoffice` 手动指定。

| 运行平台 | 优先级 1 | 优先级 2 | 优先级 3 | 说明 |
|---|---|---|---|---|
| **Windows + PowerPoint** | PowerPoint COM | WPS COM | LibreOffice + PyMuPDF | 中文字体与版式还原度最高；仅在新建空闲实例时退出，绝不误关已打开 PPT |
| **Windows + WPS** | （跳过） | WPS COM（若直导 PNG 异常自动走 WPS 导临时 PDF + PyMuPDF 兜底） | LibreOffice + PyMuPDF | 自动依次尝试 `KWPP.Application`、`kwpp.Application`、`wpp.Application` |
| **Windows 无 Office / macOS / Linux** | （跳过） | （跳过） | LibreOffice (`soffice --headless`) + PyMuPDF | 自动隔离临时 `-env:UserInstallation` 防止进程锁冲突 |

**LibreOffice 安装参考**：
- Windows：`winget install TheDocumentFoundation.LibreOffice`
- macOS：`brew install --cask libreoffice`
- Linux (Ubuntu/Debian)：`sudo apt install libreoffice`

---

## `pptlib.py` 自定义提示

- 复制 `pptlib.py` 到你的汇报项目目录，只改顶部「样式常量」与 `SUBSCRIPT_PATTERNS` 即可复用。
- `SUBSCRIPT_PATTERNS` 默认为 `[r'CO₂']`；如需项目专属下标（如化学式 `H₂O` 或公式 `Q_x`），在项目副本中追加正则即可，例如：`SUBSCRIPT_PATTERNS = [r'CO₂', r'H₂O', r'Q_[A-Za-z]+']`。

---

## `build_from_md.py` 用法与 YAML 语法

`build_from_md.py` 读取 Markdown 中唯一一个 fenced `ppt-layout` YAML 代码块，保留自有模板的指定外壳对象，生成原生可编辑文本框与按比例裁切图片。默认不覆盖已有输出文件。

### 1. 查看模板页内形状名称

先在模板副本里选一张内容页，把要保留的顶层组合命名为 `Header`，组合内标题文本框命名为 `PageTitle`（页码从 1 开始）：

```bash
python build_from_md.py --template my-template.pptx --template-slide 5 --list-shapes
```

### 2. 编写 `设计稿.md`

坐标单位为英寸，图片路径相对于 Markdown 文件所在目录：

````markdown
# 当前页内容

```ppt-layout
defaults:
  font: 微软雅黑
  size: 18
  color: '222222'
slides:
  - title: 研究团队与代表成果
    elements:
      - type: text
        name: Person
        x: 0.6
        y: 3.4
        w: 3.5
        h: 1.0
        text: "负责人姓名\n机构与研究方向"
      - type: image
        name: Portrait
        x: 0.6
        y: 1.4
        w: 1.5
        h: 1.7
        path: images/portrait.jpg
        vertical_bias: 0.15
      - type: text
        x: 4.6
        y: 1.4
        w: 7.8
        h: 1.2
        paragraphs:
          - - text: '2024  阶段成果'
              size: 20
              bold: true
              color: '034C9C'
          - - text: '写清做成了什么，以及'
            - text: '关键数字'
              bold: true
              color: 'C00000'
          - - text: '作者. 论文题名. 期刊, 年份. DOI.'
              size: 12
              color: '595959'
```
````

### 3. 生成可编辑 PPTX

```bash
python build_from_md.py \
  --template my-template.pptx \
  --template-slide 5 \
  --keep-shape Header \
  --title-shape PageTitle \
  --md 设计稿.md \
  --out report-v1.pptx
```

### 参数与字段说明

| 参数 / 字段 | 行为 |
|---|---|
| `--template-slide` | 外壳来源页，默认第 1 页（1-based） |
| `--keep-shape` | 可重复传入以保留多个顶层对象；组合内标题通过 `--title-shape` 定位 |
| `--title-shape` | 改写保留对象里的唯一标题文本框，沿用其首段首个 run 的格式 |
| `text` / `paragraphs` | `text` 按换行分段；`paragraphs` 每段列多个 run，可分别设置 `size`/`color`/`bold`/`font` |
| `vertical_bias` | 竖图裁进较矮图框时的垂直偏移：0 保留顶部，0.5 居中，1 保留底部；默认 `0.15` 适合人像 |
| 校验行为 | 缺图、顶层对象重名或坐标越界直接报错；不覆盖已存在的 `--out` 文件 |

> 脚本不测量文字是否溢出，不代替视觉检查。生成后请用 `render_slides.py` 导出逐页 PNG，并用 `check_deck.py` / `make_sheet.py` 辅助核对。

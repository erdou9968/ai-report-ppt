# 从自有模板按 MD 搭可编辑页

`build_from_md.py` 从团队调研案例提取了三部分：保留模板外壳、生成可编辑文本、按比例裁切插入图片。团队名称、人物、论文、学校模板与校徽都由当前任务提供。

它读取 MD 中唯一一个 `ppt-layout` YAML 代码块。自然语言设计稿需先由 AI 转成明确的元素与坐标，之后改字、换图都回写 MD 并重跑。默认不覆盖已有输出文件。

## 准备与运行

安装 Python 3 与依赖：

```powershell
pip install python-pptx pillow pyyaml
```

先在自己的模板副本里选一张内容页，把要保留的顶层组合命名为 `Header`，组合内标题文本框命名为 `PageTitle`。单独的标识也可作为第二个保留对象。母版与版式中已有的背景、图像仍从自有模板继承，需要先自行检查。

列出该页的对象名（页码从 1 开始）：

```powershell
python scripts/build_from_md.py --template my-template.pptx --template-slide 5 --list-shapes
```

创建 `设计稿.md`，将下面代码块写入。坐标单位为英寸，图片相对于 MD 文件所在目录定位，尺寸按自己的模板调整：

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

运行（添加多个 `--keep-shape` 可保留多个顶层对象）：

```powershell
python scripts/build_from_md.py --template my-template.pptx --template-slide 5 --keep-shape Header --title-shape PageTitle --md 设计稿.md --out report-v1.pptx
```

所有生成页继承所选内容页的版式；只复制列出的外壳对象，最后移除原模板全部页面。没有 `--keep-shape` 时仍继承母版，但不复制内容页对象。没有 `--title-shape` 时，需在 elements 中明确添加标题。

## 参数与检查

| 项目 | 行为 |
|---|---|
| `--template-slide` | 外壳来源页，默认第 1 页 |
| `--keep-shape` | 重复使用以选择多个顶层对象；组合内标题通过 `--title-shape` 定位 |
| `--title-shape` | 改写保留对象里的唯一标题文本框，沿用其首段首个文字片段的格式 |
| `text` / `paragraphs` | 前者按换行分段；后者每段列文字片段，可分别设字号、颜色和粗体 |
| `vertical_bias` | 窄图裁进较矮图框时，0 保留顶部，0.5 居中，1 保留底部；默认 0.15 适合头像 |
| 缺图、对象重名或内容越界 | 直接报错；先补齐资料或改坐标再生成 |

复制外壳会重建图片和超链接关系，并重新分配对象 ID；外壳里含图表、嵌入对象或其他关系时会报错。图片背景放在母版中；含图片关系的逐页背景暂不支持。新增主体支持文本和图片，表格与时间线需在项目脚本里按具体设计添加，原案例的固定版式不作为通用模板。

脚本不测量文字是否溢出，不代替视觉检查。完成后用 `render.ps1` 渲染，再核对图片、中文字体和长标题。分别在 PowerPoint、WPS 打开并试改文本；这里只保证生成原生文本与图片对象，不承诺已经验证你的应用版本。

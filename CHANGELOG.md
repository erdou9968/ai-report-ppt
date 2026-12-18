# 更新记录

## [2.0.0] - 2026-12-18

### 架构与目录重构
- **Agent Skills 标准目录化**：将工作流与工具链整体迁入 `skills/ai-report-ppt/`（含 `SKILL.md`、4 份按需读取规范 `references/` 与 9 个跨平台脚本 `scripts/`），支持 `npx skills add erdou9968/ai-report-ppt` 一键安装；清理根目录旧版中文文件夹（`流程/`、`写作规范/`、`可调设置/`）及旧根目录 `SKILL.md`、`scripts/`。
- **中英双语产品首页**：重写中文主站 `README.md` 并新增完整英文版 `README.en.md`，补齐前后对比首屏视觉、30 秒极速上手、4 阶段 Mermaid 流程图与 6 案例画廊索引。
- **依赖与公共库统一**：根目录新增标准 `requirements.txt`；整理 `skills/ai-report-ppt/scripts/pptlib.py` 为统一公共排版函数库。

### 跨平台脚本升级
- **三级后端自动降级**：新增 `_converter.py`、`render_slides.py` 与 `export_pdf.py` 替代原 Windows-only PowerShell 脚本，自动按 **Windows PowerPoint COM → Windows WPS COM → LibreOffice (`soffice --headless`) + PyMuPDF** 三级降级，覆盖 Windows / macOS / Linux 全平台渲染与 PDF 导出。

### 方法论与案例升级
- **核心方法论升级**：正式沉淀“主动信息隔离”“先立观点再选材”“只看标题连读成故事”“反‘简介—方法—结果’硬拆八股”“分场景观点外显/隐含”“页底来源按需标注”等核心原则，合并收束为 4 份渐进式参考文档。
- **01 号旗舰案例入库**：新增 ⭐ `examples/01-literature-group-meeting/`（大组会文献汇报 10 页完整脱敏案例，含改前改后高清对比、反面教材、完整终稿脚本与全览图），其余历史案例统一规范为英文编号目录 `02`–`06`。

---

## [1.0.0] - 2026-11

- 初版发布：整理自课程总结汇报和课上文献汇报两次实践，包含四阶段中文流程、去 AI 味写作规范与基础自动化脚本。

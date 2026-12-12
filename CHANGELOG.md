# Changelog

## [1.0.0] - 2026-04-19

### Added
- **原生 Microsoft Office `.potx` 模板引擎（OOXML）**：
  - `potx-builder`：AI 可从零创作并生成标准 `.potx` 模板文件（含 `theme1.xml`、`slideMaster1.xml`、`notesMaster1.xml` 与 8 套原生命名 `slideLayout`），可在 Microsoft PowerPoint / WPS Office 直接双击使用。
  - `ooxml-template-parser`：支持 100% 零损耗导入外部 `.potx` / `.pptx` 企业模板，完整保留母版、版式、占位符坐标、主题配色、字体及 Logo/背景媒体资源。
  - `template-composer`：直接以目标 `.potx` 为底包合成最终 `.pptx`，每页精准绑定原生 `slideLayout`（支持 `officeLayout` 显式指定），完整继承母版资产并支持原生可编辑 DrawingML 图表、精美表格、等比嵌入图片与演讲者备注。
- **双作用域模板存储与零配置发现**：支持全局 `~/.pi/agent/ppt-templates/` 与项目 `.pi/ppt-templates/` 持久化存储，内置 6 套通过 WCAG AA 校验的大师级预设模板，并支持直接拖入裸 `.potx`/`.pptx` 文件自动发现。
- **15 种专业语义版式 + 现有旧 PPT 诊断与一键美化**：完整支持 `cover`、`agenda`、`section`、`content`、`two_column`、`cards`、`metrics`、`chart`、`table`、`timeline`、`process`、`comparison`、`quote`、`image_text`、`closing`，配套 `ppt_inspect_pptx` 痛点诊断与 `ppt_beautify_pptx` 一键美化。
- **视觉设计体检（Design Audit）与离线 HTML 交互预览器**：自动评估对比度、信息密度、版式节奏与结构完整性，并生成支持键盘翻页、网格总览和规范看板的单文件 `.preview.html`。
- **完整 Pi 插件集成**：注册 11 个 LLM 工具、5 个交互斜杠命令（含 `/ppt-templates` TUI 模板浏览器与 `/ppt-export`）、1 个专家 Agent Skill (`ppt-template-craft`) 与 3 个工作流 Prompt 模板，附详尽中文使用说明书 `docs/USER_MANUAL.md`。

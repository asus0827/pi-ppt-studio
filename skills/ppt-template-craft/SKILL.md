---
name: ppt-template-craft
description: Design, create, store, import, export, and apply genuine Microsoft Office PowerPoint templates (.potx / .pptx) to build or beautify presentations using pi-ppt-studio tools. Use whenever working with Office PPT templates, generating slide decks, or beautifying existing presentations.
---

# Office PPT 模板（.potx）创作、存储与美化专家指南

`pi-ppt-studio` 的模板均为**真正的 Microsoft Office PowerPoint 模板（`.potx`）**：包含标准的 `theme1.xml` 主题配色与字体方案、`slideMaster1.xml` 幻灯片母版、多套原生命名 `slideLayout` 版式与 `<p:ph>` 占位符，并支持 **100% 零损耗导入与复用外部企业 `.potx`/`.pptx` 模板**（完整保留原模板的母版背景、企业 Logo、自定义图形、版式和字体）。

## 一、核心原则：充分发挥 Office 模板的威力

1. **先盘点或创建/导入 Office 模板，再生成内容**：
   - 先调用 `ppt_template_list` 查看所有可用 Office 模板（内置 6 套大师模板 + 全局库 `~/.pi/agent/ppt-templates/` + 项目库 `.pi/ppt-templates/`，含直接放入目录的 `.potx` 文件）。
   - 如果用户提供了外部公司/设计师的 `.potx` 或 `.pptx` 文件，优先调用 `ppt_template_import` 完整入库，再调用 `ppt_template_get` 查看其所有原生 `slideLayout` 名称和占位符布局。
   - 如果用户要求 AI 从零设计一套新 Office 模板，调用 `ppt_template_create` 生成标准 `.potx`（含 8 套原生命名版式），随后调用 `ppt_template_preview` 生成样片验收，或用 `ppt_template_export_potx` 导出交付。
2. **精准善用原生 Office 版式 + 15 种高颜值组件**：
   - 生成每一页时，合成器会自动以该模板的 `.potx` 为底包，并把页面绑定到最匹配的原生 `slideLayout`；如果外部企业 `.potx` 有特殊定制版式（如"领导寄语""产品展示页"），可通过每页的 `officeLayout` 字段按编号或名称显式指定！
   - 严禁整套 PPT 全篇堆砌平淡的 `content` 列表，必须结合内容语义灵活搭配 15 种专业美化版式。
3. **杜绝"文字墙"**：
   - 页面标题坚持**结论先行**（14~22 个汉字，直接给出判断）。
   - 单页要点控制在 3~5 条，总字数不超过 150 字；内容过多果断拆页或转为 `cards` / `two_column`。
   - 严禁连续 3 页使用同一种内容版式；8 页以上演示建议包含 `cover`、`agenda` 或 `section`、`closing`。

## 二、15 种语义版式选型速查

| 内容语义 | 推荐 `layout` | 美化亮点（自动融入 Office 模板主题色与母版） |
|---|---|---|
| 开场主题与元数据 | `cover` | 继承母版封面版式与原生 `ctrTitle`/`subTitle` + 关键词胶囊 |
| 全篇结构导航 | `agenda` | 自动单/双列编号卡片 + 可选时长标签 |
| 章节切换与呼吸感 | `section` | 绑定 `secHead` 章节版式 + 超大水印号 + 核心预告条 |
| 结论 + 结构化要点 | `content` | 建议填写 `lead` 形成左 31% 高亮核心结论卡 + 右要点 + `callout` |
| 两项对照 / 现状 vs 目标 | `two_column` | 双色顶条对比卡片 + 底部 `bottomTakeaway` 总结条 |
| 3~6 个并列特性/模块 | `cards` | 自动 2/3/4 列网格 + 序号徽章 + 可选 `metric` 与 `highlight` |
| 核心业绩 / KPI 展示 | `metrics` | 大号 KPI 数字 + 红绿趋势胶囊 (`up`/`down`) + 底部 `insight` |
| 趋势、占比与多维数据 | `chart` | **原生 OOXML 可编辑图表** (`col`/`bar`/`line`/`pie`/`doughnut`/`area`/`radar`) + 右侧 `insights` |
| 精确多维参数表 | `table` | 主色表头 + 斑马纹 + `highlightColumn` / `highlightRow` 聚焦 |
| 季度/年度路线图 | `timeline` | 贯穿时间轨 + `done`/`active`/`upcoming` 状态色节点 |
| 端到端流程/架构链路 | `process` | 带方向箭头的递进卡片 + 底部 `deliverable` 交付物胶囊 |
| 竞品/方案选型矩阵 | `comparison` | 优劣清单或键值参数表 + `recommended: true` 高亮推荐 |
| 核心金句 / 愿景宣言 | `quote` | 绑定空白/纯净版式 + 超大引号与充裕留白 |
| 产品截图 / 场景图文 | `image_text` | 左右分栏画框（支持本地图片/Base64，自动等比缩放防变形） |
| 总结致谢 / 行动号召 | `closing` | 绑定封底版式 + 核心带走要点 + `cta` 行动条 + 联系方式 |

## 三、四大标准工作流

### 工作流 A：AI 创作并存储标准 Office `.potx` 模板
1. 根据行业与受众规划 `mode` (`light`/`dark`)、60-30-10 色板、中英文字体、母版装饰语言 (`motif`/`coverStyle`/`sectionStyle`/`cardStyle`)。
2. 调用 `ppt_template_create` 生成真实 `.potx` 文件存入 `global` 或 `project` 模板库（自动校验修复 WCAG AA 对比度）。
3. 调用 `ppt_template_preview` 基于该 `.potx` 生成 13 页展示样片 `.pptx` 和 `.preview.html`；如用户需要把模板发给同事或在 PowerPoint 中单独使用，调用 `ppt_template_export_potx` 导出到指定位置。

### 工作流 B：导入外部企业/设计师 Office `.potx`/`.pptx` 模板
1. 调用 `ppt_template_import` 导入文件，100% 完整保留其母版、Logo、背景图、所有 `slideLayouts` 和主题配色。
2. 调用 `ppt_template_get` 检视该 `.potx` 内部的所有原生版式名称与占位符结构，做到心中有数。

### 工作流 C：基于 Office `.potx` 模板制作高颜值 PPT
1. 调用 `ppt_template_get` 确认目标模板的版式与设计建议。
2. 编写结构精炼、版式多样的幻灯片大纲（每页可附加演讲者备注 `notes` 及可选 `officeLayout`）。
3. 调用 `ppt_generate` 直接基于该 `.potx` 合成最终 `.pptx` 与 `.preview.html`。
4. 查看设计体检报告（Design Audit）：若得分 < 88 或存在密度/节奏警告，主动精简拆页或调整版式后重新生成。

### 工作流 D：套用 Office `.potx` 模板美化已有旧 PPT
1. **深度美化（推荐）**：先调用 `ppt_inspect_pptx` 完整解析旧 PPT 的页面内容、表格、备注与痛点，重构为高质量 15 版式大纲，再调用 `ppt_generate` 套用目标 `.potx` 生成焕然一新的 `.pptx`。
2. **一键快速换肤重排**：直接调用 `ppt_beautify_pptx` 将旧 `.pptx` 一键注入目标 Office `.potx` 模板并自动重排、拆页、保留原图与备注。

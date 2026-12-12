---
description: 深度诊断旧 PPT 并套用 Office (.potx) 模板进行全面重构与视觉美化
argument-hint: "<原pptx路径> [目标模板ID] [输出路径]"
---
请帮我深度诊断并使用 **Office `.potx` 模板**全面美化这份现有的 PPT 演示文稿：

- 源文件路径：${1:?请提供原 .pptx 文件路径}
- 目标 Office 模板 ID：${2:-（使用当前会话激活模板，或由你先查看模板库推荐最合适的一套）}
- 美化输出路径：${3:-./output/beautified.pptx}

请按以下三步高质量美化流程执行：
1. 调用 `ppt_inspect_pptx` 完整解析原文件的页面内容、表格、主题、演讲备注与排版痛点。
2. 调用 `ppt_template_get` 查看目标 Office `.potx` 模板的原生 `slideLayout` 版式、色板与设计规范，对原稿进行专业级内容结构与视觉重构：
   - 提炼“结论先行”页面标题；
   - 将拥挤的“文字墙”拆页或升级为 `cards`、`two_column`、`metrics`、`timeline`、`process`、`comparison`、`table` 等语义版式；
   - 有清晰数据系列时升级为原生可编辑 `chart` 图表配右侧洞察卡；
   - 完整保留核心业务数据与原演讲备注。
3. 调用 `ppt_generate` 直接基于目标 `.potx` 模板合成美化版 `.pptx` 与 `.preview.html`，核查设计体检评分（目标 ≥ 90 分 / A 以上）。
4. 向我总结：原稿诊断问题、采用的 Office 模板与版式重构亮点，以及输出文件路径。

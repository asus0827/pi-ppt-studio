---
description: 基于当前或指定 Office (.potx) 模板，从零策划并合成一份高颜值、版式丰富的演示文稿
argument-hint: "<主题与受众说明> [输出路径] [模板ID]"
---
请使用 PPT Studio 基于 **Office `.potx` 模板**为我策划并合成一份高质量、版式丰富的演示文稿：

- 演示主题与受众：${1:-AI 驱动的产品战略与年度汇报}
- 输出文件路径：${2:-./output/presentation.pptx}
- 指定 Office 模板 ID：${3:-（使用当前会话激活模板，或由你先查询模板库推荐最匹配的一套）}

请严格按以下专业流程执行：
1. 调用 `ppt_template_list` / `ppt_template_get` 了解目标 Office `.potx` 模板的配色规范、设计建议与原生 `slideLayout` 版式清单。
2. 规划高质量内容与视觉分镜：
   - 封面 (`cover`) + 目录 (`agenda`) + 章节过渡 (`section`) + 行动收尾 (`closing`)；
   - 灵活组合 `content`（善用 `lead` 结论先行）、`cards`、`two_column`、`metrics`、`chart`（原生可编辑图表 + 右侧 `insights`）、`table`、`timeline`/`process`、`comparison`、`quote` 等多样版式，避免连续 3 页重复同一种版式；
   - 控制单页字数精炼，标题结论先行，每页附上实用的演讲者备注 (`notes`)。
3. 调用 `ppt_generate` 直接基于该 `.potx` 模板合成 `.pptx` 与 `.preview.html`。
4. 检查返回的设计体检报告（Design Audit）：若得分低于 88 分或有 `warning`/`error`，自动优化后再生成一次。
5. 汇报：使用的 Office 模板、每页原生版式绑定情况、体检评分，以及 `.pptx` 与 `.preview.html` 路径。

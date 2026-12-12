---
description: 引导 AI 从零创作并存储一套标准 Microsoft Office PPT 模板 (.potx)，并生成全版式样片预览
argument-hint: "<风格/行业/品牌描述> [global|project]"
---
请扮演资深演示设计师，根据以下需求创作并存储一套高颜值、可复用的 **Microsoft Office PowerPoint 模板 (`.potx`)**：

需求描述：${1:-一套现代高级的企业商务汇报 Office 模板}
存储作用域：${2:-global}

请按以下步骤执行：
1. 先调用 `ppt_template_list` 查看现有模板，避免 ID 冲突。
2. 为目标行业与受众制定清晰的 Office 主题与母版设计系统：
   - 合理规划明暗模式 (`light` / `dark`) 与 60-30-10 和谐色板（将写入 Office `theme1.xml` 的 `dk1/lt1/accent1~6`）；
   - 选择匹配的中英文字体方案 (`majorFont` / `minorFont`) 以及母版与版式装饰 (`motif`, `coverStyle`, `sectionStyle`, `cardStyle`, `headerStyle`, `bulletStyle`)；
   - 编写专业的 `designGuidance`（视觉定位、适用场景、配色原则、版式节奏）。
3. 调用 `ppt_template_create` 生成真实 `.potx` 模板文件（含 `theme1.xml`、`slideMaster1.xml` 与 8 套原生命名 `slideLayout`）并存入 `${2:-global}` 模板库，同时设为当前激活模板。
4. 调用 `ppt_template_preview` 基于该 `.potx` 合成 13 页全版式展示样片（`.pptx` 与 `.preview.html`）。
5. 向我汇报：模板 ID、`.potx` 存储路径、原生 Office 版式清单、色板 HEX、WCAG 对比度情况以及样片预览路径。

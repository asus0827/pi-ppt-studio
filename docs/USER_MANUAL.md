# PI PPT Studio 详细使用说明书

> 适用版本：`v1.0.0`
>
> 核心定位：**供 AI 创作、存储、导入、导出并使用真正的 Microsoft Office PPT 模板（`.potx`）来制作与美化演示文稿的 Pi 插件包**

---

## 目录

1. [产品概览与核心工作原理](#1-产品概览与核心工作原理)
2. [安装部署与模板存储体系](#2-安装部署与模板存储体系)
3. [6 套内置大师级 Office 模板图鉴](#3-6-套内置大师级-office-模板图鉴)
4. [六大高频实战场景教程](#4-六大高频实战场景教程)
5. [斜杠命令与交互式 TUI 操作手册](#5-斜杠命令与交互式-tui-操作手册)
6. [11 个 LLM 工具完整参数参考](#6-11-个-llm-工具完整参数参考)
7. [15 种专业语义版式详解与 JSON 示例](#7-15-种专业语义版式详解与-json-示例)
8. [视觉美化原理与 Design Audit 设计体检](#8-视觉美化原理与-design-audit-设计体检)
9. [离线 HTML 交互式预览器使用指南](#9-离线-html-交互式预览器使用指南)
10. [常见问题排查（FAQ）](#10-常见问题排查faq)

---

## 1. 产品概览与核心工作原理

### 1.1 什么是“真正的 Office PPT 模板”？
Microsoft PowerPoint 的原生模板格式为 **`.potx`**（OpenXML Presentation Template）。一个真正的 Office 模板包含：
- **主题系统（`ppt/theme/theme1.xml`）**：12 个官方主题色槽（`dk1`/`lt1`/`dk2`/`lt2`/`accent1`~`accent6`/`hlink`/`folHlink`）与中英文字体方案（`majorFont` 标题字体、`minorFont` 正文字体）。
- **幻灯片母版（`ppt/slideMasters/slideMaster1.xml`）**：整套演示的统一底色、背景图、企业 Logo、品牌装饰条、页脚规范与文字层级样式。
- **命名幻灯片版式（`ppt/slideLayouts/slideLayout1..N.xml`）**：例如“封面页”“章节过渡页”“标题与内容”“双栏对比”“仅标题自由画布”“致谢封底”等，带标准 `<p:ph>` 占位符。

### 1.2 PI PPT Studio 如何发挥 Office 模板的最大作用？

```text
┌─────────────────────────── 模板来源（全部统一为标准 Office .potx） ───────────────────────────┐
│  ① 6 套内置大师模板     ② AI 从零创作/派生新 .potx     ③ 导入外部企业 .potx/.pptx（零损耗）  │
└──────────────────────────────────────────┬──────────────────────────────────────────────────┘
                                           ▼
                      ┌─────────────────────────────────────────┐
                      │     双作用域 Office 模板库 (.potx)       │
                      │  全局 ~/.pi/agent/ppt-templates/         │
                      │  项目 <项目>/.pi/ppt-templates/          │
                      └────────────────────┬────────────────────┘
                                           ▼
                      ┌─────────────────────────────────────────┐
                      │       OOXML 原生模板合成引擎             │
                      │  1. 以目标 .potx 为真实底包打开          │
                      │  2. 100% 保留母版、Logo、背景、主题、版式 │
                      │  3. 每页绑定最匹配的原生 slideLayout     │
                      │  4. 填充原生占位符 + 渲染 15 种美化组件   │
                      │  5. 注入原生可编辑图表、图片与演讲备注    │
                      └────────────────────┬────────────────────┘
                                           ▼
          ┌────────────────────────────────┴────────────────────────────────┐
          ▼                                ▼                                ▼
   原生可编辑 .pptx                离线交互 .preview.html           Design Audit 体检报告
 (PowerPoint/WPS 直接编辑)       (浏览器翻页/网格/规范展板)        (WCAG 对比度 + 密度/节奏评分)
```

---

## 2. 安装部署与模板存储体系

### 2.1 前置环境
- 已安装 **Pi Coding Agent**（`pi` CLI）
- **Node.js >= 22.19**
- 无需安装 LibreOffice 或 Python 依赖，纯 Node.js / TypeScript 零外部二进制依赖运行（生成的 `.potx` 与 `.pptx` 兼容 Microsoft PowerPoint 2016/2019/2021/365、WPS Office、Apple Keynote 与 LibreOffice Impress）。

### 2.2 安装插件包

以下方式任选一种，Pi 会自动安装 `jszip` 和 `pptxgenjs`。从 GitHub 安装需要先安装 Git。

| 安装方式 | 命令 | 适用场景 |
|---|---|---|
| **全局安装** | `pi install git:github.com/asus0827/pi-ppt-studio` | 写入 `~/.pi/agent/settings.json`，在任意项目目录打开 `pi` 均可使用 |
| **项目级安装** | `pi install -l git:github.com/asus0827/pi-ppt-studio` | 写入当前项目 `.pi/settings.json`，适合团队共享（需授予项目信任） |
| **单次临时加载** | `pi -e git:github.com/asus0827/pi-ppt-studio` | 仅本次会话生效，不修改配置文件 |

安装 npm 已发布版本时，将上述命令中的 `git:github.com/asus0827/pi-ppt-studio` 替换为 `npm:pi-ppt-studio`，例如 `pi install npm:pi-ppt-studio`。如果 npm 源尚未收录该包，请使用 GitHub 安装方式。

安装后如果在已打开的 `pi` 会话中，可执行 `/reload` 立即热重载。

### 2.3 双作用域模板存储目录与优先级

PI PPT Studio 支持三层模板来源，**同名 ID 优先级：项目级 > 全局级 > 内置预置**：

| 作用域 | 存储目录 | 特点与用途 |
|---|---|---|
| **项目级 (`project`)** | `<当前工作目录>/.pi/ppt-templates/` | 随项目 Git 仓库同步，存放公司/客户专属品牌 `.potx`（遵循 Pi 项目信任机制） |
| **全局级 (`global`)** | `~/.pi/agent/ppt-templates/` | 跨所有项目通用，存放个人常备的高颜值 `.potx` 模板库 |
| **内置级 (`builtin`)** | 插件内置 6 套精选模板 | 开箱即用，只读受保护不可误删；支持基于它们派生新模板或导出为 `.potx` |

每个通过插件保存的自定义模板在磁盘上的真实目录结构：
```text
~/.pi/agent/ppt-templates/my-brand-2026/
├── template.potx      # 标准 Microsoft Office PowerPoint 模板文件（PowerPoint/WPS 可直接双击使用）
└── manifest.json      # 模板元信息、解析出的 Office 版式与占位符坐标、主题色板与设计建议
```

### 2.4 零配置“拖入即用”
如果你手里已经有一份现成的公司或设计师给的 `.potx` / `.pptx` 文件：
- **直接将其复制到 `~/.pi/agent/ppt-templates/` 或 `.pi/ppt-templates/` 目录下**（例如 `.pi/ppt-templates/公司品牌模板.potx`），无需写任何 JSON 配置！
- 下次执行 `/ppt-templates` 或 AI 调用 `ppt_template_list` 时，插件会自动扫描、解析它的主题色板、字体与全部原生 `slideLayout` 版式并立刻供 AI 使用！

---

## 3. 6 套内置大师级 Office 模板图鉴

6 套预置模板全部经过 **WCAG 2.1 AA（≥4.5:1）可读性验证** 与 **Microsoft PowerPoint 16.0 真机实测验证**，且每一套都内含 8 套标准命名 Office 原生版式：

| 模板 ID | 中文名称 | 明暗模式 | 主色 / 辅色 / 强调色 | 视觉风格与最佳适用场景 |
|---|---|---|---|---|
| `executive-navy` | **商务菁英 · 深海蓝金** | 浅色 | `#0F2942` / `#2B5B84` / `#D49B35` | 咨询与高管汇报风（左右分屏封面 + 左竖条标题 + 顶条卡片）。适合年终述职、战略规划、商业计划书 |
| `aurora-tech` | **极光科技 · 暗夜霓虹** | 深色 | `#38BDF8` / `#818CF8` / `#2DD4BF` | 深空科技风（多层光晕封面 + 胶囊眉标 + 玻璃描边卡片）。适合 AI 发布、系统架构评审、技术演讲 |
| `editorial-warm` | **人文杂志 · 暖砂陶红** | 浅色 | `#B84A39` / `#2F2A26` / `#C98A4B` | 画册与品牌叙事风（暖米宣纸底 + 杂志底带封面 + 下划线标题 + 左色条卡）。适合品牌故事、创意设计提案 |
| `jade-minimal` | **青瓷极简 · 东方留白** | 浅色 | `#0F5257` / `#34787D` / `#C87D55` | 学术研究极简风（纯白画布 + 细框封面 + 软灰底卡片）。适合论文答辩、白皮书、行业研究报告 |
| `vibrant-startup` | **活力创投 · 电光紫橙** | 浅色 | `#5B21B6` / `#7C3AED` / `#F97316` | 现代互联网增长风（居中大标题封面 + 大圆角阴影悬浮卡）。适合融资 Pitch Deck、增长复盘、营销提案 |
| `forest-esg` | **森境自然 · 松绿米白** | 浅色 | `#1B4332` / `#40916C` / `#C98B3E` | 自然生态与信赖风（亚麻浅底 + 柔和椭圆装饰 + 亲和圆角卡）。适合 ESG 报告、医疗健康、教育与新能源 |

每套内置模板均自动生成以下 **8 套原生 Office `slideLayout`**：
1. `slideLayout1.xml` — **封面页 (Cover)**（`type="title"`）
2. `slideLayout2.xml` — **章节过渡页 (Section Header)**（`type="secHead"`）
3. `slideLayout3.xml` — **标题与内容 (Title and Content)**（`type="obj"`）
4. `slideLayout4.xml` — **双栏对比 (Two Content)**（`type="twoObj"`）
5. `slideLayout5.xml` — **数据与图表 (Data & Visual)**（`type="objOnly"`）
6. `slideLayout6.xml` — **自由美化画布 (Title Only)**（`type="titleOnly"`）
7. `slideLayout7.xml` — **纯净画布 (Blank Canvas)**（`type="blank"`）
8. `slideLayout8.xml` — **致谢封底 (Closing)**（`type="title"`）

---

## 4. 六大高频实战场景教程

### 场景 1：让 AI 从零创作并存储一套专属 Office `.potx` 模板
直接输入斜杠 Prompt 模板，或用自然语言对话：
```text
/ppt-create-template 面向金融科技公司的曜石黑金高端发布会模板，暗夜底色配香槟金和冰蓝点缀 global
```
AI 会自动执行：
1. 调用 `ppt_template_list` 避免重名；
2. 设计完整色板、字体与装饰规范，调用 `ppt_template_create` 生成真实 `.potx` 落盘到 `~/.pi/agent/ppt-templates/<id>/template.potx`（并自动校验修复 WCAG 对比度）；
3. 调用 `ppt_template_preview` 产出 13 页全版式样片 `.pptx` 和 `.preview.html` 供你验收。

### 场景 2：导入公司现有的 Office `.potx` 或 `.pptx` 模板并复用
假设设计部给了你一份带公司 Logo、独特背景底纹与 12 套母版版式的 `./assets/ACME_2026_Brand.potx`。
对 AI 说：
```text
请把 ./assets/ACME_2026_Brand.potx 导入到本项目的模板库，ID 设为 acme-2026，然后列出它里面所有的原生版式。
```
AI 会调用 `ppt_template_import`，将原始 `.potx`（含所有 Logo 图片、背景、自定义版式、主题配色和字体）**100% 原封不动存入 `.pi/ppt-templates/acme-2026/template.potx`**，并清晰展示每一套原生 `slideLayout` 的编号、名称和占位符！

### 场景 3：基于当前或指定 Office 模板从零制作高颜值 PPT
先用 `/ppt-use aurora-tech`（或你刚导入的 `/ppt-use acme-2026`）切换模板，再输入：
```text
/ppt-make 2026 年 AI Agent 平台架构演进与季度业务成果汇报（受众为 CTO 与产品负责人） ./output/ai-platform-q3.pptx
```
AI 将：
- 结合模板风格策划封面、目录、KPI 指标看板、原生柱状/折线图+右侧洞察、双栏对比、架构流程图、演进路线图与行动封底；
- 直接基于该 `.potx` 合成 `./output/ai-platform-q3.pptx` 和 `./output/ai-platform-q3.preview.html`；
- 查看 Design Audit 体检分数，如有单页文字过密或版式重复提醒会自动精简优化再输出。

### 场景 4：深度美化一份现有的“丑旧 PPT”（效果最惊艳）
假设你有一份同事发来的白底黑字文字墙 `./draft/季度工作汇报初稿.pptx`：
```text
/ppt-beautify ./draft/季度工作汇报初稿.pptx executive-navy ./output/季度工作汇报-美化版.pptx
```
AI 会：
1. 调用 `ppt_inspect_pptx` 完整读出每一页的标题、正文段落、表格、图片与演讲备注，诊断出文字墙和结构痛点；
2. 保留核心数据与备注，重写“结论先行”标题，把拥挤列表拆页升级为 `cards`、`metrics`、`two_column`、`timeline`、`table`、`chart`；
3. 调用 `ppt_generate` 套用 `executive-navy` Office 模板生成脱胎换骨的高颜值 `.pptx`！

### 场景 5：一键快速套用 Office 模板换肤重排（极速模式）
如果你不想改写文字，只想把现有 `.pptx` 原汁原味快速套进指定 Office `.potx` 模板：
```text
请用 ppt_beautify_pptx 直接把 ./draft/old.pptx 套用 acme-2026 模板美化输出到 ./output/new.pptx
```
插件会自动推断每页语义版式、拆分超密页面、提取保留原图与备注，一键套壳美化完成！

### 场景 6：导出标准 `.potx` 文件发给同事在 PowerPoint / WPS 直接用
```text
/ppt-export executive-navy ./templates/商务菁英深海蓝金.potx
```
或告诉 AI：“把 `my-brand-2026` 模板导出为 `.potx` 放到桌面”。双击导出的 `.potx` 文件，Microsoft PowerPoint / WPS Office 就会直接以它作为 Office 模板新建空白演示文稿，且在“开始 → 新建幻灯片”下拉菜单中直接看到所有精美命名的原生版式！

---

## 5. 斜杠命令与交互式 TUI 操作手册

### 5.1 插件内置斜杠命令

| 命令 | 参数补全 | 功能说明 |
|---|---|---|
| `/ppt-templates` | 无 | 打开交互式 TUI Office 模板库浏览器（带 24-bit 终端彩色色块预览） |
| `/ppt-use [template-id]` | 支持全部模板 ID 补全 | 切换当前会话激活的默认 Office 模板（状态栏实时同步，并自动注入 AI 上下文；不带参数时弹出交互选择菜单） |
| `/ppt-preview [template-id]` | 支持全部模板 ID 补全 | 为指定（或当前激活）模板一键生成 13 页全版式样片到 `ppt-previews/` |
| `/ppt-export [id] [out.potx]` | 支持全部模板 ID 补全 | 导出指定（或当前激活）模板为独立的标准 `.potx` Office 文件 |
| `/ppt-help` | 无 | 在会话中展示非侵入式快捷速查卡片（不占用 LLM 上下文 Token） |

### 5.2 `/ppt-templates` 交互浏览器快捷键

| 按键 | 操作 |
|---|---|
| `↑` / `↓` 或 `k` / `j` | 上下切换选中模板（下方实时显示色板 HEX、母版风格、适用场景与 `.potx` 路径） |
| `Enter` | 将选中模板设为当前会话激活模板 |
| `P` | 立刻为选中模板生成 13 页全版式样片 `.pptx` 和 `.preview.html` |
| `E` | 一键将选中模板导出为标准 `.potx` 文件到 `ppt-templates-export/` |
| `D` | 删除自定义模板（内置模板受保护不可删除，删除前会弹出确认对话框） |
| `Esc` 或 `Q` | 关闭浏览器 |

### 5.3 配套 Prompt 工作流模板

| 命令 | 用法示例 |
|---|---|
| `/ppt-create-template` | `/ppt-create-template "生物医药极简蓝白学术风" project` |
| `/ppt-make` | `/ppt-make "产品年度规划与增长路线图" ./out/plan.pptx vibrant-startup` |
| `/ppt-beautify` | `/ppt-beautify ./old.pptx executive-navy ./out/polished.pptx` |

---

## 6. 11 个 LLM 工具完整参数参考

AI 在对话过程中可自主调用以下 11 个工具：

| 工具名 | 职责 | 关键参数 |
|---|---|---|
| `ppt_template_list` | 列出与检索所有可用 Office 模板 | `scope?` (`all`/`builtin`/`global`/`project`), `category?`, `mode?` (`light`/`dark`), `query?` |
| `ppt_template_get` | 检视模板完整设计 Token 与全部原生 Office `slideLayouts` 清单 | `templateId?`（留空查当前激活模板） |
| `ppt_template_create` | AI 创作并生成真实 Office `.potx` 文件存入模板库 | `name`, `description`, `id?`, `baseTemplateId?`, `scope?`, `canvasRatio?`, `palette?`, `typography?`, `visual?`, `chrome?`, `designGuidance?`, `autoFixContrast?`, `setActive?` |
| `ppt_template_import` | 零损耗导入外部 `.potx`/`.pptx`（完整保留母版/Logo/版式/主题） | `sourcePath`, `id?`, `name?`, `description?`, `scope?`, `stripSampleSlides?` (默认 `true`), `setActive?` |
| `ppt_template_export_potx` | 导出任意模板（含内置 6 套）为独立 `.potx` 文件 | `outputPath`, `templateId?` |
| `ppt_template_update` | 修改自定义模板配色/字体/装饰/元数据（外部导入模板自动保护原 `.potx` 母版资产） | `templateId`, `name?`, `palette?`, `typography?`, `visual?`, `chrome?`, `designGuidance?` |
| `ppt_template_delete` | 删除自定义模板及磁盘目录（内置受保护） | `templateId`, `scope?` |
| `ppt_template_preview` | 基于 `.potx` 合成 13 页全版式展示样片 `.pptx` + `.preview.html` | `templateId?`, `outputDir?`, `includePptx?`, `includeHtml?` |
| `ppt_generate` | **核心生成工具**：以 `.potx` 为真实底包合成高颜值 `.pptx` + 预览 + 体检 | `outputPath`, `title`, `slides[]`, `templateId?`, `footerText?`, `brandMark?`, `generateHtmlPreview?` |
| `ppt_inspect_pptx` | 深度解析现有 `.pptx`/`.potx` 内容、表格、原生版式、主题、备注与诊断痛点 | `pptxPath` |
| `ppt_beautify_pptx` | 一键将现有 `.pptx` 套用指定 Office `.potx` 模板智能重排美化 | `sourcePath`, `outputPath`, `templateId?`, `preserveImages?`, `autoSplitDenseSlides?`, `generateHtmlPreview?` |

---

## 7. 15 种专业语义版式详解与 JSON 示例

在调用 `ppt_generate` 时，`slides` 数组中的每一页均支持以下**公共字段**：
- `layout`（必填）：15 种语义版式之一
- `officeLayout`（可选）：显式绑定 `.potx` 中某一个原生 Office 版式（如 `"6"`、`"slideLayout6.xml"` 或版式名关键词 `"Title Only"` / `"封面"`）；不填则自动智能匹配最合适的原生版式
- `title?` / `subtitle?` / `eyebrow?`：标题、副标题、上方分类眉标
- `notes?`：演讲者备注（真实写入 PowerPoint 原生备注页）
- `footerOverride?`：覆盖单页页脚文案
- `backgroundOverride?`：`"default" | "primary" | "dark" | "surface"`（默认保持模板母版背景不覆盖）

### 7.1 `cover`（封面页）
```json
{
  "layout": "cover",
  "badge": "2026 Q3 STRATEGY",
  "title": "智能化增长引擎年度战略汇报",
  "subtitle": "从工具提效到全链路自动化决策的演进实践",
  "highlights": ["效率提升 3.2x", "覆盖 12 条核心产线", "ROI 达 480%"],
  "organization": "产品技术中心",
  "presenter": "张明",
  "date": "2026-09-18",
  "notes": "开场 30 秒点出本次汇报的三个核心成果。"
}
```

### 7.2 `agenda`（目录/议程页）
```json
{
  "layout": "agenda",
  "eyebrow": "AGENDA",
  "title": "汇报目录",
  "items": [
    { "number": "01", "title": "行业趋势与核心挑战", "description": "市场格局变化与痛点拆解", "duration": "5 min" },
    { "number": "02", "title": "关键指标与成果复盘", "description": "核心 KPI 增长趋势与归因", "duration": "10 min" },
    { "number": "03", "title": "下季度路线图与资源诉求", "description": "四阶段落地里程碑", "duration": "10 min" }
  ]
}
```

### 7.3 `section`（章节过渡页）
```json
{
  "layout": "section",
  "sectionNumber": "02",
  "title": "数据驱动的业务成果复盘",
  "subtitle": "核心指标全面超额达成，进入规模化复利阶段",
  "takeaway": "本章节聚焦收入增长、留存改善与研发提效三大关键结果。"
}
```

### 7.4 `content`（结论先行内容页）
支持左侧高亮结论卡 `lead` + 右侧结构化要点（纯字符串或 `{ title, detail, tag }`）+ 底部洞察横幅 `callout`：
```json
{
  "layout": "content",
  "eyebrow": "02 · KEY FINDINGS",
  "title": "标准化体系让研发交付周期缩短 58%",
  "lead": "统一模板与自动化流水线消除了 70% 的重复性手工沟通成本。",
  "bullets": [
    { "title": "模板沉淀复用", "detail": "将高频方案固化为团队级 .potx 资产", "tag": "提效" },
    { "title": "前置质量体检", "detail": "自动拦截文字过密与对比度不达标风险", "tag": "质量" },
    { "title": "一键多端预览", "detail": "同步产出原生 PPTX 与离线交互 HTML", "tag": "体验" }
  ],
  "callout": { "label": "核心结论", "text": "建议在 Q4 将该规范推广至全部业务部门。" }
}
```

### 7.5 `two_column`（双栏对比页）
```json
{
  "layout": "two_column",
  "eyebrow": "COMPARISON",
  "title": "升级前后交付模式对比",
  "left": {
    "badge": "现状痛点",
    "heading": "传统手工排版模式",
    "bullets": ["人均每次汇报耗时 4 小时", "不同部门风格割裂", "图表静态截图难修改"],
    "accent": "neutral"
  },
  "right": {
    "badge": "目标方案",
    "heading": "Office 模板驱动模式",
    "bullets": ["20 分钟完成高质量成稿", "全公司统一 .potx 品牌母版", "原生可编辑图表与设计体检"],
    "accent": "accent"
  },
  "bottomTakeaway": "整体团队汇报效率预计提升 8~10 倍。"
}
```

### 7.6 `cards`（多卡片网格页）
自动根据卡片数量优选 2/3/4 列网格（也可传 `columns: 2 | 3 | 4` 强制指定）：
```json
{
  "layout": "cards",
  "eyebrow": "CAPABILITIES",
  "title": "平台三大核心能力支柱",
  "columns": 3,
  "cards": [
    { "icon": "01", "metric": "99.9%", "title": "高可用底座", "description": "多活容灾架构保障核心服务全年平稳运行。" },
    { "icon": "02", "metric": "3.5x", "title": "智能推理加速", "description": "量化与动态批处理大幅降低响应延迟。", "highlight": true },
    { "icon": "03", "metric": "100%", "title": "企业级合规", "description": "全链路审计追踪与细粒度权限管控。" }
  ]
}
```

### 7.7 `metrics`（KPI 数据指标看板页）
```json
{
  "layout": "metrics",
  "eyebrow": "Q3 KPI",
  "title": "核心经营指标全面超预期",
  "metrics": [
    { "value": "¥4,820万", "label": "季度新增营收", "delta": "+46.5% YoY", "trend": "up", "detail": "企业级大客户贡献 68%" },
    { "value": "94.2%", "label": "年度续费率", "delta": "+6.1 pt", "trend": "up", "detail": "创历史新高" },
    { "value": "18 min", "label": "平均交付耗时", "delta": "-62%", "trend": "down", "detail": "自动化提效显著" }
  ],
  "insight": "高价值大客户留存与自动化降本共同推动毛利率提升 8.4 个百分点。"
}
```

### 7.8 `chart`（原生可编辑数据图表 + 洞察页）
`chartType` 支持 `"col"`（纵柱）、`"bar"`（横条）、`"line"`（折线）、`"area"`（面积）、`"pie"`（饼图）、`"doughnut"`（环形图）、`"radar"`（雷达图）：
```json
{
  "layout": "chart",
  "eyebrow": "DATA INSIGHT",
  "title": "各季度活跃客户与自动化任务增长趋势",
  "chartType": "col",
  "series": [
    { "name": "企业版", "labels": ["Q1", "Q2", "Q3", "Q4"], "values": [48, 76, 112, 158] },
    { "name": "团队版", "labels": ["Q1", "Q2", "Q3", "Q4"], "values": [32, 44, 58, 71] }
  ],
  "insights": [
    { "title": "企业版爆发", "text": "Q1 到 Q4 实现 3.3 倍增长，成为第一增长引擎。" },
    { "title": "可编辑原生图表", "text": "自动继承模板 chartPalette 色板，PowerPoint 内可直接改数。" }
  ]
}
```

### 7.9 `table`（精美高亮数据表格页）
```json
{
  "layout": "table",
  "eyebrow": "BENCHMARK",
  "title": "核心方案关键参数对照表",
  "headers": ["能力维度", "方案 A", "方案 B", "推荐方案 C"],
  "rows": [
    ["部署周期", "4 周", "2 周", "3 天"],
    ["年化成本", "¥60万", "¥45万", "¥28万"],
    ["Office 原生兼容", "部分", "良好", "100% 完整保留"]
  ],
  "highlightColumn": 3,
  "footnote": "数据来源：内部压测与试点部门 Q3 实测统计。"
}
```

### 7.10 `timeline`（横向时间轴/路线图页）
```json
{
  "layout": "timeline",
  "eyebrow": "ROADMAP",
  "title": "四阶段落地实施路线图",
  "steps": [
    { "period": "2026 Q1", "title": "规范建库", "description": "沉淀企业官方 .potx 模板库", "status": "done" },
    { "period": "2026 Q2", "title": "试点推广", "description": "研发与产品线率先接入自动化汇报", "status": "done" },
    { "period": "2026 Q3", "title": "全员普及", "description": "覆盖销售、市场与管理层周月报", "status": "active" },
    { "period": "2026 Q4", "title": "数据联动", "description": "对接 BI 数据源实现一键自动更新", "status": "upcoming" }
  ]
}
```

### 7.11 `process`（递进式流程/架构步骤页）
```json
{
  "layout": "process",
  "eyebrow": "ARCHITECTURE",
  "title": "端到端智能演示生产流水线",
  "steps": [
    { "step": "STEP 01", "title": "内容解析", "description": "提取旧文档与业务数据要点", "deliverable": "结构化大纲" },
    { "step": "STEP 02", "title": "母版匹配", "description": "加载对应 Office .potx 模板", "deliverable": "版式映射表" },
    { "step": "STEP 03", "title": "渲染合成", "description": "生成原生图表、表格与卡片", "deliverable": "标准 .pptx" },
    { "step": "STEP 04", "title": "体检交付", "description": "自动审计对比度与信息密度", "deliverable": "A+ 终稿" }
  ]
}
```

### 7.12 `comparison`（多方案决策对比矩阵页）
支持 `pros`/`cons` 模式或 `items: [{ label, value }]` 键值参数模式：
```json
{
  "layout": "comparison",
  "eyebrow": "DECISION",
  "title": "三种技术路线选型对比",
  "options": [
    { "name": "自研纯手绘", "subtitle": "无母版复用", "pros": ["灵活度高"], "cons": ["难以复用公司模板", "维护成本高"] },
    { "name": "OOXML 模板合成", "subtitle": "企业级推荐", "recommended": true, "badge": "★ 推荐方案", "pros": ["100% 保留企业 .potx 母版", "15 种高颜值组件", "原生可编辑图表"], "cons": ["首次需整理母版库"] },
    { "name": "纯截图导出", "subtitle": "只读演示", "pros": ["渲染固定"], "cons": ["PowerPoint 中无法二次编辑文字与图表"] }
  ]
}
```

### 7.13 `quote`（金句/愿景页）
```json
{
  "layout": "quote",
  "quote": "真正优秀的模板不是创意的枷锁，而是让每一次重要表达都自带专业设计底座的杠杆。",
  "author": "产品设计委员会",
  "role": "Brand Experience Team",
  "context": "2026 年度视觉体验白皮书"
}
```

### 7.14 `image_text`（图文混排页）
支持本地 PNG/JPEG 路径或 `data:image/...` Base64，自动按像素尺寸等比居中缩放防变形；未传图片时自动绘制优雅视觉占位框：
```json
{
  "layout": "image_text",
  "eyebrow": "PRODUCT DEMO",
  "title": "新一代可视化工作台界面一览",
  "imagePath": "./assets/dashboard.png",
  "imageCaption": "图 1：实时监控与一键导出界面",
  "imagePosition": "left",
  "heading": "极简操作，一目了然",
  "body": "重新设计的三栏信息架构将常用操作路径缩短至 2 次点击以内。",
  "bullets": ["实时响应延迟低于 80ms", "深浅双主题随系统自动切换", "支持快捷键批量操作"]
}
```

### 7.15 `closing`（行动号召/致谢封底页）
```json
{
  "layout": "closing",
  "title": "感谢聆听 · Q&A",
  "subtitle": "期待与各位进一步交流与共创",
  "takeaways": ["企业 .potx 模板已全面入库", "Q4 重点推进 BI 数据自动联动", "欢迎各团队申请试点接入"],
  "cta": "扫码或在内部平台申请开通使用权限",
  "contact": [
    { "label": "邮箱", "value": "ppt-studio@example.com" },
    { "label": "文档", "value": "docs/USER_MANUAL.md" }
  ]
}
```

---

## 8. 视觉美化原理与 Design Audit 设计体检

每次调用 `ppt_generate`、`ppt_template_preview` 或 `ppt_beautify_pptx` 时，内置的 **Design Audit 引擎**都会自动进行 5 个维度的专业体检并给出 0~100 分评级（`A+ / A / B+ / B / C / D`）：

1. **WCAG 2.1 色彩对比度检验**：
   - 自动计算“主正文/主背景”“次级正文/主背景”“主正文/卡片表面”“主色文字/主品牌色”的相对亮度对比度，确保达到 AA 标准（≥ 4.5:1）。
   - 在 `ppt_template_create` / `ppt_template_update` 中默认开启 `autoFixContrast: true`，自动修正对比度不足的文字色并反馈调整明细。
2. **结构完整性检验**：检查是否包含 `cover` 封面、`closing` 尾页，8 页以上是否合理安排 `agenda` 目录或 `section` 章节过渡页。
3. **单页信息密度检验（杜绝文字墙）**：统计每页中文字与英文词总量，超过 165 提示偏密、超过 230 触发高优先级警告并建议拆页。
4. **版式节奏多样性检验**：如果连续 3 页及以上重复相同内容版式（或全稿 6 页以上仅用 ≤ 2 种版式），主动提醒穿插 `cards`/`metrics`/`chart`/`two_column`/`timeline`/`quote`。
5. **中英文混排自适应字号防溢出**：基于中英字符视觉宽度（汉字 ~1.02em、大写 ~0.64em、小写 ~0.54em）结合文本框实际英寸宽高自动微调字号，让每一页在 PowerPoint 首次打开时即严丝合缝，避免文字重叠和出框。

---

## 9. 离线 HTML 交互式预览器使用指南

所有生成或美化任务默认都会在 `.pptx` 同目录输出一份**零外链、纯离线单文件 `.preview.html`**（例如 `report.pptx` 旁生成 `report.preview.html`）。双击即可用任意现代浏览器打开：

- **翻页控制**：点击顶部 `← 上一页` / `下一页 →`，或按键盘 `←` / `→` / `空格键`。
- **网格总览模式**：点击 `网格总览 (G)` 或按键盘 `G` 键，缩略图纵览全篇视觉节奏与色彩统一性，点击任意缩略图即可跳回该页放映。
- **演讲备注栏**：画布正下方实时显示当前页的演讲者备注与版式标识。
- **模板规范 & 设计体检抽屉**：点击 `模板规范 & 体检` 展开色板色卡（含 HEX）、字体、画布比例以及完整的 Design Audit 体检评分与改进建议清单。

---

## 10. 常见问题排查（FAQ）

### Q1：生成的 `.potx` 模板如何在 PowerPoint / WPS 中使用？
- **在 Windows / macOS 双击 `.potx`**：Microsoft PowerPoint 和 WPS Office 会自动将其作为模板**新建**一份演示文稿（不会覆盖原 `.potx`）。点击“开始 → 新建幻灯片”下拉箭头，即可看到并选用内置的全部 8 套中文命名版式；点击“视图 → 幻灯片母版”还可以继续微调母版细节。
- **在 Pi 中直接给 AI 使用**：只需存入模板库（或直接把 `.potx` 文件复制到 `~/.pi/agent/ppt-templates/` 或 `.pi/ppt-templates/`），执行 `/ppt-use <模板ID>` 即可让 AI 基于该 Office 模板持续产出统一风格的 PPT。

### Q2：导入公司现有的 `.potx` 后，AI 生成的 PPT 会覆盖公司原有的 Logo 或页脚吗？
**不会！** 当检测到模板属于外部原生导入（`sourceKind: "imported-office"`）时：
- 合成引擎会 100% 完整保留原始 `.potx` 中的 `slideMasters`、`slideLayouts`、`theme1.xml` 和 `ppt/media/*`（包括公司 Logo、背景图、水印与页脚）；
- 默认不叠加额外的冲突顶栏或冲突页脚，且自动把标题写入原模板 `slideLayout` 的原生 `<p:ph type="title"/>` 占位符中，内容组件自动约束在安全内容区内绘制。

### Q3：如果公司 `.potx` 里有某张特殊的自定义版式（比如第 5 号版式“产品发布双图页”），怎么指定让某一页用它？
先让 AI 调用 `ppt_template_get` 查看该模板的所有原生 Office 版式编号与名称，然后在 `ppt_generate` 对应那一页的 JSON 中加入：
```json
"officeLayout": "5"
```
或按名称关键词指定（如 `"officeLayout": "产品发布"`），合成器就会精准把该页绑定到对应的 `slideLayout5.xml`！

### Q4：为什么项目目录 `.pi/ppt-templates/` 里的模板没有显示出来？
Pi 对项目级资源实行安全信任机制。请确认已在 Pi 中授予当前项目信任（Project Trust）；如果是你个人通用模板，建议存储在全局目录 `~/.pi/agent/ppt-templates/`（任何项目始终可见）。

### Q5：如何确认中文字体在不同电脑上显示美观？
- Windows 默认已预装 `Microsoft YaHei`（微软雅黑），macOS 推荐使用 `PingFang SC`（苹方），跨平台团队可选 `Noto Sans SC` / `Source Han Sans SC`（思源黑体）。
- 可以在创建或更新模板时通过 `typography.headingFont` / `typography.bodyFont` 自由切换，该设置会直接写入 Office `theme1.xml` 的 `majorFont` 与 `minorFont` 东亚字体槽（`<a:ea>` 与 `<a:font script="Hans">`）。

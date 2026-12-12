# PI PPT Studio (`pi-ppt-studio`)

> 供 AI **创作、存储、导入、导出并使用真正 Microsoft Office PowerPoint 模板（`.potx`）** 来制作与美化 PPT 的 Pi 插件包。

[![Node.js](https://img.shields.io/badge/Node.js-%3E%3D22.19-339933)](#)
[![Pi Package](https://img.shields.io/badge/Pi-Extension%20%2B%20Skill%20%2B%20Prompts-2563EB)](#)
[![Office OOXML](https://img.shields.io/badge/Microsoft%20Office-.potx%20%2F%20.pptx%20Native-D24726)](#)

---

## 核心特性

### 1. 真正的 Microsoft Office 模板引擎（原生 `.potx` / OOXML）
不是简单的"画框上色脚本"，而是**货真价实的 Microsoft Office PowerPoint 模板系统**：
- **AI 创作标准 `.potx` 模板**：生成的每个模板均包含规范 `ppt/theme/theme1.xml`（12 主题色 + 中英文字体方案）、`ppt/slideMasters/slideMaster1.xml`（母版背景、品牌饰带、风格装饰、页脚占位符）以及 **8 套原生命名 `slideLayout`**（封面、章节过渡、标题与内容、双栏对比、数据与图表、自由美化画布、纯净画布、致谢封底）。在 **Microsoft PowerPoint / WPS Office** 中双击 `.potx` 即可直接新建演示文稿！
- **100% 零损耗导入外部企业 `.potx` / `.pptx`**：导入公司品牌模板或网上下载的 Office 模板时，完整保留原始母版、所有原生 `slideLayout`、企业 Logo、背景图、渐变与字体。
- **零配置拖入自动发现**：直接把任意 `.potx` 或 `.pptx` 文件放入 `~/.pi/agent/ppt-templates/`（全局）或 `.pi/ppt-templates/`（项目），无需任何配置，AI 立刻自动识别其主题色、字体与全部原生版式！
- **基于 `.potx` 真实合成 `.pptx`**：生成或美化 PPT 时，直接以目标 `.potx` 为底包，每页真实绑定原模板的原生 `slideLayout` 与 `<p:ph>` 占位符，完整继承母版背景、Logo 与主题，绝不破坏设计师心血。

### 2. 充分发挥模板威力，全面美化 PPT
- **6 套内置大师级预置模板**（全部通过 WCAG AA 对比度检验 + Microsoft PowerPoint 16.0 实测打开零警告）：
  - `executive-navy`（商务菁英 · 深海蓝金）
  - `aurora-tech`（极光科技 · 暗夜霓虹）
  - `editorial-warm`（人文杂志 · 暖砂陶红）
  - `jade-minimal`（青瓷极简 · 东方留白）
  - `vibrant-startup`（活力创投 · 电光紫橙）
  - `forest-esg`（森境自然 · 松绿米白）
- **15 种专业语义版式引擎**：`cover`、`agenda`、`section`、`content`（支持左侧高亮结论先行）、`two_column`、`cards`、`metrics`（KPI 看板+趋势徽章）、`chart`（**原生 OOXML 可编辑图表** + 右侧洞察卡）、`table`（斑马纹+高亮列/行）、`timeline`、`process`、`comparison`、`quote`、`image_text`（自动等比缩放嵌入 PNG/JPG）、`closing`。
- **现有旧 PPT 智能诊断与一键美化**：解析旧 `.pptx` 的全部文字、表格、图片与演讲备注，自动诊断"文字墙"和版式单调问题，支持一键套用 Office 模板重排美化，或交由 AI 深度重构再合成。
- **自动视觉设计体检（Design Audit）+ 离线 HTML 交互预览**：每次生成同步输出 0-100 分美学体检报告与单文件 `.preview.html`（支持键盘翻页、网格总览、SVG 图表与演讲备注）。

### 3. 完整的 Pi 插件原生体验
- **11 个专业 LLM 工具**：覆盖模板列表/检视/创作/导入/导出 `.potx`/更新/删除/样片预览、PPT 合成生成、旧 PPT 诊断与一键美化。
- **5 个交互式斜杠命令**：`/ppt-templates`（带 24-bit 终端色块预览的 TUI 模板浏览器）、`/ppt-use`、`/ppt-preview`、`/ppt-export`、`/ppt-help`。
- **1 个专家 Agent Skill**（`ppt-template-craft`）+ **3 个一键工作流 Prompt 模板**（`/ppt-create-template`、`/ppt-make`、`/ppt-beautify`）。

---

## 快速安装与上手

### 从 GitHub 安装
已安装 Pi 和 Git 的用户可直接执行：
```bash
pi install git:github.com/asus0827/pi-ppt-studio
```

### 从 npm 安装
如果 npm 源尚未收录该包，请使用上面的 GitHub 安装命令。
```bash
# 全局安装（所有项目可用）
pi install npm:pi-ppt-studio

# 或仅安装到当前项目（写入 .pi/settings.json）
pi install -l npm:pi-ppt-studio
```

### 临时试用（不写入配置）
```bash
pi -e git:github.com/asus0827/pi-ppt-studio
```

以上方式任选一种即可。Pi 会自动安装运行时依赖。

### 首次使用三步体验
启动 `pi` 后：
1. 输入 `/ppt-templates` 打开交互式 Office 模板浏览器，按 `↑/↓` 浏览 6 套预置模板，按 `Enter` 激活，按 `P` 生成样片，按 `E` 导出标准 `.potx` 文件。
2. 直接对 AI 说：
   - *"帮我创作一套新能源科技风格的 Office PPT 模板并存到全局库，再生成一份预览样片。"*
   - *"把 `./公司官方模板.potx` 导入模板库，并用它制作一份 10 页的 Q3 产品战略汇报。"*
   - *"帮我用 `executive-navy` 模板美化 `./旧汇报.pptx`，消除文字墙并保留备注。"*
3. 查看详细中文手册：**[`docs/USER_MANUAL.md`](./docs/USER_MANUAL.md)**

---

## 项目目录结构

```text
pi-ppt-studio/
├── package.json                        # Pi 包清单与运行时依赖（仅 jszip、pptxgenjs）
├── CHANGELOG.md                        # 版本更新日志
├── README.md                           # 项目简介与快速上手
├── docs/
│   └── USER_MANUAL.md                  # 详尽中文《详细使用说明书》
├── extensions/
│   ├── index.ts                        # Pi 扩展主入口（11 个工具 + 5 个斜杠命令 + 状态栏）
│   └── ui/
│       └── template-browser.ts         # /ppt-templates 交互式 TUI 模板浏览器组件
├── src/
│   ├── types.ts                        # Office 模板、15 种版式与体检报告类型定义
│   ├── ooxml/
│   │   ├── xml-utils.ts                # OOXML Content_Types、Rels、EMU 与 XML 转义工具
│   │   ├── ooxml-template-parser.ts    # .potx / .pptx 母版、版式、占位符与主题解析器
│   │   ├── potx-builder.ts             # 标准 Microsoft Office .potx 生成器（8 套原生版式）
│   │   ├── ooxml-chart.ts              # 原生 DrawingML 可编辑图表 XML 生成器
│   │   └── template-composer.ts        # 核心合成引擎：基于真实 .potx 合成高颜值 .pptx
│   ├── presets/index.ts                # 6 套内置大师级模板配置
│   ├── store/template-store.ts         # 双作用域模板库（内置 + 全局 + 项目 + 裸 .potx 发现）
│   ├── audit/design-audit.ts           # WCAG 对比度与版式/密度视觉体检引擎
│   ├── renderer/
│   │   ├── pptx-renderer.ts            # 统一 PPTX 渲染入口
│   │   ├── html-preview.ts             # 离线交互式 HTML 幻灯片与设计规范预览器
│   │   └── sample-deck.ts              # 13 页全版式模板展示样片生成器
│   ├── pptx/
│   │   ├── pptx-inspector.ts           # 现有 .pptx/.potx 内容提取与痛点诊断
│   │   └── pptx-beautifier.ts          # 现有 .pptx 一键套用 Office 模板美化器
│   └── utils/
│       ├── color.ts                    # WCAG 对比度计算、色板自动补全与对比度修复
│       └── text.ts                     # 中英混排宽度估算与自适应字号算法
├── skills/
│   └── ppt-template-craft/SKILL.md     # AI 演示设计与 Office 模板创作专家技能
├── prompts/
│   ├── ppt-create-template.md          # /ppt-create-template 一键创作 Office 模板
│   ├── ppt-make.md                     # /ppt-make 一键策划并制作高颜值 PPT
│   └── ppt-beautify.md                 # /ppt-beautify 一键深度诊断并美化旧 PPT
├── scripts/
│   ├── typecheck.mjs                   # 跨平台 TypeScript 全量检查脚本
│   └── generate-showcase.ts            # 批量生成 6 套 .potx 与全版式展示样片
└── tests/
    └── ppt-studio.test.ts              # 完整单元测试与 OOXML 合规性集成测试
```

---

## 本地开发与验证命令

```bash
# 安装运行时依赖（跳过 host-provided peerDependencies）
npm install --omit=peer

# 静态类型检查（自动探测全局 Pi 类型，检查 src + extensions + tests）
npm run typecheck

# 运行全链路自动化测试（含 OOXML 完整性校验、外部带 Logo .potx 导入合成验证）
npm test

# 一键生成 6 套内置模板的真实 .potx 与 13 页展示样片到 showcase-output/
npm run demo
```

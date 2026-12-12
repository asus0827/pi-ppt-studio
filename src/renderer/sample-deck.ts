import type { DeckSpec, PptTemplate } from "../types.ts";

/**
 * Build a comprehensive 12-slide showcase deck that exercises the template's
 * full visual grammar, typography scale, chart palette, and layout variety.
 */
export function buildTemplateSampleDeck(template: PptTemplate): DeckSpec {
	return {
		metadata: {
			title: `${template.name} · 模板视觉样片集`,
			subject: `PPT Template Showcase (${template.id})`,
			author: template.author,
			company: "PI PPT Studio",
			footerText: template.chrome.footerText || `${template.name} · TEMPLATE SPECIMEN`,
		},
		slides: [
			{
				layout: "cover",
				badge: `${template.category.toUpperCase()} · ${template.palette.mode.toUpperCase()} THEME`,
				title: template.name,
				subtitle: template.description,
				highlights: [
					`主色 #${template.palette.primary}`,
					`装饰 ${template.visual.motif}`,
					`比例 ${template.canvas.ratio}`,
				],
				presenter: `模板 ID: ${template.id}`,
				organization: "PI PPT Studio",
				date: new Date().toISOString().slice(0, 10),
				notes: `这是模板 "${template.id}" 的自动视觉样片集，展示 12 种常用高频语义版式的实际排版效果。`,
			},
			{
				layout: "agenda",
				eyebrow: "TEMPLATE SHOWCASE",
				title: "样片目录：全场景语义版式一览",
				subtitle: `本模板定位：${template.designGuidance.tone}`,
				items: [
					{ number: "01", title: "信息架构与要点表达", description: "结论先行内容页、双栏对比与卡片网格", duration: "P03-P05" },
					{ number: "02", title: "数据可视化与商业洞察", description: "KPI 指标看板、原生图表与高亮数据表", duration: "P06-P08" },
					{ number: "03", title: "规划推演与决策对比", description: "横向路线时间轴、流程步骤与多方案对比", duration: "P09-P11" },
					{ number: "04", title: "观点升华与收尾号召", description: "高留白金句页与沉浸式致谢封底", duration: "P12-P13" },
				],
			},
			{
				layout: "section",
				sectionNumber: "01",
				title: "结构化表达与视觉层级",
				subtitle: "告别密密麻麻的白底黑字，用清晰容器与色彩锚点引导观众视线",
				takeaway: `推荐色彩配比：${template.designGuidance.colorUsageRule}`,
			},
			{
				layout: "content",
				eyebrow: "01 · CONTENT LAYOUT",
				title: "结论先行：核心摘要 + 结构化要点",
				subtitle: "适用于汇报核心论点、方法论或价值主张",
				lead: "好 PPT 的第一原则：让观众 3 秒抓住核心结论。",
				bullets: [
					{ title: "统一设计 Token", detail: "主辅点缀色明确分工，保持全篇视觉一致", tag: "色彩" },
					{ title: "WCAG 对比度守护", detail: "自动校验可读性，大屏与投影均清晰锐利", tag: "可读性" },
					{ title: "自适应字号排版", detail: "中英混排智能估宽，告别遮挡与溢出", tag: "引擎" },
					{ title: "自动母版与进度条", detail: "顶栏、眉标、页码徽章与底部进度自动同步", tag: "规范" },
				],
				callout: {
					label: "设计提示",
					text: "单页聚焦一个观点，每条要点控制在 1~2 行以内。",
				},
			},
			{
				layout: "two_column",
				eyebrow: "01 · TWO COLUMN",
				title: "美化前后对比：模板驱动的效率跃迁",
				left: {
					badge: "BEFORE",
					heading: "传统手工排版",
					bullets: [
						"白底黑字堆砌段落，难以聚焦重点",
						"配色随意拼接，对比度参差不齐",
						"全篇单一列表版式，节奏单调",
						"换风格需逐页手动调整字体颜色",
					],
					accent: "neutral",
				},
				right: {
					badge: "AFTER",
					heading: "模板智能美化",
					bullets: [
						"15 种语义版式自动匹配最优容器",
						"内置 WCAG 校验与图表色板联动",
						"前置视觉体检，拦截文字墙风险",
						"一键切换商务、科技或杂志主题",
					],
					accent: "accent",
				},
				bottomTakeaway: "将 80% 排版耗时交还给内容思考与叙事打磨。",
			},
			{
				layout: "cards",
				eyebrow: "01 · CARDS GRID",
				title: "模板三大核心支柱（3 列网格卡片示例）",
				subtitle: "适用于阐述产品特性、战略支柱、团队优势或核心模块",
				columns: 3,
				cards: [
					{
						icon: "01",
						metric: "15+",
						title: "丰富语义版式库",
						description: "覆盖封面、目录、KPI、原生图表、表格、时间轴、流程与对比矩阵，让每页恰如其分。",
					},
					{
						icon: "02",
						metric: "WCAG",
						title: "色彩与排版守护",
						description: "自动补全品牌色板并校验对比度，结合中英文宽度自适应字号，开箱即得精致细节。",
						highlight: true,
					},
					{
						icon: "03",
						metric: "100%",
						title: "原生可编辑 PPTX",
						description: "输出标准 PowerPoint 形状、表格与原生数据图表，同时附带离线 HTML 交互预览器。",
					},
				],
			},
			{
				layout: "metrics",
				eyebrow: "02 · KPI DASHBOARD",
				title: "核心业务指标看板",
				subtitle: "大号 KPI 数字配趋势徽章，适合成果汇报与路演",
				metrics: [
					{ value: "98.6%", label: "视觉规范一致性", delta: "+34%", trend: "up", detail: "全篇配色字体统一" },
					{ value: "10x", label: "制作提效倍数", delta: "4h → 20m", trend: "up", detail: "AI 策划一键成稿" },
					{ value: "4.9/5", label: "阅读清晰度", delta: "+1.4 pt", trend: "up", detail: "层级分明留白足" },
					{ value: "-68%", label: "返工修改率", delta: "显著下降", trend: "down", detail: "前置审计防拥挤" },
				],
				insight: "标准化模板显著缩短制作周期，同时全面抬升专业观感。",
			},
			{
				layout: "chart",
				eyebrow: "02 · NATIVE CHART + INSIGHTS",
				title: "季度增长趋势与核心洞察（原生可编辑图表）",
				subtitle: "图表色板自动绑定模板 chartPalette，支持在 PowerPoint 中双击编辑数据",
				chartType: "col",
				series: [
					{ name: "模板化产出", labels: ["Q1", "Q2", "Q3", "Q4"], values: [42, 68, 95, 134] },
					{ name: "传统手工", labels: ["Q1", "Q2", "Q3", "Q4"], values: [28, 32, 35, 39] },
				],
				insights: [
					{ title: "持续加速增长", text: "Q1 至 Q4 效率产出提升 3.2 倍，模板复用的复利效应在下半年集中释放。" },
					{ title: "色板自动协同", text: "柱体颜色、坐标轴文字与网格线自动适配深浅主题模式，告别手动调色。" },
					{ title: "63:34 黄金分栏", text: "左侧数据可视化 + 右侧结论提炼，让观众一眼读懂图表背后的商业含义。" },
				],
			},
			{
				layout: "table",
				eyebrow: "02 · DATA TABLE",
				title: "多维度方案数据对比表（Table 版式示例）",
				subtitle: "支持主色表头、斑马纹交替行、高亮推荐列与底部来源注释",
				headers: ["评估维度", "纯手写 PPT", "普通生成工具", "PI PPT Studio"],
				rows: [
					["品牌模板持久化复用", "手工复制母版", "不支持", "双作用域模板库"],
					["版式丰富度", "依赖个人经验", "2-3 种固定模板", "15 种语义版式"],
					["图表可编辑性", "手动插入", "多为静态截图", "原生可编辑图表"],
					["旧 PPT 诊断美化", "逐页重做", "不支持", "一键解析与重排"],
					["视觉质量体检", "肉眼检查", "无", "WCAG + 密度评分"],
				],
				highlightColumn: 3,
				footnote: "注：高亮列自动应用模板 accent 强调色调，清晰引导决策焦点。",
			},
			{
				layout: "timeline",
				eyebrow: "03 · ROADMAP TIMELINE",
				title: "四阶段演进路线图（Timeline 版式示例）",
				subtitle: "通过状态色区分已完成、进行中与下一阶段里程碑",
				steps: [
					{ period: "Phase 01", title: "创建或导入模板", description: "AI 设计品牌设计系统，或从现有 PPTX 自动抽取配色与字体。", status: "done" },
					{ period: "Phase 02", title: "双作用域存储", description: "保存到全局模板库跨项目复用，或存入项目仓库与团队共享。", status: "done" },
					{ period: "Phase 03", title: "语义化生成美化", description: "根据内容自动匹配 15 种专业版式，同步产出 PPTX 与 HTML 预览。", status: "active" },
					{ period: "Phase 04", title: "体检迭代精修", description: "结合设计审计报告与一键换肤能力，快速交付终稿。", status: "upcoming" },
				],
			},
			{
				layout: "comparison",
				eyebrow: "03 · DECISION MATRIX",
				title: "多方案决策对比矩阵",
				subtitle: "适用于技术选型、商业套餐对比或路径抉择",
				options: [
					{
						name: "基础方案 A",
						subtitle: "轻量起步",
						pros: ["零配置开箱即用", "适合内部同步"],
						cons: ["视觉个性化有限"],
					},
					{
						name: "模板驱动 B",
						subtitle: "效率与颜值兼得",
						recommended: true,
						badge: "★ 推荐方案",
						pros: ["品牌 Token 持久化", "15 种语义版式", "自带体检与预览"],
						cons: ["首次 2 分钟定风格"],
					},
					{
						name: "全定制方案 C",
						subtitle: "重磅发布会",
						pros: ["极致手工动效"],
						cons: ["周期长且难复用"],
					},
				],
			},
			{
				layout: "quote",
				quote: "好的模板不是束缚创造力的框架，而是让每一次表达都拥有设计师级审美底座的杠杆。",
				author: template.name,
				role: `Template ID: ${template.id}`,
				context: `适用场景：${template.designGuidance.idealFor.join(" · ")}`,
			},
			{
				layout: "closing",
				title: "感谢观看 · THANK YOU",
				subtitle: `模板 "${template.name}" 样片展示完毕，现在即可用它生成或美化你的 PPT`,
				takeaways: [
					`使用 /ppt-use ${template.id} 设为当前默认模板`,
					"调用 ppt_generate 从大纲一键生成精美演示",
					"调用 ppt_beautify_pptx 升级美化现有旧 PPT",
				],
				cta: "开始用此模板创作你的下一份高颜值演示",
				contact: [
					{ label: "插件", value: "pi-ppt-studio" },
					{ label: "模板 ID", value: template.id },
					{ label: "画布比例", value: template.canvas.ratio },
				],
			},
		],
	};
}

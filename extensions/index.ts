import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { StringEnum } from "@earendil-works/pi-ai";
import {
	CONFIG_DIR_NAME,
	DEFAULT_MAX_BYTES,
	DEFAULT_MAX_LINES,
	type ExtensionAPI,
	type ExtensionContext,
	formatSize,
	truncateHead,
	withFileMutationQueue,
} from "@earendil-works/pi-coding-agent";
import { type AutocompleteItem, Box, Text } from "@earendil-works/pi-tui";
import { Type } from "typebox";
import { auditDeckDesign, auditTemplateContrast } from "../src/audit/design-audit.ts";
import { parseOfficeTemplateBuffer } from "../src/ooxml/ooxml-template-parser.ts";
import { beautifyExistingPptx } from "../src/pptx/pptx-beautifier.ts";
import { inspectPptxFile } from "../src/pptx/pptx-inspector.ts";
import { writeHtmlPreview } from "../src/renderer/html-preview.ts";
import { renderDeckToPptx } from "../src/renderer/pptx-renderer.ts";
import { buildTemplateSampleDeck } from "../src/renderer/sample-deck.ts";
import { TemplateStore } from "../src/store/template-store.ts";
import {
	ALL_SLIDE_LAYOUTS,
	type DeckSpec,
	type PptTemplate,
	type SlideSpec,
	type StoredTemplateRecord,
} from "../src/types.ts";
import { ansiColorSwatch } from "../src/utils/color.ts";
import { resolveToolPath } from "../src/utils/text.ts";
import { type TemplateBrowserAction, TemplateBrowserComponent } from "./ui/template-browser.ts";

const DEFAULT_ACTIVE_TEMPLATE_ID = "executive-navy";
const STATE_ENTRY_TYPE = "ppt-studio-state";
const HELP_ENTRY_TYPE = "ppt-studio-help";

interface PptStudioState {
	activeTemplateId: string;
}

function typedEnum<const T extends readonly string[]>(values: T, options?: { description?: string }) {
	return Type.Unsafe<T[number]>(StringEnum(values, options));
}

const CategoryEnum = typedEnum([
	"business",
	"tech",
	"creative",
	"academic",
	"minimal",
	"pitch",
	"nature",
	"custom",
] as const);

const CanvasRatioEnum = typedEnum(["16:9", "16:10", "4:3"] as const);

const MotifEnum = typedEnum([
	"geometric-minimal",
	"tech-glow",
	"editorial-serif",
	"corporate-stripe",
	"organic-soft",
	"academic-clean",
] as const);

const CoverStyleEnum = typedEnum([
	"split-accent",
	"centered-hero",
	"editorial-band",
	"dark-gradient-hero",
	"minimal-frame",
] as const);

const SectionStyleEnum = typedEnum(["bold-primary", "split-number", "minimal-line", "dark-contrast"] as const);
const CardStyleEnum = typedEnum(["elevated", "bordered", "accent-top", "accent-left", "soft-fill"] as const);
const HeaderStyleEnum = typedEnum(["underline", "pill-eyebrow", "left-bar", "minimal"] as const);
const BulletStyleEnum = typedEnum(["accent-dot", "accent-bar", "numbered-badge", "check-badge"] as const);

const PalettePatchSchema = Type.Object({
	mode: Type.Optional(typedEnum(["light", "dark"] as const)),
	background: Type.Optional(Type.String({ description: "主背景 HEX（写入 Office theme1 lt1 及母版背景）" })),
	surface: Type.Optional(Type.String({ description: "卡片表面 HEX（写入 Office theme1 lt2）" })),
	surfaceAlt: Type.Optional(Type.String({ description: "次级表面/表格交替行 HEX" })),
	primary: Type.Optional(Type.String({ description: "主品牌色 HEX（写入 Office theme1 accent1）" })),
	secondary: Type.Optional(Type.String({ description: "辅助品牌色 HEX（写入 Office theme1 dk2/accent3）" })),
	accent: Type.Optional(Type.String({ description: "点缀高亮色 HEX（写入 Office theme1 accent2）" })),
	textPrimary: Type.Optional(Type.String({ description: "主文本色 HEX（写入 Office theme1 dk1）" })),
	textSecondary: Type.Optional(Type.String({ description: "次级正文色 HEX" })),
	textMuted: Type.Optional(Type.String({ description: "注释/页脚色 HEX" })),
	textOnPrimary: Type.Optional(Type.String({ description: "主色块上的文字色 HEX" })),
	border: Type.Optional(Type.String({ description: "边框分割线色 HEX" })),
	chartPalette: Type.Optional(Type.Array(Type.String(), { description: "数据图表色板（3-8 个 HEX）" })),
});

const TypographyPatchSchema = Type.Object({
	headingFont: Type.Optional(Type.String({ description: "标题字体（写入 Office theme1 majorFont）" })),
	bodyFont: Type.Optional(Type.String({ description: "正文字体（写入 Office theme1 minorFont）" })),
	monoFont: Type.Optional(Type.String({ description: "等宽/数据字体，如 Consolas" })),
	lineSpacing: Type.Optional(Type.Number({ description: "行距倍率（默认 1.28-1.34）" })),
});

const VisualPatchSchema = Type.Object({
	motif: Type.Optional(MotifEnum),
	coverStyle: Type.Optional(CoverStyleEnum),
	sectionStyle: Type.Optional(SectionStyleEnum),
	cardStyle: Type.Optional(CardStyleEnum),
	cardRadius: Type.Optional(Type.Number({ description: "卡片圆角（英寸，0~0.22）" })),
	useShadow: Type.Optional(Type.Boolean({ description: "是否启用柔和卡片阴影" })),
	headerStyle: Type.Optional(HeaderStyleEnum),
	bulletStyle: Type.Optional(BulletStyleEnum),
});

const ChromePatchSchema = Type.Object({
	showTopBar: Type.Optional(Type.Boolean({ description: "母版顶部双色品牌细条" })),
	showFooter: Type.Optional(Type.Boolean({ description: "母版底部统一页脚栏" })),
	footerText: Type.Optional(Type.String({ description: "母版默认页脚文案" })),
	showSlideNumber: Type.Optional(Type.Boolean({ description: "显示精致页码徽章" })),
	showProgressBar: Type.Optional(Type.Boolean({ description: "显示底端阅读进度条" })),
	showSectionEyebrow: Type.Optional(Type.Boolean({ description: "显示标题上方眉标" })),
	brandMark: Type.Optional(Type.String({ description: "可选右上角品牌文字标识" })),
});

const GuidancePatchSchema = Type.Object({
	tone: Type.Optional(Type.String({ description: "视觉与语气定位" })),
	idealFor: Type.Optional(Type.Array(Type.String(), { description: "适用场景列表" })),
	colorUsageRule: Type.Optional(Type.String({ description: "色彩分配原则" })),
	layoutRhythmTip: Type.Optional(Type.String({ description: "推荐版式节奏建议" })),
	maxBulletsPerSlide: Type.Optional(Type.Integer({ minimum: 2, maximum: 8 })),
});

const SlideObjectSchema = Type.Object(
	{
		layout: typedEnum(ALL_SLIDE_LAYOUTS, {
			description:
				"语义版式：cover|agenda|section|content|two_column|cards|metrics|chart|table|timeline|process|comparison|quote|image_text|closing",
		}),
		officeLayout: Type.Optional(
			Type.String({
				description:
					"可选：显式指定使用 .potx Office 模板中的某一个原生 slideLayout（可传编号如 '6'、文件名如 'slideLayout6.xml' 或名称关键词如 'Title Only' / '封面'）；留空则自动匹配最合适版式",
			}),
		),
		title: Type.Optional(Type.String({ description: "页面主标题（quote 版式可省略）" })),
		subtitle: Type.Optional(Type.String({ description: "副标题或核心摘要" })),
		eyebrow: Type.Optional(Type.String({ description: "标题上方小眉标" })),
		notes: Type.Optional(Type.String({ description: "演讲者备注（写入 PowerPoint 原生 notesSlide）" })),
		footerOverride: Type.Optional(Type.String({ description: "单页自定义页脚" })),
		backgroundOverride: Type.Optional(typedEnum(["default", "primary", "dark", "surface"] as const)),

		// cover
		badge: Type.Optional(Type.String()),
		presenter: Type.Optional(Type.String()),
		organization: Type.Optional(Type.String()),
		date: Type.Optional(Type.String()),
		highlights: Type.Optional(Type.Array(Type.String())),

		// agenda
		items: Type.Optional(
			Type.Array(
				Type.Object({
					number: Type.Optional(Type.String()),
					title: Type.String(),
					description: Type.Optional(Type.String()),
					duration: Type.Optional(Type.String()),
				}),
			),
		),

		// section
		sectionNumber: Type.Optional(Type.String()),
		takeaway: Type.Optional(Type.String()),

		// content
		lead: Type.Optional(Type.String({ description: "左侧高亮核心结论卡（结论先行）" })),
		bullets: Type.Optional(
			Type.Array(
				Type.Union([
					Type.String(),
					Type.Object({
						title: Type.String(),
						detail: Type.Optional(Type.String()),
						tag: Type.Optional(Type.String()),
					}),
				]),
			),
		),
		callout: Type.Optional(
			Type.Object({
				label: Type.Optional(Type.String()),
				text: Type.String(),
			}),
		),

		// two_column
		left: Type.Optional(
			Type.Object({
				heading: Type.String(),
				badge: Type.Optional(Type.String()),
				summary: Type.Optional(Type.String()),
				bullets: Type.Array(Type.String()),
				accent: Type.Optional(typedEnum(["primary", "secondary", "accent", "neutral"] as const)),
			}),
		),
		right: Type.Optional(
			Type.Object({
				heading: Type.String(),
				badge: Type.Optional(Type.String()),
				summary: Type.Optional(Type.String()),
				bullets: Type.Array(Type.String()),
				accent: Type.Optional(typedEnum(["primary", "secondary", "accent", "neutral"] as const)),
			}),
		),
		bottomTakeaway: Type.Optional(Type.String()),

		// cards
		columns: Type.Optional(Type.Union([Type.Literal(2), Type.Literal(3), Type.Literal(4)])),
		cards: Type.Optional(
			Type.Array(
				Type.Object({
					icon: Type.Optional(Type.String()),
					badge: Type.Optional(Type.String()),
					title: Type.String(),
					metric: Type.Optional(Type.String()),
					description: Type.String(),
					highlight: Type.Optional(Type.Boolean()),
				}),
			),
		),

		// metrics
		metrics: Type.Optional(
			Type.Array(
				Type.Object({
					value: Type.String(),
					label: Type.String(),
					delta: Type.Optional(Type.String()),
					trend: Type.Optional(typedEnum(["up", "down", "neutral"] as const)),
					detail: Type.Optional(Type.String()),
				}),
			),
		),
		insight: Type.Optional(Type.String()),

		// chart
		chartType: Type.Optional(typedEnum(["bar", "col", "line", "pie", "doughnut", "area", "radar"] as const)),
		series: Type.Optional(
			Type.Array(
				Type.Object({
					name: Type.String(),
					labels: Type.Array(Type.String()),
					values: Type.Array(Type.Number()),
				}),
			),
		),
		showLegend: Type.Optional(Type.Boolean()),
		showValue: Type.Optional(Type.Boolean()),
		insights: Type.Optional(
			Type.Array(
				Type.Object({
					title: Type.Optional(Type.String()),
					text: Type.String(),
				}),
			),
		),

		// table
		headers: Type.Optional(Type.Array(Type.String())),
		rows: Type.Optional(Type.Array(Type.Array(Type.String()))),
		highlightColumn: Type.Optional(Type.Integer({ minimum: 0 })),
		highlightRow: Type.Optional(Type.Integer({ minimum: 0 })),
		footnote: Type.Optional(Type.String()),

		// timeline & process
		steps: Type.Optional(
			Type.Array(
				Type.Object({
					period: Type.Optional(Type.String()),
					step: Type.Optional(Type.String()),
					title: Type.String(),
					description: Type.String(),
					status: Type.Optional(typedEnum(["done", "active", "upcoming"] as const)),
					deliverable: Type.Optional(Type.String()),
				}),
			),
		),

		// comparison
		options: Type.Optional(
			Type.Array(
				Type.Object({
					name: Type.String(),
					subtitle: Type.Optional(Type.String()),
					recommended: Type.Optional(Type.Boolean()),
					badge: Type.Optional(Type.String()),
					pros: Type.Optional(Type.Array(Type.String())),
					cons: Type.Optional(Type.Array(Type.String())),
					items: Type.Optional(
						Type.Array(
							Type.Object({
								label: Type.String(),
								value: Type.String(),
							}),
						),
					),
				}),
			),
		),

		// quote
		quote: Type.Optional(Type.String()),
		author: Type.Optional(Type.String()),
		role: Type.Optional(Type.String()),
		context: Type.Optional(Type.String()),

		// image_text
		imagePath: Type.Optional(Type.String()),
		imageCaption: Type.Optional(Type.String()),
		imagePosition: Type.Optional(typedEnum(["left", "right"] as const)),
		heading: Type.Optional(Type.String()),
		body: Type.Optional(Type.String()),

		// closing
		takeaways: Type.Optional(Type.Array(Type.String())),
		contact: Type.Optional(
			Type.Array(
				Type.Object({
					label: Type.String(),
					value: Type.String(),
				}),
			),
		),
		cta: Type.Optional(Type.String()),
	},
	{ additionalProperties: false },
);

function createStore(ctx: ExtensionContext): TemplateStore {
	return new TemplateStore({
		cwd: ctx.cwd,
		configDirName: CONFIG_DIR_NAME,
		projectTrusted: ctx.isProjectTrusted(),
	});
}

function truncateToolText(text: string): string {
	const t = truncateHead(text, { maxLines: DEFAULT_MAX_LINES, maxBytes: DEFAULT_MAX_BYTES });
	if (!t.truncated) return t.content;
	return `${t.content}\n\n[输出已截断：显示 ${t.outputLines}/${t.totalLines} 行 (${formatSize(t.outputBytes)}/${formatSize(t.totalBytes)})]`;
}

function normalizeSlideInput(raw: Record<string, unknown>): SlideSpec {
	const layout = String(raw.layout ?? "content") as SlideSpec["layout"];
	const s = { ...raw, layout } as Record<string, unknown>;

	switch (layout) {
		case "cover":
			s.title = s.title ?? "演示文稿";
			break;
		case "agenda":
			s.title = s.title ?? "目录";
			s.items = Array.isArray(s.items) ? s.items : [];
			break;
		case "section":
			s.title = s.title ?? "章节过渡";
			break;
		case "content":
			s.title = s.title ?? "核心要点";
			s.bullets = Array.isArray(s.bullets) ? s.bullets : [];
			break;
		case "two_column":
			s.title = s.title ?? "双栏对比";
			s.left = s.left ?? { heading: "维度一", bullets: [] };
			s.right = s.right ?? { heading: "维度二", bullets: [] };
			break;
		case "cards":
			s.title = s.title ?? "核心亮点";
			s.cards = Array.isArray(s.cards) ? s.cards : [];
			break;
		case "metrics":
			s.title = s.title ?? "核心指标";
			s.metrics = Array.isArray(s.metrics) ? s.metrics : [];
			break;
		case "chart":
			s.title = s.title ?? "数据可视化";
			s.chartType = s.chartType ?? "col";
			s.series = Array.isArray(s.series) ? s.series : [];
			break;
		case "table":
			s.title = s.title ?? "数据对比表";
			s.headers = Array.isArray(s.headers) ? s.headers : ["项目", "说明"];
			s.rows = Array.isArray(s.rows) ? s.rows : [];
			break;
		case "timeline":
			s.title = s.title ?? "演进路线图";
			s.steps = Array.isArray(s.steps)
				? (s.steps as Array<Record<string, unknown>>).map((st, idx) => ({
						period: String(st.period ?? st.step ?? `Phase ${idx + 1}`),
						title: String(st.title ?? ""),
						description: String(st.description ?? ""),
						status: st.status ?? "upcoming",
					}))
				: [];
			break;
		case "process":
			s.title = s.title ?? "实施流程";
			s.steps = Array.isArray(s.steps) ? s.steps : [];
			break;
		case "comparison":
			s.title = s.title ?? "方案对比";
			s.options = Array.isArray(s.options) ? s.options : [];
			break;
		case "quote":
			s.quote = s.quote ?? s.title ?? "";
			break;
		case "image_text":
			s.title = s.title ?? "图文展示";
			break;
		case "closing":
			s.title = s.title ?? "感谢观看";
			break;
	}
	return s as unknown as SlideSpec;
}

function formatTemplateSummaryLine(rec: StoredTemplateRecord, activeId: string): string {
	const t = rec.template;
	const star = t.id === activeId ? " ★当前激活" : "";
	const kind =
		t.office?.sourceKind === "imported-office"
			? `原生外部 Office 模板 (${t.office.layoutCount}版式, ${t.office.mediaCount}媒体)`
			: `标准 Office .potx (${t.office?.layoutCount ?? 8}版式)`;
	return `- [${rec.scope}] ${t.id} — ${t.name} (${t.category}, ${t.palette.mode}, ${t.canvas.ratio}) [${kind}]${star}\n  主色 #${t.palette.primary} / 辅色 #${t.palette.secondary} / 点缀 #${t.palette.accent} | 适用：${t.designGuidance.idealFor.join("、")}`;
}

function formatTemplateDetailText(rec: StoredTemplateRecord): string {
	const t = rec.template;
	const contrast = auditTemplateContrast(t);
	const contrastLines = contrast
		.map(
			(c) =>
				`  - ${c.pair}: ${c.ratio}:1 (${c.passesAAA ? "AAA 优秀" : c.passesAA ? "AA 达标" : "偏低需注意"})`,
		)
		.join("\n");

	const officeLayoutsLines =
		t.office && t.office.layouts.length > 0
			? t.office.layouts
					.map((l) => {
						const phs =
							l.placeholders.length > 0
								? l.placeholders.map((ph) => `${ph.type}${ph.idx ? `#${ph.idx}` : ""}`).join(", ")
								: "自由画布(无占位框)";
						return `  - #${l.index} ${l.fileName} — "${l.name}" [type=${l.layoutType}] | 占位符: ${phs}`;
					})
					.join("\n")
			: "  - 标准 8 套原生 Office 版式（封面/章节/内容/双栏/数据/自由画布/空白/封底）";

	return [
		`# Office PPT 模板规范：${t.name} (${t.id})`,
		`- 作用域: ${rec.scope}`,
		rec.potxPath ? `- Office .potx 文件: ${rec.potxPath}` : `- Office .potx: 内置模板（可随时调用 ppt_template_export_potx 导出 .potx 文件）`,
		`- 来源类型: ${t.office?.sourceKind === "imported-office" ? `原生外部导入 (${t.office.originalFileName ?? "template.potx"})` : "标准 Office .potx 生成"}`,
		`- 分类与标签: ${t.category} | ${t.tags.join(", ")}`,
		`- 简介: ${t.description}`,
		`- 画布: ${t.canvas.ratio} (${t.canvas.width}" × ${t.canvas.height}")`,
		"",
		`## 原生 Office 幻灯片版式清单 (${t.office?.layoutCount ?? 8} 套，可用 officeLayout 显式指定)`,
		officeLayoutsLines,
		"",
		`## Office Theme 色彩系统 (${t.palette.mode})`,
		`- background: #${t.palette.background} | surface: #${t.palette.surface} | surfaceAlt: #${t.palette.surfaceAlt}`,
		`- primary (accent1): #${t.palette.primary} | secondary (dk2/accent3): #${t.palette.secondary} | accent (accent2): #${t.palette.accent}`,
		`- textPrimary (dk1): #${t.palette.textPrimary} | textSecondary: #${t.palette.textSecondary} | textMuted: #${t.palette.textMuted} | textOnPrimary: #${t.palette.textOnPrimary}`,
		`- border: #${t.palette.border}`,
		`- chartPalette: ${t.palette.chartPalette.map((c) => `#${c}`).join(", ")}`,
		"",
		`## WCAG 对比度检测`,
		contrastLines,
		"",
		`## 排版与视觉装饰`,
		`- 字体: majorFont(标题)=${t.typography.headingFont}, minorFont(正文)=${t.typography.bodyFont}, 等宽=${t.typography.monoFont}, 行距=${t.typography.lineSpacing}`,
		`- 视觉语言: motif=${t.visual.motif}, cover=${t.visual.coverStyle}, section=${t.visual.sectionStyle}, card=${t.visual.cardStyle} (r=${t.visual.cardRadius}), header=${t.visual.headerStyle}, bullet=${t.visual.bulletStyle}`,
		"",
		`## AI 使用设计建议`,
		`- 调性: ${t.designGuidance.tone}`,
		`- 适用场景: ${t.designGuidance.idealFor.join("、")}`,
		`- 配色原则: ${t.designGuidance.colorUsageRule}`,
		`- 版式节奏: ${t.designGuidance.layoutRhythmTip}`,
		`- 单页建议要点上限: ${t.designGuidance.maxBulletsPerSlide} 条`,
	].join("\n");
}

export default function pptStudioExtension(pi: ExtensionAPI) {
	let activeTemplateId = DEFAULT_ACTIVE_TEMPLATE_ID;
	let activeTemplateCache: PptTemplate | undefined;

	async function syncActiveTemplate(ctx: ExtensionContext, nextId?: string, persist = false): Promise<PptTemplate | undefined> {
		const store = createStore(ctx);
		if (nextId) {
			activeTemplateId = nextId;
			if (persist) {
				pi.appendEntry<PptStudioState>(STATE_ENTRY_TYPE, { activeTemplateId });
			}
		}

		const rec = (await store.get(activeTemplateId)) ?? (await store.get(DEFAULT_ACTIVE_TEMPLATE_ID));
		if (rec) {
			activeTemplateId = rec.template.id;
			activeTemplateCache = rec.template;
			if (ctx.hasUI) {
				const tag = rec.template.office?.sourceKind === "imported-office" ? "POTX" : "模板";
				ctx.ui.setStatus("ppt-studio", `Office ${tag}: ${rec.template.name} (${rec.template.id})`);
			}
		}
		return activeTemplateCache;
	}

	async function reconstructState(ctx: ExtensionContext): Promise<void> {
		activeTemplateId = DEFAULT_ACTIVE_TEMPLATE_ID;
		for (const entry of ctx.sessionManager.getBranch()) {
			if (entry.type === "custom" && entry.customType === STATE_ENTRY_TYPE) {
				const data = entry.data as PptStudioState | undefined;
				if (data?.activeTemplateId) activeTemplateId = data.activeTemplateId;
			}
		}
		await syncActiveTemplate(ctx);
	}

	pi.on("session_start", async (_event, ctx) => {
		await reconstructState(ctx);
	});

	pi.on("session_tree", async (_event, ctx) => {
		await reconstructState(ctx);
	});

	pi.on("before_agent_start", async (event, ctx) => {
		const tpl = activeTemplateCache ?? (await syncActiveTemplate(ctx));
		if (!tpl) return;
		const kind = tpl.office?.sourceKind === "imported-office" ? "imported native Office .potx" : "standard Office .potx";
		event.systemPromptOptions.sections.ppt_studio = [
			`Active Office PPT template: "${tpl.name}" (id: ${tpl.id}, type: ${kind}, mode: ${tpl.palette.mode}, layouts: ${tpl.office?.layoutCount ?? 8}, primary: #${tpl.palette.primary}, accent: #${tpl.palette.accent}).`,
			`Ideal for: ${tpl.designGuidance.idealFor.join(", ")}.`,
			`All stored templates are genuine Microsoft Office .potx templates (with slideMasters, slideLayouts, theme1.xml, and preserved media/logos). Use ppt_template_* tools to create/import/export .potx templates, and ppt_generate / ppt_beautify_pptx to compose decks directly onto the .potx template using varied semantic layouts (${ALL_SLIDE_LAYOUTS.join(", ")}).`,
		].join("\n");
	});

	pi.registerEntryRenderer(HELP_ENTRY_TYPE, (entry, _options, theme) => {
		const data = (entry.data ?? {}) as { activeId?: string; activeName?: string };
		const box = new Box(1, 1, (text) => theme.bg("customMessageBg", text));
		const lines = [
			theme.bold(theme.fg("accent", "PPT Studio for Pi · Office (.potx) 模板引擎速查")),
			theme.fg("muted", `当前激活 Office 模板: ${data.activeName ?? activeTemplateId} (${data.activeId ?? activeTemplateId})`),
			"",
			`${theme.fg("accent", "/ppt-templates")}            打开交互式 Office 模板库（查看色板/版式、激活、预览、按 E 导出 .potx、删除）`,
			`${theme.fg("accent", "/ppt-use <template-id>")}    切换当前会话默认使用的 Office .potx 模板`,
			`${theme.fg("accent", "/ppt-preview [id]")}         基于该 Office 模板生成全版式展示样片 (.pptx + .preview.html)`,
			`${theme.fg("accent", "/ppt-export <id> [path]")}   导出标准 Microsoft Office .potx 模板文件（PowerPoint/WPS 可直接双击使用）`,
			`${theme.fg("accent", "/ppt-create-template ...")}  引导 AI 创作并保存一套全新的原生 Office .potx 模板`,
			`${theme.fg("accent", "/ppt-make ...")}             基于 Office 模板从零策划并制作精美演示文稿`,
			`${theme.fg("accent", "/ppt-beautify <路径>")}      深度诊断旧 PPT 并套用 Office 模板全面重塑美化`,
			"",
			theme.fg("dim", "零配置导入：直接把任意 .potx/.pptx 放入 ~/.pi/agent/ppt-templates/ 或 .pi/ppt-templates/ 即可自动发现！"),
		];
		box.addChild(new Text(lines.join("\n"), 0, 0));
		return box;
	});

	/* ============================================================================
	 * 11 LLM Tools (True Office .potx Lifecycle: Create / Import / Export / Store / Use / Beautify)
	 * ========================================================================== */

	// 1. ppt_template_list
	pi.registerTool({
		name: "ppt_template_list",
		label: "List Office PPT Templates",
		description:
			"列出模板库中所有可用的 Office PPT 模板（.potx）：包含 6 套内置大师模板、用户全局模板库、项目本地模板库，以及直接放入目录中的外部 .potx/.pptx 文件。",
		promptSnippet: "List and search built-in, global, and project Office .potx PPT templates",
		promptGuidelines: [
			"Use ppt_template_list before creating or generating presentations to discover stored Office .potx templates.",
		],
		annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
		parameters: Type.Object({
			scope: Type.Optional(typedEnum(["all", "builtin", "global", "project"] as const)),
			category: Type.Optional(CategoryEnum),
			mode: Type.Optional(typedEnum(["light", "dark"] as const)),
			query: Type.Optional(Type.String({ description: "关键词过滤（名称、标签、场景、原始文件名）" })),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const store = createStore(ctx);
			const list = await store.list({
				scope: params.scope,
				category: params.category,
				mode: params.mode,
				query: params.query,
			});

			const header = [
				`找到 ${list.length} 套 Office PPT 模板（当前激活：${activeTemplateId}）`,
				`全局 .potx 存储目录：${store.getGlobalDir()}`,
				`项目 .potx 存储目录：${store.getProjectDir()}`,
				"",
			].join("\n");

			const body =
				list.length > 0
					? list.map((rec) => formatTemplateSummaryLine(rec, activeTemplateId)).join("\n")
					: "未匹配到模板，可调用 ppt_template_create 创作新 .potx 模板，或 ppt_template_import 导入现有 .potx/.pptx 文件。";

			return {
				content: [{ type: "text", text: truncateToolText(header + body) }],
				details: {
					count: list.length,
					activeTemplateId,
					templates: list.map((r) => ({
						id: r.template.id,
						name: r.template.name,
						scope: r.scope,
						sourceKind: r.template.office?.sourceKind ?? "generated-potx",
						layoutCount: r.template.office?.layoutCount ?? 8,
						primary: r.template.palette.primary,
						accent: r.template.palette.accent,
					})),
				},
			};
		},
		renderCall(args, theme) {
			const filters = [args.scope, args.category, args.mode, args.query ? `"${args.query}"` : undefined]
				.filter(Boolean)
				.join(" ");
			return new Text(
				theme.fg("toolTitle", theme.bold("ppt_template_list")) + (filters ? ` ${theme.fg("muted", filters)}` : ""),
				0,
				0,
			);
		},
		renderResult(result, { expanded }, theme) {
			const details = result.details as
				| {
						count?: number;
						activeTemplateId?: string;
						templates?: Array<{
							id: string;
							name: string;
							scope: string;
							sourceKind: string;
							layoutCount: number;
							primary: string;
							accent: string;
						}>;
				  }
				| undefined;
			if (!details?.templates) {
				const t = result.content[0];
				return new Text(t?.type === "text" ? t.text : "", 0, 0);
			}
			const shown = expanded ? details.templates : details.templates.slice(0, 6);
			const lines = [
				theme.fg("success", `✓ 共 ${details.count} 套 Office 模板`) + theme.fg("dim", ` (当前: ${details.activeTemplateId})`),
			];
			for (const item of shown) {
				const sw = ansiColorSwatch(item.primary, "█") + ansiColorSwatch(item.accent, "█");
				const tag = item.sourceKind === "imported-office" ? "外部POTX" : `${item.layoutCount}版式`;
				const star = item.id === details.activeTemplateId ? theme.fg("success", " ★") : "";
				lines.push(
					`  ${sw} ${theme.fg("accent", item.id)} ${theme.fg("muted", item.name)} ${theme.fg("dim", `[${item.scope}·${tag}]`)}${star}`,
				);
			}
			if (!expanded && details.templates.length > 6) {
				lines.push(theme.fg("dim", `  ... 还有 ${details.templates.length - 6} 套模板`));
			}
			return new Text(lines.join("\n"), 0, 0);
		},
	});

	// 2. ppt_template_get
	pi.registerTool({
		name: "ppt_template_get",
		label: "Inspect Office PPT Template",
		description:
			"查看指定 Office PPT 模板（.potx）的完整规范：包含 .potx 路径、所有原生 Office Slide Layouts 版式名称与占位符清单、Theme 配色、字体和 WCAG 对比度检测。",
		promptSnippet: "Inspect native Office slideLayouts, placeholders, theme colors, and guidance of a .potx template",
		annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
		parameters: Type.Object({
			templateId: Type.Optional(Type.String({ description: "模板 ID；留空则返回当前会话激活模板" })),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const store = createStore(ctx);
			const targetId = params.templateId?.trim() || activeTemplateId;
			const rec = await store.get(targetId);
			if (!rec) {
				return {
					isError: true,
					content: [{ type: "text", text: `找不到模板 "${targetId}"。请调用 ppt_template_list 查看可用模板。` }],
					details: { error: "not_found", templateId: targetId },
				};
			}
			return {
				content: [{ type: "text", text: truncateToolText(formatTemplateDetailText(rec)) }],
				details: {
					templateId: rec.template.id,
					name: rec.template.name,
					scope: rec.scope,
					layoutCount: rec.template.office?.layoutCount ?? 8,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_template_get"))} ${theme.fg("accent", args.templateId ?? "(active)")}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as { templateId?: string; name?: string; scope?: string; layoutCount?: number; error?: string } | undefined;
			if (d?.error) return new Text(theme.fg("error", `✕ 找不到模板 ${d.templateId}`), 0, 0);
			return new Text(
				`${theme.fg("success", "✓ ")}${theme.fg("accent", d?.templateId ?? "")}${theme.fg("muted", ` — ${d?.name ?? ""} [${d?.scope} · ${d?.layoutCount} 套原生 Office 版式]`)}`,
				0,
				0,
			);
		},
	});

	// 3. ppt_template_create
	pi.registerTool({
		name: "ppt_template_create",
		label: "Create Office .potx Template",
		description:
			"AI 创作并生成一套真正的 Microsoft Office PowerPoint 模板文件 (.potx)，内含标准 theme1.xml、slideMaster1.xml 母版与 8 套原生命名 slideLayout（封面/章节/内容/双栏/数据/自由画布/空白/封底），持久化存入全局或项目模板库，PowerPoint/WPS 可直接双击使用。",
		promptSnippet: "Create and save a genuine Microsoft Office .potx template with theme, slideMaster, and 8 slideLayouts",
		promptGuidelines: [
			"Use ppt_template_create when the user wants AI to design and store a brand-new Office .potx PowerPoint template.",
		],
		parameters: Type.Object({
			id: Type.Optional(Type.String({ description: "模板唯一 ID（英文 kebab-case）；留空自动生成" })),
			name: Type.String({ description: "模板名称，如 曜石金融 · 深邃黑金" }),
			description: Type.String({ description: "模板视觉定位与适用场景" }),
			category: Type.Optional(CategoryEnum),
			tags: Type.Optional(Type.Array(Type.String())),
			baseTemplateId: Type.Optional(Type.String({ description: "可选：基于现有模板派生继承" })),
			scope: Type.Optional(typedEnum(["global", "project"] as const, { description: "存储作用域：global（默认）或 project" })),
			canvasRatio: Type.Optional(CanvasRatioEnum),
			palette: Type.Optional(PalettePatchSchema),
			typography: Type.Optional(TypographyPatchSchema),
			visual: Type.Optional(VisualPatchSchema),
			chrome: Type.Optional(ChromePatchSchema),
			designGuidance: Type.Optional(GuidancePatchSchema),
			autoFixContrast: Type.Optional(Type.Boolean({ description: "自动修复不达标的 WCAG 对比度（默认 true）" })),
			setActive: Type.Optional(Type.Boolean({ description: "创建后立即设为当前会话激活模板（默认 true）" })),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const store = createStore(ctx);
			const targetScope = params.scope ?? "global";
			const lockKey = join(
				targetScope === "project" ? store.getProjectDir() : store.getGlobalDir(),
				params.id ?? params.name,
			);

			const { record, paletteAdjustments } = await withFileMutationQueue(lockKey, () =>
				store.create({
					id: params.id,
					name: params.name,
					description: params.description,
					category: params.category,
					tags: params.tags,
					baseTemplateId: params.baseTemplateId,
					scope: targetScope,
					canvasRatio: params.canvasRatio,
					palette: params.palette,
					typography: params.typography,
					visual: params.visual,
					chrome: params.chrome,
					designGuidance: params.designGuidance,
					autoFixContrast: params.autoFixContrast,
				}),
			);

			if (params.setActive ?? true) {
				await syncActiveTemplate(ctx, record.template.id, true);
			}

			const layoutsList = (record.template.office?.layouts ?? []).map((l) => `  - #${l.index} ${l.name} (${l.layoutType})`).join("\n");

			const text = [
				`已成功创作并保存标准 Microsoft Office 模板 (.potx)："${record.template.name}" (id: ${record.template.id})`,
				`- Office .potx 文件: ${record.potxPath}（可在 PowerPoint / WPS 直接双击新建演示文稿）`,
				`- 元数据清单: ${record.filePath}`,
				`- 作用域: ${record.scope}`,
				`- 主题配色: bg=#${record.template.palette.background}, primary=#${record.template.palette.primary}, secondary=#${record.template.palette.secondary}, accent=#${record.template.palette.accent}`,
				`- 内置原生 Office 版式 (${record.template.office?.layoutCount ?? 8} 套):\n${layoutsList}`,
				paletteAdjustments.length > 0 ? `\n自动对比度优化：\n${paletteAdjustments.map((a) => `  • ${a}`).join("\n")}` : "",
				`\n提示：可调用 ppt_template_preview 生成全版式样片预览，或调用 ppt_template_export_potx 导出 .potx 到任意路径。`,
			]
				.filter(Boolean)
				.join("\n");

			return {
				content: [{ type: "text", text }],
				details: {
					templateId: record.template.id,
					name: record.template.name,
					scope: record.scope,
					potxPath: record.potxPath,
					primary: record.template.palette.primary,
					accent: record.template.palette.accent,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_template_create"))} ${theme.fg("accent", args.name)}${args.scope ? theme.fg("dim", ` [${args.scope}]`) : ""}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as
				| { templateId?: string; name?: string; scope?: string; potxPath?: string; primary?: string; accent?: string }
				| undefined;
			if (!d?.templateId) return new Text(theme.fg("success", "✓ Office .potx 模板已创建"), 0, 0);
			const sw = d.primary && d.accent ? `${ansiColorSwatch(d.primary, "█")}${ansiColorSwatch(d.accent, "█")} ` : "";
			return new Text(
				`${theme.fg("success", "✓ 已生成 Office .potx ")}${sw}${theme.fg("accent", d.templateId)} ${theme.fg("muted", d.name ?? "")} ${theme.fg("dim", `[${d.scope}]`)}\n` +
					theme.fg("dim", `  ${d.potxPath ?? ""}`),
				0,
				0,
			);
		},
	});

	// 4. ppt_template_import (Imports genuine .potx or .pptx preserving 100% of masters, layouts, logos, backgrounds)
	pi.registerTool({
		name: "ppt_template_import",
		label: "Import Office Template (.potx/.pptx)",
		description:
			"导入现有的 Microsoft Office PowerPoint 模板 (.potx) 或示范演示文稿 (.pptx) 存入模板库：100% 完整保留原模板的母版、所有原生 slideLayout 版式、背景图、企业 Logo、媒体资源与 theme1 主题色/字体，供 AI 直接套用生成和美化 PPT。",
		promptSnippet: "Import an external Office .potx or .pptx template preserving all slideMasters, slideLayouts, logos, and themes",
		promptGuidelines: [
			"Use ppt_template_import whenever the user provides a company/downloaded .potx or .pptx Office template to store and reuse.",
		],
		parameters: Type.Object({
			sourcePath: Type.String({ description: "源 Office 模板文件路径（支持 .potx 或 .pptx）" }),
			id: Type.Optional(Type.String({ description: "存入模板库的 ID（留空自动生成）" })),
			name: Type.Optional(Type.String({ description: "模板展示名称（留空使用文件名）" })),
			description: Type.Optional(Type.String({ description: "模板说明" })),
			category: Type.Optional(CategoryEnum),
			tags: Type.Optional(Type.Array(Type.String())),
			scope: Type.Optional(typedEnum(["global", "project"] as const, { description: "存储作用域：global（默认）或 project" })),
			stripSampleSlides: Type.Optional(
				Type.Boolean({ description: "导入为纯净 .potx 时是否清除原文件里的示例幻灯片（仅留母版/版式/主题/Logo，默认 true）" }),
			),
			setActive: Type.Optional(Type.Boolean({ description: "导入后立即设为当前激活模板（默认 true）" })),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const store = createStore(ctx);
			const res = await store.importOfficeTemplate(params.sourcePath, {
				id: params.id,
				name: params.name,
				description: params.description,
				category: params.category,
				tags: params.tags,
				scope: params.scope,
				stripSampleSlides: params.stripSampleSlides,
			});

			if (params.setActive ?? true) {
				await syncActiveTemplate(ctx, res.record.template.id, true);
			}

			const office = res.record.template.office!;
			const layoutLines = office.layouts
				.map((l) => `  - #${l.index} ${l.fileName} — "${l.name}" [type=${l.layoutType}] (占位符: ${l.placeholders.map((p) => p.type).join(", ") || "无"})`)
				.join("\n");

			const text = [
				`已完整导入原生 Office 模板："${res.record.template.name}" (id: ${res.record.template.id})`,
				`- 存储为标准 .potx: ${res.record.potxPath}`,
				`- 完整保留资产: ${office.masterCount} 个母版、${office.layoutCount} 套原生版式、${office.mediaCount} 个图片/Logo 媒体资源（原示例页 ${res.sampleSlideCount} 页${params.stripSampleSlides ?? true ? "已清理为纯净模板" : "已保留"}）`,
				`- 提取主题配色: bg=#${res.record.template.palette.background}, primary=#${res.record.template.palette.primary}, secondary=#${res.record.template.palette.secondary}, accent=#${res.record.template.palette.accent}`,
				`- 提取主题字体: 标题=${res.record.template.typography.headingFont}, 正文=${res.record.template.typography.bodyFont}`,
				`- 可用原生 Office 版式清单:\n${layoutLines}`,
			].join("\n");

			return {
				content: [{ type: "text", text: truncateToolText(text) }],
				details: {
					templateId: res.record.template.id,
					name: res.record.template.name,
					potxPath: res.record.potxPath,
					layoutCount: office.layoutCount,
					mediaCount: office.mediaCount,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_template_import"))} ${theme.fg("dim", args.sourcePath)}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as { templateId?: string; name?: string; layoutCount?: number; mediaCount?: number } | undefined;
			return new Text(
				`${theme.fg("success", "✓ 已导入原生 Office 模板 ")}${theme.fg("accent", d?.templateId ?? "")} ${theme.fg("muted", `${d?.name ?? ""} (${d?.layoutCount ?? 0}版式 · ${d?.mediaCount ?? 0}媒体资源完整保留)`)}`,
				0,
				0,
			);
		},
	});

	// 5. ppt_template_export_potx
	pi.registerTool({
		name: "ppt_template_export_potx",
		label: "Export Office .potx File",
		description:
			"将模板库中的任意模板（含 6 套内置大师模板、AI 创作模板或导入模板）导出为独立的标准 Microsoft Office .potx 模板文件，可直接拖入或双击在 PowerPoint / WPS 中使用与分发。",
		promptSnippet: "Export any stored or built-in template as a standalone Microsoft Office .potx file",
		parameters: Type.Object({
			templateId: Type.Optional(Type.String({ description: "要导出的模板 ID；留空导出当前激活模板" })),
			outputPath: Type.String({ description: "导出 .potx 文件路径，如 ./templates/my-theme.potx" }),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const store = createStore(ctx);
			const targetId = params.templateId?.trim() || activeTemplateId;
			const resolvedOut = resolveToolPath(ctx.cwd, params.outputPath.endsWith(".potx") ? params.outputPath : `${params.outputPath}.potx`);

			const res = await withFileMutationQueue(resolvedOut, () => store.exportPotx(targetId, resolvedOut));

			return {
				content: [
					{
						type: "text",
						text: [
							`已导出标准 Microsoft Office 模板文件 (.potx)：${res.outputPath} (${formatSize(res.byteLength)})`,
							`- 来源模板: ${res.record.template.name} (${res.record.template.id})`,
							`- 包含原生 Office 版式: ${res.record.template.office?.layoutCount ?? 8} 套`,
							`- 使用方式: 在 Microsoft PowerPoint 或 WPS Office 中双击该 .potx 文件，即可直接基于此母版新建演示文稿。`,
						].join("\n"),
					},
				],
				details: {
					templateId: res.record.template.id,
					outputPath: res.outputPath,
					byteLength: res.byteLength,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_template_export_potx"))} ${theme.fg("accent", args.templateId ?? "(active)")} → ${theme.fg("dim", args.outputPath)}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as { outputPath?: string; byteLength?: number } | undefined;
			return new Text(
				`${theme.fg("success", "✓ 已导出 .potx ")}${theme.fg("dim", `${d?.outputPath ?? ""} (${formatSize(d?.byteLength ?? 0)})`)}`,
				0,
				0,
			);
		},
	});

	// 6. ppt_template_update
	pi.registerTool({
		name: "ppt_template_update",
		label: "Update Office PPT Template",
		description:
			"更新自定义模板的配色、字体、装饰风格、页眉页脚或元数据，并自动同步刷新对应的 .potx 文件（外部导入的企业模板会自动保护原 .potx 母版与 Logo 资产）。",
		promptSnippet: "Update an existing custom Office .potx template's design tokens or metadata",
		parameters: Type.Object({
			templateId: Type.String({ description: "要更新的自定义模板 ID" }),
			name: Type.Optional(Type.String()),
			description: Type.Optional(Type.String()),
			category: Type.Optional(CategoryEnum),
			tags: Type.Optional(Type.Array(Type.String())),
			canvasRatio: Type.Optional(CanvasRatioEnum),
			palette: Type.Optional(PalettePatchSchema),
			typography: Type.Optional(TypographyPatchSchema),
			visual: Type.Optional(VisualPatchSchema),
			chrome: Type.Optional(ChromePatchSchema),
			designGuidance: Type.Optional(GuidancePatchSchema),
			autoFixContrast: Type.Optional(Type.Boolean()),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const store = createStore(ctx);
			const existing = await store.get(params.templateId);
			if (!existing) {
				return {
					isError: true,
					content: [{ type: "text", text: `找不到模板 "${params.templateId}"。` }],
					details: { error: "not_found" },
				};
			}

			const lockPath = existing.potxPath ?? existing.filePath ?? join(store.getGlobalDir(), params.templateId);
			const { record, paletteAdjustments } = await withFileMutationQueue(lockPath, () =>
				store.update(params.templateId, {
					name: params.name,
					description: params.description,
					category: params.category,
					tags: params.tags,
					canvasRatio: params.canvasRatio,
					palette: params.palette,
					typography: params.typography,
					visual: params.visual,
					chrome: params.chrome,
					designGuidance: params.designGuidance,
					autoFixContrast: params.autoFixContrast,
				}),
			);

			if (activeTemplateId === record.template.id) {
				await syncActiveTemplate(ctx, record.template.id, false);
			}

			const text = [
				`已更新模板 "${record.template.name}" (${record.template.id}) -> v${record.template.version}`,
				`Office .potx 路径：${record.potxPath ?? "(未变化)"}`,
				paletteAdjustments.length > 0 ? `自动对比度优化：\n${paletteAdjustments.map((a) => `  • ${a}`).join("\n")}` : "",
			]
				.filter(Boolean)
				.join("\n");

			return {
				content: [{ type: "text", text }],
				details: { templateId: record.template.id, version: record.template.version },
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_template_update"))} ${theme.fg("accent", args.templateId)}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as { templateId?: string; version?: string; error?: string } | undefined;
			if (d?.error) return new Text(theme.fg("error", "✕ 更新失败"), 0, 0);
			return new Text(
				`${theme.fg("success", "✓ 已更新模板 ")}${theme.fg("accent", d?.templateId ?? "")} ${theme.fg("dim", `v${d?.version ?? ""}`)}`,
				0,
				0,
			);
		},
	});

	// 7. ppt_template_delete
	pi.registerTool({
		name: "ppt_template_delete",
		label: "Delete Office PPT Template",
		description: "删除自定义 Office PPT 模板及其 .potx 文件（内置模板受保护不可删除）。",
		promptSnippet: "Delete a custom Office .potx template from global or project storage",
		annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
		parameters: Type.Object({
			templateId: Type.String({ description: "要删除的自定义模板 ID" }),
			scope: Type.Optional(typedEnum(["global", "project"] as const)),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const store = createStore(ctx);
			const res = await store.delete(params.templateId, params.scope);
			if (activeTemplateId === params.templateId) {
				await syncActiveTemplate(ctx, DEFAULT_ACTIVE_TEMPLATE_ID, true);
			}
			return {
				content: [{ type: "text", text: `已删除 ${res.scope} Office 模板 "${params.templateId}"（路径：${res.deletedPath}）` }],
				details: { templateId: params.templateId, ...res },
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_template_delete"))} ${theme.fg("warning", args.templateId)}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as { templateId?: string; scope?: string } | undefined;
			return new Text(
				`${theme.fg("success", "✓ 已删除模板 ")}${theme.fg("muted", d?.templateId ?? "")} ${theme.fg("dim", `[${d?.scope ?? ""}]`)}`,
				0,
				0,
			);
		},
	});

	// 8. ppt_template_preview
	pi.registerTool({
		name: "ppt_template_preview",
		label: "Preview Office PPT Template",
		description:
			"基于目标 Office .potx 模板真实合成一套 13 页全版式展示样片（.pptx 原生文件 + 离线交互式 .preview.html 浏览器预览 + 设计体检报告），用于直观验收母版和版式美化效果。",
		promptSnippet: "Generate a full-layout sample .pptx and interactive HTML preview composed onto a .potx template",
		parameters: Type.Object({
			templateId: Type.Optional(Type.String({ description: "模板 ID；留空使用当前激活模板" })),
			outputDir: Type.Optional(Type.String({ description: "输出目录（默认当前目录下的 ppt-previews）" })),
			includePptx: Type.Optional(Type.Boolean({ description: "是否输出 .pptx 样片（默认 true）" })),
			includeHtml: Type.Optional(Type.Boolean({ description: "是否输出 .preview.html（默认 true）" })),
		}),
		async execute(_toolCallId, params, _signal, onUpdate, ctx) {
			const store = createStore(ctx);
			const targetId = params.templateId?.trim() || activeTemplateId;
			const { buffer: potxBuffer, record: rec } = await store.getPotxBuffer(targetId);

			onUpdate?.({
				content: [{ type: "text", text: `正在基于 Office 模板 "${rec.template.name}" 合成全版式样片...` }],
				details: { stage: "rendering" },
			});

			const outDir = resolveToolPath(ctx.cwd, params.outputDir ?? "ppt-previews");
			const sampleDeck = buildTemplateSampleDeck(rec.template);
			const audit = auditDeckDesign(sampleDeck, rec.template);

			let pptxPath: string | undefined;
			let byteLength = 0;
			if (params.includePptx ?? true) {
				const targetPptx = join(outDir, `${rec.template.id}-sample.pptx`);
				const rendered = await withFileMutationQueue(targetPptx, () =>
					renderDeckToPptx(sampleDeck, rec.template, {
						cwd: ctx.cwd,
						outputPath: targetPptx,
						potxBuffer,
					}),
				);
				pptxPath = rendered.outputPath;
				byteLength = rendered.byteLength;
			}

			let htmlPath: string | undefined;
			if (params.includeHtml ?? true) {
				const targetHtml = join(outDir, `${rec.template.id}-sample.preview.html`);
				htmlPath = await withFileMutationQueue(targetHtml, () =>
					writeHtmlPreview(sampleDeck, rec.template, targetHtml, audit),
				);
			}

			const summary = [
				`已基于 Office 模板 "${rec.template.name}" (${rec.template.id}) 合成全版式样片（共 ${sampleDeck.slides.length} 页）：`,
				pptxPath ? `- PPTX 样片: ${pptxPath} (${formatSize(byteLength)})` : "",
				htmlPath ? `- HTML 交互预览: ${htmlPath}` : "",
				`- 设计体检评分: ${audit.score} 分 (${audit.grade}) — ${audit.summary}`,
			]
				.filter(Boolean)
				.join("\n");

			return {
				content: [{ type: "text", text: summary }],
				details: {
					templateId: rec.template.id,
					pptxPath,
					htmlPath,
					slideCount: sampleDeck.slides.length,
					score: audit.score,
					grade: audit.grade,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_template_preview"))} ${theme.fg("accent", args.templateId ?? "(active)")}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as
				| { templateId?: string; pptxPath?: string; htmlPath?: string; score?: number; grade?: string }
				| undefined;
			if (!d?.templateId) return new Text(theme.fg("warning", "渲染中..."), 0, 0);
			const lines = [
				`${theme.fg("success", "✓ 样片已生成 ")}${theme.fg("accent", d.templateId)} ${theme.fg("muted", `(${d.score}分/${d.grade})`)}`,
			];
			if (d.pptxPath) lines.push(theme.fg("dim", `  PPTX: ${d.pptxPath}`));
			if (d.htmlPath) lines.push(theme.fg("dim", `  HTML: ${d.htmlPath}`));
			return new Text(lines.join("\n"), 0, 0);
		},
	});

	// 9. ppt_generate
	pi.registerTool({
		name: "ppt_generate",
		label: "Generate PPTX from Office Template",
		description:
			"直接以指定的 Office .potx 模板（或当前激活模板）为真实母版底包，将结构化幻灯片方案合成为高颜值原生 .pptx：每页自动绑定模板中的原生 slideLayout（也可通过 officeLayout 显式指定），完整继承母版背景、Logo、主题配色与字体，并在安全内容区渲染 15 种专业美化组件与原生可编辑图表。",
		promptSnippet: "Compose a polished multi-layout .pptx directly onto a stored Office .potx template",
		promptGuidelines: [
			"Use ppt_generate to compose .pptx decks onto a real Office .potx template. Vary semantic layouts across slides and optionally specify officeLayout when targeting a specific slideLayout from an imported corporate .potx.",
			"Keep each slide concise (<= 5 bullets or <= 150 words) and include speaker notes.",
		],
		parameters: Type.Object({
			outputPath: Type.String({ description: "输出 .pptx 文件路径，如 ./output/quarterly-report.pptx" }),
			templateId: Type.Optional(Type.String({ description: "使用的 Office 模板 ID；留空使用当前会话激活模板" })),
			title: Type.String({ description: "演示文稿标题" }),
			subject: Type.Optional(Type.String()),
			author: Type.Optional(Type.String()),
			company: Type.Optional(Type.String()),
			footerText: Type.Optional(Type.String()),
			brandMark: Type.Optional(Type.String()),
			slides: Type.Array(SlideObjectSchema, { minItems: 1, description: "结构化幻灯片列表（支持 15 种语义版式 + 可选 officeLayout）" }),
			generateHtmlPreview: Type.Optional(Type.Boolean({ description: "是否同步生成离线 .preview.html 预览（默认 true）" })),
		}),
		async execute(_toolCallId, params, _signal, onUpdate, ctx) {
			const store = createStore(ctx);
			const targetId = params.templateId?.trim() || activeTemplateId;
			let potxBuffer: Buffer;
			let rec: StoredTemplateRecord;
			try {
				const loaded = await store.getPotxBuffer(targetId);
				potxBuffer = loaded.buffer;
				rec = loaded.record;
			} catch {
				return {
					isError: true,
					content: [{ type: "text", text: `找不到 Office 模板 "${targetId}"。请调用 ppt_template_list 确认有效 ID。` }],
					details: { error: "template_not_found", templateId: targetId },
				};
			}

			const normalizedSlides = params.slides.map((s) => normalizeSlideInput(s as Record<string, unknown>));
			const deck: DeckSpec = {
				metadata: {
					title: params.title,
					subject: params.subject,
					author: params.author,
					company: params.company,
					footerText: params.footerText,
					brandMark: params.brandMark,
				},
				slides: normalizedSlides,
			};

			onUpdate?.({
				content: [{ type: "text", text: `正在基于 Office 模板 "${rec.template.name}" 合成 ${deck.slides.length} 页幻灯片...` }],
				details: { stage: "rendering", slideCount: deck.slides.length },
			});

			const resolvedOut = resolveToolPath(ctx.cwd, params.outputPath.endsWith(".pptx") ? params.outputPath : `${params.outputPath}.pptx`);
			const renderRes = await withFileMutationQueue(resolvedOut, () =>
				renderDeckToPptx(deck, rec.template, {
					cwd: ctx.cwd,
					outputPath: resolvedOut,
					potxBuffer,
				}),
			);

			const audit = auditDeckDesign(deck, rec.template);

			let previewHtmlPath: string | undefined;
			if (params.generateHtmlPreview ?? true) {
				const htmlTarget = resolvedOut.replace(/\.pptx$/i, ".preview.html");
				previewHtmlPath = await withFileMutationQueue(htmlTarget, () =>
					writeHtmlPreview(deck, rec.template, htmlTarget, audit),
				);
			}

			const layoutSummary = Object.entries(audit.layoutDistribution)
				.map(([k, v]) => `${k}×${v}`)
				.join(", ");

			const officeBindingSample = renderRes.usedOfficeLayouts
				.slice(0, 8)
				.map((u) => `  - P${String(u.slideNumber).padStart(2, "0")} [${u.semanticLayout}] -> ${u.officeLayoutFile} ("${u.officeLayoutName}")`)
				.join("\n");

			const notableFindings = audit.findings
				.filter((f) => f.severity === "error" || f.severity === "warning")
				.map((f) => `  - [${f.severity.toUpperCase()}] ${f.message}${f.suggestion ? ` → ${f.suggestion}` : ""}`)
				.join("\n");

			const text = [
				`已基于 Office 模板合成演示文稿：${renderRes.outputPath} (${formatSize(renderRes.byteLength)})`,
				`- 使用 Office 模板: ${rec.template.name} (${rec.template.id}) [${rec.template.office?.sourceKind === "imported-office" ? "原生外部 .potx 母版" : "标准 .potx 母版"}]`,
				`- 总页数: ${renderRes.slideCount} 页 | 语义版式: ${layoutSummary}`,
				`- 原生 Office 版式绑定（前 ${Math.min(8, renderRes.usedOfficeLayouts.length)} 页）:\n${officeBindingSample}`,
				previewHtmlPath ? `- HTML 交互预览: ${previewHtmlPath}` : "",
				`- 设计体检评分: ${audit.score} 分 (${audit.grade}) — ${audit.summary}`,
				notableFindings ? `\n可进一步优化的视觉建议：\n${notableFindings}` : "",
				renderRes.warnings.length > 0 ? `\n渲染提醒：\n${renderRes.warnings.map((w) => `  - ${w}`).join("\n")}` : "",
			]
				.filter(Boolean)
				.join("\n");

			return {
				content: [{ type: "text", text: truncateToolText(text) }],
				details: {
					outputPath: renderRes.outputPath,
					previewHtmlPath,
					templateId: rec.template.id,
					templateName: rec.template.name,
					slideCount: renderRes.slideCount,
					byteLength: renderRes.byteLength,
					score: audit.score,
					grade: audit.grade,
					layoutDistribution: audit.layoutDistribution,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_generate"))} ${theme.fg("accent", args.outputPath)} ${theme.fg("dim", `(${args.slides.length} slides${args.templateId ? `, tpl=${args.templateId}` : ""})`)}`,
				0,
				0,
			);
		},
		renderResult(result, { expanded, isPartial }, theme) {
			if (isPartial) return new Text(theme.fg("warning", "正在基于 Office .potx 合成 PPTX..."), 0, 0);
			const d = result.details as
				| {
						outputPath?: string;
						previewHtmlPath?: string;
						templateName?: string;
						slideCount?: number;
						byteLength?: number;
						score?: number;
						grade?: string;
						layoutDistribution?: Record<string, number>;
						error?: string;
				  }
				| undefined;
			if (d?.error) return new Text(theme.fg("error", `✕ 生成失败: ${d.error}`), 0, 0);
			if (!d?.outputPath) return new Text(theme.fg("success", "✓ 已生成 PPTX"), 0, 0);

			const lines = [
				`${theme.fg("success", "✓ 已合成 ")}${theme.fg("accent", `${d.slideCount} 页 PPTX`)} ${theme.fg("muted", `(${formatSize(d.byteLength ?? 0)} · Office模板 ${d.templateName} · 体检 ${d.score}分/${d.grade})`)}`,
				theme.fg("dim", `  PPTX: ${d.outputPath}`),
			];
			if (d.previewHtmlPath) lines.push(theme.fg("dim", `  HTML: ${d.previewHtmlPath}`));
			if (expanded && d.layoutDistribution) {
				const dist = Object.entries(d.layoutDistribution)
					.map(([k, v]) => `${k}×${v}`)
					.join(" · ");
				lines.push(theme.fg("muted", `  版式分布: ${dist}`));
			}
			return new Text(lines.join("\n"), 0, 0);
		},
	});

	// 10. ppt_inspect_pptx
	pi.registerTool({
		name: "ppt_inspect_pptx",
		label: "Inspect PPTX / POTX",
		description:
			"深度解析现有 .pptx 或 .potx 文件：提取 Office 母版与全部原生 slideLayout 版式结构、主题色与字体、逐页标题/段落/表格/图片/演讲备注，并输出美学诊断与重构建议。",
		promptSnippet: "Inspect an existing .pptx or .potx file for slide content, Office layouts, theme, notes, and diagnostics",
		promptGuidelines: [
			"Use ppt_inspect_pptx first when the user wants to inspect an Office .potx/.pptx or deeply beautify an existing presentation.",
		],
		annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
		parameters: Type.Object({
			pptxPath: Type.String({ description: "要解析的 .pptx 或 .potx 文件路径" }),
		}),
		async execute(_toolCallId, params, _signal, _onUpdate, ctx) {
			const resolved = resolveToolPath(ctx.cwd, params.pptxPath);
			const [report, rawBuf] = await Promise.all([inspectPptxFile(resolved), readFile(resolved)]);
			const parsedOffice = await parseOfficeTemplateBuffer(rawBuf, { sourceKind: "imported-office" });

			const themeInfo = report.theme
				? `主题 "${report.theme.name}" | majorFont=${report.theme.majorFont ?? "未知"} | minorFont=${report.theme.minorFont ?? "未知"} | 色彩=${Object.entries(report.theme.colors)
						.slice(0, 6)
						.map(([k, v]) => `${k}:#${v}`)
						.join(", ")}`
				: "未检测到独立主题 XML";

			const officeLayoutLines = parsedOffice.office.layouts
				.map((l) => `  - #${l.index} ${l.fileName} ("${l.name}", type=${l.layoutType}) | 占位符: ${l.placeholders.map((p) => p.type).join(", ") || "无"}`)
				.join("\n");

			const slideBlocks = report.slides.map((s) => {
				const lines = [
					`### 第 ${s.slideNumber} 页 [推荐版式: ${s.suggestedLayout}] (约 ${s.wordCount} 字/词, 图×${s.imageCount}, 表×${s.tables.length})`,
					`- 标题: ${s.title || "(无)"}`,
				];
				if (s.subtitle) lines.push(`- 副标题: ${s.subtitle}`);
				if (s.paragraphs.length > 0) lines.push(`- 正文段落:\n${s.paragraphs.map((p) => `    • ${p}`).join("\n")}`);
				if (s.tables.length > 0) {
					const tbl = s.tables[0];
					lines.push(`- 表格 (${tbl.rows.length}行×${tbl.headers.length}列): 表头=[${tbl.headers.join(" | ")}]`);
				}
				if (s.notes) lines.push(`- 备注: ${s.notes}`);
				if (s.issues.length > 0) lines.push(`- 诊断问题: ${s.issues.join("；")}`);
				return lines.join("\n");
			});

			const output = [
				`# Office PPT 深度解析报告：${report.filePath}`,
				`- 幻灯片数: ${report.slideCount} 页 | 画布: ${report.canvas.ratio} (${report.canvas.widthInches}" × ${report.canvas.heightInches}")`,
				`- Office 母版结构: ${parsedOffice.office.masterCount} 个母版、${parsedOffice.office.layoutCount} 套原生版式、${parsedOffice.office.mediaCount} 个媒体文件`,
				`- ${themeInfo}`,
				parsedOffice.office.layouts.length > 0 ? `\n## 内含原生 Office 版式\n${officeLayoutLines}` : "",
				report.overallIssues.length > 0 ? `\n## 整体痛点\n${report.overallIssues.map((i) => `- ${i}`).join("\n")}` : "",
				report.beautifyRecommendations.length > 0
					? `\n## 美化建议\n${report.beautifyRecommendations.map((r) => `- ${r}`).join("\n")}`
					: "",
				"",
				...slideBlocks,
			]
				.filter(Boolean)
				.join("\n");

			return {
				content: [{ type: "text", text: truncateToolText(output) }],
				details: {
					filePath: report.filePath,
					slideCount: report.slideCount,
					layoutCount: parsedOffice.office.layoutCount,
					ratio: report.canvas.ratio,
					issueCount: report.overallIssues.length,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(`${theme.fg("toolTitle", theme.bold("ppt_inspect_pptx"))} ${theme.fg("dim", args.pptxPath)}`, 0, 0);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as { slideCount?: number; layoutCount?: number; ratio?: string; issueCount?: number } | undefined;
			return new Text(
				`${theme.fg("success", "✓ 已解析 ")}${theme.fg("muted", `(${d?.slideCount ?? 0} 页 · ${d?.layoutCount ?? 0} 套母版版式 · ${d?.ratio ?? ""} · ${d?.issueCount ?? 0} 项整体优化点)`)}`,
				0,
				0,
			);
		},
	});

	// 11. ppt_beautify_pptx
	pi.registerTool({
		name: "ppt_beautify_pptx",
		label: "Beautify PPTX with Office Template",
		description:
			"一键将现有 .pptx 演示文稿直接注入并套用到指定的 Office .potx 模板进行全面美化：保留目标 Office 模板全部母版/Logo/背景/版式，自动识别并升级每页语义版式、拆分拥挤文字墙、保留原图片与演讲备注，输出全新美化版 .pptx 及交互预览。",
		promptSnippet: "Restyle and beautify an existing .pptx directly onto a stored Office .potx template",
		promptGuidelines: [
			"Use ppt_beautify_pptx for fast one-step Office template restyling of an existing .pptx, or combine ppt_inspect_pptx + ppt_generate for deep content rewriting.",
		],
		parameters: Type.Object({
			sourcePath: Type.String({ description: "原 .pptx 文件路径" }),
			outputPath: Type.String({ description: "美化后的输出 .pptx 文件路径" }),
			templateId: Type.Optional(Type.String({ description: "目标 Office 模板 ID；留空使用当前激活模板" })),
			preserveImages: Type.Optional(Type.Boolean({ description: "是否提取并保留原 PPT 嵌入图片（默认 true）" })),
			autoSplitDenseSlides: Type.Optional(Type.Boolean({ description: "是否自动拆分超过 6 条要点的文字墙页面（默认 true）" })),
			generateHtmlPreview: Type.Optional(Type.Boolean({ description: "是否同步生成 .preview.html（默认 true）" })),
			footerText: Type.Optional(Type.String({ description: "可选自定义页脚文案" })),
		}),
		async execute(_toolCallId, params, _signal, onUpdate, ctx) {
			const store = createStore(ctx);
			const targetId = params.templateId?.trim() || activeTemplateId;
			let potxBuffer: Buffer;
			let rec: StoredTemplateRecord;
			try {
				const loaded = await store.getPotxBuffer(targetId);
				potxBuffer = loaded.buffer;
				rec = loaded.record;
			} catch {
				return {
					isError: true,
					content: [{ type: "text", text: `找不到 Office 模板 "${targetId}"。` }],
					details: { error: "template_not_found" },
				};
			}

			onUpdate?.({
				content: [{ type: "text", text: `正在基于 Office 模板 "${rec.template.name}" 重塑美化 PPT...` }],
				details: { stage: "beautifying" },
			});

			const resolvedSource = resolveToolPath(ctx.cwd, params.sourcePath);
			const resolvedOut = resolveToolPath(
				ctx.cwd,
				params.outputPath.endsWith(".pptx") ? params.outputPath : `${params.outputPath}.pptx`,
			);

			const res = await withFileMutationQueue(resolvedOut, () =>
				beautifyExistingPptx({
					cwd: ctx.cwd,
					sourcePath: resolvedSource,
					outputPath: resolvedOut,
					template: rec.template,
					potxBuffer,
					preserveImages: params.preserveImages,
					autoSplitDenseSlides: params.autoSplitDenseSlides,
					generateHtmlPreview: params.generateHtmlPreview,
					footerText: params.footerText,
				}),
			);

			const layoutStr = Object.entries(res.layoutSummary)
				.map(([k, v]) => `${k}×${v}`)
				.join(", ");

			const text = [
				`已完成基于 Office 模板的 PPT 美化升级：`,
				`- 原文件: ${res.sourcePath} (${res.originalSlideCount} 页)`,
				`- 美化后: ${res.outputPath} (${res.beautifiedSlideCount} 页, ${formatSize(res.byteLength)})`,
				`- 套用 Office 模板: ${rec.template.name} (${rec.template.id})`,
				`- 智能版式映射: ${layoutStr}`,
				res.previewHtmlPath ? `- HTML 交互预览: ${res.previewHtmlPath}` : "",
				`- 美化后设计体检: ${res.audit.score} 分 (${res.audit.grade}) — ${res.audit.summary}`,
			]
				.filter(Boolean)
				.join("\n");

			return {
				content: [{ type: "text", text }],
				details: {
					outputPath: res.outputPath,
					previewHtmlPath: res.previewHtmlPath,
					templateName: rec.template.name,
					originalSlideCount: res.originalSlideCount,
					beautifiedSlideCount: res.beautifiedSlideCount,
					score: res.audit.score,
					grade: res.audit.grade,
				},
			};
		},
		renderCall(args, theme) {
			return new Text(
				`${theme.fg("toolTitle", theme.bold("ppt_beautify_pptx"))} ${theme.fg("dim", args.sourcePath)} ${theme.fg("accent", "→")} ${theme.fg("accent", args.outputPath)}`,
				0,
				0,
			);
		},
		renderResult(result, _opts, theme) {
			const d = result.details as
				| {
						outputPath?: string;
						previewHtmlPath?: string;
						templateName?: string;
						originalSlideCount?: number;
						beautifiedSlideCount?: number;
						score?: number;
						grade?: string;
				  }
				| undefined;
			if (!d?.outputPath) return new Text(theme.fg("warning", "美化处理中..."), 0, 0);
			const lines = [
				`${theme.fg("success", "✓ 美化完成 ")}${theme.fg("muted", `${d.originalSlideCount}页 → ${d.beautifiedSlideCount}页 · Office模板 ${d.templateName} · 体检 ${d.score}分/${d.grade}`)}`,
				theme.fg("dim", `  PPTX: ${d.outputPath}`),
			];
			if (d.previewHtmlPath) lines.push(theme.fg("dim", `  HTML: ${d.previewHtmlPath}`));
			return new Text(lines.join("\n"), 0, 0);
		},
	});

	/* ============================================================================
	 * Interactive Slash Commands
	 * ========================================================================== */

	async function completeTemplateIds(prefix: string): Promise<AutocompleteItem[] | null> {
		const store = new TemplateStore({ cwd: process.cwd(), configDirName: CONFIG_DIR_NAME });
		const records = await store.list();
		const q = prefix.trim().toLowerCase();
		const items: AutocompleteItem[] = records
			.filter((r) => !q || r.template.id.toLowerCase().includes(q) || r.template.name.toLowerCase().includes(q))
			.map((r) => ({
				value: r.template.id,
				label: `${r.template.id} — ${r.template.name} [${r.scope}]`,
				description: r.template.designGuidance.tone,
			}));
		return items.length > 0 ? items : null;
	}

	pi.registerCommand("ppt-templates", {
		description: "打开交互式 Office PPT 模板库浏览器（激活 / 样片预览 / 导出 .potx / 删除）",
		handler: async (_args, ctx) => {
			const store = createStore(ctx);
			const records = await store.list();

			if (ctx.mode !== "tui") {
				const summary = records.map((r) => `${r.template.id} (${r.template.name}, ${r.scope})`).join(" | ");
				ctx.ui.notify(`可用 Office 模板 (${records.length}): ${summary}`, "info");
				return;
			}

			const action = await ctx.ui.custom<TemplateBrowserAction>((_tui, theme, _kb, done) => {
				return new TemplateBrowserComponent(records, activeTemplateId, theme, done);
			});

			if (!action || action.type === "cancel") return;

			if (action.type === "activate") {
				const tpl = await syncActiveTemplate(ctx, action.templateId, true);
				if (tpl) ctx.ui.notify(`已切换当前 Office 模板为：${tpl.name} (${tpl.id})`, "info");
				return;
			}

			if (action.type === "preview") {
				const { buffer, record: rec } = await store.getPotxBuffer(action.templateId);
				const outDir = join(ctx.cwd, "ppt-previews");
				const deck = buildTemplateSampleDeck(rec.template);
				const audit = auditDeckDesign(deck, rec.template);
				const pptxPath = join(outDir, `${rec.template.id}-sample.pptx`);
				const htmlPath = join(outDir, `${rec.template.id}-sample.preview.html`);
				await renderDeckToPptx(deck, rec.template, { cwd: ctx.cwd, outputPath: pptxPath, potxBuffer: buffer });
				await writeHtmlPreview(deck, rec.template, htmlPath, audit);
				ctx.ui.notify(`已生成样片：${pptxPath} 与 ${htmlPath}`, "info");
				return;
			}

			if (action.type === "export") {
				const outPath = join(ctx.cwd, "ppt-templates-export", `${action.templateId}.potx`);
				const res = await store.exportPotx(action.templateId, outPath);
				ctx.ui.notify(`已导出标准 Office 模板：${res.outputPath} (${formatSize(res.byteLength)})`, "info");
				return;
			}

			if (action.type === "delete") {
				const rec = await store.get(action.templateId);
				if (!rec) return;
				if (rec.scope === "builtin") {
					ctx.ui.notify(`内置模板 "${rec.template.id}" 受保护，不可删除。`, "warning");
					return;
				}
				const ok = await ctx.ui.confirm("确认删除 Office 模板", `确定删除 ${rec.scope} 模板 "${rec.template.name}" (${rec.template.id}) 吗？`);
				if (!ok) return;
				await store.delete(rec.template.id, rec.scope);
				if (activeTemplateId === rec.template.id) {
					await syncActiveTemplate(ctx, DEFAULT_ACTIVE_TEMPLATE_ID, true);
				}
				ctx.ui.notify(`已删除 Office 模板 "${rec.template.id}"`, "info");
			}
		},
	});

	pi.registerCommand("ppt-use", {
		description: "切换当前会话默认使用的 Office .potx 模板（用法：/ppt-use <template-id>）",
		getArgumentCompletions: completeTemplateIds,
		handler: async (args, ctx) => {
			const store = createStore(ctx);
			let targetId = args.trim();
			if (!targetId) {
				if (!ctx.hasUI) {
					ctx.ui.notify(`当前激活 Office 模板：${activeTemplateId}`, "info");
					return;
				}
				const records = await store.list();
				const labels = records.map((r) => `${r.template.id} — ${r.template.name} [${r.scope}]`);
				const picked = await ctx.ui.select("选择当前会话默认 Office PPT 模板：", labels);
				if (!picked) return;
				targetId = picked.split(" — ")[0].trim();
			}

			const rec = await store.get(targetId);
			if (!rec) {
				ctx.ui.notify(`找不到模板 "${targetId}"，请使用 /ppt-templates 查看所有模板。`, "error");
				return;
			}
			await syncActiveTemplate(ctx, rec.template.id, true);
			ctx.ui.notify(`已激活 Office 模板：${rec.template.name} (${rec.template.id})`, "info");
		},
	});

	pi.registerCommand("ppt-preview", {
		description: "基于指定（或当前激活）Office .potx 模板生成全版式展示样片 .pptx 与 .preview.html",
		getArgumentCompletions: completeTemplateIds,
		handler: async (args, ctx) => {
			const store = createStore(ctx);
			const targetId = args.trim() || activeTemplateId;
			let potxBuffer: Buffer;
			let rec: StoredTemplateRecord;
			try {
				const loaded = await store.getPotxBuffer(targetId);
				potxBuffer = loaded.buffer;
				rec = loaded.record;
			} catch {
				ctx.ui.notify(`找不到模板 "${targetId}"`, "error");
				return;
			}

			const outDir = join(ctx.cwd, "ppt-previews");
			const deck = buildTemplateSampleDeck(rec.template);
			const audit = auditDeckDesign(deck, rec.template);
			const pptxPath = join(outDir, `${rec.template.id}-sample.pptx`);
			const htmlPath = join(outDir, `${rec.template.id}-sample.preview.html`);

			await renderDeckToPptx(deck, rec.template, { cwd: ctx.cwd, outputPath: pptxPath, potxBuffer });
			await writeHtmlPreview(deck, rec.template, htmlPath, audit);

			ctx.ui.notify(
				`Office 模板 "${rec.template.name}" 样片已生成（${deck.slides.length}页 · ${audit.score}分/${audit.grade}）：${pptxPath}`,
				"info",
			);
		},
	});

	pi.registerCommand("ppt-export", {
		description: "导出标准 Microsoft Office .potx 模板文件（用法：/ppt-export [template-id] [输出路径.potx]）",
		getArgumentCompletions: completeTemplateIds,
		handler: async (args, ctx) => {
			const store = createStore(ctx);
			const parts = args.trim().split(/\s+/).filter(Boolean);
			const targetId = parts[0] || activeTemplateId;
			const outArg = parts[1] || join("ppt-templates-export", `${targetId}.potx`);

			try {
				const res = await store.exportPotx(targetId, outArg);
				ctx.ui.notify(`已导出 Office .potx 模板：${res.outputPath} (${formatSize(res.byteLength)})`, "info");
			} catch (err) {
				ctx.ui.notify(`导出失败：${err instanceof Error ? err.message : String(err)}`, "error");
			}
		},
	});

	pi.registerCommand("ppt-help", {
		description: "显示 PPT Studio 插件快捷指令与 Office .potx 使用速查",
		handler: async (_args, ctx) => {
			const tpl = activeTemplateCache ?? (await syncActiveTemplate(ctx));
			pi.appendEntry(HELP_ENTRY_TYPE, {
				activeId: tpl?.id ?? activeTemplateId,
				activeName: tpl?.name ?? activeTemplateId,
			});
			if (!ctx.hasUI) {
				ctx.ui.notify("PPT Studio 命令：/ppt-templates, /ppt-use, /ppt-preview, /ppt-export, /ppt-help", "info");
			}
		},
	});
}

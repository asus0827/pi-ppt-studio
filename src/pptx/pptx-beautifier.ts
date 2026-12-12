import { basename, extname } from "node:path";
import { auditDeckDesign } from "../audit/design-audit.ts";
import { writeHtmlPreview } from "../renderer/html-preview.ts";
import { renderDeckToPptx } from "../renderer/pptx-renderer.ts";
import type {
	DeckSpec,
	DesignAuditReport,
	ExtractedPptxSlide,
	PptTemplate,
	SlideSpec,
} from "../types.ts";
import { extractSlideFirstImageDataUri, inspectPptxFile } from "./pptx-inspector.ts";

export interface BeautifyPptxOptions {
	cwd?: string;
	sourcePath: string;
	outputPath: string;
	template: PptTemplate;
	potxBuffer?: Buffer;
	preserveImages?: boolean;
	autoSplitDenseSlides?: boolean;
	generateHtmlPreview?: boolean;
	footerText?: string;
}

export interface BeautifyPptxResult {
	sourcePath: string;
	outputPath: string;
	previewHtmlPath?: string;
	originalSlideCount: number;
	beautifiedSlideCount: number;
	byteLength: number;
	layoutSummary: Record<string, number>;
	usedOfficeLayouts: Array<{
		slideNumber: number;
		semanticLayout: string;
		officeLayoutName: string;
		officeLayoutFile: string;
	}>;
	audit: DesignAuditReport;
	warnings: string[];
}

function splitTitleDetail(line: string): { title: string; detail?: string } {
	const idx = line.search(/[：:]/);
	if (idx > 1 && idx < 24 && idx < line.length - 3) {
		return {
			title: line.slice(0, idx).trim(),
			detail: line.slice(idx + 1).trim(),
		};
	}
	return { title: line.trim() };
}

function parseMetricLine(line: string): { value: string; label: string; detail?: string } {
	const numMatch = line.match(/([+-]?\d[\d.,]*\s*(?:%|x|倍|万|亿|K|M|B|\+)?)/i);
	if (numMatch) {
		const value = numMatch[1].trim();
		const rest = line.replace(numMatch[0], "").replace(/^[：:\-\s]+|[：:\-\s]+$/g, "").trim();
		const parts = splitTitleDetail(rest || line);
		return {
			value,
			label: parts.title || "核心指标",
			detail: parts.detail,
		};
	}
	const parts = splitTitleDetail(line);
	return { value: parts.title.slice(0, 10), label: parts.detail ?? parts.title };
}

async function convertSlideToSpec(
	src: ExtractedPptxSlide,
	sourcePath: string,
	sectionCounter: { value: number },
	preserveImages: boolean,
	autoSplit: boolean,
	previousLayout: string,
): Promise<SlideSpec[]> {
	const title = src.title || `第 ${src.slideNumber} 页`;
	const notes = src.notes || undefined;
	let layout = src.suggestedLayout;

	// Avoid monotonous consecutive content slides by promoting structured ones to cards
	if (layout === "content" && previousLayout === "content" && src.paragraphs.length >= 3 && src.paragraphs.length <= 6) {
		layout = "cards";
	}

	switch (layout) {
		case "cover": {
			const subtitle = src.subtitle ?? src.paragraphs[0];
			const rest = src.subtitle ? src.paragraphs : src.paragraphs.slice(1);
			return [
				{
					layout: "cover",
					title,
					subtitle,
					presenter: rest[0],
					date: rest[1],
					notes,
				},
			];
		}

		case "closing":
			return [
				{
					layout: "closing",
					title,
					subtitle: src.subtitle ?? src.paragraphs[0],
					takeaways: src.paragraphs.slice(1, 4).length > 0 ? src.paragraphs.slice(1, 4) : undefined,
					notes,
				},
			];

		case "section": {
			sectionCounter.value += 1;
			const numMatch = title.match(/\b(\d{1,2})\b/);
			const sectionNumber = numMatch ? numMatch[1].padStart(2, "0") : String(sectionCounter.value).padStart(2, "0");
			return [
				{
					layout: "section",
					sectionNumber,
					title,
					subtitle: src.subtitle ?? src.paragraphs[0],
					notes,
				},
			];
		}

		case "agenda":
			return [
				{
					layout: "agenda",
					eyebrow: "AGENDA",
					title,
					subtitle: src.subtitle,
					items: src.paragraphs.slice(0, 8).map((line, i) => {
						const cleaned = line.replace(/^(\d{1,2}|[一二三四五六七八])[.、)\s]+/, "").trim();
						const { title: t, detail } = splitTitleDetail(cleaned);
						return {
							number: String(i + 1).padStart(2, "0"),
							title: t,
							description: detail,
						};
					}),
					notes,
				},
			];

		case "table": {
			const tbl = src.tables[0];
			return [
				{
					layout: "table",
					eyebrow: "DATA TABLE",
					title,
					subtitle: src.subtitle ?? src.paragraphs[0],
					headers: tbl.headers,
					rows: tbl.rows,
					footnote: src.paragraphs.slice(1).join(" · ") || undefined,
					notes,
				},
			];
		}

		case "metrics":
			return [
				{
					layout: "metrics",
					eyebrow: "KEY METRICS",
					title,
					subtitle: src.subtitle,
					metrics: src.paragraphs.slice(0, 4).map((line) => {
						const parsed = parseMetricLine(line);
						const trend = /\+|增长|提升|up/i.test(line) ? "up" : /下降|降低|-/.test(line) ? "down" : "neutral";
						return { ...parsed, trend };
					}),
					insight: src.paragraphs.length > 4 ? src.paragraphs.slice(4).join("；") : undefined,
					notes,
				},
			];

		case "timeline":
			return [
				{
					layout: "timeline",
					eyebrow: "ROADMAP",
					title,
					subtitle: src.subtitle,
					steps: src.paragraphs.slice(0, 5).map((line, idx, arr) => {
						const { title: t, detail } = splitTitleDetail(line);
						const periodMatch = line.match(/(20\d{2}(?:[.-]\d{1,2})?|Q[1-4]|Phase\s*\d+|第[一二三四五1-5]阶段|阶段\s*\d+)/i);
						const period = periodMatch ? periodMatch[1] : `阶段 ${idx + 1}`;
						return {
							period,
							title: t.replace(period, "").replace(/^[：:\-\s]+/, "").trim() || t,
							description: detail ?? line,
							status: idx === 0 ? "done" : idx === Math.min(1, arr.length - 1) ? "active" : "upcoming",
						};
					}),
					notes,
				},
			];

		case "process":
			return [
				{
					layout: "process",
					eyebrow: "WORKFLOW",
					title,
					subtitle: src.subtitle,
					steps: src.paragraphs.slice(0, 5).map((line, idx) => {
						const { title: t, detail } = splitTitleDetail(line);
						return {
							step: `STEP ${String(idx + 1).padStart(2, "0")}`,
							title: t,
							description: detail ?? t,
						};
					}),
					notes,
				},
			];

		case "two_column": {
			const mid = Math.ceil(src.paragraphs.length / 2);
			const leftItems = src.paragraphs.slice(0, mid);
			const rightItems = src.paragraphs.slice(mid);
			return [
				{
					layout: "two_column",
					eyebrow: "COMPARISON",
					title,
					subtitle: src.subtitle,
					left: {
						badge: "PART A",
						heading: splitTitleDetail(leftItems[0] ?? "要点维度一").title,
						bullets: leftItems.length > 1 ? leftItems.slice(1) : leftItems,
						accent: "primary",
					},
					right: {
						badge: "PART B",
						heading: splitTitleDetail(rightItems[0] ?? "要点维度二").title,
						bullets: rightItems.length > 1 ? rightItems.slice(1) : rightItems.length > 0 ? rightItems : ["补充说明"],
						accent: "accent",
					},
					notes,
				},
			];
		}

		case "quote": {
			const quoteText = src.paragraphs[0] ?? title;
			const author = src.paragraphs[1];
			return [
				{
					layout: "quote",
					quote: quoteText.replace(/^[“"「『]|[”"」』]$/g, ""),
					author: author?.replace(/^[——\-—\s]+/, ""),
					context: src.subtitle ?? (src.paragraphs[0] ? title : undefined),
					notes,
				},
			];
		}

		case "image_text": {
			const imageDataUri = preserveImages
				? await extractSlideFirstImageDataUri(sourcePath, src.slideNumber)
				: undefined;
			return [
				{
					layout: "image_text",
					eyebrow: "VISUAL STORY",
					title,
					subtitle: src.subtitle,
					imagePath: imageDataUri,
					imageCaption: imageDataUri ? `原第 ${src.slideNumber} 页配图` : "可替换为此页相关配图",
					imagePosition: src.slideNumber % 2 === 0 ? "right" : "left",
					heading: src.paragraphs[0],
					bullets: src.paragraphs.slice(1),
					notes,
				},
			];
		}

		case "cards": {
			const items = src.paragraphs.slice(0, 6);
			return [
				{
					layout: "cards",
					eyebrow: "KEY PILLARS",
					title,
					subtitle: src.subtitle,
					cards: items.map((line, idx) => {
						const { title: t, detail } = splitTitleDetail(line);
						return {
							icon: String(idx + 1).padStart(2, "0"),
							title: detail ? t : `要点 ${idx + 1}`,
							description: detail ?? t,
						};
					}),
					notes,
				},
			];
		}

		case "content":
		default: {
			const paras = src.paragraphs;
			if (autoSplit && paras.length > 6) {
				const mid = Math.ceil(paras.length / 2);
				return [
					{
						layout: "content",
						title: `${title}（1/2）`,
						subtitle: src.subtitle,
						bullets: paras.slice(0, mid),
						notes,
					},
					{
						layout: "content",
						title: `${title}（2/2）`,
						subtitle: src.subtitle,
						bullets: paras.slice(mid),
					},
				];
			}
			return [
				{
					layout: "content",
					title,
					subtitle: src.subtitle,
					bullets: paras.length > 0 ? paras : ["（本页无额外正文要点）"],
					notes,
				},
			];
		}
	}
}

export async function beautifyExistingPptx(options: BeautifyPptxOptions): Promise<BeautifyPptxResult> {
	const inspected = await inspectPptxFile(options.sourcePath);
	const slides: SlideSpec[] = [];
	const sectionCounter = { value: 0 };
	const preserveImages = options.preserveImages ?? true;
	const autoSplit = options.autoSplitDenseSlides ?? true;

	let previousLayout = "";
	for (const srcSlide of inspected.slides) {
		const converted = await convertSlideToSpec(
			srcSlide,
			options.sourcePath,
			sectionCounter,
			preserveImages,
			autoSplit,
			previousLayout,
		);
		slides.push(...converted);
		if (converted.length > 0) {
			previousLayout = converted[converted.length - 1].layout;
		}
	}

	const deckTitle = inspected.slides[0]?.title || basename(options.sourcePath, extname(options.sourcePath));
	const deck: DeckSpec = {
		metadata: {
			title: deckTitle,
			subject: `Beautified with template ${options.template.id}`,
			footerText: options.footerText ?? options.template.chrome.footerText,
		},
		slides,
	};

	const renderRes = await renderDeckToPptx(deck, options.template, {
		cwd: options.cwd,
		outputPath: options.outputPath,
		potxBuffer: options.potxBuffer,
	});

	const audit = auditDeckDesign(deck, options.template);

	let previewHtmlPath: string | undefined;
	if (options.generateHtmlPreview ?? true) {
		const htmlOut = renderRes.outputPath.replace(/\.pptx$/i, ".preview.html");
		previewHtmlPath = await writeHtmlPreview(deck, options.template, htmlOut, audit);
	}

	return {
		sourcePath: options.sourcePath,
		outputPath: renderRes.outputPath,
		previewHtmlPath,
		originalSlideCount: inspected.slideCount,
		beautifiedSlideCount: renderRes.slideCount,
		byteLength: renderRes.byteLength,
		layoutSummary: audit.layoutDistribution,
		usedOfficeLayouts: renderRes.usedOfficeLayouts,
		audit,
		warnings: renderRes.warnings,
	};
}

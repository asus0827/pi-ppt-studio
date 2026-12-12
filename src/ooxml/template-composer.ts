import { existsSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, extname } from "node:path";
import JSZip from "jszip";
import type {
	AgendaSlideSpec,
	CardsSlideSpec,
	ChartSlideSpec,
	ClosingSlideSpec,
	ColumnBlock,
	ComparisonSlideSpec,
	ContentSlideSpec,
	CoverSlideSpec,
	DeckSpec,
	ImageTextSlideSpec,
	MetricsSlideSpec,
	OfficeLayoutInfo,
	PptTemplate,
	ProcessSlideSpec,
	QuoteSlideSpec,
	SectionSlideSpec,
	SlideSpec,
	StructuredBullet,
	TableSlideSpec,
	TimelineSlideSpec,
	TwoColumnSlideSpec,
} from "../types.ts";
import { isDarkColor, mixHex, normalizeHex, pickReadableText } from "../utils/color.ts";
import { fitFontSize, resolveToolPath, visualUnits } from "../utils/text.ts";
import { buildOoxmlChartXml } from "./ooxml-chart.ts";
import { parseOfficeTemplateBuffer } from "./ooxml-template-parser.ts";
import {
	CONTENT_TYPES,
	inToEmu,
	nextRelId,
	OOXML_NS,
	type OoxmlRel,
	parseContentTypesXml,
	parseRelsXml,
	ptToEmu,
	ptToHundPt,
	REL_TYPES,
	serializeContentTypesXml,
	serializeRelsXml,
	xmlEscape,
} from "./xml-utils.ts";

export interface ComposePptxOptions {
	cwd?: string;
	outputPath: string;
	potxBuffer: Buffer;
}

export interface ComposePptxResult {
	outputPath: string;
	slideCount: number;
	byteLength: number;
	usedOfficeLayouts: Array<{ slideNumber: number; semanticLayout: string; officeLayoutName: string; officeLayoutFile: string }>;
	warnings: string[];
}

interface SlideColors {
	bg: string;
	surface: string;
	surfaceAlt: string;
	textPrimary: string;
	textSecondary: string;
	textMuted: string;
	border: string;
	isDark: boolean;
}

interface Bounds {
	x: number;
	y: number;
	w: number;
	h: number;
}

interface SlideBuildCtx {
	template: PptTemplate;
	deck: DeckSpec;
	sc: SlideColors;
	officeLayout: OfficeLayoutInfo;
	isImportedOffice: boolean;
	shapes: string[];
	rels: OoxmlRel[];
	nextShapeId: number;
	cwd: string;
	warnings: string[];
	registerChart: (xml: string) => { partPath: string; relTarget: string };
	registerImage: (buf: Buffer, ext: string) => { partPath: string; relTarget: string };
}

function allocId(sctx: SlideBuildCtx): number {
	return sctx.nextShapeId++;
}

function resolveSlideColors(template: PptTemplate, slide: SlideSpec): SlideColors {
	const p = template.palette;
	const tone = slide.backgroundOverride ?? "default";
	if (tone === "primary") {
		const isDark = isDarkColor(p.primary);
		return {
			bg: p.primary,
			surface: isDark ? mixHex(p.primary, "FFFFFF", 0.12) : mixHex(p.primary, "FFFFFF", 0.85),
			surfaceAlt: isDark ? mixHex(p.primary, "FFFFFF", 0.2) : mixHex(p.primary, "000000", 0.08),
			textPrimary: p.textOnPrimary,
			textSecondary: mixHex(p.textOnPrimary, p.primary, 0.2),
			textMuted: mixHex(p.textOnPrimary, p.primary, 0.38),
			border: mixHex(p.textOnPrimary, p.primary, 0.72),
			isDark,
		};
	}
	if (tone === "dark") {
		const darkBg = p.mode === "dark" ? p.background : mixHex(p.primary, "090D16", 0.72);
		return {
			bg: darkBg,
			surface: mixHex(darkBg, "FFFFFF", 0.09),
			surfaceAlt: mixHex(darkBg, "FFFFFF", 0.15),
			textPrimary: "F8FAFC",
			textSecondary: "CBD5E1",
			textMuted: "94A3B8",
			border: mixHex(darkBg, "FFFFFF", 0.2),
			isDark: true,
		};
	}
	if (tone === "surface") {
		return {
			bg: p.surface,
			surface: p.background,
			surfaceAlt: p.surfaceAlt,
			textPrimary: p.textPrimary,
			textSecondary: p.textSecondary,
			textMuted: p.textMuted,
			border: p.border,
			isDark: isDarkColor(p.surface),
		};
	}
	return {
		bg: p.background,
		surface: p.surface,
		surfaceAlt: p.surfaceAlt,
		textPrimary: p.textPrimary,
		textSecondary: p.textSecondary,
		textMuted: p.textMuted,
		border: p.border,
		isDark: p.mode === "dark",
	};
}

function accentColorByKey(template: PptTemplate, key?: "primary" | "secondary" | "accent" | "neutral"): string {
	const p = template.palette;
	switch (key) {
		case "secondary":
			return p.secondary;
		case "accent":
			return p.accent;
		case "neutral":
			return p.border;
		default:
			return p.primary;
	}
}

/* ============================================================================
 * Primitive DrawingML Builders
 * ========================================================================== */

function addShape(
	sctx: SlideBuildCtx,
	rect: Bounds,
	opts: {
		name?: string;
		preset?: "rect" | "roundRect" | "ellipse" | "chevron";
		fillHex?: string;
		fillAlphaPct?: number; // 0..100000
		lineHex?: string;
		linePt?: number;
		lineDash?: "solid" | "dash";
		roundAdj?: number;
		shadow?: boolean;
	},
): void {
	const id = allocId(sctx);
	const prst = opts.preset ?? "rect";
	const avLst =
		prst === "roundRect" && opts.roundAdj !== undefined
			? `<a:avLst><a:gd name="adj" fmla="val ${Math.round(opts.roundAdj)}"/></a:avLst>`
			: `<a:avLst/>`;

	let fillXml = "<a:noFill/>";
	if (opts.fillHex && opts.fillAlphaPct !== 0) {
		const alpha =
			opts.fillAlphaPct !== undefined && opts.fillAlphaPct < 100000
				? `<a:alpha val="${Math.max(0, Math.min(100000, Math.round(opts.fillAlphaPct)))}"/>`
				: "";
		fillXml = `<a:solidFill><a:srgbClr val="${normalizeHex(opts.fillHex)}">${alpha}</a:srgbClr></a:solidFill>`;
	}

	let lineXml = "<a:ln><a:noFill/></a:ln>";
	if (opts.lineHex && (opts.linePt ?? 0.75) > 0) {
		const dash = opts.lineDash === "dash" ? '<a:prstDash val="dash"/>' : "";
		lineXml = `<a:ln w="${ptToEmu(opts.linePt ?? 0.75)}"><a:solidFill><a:srgbClr val="${normalizeHex(opts.lineHex)}"/></a:solidFill>${dash}</a:ln>`;
	}

	const effectXml = opts.shadow
		? `<a:effectLst><a:outerShdw blurRad="101600" dist="38100" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="0F172A"><a:alpha val="9000"/></a:srgbClr></a:outerShdw></a:effectLst>`
		: "";

	sctx.shapes.push(`<p:sp>
		<p:nvSpPr><p:cNvPr id="${id}" name="${xmlEscape(opts.name ?? `Shape ${id}`)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
		<p:spPr>
			<a:xfrm><a:off x="${inToEmu(rect.x)}" y="${inToEmu(rect.y)}"/><a:ext cx="${inToEmu(Math.max(0.01, rect.w))}" cy="${inToEmu(Math.max(0.01, rect.h))}"/></a:xfrm>
			<a:prstGeom prst="${prst}">${avLst}</a:prstGeom>
			${fillXml}
			${lineXml}
			${effectXml}
		</p:spPr>
		<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>
	</p:sp>`);
}

function addTextBox(
	sctx: SlideBuildCtx,
	text: string,
	rect: Bounds,
	opts: {
		name?: string;
		fontFace?: string;
		fontSize: number;
		colorHex: string;
		bold?: boolean;
		italic?: boolean;
		align?: "l" | "ctr" | "r";
		valign?: "t" | "ctr" | "b";
		lineSpacingPct?: number;
		padIn?: number;
		placeholder?: { type: string; idx?: string };
	},
): void {
	const id = allocId(sctx);
	const face = opts.fontFace ?? sctx.template.typography.bodyFont;
	const align = opts.align ?? "l";
	const anchor = opts.valign ?? "t";
	const ins = inToEmu(opts.padIn ?? 0.02);
	const bAttr = opts.bold ? ' b="1"' : "";
	const iAttr = opts.italic ? ' i="1"' : "";
	const sz = ptToHundPt(opts.fontSize);
	const lnSpc = opts.lineSpacingPct
		? `<a:lnSpc><a:spcPct val="${Math.round(opts.lineSpacingPct * 1000)}"/></a:lnSpc>`
		: "";

	const lines = text.split(/\r?\n/);
	const parasXml = lines
		.map(
			(line) =>
				`<a:p><a:pPr algn="${align}">${lnSpc}</a:pPr><a:r><a:rPr lang="zh-CN" sz="${sz}"${bAttr}${iAttr} dirty="0"><a:solidFill><a:srgbClr val="${normalizeHex(opts.colorHex)}"/></a:solidFill><a:latin typeface="${xmlEscape(face)}"/><a:ea typeface="${xmlEscape(face)}"/><a:cs typeface="${xmlEscape(face)}"/></a:rPr><a:t>${xmlEscape(line)}</a:t></a:r></a:p>`,
		)
		.join("");

	const nvPrXml = opts.placeholder
		? `<p:nvPr><p:ph type="${xmlEscape(opts.placeholder.type)}"${
				opts.placeholder.idx ? ` idx="${xmlEscape(opts.placeholder.idx)}"` : ""
			}/></p:nvPr>`
		: `<p:nvPr/>`;

	const spPrXml = opts.placeholder
		? `<p:spPr><a:xfrm><a:off x="${inToEmu(rect.x)}" y="${inToEmu(rect.y)}"/><a:ext cx="${inToEmu(rect.w)}" cy="${inToEmu(rect.h)}"/></a:xfrm></p:spPr>`
		: `<p:spPr><a:xfrm><a:off x="${inToEmu(rect.x)}" y="${inToEmu(rect.y)}"/><a:ext cx="${inToEmu(rect.w)}" cy="${inToEmu(rect.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>`;

	sctx.shapes.push(`<p:sp>
		<p:nvSpPr><p:cNvPr id="${id}" name="${xmlEscape(opts.name ?? `Text ${id}`)}"/><p:cNvSpPr txBox="${opts.placeholder ? 0 : 1}"/>${nvPrXml}</p:nvSpPr>
		${spPrXml}
		<p:txBody>
			<a:bodyPr wrap="square" lIns="${ins}" tIns="${ins}" rIns="${ins}" bIns="${ins}" anchor="${anchor}"/>
			<a:lstStyle/>
			${parasXml}
		</p:txBody>
	</p:sp>`);
}

function addPill(
	sctx: SlideBuildCtx,
	label: string,
	rect: Bounds,
	opts: {
		fillHex: string;
		textHex: string;
		borderHex?: string;
		borderPt?: number;
		fontSize?: number;
		fontFace?: string;
		bold?: boolean;
		roundAdj?: number;
	},
): void {
	addShape(sctx, rect, {
		preset: "roundRect",
		fillHex: opts.fillHex,
		lineHex: opts.borderHex,
		linePt: opts.borderPt ?? 0.6,
		roundAdj: opts.roundAdj ?? 50000,
	});
	addTextBox(sctx, label, rect, {
		fontFace: opts.fontFace ?? sctx.template.typography.headingFont,
		fontSize: opts.fontSize ?? 9.5,
		colorHex: opts.textHex,
		bold: opts.bold ?? true,
		align: "ctr",
		valign: "ctr",
		padIn: 0.04,
	});
}

function addStyledCard(
	sctx: SlideBuildCtx,
	rect: Bounds,
	opts?: {
		accentColor?: string;
		highlight?: boolean;
		forceStyle?: PptTemplate["visual"]["cardStyle"];
	},
): void {
	const t = sctx.template;
	const p = t.palette;
	const sc = sctx.sc;
	const style = opts?.forceStyle ?? t.visual.cardStyle;
	const accent = normalizeHex(opts?.accentColor, p.primary);
	const radius = t.visual.cardRadius;

	const fillColor = opts?.highlight
		? sc.isDark
			? mixHex(sc.surface, accent, 0.22)
			: mixHex(sc.surface, accent, 0.08)
		: style === "soft-fill"
			? sc.surfaceAlt
			: sc.surface;

	const borderColor = opts?.highlight ? accent : style === "soft-fill" ? undefined : sc.border;
	const borderPt = opts?.highlight ? 1.5 : style === "bordered" ? 1.1 : style === "soft-fill" ? 0 : 0.75;
	const minDim = Math.max(0.2, Math.min(rect.w, rect.h));
	const roundAdj = radius > 0.01 ? Math.min(28000, Math.round((radius / minDim) * 100000)) : undefined;

	addShape(sctx, rect, {
		preset: radius > 0.01 ? "roundRect" : "rect",
		fillHex: fillColor,
		lineHex: borderColor,
		linePt: borderPt,
		roundAdj,
		shadow: (style === "elevated" || Boolean(opts?.highlight)) && t.visual.useShadow && !sc.isDark,
	});

	if (style === "accent-top" || (opts?.highlight && style !== "accent-left")) {
		const inset = radius > 0.06 ? 0.08 : 0;
		addShape(
			sctx,
			{ x: rect.x + inset, y: rect.y, w: Math.max(0.3, rect.w - inset * 2), h: 0.065 },
			{ fillHex: accent },
		);
	} else if (style === "accent-left") {
		const inset = radius > 0.04 ? 0.08 : 0;
		addShape(
			sctx,
			{ x: rect.x, y: rect.y + inset, w: 0.075, h: Math.max(0.3, rect.h - inset * 2) },
			{ fillHex: accent },
		);
	}
}

/* ============================================================================
 * Native Office Slide Layout Matching
 * ========================================================================== */

function pickOfficeLayout(layouts: OfficeLayoutInfo[], slide: SlideSpec): OfficeLayoutInfo {
	if (layouts.length === 0) {
		throw new Error("Office 模板中未找到任何 slideLayout。");
	}

	// 1. Explicit officeLayout override by index, filename, or display name substring
	if (slide.officeLayout?.trim()) {
		const req = slide.officeLayout.trim().toLowerCase();
		const asNum = Number.parseInt(req, 10);
		if (Number.isFinite(asNum) && asNum >= 1 && asNum <= layouts.length) {
			return layouts[asNum - 1];
		}
		const exact = layouts.find(
			(l) =>
				l.fileName.toLowerCase() === req ||
				l.name.toLowerCase() === req ||
				l.layoutType.toLowerCase() === req,
		);
		if (exact) return exact;
		const fuzzy = layouts.find((l) => l.name.toLowerCase().includes(req));
		if (fuzzy) return fuzzy;
	}

	const byName = (re: RegExp) => layouts.find((l) => re.test(l.name));
	const byType = (...types: string[]) => layouts.find((l) => types.includes(l.layoutType));

	switch (slide.layout) {
		case "cover":
			return byName(/cover|封面|首页|title slide/i) ?? byType("title") ?? layouts[0];
		case "closing":
			return byName(/closing|致谢|封底|感谢|thank|end/i) ?? byType("title", "blank") ?? layouts[0];
		case "section":
			return byName(/section|章节|过渡/i) ?? byType("secHead") ?? byType("title") ?? layouts[0];
		case "quote":
			return byType("blank") ?? byName(/blank|空白|纯净/i) ?? byType("titleOnly") ?? layouts[layouts.length - 1];
		case "two_column":
			return byType("titleOnly", "blank") ?? byName(/title only|自由|空白/i) ?? byType("twoObj", "obj") ?? layouts[0];
		default:
			// For rich structured components (cards/metrics/chart/table/timeline/process/comparison/content/agenda/image_text),
			// Title Only keeps the native Office title placeholder, master logo, background, and footer
			// while keeping the body zone clean without empty placeholder prompts!
			return (
				byType("titleOnly") ??
				byName(/title only|仅标题|自由/i) ??
				byType("blank") ??
				byType("obj", "objOnly", "tx") ??
				layouts[Math.min(1, layouts.length - 1)]
			);
	}
}

/* ============================================================================
 * Header, Footer & Safe Content Area Computation
 * ========================================================================== */

function drawContentHeader(sctx: SlideBuildCtx, slide: SlideSpec): Bounds {
	const t = sctx.template;
	const W = t.canvas.width;
	const H = t.canvas.height;
	const mx = t.canvas.marginX;
	const p = t.palette;
	const typo = t.typography;
	const sc = sctx.sc;
	const contentW = W - mx * 2;

	// If the chosen Office layout has a native title placeholder, honor its position & placeholder binding!
	const titlePh = sctx.officeLayout.placeholders.find((ph) => ph.type === "title" || ph.type === "ctrTitle");
	const brandMark = sctx.deck.metadata.brandMark ?? t.chrome.brandMark;

	let cursorY = t.canvas.marginTop + (t.chrome.showTopBar && !sctx.isImportedOffice ? 0.08 : 0);

	if (brandMark && !sctx.isImportedOffice) {
		addTextBox(sctx, brandMark, { x: W - mx - 2.2, y: cursorY, w: 2.2, h: 0.28 }, {
			fontFace: typo.headingFont,
			fontSize: 9.5,
			bold: true,
			colorHex: sc.textMuted,
			align: "r",
			valign: "ctr",
		});
	}

	if (sctx.isImportedOffice && titlePh && titlePh.x !== undefined && titlePh.y !== undefined && titlePh.w && titlePh.h) {
		// Respect external Office template's exact title placeholder coordinates & native binding
		if (slide.title) {
			const sz = fitFontSize(slide.title, titlePh.w, titlePh.h, typo.sizes.slideTitle, 16, 1.18);
			addTextBox(sctx, slide.title, { x: titlePh.x, y: titlePh.y, w: titlePh.w, h: titlePh.h }, {
				fontFace: typo.headingFont,
				fontSize: sz,
				bold: true,
				colorHex: sc.textPrimary,
				valign: "ctr",
				placeholder: { type: titlePh.type, idx: titlePh.idx },
			});
		}
		cursorY = titlePh.y + titlePh.h + 0.06;
		if (slide.subtitle) {
			addTextBox(sctx, slide.subtitle, { x: titlePh.x, y: cursorY, w: titlePh.w, h: 0.34 }, {
				fontFace: typo.bodyFont,
				fontSize: fitFontSize(slide.subtitle, titlePh.w, 0.34, typo.sizes.slideSubtitle, 10, 1.25),
				colorHex: sc.textSecondary,
			});
			cursorY += 0.38;
		} else {
			cursorY += 0.1;
		}

		// Also check if the layout defines a body placeholder so we stay cleanly inside its safe box
		const bodyPh = sctx.officeLayout.placeholders.find((ph) => ph.type === "body" || ph.type === "obj");
		if (bodyPh && bodyPh.x !== undefined && bodyPh.y !== undefined && bodyPh.w && bodyPh.h && bodyPh.h > 2.4) {
			const safeY = Math.max(cursorY, bodyPh.y);
			return {
				x: bodyPh.x,
				y: safeY,
				w: bodyPh.w,
				h: Math.max(2.4, bodyPh.y + bodyPh.h - safeY),
			};
		}

		const bottomMargin = Math.max(0.62, t.canvas.marginBottom + 0.18);
		return {
			x: Math.min(mx, titlePh.x),
			y: cursorY,
			w: W - Math.min(mx, titlePh.x) * 2,
			h: Math.max(2.4, H - bottomMargin - cursorY),
		};
	}

	// Generated / standard .potx header choreography
	if (t.chrome.showSectionEyebrow && slide.eyebrow) {
		const ey = slide.eyebrow.toUpperCase();
		if (t.visual.headerStyle === "pill-eyebrow") {
			const pw = Math.min(5.2, Math.max(1.4, visualUnits(ey) * 0.15 + 0.52));
			addPill(sctx, ey, { x: mx, y: cursorY, w: pw, h: 0.3 }, {
				fillHex: sc.isDark ? mixHex(p.primary, sc.bg, 0.72) : mixHex(p.primary, "FFFFFF", 0.87),
				textHex: p.primary,
				borderHex: sc.isDark ? p.primary : undefined,
				fontSize: typo.sizes.eyebrow,
			});
			cursorY += 0.37;
		} else {
			addTextBox(sctx, ey, { x: mx, y: cursorY, w: contentW - 2.3, h: 0.24 }, {
				fontFace: typo.headingFont,
				fontSize: typo.sizes.eyebrow,
				bold: true,
				colorHex: p.accent,
				valign: "ctr",
			});
			cursorY += 0.28;
		}
	}

	const titleText = slide.title ?? "";
	const hasLeftBar = t.visual.headerStyle === "left-bar";
	const titleX = hasLeftBar ? mx + 0.18 : mx;
	const titleW = contentW - (hasLeftBar ? 0.18 : 0) - (brandMark ? 1.8 : 0);
	const titleSize = fitFontSize(titleText, titleW, 0.54, typo.sizes.slideTitle, 17, 1.18);
	const titleH = visualUnits(titleText) * titleSize > titleW * 72 * 0.92 ? 0.62 : 0.46;

	if (hasLeftBar && titleText) {
		addShape(sctx, { x: mx, y: cursorY + 0.05, w: 0.075, h: titleH - 0.1 }, {
			fillHex: p.primary,
		});
	}

	if (titleText) {
		addTextBox(sctx, titleText, { x: titleX, y: cursorY, w: titleW, h: titleH }, {
			fontFace: typo.headingFont,
			fontSize: titleSize,
			bold: true,
			colorHex: sc.textPrimary,
			valign: "ctr",
			placeholder: titlePh ? { type: titlePh.type, idx: titlePh.idx } : undefined,
		});
		cursorY += titleH + 0.04;
	}

	if (slide.subtitle) {
		addTextBox(sctx, slide.subtitle, { x: titleX, y: cursorY, w: contentW - (hasLeftBar ? 0.18 : 0), h: 0.34 }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(slide.subtitle, contentW, 0.34, typo.sizes.slideSubtitle, 10.5, 1.25),
			colorHex: sc.textSecondary,
		});
		cursorY += 0.38;
	}

	if (t.visual.headerStyle === "underline") {
		addShape(sctx, { x: mx, y: cursorY + 0.04, w: 1.25, h: 0.045 }, { fillHex: p.primary });
		addShape(sctx, { x: mx + 1.25, y: cursorY + 0.055, w: contentW - 1.25, h: 0.015 }, { fillHex: sc.border });
		cursorY += 0.16;
	} else if (!slide.subtitle) {
		cursorY += 0.12;
	}

	const footerReserve = t.chrome.showFooter ? 0.56 : 0.22;
	const bottomY = H - t.canvas.marginBottom - footerReserve + 0.24;
	return { x: mx, y: cursorY, w: contentW, h: Math.max(2.6, bottomY - cursorY) };
}

function drawFooterChrome(sctx: SlideBuildCtx, slide: SlideSpec, slideIndex: number, totalSlides: number): void {
	const t = sctx.template;
	// For external imported Office templates that already carry their own master footer/logo,
	// do not draw conflicting footer bars unless explicitly requested via slide.footerOverride.
	if (sctx.isImportedOffice && !slide.footerOverride) {
		if (t.chrome.showProgressBar && totalSlides > 1) {
			const W = t.canvas.width;
			const H = t.canvas.height;
			addShape(sctx, { x: 0, y: H - 0.05, w: Math.max(0.25, (W * (slideIndex + 1)) / totalSlides), h: 0.05 }, {
				fillHex: t.palette.accent,
			});
		}
		return;
	}

	const W = t.canvas.width;
	const H = t.canvas.height;
	const mx = t.canvas.marginX;
	const sc = sctx.sc;

	if (t.chrome.showFooter) {
		const footerY = H - 0.43;
		const footerLabel = slide.footerOverride ?? sctx.deck.metadata.footerText ?? t.chrome.footerText;
		if (footerLabel) {
			addTextBox(sctx, footerLabel, { x: mx, y: footerY, w: W - mx * 2 - 1.4, h: 0.26 }, {
				fontFace: t.typography.bodyFont,
				fontSize: 9,
				colorHex: sc.textMuted,
				valign: "ctr",
			});
		}
		if (t.chrome.showSlideNumber) {
			const pageStr = `${String(slideIndex + 1).padStart(2, "0")} / ${String(totalSlides).padStart(2, "0")}`;
			const bw = 0.88;
			addPill(sctx, pageStr, { x: W - mx - bw, y: footerY + 0.01, w: bw, h: 0.24 }, {
				fillHex: sc.surfaceAlt,
				textHex: sc.textSecondary,
				borderHex: sc.border,
				fontFace: t.typography.monoFont,
				fontSize: 8.5,
			});
		}
	}

	if (t.chrome.showProgressBar && totalSlides > 1) {
		const ratio = (slideIndex + 1) / totalSlides;
		addShape(sctx, { x: 0, y: H - 0.055, w: W, h: 0.055 }, { fillHex: sc.border, fillAlphaPct: 45000 });
		addShape(sctx, { x: 0, y: H - 0.055, w: Math.max(0.25, W * ratio), h: 0.055 }, { fillHex: t.palette.accent });
	}
}

/* ============================================================================
 * 15 Layout Renderers (DrawingML)
 * ========================================================================== */

function renderCoverSlide(sctx: SlideBuildCtx, slide: CoverSlideSpec): void {
	const t = sctx.template;
	const W = t.canvas.width;
	const H = t.canvas.height;
	const mx = t.canvas.marginX;
	const p = t.palette;
	const typo = t.typography;

	const titlePh = sctx.officeLayout.placeholders.find((ph) => ph.type === "ctrTitle" || ph.type === "title");
	const subPh = sctx.officeLayout.placeholders.find((ph) => ph.type === "subTitle" || ph.type === "body");

	const isDarkCover =
		!sctx.isImportedOffice && (t.visual.coverStyle === "dark-gradient-hero" || p.mode === "dark");
	const titleClr = isDarkCover ? "F8FAFC" : p.textPrimary;
	const subClr = isDarkCover ? "CBD5E1" : p.textSecondary;
	const mutedClr = isDarkCover ? "94A3B8" : p.textMuted;
	const isCentered = !sctx.isImportedOffice && t.visual.coverStyle === "centered-hero";

	const tRect: Bounds =
		titlePh && titlePh.x !== undefined && titlePh.y !== undefined && titlePh.w && titlePh.h
			? { x: titlePh.x, y: titlePh.y, w: titlePh.w, h: titlePh.h }
			: { x: mx, y: 1.65, w: W - mx * 2 - 1.5, h: 2.0 };

	const sRect: Bounds =
		subPh && subPh.x !== undefined && subPh.y !== undefined && subPh.w && subPh.h
			? { x: subPh.x, y: subPh.y, w: subPh.w, h: subPh.h }
			: { x: tRect.x, y: tRect.y + tRect.h + 0.3, w: tRect.w, h: 1.05 };

	if (slide.badge) {
		const bw = Math.min(tRect.w, Math.max(1.5, visualUnits(slide.badge) * 0.14 + 0.5));
		const bx = isCentered ? (W - bw) / 2 : tRect.x;
		const by = Math.max(0.55, tRect.y - 0.55);
		addPill(sctx, slide.badge, { x: bx, y: by, w: bw, h: 0.35 }, {
			fillHex: isDarkCover ? mixHex(p.primary, "090F1E", 0.72) : isCentered ? p.primary : mixHex(p.primary, "FFFFFF", 0.88),
			textHex: isCentered && !isDarkCover ? p.textOnPrimary : p.primary,
			borderHex: p.primary,
			fontSize: 10.5,
		});
	}

	addTextBox(sctx, slide.title, tRect, {
		fontFace: typo.headingFont,
		fontSize: fitFontSize(slide.title, tRect.w, tRect.h, typo.sizes.coverTitle, 24, 1.18),
		bold: true,
		colorHex: titleClr,
		align: isCentered ? "ctr" : "l",
		valign: isCentered ? "ctr" : "t",
		placeholder: titlePh ? { type: titlePh.type, idx: titlePh.idx } : undefined,
	});

	if (slide.subtitle) {
		addTextBox(sctx, slide.subtitle, sRect, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(slide.subtitle, sRect.w, sRect.h, typo.sizes.coverSubtitle, 12.5, 1.32),
			colorHex: subClr,
			align: isCentered ? "ctr" : "l",
			placeholder: subPh ? { type: subPh.type, idx: subPh.idx } : undefined,
		});
	}

	if (slide.highlights && slide.highlights.length > 0) {
		const items = slide.highlights.slice(0, 3);
		const gap = 0.16;
		const pw = Math.min(2.6, (tRect.w - gap * (items.length - 1)) / items.length);
		const totalW = pw * items.length + gap * (items.length - 1);
		const startX = isCentered ? (W - totalW) / 2 : tRect.x;
		const py = Math.min(H - 1.55, sRect.y + sRect.h + 0.16);
		items.forEach((h, idx) => {
			addPill(sctx, h, { x: startX + idx * (pw + gap), y: py, w: pw, h: 0.4 }, {
				fillHex: isDarkCover ? "1E293B" : p.surface,
				textHex: isDarkCover ? "E2E8F0" : p.textPrimary,
				borderHex: isDarkCover ? p.primary : p.border,
				fontFace: typo.bodyFont,
				fontSize: 10.5,
				roundAdj: 22000,
			});
		});
	}

	const meta = [slide.organization, slide.presenter, slide.date].filter(Boolean).join("   ·   ");
	if (meta) {
		const editorialBand = !sctx.isImportedOffice && t.visual.coverStyle === "editorial-band";
		const metaClr = editorialBand ? pickReadableText(p.secondary, "111827", "F8FAFC") : mutedClr;
		addTextBox(sctx, meta, { x: tRect.x, y: H - (editorialBand ? 1.05 : 0.85), w: tRect.w, h: 0.38 }, {
			fontFace: typo.bodyFont,
			fontSize: 11.5,
			colorHex: metaClr,
			align: isCentered ? "ctr" : "l",
			valign: "ctr",
		});
	}
}

function renderSectionSlide(sctx: SlideBuildCtx, slide: SectionSlideSpec): void {
	const t = sctx.template;
	const W = t.canvas.width;
	const H = t.canvas.height;
	const mx = t.canvas.marginX;
	const p = t.palette;
	const typo = t.typography;
	const numLabel = slide.sectionNumber ?? "01";

	const titlePh = sctx.officeLayout.placeholders.find((ph) => ph.type === "title" || ph.type === "ctrTitle");
	const subPh = sctx.officeLayout.placeholders.find((ph) => ph.type === "body" || ph.type === "subTitle");

	const isBoldSec = !sctx.isImportedOffice && (t.visual.sectionStyle === "bold-primary" || t.visual.sectionStyle === "dark-contrast");
	const secBg =
		t.visual.sectionStyle === "dark-contrast"
			? p.mode === "dark"
				? p.background
				: mixHex(p.primary, "090E1A", 0.65)
			: p.primary;
	const fg = isBoldSec ? pickReadableText(secBg, "0F172A", "FFFFFF") : p.textPrimary;
	const subFg = isBoldSec ? mixHex(fg, secBg, 0.24) : p.textSecondary;

	const tRect: Bounds =
		titlePh && titlePh.x !== undefined && titlePh.y !== undefined && titlePh.w && titlePh.h
			? { x: titlePh.x, y: titlePh.y, w: titlePh.w, h: titlePh.h }
			: { x: mx, y: 2.4, w: W - mx * 2 - 1.8, h: 1.65 };
	const sRect: Bounds =
		subPh && subPh.x !== undefined && subPh.y !== undefined && subPh.w && subPh.h
			? { x: subPh.x, y: subPh.y, w: subPh.w, h: subPh.h }
			: { x: tRect.x, y: tRect.y + tRect.h + 0.2, w: tRect.w, h: 1.0 };

	// Giant decorative number
	if (!sctx.isImportedOffice && t.visual.sectionStyle === "split-number") {
		addTextBox(sctx, numLabel, { x: 0.3, y: 0, w: W * 0.32 - 0.6, h: H }, {
			fontFace: typo.headingFont,
			fontSize: 108,
			bold: true,
			colorHex: p.textOnPrimary,
			align: "ctr",
			valign: "ctr",
		});
	} else {
		addTextBox(sctx, numLabel, { x: W - 4.8, y: 0.6, w: 4.3, h: 4.8 }, {
			fontFace: typo.headingFont,
			fontSize: 156,
			bold: true,
			colorHex: isBoldSec ? mixHex(secBg, fg, 0.14) : mixHex(p.background, p.primary, 0.12),
			align: "r",
			valign: "ctr",
		});
	}

	addTextBox(sctx, `SECTION ${numLabel}`, { x: tRect.x, y: Math.max(0.9, tRect.y - 0.45), w: 4.0, h: 0.34 }, {
		fontFace: typo.monoFont,
		fontSize: 12,
		bold: true,
		colorHex: p.accent,
	});

	addTextBox(sctx, slide.title, tRect, {
		fontFace: typo.headingFont,
		fontSize: fitFontSize(slide.title, tRect.w, tRect.h, typo.sizes.sectionTitle, 24, 1.2),
		bold: true,
		colorHex: fg,
		placeholder: titlePh ? { type: titlePh.type, idx: titlePh.idx } : undefined,
	});

	if (slide.subtitle) {
		addTextBox(sctx, slide.subtitle, sRect, {
			fontFace: typo.bodyFont,
			fontSize: 15.5,
			colorHex: subFg,
			placeholder: subPh ? { type: subPh.type, idx: subPh.idx } : undefined,
		});
	}

	if (slide.takeaway) {
		addShape(sctx, { x: mx, y: H - 1.4, w: W - mx * 2, h: 0.68 }, {
			preset: "roundRect",
			fillHex: isBoldSec ? mixHex(secBg, fg, 0.12) : sctx.sc.surfaceAlt,
			lineHex: isBoldSec ? mixHex(secBg, fg, 0.28) : sctx.sc.border,
			linePt: 0.8,
			roundAdj: 18000,
		});
		addTextBox(sctx, slide.takeaway, { x: mx + 0.24, y: H - 1.4, w: W - mx * 2 - 0.48, h: 0.68 }, {
			fontFace: typo.bodyFont,
			fontSize: 12.5,
			colorHex: fg,
			valign: "ctr",
		});
	}
}

function renderClosingSlide(sctx: SlideBuildCtx, slide: ClosingSlideSpec): void {
	const t = sctx.template;
	const W = t.canvas.width;
	const H = t.canvas.height;
	const mx = t.canvas.marginX;
	const p = t.palette;
	const typo = t.typography;

	const bg = p.mode === "dark" ? p.background : p.primary;
	const fg = sctx.isImportedOffice ? p.textPrimary : pickReadableText(bg, "0F172A", "FFFFFF");
	const subFg = sctx.isImportedOffice ? p.textSecondary : mixHex(fg, bg, 0.22);

	const titlePh = sctx.officeLayout.placeholders.find((ph) => ph.type === "ctrTitle" || ph.type === "title");
	const subPh = sctx.officeLayout.placeholders.find((ph) => ph.type === "subTitle");

	const titleW = W - mx * 2;
	addTextBox(sctx, slide.title, { x: mx, y: 1.32, w: titleW, h: 1.25 }, {
		fontFace: typo.headingFont,
		fontSize: fitFontSize(slide.title, titleW, 1.25, 40, 24, 1.15),
		bold: true,
		colorHex: fg,
		align: "ctr",
		valign: "ctr",
		placeholder: titlePh ? { type: titlePh.type, idx: titlePh.idx } : undefined,
	});

	if (slide.subtitle) {
		addTextBox(sctx, slide.subtitle, { x: mx + 1.0, y: 2.65, w: titleW - 2.0, h: 0.72 }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(slide.subtitle, titleW - 2.0, 0.72, 16.5, 12, 1.3),
			colorHex: subFg,
			align: "ctr",
			placeholder: subPh ? { type: subPh.type, idx: subPh.idx } : undefined,
		});
	}

	let nextY = 3.58;
	if (slide.takeaways && slide.takeaways.length > 0) {
		const items = slide.takeaways.slice(0, 3);
		const gap = 0.24;
		const cw = (titleW - gap * (items.length - 1)) / items.length;
		items.forEach((item, i) => {
			const cx = mx + i * (cw + gap);
			addShape(sctx, { x: cx, y: nextY, w: cw, h: 1.16 }, {
				preset: "roundRect",
				fillHex: sctx.isImportedOffice ? sctx.sc.surface : mixHex(bg, fg, 0.12),
				lineHex: sctx.isImportedOffice ? sctx.sc.border : mixHex(bg, fg, 0.26),
				linePt: 0.8,
				roundAdj: 15000,
			});
			addTextBox(sctx, item, { x: cx + 0.18, y: nextY + 0.1, w: cw - 0.36, h: 0.96 }, {
				fontFace: typo.bodyFont,
				fontSize: fitFontSize(item, cw - 0.36, 0.96, 12.5, 9.5, 1.25),
				colorHex: fg,
				align: "ctr",
				valign: "ctr",
			});
		});
		nextY += 1.44;
	}

	if (slide.cta) {
		const ctaW = Math.min(titleW - 2.0, Math.max(3.6, visualUnits(slide.cta) * 0.17 + 1.0));
		addPill(sctx, slide.cta, { x: (W - ctaW) / 2, y: nextY, w: ctaW, h: 0.54 }, {
			fillHex: p.accent,
			textHex: pickReadableText(p.accent),
			fontSize: 13.5,
		});
	}

	if (slide.contact && slide.contact.length > 0) {
		const line = slide.contact.map((c) => `${c.label}: ${c.value}`).join("    |    ");
		addTextBox(sctx, line, { x: mx, y: H - 0.92, w: titleW, h: 0.38 }, {
			fontFace: typo.bodyFont,
			fontSize: 11.5,
			colorHex: subFg,
			align: "ctr",
			valign: "ctr",
		});
	}
}

function renderAgendaSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: AgendaSlideSpec): void {
	const items = slide.items.slice(0, 8);
	if (items.length === 0) return;

	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const twoCol = items.length >= 5;
	const cols = twoCol ? 2 : 1;
	const rows = Math.ceil(items.length / cols);
	const gapX = 0.3;
	const gapY = Math.min(0.22, bounds.h * 0.045);
	const cardW = (bounds.w - gapX * (cols - 1)) / cols;
	const cardH = Math.min(1.16, (bounds.h - gapY * (rows - 1)) / rows);
	const totalH = cardH * rows + gapY * (rows - 1);
	const startY = bounds.y + Math.max(0, (bounds.h - totalH) / 2);
	const accents = [p.primary, p.secondary, p.accent];

	items.forEach((item, i) => {
		const col = twoCol ? Math.floor(i / rows) : 0;
		const row = twoCol ? i % rows : i;
		const x = bounds.x + col * (cardW + gapX);
		const y = startY + row * (cardH + gapY);
		const accent = accents[i % accents.length];

		addStyledCard(sctx, { x, y, w: cardW, h: cardH }, { accentColor: accent });

		const bSz = Math.min(0.52, cardH * 0.56);
		addPill(sctx, item.number ?? String(i + 1).padStart(2, "0"), {
			x: x + 0.22,
			y: y + (cardH - bSz) / 2,
			w: bSz,
			h: bSz,
		}, {
			fillHex: accent,
			textHex: pickReadableText(accent),
			fontFace: typo.monoFont,
			fontSize: 13,
			roundAdj: 22000,
		});

		const durW = item.duration ? 0.95 : 0;
		const tx = x + 0.22 + bSz + 0.22;
		const tw = cardW - (tx - x) - durW - 0.22;
		const titleH = item.description ? cardH * 0.44 : cardH * 0.72;
		const titleY = item.description ? y + cardH * 0.14 : y + (cardH - titleH) / 2;

		addTextBox(sctx, item.title, { x: tx, y: titleY, w: tw, h: titleH }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(item.title, tw, titleH, typo.sizes.cardTitle, 11.5, 1.2),
			bold: true,
			colorHex: sc.textPrimary,
			valign: "ctr",
		});

		if (item.description) {
			addTextBox(sctx, item.description, { x: tx, y: y + cardH * 0.54, w: tw, h: cardH * 0.36 }, {
				fontFace: typo.bodyFont,
				fontSize: fitFontSize(item.description, tw, cardH * 0.36, 11.5, 9.5, 1.2),
				colorHex: sc.textSecondary,
			});
		}

		if (item.duration) {
			addPill(sctx, item.duration, { x: x + cardW - durW - 0.16, y: y + (cardH - 0.3) / 2, w: durW, h: 0.3 }, {
				fillHex: sc.surfaceAlt,
				textHex: sc.textSecondary,
				borderHex: sc.border,
				fontFace: typo.monoFont,
				fontSize: 9.5,
				bold: false,
			});
		}
	});
}

function normBullet(b: StructuredBullet): { title: string; detail?: string; tag?: string } {
	if (typeof b === "string") {
		const idx = b.search(/[：:]/);
		if (idx > 1 && idx < 24 && idx < b.length - 3) {
			return { title: b.slice(0, idx).trim(), detail: b.slice(idx + 1).trim() };
		}
		return { title: b };
	}
	return b;
}

function renderContentSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: ContentSlideSpec): void {
	const t = sctx.template;
	const p = t.palette;
	const typo = t.typography;
	const sc = sctx.sc;

	const calloutH = slide.callout ? 0.7 : 0;
	const calloutGap = slide.callout ? 0.2 : 0;
	const mainH = bounds.h - calloutH - calloutGap;

	const hasLead = Boolean(slide.lead?.trim());
	const leadW = hasLead ? bounds.w * 0.31 : 0;
	const colGap = hasLead ? 0.32 : 0;
	const listX = bounds.x + leadW + colGap;
	const listW = bounds.w - leadW - colGap;

	if (hasLead && slide.lead) {
		const leadBg = sc.isDark ? mixHex(p.primary, sc.bg, 0.72) : p.primary;
		const leadFg = pickReadableText(leadBg, "0F172A", "FFFFFF");
		addShape(sctx, { x: bounds.x, y: bounds.y, w: leadW, h: mainH }, {
			preset: "roundRect",
			fillHex: leadBg,
			lineHex: sc.isDark ? p.primary : undefined,
			linePt: 1,
			roundAdj: 8000,
		});
		addShape(sctx, { x: bounds.x + 0.26, y: bounds.y + 0.3, w: 0.65, h: 0.06 }, { fillHex: p.accent });
		addTextBox(sctx, "CORE TAKEAWAY", { x: bounds.x + 0.26, y: bounds.y + 0.44, w: leadW - 0.52, h: 0.24 }, {
			fontFace: typo.monoFont,
			fontSize: 9.5,
			bold: true,
			colorHex: p.accent,
		});
		addTextBox(sctx, slide.lead, { x: bounds.x + 0.26, y: bounds.y + 0.8, w: leadW - 0.52, h: mainH - 1.1 }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(slide.lead, leadW - 0.52, mainH - 1.1, 17, 12, 1.38),
			bold: true,
			colorHex: leadFg,
		});
	}

	const bullets = slide.bullets.map(normBullet).slice(0, 7);
	if (bullets.length > 0) {
		const gapY = Math.min(0.18, mainH * 0.04);
		const itemH = Math.min(1.12, (mainH - gapY * (bullets.length - 1)) / bullets.length);
		const usedH = itemH * bullets.length + gapY * (bullets.length - 1);
		const startY = bounds.y + Math.max(0, (mainH - usedH) / 2);

		bullets.forEach((b, i) => {
			const y = startY + i * (itemH + gapY);
			const accent = i === 0 ? p.primary : i % 2 === 1 ? p.secondary : p.accent;
			addStyledCard(sctx, { x: listX, y, w: listW, h: itemH }, {
				accentColor: accent,
				forceStyle: t.visual.cardStyle === "accent-top" ? "bordered" : t.visual.cardStyle,
			});

			const markerX = listX + 0.2;
			if (t.visual.bulletStyle === "numbered-badge") {
				const sz = Math.min(0.38, itemH * 0.54);
				addPill(sctx, String(i + 1), { x: markerX, y: y + (itemH - sz) / 2, w: sz, h: sz }, {
					fillHex: accent,
					textHex: pickReadableText(accent),
					fontFace: typo.monoFont,
					fontSize: 11,
					roundAdj: 24000,
				});
			} else if (t.visual.bulletStyle === "check-badge") {
				const sz = 0.32;
				addShape(sctx, { x: markerX, y: y + (itemH - sz) / 2, w: sz, h: sz }, {
					preset: "ellipse",
					fillHex: mixHex(accent, sc.surface, 0.8),
					lineHex: accent,
					linePt: 0.9,
				});
				addTextBox(sctx, "✓", { x: markerX, y: y + (itemH - sz) / 2, w: sz, h: sz }, {
					fontFace: typo.headingFont,
					fontSize: 11,
					bold: true,
					colorHex: accent,
					align: "ctr",
					valign: "ctr",
				});
			} else if (t.visual.bulletStyle === "accent-bar") {
				addShape(sctx, { x: markerX + 0.04, y: y + itemH * 0.2, w: 0.08, h: itemH * 0.6 }, {
					preset: "roundRect",
					fillHex: accent,
					roundAdj: 50000,
				});
			} else {
				addShape(sctx, { x: markerX + 0.06, y: y + (itemH - 0.16) / 2, w: 0.16, h: 0.16 }, {
					preset: "ellipse",
					fillHex: accent,
				});
			}

			const tx = listX + (t.visual.bulletStyle === "numbered-badge" || t.visual.bulletStyle === "check-badge" ? 0.72 : 0.48);
			const tagW = b.tag ? Math.min(1.5, Math.max(0.85, visualUnits(b.tag) * 0.12 + 0.34)) : 0;
			const tw = listW - (tx - listX) - tagW - 0.24;

			if (b.detail) {
				const th = Math.max(0.28, itemH * 0.4);
				const dh = Math.max(0.28, itemH * 0.46);
				addTextBox(sctx, b.title, { x: tx, y: y + itemH * 0.1, w: tw, h: th }, {
					fontFace: typo.headingFont,
					fontSize: fitFontSize(b.title, tw, th, typo.sizes.cardTitle - 0.5, 11, 1.15),
					bold: true,
					colorHex: sc.textPrimary,
					valign: "ctr",
				});
				addTextBox(sctx, b.detail, { x: tx, y: y + itemH * 0.49, w: tw, h: dh }, {
					fontFace: typo.bodyFont,
					fontSize: fitFontSize(b.detail, tw, dh, typo.sizes.body - 1, 9.5, 1.22),
					colorHex: sc.textSecondary,
				});
			} else {
				addTextBox(sctx, b.title, { x: tx, y: y + 0.08, w: tw, h: itemH - 0.16 }, {
					fontFace: typo.bodyFont,
					fontSize: fitFontSize(b.title, tw, itemH - 0.16, typo.sizes.body, 10.5, 1.26),
					colorHex: sc.textPrimary,
					valign: "ctr",
				});
			}

			if (b.tag) {
				addPill(sctx, b.tag, { x: listX + listW - tagW - 0.16, y: y + (itemH - 0.28) / 2, w: tagW, h: 0.28 }, {
					fillHex: sc.surfaceAlt,
					textHex: accent,
					borderHex: accent,
					fontSize: 9.5,
				});
			}
		});
	}

	if (slide.callout) {
		const cy = bounds.y + mainH + calloutGap;
		addShape(sctx, { x: bounds.x, y: cy, w: bounds.w, h: calloutH }, {
			preset: "roundRect",
			fillHex: sc.isDark ? mixHex(p.accent, sc.bg, 0.8) : mixHex(p.accent, "FFFFFF", 0.87),
			lineHex: p.accent,
			linePt: 0.9,
			roundAdj: 18000,
		});
		const label = slide.callout.label ?? "KEY INSIGHT";
		const lw = Math.min(1.8, Math.max(1.1, visualUnits(label) * 0.13 + 0.36));
		addPill(sctx, label, { x: bounds.x + 0.16, y: cy + 0.16, w: lw, h: calloutH - 0.32 }, {
			fillHex: p.accent,
			textHex: pickReadableText(p.accent),
			fontSize: 9.5,
			roundAdj: 24000,
		});
		addTextBox(sctx, slide.callout.text, { x: bounds.x + lw + 0.32, y: cy + 0.06, w: bounds.w - lw - 0.48, h: calloutH - 0.12 }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(slide.callout.text, bounds.w - lw - 0.48, calloutH - 0.12, 12.5, 10, 1.2),
			bold: true,
			colorHex: sc.textPrimary,
			valign: "ctr",
		});
	}
}

function renderColumnCard(sctx: SlideBuildCtx, rect: Bounds, col: ColumnBlock, defaultAccent: string): void {
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const accent = col.accent ? accentColorByKey(sctx.template, col.accent) : defaultAccent;

	addStyledCard(sctx, rect, { accentColor: accent, forceStyle: "accent-top" });

	const padX = 0.28;
	const innerW = rect.w - padX * 2;
	let y = rect.y + 0.24;

	if (col.badge) {
		const bw = Math.min(innerW, Math.max(1.1, visualUnits(col.badge) * 0.13 + 0.36));
		addPill(sctx, col.badge, { x: rect.x + padX, y, w: bw, h: 0.28 }, {
			fillHex: sc.isDark ? mixHex(accent, sc.surface, 0.72) : mixHex(accent, "FFFFFF", 0.86),
			textHex: accent,
			borderHex: accent,
			fontSize: 9.5,
		});
		y += 0.38;
	}

	addTextBox(sctx, col.heading, { x: rect.x + padX, y, w: innerW, h: 0.42 }, {
		fontFace: typo.headingFont,
		fontSize: fitFontSize(col.heading, innerW, 0.42, 17, 13, 1.2),
		bold: true,
		colorHex: sc.textPrimary,
		valign: "ctr",
	});
	y += 0.48;

	if (col.summary) {
		addTextBox(sctx, col.summary, { x: rect.x + padX, y, w: innerW, h: 0.5 }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(col.summary, innerW, 0.5, 12.5, 10, 1.25),
			colorHex: sc.textSecondary,
		});
		y += 0.56;
	}

	addShape(sctx, { x: rect.x + padX, y, w: innerW, h: 0.015 }, { fillHex: sc.border });
	y += 0.16;

	const availH = Math.max(0.8, rect.y + rect.h - y - 0.18);
	const bullets = col.bullets.slice(0, 6);
	if (bullets.length > 0) {
		const rowH = availH / bullets.length;
		const fsz = Math.min(typo.sizes.body - 0.5, fitFontSize(bullets.join("\n"), innerW - 0.28, availH, 13, 10, 1.38));
		bullets.forEach((b, i) => {
			const by = y + i * rowH;
			addShape(sctx, { x: rect.x + padX, y: by + Math.min(0.14, rowH * 0.28), w: 0.11, h: 0.11 }, {
				preset: "ellipse",
				fillHex: accent,
			});
			addTextBox(sctx, b, { x: rect.x + padX + 0.22, y: by, w: innerW - 0.22, h: rowH - 0.04 }, {
				fontFace: typo.bodyFont,
				fontSize: fsz,
				colorHex: sc.textPrimary,
			});
		});
	}
}

function renderTwoColumnSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: TwoColumnSlideSpec): void {
	const p = sctx.template.palette;
	const takeawayH = slide.bottomTakeaway ? 0.62 : 0;
	const gap = slide.bottomTakeaway ? 0.2 : 0;
	const cardH = bounds.h - takeawayH - gap;
	const colGap = 0.34;
	const colW = (bounds.w - colGap) / 2;

	renderColumnCard(sctx, { x: bounds.x, y: bounds.y, w: colW, h: cardH }, slide.left, p.primary);
	renderColumnCard(sctx, { x: bounds.x + colW + colGap, y: bounds.y, w: colW, h: cardH }, slide.right, p.accent);

	if (slide.bottomTakeaway) {
		const ty = bounds.y + cardH + gap;
		addShape(sctx, { x: bounds.x, y: ty, w: bounds.w, h: takeawayH }, {
			preset: "roundRect",
			fillHex: sctx.sc.surfaceAlt,
			lineHex: p.primary,
			linePt: 0.85,
			roundAdj: 18000,
		});
		addTextBox(sctx, slide.bottomTakeaway, { x: bounds.x + 0.26, y: ty, w: bounds.w - 0.52, h: takeawayH }, {
			fontFace: sctx.template.typography.headingFont,
			fontSize: fitFontSize(slide.bottomTakeaway, bounds.w - 0.52, takeawayH, 12.5, 10, 1.2),
			bold: true,
			colorHex: sctx.sc.textPrimary,
			valign: "ctr",
		});
	}
}

function renderCardsSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: CardsSlideSpec): void {
	const cards = slide.cards.slice(0, 8);
	if (cards.length === 0) return;

	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const cols = slide.columns ?? (cards.length <= 2 ? 2 : cards.length === 3 ? 3 : cards.length === 4 ? 2 : cards.length <= 6 ? 3 : 4);
	const rows = Math.ceil(cards.length / cols);
	const gapX = 0.26;
	const gapY = 0.26;
	const cardW = (bounds.w - gapX * (cols - 1)) / cols;
	const cardH = (bounds.h - gapY * (rows - 1)) / rows;
	const accents = [p.primary, p.secondary, p.accent];

	cards.forEach((card, i) => {
		const r = Math.floor(i / cols);
		const c = i % cols;
		const x = bounds.x + c * (cardW + gapX);
		const y = bounds.y + r * (cardH + gapY);
		const accent = card.highlight ? p.accent : accents[i % accents.length];

		addStyledCard(sctx, { x, y, w: cardW, h: cardH }, { accentColor: accent, highlight: card.highlight });

		const padX = sctx.template.visual.cardStyle === "accent-left" ? 0.3 : 0.24;
		const innerW = cardW - padX - 0.22;
		let cy = y + 0.24;

		const badgeLabel = card.icon ?? card.badge ?? String(i + 1).padStart(2, "0");
		const shortIcon = visualUnits(badgeLabel) <= 2.4;

		if (shortIcon) {
			addPill(sctx, badgeLabel, { x: x + padX, y: cy, w: 0.44, h: 0.44 }, {
				fillHex: sc.isDark ? mixHex(accent, sc.surface, 0.7) : mixHex(accent, "FFFFFF", 0.85),
				textHex: accent,
				borderHex: accent,
				fontSize: 13,
				roundAdj: 24000,
			});
			if (card.metric) {
				addTextBox(sctx, card.metric, { x: x + padX + 0.56, y: cy, w: innerW - 0.56, h: 0.44 }, {
					fontFace: typo.headingFont,
					fontSize: fitFontSize(card.metric, innerW - 0.56, 0.44, 20, 13, 1.1),
					bold: true,
					colorHex: accent,
					align: "r",
					valign: "ctr",
				});
			}
			cy += 0.56;
		} else {
			const bw = Math.min(innerW, Math.max(1.0, visualUnits(badgeLabel) * 0.12 + 0.34));
			addPill(sctx, badgeLabel, { x: x + padX, y: cy, w: bw, h: 0.28 }, {
				fillHex: accent,
				textHex: pickReadableText(accent),
				fontSize: 9.5,
			});
			cy += 0.4;
			if (card.metric) {
				addTextBox(sctx, card.metric, { x: x + padX, y: cy, w: innerW, h: 0.42 }, {
					fontFace: typo.headingFont,
					fontSize: fitFontSize(card.metric, innerW, 0.42, 22, 14, 1.1),
					bold: true,
					colorHex: accent,
					valign: "ctr",
				});
				cy += 0.46;
			}
		}

		const titleH = rows === 1 ? 0.52 : 0.42;
		addTextBox(sctx, card.title, { x: x + padX, y: cy, w: innerW, h: titleH }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(card.title, innerW, titleH, typo.sizes.cardTitle, 11.5, 1.2),
			bold: true,
			colorHex: sc.textPrimary,
		});
		cy += titleH + 0.06;

		const descH = Math.max(0.45, y + cardH - cy - 0.18);
		addTextBox(sctx, card.description, { x: x + padX, y: cy, w: innerW, h: descH }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(card.description, innerW, descH, typo.sizes.body - 1, 9.5, 1.28),
			colorHex: sc.textSecondary,
		});
	});
}

function renderMetricsSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: MetricsSlideSpec): void {
	const metrics = slide.metrics.slice(0, 6);
	if (metrics.length === 0) return;

	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const insightH = slide.insight ? 0.82 : 0;
	const insightGap = slide.insight ? 0.26 : 0;
	const gridH = bounds.h - insightH - insightGap;

	const cols = metrics.length <= 4 ? metrics.length : 3;
	const rows = Math.ceil(metrics.length / cols);
	const gapX = 0.28;
	const gapY = 0.28;
	const cardW = (bounds.w - gapX * (cols - 1)) / cols;
	const cardH = Math.min(rows === 1 ? 3.4 : 2.35, (gridH - gapY * (rows - 1)) / rows);
	const startY = bounds.y + Math.max(0, (gridH - (cardH * rows + gapY * (rows - 1))) / 2);
	const accents = [p.primary, p.accent, p.secondary, p.primary];

	metrics.forEach((m, i) => {
		const r = Math.floor(i / cols);
		const c = i % cols;
		const x = bounds.x + c * (cardW + gapX);
		const y = startY + r * (cardH + gapY);
		const accent = accents[i % accents.length];

		addStyledCard(sctx, { x, y, w: cardW, h: cardH }, { accentColor: accent, forceStyle: "accent-top" });

		const pad = 0.24;
		const innerW = cardW - pad * 2;
		const valH = rows === 1 ? 1.08 : 0.82;

		addTextBox(sctx, m.value, { x: x + pad, y: y + 0.3, w: innerW, h: valH }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(m.value, innerW, valH, rows === 1 ? typo.sizes.kpiValue : 30, 18, 1.05),
			bold: true,
			colorHex: accent,
			valign: "ctr",
		});

		let cy = y + 0.3 + valH + 0.08;
		addTextBox(sctx, m.label, { x: x + pad, y: cy, w: innerW, h: 0.4 }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(m.label, innerW, 0.4, typo.sizes.kpiLabel + 1.5, 10.5, 1.2),
			bold: true,
			colorHex: sc.textPrimary,
		});
		cy += 0.44;

		if (m.delta) {
			const tc = m.trend === "up" ? p.semantic.success : m.trend === "down" ? p.semantic.danger : sc.textSecondary;
			const dt = `${m.trend === "up" ? "▲ " : m.trend === "down" ? "▼ " : "• "}${m.delta}`;
			const dw = Math.min(innerW, Math.max(1.1, visualUnits(dt) * 0.13 + 0.36));
			addPill(sctx, dt, { x: x + pad, y: cy, w: dw, h: 0.3 }, {
				fillHex: sc.isDark ? mixHex(tc, sc.surface, 0.78) : mixHex(tc, "FFFFFF", 0.86),
				textHex: tc,
				borderHex: tc,
				fontFace: typo.monoFont,
				fontSize: 10,
			});
			cy += 0.38;
		}

		if (m.detail) {
			const dh = Math.max(0.32, y + cardH - cy - 0.16);
			addTextBox(sctx, m.detail, { x: x + pad, y: cy, w: innerW, h: dh }, {
				fontFace: typo.bodyFont,
				fontSize: fitFontSize(m.detail, innerW, dh, 11.5, 9.5, 1.25),
				colorHex: sc.textSecondary,
			});
		}
	});

	if (slide.insight) {
		const iy = bounds.y + gridH + insightGap;
		addShape(sctx, { x: bounds.x, y: iy, w: bounds.w, h: insightH }, {
			preset: "roundRect",
			fillHex: sc.isDark ? mixHex(p.primary, sc.bg, 0.78) : mixHex(p.primary, "FFFFFF", 0.91),
			lineHex: p.primary,
			linePt: 0.8,
			roundAdj: 18000,
		});
		addShape(sctx, { x: bounds.x, y: iy + 0.12, w: 0.08, h: insightH - 0.24 }, { fillHex: p.primary });
		addTextBox(sctx, slide.insight, { x: bounds.x + 0.28, y: iy + 0.06, w: bounds.w - 0.5, h: insightH - 0.12 }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(slide.insight, bounds.w - 0.5, insightH - 0.12, 13, 10, 1.25),
			bold: true,
			colorHex: sc.textPrimary,
			valign: "ctr",
		});
	}
}

function renderChartSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: ChartSlideSpec): void {
	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const hasInsights = Boolean(slide.insights && slide.insights.length > 0);
	const chartCardW = hasInsights ? bounds.w * 0.63 : bounds.w;
	const insightX = bounds.x + chartCardW + 0.28;
	const insightW = bounds.w - chartCardW - 0.28;

	addStyledCard(sctx, { x: bounds.x, y: bounds.y, w: chartCardW, h: bounds.h }, {
		accentColor: p.primary,
		forceStyle: "bordered",
	});

	// Build native OOXML chart XML part & wire graphicFrame relationship
	const chartXml = buildOoxmlChartXml(slide, sctx.template, {
		textPrimary: sc.textPrimary,
		textSecondary: sc.textSecondary,
		border: sc.border,
		surface: sc.surface,
	});
	const chartPart = sctx.registerChart(chartXml);
	const relId = nextRelId(sctx.rels);
	sctx.rels.push({ id: relId, type: REL_TYPES.chart, target: chartPart.relTarget });

	const frameId = allocId(sctx);
	const cx = bounds.x + 0.18;
	const cy = bounds.y + 0.16;
	const cw = chartCardW - 0.36;
	const ch = bounds.h - 0.32;

	sctx.shapes.push(`<p:graphicFrame>
		<p:nvGraphicFramePr>
			<p:cNvPr id="${frameId}" name="Chart ${frameId}"/>
			<p:cNvGraphicFramePr/>
			<p:nvPr/>
		</p:nvGraphicFramePr>
		<p:xfrm><a:off x="${inToEmu(cx)}" y="${inToEmu(cy)}"/><a:ext cx="${inToEmu(cw)}" cy="${inToEmu(ch)}"/></p:xfrm>
		<a:graphic>
			<a:graphicData uri="${OOXML_NS.c}">
				<c:chart xmlns:c="${OOXML_NS.c}" xmlns:r="${OOXML_NS.r}" r:id="${relId}"/>
			</a:graphicData>
		</a:graphic>
	</p:graphicFrame>`);

	if (hasInsights && slide.insights) {
		const list = slide.insights.slice(0, 4);
		const gapY = 0.2;
		const cardH = (bounds.h - gapY * (list.length - 1)) / list.length;
		const accents = [p.primary, p.accent, p.secondary];

		list.forEach((ins, i) => {
			const y = bounds.y + i * (cardH + gapY);
			const accent = accents[i % accents.length];
			addStyledCard(sctx, { x: insightX, y, w: insightW, h: cardH }, {
				accentColor: accent,
				forceStyle: "accent-left",
			});

			const padL = 0.24;
			const innerW = insightW - padL - 0.18;
			if (ins.title) {
				const tH = Math.min(0.38, cardH * 0.34);
				addTextBox(sctx, ins.title, { x: insightX + padL, y: y + 0.14, w: innerW, h: tH }, {
					fontFace: typo.headingFont,
					fontSize: fitFontSize(ins.title, innerW, tH, 13.5, 10.5, 1.15),
					bold: true,
					colorHex: accent,
					valign: "ctr",
				});
				const bH = Math.max(0.34, cardH - tH - 0.32);
				addTextBox(sctx, ins.text, { x: insightX + padL, y: y + 0.18 + tH, w: innerW, h: bH }, {
					fontFace: typo.bodyFont,
					fontSize: fitFontSize(ins.text, innerW, bH, 12, 9.5, 1.24),
					colorHex: sc.textPrimary,
				});
			} else {
				addTextBox(sctx, ins.text, { x: insightX + padL, y: y + 0.12, w: innerW, h: cardH - 0.24 }, {
					fontFace: typo.bodyFont,
					fontSize: fitFontSize(ins.text, innerW, cardH - 0.24, 12.5, 9.5, 1.26),
					colorHex: sc.textPrimary,
					valign: "ctr",
				});
			}
		});
	}
}

function renderTableSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: TableSlideSpec): void {
	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const footH = slide.footnote ? 0.34 : 0;
	const tableH = bounds.h - footH - (slide.footnote ? 0.14 : 0);

	const colCount = Math.max(1, slide.headers.length);
	const rowCount = slide.rows.length + 1;
	const fontSize = Math.max(9.5, Math.min(12.5, rowCount > 7 || colCount > 5 ? 10.5 : 12));

	const colWeights = slide.headers.map((h, ci) => {
		let maxU = visualUnits(h);
		for (const row of slide.rows) maxU = Math.max(maxU, visualUnits(row[ci] ?? ""));
		return Math.max(4, Math.min(28, maxU));
	});
	const wSum = colWeights.reduce((a, b) => a + b, 0) || 1;
	const colWidthsEmu = colWeights.map((w) => inToEmu((w / wSum) * bounds.w));
	const rowHEmu = inToEmu(Math.min(0.62, Math.max(0.36, tableH / rowCount)));
	const borderEmu = ptToEmu(0.6);

	const cellBorders = `<a:lnL w="${borderEmu}"><a:solidFill><a:srgbClr val="${normalizeHex(sc.border)}"/></a:solidFill></a:lnL>
		<a:lnR w="${borderEmu}"><a:solidFill><a:srgbClr val="${normalizeHex(sc.border)}"/></a:solidFill></a:lnR>
		<a:lnT w="${borderEmu}"><a:solidFill><a:srgbClr val="${normalizeHex(sc.border)}"/></a:solidFill></a:lnT>
		<a:lnB w="${borderEmu}"><a:solidFill><a:srgbClr val="${normalizeHex(sc.border)}"/></a:solidFill></a:lnB>`;

	const makeCell = (text: string, fillHex: string, textHex: string, bold: boolean, align: "l" | "ctr", face: string, sz: number) =>
		`<a:tc>
			<a:txBody>
				<a:bodyPr/>
				<a:lstStyle/>
				<a:p><a:pPr algn="${align}"/><a:r><a:rPr lang="zh-CN" sz="${ptToHundPt(sz)}"${bold ? ' b="1"' : ""} dirty="0"><a:solidFill><a:srgbClr val="${normalizeHex(textHex)}"/></a:solidFill><a:latin typeface="${xmlEscape(face)}"/><a:ea typeface="${xmlEscape(face)}"/></a:rPr><a:t>${xmlEscape(text)}</a:t></a:r></a:p>
			</a:txBody>
			<a:tcPr anchor="ctr" marL="91440" marR="91440" marT="54864" marB="54864">${cellBorders}<a:solidFill><a:srgbClr val="${normalizeHex(fillHex)}"/></a:solidFill></a:tcPr>
		</a:tc>`;

	const headerCells = slide.headers
		.map((h, ci) => {
			const bg = slide.highlightColumn === ci ? p.accent : p.primary;
			return makeCell(h, bg, pickReadableText(bg), true, ci === 0 ? "l" : "ctr", typo.headingFont, fontSize);
		})
		.join("");

	const bodyRows = slide.rows
		.map((row, ri) => {
			const isHiRow = slide.highlightRow === ri;
			const zebra = ri % 2 === 0 ? sc.surface : sc.surfaceAlt;
			const cells = slide.headers
				.map((_, ci) => {
					const isHiCol = slide.highlightColumn === ci;
					let fill = zebra;
					if (isHiRow) fill = sc.isDark ? mixHex(p.primary, sc.surface, 0.68) : mixHex(p.primary, "FFFFFF", 0.86);
					else if (isHiCol) fill = sc.isDark ? mixHex(p.accent, sc.surface, 0.8) : mixHex(p.accent, "FFFFFF", 0.89);
					const fg = isHiCol && !sc.isDark ? p.primary : sc.textPrimary;
					return makeCell(row[ci] ?? "", fill, fg, ci === 0 || isHiRow || isHiCol, ci === 0 ? "l" : "ctr", typo.bodyFont, fontSize - 0.5);
				})
				.join("");
			return `<a:tr h="${rowHEmu}">${cells}</a:tr>`;
		})
		.join("");

	const frameId = allocId(sctx);
	const totalTableH = rowHEmu * rowCount;
	sctx.shapes.push(`<p:graphicFrame>
		<p:nvGraphicFramePr><p:cNvPr id="${frameId}" name="Table ${frameId}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
		<p:xfrm><a:off x="${inToEmu(bounds.x)}" y="${inToEmu(bounds.y)}"/><a:ext cx="${inToEmu(bounds.w)}" cy="${totalTableH}"/></p:xfrm>
		<a:graphic>
			<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
				<a:tbl>
					<a:tblPr firstRow="1" bandRow="1"/>
					<a:tblGrid>${colWidthsEmu.map((w) => `<a:gridCol w="${w}"/>`).join("")}</a:tblGrid>
					<a:tr h="${rowHEmu}">${headerCells}</a:tr>
					${bodyRows}
				</a:tbl>
			</a:graphicData>
		</a:graphic>
	</p:graphicFrame>`);

	if (slide.footnote) {
		addTextBox(sctx, slide.footnote, { x: bounds.x, y: bounds.y + bounds.h - footH, w: bounds.w, h: footH }, {
			fontFace: typo.bodyFont,
			fontSize: typo.sizes.caption,
			italic: true,
			colorHex: sc.textMuted,
			valign: "b",
		});
	}
}

function renderTimelineSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: TimelineSlideSpec): void {
	const steps = slide.steps.slice(0, 6);
	if (steps.length === 0) return;

	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const gap = 0.22;
	const itemW = (bounds.w - gap * (steps.length - 1)) / steps.length;
	const axisY = bounds.y + 1.05;

	addShape(sctx, { x: bounds.x + itemW / 2, y: axisY - 0.03, w: Math.max(0.4, bounds.w - itemW), h: 0.06 }, {
		fillHex: sc.border,
	});

	steps.forEach((st, i) => {
		const x = bounds.x + i * (itemW + gap);
		const cx = x + itemW / 2;
		const nodeClr = st.status === "done" ? p.semantic.success : st.status === "active" ? p.accent : p.primary;

		const pillW = Math.min(itemW - 0.1, 1.85);
		addPill(sctx, st.period, { x: cx - pillW / 2, y: bounds.y + 0.12, w: pillW, h: 0.42 }, {
			fillHex: st.status === "active" ? p.accent : sc.surfaceAlt,
			textHex: st.status === "active" ? pickReadableText(p.accent) : nodeClr,
			borderHex: nodeClr,
			fontFace: typo.monoFont,
			fontSize: fitFontSize(st.period, pillW - 0.12, 0.42, 11, 8.5, 1.1),
		});

		const nodeSz = st.status === "active" ? 0.42 : 0.34;
		addShape(sctx, { x: cx - nodeSz / 2, y: axisY - nodeSz / 2, w: nodeSz, h: nodeSz }, {
			preset: "ellipse",
			fillHex: st.status === "upcoming" ? sc.bg : nodeClr,
			lineHex: nodeClr,
			linePt: 2.2,
		});
		addTextBox(sctx, st.status === "done" ? "✓" : String(i + 1), { x: cx - nodeSz / 2, y: axisY - nodeSz / 2, w: nodeSz, h: nodeSz }, {
			fontFace: typo.monoFont,
			fontSize: 10,
			bold: true,
			colorHex: st.status === "upcoming" ? nodeClr : pickReadableText(nodeClr),
			align: "ctr",
			valign: "ctr",
		});

		addShape(sctx, { x: cx - 0.01, y: axisY + nodeSz / 2, w: 0.02, h: 0.24 }, { fillHex: nodeClr });

		const cardY = axisY + nodeSz / 2 + 0.24;
		const cardH = Math.max(1.8, bounds.y + bounds.h - cardY);
		addStyledCard(sctx, { x, y: cardY, w: itemW, h: cardH }, {
			accentColor: nodeClr,
			highlight: st.status === "active",
			forceStyle: "accent-top",
		});

		const innerW = itemW - 0.32;
		addTextBox(sctx, st.title, { x: x + 0.16, y: cardY + 0.22, w: innerW, h: 0.56 }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(st.title, innerW, 0.56, 14, 10.5, 1.2),
			bold: true,
			colorHex: sc.textPrimary,
		});
		addTextBox(sctx, st.description, { x: x + 0.16, y: cardY + 0.84, w: innerW, h: Math.max(0.6, cardH - 1.02) }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(st.description, innerW, Math.max(0.6, cardH - 1.02), 11.5, 9, 1.28),
			colorHex: sc.textSecondary,
		});
	});
}

function renderProcessSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: ProcessSlideSpec): void {
	const steps = slide.steps.slice(0, 5);
	if (steps.length === 0) return;

	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const arrowW = 0.36;
	const cardW = (bounds.w - arrowW * (steps.length - 1)) / steps.length;
	const cardH = Math.min(bounds.h, 4.4);
	const startY = bounds.y + (bounds.h - cardH) / 2;
	const accents = [p.primary, p.secondary, p.accent];

	steps.forEach((st, i) => {
		const x = bounds.x + i * (cardW + arrowW);
		const accent = accents[i % accents.length];

		addStyledCard(sctx, { x, y: startY, w: cardW, h: cardH }, { accentColor: accent, forceStyle: "accent-top" });

		const badgeW = Math.min(cardW - 0.4, 1.35);
		addPill(sctx, st.step ?? `STEP ${String(i + 1).padStart(2, "0")}`, { x: x + 0.2, y: startY + 0.26, w: badgeW, h: 0.32 }, {
			fillHex: accent,
			textHex: pickReadableText(accent),
			fontFace: typo.monoFont,
			fontSize: 9.5,
		});

		const innerW = cardW - 0.4;
		addTextBox(sctx, st.title, { x: x + 0.2, y: startY + 0.74, w: innerW, h: 0.62 }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(st.title, innerW, 0.62, 15.5, 11, 1.2),
			bold: true,
			colorHex: sc.textPrimary,
		});

		const delivReserve = st.deliverable ? 0.68 : 0.18;
		const descH = Math.max(0.8, cardH - 1.44 - delivReserve);
		addTextBox(sctx, st.description, { x: x + 0.2, y: startY + 1.42, w: innerW, h: descH }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(st.description, innerW, descH, 12, 9.5, 1.28),
			colorHex: sc.textSecondary,
		});

		if (st.deliverable) {
			addPill(sctx, `交付: ${st.deliverable}`, { x: x + 0.18, y: startY + cardH - 0.56, w: cardW - 0.36, h: 0.38 }, {
				fillHex: sc.surfaceAlt,
				textHex: accent,
				borderHex: sc.border,
				fontFace: typo.bodyFont,
				fontSize: fitFontSize(`交付: ${st.deliverable}`, cardW - 0.48, 0.38, 10, 8.5, 1.15),
				roundAdj: 18000,
			});
		}

		if (i < steps.length - 1) {
			addShape(sctx, { x: x + cardW + 0.06, y: startY + cardH / 2 - 0.18, w: arrowW - 0.12, h: 0.36 }, {
				preset: "chevron",
				fillHex: p.accent,
			});
		}
	});
}

function renderComparisonSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: ComparisonSlideSpec): void {
	const options = slide.options.slice(0, 4);
	if (options.length === 0) return;

	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;
	const gap = 0.26;
	const colW = (bounds.w - gap * (options.length - 1)) / options.length;

	options.forEach((opt, i) => {
		const x = bounds.x + i * (colW + gap);
		const accent = opt.recommended ? p.accent : i === 0 ? p.primary : p.secondary;

		addStyledCard(sctx, { x, y: bounds.y, w: colW, h: bounds.h }, {
			accentColor: accent,
			highlight: opt.recommended,
			forceStyle: "accent-top",
		});

		const pad = 0.24;
		const innerW = colW - pad * 2;
		let y = bounds.y + 0.24;

		const badgeText = opt.badge ?? (opt.recommended ? "★ 推荐方案" : undefined);
		if (badgeText) {
			const bw = Math.min(innerW, Math.max(1.2, visualUnits(badgeText) * 0.13 + 0.36));
			addPill(sctx, badgeText, { x: x + pad, y, w: bw, h: 0.28 }, {
				fillHex: accent,
				textHex: pickReadableText(accent),
				fontSize: 9.5,
			});
			y += 0.38;
		}

		addTextBox(sctx, opt.name, { x: x + pad, y, w: innerW, h: 0.42 }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(opt.name, innerW, 0.42, 16.5, 12, 1.15),
			bold: true,
			colorHex: sc.textPrimary,
		});
		y += 0.44;

		if (opt.subtitle) {
			addTextBox(sctx, opt.subtitle, { x: x + pad, y, w: innerW, h: 0.34 }, {
				fontFace: typo.bodyFont,
				fontSize: 11,
				colorHex: sc.textSecondary,
			});
			y += 0.38;
		}

		addShape(sctx, { x: x + pad, y, w: innerW, h: 0.015 }, { fillHex: sc.border });
		y += 0.16;

		if (opt.items && opt.items.length > 0) {
			const availH = Math.max(1.0, bounds.y + bounds.h - y - 0.18);
			const rowH = Math.min(0.56, availH / opt.items.length);
			for (const kv of opt.items) {
				addTextBox(sctx, kv.label, { x: x + pad, y, w: innerW * 0.44, h: rowH - 0.04 }, {
					fontFace: typo.bodyFont,
					fontSize: 10.5,
					colorHex: sc.textMuted,
					valign: "ctr",
				});
				addTextBox(sctx, kv.value, { x: x + pad + innerW * 0.45, y, w: innerW * 0.55, h: rowH - 0.04 }, {
					fontFace: typo.headingFont,
					fontSize: fitFontSize(kv.value, innerW * 0.55, rowH - 0.04, 11.5, 9, 1.15),
					bold: true,
					colorHex: sc.textPrimary,
					align: "r",
					valign: "ctr",
				});
				y += rowH;
			}
			return;
		}

		const lines = [
			...(opt.pros ?? []).map((txt) => ({ sym: "✓", clr: p.semantic.success, txt })),
			...(opt.cons ?? []).map((txt) => ({ sym: "✕", clr: p.semantic.danger, txt })),
		];
		if (lines.length > 0) {
			const availH = Math.max(1.0, bounds.y + bounds.h - y - 0.18);
			const rowH = availH / lines.length;
			for (const ln of lines) {
				addTextBox(sctx, ln.sym, { x: x + pad, y, w: 0.24, h: rowH }, {
					fontFace: typo.headingFont,
					fontSize: 12,
					bold: true,
					colorHex: ln.clr,
				});
				addTextBox(sctx, ln.txt, { x: x + pad + 0.26, y, w: innerW - 0.26, h: rowH }, {
					fontFace: typo.bodyFont,
					fontSize: fitFontSize(ln.txt, innerW - 0.26, rowH, 12, 9.5, 1.24),
					colorHex: sc.textPrimary,
				});
				y += rowH;
			}
		}
	});
}

function renderQuoteSlide(sctx: SlideBuildCtx, slide: QuoteSlideSpec): void {
	const W = sctx.template.canvas.width;
	const H = sctx.template.canvas.height;
	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;

	const cardW = W - 2.2;
	const cardH = H - 2.3;
	const cardX = (W - cardW) / 2;
	const cardY = (H - cardH) / 2 - 0.1;

	addStyledCard(sctx, { x: cardX, y: cardY, w: cardW, h: cardH }, {
		accentColor: p.accent,
		forceStyle: "accent-left",
	});

	addTextBox(sctx, "“", { x: cardX + 0.42, y: cardY + 0.15, w: 1.3, h: 1.3 }, {
		fontFace: "Georgia",
		fontSize: 92,
		bold: true,
		colorHex: mixHex(p.accent, sc.surface, 0.55),
	});

	const quoteX = cardX + 0.85;
	const quoteW = cardW - 1.5;
	const quoteH = cardH - 2.15;

	addTextBox(sctx, slide.quote, { x: quoteX, y: cardY + 0.95, w: quoteW, h: quoteH }, {
		fontFace: typo.headingFont,
		fontSize: fitFontSize(slide.quote, quoteW, quoteH, typo.sizes.quote, 15, 1.42),
		bold: true,
		colorHex: sc.textPrimary,
		valign: "ctr",
		lineSpacingPct: 132,
	});

	const attrY = cardY + cardH - 1.02;
	addShape(sctx, { x: quoteX, y: attrY - 0.14, w: 0.72, h: 0.045 }, { fillHex: p.accent });

	if (slide.author) {
		addTextBox(sctx, slide.role ? `${slide.author}  ·  ${slide.role}` : slide.author, { x: quoteX, y: attrY, w: quoteW, h: 0.34 }, {
			fontFace: typo.headingFont,
			fontSize: 13.5,
			bold: true,
			colorHex: p.primary,
		});
	}
	if (slide.context) {
		addTextBox(sctx, slide.context, { x: quoteX, y: attrY + 0.34, w: quoteW, h: 0.3 }, {
			fontFace: typo.bodyFont,
			fontSize: 11,
			colorHex: sc.textMuted,
		});
	}
}

function readImageDimensions(buf: Buffer): { width: number; height: number } | undefined {
	// PNG header
	if (buf.length >= 24 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) {
		return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) };
	}
	// JPEG SOF0/SOF2
	if (buf.length >= 4 && buf[0] === 0xff && buf[1] === 0xd8) {
		let offset = 2;
		while (offset + 8 < buf.length) {
			if (buf[offset] !== 0xff) break;
			const marker = buf[offset + 1];
			const len = buf.readUInt16BE(offset + 2);
			if (marker === 0xc0 || marker === 0xc2) {
				return { height: buf.readUInt16BE(offset + 5), width: buf.readUInt16BE(offset + 7) };
			}
			offset += 2 + len;
		}
	}
	return undefined;
}

async function renderImageTextSlide(sctx: SlideBuildCtx, bounds: Bounds, slide: ImageTextSlideSpec): Promise<void> {
	const p = sctx.template.palette;
	const typo = sctx.template.typography;
	const sc = sctx.sc;

	const gap = 0.36;
	const imgW = bounds.w * 0.48;
	const textW = bounds.w - imgW - gap;
	const imgLeft = (slide.imagePosition ?? "left") === "left";
	const imgX = imgLeft ? bounds.x : bounds.x + textW + gap;
	const textX = imgLeft ? bounds.x + imgW + gap : bounds.x;

	const captionH = slide.imageCaption ? 0.34 : 0;
	const frameH = bounds.h - captionH - (slide.imageCaption ? 0.08 : 0);

	addStyledCard(sctx, { x: imgX, y: bounds.y, w: imgW, h: frameH }, {
		accentColor: p.primary,
		forceStyle: "bordered",
	});

	let imgBuf: Buffer | undefined;
	let imgExt = "png";

	if (slide.imagePath) {
		if (slide.imagePath.startsWith("data:image/")) {
			const match = slide.imagePath.match(/^data:image\/([a-zA-Z0-9+.-]+);base64,(.+)$/);
			if (match) {
				imgExt = match[1].toLowerCase() === "jpeg" ? "jpg" : match[1].toLowerCase();
				imgBuf = Buffer.from(match[2], "base64");
			}
		} else {
			const resolved = resolveToolPath(sctx.cwd, slide.imagePath);
			if (existsSync(resolved)) {
				imgBuf = await readFile(resolved);
				const e = extname(resolved).replace(".", "").toLowerCase();
				if (e) imgExt = e === "jpeg" ? "jpg" : e;
			} else {
				sctx.warnings.push(`图片未找到，已自动使用视觉占位框：${slide.imagePath}`);
			}
		}
	}

	if (imgBuf && imgBuf.length > 0) {
		const media = sctx.registerImage(imgBuf, imgExt);
		const relId = nextRelId(sctx.rels);
		sctx.rels.push({ id: relId, type: REL_TYPES.image, target: media.relTarget });

		const boxW = imgW - 0.28;
		const boxH = frameH - 0.28;
		let drawW = boxW;
		let drawH = boxH;
		const dims = readImageDimensions(imgBuf);
		if (dims && dims.width > 0 && dims.height > 0) {
			const scale = Math.min(boxW / dims.width, boxH / dims.height);
			drawW = dims.width * scale;
			drawH = dims.height * scale;
		}
		const drawX = imgX + 0.14 + (boxW - drawW) / 2;
		const drawY = bounds.y + 0.14 + (boxH - drawH) / 2;
		const picId = allocId(sctx);

		sctx.shapes.push(`<p:pic>
			<p:nvPicPr><p:cNvPr id="${picId}" name="Picture ${picId}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
			<p:blipFill><a:blip r:id="${relId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
			<p:spPr><a:xfrm><a:off x="${inToEmu(drawX)}" y="${inToEmu(drawY)}"/><a:ext cx="${inToEmu(drawW)}" cy="${inToEmu(drawH)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
		</p:pic>`);
	} else {
		addShape(sctx, { x: imgX + 0.2, y: bounds.y + 0.2, w: imgW - 0.4, h: frameH - 0.4 }, {
			preset: "roundRect",
			fillHex: sc.surfaceAlt,
			lineHex: p.primary,
			linePt: 1,
			lineDash: "dash",
			roundAdj: 8000,
		});
		addShape(sctx, { x: imgX + imgW / 2 - 0.55, y: bounds.y + frameH / 2 - 0.85, w: 1.1, h: 1.1 }, {
			preset: "ellipse",
			fillHex: mixHex(p.primary, sc.surfaceAlt, 0.78),
			lineHex: p.primary,
			linePt: 0.9,
		});
		addTextBox(sctx, "IMG", { x: imgX + imgW / 2 - 0.55, y: bounds.y + frameH / 2 - 0.85, w: 1.1, h: 1.1 }, {
			fontFace: typo.monoFont,
			fontSize: 14,
			bold: true,
			colorHex: p.primary,
			align: "ctr",
			valign: "ctr",
		});
		addTextBox(sctx, slide.imageCaption ?? "在此替换为产品截图 / 概念插图 / 现场照片", {
			x: imgX + 0.45,
			y: bounds.y + frameH / 2 + 0.42,
			w: imgW - 0.9,
			h: 0.72,
		}, {
			fontFace: typo.bodyFont,
			fontSize: 11.5,
			colorHex: sc.textSecondary,
			align: "ctr",
		});
	}

	if (slide.imageCaption) {
		addTextBox(sctx, slide.imageCaption, { x: imgX, y: bounds.y + frameH + 0.08, w: imgW, h: captionH }, {
			fontFace: typo.bodyFont,
			fontSize: 10,
			italic: true,
			colorHex: sc.textMuted,
			align: "ctr",
			valign: "ctr",
		});
	}

	addStyledCard(sctx, { x: textX, y: bounds.y, w: textW, h: bounds.h }, {
		accentColor: p.accent,
		forceStyle: "accent-left",
	});

	const pad = 0.3;
	const innerW = textW - pad * 2;
	let y = bounds.y + 0.3;

	if (slide.heading) {
		addTextBox(sctx, slide.heading, { x: textX + pad, y, w: innerW, h: 0.52 }, {
			fontFace: typo.headingFont,
			fontSize: fitFontSize(slide.heading, innerW, 0.52, 18, 13, 1.2),
			bold: true,
			colorHex: sc.textPrimary,
		});
		y += 0.62;
	}

	if (slide.body) {
		const bodyH = slide.bullets && slide.bullets.length > 0 ? 1.22 : bounds.h - (y - bounds.y) - 0.3;
		addTextBox(sctx, slide.body, { x: textX + pad, y, w: innerW, h: bodyH }, {
			fontFace: typo.bodyFont,
			fontSize: fitFontSize(slide.body, innerW, bodyH, typo.sizes.body, 10.5, 1.32),
			colorHex: sc.textSecondary,
		});
		y += bodyH + 0.16;
	}

	if (slide.bullets && slide.bullets.length > 0) {
		const availH = Math.max(0.8, bounds.y + bounds.h - y - 0.24);
		const rowH = availH / slide.bullets.length;
		for (const item of slide.bullets) {
			addShape(sctx, { x: textX + pad, y: y + 0.12, w: 0.11, h: 0.11 }, { preset: "ellipse", fillHex: p.accent });
			addTextBox(sctx, item, { x: textX + pad + 0.22, y, w: innerW - 0.22, h: rowH - 0.04 }, {
				fontFace: typo.bodyFont,
				fontSize: fitFontSize(item, innerW - 0.22, rowH - 0.04, 12.5, 10, 1.26),
				colorHex: sc.textPrimary,
			});
			y += rowH;
		}
	}
}

/* ============================================================================
 * Slide XML & Notes Slide Serialization
 * ========================================================================== */

function serializeSlideXml(shapes: string[], bgOverrideHex?: string): string {
	const bgXml = bgOverrideHex
		? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${normalizeHex(bgOverrideHex)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
		: "";
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}">
	<p:cSld>
		${bgXml}
		<p:spTree>
			<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
			<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
			${shapes.join("\n")}
		</p:spTree>
	</p:cSld>
	<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}

function serializeNotesSlideXml(notesText: string): string {
	const paras = notesText
		.split(/\r?\n/)
		.map(
			(line) =>
				`<a:p><a:r><a:rPr lang="zh-CN" dirty="0"/><a:t>${xmlEscape(line)}</a:t></a:r></a:p>`,
		)
		.join("");

	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}">
	<p:cSld>
		<p:spTree>
			<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
			<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
			<p:sp>
				<p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
				<p:spPr/>
			</p:sp>
			<p:sp>
				<p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
				<p:spPr/>
				<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody>
			</p:sp>
		</p:spTree>
	</p:cSld>
	<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>`;
}

function insertSldIdLstInPresentationXml(presXml: string, sldIdEntries: string[]): string {
	// Remove any previous sldIdLst first
	const cleaned = presXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/g, "").replace(/<p:sldIdLst\s*\/>/g, "");
	const block = sldIdEntries.length > 0 ? `<p:sldIdLst>${sldIdEntries.join("")}</p:sldIdLst>` : `<p:sldIdLst/>`;

	// PowerPoint requires sldIdLst immediately after sldMasterIdLst (before notesMasterIdLst and sldSz)
	if (/<\/p:sldMasterIdLst>/.test(cleaned)) {
		return cleaned.replace("</p:sldMasterIdLst>", `</p:sldMasterIdLst>${block}`);
	}
	if (/<p:notesMasterIdLst\b/.test(cleaned)) {
		return cleaned.replace(/<p:notesMasterIdLst\b/, `${block}<p:notesMasterIdLst`);
	}
	if (/<p:sldSz\b/.test(cleaned)) {
		return cleaned.replace(/<p:sldSz\b/, `${block}<p:sldSz`);
	}
	return cleaned.replace("</p:presentation>", `${block}</p:presentation>`);
}

/* ============================================================================
 * Public Entry: Compose a Deck Directly Onto an Office .potx Template
 * ========================================================================== */

export async function composeDeckWithOfficeTemplate(
	deck: DeckSpec,
	template: PptTemplate,
	options: ComposePptxOptions,
): Promise<ComposePptxResult> {
	const zip = await JSZip.loadAsync(options.potxBuffer);
	const parsed = await parseOfficeTemplateBuffer(options.potxBuffer, {
		sourceKind: template.office?.sourceKind ?? "generated-potx",
	});

	const layouts = parsed.office.layouts;
	const isImportedOffice = template.office?.sourceKind === "imported-office";
	const hasNotesMaster = Boolean(zip.file("ppt/notesMasters/notesMaster1.xml"));

	const ctXml = await zip.file("[Content_Types].xml")?.async("string");
	if (!ctXml) throw new Error("无效的 Office 模板文件：缺少 [Content_Types].xml");
	const ct = parseContentTypesXml(ctXml);

	// Convert template Content-Type (.potx) -> presentation Content-Type (.pptx)
	ct.overrides.set("/ppt/presentation.xml", CONTENT_TYPES.pptxMain);

	// Clean any sample slides & notes from the base .potx while keeping 100% of masters, layouts, themes, media
	for (const fileName of Object.keys(zip.files)) {
		if (
			/^ppt\/slides\/slide\d+\.xml$/.test(fileName) ||
			/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(fileName) ||
			/^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(fileName) ||
			/^ppt\/notesSlides\/_rels\/notesSlide\d+\.xml\.rels$/.test(fileName)
		) {
			zip.remove(fileName);
			ct.overrides.delete(`/${fileName}`);
		}
	}

	const presRelsXml = await zip.file("ppt/_rels/presentation.xml.rels")?.async("string");
	const presRels = parseRelsXml(presRelsXml).filter((r) => r.type !== REL_TYPES.slide);

	const presXml = await zip.file("ppt/presentation.xml")?.async("string");
	if (!presXml) throw new Error("无效的 Office 模板文件：缺少 ppt/presentation.xml");

	const cwd = options.cwd ?? process.cwd();
	const warnings: string[] = [];
	const usedOfficeLayouts: ComposePptxResult["usedOfficeLayouts"] = [];
	const sldIdEntries: string[] = [];

	let chartCounter = 0;
	let imageCounter = 0;
	let notesCounter = 0;

	const registerChart = (xml: string) => {
		chartCounter += 1;
		const fileName = `pptstudio_chart_${chartCounter}.xml`;
		const partPath = `ppt/charts/${fileName}`;
		zip.file(partPath, xml);
		ct.overrides.set(`/${partPath}`, CONTENT_TYPES.chart);
		return { partPath, relTarget: `../charts/${fileName}` };
	};

	const registerImage = (buf: Buffer, ext: string) => {
		imageCounter += 1;
		const cleanExt = ext.replace(/^\./, "").toLowerCase() || "png";
		const fileName = `pptstudio_img_${imageCounter}.${cleanExt}`;
		const partPath = `ppt/media/${fileName}`;
		zip.file(partPath, buf);
		const mime = cleanExt === "jpg" || cleanExt === "jpeg" ? "image/jpeg" : `image/${cleanExt}`;
		if (!ct.defaults.has(cleanExt)) ct.defaults.set(cleanExt, mime);
		return { partPath, relTarget: `../media/${fileName}` };
	};

	const totalSlides = deck.slides.length;

	for (let i = 0; i < totalSlides; i++) {
		const slide = deck.slides[i];
		const slideNo = i + 1;
		const officeLayout = pickOfficeLayout(layouts, slide);
		const sc = resolveSlideColors(template, slide);

		usedOfficeLayouts.push({
			slideNumber: slideNo,
			semanticLayout: slide.layout,
			officeLayoutName: officeLayout.name,
			officeLayoutFile: officeLayout.fileName,
		});

		const slideRels: OoxmlRel[] = [
			{
				id: "rId1",
				type: REL_TYPES.slideLayout,
				target: `../slideLayouts/${officeLayout.fileName}`,
			},
		];

		const sctx: SlideBuildCtx = {
			template,
			deck,
			sc,
			officeLayout,
			isImportedOffice,
			shapes: [],
			rels: slideRels,
			nextShapeId: 10,
			cwd,
			warnings,
			registerChart,
			registerImage,
		};

		switch (slide.layout) {
			case "cover":
				renderCoverSlide(sctx, slide);
				break;
			case "section":
				renderSectionSlide(sctx, slide);
				break;
			case "closing":
				renderClosingSlide(sctx, slide);
				break;
			case "quote":
				renderQuoteSlide(sctx, slide);
				drawFooterChrome(sctx, slide, i, totalSlides);
				break;
			default: {
				const bounds = drawContentHeader(sctx, slide);
				switch (slide.layout) {
					case "agenda":
						renderAgendaSlide(sctx, bounds, slide);
						break;
					case "content":
						renderContentSlide(sctx, bounds, slide);
						break;
					case "two_column":
						renderTwoColumnSlide(sctx, bounds, slide);
						break;
					case "cards":
						renderCardsSlide(sctx, bounds, slide);
						break;
					case "metrics":
						renderMetricsSlide(sctx, bounds, slide);
						break;
					case "chart":
						renderChartSlide(sctx, bounds, slide);
						break;
					case "table":
						renderTableSlide(sctx, bounds, slide);
						break;
					case "timeline":
						renderTimelineSlide(sctx, bounds, slide);
						break;
					case "process":
						renderProcessSlide(sctx, bounds, slide);
						break;
					case "comparison":
						renderComparisonSlide(sctx, bounds, slide);
						break;
					case "image_text":
						await renderImageTextSlide(sctx, bounds, slide);
						break;
				}
				drawFooterChrome(sctx, slide, i, totalSlides);
				break;
			}
		}

		// Optional speaker notes
		if (slide.notes && slide.notes.trim()) {
			notesCounter += 1;
			const notesFile = `notesSlide${notesCounter}.xml`;
			const notesPart = `ppt/notesSlides/${notesFile}`;
			zip.file(notesPart, serializeNotesSlideXml(slide.notes.trim()));
			const notesRels: OoxmlRel[] = [
				{ id: "rId1", type: REL_TYPES.slide, target: `../slides/slide${slideNo}.xml` },
			];
			if (hasNotesMaster) {
				notesRels.push({ id: "rId2", type: REL_TYPES.notesMaster, target: "../notesMasters/notesMaster1.xml" });
			}
			zip.file(`ppt/notesSlides/_rels/${notesFile}.rels`, serializeRelsXml(notesRels));
			ct.overrides.set(`/${notesPart}`, CONTENT_TYPES.notesSlide);

			const noteRelId = nextRelId(sctx.rels);
			sctx.rels.push({ id: noteRelId, type: REL_TYPES.notesSlide, target: `../notesSlides/${notesFile}` });
		}

		// Explicit background override only if requested by slide (never cover master background otherwise!)
		const bgOverride = slide.backgroundOverride && slide.backgroundOverride !== "default" ? sc.bg : undefined;
		const slidePart = `ppt/slides/slide${slideNo}.xml`;
		zip.file(slidePart, serializeSlideXml(sctx.shapes, bgOverride));
		zip.file(`ppt/slides/_rels/slide${slideNo}.xml.rels`, serializeRelsXml(sctx.rels));
		ct.overrides.set(`/${slidePart}`, CONTENT_TYPES.slide);

		const presRelId = nextRelId(presRels);
		presRels.push({ id: presRelId, type: REL_TYPES.slide, target: `slides/slide${slideNo}.xml` });
		sldIdEntries.push(`<p:sldId id="${256 + i}" r:id="${presRelId}"/>`);
	}

	// Update presentation.xml, presentation.xml.rels, [Content_Types].xml, and docProps
	zip.file("ppt/presentation.xml", insertSldIdLstInPresentationXml(presXml, sldIdEntries));
	zip.file("ppt/_rels/presentation.xml.rels", serializeRelsXml(presRels));
	zip.file("[Content_Types].xml", serializeContentTypesXml(ct));

	const coreXml = await zip.file("docProps/core.xml")?.async("string");
	if (coreXml && deck.metadata.title) {
		const updatedCore = /<dc:title>[\s\S]*?<\/dc:title>/.test(coreXml)
			? coreXml.replace(/<dc:title>[\s\S]*?<\/dc:title>/, `<dc:title>${xmlEscape(deck.metadata.title)}</dc:title>`)
			: coreXml;
		zip.file("docProps/core.xml", updatedCore);
	}
	const appXml = await zip.file("docProps/app.xml")?.async("string");
	if (appXml) {
		const updatedApp = appXml.replace(/<Slides>\d+<\/Slides>/, `<Slides>${totalSlides}</Slides>`);
		zip.file("docProps/app.xml", updatedApp);
	}

	const outputBuffer = await zip.generateAsync({
		type: "nodebuffer",
		compression: "DEFLATE",
		compressionOptions: { level: 6 },
	});

	const resolvedOut = resolveToolPath(cwd, options.outputPath);
	await mkdir(dirname(resolvedOut), { recursive: true });
	await writeFile(resolvedOut, outputBuffer);

	return {
		outputPath: resolvedOut,
		slideCount: totalSlides,
		byteLength: outputBuffer.byteLength,
		usedOfficeLayouts,
		warnings,
	};
}

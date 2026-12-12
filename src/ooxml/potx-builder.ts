import JSZip from "jszip";
import type { PptTemplate } from "../types.ts";
import { mixHex, normalizeHex, pickReadableText } from "../utils/color.ts";
import {
	CONTENT_TYPES,
	inToEmu,
	OOXML_NS,
	ptToHundPt,
	REL_TYPES,
	serializeContentTypesXml,
	serializeRelsXml,
	xmlEscape,
} from "./xml-utils.ts";

interface RectEmu {
	x: number;
	y: number;
	cx: number;
	cy: number;
}

function rectIn(x: number, y: number, w: number, h: number): RectEmu {
	return { x: inToEmu(x), y: inToEmu(y), cx: inToEmu(w), cy: inToEmu(h) };
}

function shapeRectXml(
	id: number,
	name: string,
	r: RectEmu,
	fillHex: string,
	options?: {
		preset?: "rect" | "roundRect" | "ellipse";
		alphaPct?: number; // 0..100000 (100000 = opaque)
		lineHex?: string;
		lineWidthEmu?: number;
		roundAdj?: number;
	},
): string {
	const prst = options?.preset ?? "rect";
	const alphaTag =
		options?.alphaPct !== undefined && options.alphaPct < 100000
			? `<a:alpha val="${Math.max(0, Math.min(100000, Math.round(options.alphaPct)))}"/>`
			: "";
	const fillXml =
		options?.alphaPct === 0
			? `<a:noFill/>`
			: `<a:solidFill><a:srgbClr val="${normalizeHex(fillHex)}">${alphaTag}</a:srgbClr></a:solidFill>`;
	const lineXml = options?.lineHex
		? `<a:ln w="${options.lineWidthEmu ?? 12700}"><a:solidFill><a:srgbClr val="${normalizeHex(options.lineHex)}"/></a:solidFill></a:ln>`
		: `<a:ln><a:noFill/></a:ln>`;
	const avLst =
		prst === "roundRect" && options?.roundAdj !== undefined
			? `<a:avLst><a:gd name="adj" fmla="val ${Math.round(options.roundAdj)}"/></a:avLst>`
			: `<a:avLst/>`;

	return `<p:sp>
		<p:nvSpPr>
			<p:cNvPr id="${id}" name="${xmlEscape(name)}"/>
			<p:cNvSpPr/>
			<p:nvPr/>
		</p:nvSpPr>
		<p:spPr>
			<a:xfrm><a:off x="${r.x}" y="${r.y}"/><a:ext cx="${r.cx}" cy="${r.cy}"/></a:xfrm>
			<a:prstGeom prst="${prst}">${avLst}</a:prstGeom>
			${fillXml}
			${lineXml}
		</p:spPr>
		<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>
	</p:sp>`;
}

function placeholderShapeXml(
	id: number,
	name: string,
	phType: string,
	r: RectEmu,
	options?: {
		idx?: number;
		fontSizePt?: number;
		bold?: boolean;
		colorHex?: string;
		fontFace?: string;
		align?: "l" | "ctr" | "r";
		anchor?: "t" | "ctr" | "b";
		samplePrompt?: string;
	},
): string {
	const idxAttr = options?.idx !== undefined ? ` idx="${options.idx}"` : "";
	const align = options?.align ?? "l";
	const anchor = options?.anchor ?? "t";
	const sz = ptToHundPt(options?.fontSizePt ?? 16);
	const b = options?.bold ? ' b="1"' : "";
	const clrXml = options?.colorHex
		? `<a:solidFill><a:srgbClr val="${normalizeHex(options.colorHex)}"/></a:solidFill>`
		: "";
	const fontXml = options?.fontFace
		? `<a:latin typeface="${xmlEscape(options.fontFace)}"/><a:ea typeface="${xmlEscape(options.fontFace)}"/>`
		: "";
	const runOrEnd = options?.samplePrompt
		? `<a:r><a:rPr lang="zh-CN" sz="${sz}"${b}>${clrXml}${fontXml}</a:rPr><a:t>${xmlEscape(options.samplePrompt)}</a:t></a:r>`
		: `<a:endParaRPr lang="zh-CN" sz="${sz}"${b}>${clrXml}${fontXml}</a:endParaRPr>`;

	return `<p:sp>
		<p:nvSpPr>
			<p:cNvPr id="${id}" name="${xmlEscape(name)}"/>
			<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
			<p:nvPr><p:ph type="${xmlEscape(phType)}"${idxAttr}/></p:nvPr>
		</p:nvSpPr>
		<p:spPr>
			<a:xfrm><a:off x="${r.x}" y="${r.y}"/><a:ext cx="${r.cx}" cy="${r.cy}"/></a:xfrm>
		</p:spPr>
		<p:txBody>
			<a:bodyPr anchor="${anchor}" lIns="45720" tIns="22860" rIns="45720" bIns="22860" wrap="square"/>
			<a:lstStyle>
				<a:lvl1pPr algn="${align}"><a:defRPr sz="${sz}"${b}>${clrXml}${fontXml}</a:defRPr></a:lvl1pPr>
			</a:lstStyle>
			<a:p><a:pPr algn="${align}"/>${runOrEnd}</a:p>
		</p:txBody>
	</p:sp>`;
}

function buildThemeXml(template: PptTemplate): string {
	const p = template.palette;
	const t = template.typography;
	const chart = p.chartPalette;
	const acc = (i: number, fb: string) => normalizeHex(chart[i], fb);

	// In OOXML, dk1/lt1 represent dark/light text & background slots.
	// We map them cleanly to the template's real light/dark palette so Office theme pickers match 100%!
	const lt1 = p.mode === "dark" ? p.background : p.background;
	const dk1 = p.mode === "dark" ? p.textPrimary : p.textPrimary;
	const lt2 = p.surface;
	const dk2 = p.secondary;

	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="${OOXML_NS.a}" name="${xmlEscape(template.name)}">
	<a:themeElements>
		<a:clrScheme name="${xmlEscape(template.id)}">
			<a:dk1><a:srgbClr val="${normalizeHex(dk1)}"/></a:dk1>
			<a:lt1><a:srgbClr val="${normalizeHex(lt1)}"/></a:lt1>
			<a:dk2><a:srgbClr val="${normalizeHex(dk2)}"/></a:dk2>
			<a:lt2><a:srgbClr val="${normalizeHex(lt2)}"/></a:lt2>
			<a:accent1><a:srgbClr val="${normalizeHex(p.primary)}"/></a:accent1>
			<a:accent2><a:srgbClr val="${normalizeHex(p.accent)}"/></a:accent2>
			<a:accent3><a:srgbClr val="${normalizeHex(p.secondary)}"/></a:accent3>
			<a:accent4><a:srgbClr val="${acc(3, p.semantic.success)}"/></a:accent4>
			<a:accent5><a:srgbClr val="${acc(4, p.semantic.info)}"/></a:accent5>
			<a:accent6><a:srgbClr val="${acc(5, p.semantic.warning)}"/></a:accent6>
			<a:hlink><a:srgbClr val="${normalizeHex(p.primary)}"/></a:hlink>
			<a:folHlink><a:srgbClr val="${normalizeHex(p.secondary)}"/></a:folHlink>
		</a:clrScheme>
		<a:fontScheme name="${xmlEscape(template.id)}-fonts">
			<a:majorFont>
				<a:latin typeface="${xmlEscape(t.headingFont)}"/>
				<a:ea typeface="${xmlEscape(t.headingFont)}"/>
				<a:cs typeface="${xmlEscape(t.headingFont)}"/>
				<a:font script="Hans" typeface="${xmlEscape(t.headingFont)}"/>
				<a:font script="Hant" typeface="${xmlEscape(t.headingFont)}"/>
			</a:majorFont>
			<a:minorFont>
				<a:latin typeface="${xmlEscape(t.bodyFont)}"/>
				<a:ea typeface="${xmlEscape(t.bodyFont)}"/>
				<a:cs typeface="${xmlEscape(t.bodyFont)}"/>
				<a:font script="Hans" typeface="${xmlEscape(t.bodyFont)}"/>
				<a:font script="Hant" typeface="${xmlEscape(t.bodyFont)}"/>
			</a:minorFont>
		</a:fontScheme>
		<a:fmtScheme name="Studio">
			<a:fillStyleLst>
				<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
				<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
				<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>
			</a:fillStyleLst>
			<a:lnStyleLst>
				<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
				<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
				<a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
			</a:lnStyleLst>
			<a:effectStyleLst>
				<a:effectStyle><a:effectLst/></a:effectStyle>
				<a:effectStyle><a:effectLst/></a:effectStyle>
				<a:effectStyle>
					<a:effectLst>
						<a:outerShdw blurRad="63500" dist="25400" dir="5400000" algn="ctr" rotWithShape="0">
							<a:srgbClr val="0F172A"><a:alpha val="12000"/></a:srgbClr>
						</a:outerShdw>
					</a:effectLst>
				</a:effectStyle>
			</a:effectStyleLst>
			<a:bgFillStyleLst>
				<a:solidFill><a:schemeClr val="lt1"/></a:solidFill>
				<a:solidFill><a:schemeClr val="lt2"/></a:solidFill>
				<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
			</a:bgFillStyleLst>
		</a:fmtScheme>
	</a:themeElements>
	<a:objectDefaults/>
	<a:extraClrSchemeLst/>
</a:theme>`;
}

function buildMasterDecorShapes(template: PptTemplate, startId: number): string[] {
	const W = template.canvas.width;
	const H = template.canvas.height;
	const mx = template.canvas.marginX;
	const p = template.palette;
	const shapes: string[] = [];
	let id = startId;

	if (template.chrome.showTopBar) {
		const barH = template.visual.motif === "corporate-stripe" ? 0.085 : 0.055;
		shapes.push(shapeRectXml(id++, "Master Top Primary Bar", rectIn(0, 0, W * 0.82, barH), p.primary));
		shapes.push(shapeRectXml(id++, "Master Top Accent Bar", rectIn(W * 0.82, 0, W * 0.18, barH), p.accent));
	}

	switch (template.visual.motif) {
		case "tech-glow":
			shapes.push(
				shapeRectXml(id++, "Master Glow TopRight", rectIn(W - 2.9, -1.4, 4.1, 4.1), p.primary, {
					preset: "ellipse",
					alphaPct: 10000,
				}),
			);
			shapes.push(
				shapeRectXml(id++, "Master Glow BottomLeft", rectIn(-1.6, H - 2.3, 3.4, 3.4), p.secondary, {
					preset: "ellipse",
					alphaPct: 9000,
				}),
			);
			break;
		case "editorial-serif":
			shapes.push(shapeRectXml(id++, "Master Editorial Top Rule", rectIn(mx, 0.24, W - mx * 2, 0.015), p.border));
			break;
		case "organic-soft":
			shapes.push(
				shapeRectXml(id++, "Master Organic Accent", rectIn(W - 2.4, -1.0, 3.6, 3.6), p.secondary, {
					preset: "ellipse",
					alphaPct: 9000,
				}),
			);
			break;
		case "geometric-minimal":
			shapes.push(
				shapeRectXml(id++, "Master Geometric Edge", rectIn(W - 0.18, 0.45, 0.18, 1.35), p.accent, {
					alphaPct: 78000,
				}),
			);
			break;
		case "corporate-stripe":
			shapes.push(
				shapeRectXml(id++, "Master Side Stripe", rectIn(0, 0.085, 0.075, H - 0.085), p.primary, {
					alphaPct: 16000,
				}),
			);
			break;
		case "academic-clean":
		default:
			break;
	}

	if (template.chrome.showFooter) {
		shapes.push(shapeRectXml(id++, "Master Footer Divider", rectIn(mx, H - 0.48, W - mx * 2, 0.012), p.border));
	}

	return shapes;
}

function buildSlideMasterXml(template: PptTemplate, layoutCount: number): string {
	const W = template.canvas.width;
	const H = template.canvas.height;
	const mx = template.canvas.marginX;
	const p = template.palette;
	const t = template.typography;

	const decorShapes = buildMasterDecorShapes(template, 10);
	const titlePh = placeholderShapeXml(2, "Master Title", "title", rectIn(mx, 0.56, W - mx * 2, 0.65), {
		fontSizePt: t.sizes.slideTitle,
		bold: true,
		colorHex: p.textPrimary,
		fontFace: t.headingFont,
		anchor: "ctr",
	});
	const bodyPh = placeholderShapeXml(3, "Master Body", "body", rectIn(mx, 1.45, W - mx * 2, H - 2.15), {
		idx: 1,
		fontSizePt: t.sizes.body,
		colorHex: p.textPrimary,
		fontFace: t.bodyFont,
	});
	const footerPh = placeholderShapeXml(4, "Footer Placeholder", "ftr", rectIn(mx, H - 0.42, W - mx * 2 - 1.5, 0.28), {
		idx: 11,
		fontSizePt: 9,
		colorHex: p.textMuted,
		fontFace: t.bodyFont,
		anchor: "ctr",
		samplePrompt: template.chrome.footerText,
	});
	const sldNumPh = placeholderShapeXml(5, "Slide Number Placeholder", "sldNum", rectIn(W - mx - 1.1, H - 0.42, 1.1, 0.28), {
		idx: 12,
		fontSizePt: 9,
		bold: true,
		colorHex: p.textSecondary,
		fontFace: t.monoFont,
		align: "r",
		anchor: "ctr",
	});

	const sldLayoutIds = Array.from({ length: layoutCount }, (_, idx) => {
		const idVal = 2147483649 + idx;
		const rId = `rId${idx + 2}`; // rId1 = theme1.xml
		return `<p:sldLayoutId id="${idVal}" r:id="${rId}"/>`;
	}).join("");

	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}">
	<p:cSld name="${xmlEscape(template.name)} Master">
		<p:bg>
			<p:bgPr>
				<a:solidFill><a:srgbClr val="${normalizeHex(p.background)}"/></a:solidFill>
				<a:effectLst/>
			</p:bgPr>
		</p:bg>
		<p:spTree>
			<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
			<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
			${decorShapes.join("\n")}
			${titlePh}
			${bodyPh}
			${footerPh}
			${sldNumPh}
		</p:spTree>
	</p:cSld>
	<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
	<p:sldLayoutIdLst>${sldLayoutIds}</p:sldLayoutIdLst>
	<p:txStyles>
		<p:titleStyle>
			<a:lvl1pPr algn="l"><a:defRPr sz="${ptToHundPt(t.sizes.slideTitle)}" b="1"><a:solidFill><a:srgbClr val="${normalizeHex(p.textPrimary)}"/></a:solidFill><a:latin typeface="${xmlEscape(t.headingFont)}"/><a:ea typeface="${xmlEscape(t.headingFont)}"/></a:defRPr></a:lvl1pPr>
		</p:titleStyle>
		<p:bodyStyle>
			<a:lvl1pPr algn="l"><a:defRPr sz="${ptToHundPt(t.sizes.body)}"><a:solidFill><a:srgbClr val="${normalizeHex(p.textPrimary)}"/></a:solidFill><a:latin typeface="${xmlEscape(t.bodyFont)}"/><a:ea typeface="${xmlEscape(t.bodyFont)}"/></a:defRPr></a:lvl1pPr>
			<a:lvl2pPr marL="228600" algn="l"><a:defRPr sz="${ptToHundPt(Math.max(11, t.sizes.body - 1.5))}"><a:solidFill><a:srgbClr val="${normalizeHex(p.textSecondary)}"/></a:solidFill><a:latin typeface="${xmlEscape(t.bodyFont)}"/><a:ea typeface="${xmlEscape(t.bodyFont)}"/></a:defRPr></a:lvl2pPr>
		</p:bodyStyle>
		<p:otherStyle>
			<a:lvl1pPr algn="l"><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="${normalizeHex(p.textSecondary)}"/></a:solidFill><a:latin typeface="${xmlEscape(t.bodyFont)}"/><a:ea typeface="${xmlEscape(t.bodyFont)}"/></a:defRPr></a:lvl1pPr>
		</p:otherStyle>
	</p:txStyles>
</p:sldMaster>`;
}

interface LayoutSpecBuild {
	type: string;
	name: string;
	bgHex?: string;
	showMasterSp?: boolean;
	shapes: string[];
}

function buildOfficeLayouts(template: PptTemplate): LayoutSpecBuild[] {
	const W = template.canvas.width;
	const H = template.canvas.height;
	const mx = template.canvas.marginX;
	const p = template.palette;
	const t = template.typography;
	const contentW = W - mx * 2;

	// Layout 1: Cover Slide (respects template.visual.coverStyle)
	const coverShapes: string[] = [];
	let coverBg = p.background;
	let coverTitleRect = rectIn(mx, 1.65, contentW * 0.62, 2.0);
	let coverSubRect = rectIn(mx, 4.05, contentW * 0.62, 1.15);
	let coverTitleClr = p.textPrimary;
	let coverSubClr = p.textSecondary;
	let coverAlign: "l" | "ctr" = "l";

	if (template.visual.coverStyle === "dark-gradient-hero" || p.mode === "dark") {
		coverBg = p.mode === "dark" ? p.background : mixHex(p.primary, "070C18", 0.55);
		coverTitleClr = "F8FAFC";
		coverSubClr = "CBD5E1";
		coverTitleRect = rectIn(mx, 1.55, contentW - 1.2, 2.0);
		coverSubRect = rectIn(mx, 3.8, contentW - 1.6, 1.1);
		coverShapes.push(
			shapeRectXml(20, "Cover Glow 1", rectIn(W - 5.1, -1.7, 6.6, 6.6), p.primary, { preset: "ellipse", alphaPct: 22000 }),
			shapeRectXml(21, "Cover Glow 2", rectIn(W - 3.5, 2.2, 4.6, 4.6), p.secondary, { preset: "ellipse", alphaPct: 20000 }),
			shapeRectXml(22, "Cover Accent Rule", rectIn(mx, 0.78, 0.95, 0.065), p.accent),
		);
	} else if (template.visual.coverStyle === "split-accent") {
		const panelW = W * 0.34;
		const panelX = W - panelW;
		coverTitleRect = rectIn(mx, 1.65, panelX - mx - 0.75, 2.1);
		coverSubRect = rectIn(mx, 4.18, panelX - mx - 0.75, 1.15);
		coverShapes.push(
			shapeRectXml(20, "Cover Split Panel", rectIn(panelX, 0, panelW, H), p.primary),
			shapeRectXml(21, "Cover Split Circle 1", rectIn(panelX + 0.65, 0.85, panelW + 0.5, panelW + 0.5), p.secondary, {
				preset: "ellipse",
				alphaPct: 55000,
			}),
			shapeRectXml(22, "Cover Split Circle 2", rectIn(panelX - 0.85, H - 3.2, 3.7, 3.7), p.accent, {
				preset: "ellipse",
				alphaPct: 78000,
			}),
			shapeRectXml(23, "Cover Accent Rule", rectIn(mx, 3.92, 1.15, 0.065), p.accent),
		);
	} else if (template.visual.coverStyle === "centered-hero") {
		coverAlign = "ctr";
		coverTitleRect = rectIn(mx + 0.6, 1.8, contentW - 1.2, 2.0);
		coverSubRect = rectIn(mx + 1.1, 4.28, contentW - 2.2, 1.05);
		coverShapes.push(
			shapeRectXml(20, "Cover Top Strip", rectIn(0, 0, W, 0.1), p.primary),
			shapeRectXml(21, "Cover Orb TL", rectIn(-1.5, -1.5, 4.0, 4.0), p.primary, { preset: "ellipse", alphaPct: 12000 }),
			shapeRectXml(22, "Cover Orb BR", rectIn(W - 2.6, H - 2.6, 4.3, 4.3), p.accent, { preset: "ellipse", alphaPct: 14000 }),
			shapeRectXml(23, "Cover Center Rule", rectIn(W / 2 - 0.65, 4.0, 1.3, 0.075), p.accent, { preset: "roundRect", roundAdj: 50000 }),
		);
	} else if (template.visual.coverStyle === "editorial-band") {
		coverTitleRect = rectIn(mx, 1.48, contentW - 1.0, 2.2);
		coverSubRect = rectIn(mx, 3.88, contentW - 1.0, 1.2);
		coverShapes.push(
			shapeRectXml(20, "Editorial Bottom Band", rectIn(0, H - 1.55, W, 1.55), p.secondary),
			shapeRectXml(21, "Editorial Accent Line", rectIn(0, H - 1.63, W, 0.08), p.primary),
			shapeRectXml(22, "Editorial Top Rule", rectIn(mx, 0.65, contentW, 0.015), p.border),
		);
	} else {
		// minimal-frame
		coverTitleRect = rectIn(1.05, 1.72, W - 2.1, 2.0);
		coverSubRect = rectIn(1.05, 4.18, W - 2.1, 1.1);
		coverShapes.push(
			shapeRectXml(20, "Minimal Frame", rectIn(0.42, 0.42, W - 0.84, H - 0.84), p.background, {
				alphaPct: 0,
				lineHex: p.border,
				lineWidthEmu: 13970,
			}),
			shapeRectXml(21, "Minimal Top Accent", rectIn(0.42, 0.42, 1.8, 0.08), p.primary),
			shapeRectXml(22, "Minimal Rule", rectIn(1.05, 3.92, 0.9, 0.05), p.primary),
		);
	}

	coverShapes.push(
		placeholderShapeXml(2, "Cover Title", "ctrTitle", coverTitleRect, {
			fontSizePt: t.sizes.coverTitle,
			bold: true,
			colorHex: coverTitleClr,
			fontFace: t.headingFont,
			align: coverAlign,
			anchor: coverAlign === "ctr" ? "ctr" : "t",
		}),
		placeholderShapeXml(3, "Cover Subtitle", "subTitle", coverSubRect, {
			idx: 1,
			fontSizePt: t.sizes.coverSubtitle,
			colorHex: coverSubClr,
			fontFace: t.bodyFont,
			align: coverAlign,
		}),
	);

	// Layout 2: Section Header
	const isSecDark = template.visual.sectionStyle === "dark-contrast" || template.visual.sectionStyle === "bold-primary";
	const secBg =
		template.visual.sectionStyle === "dark-contrast"
			? p.mode === "dark"
				? p.background
				: mixHex(p.primary, "090E1A", 0.65)
			: template.visual.sectionStyle === "bold-primary"
				? p.primary
				: p.background;
	const secFg = pickReadableText(secBg, "0F172A", "FFFFFF");
	const secSubFg = mixHex(secFg, secBg, 0.25);

	const secShapes: string[] = [];
	if (template.visual.sectionStyle === "split-number") {
		secShapes.push(shapeRectXml(20, "Section Left Band", rectIn(0, 0, W * 0.32, H), p.primary));
		secShapes.push(shapeRectXml(21, "Section Accent Rule", rectIn(W * 0.32 + 0.85, 2.0, 0.9, 0.06), p.accent));
		secShapes.push(
			placeholderShapeXml(2, "Section Title", "title", rectIn(W * 0.32 + 0.85, 2.28, W - W * 0.32 - 0.85 - mx, 1.7), {
				fontSizePt: t.sizes.sectionTitle,
				bold: true,
				colorHex: p.textPrimary,
				fontFace: t.headingFont,
			}),
			placeholderShapeXml(3, "Section Subtitle", "body", rectIn(W * 0.32 + 0.85, 4.18, W - W * 0.32 - 0.85 - mx, 1.1), {
				idx: 1,
				fontSizePt: 15.5,
				colorHex: p.textSecondary,
				fontFace: t.bodyFont,
			}),
		);
	} else {
		secShapes.push(shapeRectXml(20, "Section Accent Rule", rectIn(mx, 1.78, 1.15, 0.075), p.accent));
		secShapes.push(
			placeholderShapeXml(2, "Section Title", "title", rectIn(mx, 2.4, contentW - 1.8, 1.65), {
				fontSizePt: t.sizes.sectionTitle,
				bold: true,
				colorHex: isSecDark ? secFg : p.textPrimary,
				fontFace: t.headingFont,
			}),
			placeholderShapeXml(3, "Section Subtitle", "body", rectIn(mx, 4.25, contentW - 1.8, 1.05), {
				idx: 1,
				fontSizePt: 16,
				colorHex: isSecDark ? secSubFg : p.textSecondary,
				fontFace: t.bodyFont,
			}),
		);
	}

	// Common title placeholder coordinates for content layouts
	const titleX = template.visual.headerStyle === "left-bar" ? mx + 0.18 : mx;
	const titleW = contentW - (template.visual.headerStyle === "left-bar" ? 0.18 : 0);
	const titleDecor: string[] = [];

	const stdTitlePh = placeholderShapeXml(2, "Slide Title", "title", rectIn(titleX, 0.56, titleW, 0.56), {
		fontSizePt: t.sizes.slideTitle,
		bold: true,
		colorHex: p.textPrimary,
		fontFace: t.headingFont,
		anchor: "ctr",
	});

	// Layout 3: Title and Content
	const contentLayout: LayoutSpecBuild = {
		type: "obj",
		name: "标题与内容 (Title and Content)",
		showMasterSp: true,
		shapes: [
			...titleDecor,
			stdTitlePh,
			placeholderShapeXml(3, "Content Body", "body", rectIn(mx, 1.5, contentW, H - 2.15), {
				idx: 1,
				fontSizePt: t.sizes.body,
				colorHex: p.textPrimary,
				fontFace: t.bodyFont,
			}),
		],
	};

	// Layout 4: Two Content
	const halfW = (contentW - 0.34) / 2;
	const twoColLayout: LayoutSpecBuild = {
		type: "twoObj",
		name: "双栏对比 (Two Content)",
		showMasterSp: true,
		shapes: [
			...titleDecor,
			stdTitlePh,
			placeholderShapeXml(3, "Left Column", "body", rectIn(mx, 1.5, halfW, H - 2.15), {
				idx: 1,
				fontSizePt: t.sizes.body,
				colorHex: p.textPrimary,
				fontFace: t.bodyFont,
			}),
			placeholderShapeXml(4, "Right Column", "body", rectIn(mx + halfW + 0.34, 1.5, halfW, H - 2.15), {
				idx: 2,
				fontSizePt: t.sizes.body,
				colorHex: p.textPrimary,
				fontFace: t.bodyFont,
			}),
		],
	};

	// Layout 5: Data & Visual
	const dataLayout: LayoutSpecBuild = {
		type: "objOnly",
		name: "数据与图表 (Data & Visual)",
		showMasterSp: true,
		shapes: [
			...titleDecor,
			stdTitlePh,
			placeholderShapeXml(3, "Data Canvas", "obj", rectIn(mx, 1.5, contentW, H - 2.15), {
				idx: 1,
				fontSizePt: t.sizes.body,
				colorHex: p.textPrimary,
				fontFace: t.bodyFont,
			}),
		],
	};

	// Layout 6: Title Only (ideal for rich cards / metrics / timeline / process / comparison / tables)
	const titleOnlyLayout: LayoutSpecBuild = {
		type: "titleOnly",
		name: "自由美化画布 (Title Only)",
		showMasterSp: true,
		shapes: [...titleDecor, stdTitlePh],
	};

	// Layout 7: Blank Canvas (preserves master background & decor)
	const blankLayout: LayoutSpecBuild = {
		type: "blank",
		name: "纯净画布 (Blank Canvas)",
		showMasterSp: true,
		shapes: [],
	};

	// Layout 8: Closing Slide
	const closeBg = p.mode === "dark" ? p.background : p.primary;
	const closeFg = pickReadableText(closeBg, "0F172A", "FFFFFF");
	const closeSubFg = mixHex(closeFg, closeBg, 0.22);
	const closingLayout: LayoutSpecBuild = {
		type: "title",
		name: "致谢封底 (Closing)",
		bgHex: closeBg,
		showMasterSp: false,
		shapes: [
			shapeRectXml(20, "Closing Glow TR", rectIn(W - 3.6, -1.4, 5.0, 5.0), p.accent, { preset: "ellipse", alphaPct: 18000 }),
			shapeRectXml(21, "Closing Glow BL", rectIn(-1.5, H - 2.6, 4.0, 4.0), p.secondary, { preset: "ellipse", alphaPct: 22000 }),
			shapeRectXml(22, "Closing Accent Pill", rectIn(W / 2 - 0.55, 1.05, 1.1, 0.075), p.accent, {
				preset: "roundRect",
				roundAdj: 50000,
			}),
			placeholderShapeXml(2, "Closing Title", "ctrTitle", rectIn(mx, 1.32, contentW, 1.25), {
				fontSizePt: 40,
				bold: true,
				colorHex: closeFg,
				fontFace: t.headingFont,
				align: "ctr",
				anchor: "ctr",
			}),
			placeholderShapeXml(3, "Closing Subtitle", "subTitle", rectIn(mx + 1.0, 2.65, contentW - 2.0, 0.8), {
				idx: 1,
				fontSizePt: 17,
				colorHex: closeSubFg,
				fontFace: t.bodyFont,
				align: "ctr",
			}),
		],
	};

	return [
		{
			type: "title",
			name: "封面页 (Cover)",
			bgHex: coverBg,
			showMasterSp: false,
			shapes: coverShapes,
		},
		{
			type: "secHead",
			name: "章节过渡页 (Section Header)",
			bgHex: secBg,
			showMasterSp: false,
			shapes: secShapes,
		},
		contentLayout,
		twoColLayout,
		dataLayout,
		titleOnlyLayout,
		blankLayout,
		closingLayout,
	];
}

function serializeSlideLayoutXml(spec: LayoutSpecBuild): string {
	const showMasterSpAttr = spec.showMasterSp === false ? ' showMasterSp="0"' : "";
	const bgXml = spec.bgHex
		? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${normalizeHex(spec.bgHex)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
		: "";

	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}" type="${xmlEscape(spec.type)}" preserve="1"${showMasterSpAttr}>
	<p:cSld name="${xmlEscape(spec.name)}">
		${bgXml}
		<p:spTree>
			<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
			<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
			${spec.shapes.join("\n")}
		</p:spTree>
	</p:cSld>
	<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;
}

function buildNotesMasterXml(): string {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}">
	<p:cSld>
		<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
		<p:spTree>
			<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
			<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
			<p:sp>
				<p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr>
				<p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
				<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>
			</p:sp>
			<p:sp>
				<p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr>
				<p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
				<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>
			</p:sp>
		</p:spTree>
	</p:cSld>
	<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
	<p:notesStyle>
		<a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>
	</p:notesStyle>
</p:notesMaster>`;
}

/**
 * Build a genuine, standards-compliant Microsoft Office PowerPoint Template (.potx) Buffer.
 * Can be double-clicked directly in PowerPoint / WPS Office to create new presentations,
 * and serves as the native OOXML master package when rendering decks.
 */
export async function buildPotxBuffer(template: PptTemplate): Promise<Buffer> {
	const zip = new JSZip();
	const layouts = buildOfficeLayouts(template);
	const W = inToEmu(template.canvas.width);
	const H = inToEmu(template.canvas.height);
	const nowIso = new Date().toISOString();

	// 1. [Content_Types].xml — official PowerPoint Template (.potx) main Content-Type
	const ctDefaults = new Map<string, string>([
		["rels", CONTENT_TYPES.rels],
		["xml", "application/xml"],
		["png", "image/png"],
		["jpeg", "image/jpeg"],
		["jpg", "image/jpeg"],
		["gif", "image/gif"],
		["webp", "image/webp"],
	]);
	const ctOverrides = new Map<string, string>([
		["/ppt/presentation.xml", CONTENT_TYPES.potxMain],
		["/ppt/slideMasters/slideMaster1.xml", CONTENT_TYPES.slideMaster],
		["/ppt/notesMasters/notesMaster1.xml", CONTENT_TYPES.notesMaster],
		["/ppt/theme/theme1.xml", CONTENT_TYPES.theme],
		["/ppt/presProps.xml", CONTENT_TYPES.presProps],
		["/ppt/viewProps.xml", CONTENT_TYPES.viewProps],
		["/ppt/tableStyles.xml", CONTENT_TYPES.tableStyles],
		["/docProps/core.xml", CONTENT_TYPES.coreProps],
		["/docProps/app.xml", CONTENT_TYPES.extendedProps],
	]);
	layouts.forEach((_, idx) => {
		ctOverrides.set(`/ppt/slideLayouts/slideLayout${idx + 1}.xml`, CONTENT_TYPES.slideLayout);
	});
	zip.file("[Content_Types].xml", serializeContentTypesXml({ defaults: ctDefaults, overrides: ctOverrides }));

	// 2. Root _rels/.rels
	zip.file(
		"_rels/.rels",
		serializeRelsXml([
			{ id: "rId1", type: REL_TYPES.officeDocument, target: "ppt/presentation.xml" },
			{ id: "rId2", type: REL_TYPES.coreProps, target: "docProps/core.xml" },
			{ id: "rId3", type: REL_TYPES.extendedProps, target: "docProps/app.xml" },
		]),
	);

	// 3. docProps
	zip.file(
		"docProps/core.xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
	<dc:title>${xmlEscape(template.name)}</dc:title>
	<dc:subject>${xmlEscape(template.description)}</dc:subject>
	<dc:creator>${xmlEscape(template.author)}</dc:creator>
	<cp:keywords>${xmlEscape(template.tags.join(", "))}</cp:keywords>
	<dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>
	<dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`,
	);
	zip.file(
		"docProps/app.xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
	<Application>PI PPT Studio</Application>
	<PresentationFormat>${template.canvas.ratio === "4:3" ? "On-screen Show (4:3)" : "Widescreen"}</PresentationFormat>
	<Slides>0</Slides>
	<Notes>0</Notes>
</Properties>`,
	);

	// 4. ppt/presentation.xml & rels
	zip.file(
		"ppt/presentation.xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}" saveSubsetFonts="1">
	<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
	<p:sldIdLst/>
	<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>
	<p:sldSz cx="${W}" cy="${H}"/>
	<p:notesSz cx="6858000" cy="9144000"/>
	<p:defaultTextStyle/>
</p:presentation>`,
	);
	zip.file(
		"ppt/_rels/presentation.xml.rels",
		serializeRelsXml([
			{ id: "rId1", type: REL_TYPES.slideMaster, target: "slideMasters/slideMaster1.xml" },
			{ id: "rId2", type: REL_TYPES.notesMaster, target: "notesMasters/notesMaster1.xml" },
			{ id: "rId3", type: REL_TYPES.theme, target: "theme/theme1.xml" },
			{ id: "rId4", type: REL_TYPES.presProps, target: "presProps.xml" },
			{ id: "rId5", type: REL_TYPES.viewProps, target: "viewProps.xml" },
			{ id: "rId6", type: REL_TYPES.tableStyles, target: "tableStyles.xml" },
		]),
	);

	// 5. Supporting presentation XML parts
	zip.file(
		"ppt/presProps.xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}"/>`,
	);
	zip.file(
		"ppt/viewProps.xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}" xmlns:p="${OOXML_NS.p}"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr></p:viewPr>`,
	);
	zip.file(
		"ppt/tableStyles.xml",
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="${OOXML_NS.a}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
	);

	// 6. Theme
	zip.file("ppt/theme/theme1.xml", buildThemeXml(template));

	// 7. Slide Master & rels
	zip.file("ppt/slideMasters/slideMaster1.xml", buildSlideMasterXml(template, layouts.length));
	zip.file(
		"ppt/slideMasters/_rels/slideMaster1.xml.rels",
		serializeRelsXml([
			{ id: "rId1", type: REL_TYPES.theme, target: "../theme/theme1.xml" },
			...layouts.map((_, idx) => ({
				id: `rId${idx + 2}`,
				type: REL_TYPES.slideLayout,
				target: `../slideLayouts/slideLayout${idx + 1}.xml`,
			})),
		]),
	);

	// 8. Notes Master & rels
	zip.file("ppt/notesMasters/notesMaster1.xml", buildNotesMasterXml());
	zip.file(
		"ppt/notesMasters/_rels/notesMaster1.xml.rels",
		serializeRelsXml([{ id: "rId1", type: REL_TYPES.theme, target: "../theme/theme1.xml" }]),
	);

	// 9. Slide Layouts (8 native named layouts)
	layouts.forEach((layoutSpec, idx) => {
		const num = idx + 1;
		zip.file(`ppt/slideLayouts/slideLayout${num}.xml`, serializeSlideLayoutXml(layoutSpec));
		zip.file(
			`ppt/slideLayouts/_rels/slideLayout${num}.xml.rels`,
			serializeRelsXml([{ id: "rId1", type: REL_TYPES.slideMaster, target: "../slideMasters/slideMaster1.xml" }]),
		);
	});

	return zip.generateAsync({
		type: "nodebuffer",
		compression: "DEFLATE",
		compressionOptions: { level: 6 },
	});
}

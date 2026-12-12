import JSZip from "jszip";
import type {
	CanvasRatio,
	ExtractedPptxTheme,
	OfficeLayoutInfo,
	OfficePlaceholderInfo,
	OfficeTemplateInfo,
} from "../types.ts";
import { normalizeHex } from "../utils/color.ts";
import { decodeXmlEntities } from "../utils/text.ts";
import {
	CONTENT_TYPES,
	emuToIn,
	parseContentTypesXml,
	parseRelsXml,
	REL_TYPES,
	resolvePartPath,
	serializeContentTypesXml,
	serializeRelsXml,
} from "./xml-utils.ts";

export interface ParsedOfficeTemplate {
	canvas: {
		widthInches: number;
		heightInches: number;
		ratio: CanvasRatio;
	};
	theme?: ExtractedPptxTheme;
	office: OfficeTemplateInfo;
	sampleSlideCount: number;
}

function inferRatio(w: number, h: number): CanvasRatio {
	const r = w / Math.max(0.1, h);
	if (Math.abs(r - 4 / 3) < 0.12) return "4:3";
	if (Math.abs(r - 16 / 10) < 0.08) return "16:10";
	return "16:9";
}

function parseThemeXml(xml: string): ExtractedPptxTheme {
	const nameMatch = xml.match(/<a:theme\b[^>]*name="([^"]+)"/);
	const name = nameMatch ? decodeXmlEntities(nameMatch[1]) : "Office Theme";

	const colors: Record<string, string> = {};
	const keys = [
		"dk1",
		"lt1",
		"dk2",
		"lt2",
		"accent1",
		"accent2",
		"accent3",
		"accent4",
		"accent5",
		"accent6",
		"hlink",
		"folHlink",
	];
	for (const k of keys) {
		const m = xml.match(new RegExp(`<a:${k}>([\\s\\S]*?)<\\/a:${k}>`));
		if (!m) continue;
		const srgb = m[1].match(/srgbClr[^>]*val="([0-9A-Fa-f]{6})"/);
		const sys = m[1].match(/sysClr[^>]*lastClr="([0-9A-Fa-f]{6})"/);
		const val = srgb?.[1] ?? sys?.[1];
		if (val) colors[k] = normalizeHex(val);
	}

	const getFont = (tag: "majorFont" | "minorFont") => {
		const m = xml.match(new RegExp(`<a:${tag}>([\\s\\S]*?)<\\/a:${tag}>`));
		if (!m) return undefined;
		const ea = m[1].match(/<a:ea[^>]*typeface="([^"]+)"/)?.[1]?.trim();
		const latin = m[1].match(/<a:latin[^>]*typeface="([^"]+)"/)?.[1]?.trim();
		const han = m[1].match(/<a:font[^>]*script="Hans"[^>]*typeface="([^"]+)"/)?.[1]?.trim();
		return han || ea || latin || undefined;
	};

	return {
		name,
		colors,
		majorFont: getFont("majorFont"),
		minorFont: getFont("minorFont"),
	};
}

function parsePlaceholdersFromSpTree(
	xml: string,
	masterFallback?: Map<string, OfficePlaceholderInfo>,
): OfficePlaceholderInfo[] {
	const placeholders: OfficePlaceholderInfo[] = [];
	const spRegex = /<p:sp\b[^>]*>([\s\S]*?)<\/p:sp>/g;
	let m: RegExpExecArray | null;

	while ((m = spRegex.exec(xml)) !== null) {
		const sp = m[1];
		const phMatch = sp.match(/<p:ph\b([^>]*)\/?>/);
		if (!phMatch) continue;

		const phAttrs = phMatch[1];
		const type = phAttrs.match(/\btype="([^"]+)"/)?.[1] ?? "body";
		const idx = phAttrs.match(/\bidx="([^"]+)"/)?.[1];
		const name = sp.match(/<p:cNvPr\b[^>]*name="([^"]+)"/)?.[1];

		let x: number | undefined;
		let y: number | undefined;
		let w: number | undefined;
		let h: number | undefined;

		const offMatch = sp.match(/<a:off\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"/);
		const extMatch = sp.match(/<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
		if (offMatch && extMatch) {
			x = emuToIn(Number(offMatch[1]));
			y = emuToIn(Number(offMatch[2]));
			w = emuToIn(Number(extMatch[1]));
			h = emuToIn(Number(extMatch[2]));
		} else if (masterFallback) {
			const inherited = (idx ? masterFallback.get(`${type}:${idx}`) : undefined) ?? masterFallback.get(type);
			if (inherited) {
				x = inherited.x;
				y = inherited.y;
				w = inherited.w;
				h = inherited.h;
			}
		}

		placeholders.push({
			type,
			idx,
			name: name ? decodeXmlEntities(name) : undefined,
			x,
			y,
			w,
			h,
		});
	}

	return placeholders;
}

export async function parseOfficeTemplateBuffer(
	buffer: Buffer | Uint8Array,
	options?: {
		sourceKind?: "generated-potx" | "imported-office";
		originalFileName?: string;
		potxFileName?: string;
	},
): Promise<ParsedOfficeTemplate> {
	const zip = await JSZip.loadAsync(buffer);

	// 1. Canvas size
	let widthInches = 13.333;
	let heightInches = 7.5;
	const presXml = await zip.file("ppt/presentation.xml")?.async("string");
	if (presXml) {
		const sz = presXml.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
		if (sz) {
			widthInches = emuToIn(Number(sz[1]));
			heightInches = emuToIn(Number(sz[2]));
		}
	}

	// 2. Theme
	let theme: ExtractedPptxTheme | undefined;
	const themePath = Object.keys(zip.files)
		.filter((f) => /^ppt\/theme\/theme\d+\.xml$/.test(f))
		.sort()[0];
	if (themePath) {
		const themeXml = await zip.file(themePath)?.async("string");
		if (themeXml) theme = parseThemeXml(themeXml);
	}

	// 3. Slide masters & their fallback placeholder coordinates
	const masterPaths = Object.keys(zip.files)
		.filter((f) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(f))
		.sort((a, b) => Number(a.match(/(\d+)\.xml$/)?.[1] ?? 0) - Number(b.match(/(\d+)\.xml$/)?.[1] ?? 0));

	const masterFallbackByPath = new Map<string, Map<string, OfficePlaceholderInfo>>();
	let masterHasCustomMediaOrBg = false;

	for (const mp of masterPaths) {
		const mXml = (await zip.file(mp)?.async("string")) ?? "";
		const phs = parsePlaceholdersFromSpTree(mXml);
		const map = new Map<string, OfficePlaceholderInfo>();
		for (const ph of phs) {
			if (ph.idx) map.set(`${ph.type}:${ph.idx}`, ph);
			if (!map.has(ph.type)) map.set(ph.type, ph);
		}
		masterFallbackByPath.set(mp, map);

		if (/<p:pic\b|<a:blipFill\b|<p:bgPr\b/.test(mXml)) {
			masterHasCustomMediaOrBg = true;
		}
	}

	// 4. Slide layouts
	const layoutPaths = Object.keys(zip.files)
		.filter((f) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(f))
		.sort((a, b) => Number(a.match(/(\d+)\.xml$/)?.[1] ?? 0) - Number(b.match(/(\d+)\.xml$/)?.[1] ?? 0));

	const layouts: OfficeLayoutInfo[] = [];

	for (let i = 0; i < layoutPaths.length; i++) {
		const lp = layoutPaths[i];
		const lXml = (await zip.file(lp)?.async("string")) ?? "";
		const fileName = lp.split("/").pop() ?? lp;
		const relsPath = `ppt/slideLayouts/_rels/${fileName}.rels`;
		const relsXml = await zip.file(relsPath)?.async("string");
		const rels = parseRelsXml(relsXml);
		const masterRel = rels.find((r) => r.type === REL_TYPES.slideMaster);
		const masterPath = masterRel ? resolvePartPath(lp, masterRel.target) : masterPaths[0];
		const fallbackMap = masterPath ? masterFallbackByPath.get(masterPath) : undefined;

		const cSldName = lXml.match(/<p:cSld\b[^>]*name="([^"]+)"/)?.[1];
		const layoutType = lXml.match(/<p:sldLayout\b[^>]*type="([^"]+)"/)?.[1] ?? "cust";
		const placeholders = parsePlaceholdersFromSpTree(lXml, fallbackMap);

		if (/<p:pic\b|<a:blipFill\b/.test(lXml)) {
			masterHasCustomMediaOrBg = true;
		}

		layouts.push({
			index: i + 1,
			fileName,
			filePath: lp,
			name: cSldName ? decodeXmlEntities(cSldName) : `版式 ${i + 1} (${layoutType})`,
			layoutType,
			masterPath,
			placeholders,
		});
	}

	const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith("ppt/media/") && !zip.files[f].dir);
	const sampleSlides = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f));

	return {
		canvas: {
			widthInches,
			heightInches,
			ratio: inferRatio(widthInches, heightInches),
		},
		theme,
		sampleSlideCount: sampleSlides.length,
		office: {
			sourceKind: options?.sourceKind ?? "imported-office",
			originalFileName: options?.originalFileName,
			potxFileName: options?.potxFileName ?? "template.potx",
			masterCount: masterPaths.length,
			layoutCount: layouts.length,
			mediaCount: mediaFiles.length,
			hasCustomBackgroundOrMedia: masterHasCustomMediaOrBg || mediaFiles.length > 0,
			layouts,
		},
	};
}

/**
 * Convert an imported .potx or .pptx package into a clean, valid Office .potx template buffer.
 * Preserves 100% of slideMasters, slideLayouts, themes, fonts, media/logos, and custom properties.
 */
export async function normalizeOfficePackageToPotx(
	sourceBuffer: Buffer | Uint8Array,
	options?: { stripSampleSlides?: boolean },
): Promise<Buffer> {
	const zip = await JSZip.loadAsync(sourceBuffer);
	const stripSlides = options?.stripSampleSlides ?? false;

	const ctXml = await zip.file("[Content_Types].xml")?.async("string");
	if (!ctXml) {
		throw new Error("无效的 Office PowerPoint 文件：缺少 [Content_Types].xml");
	}
	const ct = parseContentTypesXml(ctXml);

	// Set main presentation part Content-Type to official Office PowerPoint Template (.potx)
	ct.overrides.set("/ppt/presentation.xml", CONTENT_TYPES.potxMain);

	if (stripSlides) {
		// Remove sample slides & their notes while preserving all masters, layouts, themes, and media used by masters
		const presXml = await zip.file("ppt/presentation.xml")?.async("string");
		const presRelsXml = await zip.file("ppt/_rels/presentation.xml.rels")?.async("string");

		if (presXml) {
			const cleanedPres = presXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/g, "<p:sldIdLst/>");
			zip.file("ppt/presentation.xml", cleanedPres);
		}
		if (presRelsXml) {
			const rels = parseRelsXml(presRelsXml).filter((r) => r.type !== REL_TYPES.slide);
			zip.file("ppt/_rels/presentation.xml.rels", serializeRelsXml(rels));
		}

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
	}

	zip.file("[Content_Types].xml", serializeContentTypesXml(ct));

	return zip.generateAsync({
		type: "nodebuffer",
		compression: "DEFLATE",
		compressionOptions: { level: 6 },
	});
}

import { readFile } from "node:fs/promises";
import { basename } from "node:path";
import JSZip from "jszip";
import type {
	CanvasRatio,
	CreateTemplateInput,
	ExtractedPptxSlide,
	ExtractedPptxTheme,
	InspectedPptxReport,
	SlideLayoutType,
} from "../types.ts";
import { isDarkColor, normalizeHex } from "../utils/color.ts";
import { countReadableUnits, decodeXmlEntities, slugifyTemplateId } from "../utils/text.ts";

function stripXmlTags(xml: string): string {
	const chunks: string[] = [];
	const regex = /<a:t[^>]*>([\s\S]*?)<\/a:t>/g;
	let match: RegExpExecArray | null;
	while ((match = regex.exec(xml)) !== null) {
		chunks.push(decodeXmlEntities(match[1]));
	}
	return chunks.join("").replace(/\s+/g, " ").trim();
}

function extractParagraphsFromXml(xml: string): string[] {
	const paragraphs: string[] = [];
	const pRegex = /<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g;
	let match: RegExpExecArray | null;
	while ((match = pRegex.exec(xml)) !== null) {
		const text = stripXmlTags(match[1]);
		if (text) paragraphs.push(text);
	}
	return paragraphs;
}

function extractTablesFromSlideXml(slideXml: string): Array<{ headers: string[]; rows: string[][] }> {
	const tables: Array<{ headers: string[]; rows: string[][] }> = [];
	const tblRegex = /<a:tbl\b[^>]*>([\s\S]*?)<\/a:tbl>/g;
	let tblMatch: RegExpExecArray | null;

	while ((tblMatch = tblRegex.exec(slideXml)) !== null) {
		const tblBody = tblMatch[1];
		const rawRows: string[][] = [];
		const trRegex = /<a:tr\b[^>]*>([\s\S]*?)<\/a:tr>/g;
		let trMatch: RegExpExecArray | null;

		while ((trMatch = trRegex.exec(tblBody)) !== null) {
			const cells: string[] = [];
			const tcRegex = /<a:tc\b[^>]*>([\s\S]*?)<\/a:tc>/g;
			let tcMatch: RegExpExecArray | null;
			while ((tcMatch = tcRegex.exec(trMatch[1])) !== null) {
				const cellParas = extractParagraphsFromXml(tcMatch[1]);
				cells.push(cellParas.join(" / ").trim());
			}
			if (cells.length > 0) rawRows.push(cells);
		}

		if (rawRows.length >= 2) {
			tables.push({
				headers: rawRows[0],
				rows: rawRows.slice(1),
			});
		}
	}

	return tables;
}

function extractThemeFromXml(themeXml: string): ExtractedPptxTheme {
	const nameMatch = themeXml.match(/<a:theme[^>]*name="([^"]+)"/);
	const name = nameMatch ? decodeXmlEntities(nameMatch[1]) : "Imported Theme";

	const colors: Record<string, string> = {};
	const colorKeys = [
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

	for (const key of colorKeys) {
		const blockMatch = themeXml.match(new RegExp(`<a:${key}>([\\s\\S]*?)<\\/a:${key}>`));
		if (!blockMatch) continue;
		const srgb = blockMatch[1].match(/srgbClr[^>]*val="([0-9A-Fa-f]{6})"/);
		const sys = blockMatch[1].match(/sysClr[^>]*lastClr="([0-9A-Fa-f]{6})"/);
		const val = srgb?.[1] ?? sys?.[1];
		if (val) {
			colors[key] = normalizeHex(val);
		}
	}

	const extractFont = (section: "majorFont" | "minorFont"): string | undefined => {
		const secMatch = themeXml.match(new RegExp(`<a:${section}>([\\s\\S]*?)<\\/a:${section}>`));
		if (!secMatch) return undefined;
		const ea = secMatch[1].match(/<a:ea[^>]*typeface="([^"]+)"/);
		const latin = secMatch[1].match(/<a:latin[^>]*typeface="([^"]+)"/);
		const eaFace = ea?.[1]?.trim();
		const latinFace = latin?.[1]?.trim();
		if (eaFace && eaFace.length > 0) return eaFace;
		if (latinFace && latinFace.length > 0) return latinFace;
		return undefined;
	};

	return {
		name,
		colors,
		majorFont: extractFont("majorFont"),
		minorFont: extractFont("minorFont"),
	};
}

function inferCanvasRatio(widthIn: number, heightIn: number): CanvasRatio {
	const r = widthIn / Math.max(0.1, heightIn);
	if (Math.abs(r - 4 / 3) < 0.12) return "4:3";
	if (Math.abs(r - 16 / 10) < 0.08) return "16:10";
	return "16:9";
}

function inferSuggestedLayout(
	slideNumber: number,
	totalSlides: number,
	title: string,
	paragraphs: string[],
	tables: Array<{ headers: string[]; rows: string[][] }>,
	imageCount: number,
): SlideLayoutType {
	const titleLower = title.toLowerCase();

	if (slideNumber === 1) return "cover";

	if (
		slideNumber === totalSlides &&
		totalSlides >= 3 &&
		/感谢|谢谢|致谢|thanks|thank you|q\s*&\s*a|联系我们|总结展望|end/i.test(`${title} ${paragraphs.join(" ")}`)
	) {
		return "closing";
	}

	if (tables.length > 0) return "table";

	if (/目录|议程|contents|agenda|outline|提纲/i.test(titleLower) && paragraphs.length >= 2 && paragraphs.length <= 8) {
		return "agenda";
	}

	if (
		(paragraphs.length === 0 || (paragraphs.length === 1 && paragraphs[0].length < 48)) &&
		(title.length > 0 || /part|chapter|section|第[一二三四五六七八九十0-9]+[章节部分]/i.test(title))
	) {
		return "section";
	}

	// Quote detection
	if (
		paragraphs.length <= 2 &&
		paragraphs.some((p) => /^[“"「『]/.test(p) || /——|--/.test(p)) &&
		paragraphs.join(" ").length < 180
	) {
		return "quote";
	}

	// Metrics detection: multiple short numeric KPI lines
	const kpiHits = paragraphs.filter((p) => /(\d+(\.\d+)?\s*(%|x|倍|万|亿|k|m|b|\+)|\$\d+|¥\d+)/i.test(p));
	if (kpiHits.length >= 2 && paragraphs.length <= 6 && /指标|数据|成果|业绩|kpi|metric|增长|亮点/i.test(titleLower)) {
		return "metrics";
	}

	// Timeline / process detection
	const timeHits = paragraphs.filter((p) => /(20\d{2}|q[1-4]|phase\s*\d|阶段|第[一二三四五1-5]阶段|step\s*\d|步骤)/i.test(p));
	if (timeHits.length >= 2 && paragraphs.length <= 6) {
		return /流程|步骤|架构|方法|process|step/i.test(titleLower) ? "process" : "timeline";
	}

	// Comparison / two column
	if (/对比|比较|vs|优劣|现状|痛点|方案对比|comparison|before|after/i.test(titleLower) && paragraphs.length >= 2) {
		return "two_column";
	}

	// Image + text
	if (imageCount > 0 && paragraphs.length >= 1 && paragraphs.length <= 5) {
		return "image_text";
	}

	// Structured title:detail items -> cards
	const structuredHits = paragraphs.filter((p) => {
		const idx = p.search(/[：:]/);
		return idx > 1 && idx < 22 && idx < p.length - 3;
	});
	if (structuredHits.length >= 3 && paragraphs.length <= 6) {
		return "cards";
	}

	return "content";
}

export async function inspectPptxFile(filePath: string): Promise<InspectedPptxReport> {
	const data = await readFile(filePath);
	const zip = await JSZip.loadAsync(data);

	// 1. Canvas size & slide order from presentation.xml
	let widthInches = 13.333;
	let heightInches = 7.5;
	const orderedSlidePaths: string[] = [];

	const presXml = await zip.file("ppt/presentation.xml")?.async("string");
	const presRelsXml = await zip.file("ppt/_rels/presentation.xml.rels")?.async("string");

	if (presXml) {
		const sldSzMatch = presXml.match(/<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
		if (sldSzMatch) {
			widthInches = Number((Number(sldSzMatch[1]) / 914400).toFixed(3));
			heightInches = Number((Number(sldSzMatch[2]) / 914400).toFixed(3));
		}

		if (presRelsXml) {
			const relMap = new Map<string, string>();
			const relRegex = /<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g;
			let rm: RegExpExecArray | null;
			while ((rm = relRegex.exec(presRelsXml)) !== null) {
				relMap.set(rm[1], rm[2]);
			}

			const sldIdRegex = /<p:sldId[^>]*r:id="([^"]+)"/g;
			let sm: RegExpExecArray | null;
			while ((sm = sldIdRegex.exec(presXml)) !== null) {
				const target = relMap.get(sm[1]);
				if (target) {
					const normalized = target.startsWith("ppt/") ? target : `ppt/${target.replace(/^\/+/, "")}`;
					if (zip.file(normalized)) orderedSlidePaths.push(normalized);
				}
			}
		}
	}

	// Fallback slide discovery sorted numerically
	if (orderedSlidePaths.length === 0) {
		const slideNames = Object.keys(zip.files)
			.filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
			.sort((a, b) => {
				const na = Number(a.match(/slide(\d+)\.xml$/)?.[1] ?? 0);
				const nb = Number(b.match(/slide(\d+)\.xml$/)?.[1] ?? 0);
				return na - nb;
			});
		orderedSlidePaths.push(...slideNames);
	}

	// 2. Theme extraction
	let theme: ExtractedPptxTheme | undefined;
	const themeFile = zip.file("ppt/theme/theme1.xml");
	if (themeFile) {
		const themeXml = await themeFile.async("string");
		theme = extractThemeFromXml(themeXml);
	}

	// 3. Per-slide parsing
	const slides: ExtractedPptxSlide[] = [];
	const totalSlides = orderedSlidePaths.length;

	for (let i = 0; i < totalSlides; i++) {
		const slidePath = orderedSlidePaths[i];
		const slideXml = (await zip.file(slidePath)?.async("string")) ?? "";
		const slideNo = i + 1;

		const tables = extractTablesFromSlideXml(slideXml);
		const xmlWithoutTables = slideXml.replace(/<a:tbl\b[^>]*>[\s\S]*?<\/a:tbl>/g, "");

		// Extract shapes individually to distinguish title placeholder vs body text
		let title = "";
		let subtitle: string | undefined;
		const bodyParagraphs: string[] = [];

		const spRegex = /<p:sp\b[^>]*>([\s\S]*?)<\/p:sp>/g;
		let spMatch: RegExpExecArray | null;
		while ((spMatch = spRegex.exec(xmlWithoutTables)) !== null) {
			const spXml = spMatch[1];
			const paras = extractParagraphsFromXml(spXml);
			if (paras.length === 0) continue;

			const phMatch = spXml.match(/<p:ph[^>]*type="([^"]+)"/);
			const phType = phMatch?.[1];
			if ((phType === "title" || phType === "ctrTitle") && !title) {
				title = paras.join(" ");
			} else if (phType === "subTitle" && !subtitle) {
				subtitle = paras.join(" ");
			} else if (phType === "sldNum" || phType === "ftr" || phType === "dt") {
				// Skip slide number / footer / date chrome
			} else {
				bodyParagraphs.push(...paras);
			}
		}

		// If no explicit title placeholder was found, promote first short paragraph to title
		if (!title && bodyParagraphs.length > 0) {
			title = bodyParagraphs.shift()!;
		}

		// Strip slide number artifacts like "01 / 12"
		const cleanedParagraphs = bodyParagraphs.filter((p) => !/^\d{1,2}\s*\/\s*\d{1,2}$/.test(p));

		// Count images
		const picMatches = slideXml.match(/<p:pic\b/g);
		const imageCount = picMatches ? picMatches.length : 0;

		// Read speaker notes if present
		let notes = "";
		const slideFileNum = slidePath.match(/slide(\d+)\.xml$/)?.[1];
		if (slideFileNum) {
			const notesXml = await zip.file(`ppt/notesSlides/notesSlide${slideFileNum}.xml`)?.async("string");
			if (notesXml) {
				const noteParas = extractParagraphsFromXml(notesXml).filter((p) => !/^\d+$/.test(p));
				notes = noteParas.join("\n");
			}
		}

		const fullText = [title, subtitle ?? "", ...cleanedParagraphs].join(" ");
		const units = countReadableUnits(fullText);
		const issues: string[] = [];

		if (!title) issues.push("缺少明确页面标题");
		if (units.totalUnits > 180) issues.push(`文字密度过高（约 ${units.totalUnits} 字/词），建议拆页或卡片化精简`);
		if (cleanedParagraphs.length > 7) issues.push(`段落/要点过多（${cleanedParagraphs.length} 条），建议精炼至 3-5 条`);
		if (tables.some((t) => t.headers.length > 6 || t.rows.length > 8)) {
			issues.push("表格行列数过多，建议摘要化展示");
		}

		const suggestedLayout = inferSuggestedLayout(
			slideNo,
			totalSlides,
			title,
			cleanedParagraphs,
			tables,
			imageCount,
		);

		slides.push({
			slideNumber: slideNo,
			title,
			subtitle,
			paragraphs: cleanedParagraphs,
			tables,
			notes,
			imageCount,
			charCount: fullText.length,
			wordCount: units.totalUnits,
			suggestedLayout,
			issues,
		});
	}

	// 4. Overall diagnostics
	const overallIssues: string[] = [];
	const beautifyRecommendations: string[] = [];

	const denseSlides = slides.filter((s) => s.wordCount > 180);
	if (denseSlides.length > 0) {
		overallIssues.push(`共有 ${denseSlides.length} 页存在文字墙风险（页码：${denseSlides.map((s) => s.slideNumber).join(", ")}）`);
		beautifyRecommendations.push("对高密度页面进行提炼拆页，改用 cards 网格或 two_column 双栏卡片降低视觉压迫感。");
	}

	const uniqueSuggested = new Set(slides.map((s) => s.suggestedLayout));
	if (slides.length >= 6 && uniqueSuggested.size <= 3) {
		overallIssues.push("原稿版式结构偏单一，大部分为常规列表页。");
		beautifyRecommendations.push("建议将关键成果提炼为 metrics 大数字看板、将对比信息转为 two_column/comparison、将流程转为 timeline/process。");
	}

	if (slides.length >= 8 && !slides.some((s) => s.suggestedLayout === "agenda" || s.suggestedLayout === "section")) {
		beautifyRecommendations.push("建议增加目录页(agenda)与章节过渡页(section)建立清晰的叙事节奏。");
	}

	if (theme) {
		beautifyRecommendations.push(
			`已解析原 PPT 主题 "${theme.name}"，可选择用现有大师模板彻底焕新，或调用 ppt_template_import_pptx 保留企业原配色并升级排版体系。`,
		);
	}

	return {
		filePath,
		slideCount: slides.length,
		canvas: {
			widthInches,
			heightInches,
			ratio: inferCanvasRatio(widthInches, heightInches),
		},
		theme,
		slides,
		overallIssues,
		beautifyRecommendations,
	};
}

/**
 * Extract first image inside a given slide (1-indexed) as a data URI, if available.
 */
export async function extractSlideFirstImageDataUri(
	filePath: string,
	slideNumber: number,
): Promise<string | undefined> {
	const data = await readFile(filePath);
	const zip = await JSZip.loadAsync(data);
	const relsPath = `ppt/slides/_rels/slide${slideNumber}.xml.rels`;
	const relsXml = await zip.file(relsPath)?.async("string");
	if (!relsXml) return undefined;

	const imgMatch = relsXml.match(/Target="\.\.\/media\/([^"]+\.(png|jpe?g|gif|webp))"/i);
	if (!imgMatch) return undefined;

	const mediaFile = zip.file(`ppt/media/${imgMatch[1]}`);
	if (!mediaFile) return undefined;

	const ext = imgMatch[2].toLowerCase();
	const mime = ext === "jpg" || ext === "jpeg" ? "image/jpeg" : `image/${ext}`;
	const b64 = await mediaFile.async("base64");
	return `data:${mime};base64,${b64}`;
}

/**
 * Convert an existing .pptx theme into a ready-to-save CreateTemplateInput.
 */
export async function extractTemplateInputFromPptx(
	filePath: string,
	options?: {
		id?: string;
		name?: string;
		description?: string;
		scope?: "global" | "project";
	},
): Promise<{ input: CreateTemplateInput; inspected: InspectedPptxReport }> {
	const inspected = await inspectPptxFile(filePath);
	const colors = inspected.theme?.colors ?? {};
	const baseName = options?.name?.trim() || inspected.theme?.name || basename(filePath, ".pptx");

	const bgCandidate = colors.lt1 ?? "FFFFFF";
	const mode: "light" | "dark" = isDarkColor(bgCandidate) ? "dark" : "light";
	const primary = colors.accent1 ?? colors.dk2 ?? (mode === "dark" ? "38BDF8" : "1E3A8A");
	const secondary = colors.accent2 ?? colors.dk2 ?? primary;
	const accent = colors.accent3 ?? colors.accent4 ?? colors.accent2 ?? "D97706";
	const chartPalette = [
		colors.accent1,
		colors.accent2,
		colors.accent3,
		colors.accent4,
		colors.accent5,
		colors.accent6,
	].filter((c): c is string => Boolean(c));

	const input: CreateTemplateInput = {
		id: options?.id ? slugifyTemplateId(options.id) : slugifyTemplateId(baseName),
		name: baseName,
		description:
			options?.description?.trim() ||
			`从现有 PPTX 文件 (${basename(filePath)}) 自动提取的主题模板，保留原有品牌色板与字体规范，并赋予 15 种专业版式能力。`,
		category: "custom",
		tags: ["导入模板", "pptx", mode === "dark" ? "深色" : "浅色"],
		scope: options?.scope ?? "global",
		canvasRatio: inspected.canvas.ratio,
		palette: {
			mode,
			background: bgCandidate,
			primary,
			secondary,
			accent,
			textPrimary: colors.dk1,
			chartPalette: chartPalette.length >= 3 ? chartPalette : undefined,
		},
		typography: {
			headingFont: inspected.theme?.majorFont ?? "Microsoft YaHei",
			bodyFont: inspected.theme?.minorFont ?? "Microsoft YaHei",
		},
		autoFixContrast: true,
	};

	return { input, inspected };
}

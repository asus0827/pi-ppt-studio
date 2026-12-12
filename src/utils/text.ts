import { resolve } from "node:path";

/**
 * Strip optional leading `@` that some LLMs attach to path arguments, then resolve against cwd.
 */
export function resolveToolPath(cwd: string, rawPath: string): string {
	const cleaned = rawPath.trim().replace(/^@/, "");
	return resolve(cwd, cleaned);
}

/**
 * Convert arbitrary name/id into a safe kebab-case template ID.
 */
export function slugifyTemplateId(input: string): string {
	const ascii = input
		.trim()
		.toLowerCase()
		.replace(/[^a-z0-9\s_-]/g, "")
		.replace(/[\s_]+/g, "-")
		.replace(/-+/g, "-")
		.replace(/^-|-$/g, "");

	if (ascii.length >= 2) {
		return ascii.slice(0, 48);
	}

	// Deterministic fallback for pure non-ASCII names (e.g., pure Chinese)
	let hash = 2166136261;
	for (let i = 0; i < input.length; i++) {
		hash ^= input.charCodeAt(i);
		hash = Math.imul(hash, 16777619);
	}
	const hex = (hash >>> 0).toString(16).slice(0, 6);
	return `tpl-${hex}`;
}

/**
 * Estimate visual character width in em-units (CJK ~ 1.0 em, ASCII uppercase ~ 0.62 em, lowercase ~ 0.52 em).
 */
export function visualUnits(text: string): number {
	let units = 0;
	for (const ch of text) {
		const code = ch.codePointAt(0) ?? 0;
		if (
			(code >= 0x4e00 && code <= 0x9fff) ||
			(code >= 0x3000 && code <= 0x30ff) ||
			(code >= 0xff00 && code <= 0xffef) ||
			(code >= 0xac00 && code <= 0xd7af)
		) {
			units += 1.02;
		} else if (ch >= "A" && ch <= "Z") {
			units += 0.64;
		} else if (ch === " ") {
			units += 0.3;
		} else {
			units += 0.54;
		}
	}
	return units;
}

/**
 * Estimate how many lines `text` will wrap into inside a box of `boxWidthInches` at `fontSizePt`.
 */
export function estimateWrappedLines(text: string, boxWidthInches: number, fontSizePt: number): number {
	if (!text) return 0;
	const usableWidthPt = Math.max(24, boxWidthInches * 72 - 10);
	const maxUnitsPerLine = Math.max(4, usableWidthPt / Math.max(6, fontSizePt));
	const paragraphs = text.split(/\r?\n/);
	let totalLines = 0;
	for (const para of paragraphs) {
		const u = visualUnits(para);
		totalLines += Math.max(1, Math.ceil(u / maxUnitsPerLine));
	}
	return totalLines;
}

/**
 * Compute an optimal font size that comfortably fits `text` inside `(boxWidthInches, boxHeightInches)`
 * without clipping or overlapping.
 */
export function fitFontSize(
	text: string,
	boxWidthInches: number,
	boxHeightInches: number,
	preferredPt: number,
	minPt = 9,
	lineHeightFactor = 1.32,
): number {
	if (!text.trim()) return preferredPt;
	const availableHeightPt = Math.max(14, boxHeightInches * 72 - 6);
	let size = preferredPt;
	while (size > minPt) {
		const lines = estimateWrappedLines(text, boxWidthInches, size);
		const neededHeightPt = lines * size * lineHeightFactor;
		if (neededHeightPt <= availableHeightPt) {
			return size;
		}
		size -= 1;
	}
	return minPt;
}

/**
 * Count logical words/characters for density auditing (CJK characters count as 1 unit each; Latin words count as 1 unit each).
 */
export function countReadableUnits(text: string): { cjkChars: number; latinWords: number; totalUnits: number } {
	const cjkMatches = text.match(/[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]/g);
	const cjkChars = cjkMatches ? cjkMatches.length : 0;
	const nonCjk = text.replace(/[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]/g, " ");
	const latinMatches = nonCjk.match(/[A-Za-z0-9%$¥€.,+-]+/g);
	const latinWords = latinMatches ? latinMatches.length : 0;
	return {
		cjkChars,
		latinWords,
		totalUnits: cjkChars + latinWords,
	};
}

export function escapeHtml(input: string): string {
	return input
		.replace(/&/g, "&amp;")
		.replace(/</g, "&lt;")
		.replace(/>/g, "&gt;")
		.replace(/"/g, "&quot;")
		.replace(/'/g, "&#39;");
}

export function decodeXmlEntities(input: string): string {
	return input
		.replace(/&amp;/g, "&")
		.replace(/&lt;/g, "<")
		.replace(/&gt;/g, ">")
		.replace(/&quot;/g, '"')
		.replace(/&apos;/g, "'")
		.replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(Number.parseInt(dec, 10)))
		.replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(Number.parseInt(hex, 16)));
}

export function truncateText(text: string, maxChars: number): string {
	if (text.length <= maxChars) return text;
	return `${text.slice(0, Math.max(0, maxChars - 1)).trimEnd()}…`;
}

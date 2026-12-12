import type { SemanticColors, TemplatePalette } from "../types.ts";

export interface RGB {
	r: number;
	g: number;
	b: number;
}

export interface HSL {
	h: number;
	s: number;
	l: number;
}

const DEFAULT_SEMANTIC_LIGHT: SemanticColors = {
	success: "16A34A",
	warning: "D97706",
	danger: "DC2626",
	info: "2563EB",
};

const DEFAULT_SEMANTIC_DARK: SemanticColors = {
	success: "4ADE80",
	warning: "FBBF24",
	danger: "F87171",
	info: "60A5FA",
};

/**
 * Normalize a hex color string to uppercase 6-char hex without leading `#`.
 * Returns fallback if invalid.
 */
export function normalizeHex(color: string | undefined, fallback = "1E3A8A"): string {
	if (!color || typeof color !== "string") return fallback;
	const cleaned = color.trim().replace(/^#/, "").toUpperCase();
	if (/^[0-9A-F]{6}$/.test(cleaned)) {
		return cleaned;
	}
	if (/^[0-9A-F]{3}$/.test(cleaned)) {
		return cleaned
			.split("")
			.map((ch) => ch + ch)
			.join("");
	}
	return fallback;
}

export function isValidHex(color: string | undefined): boolean {
	if (!color || typeof color !== "string") return false;
	const cleaned = color.trim().replace(/^#/, "");
	return /^[0-9A-Fa-f]{6}$/.test(cleaned) || /^[0-9A-Fa-f]{3}$/.test(cleaned);
}

export function hexToRgb(hex: string): RGB {
	const norm = normalizeHex(hex);
	return {
		r: Number.parseInt(norm.slice(0, 2), 16),
		g: Number.parseInt(norm.slice(2, 4), 16),
		b: Number.parseInt(norm.slice(4, 6), 16),
	};
}

export function rgbToHex({ r, g, b }: RGB): string {
	const clamp = (n: number) => Math.max(0, Math.min(255, Math.round(n)));
	return [clamp(r), clamp(g), clamp(b)]
		.map((v) => v.toString(16).padStart(2, "0"))
		.join("")
		.toUpperCase();
}

export function rgbToHsl({ r, g, b }: RGB): HSL {
	const rn = r / 255;
	const gn = g / 255;
	const bn = b / 255;
	const max = Math.max(rn, gn, bn);
	const min = Math.min(rn, gn, bn);
	let h = 0;
	let s = 0;
	const l = (max + min) / 2;

	if (max !== min) {
		const d = max - min;
		s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
		switch (max) {
			case rn:
				h = (gn - bn) / d + (gn < bn ? 6 : 0);
				break;
			case gn:
				h = (bn - rn) / d + 2;
				break;
			default:
				h = (rn - gn) / d + 4;
				break;
		}
		h *= 60;
	}

	return { h, s: s * 100, l: l * 100 };
}

export function hslToRgb({ h, s, l }: HSL): RGB {
	const hn = ((h % 360) + 360) % 360;
	const sn = Math.max(0, Math.min(100, s)) / 100;
	const ln = Math.max(0, Math.min(100, l)) / 100;

	if (sn === 0) {
		const v = Math.round(ln * 255);
		return { r: v, g: v, b: v };
	}

	const q = ln < 0.5 ? ln * (1 + sn) : ln + sn - ln * sn;
	const p = 2 * ln - q;
	const hueToRgb = (t: number) => {
		let tn = t;
		if (tn < 0) tn += 1;
		if (tn > 1) tn -= 1;
		if (tn < 1 / 6) return p + (q - p) * 6 * tn;
		if (tn < 1 / 2) return q;
		if (tn < 2 / 3) return p + (q - p) * (2 / 3 - tn) * 6;
		return p;
	};

	const hk = hn / 360;
	return {
		r: Math.round(hueToRgb(hk + 1 / 3) * 255),
		g: Math.round(hueToRgb(hk) * 255),
		b: Math.round(hueToRgb(hk - 1 / 3) * 255),
	};
}

export function shiftHue(hex: string, degrees: number, saturationDelta = 0, lightnessDelta = 0): string {
	const hsl = rgbToHsl(hexToRgb(hex));
	return rgbToHex(
		hslToRgb({
			h: hsl.h + degrees,
			s: Math.max(5, Math.min(95, hsl.s + saturationDelta)),
			l: Math.max(10, Math.min(92, hsl.l + lightnessDelta)),
		}),
	);
}

/**
 * Blend two hex colors. weight=0 returns hexA, weight=1 returns hexB.
 */
export function mixHex(hexA: string, hexB: string, weight: number): string {
	const a = hexToRgb(hexA);
	const b = hexToRgb(hexB);
	const w = Math.max(0, Math.min(1, weight));
	return rgbToHex({
		r: a.r * (1 - w) + b.r * w,
		g: a.g * (1 - w) + b.g * w,
		b: a.b * (1 - w) + b.b * w,
	});
}

/**
 * Relative luminance per WCAG 2.1 (0 = black, 1 = white).
 */
export function relativeLuminance(hex: string): number {
	const { r, g, b } = hexToRgb(hex);
	const convert = (channel: number) => {
		const s = channel / 255;
		return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
	};
	return 0.2126 * convert(r) + 0.7152 * convert(g) + 0.0722 * convert(b);
}

export function isDarkColor(hex: string): boolean {
	return relativeLuminance(hex) < 0.22;
}

/**
 * WCAG 2.1 contrast ratio between two colors (1.0 to 21.0).
 */
export function contrastRatio(hexA: string, hexB: string): number {
	const l1 = relativeLuminance(hexA);
	const l2 = relativeLuminance(hexB);
	const lighter = Math.max(l1, l2);
	const darker = Math.min(l1, l2);
	return Number(((lighter + 0.05) / (darker + 0.05)).toFixed(2));
}

/**
 * Pick high-contrast text color (dark or light) against a background.
 */
export function pickReadableText(backgroundHex: string, darkCandidate = "0F172A", lightCandidate = "FFFFFF"): string {
	const darkRatio = contrastRatio(darkCandidate, backgroundHex);
	const lightRatio = contrastRatio(lightCandidate, backgroundHex);
	return lightRatio >= darkRatio ? normalizeHex(lightCandidate) : normalizeHex(darkCandidate);
}

/**
 * Derive a harmonious 6-color chart palette from primary, secondary, and accent colors.
 */
export function deriveChartPalette(primary: string, secondary: string, accent: string, mode: "light" | "dark"): string[] {
	const p = normalizeHex(primary);
	const s = normalizeHex(secondary);
	const a = normalizeHex(accent);
	const fourth = shiftHue(p, 45, 0, mode === "dark" ? 8 : -4);
	const fifth = shiftHue(a, -55, -5, mode === "dark" ? 6 : -6);
	const sixth = mode === "dark" ? mixHex(p, "E2E8F0", 0.35) : mixHex(s, "64748B", 0.4);
	return [p, a, s, fourth, fifth, sixth];
}

export interface PaletteBuildResult {
	palette: TemplatePalette;
	adjustments: string[];
}

/**
 * Build a complete, WCAG-validated palette from partial user/AI overrides + base palette.
 */
export function buildHarmoniousPalette(
	base: TemplatePalette,
	overrides?: Partial<Omit<TemplatePalette, "semantic">> & { semantic?: Partial<SemanticColors> },
	autoFixContrast = true,
): PaletteBuildResult {
	const adjustments: string[] = [];
	const o = overrides ?? {};

	const inferredMode: "light" | "dark" =
		o.mode ?? (o.background ? (isDarkColor(normalizeHex(o.background)) ? "dark" : "light") : base.mode);

	const modeChanged = inferredMode !== base.mode;
	const defaultBg = inferredMode === "dark" ? "0B1120" : "F8FAFC";
	const background = normalizeHex(o.background, modeChanged ? defaultBg : base.background);

	const primary = normalizeHex(o.primary, base.primary);
	const secondary = normalizeHex(
		o.secondary,
		o.primary ? shiftHue(primary, 28, -8, inferredMode === "dark" ? 10 : -6) : base.secondary,
	);
	const accent = normalizeHex(
		o.accent,
		o.primary ? shiftHue(primary, 150, 8, inferredMode === "dark" ? 12 : 0) : base.accent,
	);

	const defaultSurface =
		inferredMode === "dark" ? mixHex(background, "FFFFFF", 0.08) : background === "FFFFFF" ? "F8FAFC" : "FFFFFF";
	const surface = normalizeHex(o.surface, modeChanged || o.background ? defaultSurface : base.surface);

	const defaultSurfaceAlt =
		inferredMode === "dark" ? mixHex(surface, "FFFFFF", 0.07) : mixHex(surface, primary, 0.06);
	const surfaceAlt = normalizeHex(
		o.surfaceAlt,
		modeChanged || o.background || o.surface ? defaultSurfaceAlt : base.surfaceAlt,
	);

	const defaultBorder =
		inferredMode === "dark" ? mixHex(background, "FFFFFF", 0.18) : mixHex(background, "0F172A", 0.14);
	const border = normalizeHex(o.border, modeChanged || o.background ? defaultBorder : base.border);

	let textPrimary = normalizeHex(
		o.textPrimary,
		modeChanged ? (inferredMode === "dark" ? "F1F5F9" : "0F172A") : base.textPrimary,
	);
	let textSecondary = normalizeHex(
		o.textSecondary,
		modeChanged ? (inferredMode === "dark" ? "CBD5E1" : "475569") : base.textSecondary,
	);
	let textMuted = normalizeHex(
		o.textMuted,
		modeChanged ? (inferredMode === "dark" ? "94A3B8" : "64748B") : base.textMuted,
	);
	let textOnPrimary = normalizeHex(o.textOnPrimary, pickReadableText(primary));

	if (autoFixContrast) {
		if (contrastRatio(textPrimary, background) < 4.5) {
			const fixed = pickReadableText(background, "0F172A", "F8FAFC");
			adjustments.push(
				`自动优化 textPrimary (#${textPrimary} -> #${fixed}) 以满足背景 #${background} 的 WCAG AA 对比度`,
			);
			textPrimary = fixed;
		}
		if (contrastRatio(textSecondary, background) < 3.2) {
			const fixed = mixHex(textPrimary, background, 0.28);
			adjustments.push(`自动优化 textSecondary (#${textSecondary} -> #${fixed}) 以提升次级文本可读性`);
			textSecondary = fixed;
		}
		if (contrastRatio(textMuted, background) < 2.6) {
			const fixed = mixHex(textPrimary, background, 0.45);
			adjustments.push(`自动优化 textMuted (#${textMuted} -> #${fixed}) 以保证页脚和注释可见`);
			textMuted = fixed;
		}
		if (contrastRatio(textOnPrimary, primary) < 4.5) {
			const fixed = pickReadableText(primary, "0F172A", "FFFFFF");
			adjustments.push(
				`自动优化 textOnPrimary (#${textOnPrimary} -> #${fixed}) 以确保主色块 #${primary} 上文字清晰`,
			);
			textOnPrimary = fixed;
		}
	}

	const chartPalette =
		o.chartPalette && o.chartPalette.length >= 3
			? o.chartPalette.map((c) => normalizeHex(c))
			: o.primary || o.secondary || o.accent
				? deriveChartPalette(primary, secondary, accent, inferredMode)
				: base.chartPalette;

	const semanticBase = inferredMode === "dark" ? DEFAULT_SEMANTIC_DARK : DEFAULT_SEMANTIC_LIGHT;
	const semantic: SemanticColors = {
		success: normalizeHex(o.semantic?.success, base.semantic?.success ?? semanticBase.success),
		warning: normalizeHex(o.semantic?.warning, base.semantic?.warning ?? semanticBase.warning),
		danger: normalizeHex(o.semantic?.danger, base.semantic?.danger ?? semanticBase.danger),
		info: normalizeHex(o.semantic?.info, base.semantic?.info ?? semanticBase.info),
	};

	return {
		palette: {
			mode: inferredMode,
			background,
			surface,
			surfaceAlt,
			primary,
			secondary,
			accent,
			textPrimary,
			textSecondary,
			textMuted,
			textOnPrimary,
			border,
			chartPalette,
			semantic,
		},
		adjustments,
	};
}

/**
 * Format hex as CSS #RRGGBB.
 */
export function cssHex(hex: string): string {
	return `#${normalizeHex(hex)}`;
}

/**
 * Format hex with alpha for CSS rgba().
 */
export function cssRgba(hex: string, alpha: number): string {
	const { r, g, b } = hexToRgb(hex);
	return `rgba(${r}, ${g}, ${b}, ${Math.max(0, Math.min(1, alpha)).toFixed(2)})`;
}

/**
 * Render an ANSI 24-bit color swatch block for TUI display.
 */
export function ansiColorSwatch(hex: string, label = "██"): string {
	const { r, g, b } = hexToRgb(hex);
	return `\x1b[38;2;${r};${g};${b}m${label}\x1b[0m`;
}

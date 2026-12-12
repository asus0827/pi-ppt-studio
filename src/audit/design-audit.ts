import type {
	AuditFinding,
	ContrastCheckResult,
	DeckSpec,
	DesignAuditReport,
	PptTemplate,
	SlideSpec,
} from "../types.ts";
import { contrastRatio } from "../utils/color.ts";
import { countReadableUnits, visualUnits } from "../utils/text.ts";

export function auditTemplateContrast(template: PptTemplate): ContrastCheckResult[] {
	const p = template.palette;
	const pairs: Array<[string, string, string]> = [
		["主正文 / 主背景", p.textPrimary, p.background],
		["次级正文 / 主背景", p.textSecondary, p.background],
		["主正文 / 卡片表面", p.textPrimary, p.surface],
		["主色文字 / 主品牌色", p.textOnPrimary, p.primary],
	];

	return pairs.map(([pair, foreground, background]) => {
		const ratio = contrastRatio(foreground, background);
		return {
			pair,
			foreground,
			background,
			ratio,
			passesAA: ratio >= 4.5,
			passesAAA: ratio >= 7.0,
		};
	});
}

function collectSlideText(slide: SlideSpec): string {
	const parts: string[] = [];
	if (slide.title) parts.push(slide.title);
	if (slide.subtitle) parts.push(slide.subtitle);

	switch (slide.layout) {
		case "cover":
			if (slide.badge) parts.push(slide.badge);
			if (slide.highlights) parts.push(...slide.highlights);
			break;
		case "agenda":
			for (const item of slide.items) {
				parts.push(item.title, item.description ?? "");
			}
			break;
		case "section":
			if (slide.takeaway) parts.push(slide.takeaway);
			break;
		case "content":
			if (slide.lead) parts.push(slide.lead);
			for (const b of slide.bullets) {
				if (typeof b === "string") parts.push(b);
				else parts.push(b.title, b.detail ?? "");
			}
			if (slide.callout) parts.push(slide.callout.text);
			break;
		case "two_column":
			parts.push(slide.left.heading, slide.left.summary ?? "", ...slide.left.bullets);
			parts.push(slide.right.heading, slide.right.summary ?? "", ...slide.right.bullets);
			if (slide.bottomTakeaway) parts.push(slide.bottomTakeaway);
			break;
		case "cards":
			for (const c of slide.cards) {
				parts.push(c.title, c.metric ?? "", c.description);
			}
			break;
		case "metrics":
			for (const m of slide.metrics) {
				parts.push(m.value, m.label, m.delta ?? "", m.detail ?? "");
			}
			if (slide.insight) parts.push(slide.insight);
			break;
		case "chart":
			for (const s of slide.series) {
				parts.push(s.name, ...s.labels);
			}
			for (const ins of slide.insights ?? []) {
				parts.push(ins.title ?? "", ins.text);
			}
			break;
		case "table":
			parts.push(...slide.headers);
			for (const row of slide.rows) parts.push(...row);
			if (slide.footnote) parts.push(slide.footnote);
			break;
		case "timeline":
			for (const st of slide.steps) parts.push(st.period, st.title, st.description);
			break;
		case "process":
			for (const st of slide.steps) parts.push(st.title, st.description, st.deliverable ?? "");
			break;
		case "comparison":
			for (const opt of slide.options) {
				parts.push(opt.name, opt.subtitle ?? "", ...(opt.pros ?? []), ...(opt.cons ?? []));
				for (const item of opt.items ?? []) parts.push(item.label, item.value);
			}
			break;
		case "quote":
			parts.push(slide.quote, slide.author ?? "", slide.role ?? "", slide.context ?? "");
			break;
		case "image_text":
			parts.push(slide.heading ?? "", slide.body ?? "", ...(slide.bullets ?? []), slide.imageCaption ?? "");
			break;
		case "closing":
			parts.push(...(slide.takeaways ?? []), slide.cta ?? "");
			for (const c of slide.contact ?? []) parts.push(c.label, c.value);
			break;
	}

	return parts.filter(Boolean).join(" ");
}

export function auditDeckDesign(deck: DeckSpec, template: PptTemplate): DesignAuditReport {
	const findings: AuditFinding[] = [];
	const contrastChecks = auditTemplateContrast(template);
	const layoutDistribution: Record<string, number> = {};

	let score = 100;

	// 1. Template contrast audit
	for (const check of contrastChecks) {
		if (!check.passesAA) {
			const severe = check.ratio < 3.0;
			score -= severe ? 12 : 6;
			findings.push({
				severity: severe ? "error" : "warning",
				category: "contrast",
				message: `色彩对比度偏低：${check.pair} (#${check.foreground} on #${check.background}) 仅 ${check.ratio}:1`,
				suggestion: "建议将文字与背景对比度提升至 4.5:1 以上（WCAG AA 标准）以保证投影清晰可读。",
			});
		}
	}

	const slides = deck.slides;
	if (slides.length === 0) {
		return {
			score: 0,
			grade: "D",
			totalSlides: 0,
			layoutDistribution,
			contrastChecks,
			findings: [
				{
					severity: "error",
					category: "structure",
					message: "演示文稿没有任何幻灯片。",
				},
			],
			summary: "演示文稿为空，无法评分。",
		};
	}

	// 2. Structure checks
	if (slides[0].layout !== "cover") {
		score -= 5;
		findings.push({
			severity: "info",
			category: "structure",
			slideIndex: 1,
			message: "首页未使用 cover 封面版式。",
			suggestion: "建议第 1 页采用 cover 版式，以建立完整主题印象和视觉基调。",
		});
	}
	if (slides.length >= 4 && slides[slides.length - 1].layout !== "closing") {
		score -= 3;
		findings.push({
			severity: "info",
			category: "structure",
			slideIndex: slides.length,
			message: "尾页未使用 closing 结束/行动号召版式。",
			suggestion: "建议末页使用 closing 版式收束核心结论或联系方式。",
		});
	}
	if (slides.length >= 8 && !slides.some((s) => s.layout === "agenda" || s.layout === "section")) {
		score -= 5;
		findings.push({
			severity: "warning",
			category: "structure",
			message: `共 ${slides.length} 页但缺少目录页(agenda)或章节过渡页(section)。`,
			suggestion: "8 页以上演示建议加入目录页或章节过渡页，帮助观众建立清晰导航。",
		});
	}

	// 3. Per-slide density, typography, data checks & rhythm tracking
	let consecutiveLayout = "";
	let consecutiveCount = 0;

	for (let i = 0; i < slides.length; i++) {
		const slide = slides[i];
		const pageNo = i + 1;
		layoutDistribution[slide.layout] = (layoutDistribution[slide.layout] ?? 0) + 1;

		// Layout repetition rhythm check
		if (slide.layout === consecutiveLayout && slide.layout !== "section") {
			consecutiveCount += 1;
			if (consecutiveCount === 3) {
				score -= 6;
				findings.push({
					severity: "warning",
					category: "rhythm",
					slideIndex: pageNo,
					message: `第 ${pageNo - 2}~${pageNo} 页连续 3 页使用相同版式 "${slide.layout}"，视觉节奏偏单调。`,
					suggestion: "建议穿插 cards、two_column、metrics、chart、timeline 或 quote 增强节奏变化。",
				});
			}
		} else {
			consecutiveLayout = slide.layout;
			consecutiveCount = 1;
		}

		// Title clarity check
		if (slide.title && visualUnits(slide.title) > 34) {
			score -= 2;
			findings.push({
				severity: "info",
				category: "typography",
				slideIndex: pageNo,
				message: `第 ${pageNo} 页标题偏长（"${slide.title.slice(0, 24)}…"），可能折行过多。`,
				suggestion: "建议标题精炼在 16-24 个汉字以内，补充说明放入 subtitle 副标题。",
			});
		}

		// Density check
		const fullText = collectSlideText(slide);
		const { totalUnits } = countReadableUnits(fullText);
		const densityLimit = slide.layout === "table" ? 260 : 165;
		if (totalUnits > densityLimit + 65) {
			score -= 7;
			findings.push({
				severity: "error",
				category: "density",
				slideIndex: pageNo,
				message: `第 ${pageNo} 页（${slide.layout}）信息过载（约 ${totalUnits} 词/字），容易形成文字墙。`,
				suggestion: "建议拆分为 2 页，或删减冗余形容词、提炼成短句卡片或图表。",
			});
		} else if (totalUnits > densityLimit) {
			score -= 3;
			findings.push({
				severity: "warning",
				category: "density",
				slideIndex: pageNo,
				message: `第 ${pageNo} 页（${slide.layout}）文字偏密（约 ${totalUnits} 词/字）。`,
				suggestion: "建议压缩每条要点在 1-2 行内，保留更多留白。",
			});
		}

		// Layout-specific checks
		if (slide.layout === "content" && slide.bullets.length > template.designGuidance.maxBulletsPerSlide + 1) {
			score -= 4;
			findings.push({
				severity: "warning",
				category: "density",
				slideIndex: pageNo,
				message: `第 ${pageNo} 页有 ${slide.bullets.length} 条要点，超出本模板建议上限（${template.designGuidance.maxBulletsPerSlide} 条）。`,
				suggestion: "建议改用 cards 网格版式或拆分到两页。",
			});
		}

		if (slide.layout === "table") {
			if (slide.headers.length > 6 || slide.rows.length > 8) {
				score -= 4;
				findings.push({
					severity: "warning",
					category: "data",
					slideIndex: pageNo,
					message: `第 ${pageNo} 页表格尺寸较大（${slide.rows.length} 行 × ${slide.headers.length} 列），投影可读性会下降。`,
					suggestion: "建议精简至 5 列 7 行以内，或将关键趋势转为 chart 图表展示。",
				});
			}
		}

		if (slide.layout === "cards" && slide.cards.length > 6) {
			score -= 4;
			findings.push({
				severity: "warning",
				category: "density",
				slideIndex: pageNo,
				message: `第 ${pageNo} 页包含 ${slide.cards.length} 张卡片，布局较拥挤。`,
				suggestion: "单页 cards 建议控制在 2~6 张之间。",
			});
		}
	}

	// 4. Overall layout diversity bonus / penalty
	const uniqueLayouts = Object.keys(layoutDistribution).length;
	if (slides.length >= 6 && uniqueLayouts <= 2) {
		score -= 8;
		findings.push({
			severity: "warning",
			category: "rhythm",
			message: `共 ${slides.length} 页仅使用了 ${uniqueLayouts} 种版式，未充分发挥模板多版式美化能力。`,
			suggestion: "建议根据内容语义灵活选用 metrics、cards、two_column、chart、timeline、comparison、quote 等版式。",
		});
	} else if (uniqueLayouts >= 4) {
		findings.push({
			severity: "pass",
			category: "rhythm",
			message: `版式编排丰富，共运用 ${uniqueLayouts} 种不同语义版式，视觉节奏良好。`,
		});
	}

	if (contrastChecks.every((c) => c.passesAA)) {
		findings.push({
			severity: "pass",
			category: "contrast",
			message: "所有核心文字与背景配色均通过 WCAG AA (≥4.5:1) 可读性检验。",
		});
	}

	score = Math.max(0, Math.min(100, Math.round(score)));
	const grade: DesignAuditReport["grade"] =
		score >= 95 ? "A+" : score >= 88 ? "A" : score >= 80 ? "B+" : score >= 70 ? "B" : score >= 60 ? "C" : "D";

	const warnCount = findings.filter((f) => f.severity === "warning").length;
	const errCount = findings.filter((f) => f.severity === "error").length;

	const summary =
		errCount === 0 && warnCount === 0
			? `视觉体检优秀（${score} 分 / ${grade}）：对比度、版式多样性与单页信息密度均符合专业演示标准。`
			: `视觉体检得分 ${score} 分（${grade}）：发现 ${errCount} 项高优先级问题、${warnCount} 项优化建议。`;

	return {
		score,
		grade,
		totalSlides: slides.length,
		layoutDistribution,
		contrastChecks,
		findings,
		summary,
	};
}

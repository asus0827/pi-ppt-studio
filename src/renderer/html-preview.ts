import { mkdir, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import type {
	ChartSlideSpec,
	DeckSpec,
	DesignAuditReport,
	PptTemplate,
	SlideSpec,
	StructuredBullet,
} from "../types.ts";
import { cssHex, cssRgba, mixHex, pickReadableText } from "../utils/color.ts";
import { escapeHtml } from "../utils/text.ts";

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

function renderSvgChart(slide: ChartSlideSpec, template: PptTemplate): string {
	const p = template.palette;
	const colors = p.chartPalette.map(cssHex);
	const textColor = cssHex(p.textPrimary);
	const mutedColor = cssHex(p.textSecondary);
	const borderColor = cssHex(p.border);

	const W = 540;
	const H = 310;
	const series = slide.series;
	if (!series.length || !series[0].values.length) {
		return `<div class="chart-empty">暂无图表数据</div>`;
	}

	const labels = series[0].labels;
	const allValues = series.flatMap((s) => s.values);
	const maxVal = Math.max(...allValues, 1) * 1.15;

	if (slide.chartType === "pie" || slide.chartType === "doughnut") {
		const vals = series[0].values;
		const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
		const cx = 165;
		const cy = 155;
		const r = 112;
		const innerR = slide.chartType === "doughnut" ? 60 : 0;
		let startAngle = -Math.PI / 2;
		const slices: string[] = [];
		const legends: string[] = [];

		vals.forEach((v, idx) => {
			const frac = Math.max(0, v) / total;
			const angle = frac * Math.PI * 2;
			const endAngle = startAngle + angle;
			const large = angle > Math.PI ? 1 : 0;
			const x1 = cx + r * Math.cos(startAngle);
			const y1 = cy + r * Math.sin(startAngle);
			const x2 = cx + r * Math.cos(endAngle);
			const y2 = cy + r * Math.sin(endAngle);
			const col = colors[idx % colors.length];

			if (innerR > 0) {
				const ix1 = cx + innerR * Math.cos(endAngle);
				const iy1 = cy + innerR * Math.sin(endAngle);
				const ix2 = cx + innerR * Math.cos(startAngle);
				const iy2 = cy + innerR * Math.sin(startAngle);
				slices.push(
					`<path d="M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} L ${ix1.toFixed(1)} ${iy1.toFixed(1)} A ${innerR} ${innerR} 0 ${large} 0 ${ix2.toFixed(1)} ${iy2.toFixed(1)} Z" fill="${col}" />`,
				);
			} else {
				slices.push(
					`<path d="M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z" fill="${col}" />`,
				);
			}

			const ly = 56 + idx * 32;
			const pct = `${Math.round(frac * 100)}%`;
			legends.push(
				`<rect x="315" y="${ly}" width="12" height="12" rx="3" fill="${col}" />` +
					`<text x="335" y="${ly + 10}" fill="${textColor}" font-size="12" font-weight="600">${escapeHtml(labels[idx] ?? `Item ${idx + 1}`)}</text>` +
					`<text x="520" y="${ly + 10}" fill="${mutedColor}" font-size="12" text-anchor="end">${v} (${pct})</text>`,
			);
			startAngle = endAngle;
		});

		return `<svg viewBox="0 0 ${W} ${H}" class="svg-chart">${slices.join("")}${legends.join("")}</svg>`;
	}

	if (slide.chartType === "bar") {
		// Horizontal bar chart
		const padL = 95;
		const padR = 48;
		const padT = 22;
		const padB = 34;
		const plotW = W - padL - padR;
		const plotH = H - padT - padB;
		const groupH = plotH / Math.max(1, labels.length);
		const barH = Math.max(8, (groupH * 0.72) / series.length);
		const bars: string[] = [];

		labels.forEach((lbl, li) => {
			const gy = padT + li * groupH;
			bars.push(
				`<text x="${padL - 8}" y="${gy + groupH / 2 + 4}" fill="${mutedColor}" font-size="11" text-anchor="end">${escapeHtml(lbl)}</text>`,
			);
			series.forEach((s, si) => {
				const val = s.values[li] ?? 0;
				const bw = Math.max(2, (val / maxVal) * plotW);
				const by = gy + groupH * 0.14 + si * barH;
				const col = colors[si % colors.length];
				bars.push(`<rect x="${padL}" y="${by.toFixed(1)}" width="${bw.toFixed(1)}" height="${(barH - 2).toFixed(1)}" rx="3" fill="${col}" />`);
				bars.push(
					`<text x="${(padL + bw + 5).toFixed(1)}" y="${(by + barH * 0.65).toFixed(1)}" fill="${textColor}" font-size="10" font-weight="600">${val}</text>`,
				);
			});
		});
		return `<svg viewBox="0 0 ${W} ${H}" class="svg-chart"><line x1="${padL}" y1="${padT}" x2="${padL}" y2="${H - padB}" stroke="${borderColor}" />${bars.join("")}</svg>`;
	}

	// Vertical col / line / area / radar (default Cartesian)
	const padL = 48;
	const padR = 22;
	const padT = 24;
	const padB = 56;
	const plotW = W - padL - padR;
	const plotH = H - padT - padB;

	const grid: string[] = [];
	for (let g = 0; g <= 4; g++) {
		const y = padT + (plotH * g) / 4;
		const val = Math.round(maxVal * (1 - g / 4));
		grid.push(
			`<line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="${borderColor}" stroke-dasharray="3,3" />` +
				`<text x="${padL - 6}" y="${(y + 4).toFixed(1)}" fill="${mutedColor}" font-size="10" text-anchor="end">${val}</text>`,
		);
	}

	const shapes: string[] = [];
	const groupW = plotW / Math.max(1, labels.length);

	if (slide.chartType === "line" || slide.chartType === "area") {
		series.forEach((s, si) => {
			const col = colors[si % colors.length];
			const pts = s.values.map((v, vi) => {
				const x = padL + vi * groupW + groupW / 2;
				const y = padT + plotH - (v / maxVal) * plotH;
				return { x, y, v };
			});
			const poly = pts.map((pt) => `${pt.x.toFixed(1)},${pt.y.toFixed(1)}`).join(" ");
			if (slide.chartType === "area" && pts.length > 1) {
				const baseY = padT + plotH;
				const areaD = `M ${pts[0].x.toFixed(1)} ${baseY} L ${pts.map((pt) => `${pt.x.toFixed(1)} ${pt.y.toFixed(1)}`).join(" L ")} L ${pts[pts.length - 1].x.toFixed(1)} ${baseY} Z`;
				shapes.push(`<path d="${areaD}" fill="${col}" fill-opacity="0.2" />`);
			}
			shapes.push(`<polyline points="${poly}" fill="none" stroke="${col}" stroke-width="2.6" />`);
			pts.forEach((pt) => {
				shapes.push(`<circle cx="${pt.x.toFixed(1)}" cy="${pt.y.toFixed(1)}" r="4" fill="${col}" />`);
				shapes.push(
					`<text x="${pt.x.toFixed(1)}" y="${(pt.y - 8).toFixed(1)}" fill="${textColor}" font-size="10" font-weight="600" text-anchor="middle">${pt.v}</text>`,
				);
			});
		});
	} else {
		// Vertical column bars (also fallback for radar)
		const barW = Math.max(10, (groupW * 0.68) / series.length);
		labels.forEach((_lbl, li) => {
			const gx = padL + li * groupW + groupW * 0.16;
			series.forEach((s, si) => {
				const v = s.values[li] ?? 0;
				const bh = Math.max(2, (v / maxVal) * plotH);
				const x = gx + si * barW;
				const y = padT + plotH - bh;
				const col = colors[si % colors.length];
				shapes.push(`<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${(barW - 3).toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${col}" />`);
				shapes.push(
					`<text x="${(x + (barW - 3) / 2).toFixed(1)}" y="${(y - 5).toFixed(1)}" fill="${textColor}" font-size="10" font-weight="600" text-anchor="middle">${v}</text>`,
				);
			});
		});
	}

	const xLabels = labels
		.map((lbl, li) => {
			const x = padL + li * groupW + groupW / 2;
			return `<text x="${x.toFixed(1)}" y="${H - padB + 18}" fill="${mutedColor}" font-size="11" text-anchor="middle">${escapeHtml(lbl)}</text>`;
		})
		.join("");

	const legend = series
		.map((s, si) => {
			const col = colors[si % colors.length];
			const lx = padL + si * 120;
			return `<rect x="${lx}" y="${H - 18}" width="10" height="10" rx="2" fill="${col}" /><text x="${lx + 15}" y="${H - 9}" fill="${mutedColor}" font-size="11">${escapeHtml(s.name)}</text>`;
		})
		.join("");

	return `<svg viewBox="0 0 ${W} ${H}" class="svg-chart">${grid.join("")}${shapes.join("")}${xLabels}${legend}</svg>`;
}

function renderSlideBodyHtml(slide: SlideSpec, template: PptTemplate, deck: DeckSpec, idx: number, total: number): string {
	const p = template.palette;
	const progressPct = total > 1 ? (((idx + 1) / total) * 100).toFixed(1) : "100";
	const footerText = escapeHtml(slide.footerOverride ?? deck.metadata.footerText ?? template.chrome.footerText);
	const pageBadge = `${String(idx + 1).padStart(2, "0")} / ${String(total).padStart(2, "0")}`;

	const footerHtml = template.chrome.showFooter
		? `<div class="slide-footer">
				<span>${footerText}</span>
				${template.chrome.showSlideNumber ? `<span class="page-badge">${pageBadge}</span>` : ""}
			</div>`
		: "";
	const progressHtml = template.chrome.showProgressBar
		? `<div class="progress-rail"><div class="progress-fill" style="width:${progressPct}%"></div></div>`
		: "";

	if (slide.layout === "cover") {
		const meta = [slide.organization, slide.presenter, slide.date].filter(Boolean).join(" · ");
		const highlights = (slide.highlights ?? [])
			.slice(0, 3)
			.map((h) => `<span class="cover-pill">${escapeHtml(h)}</span>`)
			.join("");
		return `
			<div class="slide-inner cover-slide cover-${template.visual.coverStyle}">
				<div class="cover-deco"></div>
				<div class="cover-content">
					${slide.badge ? `<div class="cover-badge">${escapeHtml(slide.badge)}</div>` : ""}
					<h1 class="cover-title">${escapeHtml(slide.title)}</h1>
					<div class="accent-bar"></div>
					${slide.subtitle ? `<p class="cover-subtitle">${escapeHtml(slide.subtitle)}</p>` : ""}
					${highlights ? `<div class="cover-pills">${highlights}</div>` : ""}
					${meta ? `<div class="cover-meta">${escapeHtml(meta)}</div>` : ""}
				</div>
			</div>`;
	}

	if (slide.layout === "section") {
		const num = escapeHtml(slide.sectionNumber ?? "01");
		return `
			<div class="slide-inner section-slide section-${template.visual.sectionStyle}">
				<div class="section-watermark">${num}</div>
				<div class="section-content">
					<div class="accent-bar"></div>
					<div class="section-eyebrow">SECTION ${num}</div>
					<h1 class="section-title">${escapeHtml(slide.title)}</h1>
					${slide.subtitle ? `<p class="section-subtitle">${escapeHtml(slide.subtitle)}</p>` : ""}
					${slide.takeaway ? `<div class="section-takeaway">${escapeHtml(slide.takeaway)}</div>` : ""}
				</div>
			</div>`;
	}

	if (slide.layout === "closing") {
		const takeaways = (slide.takeaways ?? [])
			.slice(0, 3)
			.map((t) => `<div class="closing-card">${escapeHtml(t)}</div>`)
			.join("");
		const contact = (slide.contact ?? [])
			.map((c) => `<span><strong>${escapeHtml(c.label)}:</strong> ${escapeHtml(c.value)}</span>`)
			.join(" · ");
		return `
			<div class="slide-inner closing-slide">
				<div class="accent-bar" style="margin:0 auto 14px;"></div>
				<h1 class="closing-title">${escapeHtml(slide.title)}</h1>
				${slide.subtitle ? `<p class="closing-subtitle">${escapeHtml(slide.subtitle)}</p>` : ""}
				${takeaways ? `<div class="closing-takeaways">${takeaways}</div>` : ""}
				${slide.cta ? `<div class="closing-cta">${escapeHtml(slide.cta)}</div>` : ""}
				${contact ? `<div class="closing-contact">${contact}</div>` : ""}
			</div>`;
	}

	if (slide.layout === "quote") {
		return `
			<div class="slide-inner content-slide">
				${template.chrome.showTopBar ? `<div class="top-bar"></div>` : ""}
				<div class="quote-wrap">
					<div class="quote-card">
						<div class="quote-mark">“</div>
						<blockquote class="quote-text">${escapeHtml(slide.quote)}</blockquote>
						<div class="quote-meta">
							<div class="accent-bar" style="width:48px;height:3px;margin-bottom:8px;"></div>
							${slide.author ? `<div class="quote-author">${escapeHtml(slide.author)}${slide.role ? ` · ${escapeHtml(slide.role)}` : ""}</div>` : ""}
							${slide.context ? `<div class="quote-context">${escapeHtml(slide.context)}</div>` : ""}
						</div>
					</div>
				</div>
				${footerHtml}
				${progressHtml}
			</div>`;
	}

	const headerHtml = `
		<div class="slide-header header-${template.visual.headerStyle}">
			${slide.eyebrow ? `<div class="slide-eyebrow">${escapeHtml(slide.eyebrow)}</div>` : ""}
			${slide.title ? `<h2 class="slide-title">${escapeHtml(slide.title)}</h2>` : ""}
			${slide.subtitle ? `<p class="slide-subtitle">${escapeHtml(slide.subtitle)}</p>` : ""}
		</div>`;

	let bodyHtml = "";

	switch (slide.layout) {
		case "agenda": {
			const twoCol = slide.items.length >= 5;
			bodyHtml = `<div class="agenda-grid ${twoCol ? "cols-2" : "cols-1"}">
				${slide.items
					.map(
						(item, i) => `
					<div class="card agenda-item">
						<div class="num-badge">${escapeHtml(item.number ?? String(i + 1).padStart(2, "0"))}</div>
						<div class="agenda-text">
							<div class="card-title">${escapeHtml(item.title)}</div>
							${item.description ? `<div class="card-desc">${escapeHtml(item.description)}</div>` : ""}
						</div>
						${item.duration ? `<span class="tag-pill">${escapeHtml(item.duration)}</span>` : ""}
					</div>`,
					)
					.join("")}
			</div>`;
			break;
		}
		case "content": {
			const listHtml = slide.bullets
				.map(normBullet)
				.map(
					(b, i) => `
				<div class="card bullet-row">
					<div class="bullet-num">${i + 1}</div>
					<div class="bullet-body">
						<div class="bullet-title">${escapeHtml(b.title)}</div>
						${b.detail ? `<div class="bullet-detail">${escapeHtml(b.detail)}</div>` : ""}
					</div>
					${b.tag ? `<span class="tag-pill">${escapeHtml(b.tag)}</span>` : ""}
				</div>`,
				)
				.join("");
			bodyHtml = `
				<div class="content-layout ${slide.lead ? "with-lead" : ""}">
					${slide.lead ? `<div class="lead-card"><div class="lead-tag">CORE TAKEAWAY</div><p>${escapeHtml(slide.lead)}</p></div>` : ""}
					<div class="bullet-list">${listHtml}</div>
				</div>
				${slide.callout ? `<div class="callout-bar"><span class="callout-badge">${escapeHtml(slide.callout.label ?? "KEY INSIGHT")}</span><span>${escapeHtml(slide.callout.text)}</span></div>` : ""}`;
			break;
		}
		case "two_column": {
			const renderCol = (col: typeof slide.left, cls: string) => `
				<div class="card col-card ${cls}">
					${col.badge ? `<span class="tag-pill">${escapeHtml(col.badge)}</span>` : ""}
					<h3 class="col-heading">${escapeHtml(col.heading)}</h3>
					${col.summary ? `<p class="col-summary">${escapeHtml(col.summary)}</p>` : ""}
					<ul class="col-bullets">${col.bullets.map((b) => `<li>${escapeHtml(b)}</li>`).join("")}</ul>
				</div>`;
			bodyHtml = `
				<div class="two-col-grid">${renderCol(slide.left, "accent-primary")}${renderCol(slide.right, "accent-warm")}</div>
				${slide.bottomTakeaway ? `<div class="takeaway-strip">${escapeHtml(slide.bottomTakeaway)}</div>` : ""}`;
			break;
		}
		case "cards": {
			const cols = slide.columns ?? (slide.cards.length <= 2 ? 2 : slide.cards.length === 3 ? 3 : slide.cards.length === 4 ? 2 : 3);
			bodyHtml = `<div class="cards-grid cols-${cols}">
				${slide.cards
					.map(
						(c, i) => `
					<div class="card grid-card ${c.highlight ? "is-highlight" : ""}">
						<div class="card-top-row">
							<span class="card-icon">${escapeHtml(c.icon ?? c.badge ?? String(i + 1).padStart(2, "0"))}</span>
							${c.metric ? `<span class="card-metric">${escapeHtml(c.metric)}</span>` : ""}
						</div>
						<div class="card-title">${escapeHtml(c.title)}</div>
						<div class="card-desc">${escapeHtml(c.description)}</div>
					</div>`,
					)
					.join("")}
			</div>`;
			break;
		}
		case "metrics": {
			const cols = slide.metrics.length <= 4 ? slide.metrics.length : 3;
			bodyHtml = `
				<div class="metrics-grid cols-${cols}">
					${slide.metrics
						.map((m) => {
							const trendCls = m.trend === "up" ? "trend-up" : m.trend === "down" ? "trend-down" : "trend-flat";
							const arrow = m.trend === "up" ? "▲ " : m.trend === "down" ? "▼ " : "• ";
							return `
							<div class="card metric-card">
								<div class="kpi-value">${escapeHtml(m.value)}</div>
								<div class="kpi-label">${escapeHtml(m.label)}</div>
								${m.delta ? `<div class="kpi-delta ${trendCls}">${arrow}${escapeHtml(m.delta)}</div>` : ""}
								${m.detail ? `<div class="card-desc">${escapeHtml(m.detail)}</div>` : ""}
							</div>`;
						})
						.join("")}
				</div>
				${slide.insight ? `<div class="takeaway-strip">${escapeHtml(slide.insight)}</div>` : ""}`;
			break;
		}
		case "chart": {
			const hasIns = Boolean(slide.insights && slide.insights.length > 0);
			bodyHtml = `
				<div class="chart-layout ${hasIns ? "with-insights" : ""}">
					<div class="card chart-box">${renderSvgChart(slide, template)}</div>
					${
						hasIns
							? `<div class="insights-col">
							${slide.insights!
								.map(
									(ins) => `
								<div class="card insight-card">
									${ins.title ? `<div class="insight-title">${escapeHtml(ins.title)}</div>` : ""}
									<div class="card-desc">${escapeHtml(ins.text)}</div>
								</div>`,
								)
								.join("")}
						</div>`
							: ""
					}
				</div>`;
			break;
		}
		case "table": {
			bodyHtml = `
				<div class="table-wrap">
					<table class="ppt-table">
						<thead>
							<tr>${slide.headers
								.map((h, ci) => `<th class="${slide.highlightColumn === ci ? "hi-col" : ""}">${escapeHtml(h)}</th>`)
								.join("")}</tr>
						</thead>
						<tbody>
							${slide.rows
								.map(
									(row, ri) => `
								<tr class="${slide.highlightRow === ri ? "hi-row" : ""}">
									${slide.headers
										.map((_, ci) => `<td class="${slide.highlightColumn === ci ? "hi-col-cell" : ""}">${escapeHtml(row[ci] ?? "")}</td>`)
										.join("")}
								</tr>`,
								)
								.join("")}
						</tbody>
					</table>
					${slide.footnote ? `<div class="table-footnote">${escapeHtml(slide.footnote)}</div>` : ""}
				</div>`;
			break;
		}
		case "timeline": {
			bodyHtml = `<div class="timeline-row">
				${slide.steps
					.map(
						(st, i) => `
					<div class="timeline-step status-${st.status ?? "upcoming"}">
						<div class="timeline-period">${escapeHtml(st.period)}</div>
						<div class="timeline-node">${st.status === "done" ? "✓" : i + 1}</div>
						<div class="card timeline-card">
							<div class="card-title">${escapeHtml(st.title)}</div>
							<div class="card-desc">${escapeHtml(st.description)}</div>
						</div>
					</div>`,
					)
					.join("")}
			</div>`;
			break;
		}
		case "process": {
			bodyHtml = `<div class="process-row">
				${slide.steps
					.map(
						(st, i) => `
					<div class="card process-card">
						<span class="process-badge">${escapeHtml(st.step ?? `STEP ${String(i + 1).padStart(2, "0")}`)}</span>
						<div class="card-title">${escapeHtml(st.title)}</div>
						<div class="card-desc">${escapeHtml(st.description)}</div>
						${st.deliverable ? `<div class="deliverable-pill">交付: ${escapeHtml(st.deliverable)}</div>` : ""}
					</div>
					${i < slide.steps.length - 1 ? `<div class="process-arrow">➜</div>` : ""}`,
					)
					.join("")}
			</div>`;
			break;
		}
		case "comparison": {
			bodyHtml = `<div class="comparison-row">
				${slide.options
					.map(
						(opt) => `
					<div class="card compare-card ${opt.recommended ? "is-highlight" : ""}">
						${opt.badge || opt.recommended ? `<span class="compare-badge">${escapeHtml(opt.badge ?? "★ 推荐方案")}</span>` : ""}
						<div class="card-title">${escapeHtml(opt.name)}</div>
						${opt.subtitle ? `<div class="card-desc" style="margin-bottom:8px;">${escapeHtml(opt.subtitle)}</div>` : ""}
						${
							opt.items?.length
								? `<div class="kv-list">${opt.items.map((kv) => `<div class="kv-row"><span>${escapeHtml(kv.label)}</span><strong>${escapeHtml(kv.value)}</strong></div>`).join("")}</div>`
								: `<ul class="pro-con-list">
									${(opt.pros ?? []).map((x) => `<li class="pro">✓ ${escapeHtml(x)}</li>`).join("")}
									${(opt.cons ?? []).map((x) => `<li class="con">✕ ${escapeHtml(x)}</li>`).join("")}
								</ul>`
						}
					</div>`,
					)
					.join("")}
			</div>`;
			break;
		}
		case "image_text": {
			const imgHtml = `
				<div class="card img-frame">
					<div class="img-placeholder">
						<div class="img-icon">IMG</div>
						<div>${escapeHtml(slide.imageCaption ?? slide.imagePath ?? "配图区域")}</div>
					</div>
				</div>`;
			const txtHtml = `
				<div class="card txt-frame">
					${slide.heading ? `<h3 class="col-heading">${escapeHtml(slide.heading)}</h3>` : ""}
					${slide.body ? `<p class="card-desc" style="margin-bottom:10px;">${escapeHtml(slide.body)}</p>` : ""}
					${slide.bullets?.length ? `<ul class="col-bullets">${slide.bullets.map((b) => `<li>${escapeHtml(b)}</li>`).join("")}</ul>` : ""}
				</div>`;
			bodyHtml = `<div class="image-text-grid">${(slide.imagePosition ?? "left") === "left" ? imgHtml + txtHtml : txtHtml + imgHtml}</div>`;
			break;
		}
	}

	return `
		<div class="slide-inner content-slide">
			${template.chrome.showTopBar ? `<div class="top-bar"></div>` : ""}
			${headerHtml}
			<div class="slide-body">${bodyHtml}</div>
			${footerHtml}
			${progressHtml}
		</div>`;
}

export function buildHtmlPreview(deck: DeckSpec, template: PptTemplate, audit?: DesignAuditReport): string {
	const p = template.palette;
	const aspect = `${template.canvas.width} / ${template.canvas.height}`;
	const radiusPx = Math.round(template.visual.cardRadius * 72);
	const shadowCss =
		template.visual.useShadow && p.mode === "light" ? "0 8px 24px rgba(15, 23, 42, 0.08)" : "none";
	const closingBg = p.mode === "dark" ? p.background : p.primary;
	const closingFg = pickReadableText(closingBg, "0F172A", "FFFFFF");
	const sectionBg = template.visual.sectionStyle === "minimal-line" ? p.background : p.primary;
	const sectionFg = pickReadableText(sectionBg, "0F172A", "FFFFFF");

	const slidesHtml = deck.slides
		.map(
			(s, idx) => `
		<section class="slide-frame" data-index="${idx}" data-layout="${s.layout}" data-notes="${escapeHtml(s.notes ?? "")}">
			${renderSlideBodyHtml(s, template, deck, idx, deck.slides.length)}
		</section>`,
		)
		.join("\n");

	const swatches = [
		["Background", p.background],
		["Surface", p.surface],
		["Primary", p.primary],
		["Secondary", p.secondary],
		["Accent", p.accent],
		["Text Primary", p.textPrimary],
		["Text Secondary", p.textSecondary],
		["Border", p.border],
	]
		.map(
			([name, hex]) => `
		<div class="swatch-item">
			<div class="swatch-box" style="background:${cssHex(hex)}"></div>
			<div class="swatch-meta"><strong>${name}</strong><span>#${hex}</span></div>
		</div>`,
		)
		.join("");

	const auditHtml = audit
		? `
		<div class="spec-card">
			<h3>设计体检报告 · ${audit.score} 分 (${audit.grade})</h3>
			<p>${escapeHtml(audit.summary)}</p>
			<ul class="audit-list">
				${audit.findings
					.map(
						(f) => `<li class="sev-${f.severity}">
						<strong>[${f.severity.toUpperCase()}]</strong> ${escapeHtml(f.message)}
						${f.suggestion ? `<div class="audit-tip">建议：${escapeHtml(f.suggestion)}</div>` : ""}
					</li>`,
					)
					.join("")}
			</ul>
		</div>`
		: "";

	return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>${escapeHtml(deck.metadata.title)} — PPT Studio 预览</title>
<style>
:root {
	--bg: ${cssHex(p.background)};
	--surface: ${cssHex(p.surface)};
	--surface-alt: ${cssHex(p.surfaceAlt)};
	--primary: ${cssHex(p.primary)};
	--secondary: ${cssHex(p.secondary)};
	--accent: ${cssHex(p.accent)};
	--text-primary: ${cssHex(p.textPrimary)};
	--text-secondary: ${cssHex(p.textSecondary)};
	--text-muted: ${cssHex(p.textMuted)};
	--text-on-primary: ${cssHex(p.textOnPrimary)};
	--border: ${cssHex(p.border)};
	--success: ${cssHex(p.semantic.success)};
	--danger: ${cssHex(p.semantic.danger)};
	--radius: ${radiusPx}px;
	--shadow: ${shadowCss};
	--font-head: "${escapeHtml(template.typography.headingFont)}", "PingFang SC", "Microsoft YaHei", system-ui, sans-serif;
	--font-body: "${escapeHtml(template.typography.bodyFont)}", "PingFang SC", "Microsoft YaHei", system-ui, sans-serif;
	--font-mono: "${escapeHtml(template.typography.monoFont)}", ui-monospace, monospace;
}
* { box-sizing: border-box; margin: 0; padding: 0; }
body {
	background: #0f172a;
	color: #e2e8f0;
	font-family: var(--font-body);
	min-height: 100vh;
	display: flex;
	flex-direction: column;
}
.toolbar {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: 12px;
	padding: 10px 20px;
	background: #111827;
	border-bottom: 1px solid #1f2937;
	position: sticky;
	top: 0;
	z-index: 20;
	flex-wrap: wrap;
}
.toolbar-title { font-weight: 700; font-size: 14px; display: flex; align-items: center; gap: 10px; }
.tpl-pill { background: var(--primary); color: var(--text-on-primary); font-size: 11px; padding: 3px 10px; border-radius: 999px; font-weight: 600; }
.toolbar-controls { display: flex; align-items: center; gap: 8px; }
.btn {
	background: #1e293b; color: #e2e8f0; border: 1px solid #334155;
	border-radius: 7px; padding: 6px 12px; font-size: 12px; cursor: pointer;
}
.btn:hover { background: #334155; }
.btn.active { background: var(--primary); color: var(--text-on-primary); border-color: var(--primary); }
.counter { font-family: var(--font-mono); font-size: 12px; color: #94a3b8; min-width: 72px; text-align: center; }

main.stage {
	flex: 1;
	padding: 24px;
	display: flex;
	flex-direction: column;
	align-items: center;
	justify-content: center;
	gap: 16px;
}
main.stage.grid-mode {
	display: grid;
	grid-template-columns: repeat(auto-fill, minmax(460px, 1fr));
	align-items: start;
	justify-items: center;
	gap: 22px;
}
.slide-frame {
	width: min(1080px, 94vw);
	aspect-ratio: ${aspect};
	background: var(--bg);
	color: var(--text-primary);
	border-radius: 10px;
	overflow: hidden;
	box-shadow: 0 24px 60px rgba(0, 0, 0, 0.45);
	position: relative;
	display: none;
}
.slide-frame.active { display: block; }
main.stage.grid-mode .slide-frame {
	display: block;
	width: 100%;
	cursor: pointer;
	transition: transform 0.15s ease;
}
main.stage.grid-mode .slide-frame:hover { transform: translateY(-3px); outline: 2px solid var(--accent); }

.slide-inner { width: 100%; height: 100%; position: relative; display: flex; flex-direction: column; }
.top-bar { height: 6px; background: linear-gradient(90deg, var(--primary) 82%, var(--accent) 82%); flex-shrink: 0; }

/* Cover */
.cover-slide { justify-content: center; padding: 48px 56px; overflow: hidden; }
.cover-dark-gradient-hero { background: ${cssHex(p.mode === "dark" ? p.background : mixHex(p.primary, "070C18", 0.55))}; color: #f8fafc; }
.cover-split-accent .cover-deco {
	position: absolute; right: 0; top: 0; width: 34%; height: 100%; background: var(--primary);
}
.cover-split-accent .cover-content { max-width: 62%; }
.cover-centered-hero { text-align: center; align-items: center; }
.cover-centered-hero .accent-bar { margin-left: auto; margin-right: auto; }
.cover-editorial-band { border-bottom: 84px solid var(--secondary); }
.cover-minimal-frame { border: 1px solid var(--border); margin: 22px; width: calc(100% - 44px); height: calc(100% - 44px); }
.cover-badge {
	display: inline-block; padding: 5px 14px; border-radius: 999px; font-size: 12px; font-weight: 700;
	background: ${cssRgba(p.primary, 0.14)}; color: var(--primary); border: 1px solid ${cssRgba(p.primary, 0.35)}; margin-bottom: 18px;
}
.cover-title { font-family: var(--font-head); font-size: clamp(28px, 3.6vw, 44px); line-height: 1.18; font-weight: 800; margin-bottom: 16px; }
.accent-bar { width: 84px; height: 5px; background: var(--accent); border-radius: 99px; margin-bottom: 18px; }
.cover-subtitle { font-size: clamp(14px, 1.5vw, 19px); color: var(--text-secondary); line-height: 1.45; margin-bottom: 22px; }
.cover-dark-gradient-hero .cover-subtitle { color: #cbd5e1; }
.cover-pills { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 24px; }
.cover-pill { padding: 6px 14px; border-radius: 8px; background: var(--surface); border: 1px solid var(--border); font-size: 12px; font-weight: 600; }
.cover-meta { font-size: 13px; color: var(--text-muted); margin-top: 8px; }

/* Section */
.section-slide {
	background: ${cssHex(sectionBg)}; color: ${cssHex(sectionFg)};
	justify-content: center; padding: 54px 64px; overflow: hidden;
}
.section-watermark { position: absolute; right: 44px; top: 50%; transform: translateY(-50%); font-size: 180px; font-weight: 900; opacity: 0.12; font-family: var(--font-head); }
.section-eyebrow { font-family: var(--font-mono); color: var(--accent); font-weight: 700; font-size: 13px; margin-bottom: 10px; }
.section-title { font-family: var(--font-head); font-size: 38px; font-weight: 800; max-width: 78%; margin-bottom: 14px; }
.section-subtitle { font-size: 17px; opacity: 0.85; max-width: 72%; }
.section-takeaway { margin-top: 32px; padding: 12px 18px; border-radius: 8px; background: rgba(255,255,255,0.1); font-size: 13px; max-width: 82%; }

/* Closing */
.closing-slide {
	background: ${cssHex(closingBg)}; color: ${cssHex(closingFg)};
	align-items: center; justify-content: center; text-align: center; padding: 48px 64px; gap: 12px;
}
.closing-title { font-family: var(--font-head); font-size: 40px; font-weight: 800; }
.closing-subtitle { font-size: 17px; opacity: 0.86; max-width: 72%; }
.closing-takeaways { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 14px; width: 88%; margin-top: 12px; }
.closing-card { padding: 14px; border-radius: 10px; background: rgba(255,255,255,0.12); border: 1px solid rgba(255,255,255,0.2); font-size: 13px; }
.closing-cta { margin-top: 12px; padding: 10px 26px; border-radius: 999px; background: var(--accent); color: ${cssHex(pickReadableText(p.accent))}; font-weight: 700; font-size: 14px; }
.closing-contact { margin-top: auto; font-size: 12px; opacity: 0.82; }

/* Content header & body */
.slide-header { padding: 20px 44px 12px; flex-shrink: 0; }
.header-left-bar .slide-title { border-left: 5px solid var(--primary); padding-left: 12px; }
.header-underline { border-bottom: 1px solid var(--border); margin: 0 44px 10px; padding: 18px 0 10px; }
.slide-eyebrow { font-size: 10px; font-weight: 700; letter-spacing: 0.08em; color: var(--accent); text-transform: uppercase; margin-bottom: 4px; }
.header-pill-eyebrow .slide-eyebrow { display: inline-block; background: ${cssRgba(p.primary, 0.14)}; color: var(--primary); padding: 3px 10px; border-radius: 999px; }
.slide-title { font-family: var(--font-head); font-size: 24px; font-weight: 800; color: var(--text-primary); line-height: 1.2; }
.slide-subtitle { font-size: 13px; color: var(--text-secondary); margin-top: 4px; }

.slide-body { flex: 1; padding: 8px 44px 14px; display: flex; flex-direction: column; gap: 12px; overflow: hidden; }
.card {
	background: var(--surface);
	border: 1px solid var(--border);
	border-radius: var(--radius);
	box-shadow: var(--shadow);
	padding: 14px 16px;
	position: relative;
}
.card.is-highlight { border: 2px solid var(--accent); background: ${cssRgba(p.accent, p.mode === "dark" ? 0.14 : 0.07)}; }
.card-title { font-family: var(--font-head); font-size: 15px; font-weight: 700; color: var(--text-primary); margin-bottom: 5px; }
.card-desc { font-size: 12.5px; color: var(--text-secondary); line-height: 1.48; }
.tag-pill { display: inline-block; padding: 2px 9px; border-radius: 999px; background: var(--surface-alt); border: 1px solid var(--border); font-size: 10.5px; font-weight: 600; color: var(--primary); }

/* Agenda & Content */
.agenda-grid { display: grid; gap: 12px; flex: 1; align-content: center; }
.agenda-grid.cols-2 { grid-template-columns: 1fr 1fr; }
.agenda-item { display: flex; align-items: center; gap: 14px; }
.num-badge { width: 38px; height: 38px; border-radius: 9px; background: var(--primary); color: var(--text-on-primary); display: flex; align-items: center; justify-content: center; font-family: var(--font-mono); font-weight: 700; flex-shrink: 0; }
.agenda-text { flex: 1; }

.content-layout { display: flex; gap: 18px; flex: 1; min-height: 0; }
.lead-card { width: 31%; background: var(--primary); color: var(--text-on-primary); border-radius: var(--radius); padding: 20px; display: flex; flex-direction: column; gap: 10px; font-weight: 700; font-size: 16px; line-height: 1.45; }
.lead-tag { font-family: var(--font-mono); font-size: 10px; color: var(--accent); letter-spacing: 0.08em; }
.bullet-list { flex: 1; display: flex; flex-direction: column; justify-content: center; gap: 10px; }
.bullet-row { display: flex; align-items: center; gap: 12px; padding: 10px 14px; }
.bullet-num { width: 26px; height: 26px; border-radius: 7px; background: var(--primary); color: var(--text-on-primary); font-family: var(--font-mono); font-size: 11px; font-weight: 700; display: flex; align-items: center; justify-content: center; flex-shrink: 0; }
.bullet-body { flex: 1; }
.bullet-title { font-weight: 700; font-size: 13.5px; color: var(--text-primary); }
.bullet-detail { font-size: 12px; color: var(--text-secondary); margin-top: 2px; }
.callout-bar { display: flex; align-items: center; gap: 12px; padding: 10px 14px; border-radius: 8px; background: ${cssRgba(p.accent, 0.14)}; border: 1px solid var(--accent); font-size: 12.5px; font-weight: 600; }
.callout-badge { background: var(--accent); color: ${cssHex(pickReadableText(p.accent))}; font-size: 10px; padding: 3px 9px; border-radius: 6px; font-weight: 700; }

/* Two Column */
.two-col-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 18px; flex: 1; }
.col-card { border-top: 4px solid var(--primary); display: flex; flex-direction: column; gap: 8px; }
.col-card.accent-warm { border-top-color: var(--accent); }
.col-heading { font-family: var(--font-head); font-size: 17px; font-weight: 700; }
.col-summary { font-size: 12.5px; color: var(--text-secondary); }
.col-bullets { list-style: none; display: flex; flex-direction: column; gap: 8px; margin-top: 4px; font-size: 12.5px; }
.col-bullets li::before { content: "● "; color: var(--accent); font-size: 10px; margin-right: 4px; }
.takeaway-strip { padding: 10px 16px; border-radius: 8px; background: var(--surface-alt); border-left: 4px solid var(--primary); font-size: 12.5px; font-weight: 700; }

/* Cards & Metrics */
.cards-grid { display: grid; gap: 14px; flex: 1; }
.cols-2 { grid-template-columns: repeat(2, 1fr); }
.cols-3 { grid-template-columns: repeat(3, 1fr); }
.cols-4 { grid-template-columns: repeat(4, 1fr); }
.grid-card { border-top: 4px solid var(--primary); display: flex; flex-direction: column; gap: 6px; }
.card-top-row { display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px; }
.card-icon { padding: 4px 10px; border-radius: 8px; background: ${cssRgba(p.primary, 0.14)}; color: var(--primary); font-weight: 700; font-size: 12px; }
.card-metric { font-family: var(--font-head); font-size: 20px; font-weight: 800; color: var(--accent); }

.metrics-grid { display: grid; gap: 16px; flex: 1; align-content: center; }
.metric-card { border-top: 4px solid var(--primary); display: flex; flex-direction: column; gap: 6px; padding: 18px; }
.kpi-value { font-family: var(--font-head); font-size: 34px; font-weight: 800; color: var(--primary); line-height: 1.1; }
.kpi-label { font-weight: 700; font-size: 13.5px; }
.kpi-delta { display: inline-block; align-self: flex-start; padding: 2px 9px; border-radius: 999px; font-family: var(--font-mono); font-size: 11px; font-weight: 700; }
.trend-up { background: ${cssRgba(p.semantic.success, 0.16)}; color: var(--success); }
.trend-down { background: ${cssRgba(p.semantic.danger, 0.16)}; color: var(--danger); }
.trend-flat { background: var(--surface-alt); color: var(--text-secondary); }

/* Chart */
.chart-layout { display: grid; grid-template-columns: 1fr; gap: 16px; flex: 1; min-height: 0; }
.chart-layout.with-insights { grid-template-columns: 1.8fr 1fr; }
.chart-box { display: flex; align-items: center; justify-content: center; }
.svg-chart { width: 100%; height: 100%; max-height: 330px; }
.insights-col { display: flex; flex-direction: column; gap: 10px; }
.insight-card { border-left: 4px solid var(--accent); flex: 1; display: flex; flex-direction: column; justify-content: center; }
.insight-title { font-weight: 700; font-size: 13px; color: var(--primary); margin-bottom: 4px; }

/* Table */
.table-wrap { flex: 1; display: flex; flex-direction: column; gap: 8px; }
.ppt-table { width: 100%; border-collapse: collapse; font-size: 12px; }
.ppt-table th { background: var(--primary); color: var(--text-on-primary); padding: 9px 10px; text-align: center; border: 1px solid var(--border); }
.ppt-table th:first-child, .ppt-table td:first-child { text-align: left; font-weight: 600; }
.ppt-table th.hi-col { background: var(--accent); color: ${cssHex(pickReadableText(p.accent))}; }
.ppt-table td { padding: 8px 10px; border: 1px solid var(--border); background: var(--surface); text-align: center; }
.ppt-table tbody tr:nth-child(even) td { background: var(--surface-alt); }
.ppt-table td.hi-col-cell { background: ${cssRgba(p.accent, 0.14)} !important; font-weight: 700; }
.ppt-table tr.hi-row td { background: ${cssRgba(p.primary, 0.14)} !important; font-weight: 700; }
.table-footnote { font-size: 11px; color: var(--text-muted); font-style: italic; margin-top: auto; }

/* Timeline & Process & Comparison & Image-Text & Quote */
.timeline-row { display: grid; grid-auto-flow: column; grid-auto-columns: 1fr; gap: 14px; flex: 1; align-items: stretch; position: relative; }
.timeline-step { display: flex; flex-direction: column; align-items: center; gap: 10px; }
.timeline-period { padding: 4px 12px; border-radius: 999px; background: var(--surface-alt); border: 1px solid var(--primary); font-family: var(--font-mono); font-size: 11px; font-weight: 700; color: var(--primary); }
.timeline-step.status-active .timeline-period { background: var(--accent); color: ${cssHex(pickReadableText(p.accent))}; border-color: var(--accent); }
.timeline-node { width: 30px; height: 30px; border-radius: 50%; background: var(--primary); color: var(--text-on-primary); display: flex; align-items: center; justify-content: center; font-weight: 700; font-size: 12px; }
.timeline-step.status-done .timeline-node { background: var(--success); }
.timeline-step.status-active .timeline-node { background: var(--accent); transform: scale(1.12); }
.timeline-card { width: 100%; flex: 1; border-top: 4px solid var(--primary); }

.process-row { display: flex; align-items: center; gap: 8px; flex: 1; }
.process-card { flex: 1; height: 86%; border-top: 4px solid var(--primary); display: flex; flex-direction: column; gap: 8px; }
.process-badge { align-self: flex-start; padding: 3px 10px; border-radius: 999px; background: var(--primary); color: var(--text-on-primary); font-family: var(--font-mono); font-size: 10px; font-weight: 700; }
.deliverable-pill { margin-top: auto; padding: 5px 8px; border-radius: 6px; background: var(--surface-alt); font-size: 11px; font-weight: 700; color: var(--primary); }
.process-arrow { color: var(--accent); font-size: 20px; font-weight: 900; }

.comparison-row { display: grid; grid-auto-flow: column; grid-auto-columns: 1fr; gap: 16px; flex: 1; }
.compare-card { border-top: 4px solid var(--primary); display: flex; flex-direction: column; gap: 6px; }
.compare-badge { align-self: flex-start; padding: 3px 10px; border-radius: 999px; background: var(--accent); color: ${cssHex(pickReadableText(p.accent))}; font-size: 10px; font-weight: 700; }
.pro-con-list { list-style: none; display: flex; flex-direction: column; gap: 6px; font-size: 12px; margin-top: 6px; }
.pro-con-list .pro { color: var(--text-primary); }
.pro-con-list .con { color: var(--text-secondary); }
.kv-list { display: flex; flex-direction: column; gap: 8px; margin-top: 6px; font-size: 12px; }
.kv-row { display: flex; justify-content: space-between; border-bottom: 1px dashed var(--border); padding-bottom: 5px; }

.image-text-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 18px; flex: 1; }
.img-frame { display: flex; align-items: center; justify-content: center; background: var(--surface-alt); }
.img-placeholder { text-align: center; color: var(--text-secondary); font-size: 12px; display: flex; flex-direction: column; align-items: center; gap: 10px; }
.img-icon { width: 56px; height: 56px; border-radius: 50%; background: ${cssRgba(p.primary, 0.16)}; color: var(--primary); display: flex; align-items: center; justify-content: center; font-family: var(--font-mono); font-weight: 700; }
.txt-frame { border-left: 4px solid var(--accent); display: flex; flex-direction: column; justify-content: center; }

.quote-wrap { flex: 1; display: flex; align-items: center; justify-content: center; padding: 28px 64px; }
.quote-card { width: 100%; background: var(--surface); border: 1px solid var(--border); border-left: 6px solid var(--accent); border-radius: var(--radius); padding: 36px 48px; }
.quote-mark { font-family: Georgia, serif; font-size: 64px; color: var(--accent); line-height: 0.7; opacity: 0.45; margin-bottom: 12px; }
.quote-text { font-family: var(--font-head); font-size: 24px; font-weight: 700; line-height: 1.45; margin-bottom: 24px; }
.quote-author { font-weight: 700; font-size: 14px; color: var(--primary); }
.quote-context { font-size: 12px; color: var(--text-muted); margin-top: 2px; }

/* Footer & Progress */
.slide-footer {
	display: flex; justify-content: space-between; align-items: center;
	padding: 6px 44px 10px; font-size: 10px; color: var(--text-muted);
	border-top: 1px solid var(--border); flex-shrink: 0;
}
.page-badge { font-family: var(--font-mono); font-weight: 700; background: var(--surface-alt); padding: 2px 8px; border-radius: 99px; color: var(--text-secondary); }
.progress-rail { height: 4px; background: ${cssRgba(p.border, 0.5)}; flex-shrink: 0; }
.progress-fill { height: 100%; background: var(--accent); }

/* Notes & Spec Drawer */
.notes-bar {
	width: min(1080px, 94vw);
	background: #111827; border: 1px solid #1f2937; border-radius: 8px; padding: 12px 16px;
	font-size: 13px; color: #cbd5e1; line-height: 1.5;
}
.notes-bar strong { color: #38bdf8; margin-right: 8px; }
.spec-panel {
	display: none; width: min(1080px, 94vw); margin: 0 auto 30px;
	grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 16px;
}
.spec-panel.open { display: grid; }
.spec-card { background: #111827; border: 1px solid #1f2937; border-radius: 10px; padding: 16px; }
.spec-card h3 { font-size: 15px; margin-bottom: 10px; color: #f8fafc; }
.swatch-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 8px; }
.swatch-item { display: flex; align-items: center; gap: 8px; font-size: 12px; }
.swatch-box { width: 26px; height: 26px; border-radius: 6px; border: 1px solid #334155; }
.swatch-meta { display: flex; flex-direction: column; }
.swatch-meta span { font-family: var(--font-mono); color: #94a3b8; font-size: 11px; }
.audit-list { list-style: none; display: flex; flex-direction: column; gap: 8px; margin-top: 10px; font-size: 12px; }
.sev-pass strong { color: #4ade80; }
.sev-info strong { color: #60a5fa; }
.sev-warning strong { color: #fbbf24; }
.sev-error strong { color: #f87171; }
.audit-tip { color: #94a3b8; margin-top: 2px; }
</style>
</head>
<body>
<header class="toolbar">
	<div class="toolbar-title">
		<span>${escapeHtml(deck.metadata.title)}</span>
		<span class="tpl-pill">模板: ${escapeHtml(template.name)} (${escapeHtml(template.id)})</span>
	</div>
	<div class="toolbar-controls">
		<button class="btn" id="prevBtn">← 上一页</button>
		<span class="counter" id="counter">1 / ${deck.slides.length}</span>
		<button class="btn" id="nextBtn">下一页 →</button>
		<button class="btn" id="gridBtn">网格总览 (G)</button>
		<button class="btn" id="specBtn">模板规范 & 体检</button>
	</div>
</header>

<main class="stage" id="stage">
	${slidesHtml}
	<div class="notes-bar" id="notesBar"><strong>演讲备注</strong><span id="notesText">（本页无备注）</span></div>
</main>

<section class="spec-panel" id="specPanel">
	<div class="spec-card">
		<h3>模板配色系统 · ${escapeHtml(template.palette.mode.toUpperCase())}</h3>
		<div class="swatch-grid">${swatches}</div>
	</div>
	<div class="spec-card">
		<h3>排版与装饰风格</h3>
		<p style="font-size:12.5px;line-height:1.8;color:#cbd5e1;">
			标题字体：<strong>${escapeHtml(template.typography.headingFont)}</strong><br/>
			正文字体：<strong>${escapeHtml(template.typography.bodyFont)}</strong><br/>
			画布比例：<strong>${template.canvas.ratio} (${template.canvas.width}" × ${template.canvas.height}")</strong><br/>
			装饰语言：<strong>${template.visual.motif}</strong> · 封面 <strong>${template.visual.coverStyle}</strong><br/>
			卡片风格：<strong>${template.visual.cardStyle}</strong> · 标题栏 <strong>${template.visual.headerStyle}</strong><br/>
			设计定位：${escapeHtml(template.designGuidance.tone)}
		</p>
	</div>
	${auditHtml}
</section>

<script>
const slides = Array.from(document.querySelectorAll('.slide-frame'));
const stage = document.getElementById('stage');
const counter = document.getElementById('counter');
const notesText = document.getElementById('notesText');
const notesBar = document.getElementById('notesBar');
const gridBtn = document.getElementById('gridBtn');
const specBtn = document.getElementById('specBtn');
const specPanel = document.getElementById('specPanel');
let current = 0;

function render() {
	slides.forEach((el, idx) => el.classList.toggle('active', idx === current));
	counter.textContent = (current + 1) + ' / ' + slides.length;
	const notes = slides[current]?.dataset.notes || '';
	notesText.textContent = notes || '（本页无演讲备注 · 布局: ' + (slides[current]?.dataset.layout || '') + '）';
}
function go(delta) {
	current = Math.max(0, Math.min(slides.length - 1, current + delta));
	render();
}
document.getElementById('prevBtn').onclick = () => go(-1);
document.getElementById('nextBtn').onclick = () => go(1);
gridBtn.onclick = () => {
	const isGrid = stage.classList.toggle('grid-mode');
	gridBtn.classList.toggle('active', isGrid);
	notesBar.style.display = isGrid ? 'none' : 'block';
};
specBtn.onclick = () => {
	const open = specPanel.classList.toggle('open');
	specBtn.classList.toggle('active', open);
	if (open) specPanel.scrollIntoView({ behavior: 'smooth' });
};
slides.forEach((el, idx) => {
	el.onclick = () => {
		if (stage.classList.contains('grid-mode')) {
			current = idx;
			stage.classList.remove('grid-mode');
			gridBtn.classList.remove('active');
			notesBar.style.display = 'block';
			render();
		}
	};
});
window.addEventListener('keydown', (e) => {
	if (e.key === 'ArrowRight' || e.key === ' ') { e.preventDefault(); go(1); }
	else if (e.key === 'ArrowLeft') { e.preventDefault(); go(-1); }
	else if (e.key.toLowerCase() === 'g') { gridBtn.click(); }
});
render();
</script>
</body>
</html>`;
}

export async function writeHtmlPreview(
	deck: DeckSpec,
	template: PptTemplate,
	outputPath: string,
	audit?: DesignAuditReport,
): Promise<string> {
	const html = buildHtmlPreview(deck, template, audit);
	await mkdir(dirname(outputPath), { recursive: true });
	await writeFile(outputPath, html, "utf8");
	return outputPath;
}

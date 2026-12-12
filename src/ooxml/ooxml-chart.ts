import type { ChartSlideSpec, PptTemplate } from "../types.ts";
import { normalizeHex } from "../utils/color.ts";
import { OOXML_NS, ptToHundPt, xmlEscape } from "./xml-utils.ts";

export interface ChartRenderTheme {
	textPrimary: string;
	textSecondary: string;
	border: string;
	surface: string;
	chartPalette: string[];
	bodyFont: string;
	monoFont: string;
}

function buildTxPr(fontFace: string, sizePt: number, colorHex: string, bold = false): string {
	const b = bold ? ' b="1"' : "";
	return `<c:txPr>
		<a:bodyPr/>
		<a:lstStyle/>
		<a:p>
			<a:pPr><a:defRPr sz="${ptToHundPt(sizePt)}"${b}><a:solidFill><a:srgbClr val="${normalizeHex(colorHex)}"/></a:solidFill><a:latin typeface="${xmlEscape(fontFace)}"/><a:ea typeface="${xmlEscape(fontFace)}"/></a:defRPr></a:pPr>
			<a:endParaRPr lang="zh-CN"/>
		</a:p>
	</c:txPr>`;
}

function buildCatLitXml(labels: string[]): string {
	const pts = labels
		.map((lbl, idx) => `<c:pt idx="${idx}"><c:v>${xmlEscape(lbl)}</c:v></c:pt>`)
		.join("");
	return `<c:cat><c:strLit><c:ptCount val="${labels.length}"/>${pts}</c:strLit></c:cat>`;
}

function buildValLitXml(values: number[]): string {
	const pts = values
		.map((val, idx) => `<c:pt idx="${idx}"><c:v>${Number.isFinite(val) ? val : 0}</c:v></c:pt>`)
		.join("");
	return `<c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${pts}</c:numLit></c:val>`;
}

function buildDataLabelsXml(
	showValue: boolean,
	showPercent: boolean,
	theme: ChartRenderTheme,
	labelColorHex?: string,
): string {
	const clr = normalizeHex(labelColorHex ?? theme.textPrimary);
	return `<c:dLbls>
		${buildTxPr(theme.monoFont, 9.5, clr, true)}
		<c:showLegendKey val="0"/>
		<c:showVal val="${showValue ? 1 : 0}"/>
		<c:showCatName val="0"/>
		<c:showSerName val="0"/>
		<c:showPercent val="${showPercent ? 1 : 0}"/>
		<c:showBubbleSize val="0"/>
	</c:dLbls>`;
}

function buildAxesXml(theme: ChartRenderTheme, catAxId: number, valAxId: number, isHorizontalBar: boolean): string {
	const catPos = isHorizontalBar ? "l" : "b";
	const valPos = isHorizontalBar ? "b" : "l";
	return `<c:catAx>
		<c:axId val="${catAxId}"/>
		<c:scaling><c:orientation val="minMax"/></c:scaling>
		<c:delete val="0"/>
		<c:axPos val="${catPos}"/>
		<c:majorTickMark val="none"/>
		<c:minorTickMark val="none"/>
		<c:tickLblPos val="nextTo"/>
		<c:spPr><a:noFill/><a:ln w="9525"><a:solidFill><a:srgbClr val="${normalizeHex(theme.border)}"/></a:solidFill></a:ln></c:spPr>
		${buildTxPr(theme.bodyFont, 10, theme.textSecondary)}
		<c:crossAx val="${valAxId}"/>
		<c:crosses val="autoZero"/>
		<c:auto val="1"/>
		<c:lblAlgn val="ctr"/>
		<c:lblOffset val="100"/>
	</c:catAx>
	<c:valAx>
		<c:axId val="${valAxId}"/>
		<c:scaling><c:orientation val="minMax"/></c:scaling>
		<c:delete val="0"/>
		<c:axPos val="${valPos}"/>
		<c:majorGridlines>
			<c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="${normalizeHex(theme.border)}"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>
		</c:majorGridlines>
		<c:numFmt formatCode="General" sourceLinked="1"/>
		<c:majorTickMark val="none"/>
		<c:minorTickMark val="none"/>
		<c:tickLblPos val="nextTo"/>
		<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
		${buildTxPr(theme.monoFont, 9.5, theme.textSecondary)}
		<c:crossAx val="${catAxId}"/>
		<c:crosses val="autoZero"/>
		<c:crossBetween val="between"/>
	</c:valAx>`;
}

/**
 * Generate a standalone, standards-compliant OOXML DrawingML chart XML part (`ppt/charts/chartN.xml`).
 */
export function buildOoxmlChartXml(
	slide: ChartSlideSpec,
	template: PptTemplate,
	themeOverride?: Partial<ChartRenderTheme>,
): string {
	const p = template.palette;
	const theme: ChartRenderTheme = {
		textPrimary: themeOverride?.textPrimary ?? p.textPrimary,
		textSecondary: themeOverride?.textSecondary ?? p.textSecondary,
		border: themeOverride?.border ?? p.border,
		surface: themeOverride?.surface ?? p.surface,
		chartPalette: themeOverride?.chartPalette ?? p.chartPalette,
		bodyFont: themeOverride?.bodyFont ?? template.typography.bodyFont,
		monoFont: themeOverride?.monoFont ?? template.typography.monoFont,
	};

	const seriesList =
		slide.series.length > 0
			? slide.series
			: [{ name: "Series 1", labels: ["A", "B", "C"], values: [30, 50, 70] }];
	const colors = theme.chartPalette.length > 0 ? theme.chartPalette : [p.primary, p.accent, p.secondary];
	const showValue = slide.showValue ?? true;
	const isCircular = slide.chartType === "pie" || slide.chartType === "doughnut";
	const showLegend = slide.showLegend ?? (seriesList.length > 1 || isCircular);

	const catAxId = 100100;
	const valAxId = 100200;

	let plotBodyXml = "";

	if (isCircular) {
		const s0 = seriesList[0];
		const dPts = s0.labels
			.map((_, idx) => {
				const c = normalizeHex(colors[idx % colors.length]);
				return `<c:dPt><c:idx val="${idx}"/><c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="${normalizeHex(theme.surface)}"/></a:solidFill></a:ln></c:spPr></c:dPt>`;
			})
			.join("");
		const serXml = `<c:ser>
			<c:idx val="0"/><c:order val="0"/>
			<c:tx><c:v>${xmlEscape(s0.name)}</c:v></c:tx>
			${dPts}
			${buildDataLabelsXml(showValue, true, theme, "FFFFFF")}
			${buildCatLitXml(s0.labels)}
			${buildValLitXml(s0.values)}
		</c:ser>`;

		if (slide.chartType === "doughnut") {
			plotBodyXml = `<c:doughnutChart>
				<c:varyColors val="1"/>
				${serXml}
				<c:firstSliceAng val="0"/>
				<c:holeSize val="52"/>
			</c:doughnutChart>`;
		} else {
			plotBodyXml = `<c:pieChart>
				<c:varyColors val="1"/>
				${serXml}
				<c:firstSliceAng val="0"/>
			</c:pieChart>`;
		}
	} else if (slide.chartType === "line") {
		const sers = seriesList
			.map((s, idx) => {
				const c = normalizeHex(colors[idx % colors.length]);
				return `<c:ser>
					<c:idx val="${idx}"/><c:order val="${idx}"/>
					<c:tx><c:v>${xmlEscape(s.name)}</c:v></c:tx>
					<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></a:ln></c:spPr>
					<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="${normalizeHex(theme.surface)}"/></a:solidFill></a:ln></c:spPr></c:marker>
					${buildDataLabelsXml(showValue, false, theme)}
					${buildCatLitXml(s.labels)}
					${buildValLitXml(s.values)}
					<c:smooth val="1"/>
				</c:ser>`;
			})
			.join("");
		plotBodyXml = `<c:lineChart>
			<c:grouping val="standard"/>
			<c:varyColors val="0"/>
			${sers}
			<c:marker val="1"/>
			<c:smooth val="1"/>
			<c:axId val="${catAxId}"/>
			<c:axId val="${valAxId}"/>
		</c:lineChart>${buildAxesXml(theme, catAxId, valAxId, false)}`;
	} else if (slide.chartType === "area") {
		const sers = seriesList
			.map((s, idx) => {
				const c = normalizeHex(colors[idx % colors.length]);
				return `<c:ser>
					<c:idx val="${idx}"/><c:order val="${idx}"/>
					<c:tx><c:v>${xmlEscape(s.name)}</c:v></c:tx>
					<c:spPr><a:solidFill><a:srgbClr val="${c}"><a:alpha val="65000"/></a:srgbClr></a:solidFill><a:ln w="22225"><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></a:ln></c:spPr>
					${buildDataLabelsXml(showValue, false, theme)}
					${buildCatLitXml(s.labels)}
					${buildValLitXml(s.values)}
				</c:ser>`;
			})
			.join("");
		plotBodyXml = `<c:areaChart>
			<c:grouping val="standard"/>
			<c:varyColors val="0"/>
			${sers}
			<c:axId val="${catAxId}"/>
			<c:axId val="${valAxId}"/>
		</c:areaChart>${buildAxesXml(theme, catAxId, valAxId, false)}`;
	} else if (slide.chartType === "radar") {
		const sers = seriesList
			.map((s, idx) => {
				const c = normalizeHex(colors[idx % colors.length]);
				return `<c:ser>
					<c:idx val="${idx}"/><c:order val="${idx}"/>
					<c:tx><c:v>${xmlEscape(s.name)}</c:v></c:tx>
					<c:spPr><a:solidFill><a:srgbClr val="${c}"><a:alpha val="35000"/></a:srgbClr></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></a:ln></c:spPr>
					${buildCatLitXml(s.labels)}
					${buildValLitXml(s.values)}
				</c:ser>`;
			})
			.join("");
		plotBodyXml = `<c:radarChart>
			<c:radarStyle val="filled"/>
			<c:varyColors val="0"/>
			${sers}
			<c:axId val="${catAxId}"/>
			<c:axId val="${valAxId}"/>
		</c:radarChart>${buildAxesXml(theme, catAxId, valAxId, false)}`;
	} else {
		// col (vertical) or bar (horizontal)
		const barDir = slide.chartType === "bar" ? "bar" : "col";
		const sers = seriesList
			.map((s, idx) => {
				const c = normalizeHex(colors[idx % colors.length]);
				return `<c:ser>
					<c:idx val="${idx}"/><c:order val="${idx}"/>
					<c:tx><c:v>${xmlEscape(s.name)}</c:v></c:tx>
					<c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>
					<c:invertIfNegative val="0"/>
					${buildDataLabelsXml(showValue, false, theme)}
					${buildCatLitXml(s.labels)}
					${buildValLitXml(s.values)}
				</c:ser>`;
			})
			.join("");
		plotBodyXml = `<c:barChart>
			<c:barDir val="${barDir}"/>
			<c:grouping val="clustered"/>
			<c:varyColors val="0"/>
			${sers}
			<c:gapWidth val="75"/>
			<c:axId val="${catAxId}"/>
			<c:axId val="${valAxId}"/>
		</c:barChart>${buildAxesXml(theme, catAxId, valAxId, barDir === "bar")}`;
	}

	const legendXml = showLegend
		? `<c:legend>
			<c:legendPos val="${isCircular ? "r" : "b"}"/>
			<c:overlay val="0"/>
			${buildTxPr(theme.bodyFont, 10, theme.textPrimary)}
		</c:legend>`
		: "";

	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${OOXML_NS.c}" xmlns:a="${OOXML_NS.a}" xmlns:r="${OOXML_NS.r}">
	<c:date1904 val="0"/>
	<c:lang val="zh-CN"/>
	<c:roundedCorners val="0"/>
	<c:chart>
		<c:autoTitleDeleted val="1"/>
		<c:plotArea>
			<c:layout/>
			${plotBodyXml}
			<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
		</c:plotArea>
		${legendXml}
		<c:plotVisOnly val="1"/>
		<c:dispBlanksAs val="gap"/>
	</c:chart>
	<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
</c:chartSpace>`;
}

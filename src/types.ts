export type CanvasRatio = "16:9" | "16:10" | "4:3";

export type TemplateScope = "builtin" | "global" | "project";

export type TemplateCategory =
	| "business"
	| "tech"
	| "creative"
	| "academic"
	| "minimal"
	| "pitch"
	| "nature"
	| "custom";

export type VisualMotif =
	| "geometric-minimal"
	| "tech-glow"
	| "editorial-serif"
	| "corporate-stripe"
	| "organic-soft"
	| "academic-clean";

export type CoverStyle =
	| "split-accent"
	| "centered-hero"
	| "editorial-band"
	| "dark-gradient-hero"
	| "minimal-frame";

export type SectionStyle = "bold-primary" | "split-number" | "minimal-line" | "dark-contrast";

export type CardStyle = "elevated" | "bordered" | "accent-top" | "accent-left" | "soft-fill";

export type HeaderStyle = "underline" | "pill-eyebrow" | "left-bar" | "minimal";

export type BulletStyle = "accent-dot" | "accent-bar" | "numbered-badge" | "check-badge";

export type SlideLayoutType =
	| "cover"
	| "agenda"
	| "section"
	| "content"
	| "two_column"
	| "cards"
	| "metrics"
	| "chart"
	| "table"
	| "timeline"
	| "process"
	| "comparison"
	| "quote"
	| "image_text"
	| "closing";

export const ALL_SLIDE_LAYOUTS: readonly SlideLayoutType[] = [
	"cover",
	"agenda",
	"section",
	"content",
	"two_column",
	"cards",
	"metrics",
	"chart",
	"table",
	"timeline",
	"process",
	"comparison",
	"quote",
	"image_text",
	"closing",
] as const;

export interface CanvasConfig {
	ratio: CanvasRatio;
	width: number;
	height: number;
	marginX: number;
	marginTop: number;
	marginBottom: number;
}

export interface SemanticColors {
	success: string;
	warning: string;
	danger: string;
	info: string;
}

export interface TemplatePalette {
	mode: "light" | "dark";
	background: string;
	surface: string;
	surfaceAlt: string;
	primary: string;
	secondary: string;
	accent: string;
	textPrimary: string;
	textSecondary: string;
	textMuted: string;
	textOnPrimary: string;
	border: string;
	chartPalette: string[];
	semantic: SemanticColors;
}

export interface TypographySizes {
	coverTitle: number;
	coverSubtitle: number;
	sectionTitle: number;
	slideTitle: number;
	slideSubtitle: number;
	eyebrow: number;
	cardTitle: number;
	body: number;
	caption: number;
	kpiValue: number;
	kpiLabel: number;
	quote: number;
}

export interface TemplateTypography {
	headingFont: string;
	bodyFont: string;
	monoFont: string;
	sizes: TypographySizes;
	lineSpacing: number;
}

export interface TemplateVisual {
	motif: VisualMotif;
	coverStyle: CoverStyle;
	sectionStyle: SectionStyle;
	cardStyle: CardStyle;
	cardRadius: number;
	useShadow: boolean;
	headerStyle: HeaderStyle;
	bulletStyle: BulletStyle;
}

export interface TemplateChrome {
	showTopBar: boolean;
	showFooter: boolean;
	footerText: string;
	showSlideNumber: boolean;
	showProgressBar: boolean;
	showSectionEyebrow: boolean;
	brandMark?: string;
}

export interface TemplateDesignGuidance {
	tone: string;
	idealFor: string[];
	colorUsageRule: string;
	layoutRhythmTip: string;
	maxBulletsPerSlide: number;
}

export interface OfficePlaceholderInfo {
	type: string;
	idx?: string;
	name?: string;
	x?: number;
	y?: number;
	w?: number;
	h?: number;
}

export interface OfficeLayoutInfo {
	index: number;
	fileName: string;
	filePath: string;
	name: string;
	layoutType: string;
	masterPath?: string;
	placeholders: OfficePlaceholderInfo[];
}

export interface OfficeTemplateInfo {
	sourceKind: "generated-potx" | "imported-office";
	originalFileName?: string;
	potxFileName: string;
	masterCount: number;
	layoutCount: number;
	mediaCount: number;
	hasCustomBackgroundOrMedia: boolean;
	layouts: OfficeLayoutInfo[];
}

export interface PptTemplate {
	id: string;
	name: string;
	description: string;
	category: TemplateCategory;
	tags: string[];
	version: string;
	author: string;
	createdAt: string;
	updatedAt: string;
	canvas: CanvasConfig;
	palette: TemplatePalette;
	typography: TemplateTypography;
	visual: TemplateVisual;
	chrome: TemplateChrome;
	designGuidance: TemplateDesignGuidance;
	office?: OfficeTemplateInfo;
}

export interface StoredTemplateRecord {
	template: PptTemplate;
	scope: TemplateScope;
	filePath?: string;
	potxPath?: string;
}

export interface CreateTemplateInput {
	id?: string;
	name: string;
	description: string;
	category?: TemplateCategory;
	tags?: string[];
	author?: string;
	baseTemplateId?: string;
	scope?: "global" | "project";
	canvasRatio?: CanvasRatio;
	palette?: Partial<Omit<TemplatePalette, "semantic">> & {
		semantic?: Partial<SemanticColors>;
	};
	typography?: Partial<Omit<TemplateTypography, "sizes">> & {
		sizes?: Partial<TypographySizes>;
	};
	visual?: Partial<TemplateVisual>;
	chrome?: Partial<TemplateChrome>;
	designGuidance?: Partial<TemplateDesignGuidance>;
	autoFixContrast?: boolean;
}

export interface UpdateTemplateInput {
	name?: string;
	description?: string;
	category?: TemplateCategory;
	tags?: string[];
	canvasRatio?: CanvasRatio;
	palette?: Partial<Omit<TemplatePalette, "semantic">> & {
		semantic?: Partial<SemanticColors>;
	};
	typography?: Partial<Omit<TemplateTypography, "sizes">> & {
		sizes?: Partial<TypographySizes>;
	};
	visual?: Partial<TemplateVisual>;
	chrome?: Partial<TemplateChrome>;
	designGuidance?: Partial<TemplateDesignGuidance>;
	autoFixContrast?: boolean;
}

/* ============================================================================
 * Slide Specifications (15 Semantic Layouts)
 * ========================================================================== */

export type SlideBackgroundTone = "default" | "primary" | "dark" | "surface";

export interface BaseSlideSpec {
	layout: SlideLayoutType;
	officeLayout?: string;
	title?: string;
	subtitle?: string;
	eyebrow?: string;
	notes?: string;
	footerOverride?: string;
	backgroundOverride?: SlideBackgroundTone;
}

export interface CoverSlideSpec extends BaseSlideSpec {
	layout: "cover";
	title: string;
	subtitle?: string;
	badge?: string;
	presenter?: string;
	organization?: string;
	date?: string;
	highlights?: string[];
}

export interface AgendaItem {
	number?: string;
	title: string;
	description?: string;
	duration?: string;
}

export interface AgendaSlideSpec extends BaseSlideSpec {
	layout: "agenda";
	title: string;
	items: AgendaItem[];
}

export interface SectionSlideSpec extends BaseSlideSpec {
	layout: "section";
	sectionNumber?: string;
	title: string;
	subtitle?: string;
	takeaway?: string;
}

export type StructuredBullet =
	| string
	| {
			title: string;
			detail?: string;
			tag?: string;
	  };

export interface ContentSlideSpec extends BaseSlideSpec {
	layout: "content";
	title: string;
	lead?: string;
	bullets: StructuredBullet[];
	callout?: {
		label?: string;
		text: string;
	};
}

export interface ColumnBlock {
	heading: string;
	badge?: string;
	summary?: string;
	bullets: string[];
	accent?: "primary" | "secondary" | "accent" | "neutral";
}

export interface TwoColumnSlideSpec extends BaseSlideSpec {
	layout: "two_column";
	title: string;
	left: ColumnBlock;
	right: ColumnBlock;
	bottomTakeaway?: string;
}

export interface CardItem {
	icon?: string;
	badge?: string;
	title: string;
	metric?: string;
	description: string;
	highlight?: boolean;
}

export interface CardsSlideSpec extends BaseSlideSpec {
	layout: "cards";
	title: string;
	columns?: 2 | 3 | 4;
	cards: CardItem[];
}

export interface MetricItem {
	value: string;
	label: string;
	delta?: string;
	trend?: "up" | "down" | "neutral";
	detail?: string;
}

export interface MetricsSlideSpec extends BaseSlideSpec {
	layout: "metrics";
	title: string;
	metrics: MetricItem[];
	insight?: string;
}

export type ChartKind = "bar" | "col" | "line" | "pie" | "doughnut" | "area" | "radar";

export interface ChartSeriesSpec {
	name: string;
	labels: string[];
	values: number[];
}

export interface ChartInsight {
	title?: string;
	text: string;
}

export interface ChartSlideSpec extends BaseSlideSpec {
	layout: "chart";
	title: string;
	chartType: ChartKind;
	series: ChartSeriesSpec[];
	showLegend?: boolean;
	showValue?: boolean;
	valueSuffix?: string;
	insights?: ChartInsight[];
}

export interface TableSlideSpec extends BaseSlideSpec {
	layout: "table";
	title: string;
	headers: string[];
	rows: string[][];
	highlightColumn?: number;
	highlightRow?: number;
	footnote?: string;
}

export interface TimelineStep {
	period: string;
	title: string;
	description: string;
	status?: "done" | "active" | "upcoming";
}

export interface TimelineSlideSpec extends BaseSlideSpec {
	layout: "timeline";
	title: string;
	steps: TimelineStep[];
}

export interface ProcessStep {
	step?: string;
	title: string;
	description: string;
	deliverable?: string;
}

export interface ProcessSlideSpec extends BaseSlideSpec {
	layout: "process";
	title: string;
	steps: ProcessStep[];
}

export interface ComparisonOption {
	name: string;
	subtitle?: string;
	recommended?: boolean;
	badge?: string;
	pros?: string[];
	cons?: string[];
	items?: Array<{ label: string; value: string }>;
}

export interface ComparisonSlideSpec extends BaseSlideSpec {
	layout: "comparison";
	title: string;
	options: ComparisonOption[];
}

export interface QuoteSlideSpec extends BaseSlideSpec {
	layout: "quote";
	quote: string;
	author?: string;
	role?: string;
	context?: string;
}

export interface ImageTextSlideSpec extends BaseSlideSpec {
	layout: "image_text";
	title: string;
	imagePath?: string;
	imageCaption?: string;
	imagePosition?: "left" | "right";
	heading?: string;
	body?: string;
	bullets?: string[];
}

export interface ClosingSlideSpec extends BaseSlideSpec {
	layout: "closing";
	title: string;
	subtitle?: string;
	takeaways?: string[];
	contact?: Array<{ label: string; value: string }>;
	cta?: string;
}

export type SlideSpec =
	| CoverSlideSpec
	| AgendaSlideSpec
	| SectionSlideSpec
	| ContentSlideSpec
	| TwoColumnSlideSpec
	| CardsSlideSpec
	| MetricsSlideSpec
	| ChartSlideSpec
	| TableSlideSpec
	| TimelineSlideSpec
	| ProcessSlideSpec
	| ComparisonSlideSpec
	| QuoteSlideSpec
	| ImageTextSlideSpec
	| ClosingSlideSpec;

export interface DeckMetadata {
	title: string;
	subject?: string;
	author?: string;
	company?: string;
	footerText?: string;
	brandMark?: string;
}

export interface DeckSpec {
	metadata: DeckMetadata;
	slides: SlideSpec[];
}

/* ============================================================================
 * Design Audit & PPTX Inspection Types
 * ========================================================================== */

export type AuditSeverity = "pass" | "info" | "warning" | "error";

export interface AuditFinding {
	severity: AuditSeverity;
	category: "contrast" | "density" | "rhythm" | "typography" | "structure" | "data";
	slideIndex?: number;
	message: string;
	suggestion?: string;
}

export interface ContrastCheckResult {
	pair: string;
	foreground: string;
	background: string;
	ratio: number;
	passesAA: boolean;
	passesAAA: boolean;
}

export interface DesignAuditReport {
	score: number;
	grade: "A+" | "A" | "B+" | "B" | "C" | "D";
	totalSlides: number;
	layoutDistribution: Record<string, number>;
	contrastChecks: ContrastCheckResult[];
	findings: AuditFinding[];
	summary: string;
}

export interface ExtractedPptxSlide {
	slideNumber: number;
	title: string;
	subtitle?: string;
	paragraphs: string[];
	tables: Array<{ headers: string[]; rows: string[][] }>;
	notes: string;
	imageCount: number;
	charCount: number;
	wordCount: number;
	suggestedLayout: SlideLayoutType;
	issues: string[];
}

export interface ExtractedPptxTheme {
	name: string;
	colors: Record<string, string>;
	majorFont?: string;
	minorFont?: string;
}

export interface InspectedPptxReport {
	filePath: string;
	slideCount: number;
	canvas: {
		widthInches: number;
		heightInches: number;
		ratio: CanvasRatio;
	};
	theme?: ExtractedPptxTheme;
	slides: ExtractedPptxSlide[];
	overallIssues: string[];
	beautifyRecommendations: string[];
}

export const EMU_PER_INCH = 914400;

export const OOXML_NS = {
	a: "http://schemas.openxmlformats.org/drawingml/2006/main",
	r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	p: "http://schemas.openxmlformats.org/presentationml/2006/main",
	c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
	rel: "http://schemas.openxmlformats.org/package/2006/relationships",
	ct: "http://schemas.openxmlformats.org/package/2006/content-types",
} as const;

export const REL_TYPES = {
	officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
	coreProps: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
	extendedProps: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
	slideMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
	slideLayout: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
	slide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
	theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
	notesSlide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
	notesMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster",
	chart: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
	image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
	presProps: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps",
	viewProps: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps",
	tableStyles: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles",
} as const;

export const CONTENT_TYPES = {
	pptxMain: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
	potxMain: "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
	slideMaster: "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
	slideLayout: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
	slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
	notesSlide: "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
	notesMaster: "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
	theme: "application/vnd.openxmlformats-officedocument.theme+xml",
	chart: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
	presProps: "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml",
	viewProps: "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml",
	tableStyles: "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml",
	coreProps: "application/vnd.openxmlformats-package.core-properties+xml",
	extendedProps: "application/vnd.openxmlformats-officedocument.extended-properties+xml",
	rels: "application/vnd.openxmlformats-package.relationships+xml",
} as const;

export function inToEmu(inches: number): number {
	return Math.round(inches * EMU_PER_INCH);
}

export function emuToIn(emu: number): number {
	return Number((emu / EMU_PER_INCH).toFixed(3));
}

export function ptToHundPt(pt: number): number {
	return Math.round(pt * 100);
}

export function ptToEmu(pt: number): number {
	return Math.round(pt * 12700);
}

/**
 * Strip illegal XML 1.0 control characters and escape XML special entities.
 */
export function xmlEscape(text: string): string {
	const cleaned = text.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, "");
	return cleaned
		.replace(/&/g, "&amp;")
		.replace(/</g, "&lt;")
		.replace(/>/g, "&gt;")
		.replace(/"/g, "&quot;")
		.replace(/'/g, "&apos;");
}

export interface OoxmlRel {
	id: string;
	type: string;
	target: string;
	targetMode?: string;
}

export function parseRelsXml(xml: string | undefined): OoxmlRel[] {
	if (!xml) return [];
	const rels: OoxmlRel[] = [];
	const tagRegex = /<Relationship\b([^>]*)\/?>/g;
	let m: RegExpExecArray | null;
	while ((m = tagRegex.exec(xml)) !== null) {
		const attrs = m[1];
		const id = attrs.match(/\bId="([^"]+)"/)?.[1];
		const type = attrs.match(/\bType="([^"]+)"/)?.[1];
		const target = attrs.match(/\bTarget="([^"]+)"/)?.[1];
		const targetMode = attrs.match(/\bTargetMode="([^"]+)"/)?.[1];
		if (id && type && target) {
			rels.push({ id, type, target, targetMode });
		}
	}
	return rels;
}

export function serializeRelsXml(rels: OoxmlRel[]): string {
	const items = rels
		.map(
			(r) =>
				`<Relationship Id="${xmlEscape(r.id)}" Type="${xmlEscape(r.type)}" Target="${xmlEscape(r.target)}"${
					r.targetMode ? ` TargetMode="${xmlEscape(r.targetMode)}"` : ""
				}/>`,
		)
		.join("");
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${OOXML_NS.rel}">${items}</Relationships>`;
}

export function nextRelId(rels: OoxmlRel[]): string {
	let max = 0;
	for (const r of rels) {
		const n = Number.parseInt(r.id.replace(/^rId/i, ""), 10);
		if (Number.isFinite(n) && n > max) max = n;
	}
	return `rId${max + 1}`;
}

export interface ContentTypesDoc {
	defaults: Map<string, string>;
	overrides: Map<string, string>;
}

export function parseContentTypesXml(xml: string): ContentTypesDoc {
	const defaults = new Map<string, string>();
	const overrides = new Map<string, string>();

	const defRegex = /<Default\b([^>]*)\/?>/g;
	let dm: RegExpExecArray | null;
	while ((dm = defRegex.exec(xml)) !== null) {
		const ext = dm[1].match(/\bExtension="([^"]+)"/)?.[1];
		const ct = dm[1].match(/\bContentType="([^"]+)"/)?.[1];
		if (ext && ct) defaults.set(ext.toLowerCase(), ct);
	}

	const ovRegex = /<Override\b([^>]*)\/?>/g;
	let om: RegExpExecArray | null;
	while ((om = ovRegex.exec(xml)) !== null) {
		const pn = om[1].match(/\bPartName="([^"]+)"/)?.[1];
		const ct = om[1].match(/\bContentType="([^"]+)"/)?.[1];
		if (pn && ct) overrides.set(pn, ct);
	}

	return { defaults, overrides };
}

export function serializeContentTypesXml(doc: ContentTypesDoc): string {
	const defs = Array.from(doc.defaults.entries())
		.map(([ext, ct]) => `<Default Extension="${xmlEscape(ext)}" ContentType="${xmlEscape(ct)}"/>`)
		.join("");
	const ovs = Array.from(doc.overrides.entries())
		.map(([pn, ct]) => `<Override PartName="${xmlEscape(pn)}" ContentType="${xmlEscape(ct)}"/>`)
		.join("");
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="${OOXML_NS.ct}">${defs}${ovs}</Types>`;
}

/**
 * Resolve a relative OOXML relationship target from a source part path (e.g. "ppt/slides/slide1.xml" + "../slideLayouts/slideLayout2.xml").
 */
export function resolvePartPath(fromPart: string, target: string): string {
	if (target.startsWith("/")) return target.slice(1);
	const baseParts = fromPart.split("/");
	baseParts.pop(); // remove filename
	for (const seg of target.split("/")) {
		if (!seg || seg === ".") continue;
		if (seg === "..") baseParts.pop();
		else baseParts.push(seg);
	}
	return baseParts.join("/");
}

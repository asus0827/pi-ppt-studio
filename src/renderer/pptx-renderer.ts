import { buildPotxBuffer } from "../ooxml/potx-builder.ts";
import { composeDeckWithOfficeTemplate } from "../ooxml/template-composer.ts";
import type { DeckSpec, PptTemplate } from "../types.ts";

export interface RenderPptxOptions {
	cwd?: string;
	outputPath: string;
	potxBuffer?: Buffer;
	compression?: boolean;
}

export interface RenderPptxResult {
	outputPath: string;
	slideCount: number;
	byteLength: number;
	usedOfficeLayouts: Array<{
		slideNumber: number;
		semanticLayout: string;
		officeLayoutName: string;
		officeLayoutFile: string;
	}>;
	warnings: string[];
}

/**
 * Render a DeckSpec using a real Microsoft Office .potx template package.
 * - If `options.potxBuffer` is provided (from an imported external .potx/.pptx or stored custom .potx),
 *   the deck is composed directly onto that Office template, preserving 100% of its slideMasters,
 *   slideLayouts, themes, logos, and background media.
 * - Otherwise, a standards-compliant .potx is built from `template` first and then composed.
 */
export async function renderDeckToPptx(
	deck: DeckSpec,
	template: PptTemplate,
	options: RenderPptxOptions,
): Promise<RenderPptxResult> {
	const potxBuffer = options.potxBuffer ?? (await buildPotxBuffer(template));

	return composeDeckWithOfficeTemplate(deck, template, {
		cwd: options.cwd,
		outputPath: options.outputPath,
		potxBuffer,
	});
}

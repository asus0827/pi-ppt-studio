import { mkdir, writeFile } from "node:fs/promises";
import { join, resolve } from "node:path";
import { auditDeckDesign } from "../src/audit/design-audit.ts";
import { buildPotxBuffer } from "../src/ooxml/potx-builder.ts";
import { BUILTIN_TEMPLATES } from "../src/presets/index.ts";
import { writeHtmlPreview } from "../src/renderer/html-preview.ts";
import { renderDeckToPptx } from "../src/renderer/pptx-renderer.ts";
import { buildTemplateSampleDeck } from "../src/renderer/sample-deck.ts";

const outDir = resolve(process.cwd(), "showcase-output");
await mkdir(outDir, { recursive: true });

for (const tpl of BUILTIN_TEMPLATES) {
	const potxBuffer = await buildPotxBuffer(tpl);
	const potxPath = join(outDir, `${tpl.id}.potx`);
	await writeFile(potxPath, potxBuffer);

	const deck = buildTemplateSampleDeck(tpl);
	const audit = auditDeckDesign(deck, tpl);
	const pptxPath = join(outDir, `${tpl.id}-sample.pptx`);
	const htmlPath = join(outDir, `${tpl.id}-sample.preview.html`);

	const rendered = await renderDeckToPptx(deck, tpl, {
		cwd: process.cwd(),
		outputPath: pptxPath,
		potxBuffer,
	});
	await writeHtmlPreview(deck, tpl, htmlPath, audit);
	console.log(
		`✓ ${tpl.id.padEnd(16)} | .potx ${(potxBuffer.byteLength / 1024).toFixed(1)}KB | .pptx ${(rendered.byteLength / 1024).toFixed(1)}KB (${rendered.slideCount} slides) | Audit ${audit.score} (${audit.grade})`,
	);
}
console.log(`\nOffice .potx templates & showcase previews generated in: ${outDir}`);

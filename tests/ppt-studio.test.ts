import assert from "node:assert/strict";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { after, before, describe, it } from "node:test";
import JSZip from "jszip";
import { auditDeckDesign, auditTemplateContrast } from "../src/audit/design-audit.ts";
import { parseOfficeTemplateBuffer } from "../src/ooxml/ooxml-template-parser.ts";
import { buildPotxBuffer } from "../src/ooxml/potx-builder.ts";
import { CONTENT_TYPES, parseContentTypesXml, parseRelsXml, resolvePartPath } from "../src/ooxml/xml-utils.ts";
import { beautifyExistingPptx } from "../src/pptx/pptx-beautifier.ts";
import { inspectPptxFile } from "../src/pptx/pptx-inspector.ts";
import { BUILTIN_TEMPLATES, getBuiltinTemplate } from "../src/presets/index.ts";
import { writeHtmlPreview } from "../src/renderer/html-preview.ts";
import { createPptxPresentation } from "../src/renderer/pptx-compat.ts";
import { renderDeckToPptx } from "../src/renderer/pptx-renderer.ts";
import { buildTemplateSampleDeck } from "../src/renderer/sample-deck.ts";
import { TemplateStore } from "../src/store/template-store.ts";
import type { DeckSpec } from "../src/types.ts";
import { buildHarmoniousPalette, contrastRatio } from "../src/utils/color.ts";
import { fitFontSize, slugifyTemplateId } from "../src/utils/text.ts";

// Minimal 1x1 valid PNG (used to simulate corporate Logo in external .potx & slide image)
const TINY_PNG_BUF = Buffer.from(
	"iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
	"base64",
);

/**
 * Strict ECMA-376 OOXML package integrity verifier:
 * - Validates [Content_Types].xml main presentation Content-Type (.potx vs .pptx)
 * - Validates every Override PartName points to an existing ZIP entry
 * - Validates every internal Relationship target resolves to an existing ZIP entry (zero broken links)
 * - Validates presentation.xml element ordering (<p:sldIdLst> before <p:sldSz>)
 */
async function assertValidOoxmlPackage(buf: Buffer, expectedKind: "potx" | "pptx"): Promise<JSZip> {
	const zip = await JSZip.loadAsync(buf);
	const ctXml = await zip.file("[Content_Types].xml")?.async("string");
	assert.ok(ctXml, "Missing [Content_Types].xml");

	const ct = parseContentTypesXml(ctXml);
	const expectedMain = expectedKind === "potx" ? CONTENT_TYPES.potxMain : CONTENT_TYPES.pptxMain;
	assert.equal(ct.overrides.get("/ppt/presentation.xml"), expectedMain, `Main Content-Type mismatch for .${expectedKind}`);

	for (const partName of ct.overrides.keys()) {
		const zipPath = partName.replace(/^\/+/, "");
		assert.ok(zip.file(zipPath), `Content-Type Override points to missing part: ${partName}`);
	}

	// Verify all .rels internal targets exist
	const relFiles = Object.keys(zip.files).filter((f) => f.endsWith(".rels"));
	assert.ok(relFiles.length >= 2, "Expected root and presentation .rels files");
	for (const rf of relFiles) {
		const xml = (await zip.file(rf)?.async("string")) ?? "";
		const rels = parseRelsXml(xml);
		const ownerPart = rf === "_rels/.rels" ? "" : rf.replace(/\/_rels\/([^/]+)\.rels$/, "/$1");
		for (const rel of rels) {
			if (rel.targetMode === "External") continue;
			const resolved = ownerPart ? resolvePartPath(ownerPart, rel.target) : rel.target.replace(/^\/+/, "");
			assert.ok(zip.file(resolved), `Broken OOXML relationship in ${rf}: ${rel.id} -> ${rel.target} (resolved: ${resolved})`);
		}
	}

	// Verify presentation.xml child order required by Microsoft PowerPoint
	const presXml = (await zip.file("ppt/presentation.xml")?.async("string")) ?? "";
	const idxMaster = presXml.indexOf("<p:sldMasterIdLst");
	const idxSldId = presXml.indexOf("<p:sldIdLst");
	const idxNotesMaster = presXml.indexOf("<p:notesMasterIdLst");
	const idxSldSz = presXml.indexOf("<p:sldSz");
	assert.ok(idxMaster >= 0 && idxSldSz >= 0, "presentation.xml must contain sldMasterIdLst and sldSz");
	if (idxSldId >= 0) {
		assert.ok(idxMaster < idxSldId && idxSldId < idxSldSz, "OOXML order violation: sldMasterIdLst < sldIdLst < sldSz");
		if (idxNotesMaster >= 0) {
			assert.ok(idxSldId < idxNotesMaster, "PowerPoint order violation: sldIdLst must precede notesMasterIdLst");
		}
	}

	return zip;
}

describe("pi-ppt-studio Office (.potx) full pipeline", () => {
	let workDir = "";
	let globalDir = "";

	before(async () => {
		workDir = await mkdtemp(join(tmpdir(), "pi-ppt-studio-work-"));
		globalDir = await mkdtemp(join(tmpdir(), "pi-ppt-studio-global-"));
	});

	after(async () => {
		if (workDir) await rm(workDir, { recursive: true, force: true });
		if (globalDir) await rm(globalDir, { recursive: true, force: true });
	});

	it("all 6 built-in presets pass WCAG AA and compile to valid Microsoft Office .potx files", async () => {
		assert.equal(BUILTIN_TEMPLATES.length, 6);
		for (const tpl of BUILTIN_TEMPLATES) {
			const checks = auditTemplateContrast(tpl);
			for (const check of checks) {
				assert.ok(
					check.passesAA,
					`Template ${tpl.id} failed WCAG AA for "${check.pair}": ${check.ratio}:1`,
				);
			}
			const potxBuf = await buildPotxBuffer(tpl);
			await assertValidOoxmlPackage(potxBuf, "potx");
			const parsed = await parseOfficeTemplateBuffer(potxBuf, { sourceKind: "generated-potx" });
			assert.equal(parsed.office.masterCount, 1);
			assert.equal(parsed.office.layoutCount, 8);
			assert.equal(parsed.theme?.colors.accent1, tpl.palette.primary);
		}
	});

	it("auto-fixes poor contrast when creating a custom palette", () => {
		const base = getBuiltinTemplate("executive-navy")!;
		const { palette, adjustments } = buildHarmoniousPalette(
			base.palette,
			{
				background: "FFFFFF",
				textPrimary: "EAEAEA",
				primary: "102A43",
				textOnPrimary: "1A1A1A",
			},
			true,
		);
		assert.ok(adjustments.length >= 2);
		assert.ok(contrastRatio(palette.textPrimary, palette.background) >= 4.5);
		assert.ok(contrastRatio(palette.textOnPrimary, palette.primary) >= 4.5);
	});

	it("creates real Office .potx files on disk, supports dual-scope CRUD, export, and zero-config drop-in discovery", async () => {
		const store = new TemplateStore({ cwd: workDir, globalDir, projectTrusted: true });
		assert.equal((await store.list()).length, 6);

		// Create global Office .potx template
		const createdGlobal = await store.create({
			id: "acme-dark",
			name: "ACME 曜石暗黑",
			description: "企业级暗色发布 Office 模板",
			scope: "global",
			palette: { mode: "dark", background: "0D1117", primary: "58A6FF", accent: "F78166" },
			visual: { motif: "tech-glow", cardStyle: "bordered" },
		});
		assert.equal(createdGlobal.record.scope, "global");
		assert.ok(createdGlobal.record.potxPath?.endsWith("template.potx"));
		await assertValidOoxmlPackage(await readFile(createdGlobal.record.potxPath!), "potx");

		// Project scope overrides same ID
		const createdProject = await store.create({
			id: "acme-dark",
			name: "ACME 项目专属版",
			description: "项目覆盖版本",
			scope: "project",
			baseTemplateId: "acme-dark",
		});
		assert.equal(createdProject.record.scope, "project");
		assert.equal((await store.get("acme-dark"))?.template.name, "ACME 项目专属版");

		// Update increments patch version & refreshes template.potx
		const updated = await store.update("acme-dark", {
			name: "ACME 项目专属 v2",
			chrome: { footerText: "ACME INTERNAL" },
		});
		assert.equal(updated.record.template.version, "1.0.1");
		await assertValidOoxmlPackage(await readFile(updated.record.potxPath!), "potx");

		// Export built-in template as standalone .potx
		const exportedPath = join(workDir, "exported-executive.potx");
		const exp = await store.exportPotx("executive-navy", exportedPath);
		assert.ok(exp.byteLength > 5_000);
		await assertValidOoxmlPackage(await readFile(exportedPath), "potx");

		// Zero-config drop-in: place raw .potx directly into .pi/ppt-templates/ without manifest.json
		const dropInDir = store.getProjectDir();
		await mkdir(dropInDir, { recursive: true });
		const dropInPath = join(dropInDir, "company-dropin.potx");
		await writeFile(dropInPath, await readFile(exportedPath));

		const discovered = await store.get("company-dropin");
		assert.ok(discovered, "Should auto-discover raw .potx dropped into .pi/ppt-templates/");
		assert.equal(discovered.scope, "project");
		assert.equal(discovered.template.office?.sourceKind, "imported-office");
		assert.equal(discovered.template.office?.layoutCount, 8);

		// Builtin protection
		await assert.rejects(() => store.delete("executive-navy"), /受系统保护/);
		await assert.rejects(() => store.update("executive-navy", { name: "hack" }), /只读保护/);

		// Cleanup custom templates
		await store.delete("company-dropin", "project");
		await store.delete("acme-dark", "project");
		await store.delete("acme-dark", "global");
		assert.equal((await store.list()).length, 6);
	});

	it("imports an external corporate .potx with embedded Logo media, preserves 100% of master assets when composing a .pptx", async () => {
		const store = new TemplateStore({ cwd: workDir, globalDir, projectTrusted: true });

		// Synthesize an external corporate .potx containing a real embedded logo image in ppt/media/corp-logo.png
		const basePotx = await buildPotxBuffer(getBuiltinTemplate("editorial-warm")!);
		const corpZip = await JSZip.loadAsync(basePotx);
		corpZip.file("ppt/media/corp-logo.png", TINY_PNG_BUF);
		const masterRels = (await corpZip.file("ppt/slideMasters/_rels/slideMaster1.xml.rels")?.async("string")) ?? "";
		corpZip.file(
			"ppt/slideMasters/_rels/slideMaster1.xml.rels",
			masterRels.replace(
				"</Relationships>",
				`<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/corp-logo.png"/></Relationships>`,
			),
		);
		const corpPotxPath = join(workDir, "corp-brand.potx");
		await writeFile(corpPotxPath, await corpZip.generateAsync({ type: "nodebuffer" }));

		// Import external .potx into template store
		const imported = await store.importOfficeTemplate(corpPotxPath, {
			id: "corp-brand",
			name: "企业官方品牌母版",
			scope: "project",
		});
		assert.equal(imported.record.template.office?.sourceKind, "imported-office");
		assert.equal(imported.record.template.office?.mediaCount, 1);
		assert.equal(imported.record.template.office?.layoutCount, 8);

		// Compose a multi-layout deck directly onto this imported corporate .potx
		const { buffer: potxBuf, record } = await store.getPotxBuffer("corp-brand");
		const deck: DeckSpec = {
			metadata: { title: "企业品牌汇报", author: "AI" },
			slides: [
				{ layout: "cover", title: "2026 企业战略发布会", subtitle: "基于官方 .potx 母版合成", notes: "封面备注" },
				{
					layout: "cards",
					officeLayout: "6", // Explicitly select slideLayout6.xml (Title Only)
					title: "核心战略支柱",
					cards: [
						{ title: "母版 100% 保留", description: "企业 Logo 与背景资产完整延续" },
						{ title: "原生版式绑定", description: "每页准确绑定原 .potx slideLayout" },
						{ title: "智能视觉美化", description: "自动运用企业主题配色绘制现代组件" },
					],
				},
				{ layout: "closing", title: "感谢聆听", subtitle: "Q&A 交流环节" },
			],
		};

		const outPptx = join(workDir, "corp-output.pptx");
		const res = await renderDeckToPptx(deck, record.template, {
			cwd: workDir,
			outputPath: outPptx,
			potxBuffer: potxBuf,
		});

		assert.equal(res.slideCount, 3);
		assert.equal(res.usedOfficeLayouts[1].officeLayoutFile, "slideLayout6.xml");

		// Strict OOXML verification on output .pptx
		const outZip = await assertValidOoxmlPackage(await readFile(outPptx), "pptx");
		assert.ok(outZip.file("ppt/media/corp-logo.png"), "Corporate master Logo must be 100% preserved in output .pptx!");

		await store.delete("corp-brand", "project");
	});

	it("renders all 15 semantic layouts (incl. native OOXML chart, real PNG image, speaker notes) into valid .pptx + HTML with A+ audit score", async () => {
		const tpl = getBuiltinTemplate("aurora-tech")!;
		const sampleDeck = buildTemplateSampleDeck(tpl);
		const testImgPath = join(workDir, "demo-shot.png");
		await writeFile(testImgPath, TINY_PNG_BUF);

		const fullDeck: DeckSpec = {
			...sampleDeck,
			slides: [
				...sampleDeck.slides.slice(0, -1),
				{
					layout: "process",
					eyebrow: "WORKFLOW",
					title: "四步自动化交付流水线",
					steps: [
						{ step: "01", title: "需求诊断", description: "明确受众与核心结论", deliverable: "故事线" },
						{ step: "02", title: "模板匹配", description: "选用或创建 Office .potx", deliverable: "POTX" },
						{ step: "03", title: "多版式合成", description: "生成原生 PPTX 与图表", deliverable: "PPTX" },
						{ step: "04", title: "体检精修", description: "依据设计审计报告微调", deliverable: "A+终稿" },
					],
					notes: "流程页演讲备注",
				},
				{
					layout: "image_text",
					eyebrow: "VISUAL",
					title: "真实图片嵌入图文混排",
					imagePath: testImgPath,
					imageCaption: "真实 PNG 自动等比嵌入",
					imagePosition: "right",
					heading: "图片等比防变形",
					body: "自动解析 PNG/JPEG 像素宽高，按画框居中无拉伸嵌入。",
					bullets: ["支持本地图片路径", "支持 Base64 Data URI", "无图时自动优雅占位"],
				},
				sampleDeck.slides[sampleDeck.slides.length - 1],
			],
		};

		const pptxPath = join(workDir, "all-15-layouts.pptx");
		const htmlPath = join(workDir, "all-15-layouts.preview.html");

		const res = await renderDeckToPptx(fullDeck, tpl, { cwd: workDir, outputPath: pptxPath });
		assert.equal(res.slideCount, fullDeck.slides.length);

		const audit = auditDeckDesign(fullDeck, tpl);
		assert.ok(audit.score >= 92, `Expected audit score >= 92, got ${audit.score}: ${audit.summary}`);
		assert.equal(Object.keys(audit.layoutDistribution).length, 15);

		await writeHtmlPreview(fullDeck, tpl, htmlPath, audit);
		const htmlContent = await readFile(htmlPath, "utf8");
		assert.ok(htmlContent.includes("<svg viewBox="));

		// Strict OOXML verification: charts, embedded PNG, notesSlides, zero broken rels
		const zip = await assertValidOoxmlPackage(await readFile(pptxPath), "pptx");
		const slideXmlFiles = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f));
		assert.equal(slideXmlFiles.length, fullDeck.slides.length);
		assert.ok(zip.file("ppt/charts/pptstudio_chart_1.xml"), "Expected native OOXML chart XML");
		assert.ok(zip.file("ppt/media/pptstudio_img_1.png"), "Expected embedded PNG image in ppt/media/");
		assert.ok(zip.file("ppt/notesSlides/notesSlide1.xml"), "Expected native notesSlide XML");
	});

	it("inspects an existing plain .pptx and beautifies it directly onto an Office .potx template", async () => {
		const rawPath = join(workDir, "legacy-ugly.pptx");
		const legacy = createPptxPresentation();
		legacy.layout = "LAYOUT_WIDE";

		const s1 = legacy.addSlide();
		s1.addText("2026 年度研发效能汇报", { x: 1, y: 1.5, w: 10, h: 1, fontSize: 32 });
		s1.addText("工程平台团队 · 2026-04", { x: 1, y: 2.8, w: 10, h: 0.6, fontSize: 16 });
		s1.addNotes("开场问候管理层并概述汇报重点。");

		const s2 = legacy.addSlide();
		s2.addText("核心成果数据指标", { x: 0.6, y: 0.5, w: 10, h: 0.7, fontSize: 24 });
		s2.addText(
			[
				{ text: "部署频率提升 +140%：自动化流水线覆盖核心服务", options: { breakLine: true } },
				{ text: "故障恢复时间降低 -62%：全链路可观测性见效", options: { breakLine: true } },
				{ text: "研发满意度达到 94.5%：内部开发者门户上线", options: { breakLine: true } },
			],
			{ x: 0.6, y: 1.4, w: 11, h: 4, fontSize: 16 },
		);

		const s3 = legacy.addSlide();
		s3.addText("各季度版本对比表", { x: 0.6, y: 0.5, w: 10, h: 0.7, fontSize: 24 });
		s3.addTable(
			[
				[{ text: "指标" }, { text: "Q1" }, { text: "Q2" }, { text: "Q3" }],
				[{ text: "发布次数" }, { text: "120" }, { text: "185" }, { text: "260" }],
				[{ text: "线上缺陷率" }, { text: "1.8%" }, { text: "1.1%" }, { text: "0.4%" }],
			],
			{ x: 0.6, y: 1.5, w: 10, h: 2.5 },
		);

		const s4 = legacy.addSlide();
		s4.addText("感谢聆听 Q&A", { x: 1, y: 2.2, w: 10, h: 1, fontSize: 32 });
		s4.addText("欢迎提出宝贵建议与问题", { x: 1, y: 3.4, w: 10, h: 0.8, fontSize: 16 });

		await legacy.writeFile({ fileName: rawPath });

		const report = await inspectPptxFile(rawPath);
		assert.equal(report.slideCount, 4);
		assert.equal(report.slides[0].suggestedLayout, "cover");
		assert.equal(report.slides[1].suggestedLayout, "metrics");
		assert.equal(report.slides[2].suggestedLayout, "table");
		assert.equal(report.slides[3].suggestedLayout, "closing");

		const tpl = getBuiltinTemplate("executive-navy")!;
		const potxBuf = await buildPotxBuffer(tpl);
		const beautifiedPath = join(workDir, "beautified-report.pptx");
		const beautified = await beautifyExistingPptx({
			cwd: workDir,
			sourcePath: rawPath,
			outputPath: beautifiedPath,
			template: tpl,
			potxBuffer: potxBuf,
			generateHtmlPreview: true,
		});

		assert.equal(beautified.originalSlideCount, 4);
		assert.equal(beautified.beautifiedSlideCount, 4);
		assert.ok(beautified.previewHtmlPath);
		assert.ok(beautified.audit.score >= 88);
		await assertValidOoxmlPackage(await readFile(beautifiedPath), "pptx");

		const reInspected = await inspectPptxFile(beautifiedPath);
		assert.equal(reInspected.slideCount, 4);
		assert.ok(reInspected.slides[0].notes.includes("开场问候"));
	});

	it("utility helpers handle Chinese slugs and font size fitting cleanly", () => {
		assert.ok(/^tpl-[0-9a-f]+$/.test(slugifyTemplateId("东方水墨演示模板")));
		assert.equal(slugifyTemplateId("My Brand 2026!"), "my-brand-2026");

		const fitted = fitFontSize("这是一个用于测试长中文标题自动微调字号避免溢出重叠的示例标题文本内容", 4.0, 0.5, 28, 12);
		assert.ok(fitted < 28 && fitted >= 12);
	});
});

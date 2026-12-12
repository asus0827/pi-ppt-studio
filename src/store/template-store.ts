import { mkdir, readdir, readFile, rm, stat, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { basename, dirname, extname, join } from "node:path";
import { normalizeOfficePackageToPotx, parseOfficeTemplateBuffer } from "../ooxml/ooxml-template-parser.ts";
import { buildPotxBuffer } from "../ooxml/potx-builder.ts";
import { BUILTIN_TEMPLATES, canvasForRatio, getBuiltinTemplate } from "../presets/index.ts";
import type {
	CreateTemplateInput,
	PptTemplate,
	StoredTemplateRecord,
	TemplateCategory,
	TemplateScope,
	UpdateTemplateInput,
} from "../types.ts";
import { buildHarmoniousPalette, isDarkColor, normalizeHex } from "../utils/color.ts";
import { resolveToolPath, slugifyTemplateId } from "../utils/text.ts";

export interface TemplateStoreOptions {
	cwd: string;
	configDirName?: string;
	globalDir?: string;
	projectTrusted?: boolean;
}

export interface ListTemplatesFilter {
	scope?: TemplateScope | "all";
	category?: TemplateCategory;
	query?: string;
	mode?: "light" | "dark";
}

export interface SaveTemplateResult {
	record: StoredTemplateRecord;
	paletteAdjustments: string[];
}

export interface ImportOfficeTemplateOptions {
	id?: string;
	name?: string;
	description?: string;
	category?: TemplateCategory;
	tags?: string[];
	scope?: "global" | "project";
	stripSampleSlides?: boolean;
}

export class TemplateStore {
	private readonly cwd: string;
	private readonly configDirName: string;
	private readonly globalDir: string;
	private readonly projectTrusted: boolean;

	constructor(options: TemplateStoreOptions) {
		this.cwd = options.cwd;
		this.configDirName = options.configDirName ?? ".pi";
		this.globalDir = options.globalDir ?? join(homedir(), ".pi", "agent", "ppt-templates");
		this.projectTrusted = options.projectTrusted ?? true;
	}

	getGlobalDir(): string {
		return this.globalDir;
	}

	getProjectDir(): string {
		return join(this.cwd, this.configDirName, "ppt-templates");
	}

	private getScopeDir(scope: "global" | "project"): string {
		return scope === "project" ? this.getProjectDir() : this.globalDir;
	}

	private async existsFile(p: string): Promise<boolean> {
		try {
			return (await stat(p)).isFile();
		} catch {
			return false;
		}
	}

	private async loadDir(dir: string, scope: "global" | "project"): Promise<StoredTemplateRecord[]> {
		const records: StoredTemplateRecord[] = [];
		let entries;
		try {
			entries = await readdir(dir, { withFileTypes: true });
		} catch {
			return records;
		}

		for (const entry of entries) {
			if (entry.isDirectory()) {
				const folder = join(dir, entry.name);
				const manifestPath = join(folder, "manifest.json");
				const legacyJsonPath = join(folder, "template.json");
				const potxPath = join(folder, "template.potx");
				const hasPotx = await this.existsFile(potxPath);

				const jsonPath = (await this.existsFile(manifestPath))
					? manifestPath
					: (await this.existsFile(legacyJsonPath))
						? legacyJsonPath
						: undefined;

				if (jsonPath) {
					try {
						const raw = await readFile(jsonPath, "utf8");
						const parsed = JSON.parse(raw) as Partial<PptTemplate>;
						const hydrated = this.hydrateTemplate(parsed);
						records.push({
							template: hydrated,
							scope,
							filePath: jsonPath,
							potxPath: hasPotx ? potxPath : undefined,
						});
					} catch {
						// Skip malformed manifest
					}
				} else if (hasPotx) {
					try {
						const buf = await readFile(potxPath);
						const rec = await this.buildRecordFromRawOfficeFile(potxPath, buf, scope, entry.name);
						records.push(rec);
					} catch {
						// Skip corrupted potx
					}
				}
			} else if (entry.isFile()) {
				const ext = extname(entry.name).toLowerCase();
				const fullPath = join(dir, entry.name);
				if (ext === ".potx" || ext === ".pptx") {
					// Zero-config drop-in discovery: users can drop any .potx/.pptx directly into ppt-templates/
					try {
						const buf = await readFile(fullPath);
						const rec = await this.buildRecordFromRawOfficeFile(fullPath, buf, scope);
						records.push(rec);
					} catch {
						// Ignore corrupted file
					}
				} else if (ext === ".json") {
					try {
						const raw = await readFile(fullPath, "utf8");
						const parsed = JSON.parse(raw) as Partial<PptTemplate>;
						records.push({
							template: this.hydrateTemplate(parsed),
							scope,
							filePath: fullPath,
						});
					} catch {
						// Ignore malformed json
					}
				}
			}
		}

		return records;
	}

	private async buildRecordFromRawOfficeFile(
		fullPath: string,
		buf: Buffer,
		scope: "global" | "project",
		folderName?: string,
	): Promise<StoredTemplateRecord> {
		const parsed = await parseOfficeTemplateBuffer(buf, {
			sourceKind: "imported-office",
			originalFileName: basename(fullPath),
			potxFileName: basename(fullPath),
		});

		const baseName = folderName ?? basename(fullPath, extname(fullPath));
		const colors = parsed.theme?.colors ?? {};
		const bgCandidate = colors.lt1 ?? "FFFFFF";
		const mode: "light" | "dark" = isDarkColor(bgCandidate) ? "dark" : "light";
		const primary = colors.accent1 ?? colors.dk2 ?? (mode === "dark" ? "38BDF8" : "1E3A8A");
		const secondary = colors.accent2 ?? colors.dk2 ?? primary;
		const accent = colors.accent3 ?? colors.accent4 ?? colors.accent2 ?? "D97706";
		const chartPalette = [
			colors.accent1,
			colors.accent2,
			colors.accent3,
			colors.accent4,
			colors.accent5,
			colors.accent6,
		].filter((c): c is string => Boolean(c));

		const template = this.hydrateTemplate({
			id: slugifyTemplateId(baseName),
			name: parsed.theme?.name && parsed.theme.name !== "Office Theme" ? `${baseName} (${parsed.theme.name})` : baseName,
			description: `原生 Office 模板 (${basename(fullPath)})，含 ${parsed.office.masterCount} 个母版、${parsed.office.layoutCount} 套版式与 ${parsed.office.mediaCount} 个媒体资源。`,
			category: "custom",
			tags: ["office-template", extname(fullPath).replace(".", ""), mode === "dark" ? "深色" : "浅色"],
			canvas: canvasForRatio(parsed.canvas.ratio),
			palette: {
				mode,
				background: bgCandidate,
				primary,
				secondary,
				accent,
				textPrimary: colors.dk1,
				chartPalette: chartPalette.length >= 3 ? chartPalette : undefined,
			} as PptTemplate["palette"],
			typography: {
				headingFont: parsed.theme?.majorFont ?? "Microsoft YaHei",
				bodyFont: parsed.theme?.minorFont ?? "Microsoft YaHei",
			} as PptTemplate["typography"],
			office: parsed.office,
		});

		return {
			template,
			scope,
			filePath: fullPath,
			potxPath: fullPath,
		};
	}

	private hydrateTemplate(raw: Partial<PptTemplate>): PptTemplate {
		const fallbackBase =
			raw.palette?.mode === "dark" || (raw.palette?.background && isDarkColor(normalizeHex(raw.palette.background)))
				? getBuiltinTemplate("aurora-tech")!
				: getBuiltinTemplate("executive-navy")!;

		const canvas = raw.canvas
			? {
					...canvasForRatio(raw.canvas.ratio ?? "16:9"),
					...raw.canvas,
				}
			: fallbackBase.canvas;

		const { palette } = buildHarmoniousPalette(fallbackBase.palette, raw.palette, false);

		return {
			id: raw.id ?? slugifyTemplateId(raw.name ?? "custom-template"),
			name: raw.name ?? raw.id ?? "未命名模板",
			description: raw.description ?? "自定义 Office PPT 模板",
			category: raw.category ?? "custom",
			tags: Array.isArray(raw.tags) ? raw.tags.map(String) : [],
			version: raw.version ?? "1.0.0",
			author: raw.author ?? "custom",
			createdAt: raw.createdAt ?? new Date().toISOString(),
			updatedAt: raw.updatedAt ?? new Date().toISOString(),
			canvas,
			palette,
			typography: {
				headingFont: raw.typography?.headingFont ?? fallbackBase.typography.headingFont,
				bodyFont: raw.typography?.bodyFont ?? fallbackBase.typography.bodyFont,
				monoFont: raw.typography?.monoFont ?? fallbackBase.typography.monoFont,
				lineSpacing: raw.typography?.lineSpacing ?? fallbackBase.typography.lineSpacing,
				sizes: {
					...fallbackBase.typography.sizes,
					...(raw.typography?.sizes ?? {}),
				},
			},
			visual: {
				...fallbackBase.visual,
				...(raw.visual ?? {}),
			},
			chrome: {
				...fallbackBase.chrome,
				...(raw.chrome ?? {}),
			},
			designGuidance: {
				...fallbackBase.designGuidance,
				...(raw.designGuidance ?? {}),
			},
			office: raw.office,
		};
	}

	/**
	 * List all templates with precedence: project > global > builtin.
	 */
	async list(filter?: ListTemplatesFilter): Promise<StoredTemplateRecord[]> {
		const byId = new Map<string, StoredTemplateRecord>();

		for (const tpl of BUILTIN_TEMPLATES) {
			const cloned = structuredClone(tpl);
			if (!cloned.office) {
				cloned.office = {
					sourceKind: "generated-potx",
					potxFileName: `${cloned.id}.potx`,
					masterCount: 1,
					layoutCount: 8,
					mediaCount: 0,
					hasCustomBackgroundOrMedia: false,
					layouts: [],
				};
			}
			byId.set(cloned.id, { template: cloned, scope: "builtin" });
		}

		const globalRecords = await this.loadDir(this.globalDir, "global");
		for (const rec of globalRecords) byId.set(rec.template.id, rec);

		if (this.projectTrusted) {
			const projectRecords = await this.loadDir(this.getProjectDir(), "project");
			for (const rec of projectRecords) byId.set(rec.template.id, rec);
		}

		let result = Array.from(byId.values());

		if (filter?.scope && filter.scope !== "all") {
			result = result.filter((r) => r.scope === filter.scope);
		}
		if (filter?.category) {
			result = result.filter((r) => r.template.category === filter.category);
		}
		if (filter?.mode) {
			result = result.filter((r) => r.template.palette.mode === filter.mode);
		}
		if (filter?.query?.trim()) {
			const q = filter.query.trim().toLowerCase();
			result = result.filter((r) => {
				const t = r.template;
				const haystack = [
					t.id,
					t.name,
					t.description,
					t.category,
					...t.tags,
					...t.designGuidance.idealFor,
					t.visual.motif,
					t.office?.sourceKind ?? "",
					t.office?.originalFileName ?? "",
				]
					.join(" ")
					.toLowerCase();
				return haystack.includes(q);
			});
		}

		const scopeRank: Record<TemplateScope, number> = { project: 0, global: 1, builtin: 2 };
		result.sort((a, b) => {
			if (scopeRank[a.scope] !== scopeRank[b.scope]) return scopeRank[a.scope] - scopeRank[b.scope];
			return a.template.id.localeCompare(b.template.id);
		});

		return result;
	}

	async get(id: string): Promise<StoredTemplateRecord | undefined> {
		const trimmed = id.trim();
		const all = await this.list();
		const rec = all.find((r) => r.template.id === trimmed);
		if (!rec) return undefined;

		// Ensure office.layouts is always populated for inspection
		if (!rec.template.office || rec.template.office.layouts.length === 0) {
			const buf = await this.getPotxBufferForRecord(rec);
			const parsed = await parseOfficeTemplateBuffer(buf, {
				sourceKind: rec.template.office?.sourceKind ?? "generated-potx",
				originalFileName: rec.template.office?.originalFileName,
				potxFileName: rec.template.office?.potxFileName ?? "template.potx",
			});
			rec.template.office = parsed.office;
		}
		return rec;
	}

	/**
	 * Retrieve the genuine Microsoft Office .potx binary buffer for any stored or built-in template.
	 */
	async getPotxBuffer(id: string): Promise<{ buffer: Buffer; record: StoredTemplateRecord }> {
		const record = await this.get(id);
		if (!record) {
			throw new Error(`找不到模板 "${id}"。`);
		}
		const buffer = await this.getPotxBufferForRecord(record);
		return { buffer, record };
	}

	private async getPotxBufferForRecord(record: StoredTemplateRecord): Promise<Buffer> {
		if (record.potxPath && (await this.existsFile(record.potxPath))) {
			return readFile(record.potxPath);
		}
		return buildPotxBuffer(record.template);
	}

	/**
	 * AI creates a brand new native Microsoft Office .potx template (complete with theme1, slideMaster1, and 8 named slideLayouts)
	 * and persists both `template.potx` and `manifest.json`.
	 */
	async create(input: CreateTemplateInput): Promise<SaveTemplateResult> {
		const scope: "global" | "project" = input.scope ?? "global";
		const id = input.id ? slugifyTemplateId(input.id) : slugifyTemplateId(input.name);

		const existing = await this.get(id);
		if (existing && existing.scope === scope) {
			throw new Error(`模板 "${id}" 已存在于 ${scope} 作用域中。如需修改请使用 ppt_template_update，或指定新的 id。`);
		}
		if (existing && existing.scope === "builtin" && !input.id) {
			throw new Error(`模板 ID "${id}" 与内置模板重名，请指定不同的 id。`);
		}

		let base: PptTemplate | undefined;
		if (input.baseTemplateId) {
			const baseRec = await this.get(input.baseTemplateId);
			if (!baseRec) throw new Error(`基础模板 "${input.baseTemplateId}" 不存在。`);
			base = structuredClone(baseRec.template);
		} else {
			const prefersDark =
				input.palette?.mode === "dark" ||
				(input.palette?.background ? isDarkColor(normalizeHex(input.palette.background)) : false);
			base = getBuiltinTemplate(prefersDark ? "aurora-tech" : "executive-navy")!;
		}

		const now = new Date().toISOString();
		const { palette, adjustments } = buildHarmoniousPalette(
			base.palette,
			input.palette,
			input.autoFixContrast ?? true,
		);
		const canvas = input.canvasRatio ? canvasForRatio(input.canvasRatio) : structuredClone(base.canvas);

		const template: PptTemplate = {
			id,
			name: input.name.trim(),
			description: input.description.trim(),
			category: input.category ?? (input.baseTemplateId ? base.category : "custom"),
			tags:
				input.tags && input.tags.length > 0
					? [...new Set(input.tags.map((t) => t.trim()).filter(Boolean))]
					: [...base.tags],
			version: "1.0.0",
			author: input.author?.trim() || "AI / User",
			createdAt: now,
			updatedAt: now,
			canvas,
			palette,
			typography: {
				headingFont: input.typography?.headingFont ?? base.typography.headingFont,
				bodyFont: input.typography?.bodyFont ?? base.typography.bodyFont,
				monoFont: input.typography?.monoFont ?? base.typography.monoFont,
				lineSpacing: input.typography?.lineSpacing ?? base.typography.lineSpacing,
				sizes: { ...base.typography.sizes, ...(input.typography?.sizes ?? {}) },
			},
			visual: { ...base.visual, ...(input.visual ?? {}) },
			chrome: {
				...base.chrome,
				...(input.chrome ?? {}),
				footerText: input.chrome?.footerText ?? input.name.trim().toUpperCase(),
			},
			designGuidance: { ...base.designGuidance, ...(input.designGuidance ?? {}) },
		};

		const potxBuffer = await buildPotxBuffer(template);
		const parsed = await parseOfficeTemplateBuffer(potxBuffer, {
			sourceKind: "generated-potx",
			potxFileName: "template.potx",
		});
		template.office = parsed.office;

		const record = await this.persistTemplateWithPotx(template, potxBuffer, scope);
		return { record, paletteAdjustments: adjustments };
	}

	/**
	 * Import any external Microsoft Office PowerPoint template (.potx) or presentation (.pptx) into the library.
	 * Preserves 100% of original slideMasters, slideLayouts, themes, fonts, logos, and background media inside `template.potx`!
	 */
	async importOfficeTemplate(
		sourcePath: string,
		options?: ImportOfficeTemplateOptions,
	): Promise<SaveTemplateResult & { sampleSlideCount: number }> {
		const resolvedSource = resolveToolPath(this.cwd, sourcePath);
		const rawBuf = await readFile(resolvedSource);
		const origFileName = basename(resolvedSource);

		const parsedRaw = await parseOfficeTemplateBuffer(rawBuf, {
			sourceKind: "imported-office",
			originalFileName: origFileName,
			potxFileName: "template.potx",
		});

		const normalizedPotx = await normalizeOfficePackageToPotx(rawBuf, {
			stripSampleSlides: options?.stripSampleSlides ?? true,
		});
		const parsedClean = await parseOfficeTemplateBuffer(normalizedPotx, {
			sourceKind: "imported-office",
			originalFileName: origFileName,
			potxFileName: "template.potx",
		});

		const baseName = options?.name?.trim() || basename(resolvedSource, extname(resolvedSource));
		const id = options?.id ? slugifyTemplateId(options.id) : slugifyTemplateId(baseName);
		const scope: "global" | "project" = options?.scope ?? "global";

		const existing = await this.get(id);
		if (existing && existing.scope === scope) {
			throw new Error(`模板 "${id}" 已存在于 ${scope} 作用域中，请指定新的 id 或先删除旧模板。`);
		}

		const colors = parsedClean.theme?.colors ?? {};
		const bgCandidate = colors.lt1 ?? "FFFFFF";
		const mode: "light" | "dark" = isDarkColor(bgCandidate) ? "dark" : "light";
		const primary = colors.accent1 ?? colors.dk2 ?? (mode === "dark" ? "38BDF8" : "1E3A8A");
		const secondary = colors.accent2 ?? colors.dk2 ?? primary;
		const accent = colors.accent3 ?? colors.accent4 ?? colors.accent2 ?? "D97706";
		const chartPalette = [
			colors.accent1,
			colors.accent2,
			colors.accent3,
			colors.accent4,
			colors.accent5,
			colors.accent6,
		].filter((c): c is string => Boolean(c));

		const fallbackBase = getBuiltinTemplate(mode === "dark" ? "aurora-tech" : "executive-navy")!;
		const { palette, adjustments } = buildHarmoniousPalette(
			fallbackBase.palette,
			{
				mode,
				background: bgCandidate,
				primary,
				secondary,
				accent,
				textPrimary: colors.dk1,
				chartPalette: chartPalette.length >= 3 ? chartPalette : undefined,
			},
			true,
		);

		const now = new Date().toISOString();
		const template: PptTemplate = {
			id,
			name: baseName,
			description:
				options?.description?.trim() ||
				`原生导入的 Office 模板 (${origFileName})，完整保留 ${parsedClean.office.masterCount} 个母版、${parsedClean.office.layoutCount} 套原生版式与 ${parsedClean.office.mediaCount} 个媒体/Logo 资源。`,
			category: options?.category ?? "custom",
			tags:
				options?.tags && options.tags.length > 0
					? options.tags
					: ["Office模板", "potx", "原母版保留", mode === "dark" ? "深色" : "浅色"],
			version: "1.0.0",
			author: "Imported Office Template",
			createdAt: now,
			updatedAt: now,
			canvas: canvasForRatio(parsedClean.canvas.ratio),
			palette,
			typography: {
				headingFont: parsedClean.theme?.majorFont ?? fallbackBase.typography.headingFont,
				bodyFont: parsedClean.theme?.minorFont ?? fallbackBase.typography.bodyFont,
				monoFont: fallbackBase.typography.monoFont,
				lineSpacing: fallbackBase.typography.lineSpacing,
				sizes: { ...fallbackBase.typography.sizes },
			},
			visual: { ...fallbackBase.visual },
			chrome: {
				...fallbackBase.chrome,
				showTopBar: false,
				showFooter: false,
				footerText: baseName.toUpperCase(),
			},
			designGuidance: {
				tone: `遵循原始 Office 模板 "${origFileName}" 的视觉规范与品牌母版`,
				idealFor: ["品牌汇报", "企业标准演示", "模板套用与旧 PPT 美化"],
				colorUsageRule: `严格复用原 Office 模板主题色（主色 #${palette.primary}、辅色 #${palette.secondary}、强调 #${palette.accent}）。`,
				layoutRhythmTip: `已解析 ${parsedClean.office.layoutCount} 套原版式，可通过 officeLayout 指定特定版式或由系统自动匹配。`,
				maxBulletsPerSlide: 5,
			},
			office: parsedClean.office,
		};

		const record = await this.persistTemplateWithPotx(template, normalizedPotx, scope);
		return {
			record,
			paletteAdjustments: adjustments,
			sampleSlideCount: parsedRaw.sampleSlideCount,
		};
	}

	async update(id: string, input: UpdateTemplateInput): Promise<SaveTemplateResult> {
		const existing = await this.get(id);
		if (!existing) throw new Error(`找不到模板 "${id}"。`);
		if (existing.scope === "builtin") {
			throw new Error(
				`内置模板 "${id}" 为只读保护模板。如需定制它，请调用 ppt_template_create 并设置 baseTemplateId: "${id}" 派生一份新模板。`,
			);
		}

		const current = existing.template;
		const { palette, adjustments } = buildHarmoniousPalette(
			current.palette,
			input.palette,
			input.autoFixContrast ?? true,
		);

		const nextVer = current.version.split(".").map((n) => Number.parseInt(n, 10) || 0);
		while (nextVer.length < 3) nextVer.push(0);
		nextVer[2] += 1;

		const updated: PptTemplate = {
			...current,
			name: input.name?.trim() ?? current.name,
			description: input.description?.trim() ?? current.description,
			category: input.category ?? current.category,
			tags: input.tags ? [...new Set(input.tags.map((t) => t.trim()).filter(Boolean))] : current.tags,
			version: nextVer.join("."),
			updatedAt: new Date().toISOString(),
			canvas: input.canvasRatio ? canvasForRatio(input.canvasRatio) : current.canvas,
			palette,
			typography: {
				headingFont: input.typography?.headingFont ?? current.typography.headingFont,
				bodyFont: input.typography?.bodyFont ?? current.typography.bodyFont,
				monoFont: input.typography?.monoFont ?? current.typography.monoFont,
				lineSpacing: input.typography?.lineSpacing ?? current.typography.lineSpacing,
				sizes: { ...current.typography.sizes, ...(input.typography?.sizes ?? {}) },
			},
			visual: { ...current.visual, ...(input.visual ?? {}) },
			chrome: { ...current.chrome, ...(input.chrome ?? {}) },
			designGuidance: { ...current.designGuidance, ...(input.designGuidance ?? {}) },
		};

		// Preserve imported external .potx binary verbatim (keeps logos/media/custom masters intact),
		// while regenerating .potx for AI-created templates so Office master stays in sync!
		let potxBuffer: Buffer;
		if (current.office?.sourceKind === "imported-office" && existing.potxPath && (await this.existsFile(existing.potxPath))) {
			potxBuffer = await readFile(existing.potxPath);
			updated.office = current.office;
		} else {
			potxBuffer = await buildPotxBuffer(updated);
			const parsed = await parseOfficeTemplateBuffer(potxBuffer, {
				sourceKind: "generated-potx",
				potxFileName: "template.potx",
			});
			updated.office = parsed.office;
		}

		const record = await this.persistTemplateWithPotx(updated, potxBuffer, existing.scope);
		return { record, paletteAdjustments: adjustments };
	}

	async delete(id: string, scope?: "global" | "project"): Promise<{ deletedPath: string; scope: "global" | "project" }> {
		let target: StoredTemplateRecord | undefined;
		if (scope) {
			const scopedRecords = await this.loadDir(this.getScopeDir(scope), scope);
			target = scopedRecords.find((r) => r.template.id === id.trim());
			if (!target) {
				const anyRec = await this.get(id);
				if (anyRec?.scope === "builtin") {
					throw new Error(`内置模板 "${id}" 受系统保护，无法删除。`);
				}
				throw new Error(`在 ${scope} 作用域中找不到模板 "${id}"。`);
			}
		} else {
			target = await this.get(id);
		}
		if (!target) throw new Error(`找不到模板 "${id}"。`);
		if (target.scope === "builtin") throw new Error(`内置模板 "${id}" 受系统保护，无法删除。`);
		if (!target.filePath) throw new Error(`模板 "${id}" 缺少磁盘路径信息。`);

		const folder = join(this.getScopeDir(target.scope), target.template.id);
		if (dirname(target.filePath) === folder) {
			await rm(folder, { recursive: true, force: true });
			return { deletedPath: folder, scope: target.scope };
		}

		await rm(target.filePath, { force: true });
		return { deletedPath: target.filePath, scope: target.scope };
	}

	/**
	 * Export any template (built-in, AI-created, or imported) as a standalone Microsoft Office .potx file.
	 */
	async exportPotx(id: string, outputPath: string): Promise<{ outputPath: string; byteLength: number; record: StoredTemplateRecord }> {
		const { buffer, record } = await this.getPotxBuffer(id);
		const resolvedOut = resolveToolPath(this.cwd, outputPath.endsWith(".potx") ? outputPath : `${outputPath}.potx`);
		await mkdir(dirname(resolvedOut), { recursive: true });
		await writeFile(resolvedOut, buffer);
		return { outputPath: resolvedOut, byteLength: buffer.byteLength, record };
	}

	async exportJson(id: string): Promise<string> {
		const record = await this.get(id);
		if (!record) throw new Error(`找不到模板 "${id}"。`);
		return JSON.stringify(record.template, null, 2);
	}

	async importJson(
		jsonString: string,
		options?: { scope?: "global" | "project"; idOverride?: string },
	): Promise<SaveTemplateResult> {
		let parsed: Partial<PptTemplate>;
		try {
			parsed = JSON.parse(jsonString) as Partial<PptTemplate>;
		} catch (err) {
			throw new Error(`模板 JSON 解析失败: ${err instanceof Error ? err.message : String(err)}`);
		}
		const hydrated = this.hydrateTemplate(parsed);
		if (options?.idOverride) hydrated.id = slugifyTemplateId(options.idOverride);
		hydrated.updatedAt = new Date().toISOString();

		const { palette, adjustments } = buildHarmoniousPalette(hydrated.palette, hydrated.palette, true);
		hydrated.palette = palette;

		const potxBuffer = await buildPotxBuffer(hydrated);
		const parsedOffice = await parseOfficeTemplateBuffer(potxBuffer, {
			sourceKind: "generated-potx",
			potxFileName: "template.potx",
		});
		hydrated.office = parsedOffice.office;

		const record = await this.persistTemplateWithPotx(hydrated, potxBuffer, options?.scope ?? "global");
		return { record, paletteAdjustments: adjustments };
	}

	private async persistTemplateWithPotx(
		template: PptTemplate,
		potxBuffer: Buffer,
		scope: "global" | "project",
	): Promise<StoredTemplateRecord> {
		const targetDir = join(this.getScopeDir(scope), template.id);
		const manifestPath = join(targetDir, "manifest.json");
		const potxPath = join(targetDir, "template.potx");
		await mkdir(targetDir, { recursive: true });
		await writeFile(potxPath, potxBuffer);
		await writeFile(manifestPath, `${JSON.stringify(template, null, 2)}\n`, "utf8");
		return {
			template,
			scope,
			filePath: manifestPath,
			potxPath,
		};
	}
}

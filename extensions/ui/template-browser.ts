import type { Theme } from "@earendil-works/pi-coding-agent";
import { matchesKey, truncateToWidth } from "@earendil-works/pi-tui";
import type { StoredTemplateRecord } from "../../src/types.ts";
import { ansiColorSwatch } from "../../src/utils/color.ts";

export type TemplateBrowserAction =
	| { type: "cancel" }
	| { type: "activate"; templateId: string }
	| { type: "preview"; templateId: string }
	| { type: "export"; templateId: string }
	| { type: "delete"; templateId: string };

export class TemplateBrowserComponent {
	private readonly records: StoredTemplateRecord[];
	private readonly activeTemplateId: string;
	private readonly theme: Theme;
	private readonly onDone: (action: TemplateBrowserAction) => void;
	private selectedIndex: number;
	private cachedWidth?: number;
	private cachedLines?: string[];

	constructor(
		records: StoredTemplateRecord[],
		activeTemplateId: string,
		theme: Theme,
		onDone: (action: TemplateBrowserAction) => void,
	) {
		this.records = records;
		this.activeTemplateId = activeTemplateId;
		this.theme = theme;
		this.onDone = onDone;
		const idx = records.findIndex((r) => r.template.id === activeTemplateId);
		this.selectedIndex = idx >= 0 ? idx : 0;
	}

	handleInput(data: string): void {
		if (matchesKey(data, "escape") || matchesKey(data, "ctrl+c") || data === "q" || data === "Q") {
			this.onDone({ type: "cancel" });
			return;
		}
		if (this.records.length === 0) return;

		if (matchesKey(data, "up") || data === "k") {
			this.selectedIndex = (this.selectedIndex - 1 + this.records.length) % this.records.length;
			this.invalidate();
			return;
		}
		if (matchesKey(data, "down") || data === "j") {
			this.selectedIndex = (this.selectedIndex + 1) % this.records.length;
			this.invalidate();
			return;
		}
		const current = this.records[this.selectedIndex];
		if (!current) return;

		if (matchesKey(data, "return")) {
			this.onDone({ type: "activate", templateId: current.template.id });
			return;
		}
		if (data === "p" || data === "P") {
			this.onDone({ type: "preview", templateId: current.template.id });
			return;
		}
		if (data === "e" || data === "E") {
			this.onDone({ type: "export", templateId: current.template.id });
			return;
		}
		if (data === "d" || data === "D") {
			this.onDone({ type: "delete", templateId: current.template.id });
		}
	}

	render(width: number): string[] {
		if (this.cachedLines && this.cachedWidth === width) {
			return this.cachedLines;
		}

		const th = this.theme;
		const lines: string[] = [];
		const sep = th.fg("borderMuted", "─".repeat(Math.max(10, width - 2)));

		lines.push("");
		const title = ` ${th.bold(th.fg("accent", "PPT Studio · 模板库"))} (${this.records.length} 套可用) `;
		lines.push(truncateToWidth(`${th.fg("borderMuted", "──")}${title}${th.fg("borderMuted", "─".repeat(Math.max(0, width - 34)))}`, width));
		lines.push("");

		if (this.records.length === 0) {
			lines.push(truncateToWidth(`  ${th.fg("dim", "当前暂无可用模板。")}`, width));
		} else {
			for (let i = 0; i < this.records.length; i++) {
				const rec = this.records[i];
				const tpl = rec.template;
				const selected = i === this.selectedIndex;
				const isActive = tpl.id === this.activeTemplateId;

				const pointer = selected ? th.fg("accent", "▸") : " ";
				const scopeBadge =
					rec.scope === "project"
						? th.fg("warning", "[项目]")
						: rec.scope === "global"
							? th.fg("success", "[全局]")
							: th.fg("dim", "[内置]");

				const swatches = [
					ansiColorSwatch(tpl.palette.background, "██"),
					ansiColorSwatch(tpl.palette.primary, "██"),
					ansiColorSwatch(tpl.palette.secondary, "██"),
					ansiColorSwatch(tpl.palette.accent, "██"),
				].join("");

				const activeMark = isActive ? th.fg("success", " ★当前") : "";
				const nameText = selected ? th.bold(th.fg("accent", tpl.name)) : th.fg("text", tpl.name);
				const idText = th.fg("dim", `(${tpl.id})`);
				const officeTag =
					tpl.office?.sourceKind === "imported-office"
						? th.fg("accent", " [外部POTX]")
						: th.fg("dim", ` [${tpl.office?.layoutCount ?? 8}版式]`);
				const modeText = th.fg("muted", tpl.palette.mode === "dark" ? "暗色" : "浅色");

				lines.push(truncateToWidth(` ${pointer} ${scopeBadge} ${swatches} ${nameText} ${idText}${officeTag} · ${modeText}${activeMark}`, width));
			}

			const current = this.records[this.selectedIndex];
			if (current) {
				const t = current.template;
				lines.push("");
				lines.push(truncateToWidth(` ${sep}`, width));
				lines.push(
					truncateToWidth(
						`  ${th.bold(th.fg("text", t.name))}  ${th.fg("accent", t.id)}  ${th.fg("muted", `v${t.version} · ${t.canvas.ratio}`)}`,
						width,
					),
				);
				lines.push(truncateToWidth(`  ${th.fg("muted", t.description)}`, width));
				lines.push(
					truncateToWidth(
						`  ${th.fg("dim", "配色:")} 主 #${t.palette.primary} · 辅 #${t.palette.secondary} · 强调 #${t.palette.accent} · 底 #${t.palette.background}`,
						width,
					),
				);
				lines.push(
					truncateToWidth(
						`  ${th.fg("dim", "风格:")} motif=${t.visual.motif} | cover=${t.visual.coverStyle} | card=${t.visual.cardStyle} | 字体=${t.typography.headingFont}`,
						width,
					),
				);
				lines.push(
					truncateToWidth(
						`  ${th.fg("dim", "适用:")} ${t.designGuidance.idealFor.join(" / ")}`,
						width,
					),
				);
				if (current.potxPath) {
					lines.push(truncateToWidth(`  ${th.fg("dim", "Office 模板:")} ${current.potxPath}`, width));
				} else if (current.filePath) {
					lines.push(truncateToWidth(`  ${th.fg("dim", "路径:")} ${current.filePath}`, width));
				}
			}
		}

		lines.push("");
		lines.push(
			truncateToWidth(
				`  ${th.fg("accent", "↑/↓")} 选择 · ${th.fg("accent", "Enter")} 激活 · ${th.fg("accent", "P")} 样片预览 · ${th.fg("accent", "E")} 导出.potx · ${th.fg("accent", "D")} 删除 · ${th.fg("accent", "Esc")} 关闭`,
				width,
			),
		);
		lines.push("");

		this.cachedWidth = width;
		this.cachedLines = lines;
		return lines;
	}

	invalidate(): void {
		this.cachedWidth = undefined;
		this.cachedLines = undefined;
	}
}

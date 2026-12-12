import PptxGenJSModule from "pptxgenjs";
import type PptxGenJSNamespace from "pptxgenjs";

export type PptxPresentation = InstanceType<typeof PptxGenJSNamespace.default>;
export type PptxSlide = ReturnType<PptxPresentation["addSlide"]>;
export type PptxShadowProps = PptxGenJSNamespace.default.ShadowProps;
export type PptxChartName = PptxGenJSNamespace.default.CHART_NAME;
export type PptxChartOpts = PptxGenJSNamespace.default.IChartOpts;
export type PptxTableRow = PptxGenJSNamespace.default.TableRow;
export type PptxTableCell = PptxGenJSNamespace.default.TableCell;

/**
 * Safely instantiate PptxGenJS across native Node ESM, jiti (Pi loader), and CJS interop.
 */
export function createPptxPresentation(): PptxPresentation {
	const mod = PptxGenJSModule as unknown as
		| (new () => PptxPresentation)
		| { default?: new () => PptxPresentation };
	const Ctor = typeof mod === "function" ? mod : mod.default;
	if (!Ctor) {
		throw new Error("Unable to resolve PptxGenJS constructor.");
	}
	return new Ctor();
}

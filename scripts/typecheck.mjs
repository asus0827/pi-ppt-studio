import { execFileSync } from "node:child_process";
import { existsSync, rmSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";

const root = resolve(import.meta.dirname, "..");

function findGlobalNpmRoot() {
	try {
		if (process.platform === "win32") {
			return execFileSync("cmd.exe", ["/c", "npm", "root", "-g"], { encoding: "utf8" }).trim();
		}
		return execFileSync("npm", ["root", "-g"], { encoding: "utf8" }).trim();
	} catch {
		return "";
	}
}

const globalRoot = findGlobalNpmRoot();
const piRoot = join(globalRoot, "@earendil-works", "pi-coding-agent");
const hasPiTypes = existsSync(join(piRoot, "dist", "index.d.ts"));
const tscJs = join(root, "node_modules", "typescript", "bin", "tsc");

if (hasPiTypes) {
	const tmpConfig = join(root, ".tsconfig.check.tmp.json");
	const config = {
		extends: "./tsconfig.json",
		compilerOptions: {
			paths: {
				"@earendil-works/pi-coding-agent": [join(piRoot, "dist", "index.d.ts")],
				"@earendil-works/pi-ai": [join(piRoot, "node_modules", "@earendil-works", "pi-ai", "dist", "index.d.ts")],
				"@earendil-works/pi-tui": [join(piRoot, "node_modules", "@earendil-works", "pi-tui", "dist", "index.d.ts")],
				typebox: [join(piRoot, "node_modules", "typebox", "build", "index.d.mts")],
			},
		},
		include: ["src/**/*.ts", "extensions/**/*.ts", "tests/**/*.ts", "scripts/**/*.ts"],
	};

	writeFileSync(tmpConfig, JSON.stringify(config, null, 2), "utf8");
	try {
		execFileSync(process.execPath, [tscJs, "-p", tmpConfig, "--noEmit"], {
			stdio: "inherit",
			cwd: root,
		});
		console.log("Typecheck passed (src + extensions + tests + scripts).");
	} finally {
		rmSync(tmpConfig, { force: true });
	}
} else {
	execFileSync(process.execPath, [tscJs, "-p", join(root, "tsconfig.json"), "--noEmit"], {
		stdio: "inherit",
		cwd: root,
	});
	console.log("Typecheck passed (src + tests + scripts; global Pi types not detected).");
}

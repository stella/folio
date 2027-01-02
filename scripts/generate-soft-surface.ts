#!/usr/bin/env bun
/**
 * Generate floating toolbar surface defaults from the vendored `@stll/ui`
 * stylesheets (`vendor/stll-ui/{soft-surface.css,shadows.css}`) and verify
 * both source checksums and generated output offline.
 *
 * Usage:
 *   bun scripts/generate-soft-surface.ts check
 *   bun scripts/generate-soft-surface.ts write
 *   bun scripts/generate-soft-surface.ts refresh <version>
 */

import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

import { HORIZONTAL_RULER_HEIGHT_PX } from "../packages/core/src/utils/rulerControl";

const ROOT = path.resolve(import.meta.dirname, "..");
const VENDOR_DIR = path.join(ROOT, "vendor/stll-ui");
const MANIFEST_PATH = path.join(VENDOR_DIR, "manifest.json");
const TARGET_CSS = path.join(
  ROOT,
  "packages/core/src/styles/toolbar-overlay.css",
);

const BEGIN_MARKER =
  "/* BEGIN GENERATED SOFT SURFACE TOKENS — do not edit; run `bun run generate:soft-surface` */";
const END_MARKER = "/* END GENERATED SOFT SURFACE TOKENS */";

type VendorManifest = {
  package: string;
  version: string;
  license: string;
  notice: string;
  tarballIntegrity: string;
  files: Record<string, { sourcePath: string; sha256: string }>;
};

const sha256Hex = (data: Buffer | string): string =>
  createHash("sha256").update(data).digest("hex");

const sha512Sri = (data: Buffer): string =>
  `sha512-${createHash("sha512").update(data).digest("base64")}`;

const extractBlock = (css: string, headerPattern: RegExp): string => {
  const match = headerPattern.exec(css);
  if (!match) {
    throw new Error(`Missing expected CSS block: ${String(headerPattern)}`);
  }
  const openBrace = css.indexOf("{", match.index + match[0].length - 1);
  if (openBrace < 0)
    throw new Error(`Missing opening brace for ${String(headerPattern)}`);
  let depth = 0;
  for (let i = openBrace; i < css.length; i += 1) {
    const ch = css[i];
    if (ch === "{") depth += 1;
    else if (ch === "}") {
      depth -= 1;
      if (depth === 0) return css.slice(openBrace + 1, i);
    }
  }
  throw new Error(`Unclosed CSS block: ${String(headerPattern)}`);
};

const extractVar = (block: string, name: string): string => {
  const re = new RegExp(
    `${name.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}\\s*:\\s*([^;]+);`,
    "u",
  );
  const match = re.exec(block);
  if (!match?.[1]) {
    throw new Error(`Missing CSS custom property ${name}`);
  }
  return match[1].replace(/\s+/gu, " ").trim();
};

const resolveShadowValue = (raw: string): string =>
  raw.replace(
    /color-mix\(\s*in srgb,\s*var\(--color-black\)\s*(\d+(?:\.\d+)?)%,\s*transparent\s*\)/gu,
    (_m, pct: string) => `rgb(0 0 0 / ${String(Number(pct) / 100)})`,
  );

const parseTokens = (softCss: string, shadowsCss: string) => {
  const layerBlock = extractBlock(softCss, /@layer components\s*\{/u);
  const baseRoot = extractBlock(layerBlock, /:root\s*\{/u);
  const supportsBlock = extractBlock(
    layerBlock,
    /@supports\s*\([^)]*backdrop-filter[\s\S]*?\{/u,
  );
  const supportsRoot = extractBlock(supportsBlock, /:root\s*\{/u);
  const supportsDark = extractBlock(supportsBlock, /\.dark\s*\{/u);
  const solidMedia = extractBlock(
    layerBlock,
    /@media print,\s*\(prefers-reduced-transparency:\s*reduce\)\s*\{/u,
  );
  const solidRule = extractBlock(solidMedia, /:root,\s*\.dark\s*\{/u);

  const shadowsBase = extractBlock(shadowsCss, /@layer base\s*\{/u);
  const shadowsRoot = extractBlock(shadowsBase, /:root\s*\{/u);
  const shadowsDark = extractBlock(shadowsBase, /\.dark\s*\{/u);

  return {
    base: {
      blur: extractVar(baseRoot, "--soft-surface-blur"),
      saturation: extractVar(baseRoot, "--soft-surface-saturation"),
      tint: extractVar(baseRoot, "--soft-surface-tint"),
      edge: extractVar(baseRoot, "--soft-surface-edge"),
      fade: extractVar(baseRoot, "--soft-surface-fade"),
      veilTint: extractVar(baseRoot, "--soft-veil-tint"),
      shadowLight: resolveShadowValue(
        extractVar(shadowsRoot, "--elevation-float"),
      ),
      shadowDark: resolveShadowValue(
        extractVar(shadowsDark, "--elevation-float"),
      ),
    },
    supports: {
      blur: extractVar(supportsRoot, "--soft-surface-blur"),
      saturation: extractVar(supportsRoot, "--soft-surface-saturation"),
      tint: extractVar(supportsRoot, "--soft-surface-tint"),
      edge: extractVar(supportsRoot, "--soft-surface-edge"),
      fade: extractVar(supportsRoot, "--soft-surface-fade"),
      veilTint: extractVar(supportsRoot, "--soft-veil-tint"),
      darkTint: extractVar(supportsDark, "--soft-surface-tint"),
      darkEdge: extractVar(supportsDark, "--soft-surface-edge"),
    },
    solid: {
      blur: extractVar(solidRule, "--soft-surface-blur"),
      saturation: extractVar(solidRule, "--soft-surface-saturation"),
      tint: extractVar(solidRule, "--soft-surface-tint"),
      edge: extractVar(solidRule, "--soft-surface-edge"),
      fade: extractVar(solidRule, "--soft-surface-fade"),
      veilTint: extractVar(solidRule, "--soft-veil-tint"),
    },
  };
};

/** One shadow a line, as the formatter keeps the stylesheet. */
const renderShadow = (layers: string): string =>
  ["--soft-surface-shadow", ...layers.split(", ")]
    .map((part) => `\n    ${part}`)
    .join(",");

const renderGeneratedSection = (
  manifest: VendorManifest,
  tokens: ReturnType<typeof parseTokens>,
): string => `${BEGIN_MARKER}
/* Source: ${manifest.package}@${manifest.version} (${manifest.license}) — ${manifest.notice} */
.folio-toolbar-overlay-host {
  --folio-toolbar-ruler: ${HORIZONTAL_RULER_HEIGHT_PX}px;
}

.folio-toolbar-overlay,
.folio-toolbar-overlay-host,
.folio-toolbar-overlay-host .folio-ruler-shell {
  --folio-toolbar-blur: var(--soft-surface-blur, ${tokens.base.blur});
  --folio-toolbar-saturation: var(--soft-surface-saturation, ${tokens.base.saturation});
  --folio-toolbar-tint: var(--soft-surface-tint, ${tokens.base.tint});
  --folio-toolbar-edge: var(--soft-surface-edge, ${tokens.base.edge});
  --folio-toolbar-fade: var(--soft-surface-fade, ${tokens.base.fade});
  --folio-toolbar-veil-tint: var(--soft-veil-tint, ${tokens.base.veilTint});
  --folio-toolbar-shadow: var(${renderShadow(tokens.base.shadowLight)}
  );
}

.dark .folio-toolbar-overlay,
.dark .folio-toolbar-overlay-host .folio-ruler-shell {
  --folio-toolbar-shadow: var(${renderShadow(tokens.base.shadowDark)}
  );
}

@supports (
  (backdrop-filter: blur(1px)) or (-webkit-backdrop-filter: blur(1px))
) {
  .folio-toolbar-overlay,
  .folio-toolbar-overlay-host {
    --folio-toolbar-blur: var(--soft-surface-blur, ${tokens.supports.blur});
    --folio-toolbar-saturation: var(--soft-surface-saturation, ${tokens.supports.saturation});
    --folio-toolbar-tint: var(--soft-surface-tint, ${tokens.supports.tint});
    --folio-toolbar-edge: var(--soft-surface-edge, ${tokens.supports.edge});
    --folio-toolbar-fade: var(--soft-surface-fade, ${tokens.supports.fade});
    --folio-toolbar-veil-tint: var(--soft-veil-tint, ${tokens.supports.veilTint});
  }

  .dark .folio-toolbar-overlay {
    --folio-toolbar-tint: var(--soft-surface-tint, ${tokens.supports.darkTint});
    --folio-toolbar-edge: var(--soft-surface-edge, ${tokens.supports.darkEdge});
  }
}

@media print, (prefers-reduced-transparency: reduce), (prefers-contrast: more) {
  .folio-toolbar-overlay,
  .folio-toolbar-overlay-host,
  .dark .folio-toolbar-overlay {
    --folio-toolbar-blur: ${tokens.solid.blur};
    --folio-toolbar-saturation: ${tokens.solid.saturation};
    --folio-toolbar-tint: ${tokens.solid.tint};
    --folio-toolbar-edge: ${tokens.solid.edge};
    --folio-toolbar-fade: ${tokens.solid.fade};
    --folio-toolbar-veil-tint: ${tokens.solid.veilTint};
  }
}
${END_MARKER}`;

const spliceGenerated = (current: string, generated: string): string => {
  const start = current.indexOf(BEGIN_MARKER);
  const end = current.indexOf(END_MARKER);
  if (start < 0 || end < 0 || end < start) {
    throw new Error(
      `Missing generated markers in ${path.relative(ROOT, TARGET_CSS)}`,
    );
  }
  return `${current.slice(0, start)}${generated}${current.slice(end + END_MARKER.length)}`;
};

const assertNoHandWrittenLiterals = (css: string): void => {
  const start = css.indexOf(BEGIN_MARKER);
  const end = css.indexOf(END_MARKER);
  const outside = `${css.slice(0, start)}\n${css.slice(end + END_MARKER.length)}`;
  const forbidden: Array<[RegExp, string]> = [
    [
      /--folio-toolbar-(?:blur|saturation|tint|edge|fade|veil-tint)\s*:/u,
      "hand-written toolbar blur/tint token outside generated block",
    ],
    [
      /--folio-toolbar-shadow\s*:(?!\s*none\s*;)/u,
      "hand-written toolbar shadow literal outside generated block",
    ],
    [
      /backdrop-filter\s*:\s*[^;]*(?:\d+px|\d+%)/u,
      "hand-written backdrop-filter literal outside generated block",
    ],
  ];
  for (const [pattern, reason] of forbidden) {
    if (pattern.test(outside)) {
      throw new Error(`${path.relative(ROOT, TARGET_CSS)}: ${reason}`);
    }
  }
};

const verifyManifestAndRead = (): {
  manifest: VendorManifest;
  softCss: string;
  shadowsCss: string;
} => {
  const manifest = JSON.parse(
    readFileSync(MANIFEST_PATH, "utf8"),
  ) as VendorManifest;
  const contents: Record<string, string> = {};
  for (const [filename, meta] of Object.entries(manifest.files)) {
    const filePath = path.join(VENDOR_DIR, filename);
    const bytes = readFileSync(filePath);
    const actual = sha256Hex(bytes);
    if (actual !== meta.sha256) {
      throw new Error(
        `Checksum mismatch for vendor/stll-ui/${filename}: expected ${meta.sha256}, got ${actual}`,
      );
    }
    contents[filename] = bytes.toString("utf8");
  }
  const softCss = contents["soft-surface.css"];
  const shadowsCss = contents["shadows.css"];
  if (!softCss || !shadowsCss) {
    throw new Error(
      "vendor/stll-ui/manifest.json must list soft-surface.css and shadows.css",
    );
  }
  return { manifest, softCss, shadowsCss };
};

const refreshFromRegistry = async (version: string): Promise<void> => {
  if (!/^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/u.test(version)) {
    throw new Error(`Invalid @stll/ui version: "${version}"`);
  }
  const metaRes = await fetch(`https://registry.npmjs.org/@stll/ui/${version}`);
  if (!metaRes.ok) {
    throw new Error(
      `Failed to fetch @stll/ui@${version} metadata: HTTP ${String(metaRes.status)}`,
    );
  }
  const meta = (await metaRes.json()) as {
    license?: string;
    dist?: { tarball?: string; integrity?: string };
  };
  const tarballUrl = meta.dist?.tarball;
  const expectedIntegrity = meta.dist?.integrity;
  if (!tarballUrl || !expectedIntegrity) {
    throw new Error(
      `Missing dist.tarball or dist.integrity for @stll/ui@${version}`,
    );
  }
  const tgzRes = await fetch(tarballUrl);
  if (!tgzRes.ok) {
    throw new Error(
      `Failed to download ${tarballUrl}: HTTP ${String(tgzRes.status)}`,
    );
  }
  const tgzBytes = Buffer.from(await tgzRes.arrayBuffer());
  const actualIntegrity = sha512Sri(tgzBytes);
  if (actualIntegrity !== expectedIntegrity) {
    throw new Error(
      `Tarball integrity mismatch for @stll/ui@${version}: expected ${expectedIntegrity}, got ${actualIntegrity}`,
    );
  }
  const extract = (entry: string): Buffer => {
    const out = spawnSync("tar", ["-xOz", entry], { input: tgzBytes });
    if (out.status !== 0) {
      throw new Error(
        `Failed to extract ${entry} from tarball: ${out.stderr.toString("utf8")}`,
      );
    }
    return out.stdout;
  };
  const softBytes = extract("package/dist/styles/soft-surface.css");
  const shadowsBytes = extract("package/dist/styles/shadows.css");
  mkdirSync(VENDOR_DIR, { recursive: true });
  writeFileSync(path.join(VENDOR_DIR, "soft-surface.css"), softBytes);
  writeFileSync(path.join(VENDOR_DIR, "shadows.css"), shadowsBytes);
  const manifest: VendorManifest = {
    package: "@stll/ui",
    version,
    license: meta.license ?? "Apache-2.0",
    notice: "Vendored from @stll/ui under the Apache-2.0 License.",
    tarballIntegrity: expectedIntegrity,
    files: {
      "soft-surface.css": {
        sourcePath: "dist/styles/soft-surface.css",
        sha256: sha256Hex(softBytes),
      },
      "shadows.css": {
        sourcePath: "dist/styles/shadows.css",
        sha256: sha256Hex(shadowsBytes),
      },
    },
  };
  writeFileSync(MANIFEST_PATH, `${JSON.stringify(manifest, null, 2)}\n`);
};

const mode = process.argv[2] ?? "check";
if (mode === "refresh") {
  const version = process.argv[3];
  if (!version) {
    console.error(
      "Usage: bun scripts/generate-soft-surface.ts refresh <version>",
    );
    process.exit(1);
  }
  await refreshFromRegistry(version);
  const { manifest, softCss, shadowsCss } = verifyManifestAndRead();
  const next = spliceGenerated(
    readFileSync(TARGET_CSS, "utf8"),
    renderGeneratedSection(manifest, parseTokens(softCss, shadowsCss)),
  );
  assertNoHandWrittenLiterals(next);
  writeFileSync(TARGET_CSS, next);
  console.log(
    `Refreshed vendor/stll-ui from @stll/ui@${manifest.version} and updated toolbar-overlay.css`,
  );
} else if (mode === "write") {
  const { manifest, softCss, shadowsCss } = verifyManifestAndRead();
  const next = spliceGenerated(
    readFileSync(TARGET_CSS, "utf8"),
    renderGeneratedSection(manifest, parseTokens(softCss, shadowsCss)),
  );
  assertNoHandWrittenLiterals(next);
  writeFileSync(TARGET_CSS, next);
  console.log(
    `Generated soft-surface tokens from @stll/ui@${manifest.version}`,
  );
} else if (mode === "check") {
  const { manifest, softCss, shadowsCss } = verifyManifestAndRead();
  const current = readFileSync(TARGET_CSS, "utf8");
  assertNoHandWrittenLiterals(current);
  const expected = spliceGenerated(
    current,
    renderGeneratedSection(manifest, parseTokens(softCss, shadowsCss)),
  );
  if (current !== expected) {
    console.error(
      "packages/core/src/styles/toolbar-overlay.css is out of date with vendor/stll-ui; run `bun run generate:soft-surface`.",
    );
    process.exit(1);
  }
  console.log(
    `Soft-surface tokens are up to date (@stll/ui@${manifest.version})`,
  );
} else {
  console.error(
    `Unknown mode "${mode}". Use check, write, or refresh <version>.`,
  );
  process.exit(1);
}

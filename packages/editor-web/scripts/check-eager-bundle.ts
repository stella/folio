// Measure the static JavaScript closure of the public mount API for each adapter.
// The adapters use their built entry points. Workspace dependencies resolve to
// source so esbuild can attribute docx-core operation bytes to their modules.

import { build, type Metafile } from "esbuild";
import path from "node:path";
import { gzipSync } from "node:zlib";

import { messages as english } from "@stll/folio-core/i18n/messages/en";
import { FOLIO_LOCALES } from "@stll/folio-core/i18n/messages/locales";

const catalogDir = "packages/core/src/i18n/messages";
const catalogAssetDir = "packages/core/assets/i18n";

const root = path.resolve(import.meta.dir, "../../..");
const ADAPTERS = ["react", "vue"] as const;
type Adapter = (typeof ADAPTERS)[number];
type Metrics = { minified: number; gzip: number; docxOps: number };

const BUDGETS = {
  // Main measures about React 3,856/1,212/762 kB and Vue 3,550/1,108/762 kB
  // (minified/gzip/ops). While tracked-change work is landing, the ceilings
  // keep about 25/8/20 kB of room so a change needs no edit here; they are
  // ratcheted down to measured plus a small margin once a week. Raise one
  // only when CI exceeds it, with the reason and delta.
  // Preserve range-boundary order during table run-in (+161 B React, +106 B Vue).
  // Preserve marker placement during review (+369 B of eager ops per adapter on the queue tree).
  // Preserve source edges past released markers (+99 B of eager ops per adapter with split formatting).
  // Preserve closed ends on rejoined inline controls (+124 B of eager ops per adapter).
  // Combined marker, range and replacement fixes (+1,036 B of eager ops per adapter).
  // Preserve closed ends through nested folds (+326 B of eager ops per adapter).
  // Keep pending decisions through independent edits (+1,290 B of eager ops per adapter).
  // Preserve generated heading spacing metadata (+67 B minified per adapter).
  // Keep comparison cell insertions in their cells (+520 B minified per adapter; +180 B React, +100 B Vue gzip).
  // Keep table dividers in tracked deletion runs (+16 B React gzip).
  // Preserve selective save state when forking (+362 B minified per adapter).
  // Preserve boundaries through nested review (+3,968 B React and +3,961 B Vue eager ops).
  // Keep text beside field characters when parsing, hidden where an enclosing field code hides it (+1,060 B minified, +400 B gzip per adapter).
  // Carry paragraph sources inside content controls (+20 B React, +28 B Vue minified).
  // Keep vertical merges through row reviews (+1,051 B minified per adapter, +336 B React and +300 B Vue gzip, +912 B React and +913 B Vue eager ops).
  // One signature column per party with its signatories, laid out by docx-core's shared `signatureCellLines` (+683 B React and +684 B Vue minified; +318 B React and +282 B Vue gzip).
  // Drop text box slots of replaced blocks from the paragraph index (+39 B minified; +9 B React, +6 B Vue gzip).
  // Restore selections beside inline controls exactly (+706 B minified per adapter; +196 B React, +201 B Vue gzip).
  // Judge locks when an edit is made, not again on undo or redo (+42 B minified per adapter; +9 B Vue gzip).
  // Keep VML text boxes of every shape (+294 B React, +283 B Vue minified; +130 B React, +113 B Vue gzip).
  // Own suggested comments by the story they anchor in (+21 B React, +23 B Vue minified; +15 B React, +46 B Vue gzip; +21 B eager ops).
  // Record joined properties on pending property changes (+278 B React, +286 B Vue minified; +105 B React, +55 B Vue gzip; +204 B React, +205 B Vue eager ops).
  // Restore +25/+8/+20 kB landing headroom while the fuzz-fix wave lands (ratcheted weekly per #3825).
  // Break vertically merged rows across pages as one band (+1,566 B React, +1,485 B Vue minified; +732 B React, +542 B Vue gzip).
  // Keep row rules and footnotes in split merged rows (+1,511 B React, +1,564 B Vue minified; +698 B React, +657 B Vue gzip).
  // Hold a header or footer to half the page height (+836 B minified per adapter; +281 B React, +294 B Vue gzip).
  // Restore the +8 kB Vue gzip landing headroom while the fuzz-fix wave lands (ratcheted weekly per #3825).
  // Review-order fixes for recorded fuzz runs (+2,000 B eager ops per adapter).
  // Hand kept markers to a later closed join in every review order (+1,000 B eager ops per adapter).
  // Restore the +8 kB Vue gzip landing headroom again; React gzip still has room (ratcheted weekly per #3825).
  // Place markers kept between pieces of an accepted deletion in the record it joins (+1,500 B eager ops per adapter).
  // Keep markers made inside a control split across a paragraph mark in that control (+1,500 B eager ops per adapter).
  // Edit an author's own pending insertion in place (+1,859 B React, +1,832 B Vue eager ops).
  // Account for measured gated hints, page furniture layers, and hanging punctuation (+4,683 B Vue minified).
  // Land each block a batch puts in one gap as one at a time does (+719 B Vue minified).
  // Join past tables pending deletion when a final deletion is accepted (+2,757 B Vue minified; +1,644 B React, +1,643 B Vue eager ops).
  // Place replacements after closing annotations (+306 B Vue minified).
  // Read a deleted paragraph's join as the batch's earlier blocks end it (+350 B Vue minified).
  // Headroom for the queued review-resolution fixes (+8,000 B minified, +2,000 B gzip, +6,000 B eager ops per adapter).
  // Pass revision decisions over splits and joins of other paragraphs (+108 B Vue minified; +8 B Vue gzip; +108 B eager ops per adapter).
  // Reserve a paragraph-relative text box's wrap from its anchor paragraph (+577 B Vue minified; +158 B Vue gzip).
  // Validate numbering indentation provenance (+68 B eager ops per adapter).
  // Clear anchored text box spacing at a page transition (+1,300 B Vue minified; +420 B Vue gzip).
  // Give a rejected split back the original paragraph's properties (+12 B eager ops per adapter, +3 B Vue minified; React stays within its budget).
  // Five queued review-resolution fixes measured together (+1,122 B React, +1,111 B Vue eager ops; +1,080 B Vue minified; +279 B Vue gzip).
  // Order an insertion moved past a deleted paragraph where it was placed (+61 B Vue minified).
  // Seven more queued tracked-edit fixes, measured together with the one above on main (+178 B eager ops per adapter; +781 B Vue minified; +344 B Vue gzip).
  // Keep markers a removed insertion floats within its own join's depth (+46 B eager ops per adapter; +46 B Vue minified).
  // Reject C0/DEL in external URLs, normalize backslash ZIP entry separators, and preserve unreadable optional customXml/docProps parts (+1,235 B Vue minified, +448 B Vue gzip).
  // Isolate failed font faces and order script fallbacks (+1,000 B Vue minified, +500 B Vue gzip).
  // Paragraph line-edge formatting, symbol-font space quads, and border-group shading/between layout (+3,110 B Vue minified; +1,057 B Vue gzip).
  // Per-member w:vMerge borders, continued exact-row height, and side-rule alignment (+6,532 B Vue minified, +2,598 B Vue gzip).
  // Tracked content-control boundary handling and list toggle ergonomics (+10,097 B Vue minified; +3,650 B Vue gzip; +1,357 B React, +1,343 B Vue eager ops).
  // Preserve range-marker ownership across closed joins and queued docx-core ops fixes (+500 B eager ops per adapter).
  // Track current paragraphLength for insertContent sequencing effects (+900 B eager ops per adapter).
  // Track handedSide on deferred seam joins (+200 B eager ops per adapter).
  // Refuse concurrent table restructures and unnamed-block comment ops (+400 B eager ops per adapter).
  // Measure equation structure, fit table columns, and resolve running fields
  // (measured +4,502 B minified and +2,144 B gzip in Vue with review follow-up).
  // Five tracked-edit and bookmark fixes measured together (+1,800 B React, +2,000 B Vue eager ops; +2,800 B Vue minified; +800 B Vue gzip).
  // Ratchet React down to measured plus the 25/8 kB landing headroom (-128,011 B minified, -37,383 B gzip).
  // Keep a section break through a batch deletion (+82 B eager ops per adapter; +1,700 B minified, +491 B gzip in Vue).
  // Keep an insertion's join beside a rejected one (+151 B eager ops per adapter; +151 B minified, +40 B gzip in Vue).
  // Keep range boundaries beside a pending deletion in every review order (+476 B eager ops per adapter; +476 B minified, +158 B gzip in Vue).
  // Keep selections outside a field's result (+1,319 B minified, +548 B gzip in Vue).
  // Place blocks beside a paragraph with a text box (+800 B minified, +300 B gzip in Vue).
  // Find the block beside a gap past text boxes everywhere (+100 B gzip in Vue).
  // Draw EMF and WMF bitmaps, and EMF line paths, clips and outlines (+6,740 B minified, +3,190 B gzip in Vue).
  // Track template slash input and live toggles (+900 B minified and +410 B gzip in Vue).
  // Lend no inserted text type from hidden runs or shown placeholders, measured on main with #4562 and #4564 (+1,500 B minified, +490 B gzip in Vue).
  // Share the paragraph id part reader with saves that omit review history (+100 B gzip in Vue).
  // Keep text clear of tables held to the page after the first page, measured with #4571 and #4581 (+1,900 B minified, +600 B gzip in Vue).
  // Copy the paragraph a pending join ends in (#4586: +351 B minified, +160 B gzip in Vue).
  // Retire the break before deleted tables with the closing one (#4587: +740 B minified, +236 B gzip in Vue).
  // Share the space between header and footer paragraphs (#4590: +251 B minified, +164 B gzip in Vue).
  // Size a list item's first line by its marker too (#4592: +1,336 B minified, +338 B gzip in Vue).
  // Place replacements outside a comment range with no words left (#4594: +814 B eager ops per adapter; +468 B gzip in Vue).
  // Place a click across the whole height of a line (#4592: +108 B minified, +42 B gzip in Vue; both parts +356 B gzip in React), measured on main with #4594.
  // Keep a moved or copied picture's markup under ids of its own (#4603: +2,199 B eager ops per adapter; +1,032 B gzip in React; +2,808 B minified, +939 B gzip in Vue).
  // Space note paragraphs as body ones and keep drawing canvases (#4599: +34 B React gzip, +261 B minified, +78 B gzip in Vue; #4600: +103 B React gzip, +405 B minified, +122 B gzip in Vue).
  react: { minified: 3_826_350, gzip: 1_207_400, docxOps: 852_200 },
  vue: { minified: 3_716_800, gzip: 1_178_250, docxOps: 852_150 },
} as const satisfies Record<Adapter, Metrics>;

const HOST_PEERS = [
  "prosemirror-*",
  "react",
  "react-dom",
  "vue",
  "yjs",
  "y-prosemirror",
  "y-protocols",
];

const eagerOutputs = ({ outputs }: Metafile): Set<string> => {
  const entry = Object.keys(outputs).find(
    (name) => outputs[name]?.entryPoint === "<stdin>",
  );
  if (entry === undefined) throw new Error("Missing consumer entry");
  const eager = new Set<string>();
  const pending = [entry];
  for (const name of pending) {
    if (eager.has(name)) continue;
    const output = outputs[name];
    if (output === undefined) throw new Error(`Missing eager output ${name}`);
    eager.add(name);
    for (const edge of output.imports) {
      if (edge.kind !== "import-statement" || edge.external) continue;
      pending.push(
        Object.hasOwn(outputs, edge.path)
          ? edge.path
          : path.posix.join(path.posix.dirname(name), edge.path),
      );
    }
  }
  return eager;
};

const checkCatalogs = (metafile: Metafile, eager: Set<string>) => {
  const eagerInputs = new Set<string>();
  const allInputs = new Set<string>();
  for (const [name, output] of Object.entries(metafile.outputs)) {
    for (const [source, input] of Object.entries(output.inputs)) {
      if (input.bytesInOutput === 0 || !source.startsWith(`${catalogDir}/`))
        continue;
      allInputs.add(source);
      if (eager.has(name)) eagerInputs.add(source);
    }
  }
  if (allInputs.has(`${catalogDir}/catalogs.gen.ts`))
    throw new Error("The aggregate message catalog is bundled");
  for (const locale of FOLIO_LOCALES) {
    const input = `${catalogDir}/${locale}.gen.ts`;
    const isEnglish = locale === "en";
    if (isEnglish ? !eagerInputs.has(input) : allInputs.has(input))
      throw new Error(`Unexpected bundle placement for the ${locale} catalog`);
  }
};

const checkSingleFileCatalogs = async (adapter: Adapter): Promise<void> => {
  const packageName = `@stll/folio-${adapter}`;
  const result = await build({
    absWorkingDir: root,
    stdin: {
      contents: `
        import { renderAsync } from "${packageName}";
        const input = await fetch("/document.docx").then((response) => response.arrayBuffer());
        await renderAsync(input, document.body, { locale: "en" });
      `,
      resolveDir: root,
    },
    alias: {
      [packageName]: path.join(root, "packages", adapter, "dist/index.js"),
    },
    bundle: true,
    format: "esm",
    platform: "browser",
    target: "es2022",
    minify: true,
    metafile: true,
    write: false,
    outfile: path.join(root, ".cache/editor-eager-budget", `${adapter}.js`),
    external: HOST_PEERS,
    loader: { ".css": "empty" },
  });
  const inputs = new Set(
    Object.values(result.metafile.outputs).flatMap((output) =>
      Object.entries(output.inputs)
        .filter(([, input]) => input.bytesInOutput > 0)
        .map(([source]) => source),
    ),
  );
  const javascript = result.outputFiles
    .filter(({ path: outputPath }) => outputPath.endsWith(".js"))
    .map(({ text }) => text)
    .join("\n");
  const collectStrings = (value: unknown, found: string[]): void => {
    if (typeof value === "string") {
      found.push(value);
      return;
    }
    if (typeof value !== "object" || value === null) return;
    for (const child of Object.values(value)) collectStrings(child, found);
  };
  const englishStrings: string[] = [];
  collectStrings(english, englishStrings);
  const englishSet = new Set(englishStrings);
  for (const locale of FOLIO_LOCALES) {
    if (locale === "en") continue;
    const catalog: unknown = await Bun.file(
      path.join(root, catalogAssetDir, `${locale}.json`),
    ).json();
    const translatedStrings: string[] = [];
    collectStrings(catalog, translatedStrings);
    const marker = translatedStrings.find(
      (value) => value.length >= 8 && !englishSet.has(value),
    );
    if (marker === undefined)
      throw new Error(`The ${locale} catalog has no distinct guard string`);
    if (
      inputs.has(`${catalogDir}/${locale}.gen.ts`) ||
      inputs.has(`${catalogAssetDir}/${locale}.json`) ||
      javascript.includes(marker)
    ) {
      throw new Error(
        `${packageName} single-file bundle carried the ${locale} catalog`,
      );
    }
  }
};

const measure = async (adapter: Adapter): Promise<Metrics> => {
  const packageName = `@stll/folio-${adapter}`;
  const buildResult = await build({
    absWorkingDir: root,
    stdin: {
      contents: `
        import { renderAsync } from "${packageName}";
        const input = await fetch("/document.docx").then((response) => response.arrayBuffer());
        await renderAsync(input, document.body, { locale: "en" });
      `,
      resolveDir: root,
    },
    alias: {
      [packageName]: path.join(root, "packages", adapter, "dist/index.js"),
    },
    bundle: true,
    format: "esm",
    platform: "browser",
    target: "es2022",
    minify: true,
    splitting: true,
    metafile: true,
    write: false,
    outdir: path.join(root, ".cache/editor-eager-budget", adapter),
    external: HOST_PEERS,
    loader: { ".css": "empty" },
  });
  const eager = eagerOutputs(buildResult.metafile);
  checkCatalogs(buildResult.metafile, eager);
  const bytes = new Map(
    buildResult.outputFiles.map((file) => [
      path.relative(root, file.path).split(path.sep).join("/"),
      file.contents,
    ]),
  );
  const metrics = { minified: 0, gzip: 0, docxOps: 0 };
  for (const name of eager) {
    const contents = bytes.get(name);
    const output = buildResult.metafile.outputs[name];
    if (contents === undefined || output === undefined)
      throw new Error(`Missing contents for eager output ${name}`);
    metrics.minified += contents.byteLength;
    metrics.gzip += gzipSync(contents, { level: 9 }).byteLength;
    for (const [source, input] of Object.entries(output.inputs)) {
      if (
        source === "packages/docx-core/src/validate/schemaAttributes.gen.ts" &&
        input.bytesInOutput > 0
      ) {
        throw new Error(
          `${packageName} loaded the package attribute schema eagerly`,
        );
      }
      // Only the clipboard paste sanitizer uses DOMPurify; opening a
      // document must not load it.
      if (source.includes("node_modules/dompurify/") && input.bytesInOutput > 0)
        throw new Error(`${packageName} loaded DOMPurify eagerly`);
      // The default dialogs, menus, popovers and selects load on first use;
      // mounting the editor must not load the primitives they wrap.
      if (source.includes("node_modules/@base-ui/") && input.bytesInOutput > 0)
        throw new Error(
          `${packageName} loaded @base-ui/react eagerly (${source})`,
        );
      if (source.startsWith("packages/docx-core/src/ops/"))
        metrics.docxOps += input.bytesInOutput;
    }
  }
  // Hyphenation patterns are data files and the TIFF decoder loads with its
  // worker, both fetched when a document needs them; no chunk, eager or lazy,
  // may carry either.
  for (const output of Object.values(buildResult.metafile.outputs)) {
    for (const [source, input] of Object.entries(output.inputs)) {
      if (input.bytesInOutput === 0) continue;
      if (source.includes("node_modules/hyphen/patterns/"))
        throw new Error(
          `${packageName} bundled hyphenation patterns (${source})`,
        );
      if (source.includes("node_modules/utif2/"))
        throw new Error(`${packageName} bundled the TIFF decoder (${source})`);
    }
  }
  if (metrics.docxOps === 0)
    throw new Error(`${packageName} did not include docx-core ops`);
  await checkSingleFileCatalogs(adapter);
  return metrics;
};

const measureOnly = process.argv.includes("--measure");
for (const adapter of ADAPTERS) {
  const metrics = await measure(adapter);
  const budget = BUDGETS[adapter];
  console.log(`@stll/folio-${adapter}`);
  console.table({
    "Eager JavaScript, minified": {
      bytes: metrics.minified,
      budget: budget.minified,
    },
    "Eager JavaScript, gzip": { bytes: metrics.gzip, budget: budget.gzip },
    "Eager docx-core ops, minified": {
      bytes: metrics.docxOps,
      budget: budget.docxOps,
    },
  });
  if (
    !measureOnly &&
    (metrics.minified > budget.minified ||
      metrics.gzip > budget.gzip ||
      metrics.docxOps > budget.docxOps)
  )
    process.exitCode = 1;
}

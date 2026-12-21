// Measure the static JavaScript closure of the public mount API for each adapter.
// The adapters use their built entry points. Workspace dependencies resolve to
// source so esbuild can attribute docx-core operation bytes to their modules.

import { build, type BuildOptions, type Metafile } from "esbuild";
import path from "node:path";
import { gzipSync } from "node:zlib";

import { messages as english } from "@stll/folio-core/i18n/messages/en";
import { FOLIO_LOCALES } from "@stll/folio-core/i18n/messages/locales";

import { unreadComputedKeyLiterals } from "./eager-computed-keys";

const catalogDir = "packages/core/src/i18n/messages";
const catalogAssetDir = "packages/core/assets/i18n";

const root = path.resolve(import.meta.dir, "../../..");
const ADAPTERS = ["react", "vue"] as const;
type Adapter = (typeof ADAPTERS)[number];
type Metrics = { minified: number; gzip: number; docxOps: number };

const BUDGETS = {
  // Sized from React 3,879/1,224/866 kB and Vue 3,782/1,196/866 kB
  // (minified/gzip/ops, 2026-12-20), measured with comment retirement owned
  // by one module: main measured React 1,223.9 kB gzip, 0.1 kB under its
  // ceiling, and the change added 0.4 kB, so both gzip ceilings moved to
  // measured plus 8 kB. Deciding the records a paragraph mark's formatting
  // change restates took ops to 875 kB (+3.3 kB over its ceiling), so both
  // ops ceilings moved to measured plus 6 kB. The block content hash every
  // snapshot computes added 4.3 kB minified to both (the hashing module
  // alone; no new dependency) and took Vue 0.7 kB over, so Vue's minified
  // ceiling moved to measured (3,790.7 kB) plus 8 kB. Leaving every package
  // Vue's manifest declares to the consumer took Vue to 3,785.9 kB minified
  // (-4.8 kB: its build no longer inlines use-intl with React), so Vue's
  // minified ceiling moved down to measured plus 8 kB. Naming the part of
  // every listed change took React to 3,891.4 kB minified (+0.5 kB, 0.4 kB
  // over), so React's minified ceiling moved to measured plus 8 kB, rounded
  // up. Reporting what became of every edit made outside the session (one
  // gate owner, its outcomes and notices) took React to 3,892.5 kB minified
  // (+5.9 kB over main, +1.5 kB over its ceiling), so React's minified
  // ceiling moved to measured plus 8 kB. On main the same change took React
  // to 1,232.2 kB gzip (+0.2 kB over its ceiling), so React's gzip ceiling
  // moved to measured plus 8 kB. Making editor edits through the session's
  // operations (picture, symbol and content control commands, suggestion
  // batches) took Vue to 3,795.8 kB minified (+1.8 kB over its ceiling), so
  // Vue's minified ceiling moved to measured plus 8 kB, rounded up. Setting a
  // drawing's image as one operation took Vue to 3,808.2 kB minified, so
  // Vue's minified ceiling moved to measured plus 8 kB, rounded up. The
  // ceilings aim for about 25/8/20 kB of room
  // (minified keeps 8 to 12 kB and ops 6 kB until a change needs more), so an
  // ordinary fix needs no edit here (queued pull requests that each raise
  // these lines drop one another's merge groups) and a large eager addition
  // still fails. A ratchet lowers them to measured plus that room, never to
  // measured. When CI exceeds one, raise it with the reason and delta, or
  // move the addition out of the eager graph. Running the link popup's edits
  // through the editor's commands, with each command's outcome reported to
  // its caller, took Vue to 3,796.3 kB minified (+2.3 kB over its ceiling),
  // so Vue's minified ceiling moved to measured plus 8 kB, rounded up.
  // Reusing page placement for stable paragraph edits took React to
  // 3,901,726 bytes minified (726 over). Keep 8 kB of room, rounded up.
  // Main with the captured-namespace allowance measured 1,204,228 bytes Vue gzip; keep 8 kB, rounded up.
  // Setting a drawing's image as one operation then took React to 3,902.4 kB
  // minified (+1.4 kB over its ceiling), so React's minified ceiling moved to
  // measured plus 8 kB, rounded up.
  // The changes in flight measured React at 3,912.3 kB minified and docx-core ops at 882.9 kB; keep 8 kB, rounded up.
  react: { minified: 3_921_000, gzip: 1_241_000, docxOps: 891_000 },
  vue: { minified: 3_817_000, gzip: 1_213_000, docxOps: 891_000 },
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

/** The consumer that mounts `adapter`: the build every measurement starts from. */
const consumerBuild = (adapter: Adapter) => {
  const packageName = `@stll/folio-${adapter}`;
  return {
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
    external: HOST_PEERS,
    loader: { ".css": "empty" },
  } as const satisfies BuildOptions;
};

/**
 * Every computed-key literal the eager graph carries has an eager reader: the
 * bundler keeps such a literal whether or not anything reads it.
 */
const checkComputedKeyLiterals = async (
  adapter: Adapter,
  shipped: ReadonlySet<string>,
): Promise<void> => {
  const { unread, unsupported } = await unreadComputedKeyLiterals({
    root,
    consumer: consumerBuild(adapter),
    shipped,
  });
  if (unsupported.length > 0)
    throw new Error(
      `@stll/folio-${adapter} loads computed keys the eager check cannot follow; rewrite each as a top-level declaration of an object or array literal, or move it out of the eager graph:\n${unsupported
        .map(
          ({ file, line, shape }) =>
            `  unsupported shape at ${file}:${line} (${shape})`,
        )
        .join("\n")}`,
    );
  if (unread.length > 0)
    throw new Error(
      `@stll/folio-${adapter} loads computed-key literals no eager module reads; move each next to its reader or into a test or script module:\n${unread
        .map(({ file, name, line }) => `  ${file}:${line} ${name}`)
        .join("\n")}`,
    );
};

const checkSingleFileCatalogs = async (adapter: Adapter): Promise<void> => {
  const packageName = `@stll/folio-${adapter}`;
  const result = await build({
    ...consumerBuild(adapter),
    outfile: path.join(root, ".cache/editor-eager-budget", `${adapter}.js`),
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
    ...consumerBuild(adapter),
    splitting: true,
    outdir: path.join(root, ".cache/editor-eager-budget", adapter),
  });
  const eager = eagerOutputs(buildResult.metafile);
  checkCatalogs(buildResult.metafile, eager);
  // A normal ZIP needs only the container signature. The readers must
  // still ship in the consumer graph for password-protected documents.
  for (const reader of [
    "compoundFile",
    "openEncryptedDocx",
    "agileDecryption",
  ]) {
    const source = `packages/core/src/docx/encryption/${reader}.ts`;
    let shipped = false;
    for (const [file, output] of Object.entries(buildResult.metafile.outputs)) {
      if ((output.inputs[source]?.bytesInOutput ?? 0) === 0) continue;
      if (eager.has(file))
        throw new Error(`${packageName} loaded ${source} eagerly`);
      shipped = true;
    }
    if (!shipped) throw new Error(`${packageName} did not ship ${source}`);
  }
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
  await checkComputedKeyLiterals(
    adapter,
    new Set(
      [...eager].flatMap((name) =>
        Object.entries(buildResult.metafile.outputs[name]?.inputs ?? {})
          .filter(([, input]) => input.bytesInOutput > 0)
          .map(([source]) => source),
      ),
    ),
  );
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

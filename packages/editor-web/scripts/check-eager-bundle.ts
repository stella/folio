// Measure the static JavaScript closure of the public mount API for each adapter.
// The adapters use their built entry points. Workspace dependencies resolve to
// source so esbuild can attribute docx-core operation bytes to their modules.
// The same closure is measured at the change's base, built in this run, and
// each metric's growth over the base is checked (eager-growth.ts).

import { Result } from "better-result";
import {
  build,
  type BuildOptions,
  type BuildResult,
  type Metafile,
} from "esbuild";
import { execFileSync } from "node:child_process";
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
} from "node:fs";
import path from "node:path";
import { gzipSync } from "node:zlib";

import { messages as english } from "@stll/folio-core/i18n/messages/en";
import { FOLIO_LOCALES } from "@stll/folio-core/i18n/messages/locales";

import { installFrozenRepositoryDependencies } from "../../../scripts/clean-room-install";
import { resolveComparisonBase } from "../../../scripts/lib/comparison-base";
import { EAGER_BUNDLE_CEILINGS } from "./eager-bundle-ceilings";
import { unreadComputedKeyLiterals } from "./eager-computed-keys";
import {
  ceilingEditFailure,
  EAGER_ADAPTERS,
  EAGER_GROWTH_REASONS_DIRECTORY,
  type EagerAdapter,
  type EagerGrowthReason,
  EagerGrowthReasonError,
  type EagerMetrics,
  evaluateEagerGrowth,
  parseEagerGrowthReason,
} from "./eager-growth";

const catalogDir = "packages/core/src/i18n/messages";
const catalogAssetDir = "packages/core/assets/i18n";

const root = path.resolve(import.meta.dir, "../../..");
type Adapter = EagerAdapter;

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
const consumerBuild = (projectRoot: string, adapter: Adapter) => {
  const packageName = `@stll/folio-${adapter}`;
  return {
    absWorkingDir: projectRoot,
    stdin: {
      contents: `
        import { renderAsync } from "${packageName}";
        const input = await fetch("/document.docx").then((response) => response.arrayBuffer());
        await renderAsync(input, document.body, { locale: "en" });
      `,
      resolveDir: projectRoot,
    },
    alias: {
      [packageName]: path.join(
        projectRoot,
        "packages",
        adapter,
        "dist/index.js",
      ),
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
    consumer: consumerBuild(root, adapter),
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
    ...consumerBuild(root, adapter),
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

type EagerBundle = {
  result: BuildResult<{ metafile: true; write: false }>;
  eager: Set<string>;
};

const bundleEager = async (
  projectRoot: string,
  adapter: Adapter,
): Promise<EagerBundle> => {
  const result = await build({
    ...consumerBuild(projectRoot, adapter),
    splitting: true,
    outdir: path.join(projectRoot, ".cache/editor-eager-budget", adapter),
  });
  return { result, eager: eagerOutputs(result.metafile) };
};

/** The eager closure's size: every eager output, and its docx-core ops share. */
const eagerMetrics = (
  projectRoot: string,
  { result, eager }: EagerBundle,
): EagerMetrics => {
  const bytes = new Map(
    result.outputFiles.map((file) => [
      path.relative(projectRoot, file.path).split(path.sep).join("/"),
      file.contents,
    ]),
  );
  const metrics = { minified: 0, gzip: 0, docxOps: 0 };
  for (const name of eager) {
    const contents = bytes.get(name);
    const output = result.metafile.outputs[name];
    if (contents === undefined || output === undefined)
      throw new Error(`Missing contents for eager output ${name}`);
    metrics.minified += contents.byteLength;
    metrics.gzip += gzipSync(contents, { level: 9 }).byteLength;
    for (const [source, input] of Object.entries(output.inputs))
      if (source.startsWith("packages/docx-core/src/ops/"))
        metrics.docxOps += input.bytesInOutput;
  }
  if (metrics.docxOps === 0)
    throw new Error("The eager closure did not include docx-core ops");
  return metrics;
};

/** The comment the package build leaves above a module's code. */
const TOOLBAR_MARKER = "// src/components/EditorBar.tsx";

/** The editor loads its toolbar on demand. The bar must stay out of the files
 *  every host starts with, also while the package exports it by name. */
const checkToolbarPlacement = (metafile: Metafile, eager: Set<string>) => {
  let shipped = false;
  for (const [name, output] of Object.entries(metafile.outputs)) {
    for (const [source, input] of Object.entries(output.inputs)) {
      if (!source.startsWith("packages/react/dist/")) continue;
      if (input.bytesInOutput === 0) continue;
      const code = readFileSync(path.join(root, source), "utf8");
      if (!code.includes(TOOLBAR_MARKER)) continue;
      if (eager.has(name))
        throw new Error(
          `@stll/folio-react loaded the toolbar eagerly (${source}); keep it in the output file packages/react/scripts/build.ts gives it`,
        );
      shipped = true;
    }
  }
  if (!shipped) throw new Error("@stll/folio-react did not ship the toolbar");
};

const checkEagerContents = async (
  adapter: Adapter,
  { result: buildResult, eager }: EagerBundle,
): Promise<void> => {
  const packageName = `@stll/folio-${adapter}`;
  checkCatalogs(buildResult.metafile, eager);
  if (adapter === "react") checkToolbarPlacement(buildResult.metafile, eager);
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
  for (const name of eager) {
    for (const [source, input] of Object.entries(
      buildResult.metafile.outputs[name]?.inputs ?? {},
    )) {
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
};

const measure = async (adapter: Adapter): Promise<EagerMetrics> => {
  const bundle = await bundleEager(root, adapter);
  await checkEagerContents(adapter, bundle);
  const metrics = eagerMetrics(root, bundle);
  await checkSingleFileCatalogs(adapter);
  return metrics;
};

const git = (args: readonly string[]): string =>
  execFileSync("git", args, { cwd: root, encoding: "utf8" });

/**
 * The eager closure at `revision`, built in a worktree from that commit's own
 * lockfile and build scripts and measured by this script's bundler.
 */
const measureBase = async (
  revision: string,
): Promise<Map<Adapter, EagerMetrics>> => {
  const cacheRoot = path.join(root, ".cache");
  mkdirSync(cacheRoot, { recursive: true });
  const worktree = mkdtempSync(path.join(cacheRoot, "eager-base-"));
  try {
    git(["worktree", "add", "--detach", worktree, revision]);
    installFrozenRepositoryDependencies(worktree);
    const measured = new Map<Adapter, EagerMetrics>();
    for (const adapter of EAGER_ADAPTERS) {
      execFileSync("bun", ["--filter", `@stll/folio-${adapter}`, "build"], {
        cwd: worktree,
        stdio: "inherit",
      });
      measured.set(
        adapter,
        eagerMetrics(worktree, await bundleEager(worktree, adapter)),
      );
    }
    return measured;
  } finally {
    // Cleanup must not mask the measurement's own failure.
    Bun.spawnSync(["git", "worktree", "remove", "--force", worktree], {
      cwd: root,
    });
    rmSync(worktree, { recursive: true, force: true });
  }
};

/**
 * The reason files this change adds. Files already in the base are inert, as
 * with scripts/api-surface-budget-raises/, so deleting them never changes a
 * result and a chore pull request may remove them at any time.
 */
const ownGrowthReasons = (revision: string): EagerGrowthReason[] => {
  const directory = path.join(root, EAGER_GROWTH_REASONS_DIRECTORY);
  if (!existsSync(directory)) return [];
  const spent = new Set(
    git([
      "ls-tree",
      "--name-only",
      revision,
      `${EAGER_GROWTH_REASONS_DIRECTORY}/`,
    ])
      .split("\n")
      .filter((line) => line !== "")
      .map((line) => path.basename(line)),
  );
  return readdirSync(directory)
    .filter((file) => file.endsWith(".json") && !spent.has(file))
    .toSorted()
    .map((file) => {
      const relative = `${EAGER_GROWTH_REASONS_DIRECTORY}/${file}`;
      const parsed = Result.try({
        try: (): unknown =>
          JSON.parse(readFileSync(path.join(directory, file), "utf8")),
        catch: () =>
          new EagerGrowthReasonError({
            message: `Invalid ${relative}: expected JSON`,
          }),
      }).andThen((value) => parseEagerGrowthReason(value, relative));
      if (parsed.isErr()) throw parsed.error;
      return parsed.value;
    });
};

const measureOnly = process.argv.includes("--measure");
const head = new Map<Adapter, EagerMetrics>();
for (const adapter of EAGER_ADAPTERS) {
  const metrics = await measure(adapter);
  head.set(adapter, metrics);
  const ceiling = EAGER_BUNDLE_CEILINGS[adapter];
  console.log(`@stll/folio-${adapter}`);
  console.table({
    "Eager JavaScript, minified": {
      bytes: metrics.minified,
      ceiling: ceiling.minified,
    },
    "Eager JavaScript, gzip": { bytes: metrics.gzip, ceiling: ceiling.gzip },
    "Eager docx-core ops, minified": {
      bytes: metrics.docxOps,
      ceiling: ceiling.docxOps,
    },
  });
  if (
    !measureOnly &&
    (metrics.minified > ceiling.minified ||
      metrics.gzip > ceiling.gzip ||
      metrics.docxOps > ceiling.docxOps)
  ) {
    console.error(
      `@stll/folio-${adapter} exceeds a backstop ceiling in packages/editor-web/scripts/eager-bundle-ceilings.ts; move eager code out, or raise the ceilings in a release or dedicated chore pull request`,
    );
    process.exitCode = 1;
  }
}

if (!measureOnly) {
  const revision = resolveComparisonBase({
    root,
    requested: process.env["EAGER_BASE"],
  });
  // A clean checkout of the base itself has nothing to compare.
  const atBase =
    git(["rev-parse", "HEAD"]).trim() === revision &&
    git(["status", "--porcelain", "--untracked-files=no"]).trim() === "";
  const failures = evaluateEagerGrowth({
    base: atBase ? head : await measureBase(revision),
    head,
    reasons: ownGrowthReasons(revision),
  });
  const ceilingEdit = ceilingEditFailure(
    git(["diff", "--name-only", revision, "HEAD"])
      .split("\n")
      .filter((line) => line !== ""),
  );
  if (ceilingEdit !== undefined) failures.push(ceilingEdit);
  if (failures.length > 0) {
    console.error(`Eager bundle growth over ${revision}:`);
    for (const failure of failures) console.error(`  ${failure}`);
    process.exitCode = 1;
  } else
    console.log(`Eager bundle growth over ${revision} is within its allowance`);
}

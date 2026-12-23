import { copyFile, mkdir, rm } from "node:fs/promises";
import path from "node:path";

const packageRoot = path.resolve(import.meta.dirname, "..");
const srcdir = path.join(packageRoot, "src");
const outdir = path.join(packageRoot, "dist");
const RUNTIME_COMPONENT = "runtime/components/DocxEditor";

await rm(outdir, { force: true, recursive: true });
await Bun.build({
  entrypoints: [path.join(srcdir, "module.ts")],
  root: srcdir,
  outdir,
  naming: "[name].mjs",
  packages: "external",
  target: "node",
  dts: true,
});
// Bun writes the declaration's source for the aot condition, which this
// package does not export.
await rm(path.join(outdir, "module.aot.mts"), { force: true });

// Nuxt resolves the runtime component by path and compiles it with the app.
// The file only re-exports the Vue adapter, so it is JavaScript and its own
// declaration as it stands. Bundling would follow the typecheck config's source
// aliases and pull the adapter into this package.
const component = path.join(srcdir, `${RUNTIME_COMPONENT}.ts`);
const published = path.join(outdir, RUNTIME_COMPONENT);
await mkdir(path.dirname(published), { recursive: true });
await Promise.all([
  copyFile(component, `${published}.js`),
  copyFile(component, `${published}.d.ts`),
]);

// Nuxt reads name, configKey and compatibility from module.json before it runs
// the module. They come from the built module, so the two cannot differ.
const { default: module } = await import(path.join(outdir, "module.mjs"));
const meta = await module.getMeta();
const { version } = await Bun.file(
  path.join(packageRoot, "package.json"),
).json();
if (typeof meta?.name !== "string" || typeof version !== "string") {
  throw new TypeError("The built Nuxt module has no name or version");
}
await Bun.write(
  path.join(outdir, "module.json"),
  `${JSON.stringify({ ...meta, version }, null, 2)}\n`,
);

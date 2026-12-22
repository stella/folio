import { parse } from "@vue/compiler-sfc";
import { panic } from "better-result";
import { transform } from "lightningcss";
import { readFile } from "node:fs/promises";
import path from "node:path";

import { moduleReferences, parseSourceModule } from "./lib/oxc-ast";

function cssImports(filename: string, text: string) {
  const { dependencies } = transform({
    filename,
    code: Buffer.from(text),
    analyzeDependencies: true,
  });
  return (dependencies ?? []).flatMap((dep) =>
    dep.type === "import" ? [dep.url] : [],
  );
}

function scriptImports(filename: string, text: string) {
  return moduleReferences(parseSourceModule(filename, text).program).map(
    (ref) => ref.specifier,
  );
}

function sourceImports(filename: string, text: string) {
  if (filename.endsWith(".css")) return cssImports(filename, text);
  if (!filename.endsWith(".vue")) return scriptImports(filename, text);
  const { descriptor, errors } = parse(text, { filename });
  if (errors.length > 0) panic(`${filename}: ${errors.map(String).join(", ")}`);
  const { script, scriptSetup, styles, template } = descriptor;
  return [
    ...[script, scriptSetup, template, ...styles].flatMap((block) =>
      block?.src ? [block.src] : [],
    ),
    ...[script, scriptSetup].flatMap((block) =>
      block
        ? scriptImports(filename + "." + (block.lang ?? "js"), block.content)
        : [],
    ),
    ...styles.flatMap((style) => cssImports(filename, style.content)),
  ];
}

/** A relative path must resolve inside the package, even when a sibling
 * checkout happens to satisfy it in the workspace. */
export async function escapedSourceImports(root: string) {
  const escaped: string[] = [];
  for await (const file of new Bun.Glob("**/*.{ts,tsx,css,vue}").scan(root)) {
    if (file.startsWith("node_modules/") || file.startsWith("dist/")) continue;
    const source = await readFile(path.join(root, file), "utf8");
    for (const specifier of sourceImports(file, source)) {
      if (!specifier.startsWith(".")) continue;
      const resolved = path.normalize(path.join(path.dirname(file), specifier));
      if (resolved === ".." || resolved.startsWith(".." + path.sep))
        escaped.push(file + " -> " + specifier);
    }
  }
  return escaped.sort();
}

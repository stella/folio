import { compileScript, parse } from "@vue/compiler-sfc";
import { plugin } from "bun";
import { existsSync, readFileSync, realpathSync } from "node:fs";

/**
 * Lets a test import the package's real `.vue` files: each SFC compiles with
 * its template inlined (styles are not loaded). Props declared through a
 * type imported from a relative module resolve through the file system.
 */
export const registerVueSfcLoader = (): void => {
  plugin({
    name: "folio-vue-sfc-test-loader",
    setup(build) {
      build.onLoad(
        { filter: /\/packages\/vue\/src\/.*\.vue$/ },
        async ({ path }) => {
          const { descriptor } = parse(await Bun.file(path).text(), {
            filename: path,
          });
          const compiled = compileScript(descriptor, {
            id: path,
            inlineTemplate: true,
            fs: {
              fileExists: existsSync,
              readFile: (file) => readFileSync(file, "utf8"),
              realpath: realpathSync,
            },
          });
          return { contents: compiled.content, loader: "ts" };
        },
      );
    },
  });
};

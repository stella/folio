import { publicFiles } from "../../../scripts/lib/packed-exports";
import { pruneDeclarations } from "../../../scripts/lib/prune-declarations";
import manifest from "../package.json";

pruneDeclarations(
  publicFiles({
    exports: manifest.exports,
    files: [...new Bun.Glob("dist/**/*").scanSync()],
  }).filter((file) => file.endsWith(".d.ts")),
);

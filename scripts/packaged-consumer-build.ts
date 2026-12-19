#!/usr/bin/env bun
// Clean-room packaging gate: does a production Vite build of a real downstream
// consumer succeed against the PACKED @stll/folio-* tarballs?
//
// The in-repo playground (tests/visual, `bun run test:interactions`) consumes
// folio from SOURCE, so its bundler resolves `./src/*.ts` directly and never
// sees the published dist. That is exactly why it cannot catch a packaging
// regression such as a worker `new URL("...worker.ts", import.meta.url)` target
// that the dist build never emits: source has the `.ts`, dist does not. This
// gate closes that gap.
//
// Steps (mirrors scripts/validate-dist.ts's clean room):
//   1. Build + transform the packages to their published "dist" shape and pack
//      a tarball each (`bun pm pack`, which pins workspace/catalog protocols).
//   2. Copy test/packaged-consumer OUT of the monorepo, install the tarballs
//      into it npm-style (an `overrides` pin resolves folio-react's transitive
//      folio-core to the packed tarball, since neither is on a registry).
//   3. Run `vite build`. The `vite:worker-import-meta-url` plugin turns every
//      `new URL(..., import.meta.url)` worker into its own build entry; a target
//      missing from the published dist aborts with UNRESOLVED_ENTRY.
//   4. Assert the build emitted the worker chunk, proving the worker URL
//      resolved end to end.
//
// Exits non-zero on any failure. Run via `bun run test:packaged-consumer`.

import { $ } from "bun";
import { cp, mkdtemp, readdir, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import { installCleanRoomDependencies } from "./clean-room-install";
import { assertHostPeerResolution } from "./host-peer-policy";
import {
  buildAndPack,
  consumerSrc,
  coreDir,
  docxCoreDir,
  findCzechCatalogAsset,
  fontsDir,
  hostPeerInstallArgs,
  isDocxKernelWasmAsset,
  REACT_PEER_FLOOR,
  reactDir,
  reactPeerInstallArgs,
  utf8BoundariesDir,
  writeConsumerPackageJson,
} from "./packaged-consumer-lib";

// Track the failure instead of calling `process.exit` inside the `try`:
// `process.exit` terminates without unwinding, so the `finally` cleanup would
// be skipped — the exact leak this structure exists to prevent. Any thrown
// error still propagates (Bun exits non-zero on it) after cleanup runs.
let failure: string | null = null;
const workerChunks: string[] = [];
const wasmOutputs: string[] = [];
const catalogOutputs: string[] = [];

let docxCorePackDir = "";
let corePackDir = "";
let reactPackDir = "";
let utf8BoundariesPackDir = "";
let fontsPackDir = "";
const consumerDirs: string[] = [];
try {
  docxCorePackDir = await mkdtemp(path.join(tmpdir(), "folio-docx-core-pack-"));
  corePackDir = await mkdtemp(path.join(tmpdir(), "folio-core-pack-"));
  reactPackDir = await mkdtemp(path.join(tmpdir(), "folio-react-pack-"));
  utf8BoundariesPackDir = await mkdtemp(
    path.join(tmpdir(), "folio-utf8-boundaries-pack-"),
  );
  fontsPackDir = await mkdtemp(path.join(tmpdir(), "folio-fonts-pack-"));

  const utf8BoundariesTarball = await buildAndPack(
    utf8BoundariesDir,
    utf8BoundariesPackDir,
  );
  const fontsTarball = await buildAndPack(fontsDir, fontsPackDir);
  const docxCoreTarball = await buildAndPack(docxCoreDir, docxCorePackDir);
  const coreTarball = await buildAndPack(coreDir, corePackDir);
  const reactTarball = await buildAndPack(reactDir, reactPackDir);

  const runBuild = async (reactVersion: string): Promise<void> => {
    const consumerDir = await mkdtemp(
      path.join(tmpdir(), `folio-packaged-consumer-r${reactVersion}-`),
    );
    consumerDirs.push(consumerDir);

    // Copy the checked-in consumer app out of the monorepo so no workspace
    // linkage leaks in; install the packed artifacts npm-style.
    console.log(`→ staging React ${reactVersion} consumer in ${consumerDir}`);
    await cp(path.join(consumerSrc, "src"), path.join(consumerDir, "src"), {
      recursive: true,
    });
    await cp(
      path.join(consumerSrc, "vite.config.ts"),
      path.join(consumerDir, "vite.config.ts"),
    );

    await writeConsumerPackageJson({
      consumerDir,
      coreTarball,
      docxCoreTarball,
      fontsTarball,
      utf8BoundariesTarball,
    });

    console.log(`→ installing tarballs + React ${reactVersion} peers`);
    await installCleanRoomDependencies({
      consumerDir,
      dependencies: [
        reactTarball,
        coreTarball,
        docxCoreTarball,
        fontsTarball,
        utf8BoundariesTarball,
        ...reactPeerInstallArgs(),
        ...hostPeerInstallArgs(),
        "use-intl@^4",
        "vite@^8",
      ],
    });

    assertHostPeerResolution(consumerDir);
    console.log(
      `→ production vite build over the packed tarballs (React ${reactVersion})`,
    );
    const build = await $`bun x vite build`.cwd(consumerDir).nothrow();
    if (build.exitCode !== 0) {
      console.error(build.stderr.toString() || build.stdout.toString());
      failure = `\n✗ packaged-consumer: React ${reactVersion} production vite build FAILED against the packed tarballs.`;
      return;
    }

    // The worker must have resolved and emitted its own chunk; otherwise the
    // URL target silently vanished (e.g. externalized away) and the gate would
    // be moot.
    const distFiles = await readdir(path.join(consumerDir, "dist"), {
      recursive: true,
    });
    const workerChunk = distFiles.find(
      (f) => f.includes("font-metrics.worker") && f.endsWith(".js"),
    );
    if (!workerChunk) {
      failure = `✗ packaged-consumer: React ${reactVersion} build produced no worker chunk. dist: ${distFiles.join(", ")}`;
      return;
    }
    workerChunks.push(`React ${reactVersion}: ${workerChunk}`);

    const catalogAsset = await findCzechCatalogAsset(
      path.join(consumerDir, "dist"),
      distFiles,
    );
    if (!catalogAsset) {
      failure = `✗ packaged-consumer: React ${reactVersion} build produced no Czech locale data asset. dist: ${distFiles.join(", ")}`;
      return;
    }
    catalogOutputs.push(`React ${reactVersion}: ${catalogAsset}`);

    const main = await readFile(
      path.join(consumerDir, "dist", "main.js"),
      "utf8",
    );
    const wasmAsset = distFiles.find(isDocxKernelWasmAsset);
    const packagedWasm = await readFile(
      path.join(
        consumerDir,
        "node_modules",
        "@stll",
        "docx-core",
        "src",
        "generated",
        "docx_kernel_bg.wasm",
      ),
    );
    const inlineWasm = main.includes(
      `data:application/wasm;base64,${packagedWasm.toString("base64")}`,
    );
    if (!wasmAsset && !inlineWasm) {
      failure = `✗ packaged-consumer: React ${reactVersion} build produced no DOCX kernel WebAssembly output. dist: ${distFiles.join(", ")}`;
      return;
    }
    wasmOutputs.push(
      `React ${reactVersion}: ${wasmAsset ?? "library-mode inline asset"}`,
    );
  };

  await runBuild(REACT_PEER_FLOOR.version);
} finally {
  // `rm` with `force` tolerates a dir that was never created (empty string is
  // guarded); cleanup runs on success, on failure, and on a thrown step.
  for (const dir of [
    docxCorePackDir,
    corePackDir,
    reactPackDir,
    utf8BoundariesPackDir,
    fontsPackDir,
    ...consumerDirs,
  ]) {
    if (dir !== "") {
      await rm(dir, { recursive: true, force: true });
    }
  }
}

if (failure !== null) {
  console.error(failure);
  process.exit(1);
}

console.log(
  `\n✓ packaged-consumer: production Vite build emitted worker chunks (${workerChunks.join(", ")}), locale assets (${catalogOutputs.join(", ")}) and WebAssembly outputs (${wasmOutputs.join(", ")}).`,
);

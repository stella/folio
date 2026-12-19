import { expect, test } from "bun:test";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import coreManifest from "../packages/core/package.json";
import manifest from "../packages/react/package.json";
import {
  assertStandaloneInstall,
  hostPeerInstallArgs,
  REACT_PEER_FLOOR,
  reactPeerFloor,
  reactPeerInstallArgs,
} from "./packaged-consumer-lib";

test("the packed host explicitly installs every core singleton peer", () => {
  expect(hostPeerInstallArgs().toSorted()).toEqual(
    Object.entries(coreManifest.peerDependencies)
      .map(([name, range]) => `${name}@${range}`)
      .toSorted(),
  );
});

test("the standalone host omits only optional peers", () => {
  const optional = new Set(
    Object.entries(coreManifest.peerDependenciesMeta)
      .filter(([, meta]) => meta.optional)
      .map(([name]) => name),
  );
  expect(hostPeerInstallArgs("standalone").toSorted()).toEqual(
    Object.entries(coreManifest.peerDependencies)
      .filter(([name]) => !optional.has(name))
      .map(([name, range]) => `${name}@${range}`)
      .toSorted(),
  );
});

test("standalone React checks the packed root and every resolved package", async () => {
  const consumerDir = await mkdtemp(path.join(tmpdir(), "folio-standalone-"));
  const packageName = manifest.name;
  const check = async (packages: Record<string, string[]>) => {
    await writeFile(
      path.join(consumerDir, "bun.lock"),
      JSON.stringify({ packages }),
    );
    await assertStandaloneInstall({ consumerDir, packageName });
  };
  try {
    await expect(check({})).rejects.toThrow(`missing ${packageName}`);
    const host = {
      [packageName]: [`${packageName}@file:react.tgz`],
      "@types/hyphen": ["@types/hyphen@1.14.0"],
      "lucide-react-native": ["lucide-react-native@1.0.0"],
    };
    await check(host);
    for (const name of [
      "lucide-react",
      "react-compiler-runtime",
      "hyphen",
      "yjs",
      "y-protocols",
      "lib0",
      "isomorphic.js",
    ]) {
      const resolution = `${name}@1.0.0`;
      for (const key of [name, `wrapper/${name}`, "alias"]) {
        await expect(check({ ...host, [key]: [resolution] })).rejects.toThrow(
          `installed ${resolution} at ${key}`,
        );
      }
    }
  } finally {
    await rm(consumerDir, { recursive: true, force: true });
  }
});

test("clean-room consumers install the declared React and React DOM peer floor", () => {
  const dependencies = reactPeerInstallArgs();
  for (const peer of ["react", "react-dom"] as const) {
    const dependency = dependencies.find((argument) =>
      argument.startsWith(`${peer}@`),
    );
    expect(dependency).toBe(
      `${peer}@${manifest.peerDependencies[peer].slice(1)}`,
    );
    expect(
      Bun.semver.satisfies(
        REACT_PEER_FLOOR.version,
        manifest.peerDependencies[peer],
      ),
    ).toBe(true);
  }
  for (const peer of ["@types/react", "@types/react-dom"]) {
    expect(dependencies).toContain(`${peer}@^${REACT_PEER_FLOOR.major}`);
  }
});

test("the consumer floor follows minor and major peer changes", () => {
  for (const version of ["19.2.0", "19.3.1", "20.1.0"]) {
    expect(
      reactPeerFloor({ react: `^${version}`, "react-dom": `^${version}` }),
    ).toEqual({
      version,
      major: version.split(".").at(0),
    });
  }
});

test("unsupported or divergent peer policies fail before staging consumers", () => {
  for (const range of ["^18 || ^19", ">=19.2.0", "*", "^19.2", "19.2.0"]) {
    expect(() =>
      reactPeerFloor({ react: range, "react-dom": range }),
    ).toThrow();
  }
  expect(() =>
    reactPeerFloor({ react: "^19.2.0", "react-dom": "^19.3.0" }),
  ).toThrow();
});

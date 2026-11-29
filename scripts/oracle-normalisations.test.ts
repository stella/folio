import { expect, test } from "bun:test";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";

import {
  NOT_NORMALISATIONS,
  ORACLE_NORMALISATIONS,
} from "../test/consumer-scenarios/support/oracle-normalisations";

const root = path.resolve(import.meta.dir, "..");
const support = path.join(root, "test/consumer-scenarios/support");

/** Names that say a declaration leaves something out of a comparison. */
const NORMALISING_NAME =
  /^(?:without[A-Z]\w*|normali[sz]e\w*|comparable\w*|canonical\w*Model|project\w*Identities|project\w*Pair|IGNORED_\w+|VOLATILE_\w+|TRANSPARENT\w*)$/u;
const DECLARATION =
  /^(?:export )?(?:const|function|let) (?<name>[A-Za-z_]\w*)\b/gmu;

const declared = (file: string): Set<string> => {
  const source = readFileSync(path.join(support, file), "utf8");
  return new Set(
    [...source.matchAll(DECLARATION)].flatMap(({ groups }) =>
      groups?.["name"] === undefined ? [] : [groups["name"]],
    ),
  );
};

const supportFiles = readdirSync(support).filter(
  (file) => file.endsWith(".ts") && file !== "oracle-normalisations.ts",
);

test("every declaration named as a normalisation is registered with a probe", () => {
  const unregistered = supportFiles.flatMap((file) =>
    [...declared(file)]
      .filter((name) => NORMALISING_NAME.test(name))
      .filter(
        (name) =>
          !Object.hasOwn(ORACLE_NORMALISATIONS, name) &&
          !Object.hasOwn(NOT_NORMALISATIONS, name),
      )
      .map((name) => `${file}: ${name}`),
  );
  expect(unregistered).toEqual([]);
});

test("every registered normalisation is still declared where it says", () => {
  const missing = Object.entries(ORACLE_NORMALISATIONS)
    .filter(([name, { file }]) => !declared(file).has(name))
    .map(([name, { file }]) => `${file}: ${name}`);
  expect(missing).toEqual([]);
});

test("every probe is a test of that title that names what it probes", () => {
  const broken = Object.entries(ORACLE_NORMALISATIONS).flatMap(
    ([name, entry]) => {
      let source: string;
      try {
        source = readFileSync(path.join(root, entry.probe.file), "utf8");
      } catch {
        return [`${name}: no probe file ${entry.probe.file}`];
      }
      const subject = "via" in entry ? entry.via : name;
      const problems: string[] = [];
      if (!source.includes(JSON.stringify(entry.probe.test)))
        problems.push(`${name}: no test titled ${entry.probe.test}`);
      if (!new RegExp(`\\b${subject}\\b`, "u").test(source))
        problems.push(`${name}: ${entry.probe.file} never names ${subject}`);
      return problems;
    },
  );
  expect(broken).toEqual([]);
});

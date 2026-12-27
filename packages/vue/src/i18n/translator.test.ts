import { expect, spyOn, test } from "bun:test";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";

import { messages as english } from "@stll/folio-core/i18n/messages/en";

import { createTranslator } from "./translator";

const CATALOGS = path.join(import.meta.dir, "../../../core/src/i18n/messages");

const placeholderNames = (message: string) =>
  [...message.matchAll(/\{(?<name>\w+)\}/gu)].map((match) => match[1] ?? "");

const messagesOf = (node: unknown, prefix = ""): [string, string][] => {
  if (typeof node === "string") return [[prefix, node]];
  if (typeof node !== "object" || node === null)
    throw new Error(`not a message: ${prefix}`);
  return Object.entries(node).flatMap(([key, child]) =>
    messagesOf(child, prefix === "" ? key : `${prefix}.${key}`),
  );
};

test("every catalog holds plain text with {name} placeholders only", () => {
  const files = readdirSync(CATALOGS).filter((file) => file.endsWith(".json"));
  expect(files.length).toBeGreaterThan(1);
  for (const file of files) {
    const catalog: unknown = JSON.parse(
      readFileSync(path.join(CATALOGS, file), "utf8"),
    );
    // Plurals, tags and quoted braces are ICU syntax the translator does not read.
    const unsupported = messagesOf(catalog).filter(([, message]) =>
      /[{}]|<\/?\w|''|'[<>#|]/u.test(message.replaceAll(/\{\w+\}/gu, "")),
    );
    expect({ file, unsupported }).toEqual({ file, unsupported: [] });
  }
});

test("every message is translated with its values", () => {
  const t = createTranslator(english);
  let withValues = 0;
  for (const [key, message] of messagesOf(english.folio)) {
    const names = placeholderNames(message);
    if (names.length > 0) withValues += 1;
    const values = Object.fromEntries(
      names.map((name, index) => [name, index === 0 ? 0 : `$& ${name}`]),
    );
    let expected = message;
    for (const name of names)
      expected = expected.split(`{${name}}`).join(String(values[name]));
    expect(t(key, values)).toBe(expected);
  }
  expect(withValues).toBeGreaterThan(0);
});

test("a missing message or value gives the full key and says so", () => {
  const logged = spyOn(console, "error").mockImplementation(() => undefined);
  try {
    const t = createTranslator(english);
    expect(t("noSuchMessage")).toBe("folio.noSuchMessage");
    expect(t("editor")).toBe("folio.editor");
    expect(t("toString")).toBe("folio.toString");
    const [key] =
      messagesOf(english.folio).find(
        ([, message]) => placeholderNames(message).length > 0,
      ) ?? [];
    if (key === undefined) throw new Error("no message with a value");
    expect(t(key)).toBe(`folio.${key}`);
    expect(logged).toHaveBeenCalledTimes(4);
  } finally {
    logged.mockRestore();
  }
});

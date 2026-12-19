import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  getLoadedFolioMessages,
  resetFolioMessageAssets,
} from "./loadMessages";
import {
  configureFolioMessageAssets,
  FOLIO_LOCALES,
  FolioMessageCatalogError,
  getFolioMessages,
  isFolioLocale,
  loadFolioMessages,
  preloadFolioMessages,
} from "./messages";

const preloaded = await preloadFolioMessages(FOLIO_LOCALES);
if (preloaded.isErr()) throw preloaded.error;

// Toolbar labels folio added after the initial translated catalogs were
// captured. They are now translated in every non-English locale; the
// i18n-check gate (scripts/i18n-check.ts) stops them regressing to the English
// source.
const POST_EXTRACTION_KEYS = [
  "insertGroup",
  "insertImage",
  "insertPageBreak",
  "insertTable",
  "insertTableOfContents",
  "zoomGroup",
] as const;

const flatten = (
  obj: Record<string, unknown>,
  prefix = "",
): Map<string, string> => {
  const out = new Map<string, string>();
  for (const [key, value] of Object.entries(obj)) {
    const keyPath = prefix ? `${prefix}.${key}` : key;
    if (typeof value === "string") {
      out.set(keyPath, value);
      continue;
    }
    if (value && typeof value === "object") {
      for (const [k, v] of flatten(value as Record<string, unknown>, keyPath)) {
        out.set(k, v);
      }
    }
  }
  return out;
};

const folioOf = (locale: string): Map<string, string> =>
  flatten(getFolioMessages(locale).folio as Record<string, unknown>);

const englishKeys = folioOf("en");

describe("getFolioMessages", () => {
  test("ships exactly the 18 documented locales", () => {
    expect([...FOLIO_LOCALES]).toEqual([
      "en",
      "de",
      "fr",
      "es",
      "cs",
      "ar",
      "et",
      "he",
      "hi",
      "hu",
      "it",
      "lt",
      "lv",
      "pl",
      "pt-BR",
      "sk",
      "tr",
      "zh-CN",
    ]);
    expect(new Set(FOLIO_LOCALES).size).toBe(FOLIO_LOCALES.length);
  });

  test("isFolioLocale narrows to bundled locales only", () => {
    expect(isFolioLocale("de")).toBe(true);
    expect(isFolioLocale("pt-BR")).toBe(true);
    expect(isFolioLocale("xx")).toBe(false);
    expect(isFolioLocale("en-US")).toBe(false);
  });

  test("falls back to English for an unbundled locale", () => {
    expect(getFolioMessages("xx")).toBe(getFolioMessages("en"));
  });

  test("resolves a regional tag to its base-language catalog", () => {
    expect(getFolioMessages("de-DE")).toBe(getFolioMessages("de"));
    expect(getFolioMessages("fr-FR")).toBe(getFolioMessages("fr"));
    // pt-BR ships in its own right; pt-PT has no base match, so it falls back.
    expect(getFolioMessages("pt-PT")).toBe(getFolioMessages("en"));
  });

  test("falls back to English for a structurally invalid tag", () => {
    expect(getFolioMessages("!!invalid")).toBe(getFolioMessages("en"));
  });

  test("English is 100% complete (every key present and non-empty)", () => {
    expect(englishKeys.size).toBeGreaterThan(0);
    for (const [key, value] of englishKeys) {
      expect(
        value.length,
        `folio.${key} must be a non-empty English string`,
      ).toBeGreaterThan(0);
    }
  });

  test("every locale has the exact same key set as English (no missing/extra keys)", () => {
    const expected = [...englishKeys.keys()].sort();
    for (const locale of FOLIO_LOCALES) {
      const actual = [...folioOf(locale).keys()].sort();
      expect(actual, `locale ${locale} key set`).toEqual(expected);
    }
  });

  test("no translated value is empty in any locale", () => {
    for (const locale of FOLIO_LOCALES) {
      for (const [key, value] of folioOf(locale)) {
        expect(
          value.length,
          `${locale}: folio.${key} is empty`,
        ).toBeGreaterThan(0);
      }
    }
  });

  test("a toolbar label renders translated, not the English source, in non-English locales", () => {
    // `folio.bold` is a stable toolbar aria-label (FormattingBar).
    expect(folioOf("de").get("bold")).toBe("Fett");
    expect(folioOf("cs").get("bold")).toBe("Tučné");
    expect(folioOf("ar").get("bold")).toBe("عريض");
    expect(folioOf("ar").get("bold")).toMatch(/\p{Script=Arabic}/u);
    expect(folioOf("pt-BR").get("bold")).toBe("Negrito");
    expect(folioOf("zh-CN").get("bold")).toBe("加粗");

    const english = englishKeys.get("bold");
    for (const locale of FOLIO_LOCALES) {
      if (locale === "en") {
        continue;
      }
      expect(
        folioOf(locale).get("bold"),
        `${locale} should translate folio.bold`,
      ).not.toBe(english);
    }
  });

  test("the common date-picker label is folded into folio.* and translated", () => {
    expect(folioOf("en").get("clearDate")).toBe("Clear date");
    expect(folioOf("de").get("clearDate")).toBe("Datum löschen");
    expect(folioOf("ar").get("clearDate")).toMatch(/\p{Script=Arabic}/u);
    expect(folioOf("pt-BR").get("clearDate")).toBe("Limpar data");
    expect(folioOf("zh-CN").get("clearDate")).toBe("清除日期");
  });

  test("the post-extraction keys are translated (not the English source) in every non-English locale", () => {
    for (const key of POST_EXTRACTION_KEYS) {
      const english = englishKeys.get(key);
      expect(english, `folio.${key} must exist in English`).toBeDefined();
      for (const locale of FOLIO_LOCALES) {
        if (locale === "en") {
          continue;
        }
        expect(
          folioOf(locale).get(key),
          `${locale}: folio.${key} should be translated`,
        ).not.toBe(english);
      }
    }
  });
});

describe("loadFolioMessages", () => {
  test("uses the inline English catalog for English and unshipped locales", async () => {
    const english = await loadFolioMessages("en");
    expect(english).toEqual(getFolioMessages("en"));
    for (const tag of ["en-US", "pt-PT", "!!invalid"]) {
      expect(getLoadedFolioMessages(tag)).toBe(english);
      expect(await loadFolioMessages(tag)).toBe(english);
    }
  });

  test("loads each translated catalog once, including regional aliases", async () => {
    resetFolioMessageAssets();
    const turkish = loadFolioMessages("tr-TR");
    expect(turkish).toBeInstanceOf(Promise);
    expect(loadFolioMessages("tr")).toBe(turkish);
    const resolved = await turkish;
    expect(getLoadedFolioMessages("tr")).toBe(resolved);
    for (const locale of FOLIO_LOCALES) {
      expect(await loadFolioMessages(locale)).toEqual(getFolioMessages(locale));
    }
  });

  test("case and extensions share each shipped catalog and its in-flight read", async () => {
    resetFolioMessageAssets();
    await Promise.all(
      FOLIO_LOCALES.map(async (locale) => {
        const tag = `${locale.toLowerCase()}-u-nu-latn`;
        const canonical = loadFolioMessages(locale);
        if (locale !== "en") expect(loadFolioMessages(tag)).toBe(canonical);
        const messages = await canonical;
        expect(getLoadedFolioMessages(locale.toUpperCase())).toBe(messages);
        expect(getFolioMessages(tag)).toBe(messages);
        expect(isFolioLocale(tag)).toBe(false);
      }),
    );
    expect(getFolioMessages("pt-PT-u-nu-latn")).toBe(getFolioMessages("en"));
    expect(getFolioMessages("zh-Hans-CN")).toBe(getFolioMessages("zh-CN"));
    expect(getFolioMessages("zh-Hant-CN")).toBe(getFolioMessages("en"));
    expect(getFolioMessages("pt-Latn-BR")).toBe(getFolioMessages("pt-BR"));
    expect(getFolioMessages("zh-TW")).toBe(getFolioMessages("en"));
  });

  test("changing assets drops loaded catalogs and ignores earlier completions", async () => {
    const first = structuredClone(getFolioMessages("en"));
    const second = structuredClone(first);
    configureFolioMessageAssets({ catalogs: { de: first, cs: first } });
    try {
      expect(await loadFolioMessages("de")).toBe(first);
      const previous = loadFolioMessages("cs");
      configureFolioMessageAssets({ catalogs: { de: second, cs: second } });
      expect(getLoadedFolioMessages("de")).toBeUndefined();
      expect(await previous).toBe(first);
      expect(getLoadedFolioMessages("cs")).toBeUndefined();
      expect(await loadFolioMessages("cs")).toBe(second);
      expect(await loadFolioMessages("de")).toBe(second);
    } finally {
      resetFolioMessageAssets();
    }
  });

  test("a failed request from an earlier configuration cannot evict the replacement", async () => {
    const replacement = structuredClone(getFolioMessages("en"));
    configureFolioMessageAssets({
      baseUrl: new URL("file:///folio-missing-catalogs/"),
    });
    try {
      const previous = preloadFolioMessages(["de"]);
      configureFolioMessageAssets({ catalogs: { de: replacement } });
      expect(await loadFolioMessages("de")).toBe(replacement);
      expect((await previous).isErr()).toBe(true);
      expect(getLoadedFolioMessages("de")).toBe(replacement);
    } finally {
      resetFolioMessageAssets();
    }
  });

  test("accepts a host-supplied catalog without reading an asset", async () => {
    resetFolioMessageAssets();
    const german = JSON.parse(
      readFileSync(path.join(import.meta.dir, "messages/de.json"), "utf8"),
    );
    configureFolioMessageAssets({ catalogs: { de: german } });
    expect((await loadFolioMessages("de")).folio["bold"]).toBe("Fett");
  });

  test("reports a failed catalog preload as a tagged error", async () => {
    resetFolioMessageAssets();
    configureFolioMessageAssets({
      baseUrl: new URL("file:///folio-missing-catalogs/"),
    });
    const loaded = await preloadFolioMessages(["cs-CZ"]);
    expect(loaded.isErr()).toBe(true);
    if (loaded.isOk()) return;
    expect(loaded.error).toBeInstanceOf(FolioMessageCatalogError);
    expect(loaded.error.locale).toBe("cs");
    expect(getFolioMessages("cs")).toBe(getFolioMessages("en"));
    resetFolioMessageAssets();
  });
});

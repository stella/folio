import { describe, expect, test } from "bun:test";

import { sanitizeExternalUrl, sanitizeMarkdownHref } from "./href";

describe("sanitizeExternalUrl", () => {
  test("accepts allow-listed external URL schemes and trims ASCII spaces", () => {
    expect(sanitizeExternalUrl("https://example.com/clause?id=1#s2")).toBe(
      "https://example.com/clause?id=1#s2",
    );
    expect(sanitizeExternalUrl("  http://example.com/doc  ")).toBe(
      "http://example.com/doc",
    );
    expect(sanitizeExternalUrl("mailto:counsel@example.com")).toBe(
      "mailto:counsel@example.com",
    );
    expect(sanitizeExternalUrl("tel:+420123456789")).toBe("tel:+420123456789");
  });

  test("rejects every C0 control character (U+0000-U+001F) and DEL (U+007F) before URL parsing", () => {
    const controlCodes = [
      ...Array.from({ length: 0x20 }, (_, code) => code),
      0x7f,
    ];

    for (const code of controlCodes) {
      const char = String.fromCharCode(code);
      expect(
        sanitizeExternalUrl(`${char}https://example.com/a`),
      ).toBeUndefined();
      expect(
        sanitizeExternalUrl(`https://example.com/${char}a`),
      ).toBeUndefined();
      expect(
        sanitizeExternalUrl(`https://example.com/a${char}`),
      ).toBeUndefined();
      expect(
        sanitizeExternalUrl(`ht${char}tps://example.com/a`),
      ).toBeUndefined();
    }
  });

  test("rejects tabs, newlines, NUL, and DEL in URLs and schemes", () => {
    expect(sanitizeExternalUrl("https://example.com/\tpath")).toBeUndefined();
    expect(sanitizeExternalUrl("https://example.com/\npath")).toBeUndefined();
    expect(sanitizeExternalUrl("https://example.com/\rpath")).toBeUndefined();
    expect(
      sanitizeExternalUrl("https://example.com/\u0000path"),
    ).toBeUndefined();
    expect(
      sanitizeExternalUrl("https://example.com/\u007fpath"),
    ).toBeUndefined();
    expect(sanitizeExternalUrl("https://example.com/path\n")).toBeUndefined();
    expect(sanitizeExternalUrl("\thttps://example.com/path")).toBeUndefined();
    expect(
      sanitizeExternalUrl(["java", "\tscript:alert(1)"].join("")),
    ).toBeUndefined();
    expect(
      sanitizeExternalUrl(["java", "\nscript:alert(1)"].join("")),
    ).toBeUndefined();
  });

  test("rejects empty mailto/tel targets and unsupported schemes", () => {
    expect(sanitizeExternalUrl("")).toBeUndefined();
    expect(sanitizeExternalUrl(undefined)).toBeUndefined();
    expect(sanitizeExternalUrl("mailto:")).toBeUndefined();
    expect(sanitizeExternalUrl("tel:")).toBeUndefined();
    expect(sanitizeExternalUrl("ftp://example.com/file")).toBeUndefined();
    expect(
      sanitizeExternalUrl("data:text/plain;base64,SGVsbG8="),
    ).toBeUndefined();
  });
});

describe("sanitizeMarkdownHref", () => {
  test("rejects external hrefs carrying leading or embedded control characters", () => {
    expect(sanitizeMarkdownHref("\thttps://example.com/a")).toBeUndefined();
    expect(sanitizeMarkdownHref("https://example.com/a\n")).toBeUndefined();
    expect(sanitizeMarkdownHref("https://example.com/\u007fa")).toBeUndefined();
    expect(sanitizeMarkdownHref("#section\t1")).toBeUndefined();
    expect(sanitizeMarkdownHref("#section\u007f1")).toBeUndefined();
  });
});

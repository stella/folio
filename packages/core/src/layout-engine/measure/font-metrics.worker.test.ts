/**
 * Tests for the worker entry's pure `handleMeasureRequest` function.
 *
 * Bun doesn't provide an `OffscreenCanvas` in test scope, so we stub
 * one with a stable per-character width. This is enough to verify the
 * worker contract: response shape, letterSpacing math, horizontalScale
 * math, and graceful failure when `OffscreenCanvas` is absent.
 *
 * The real `OffscreenCanvas` text-rendering path is covered by the
 * visual / playwright suite, not bun:test.
 */

import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import {
  __resetWorkerCtxForTests,
  handleMeasureRequest,
} from "./font-metrics.worker";
import type {
  MeasureRequestEntry,
  MeasureWorkerRequest,
} from "./measureWorkerProtocol";

type CanvasStub = {
  font: string;
  fontKerning: "normal" | "none";
  measureText: (text: string) => { width: number };
};

class FakeOffscreenCanvas {
  getContext(type: string): CanvasStub | null {
    if (type !== "2d") {
      return null;
    }
    return {
      font: "",
      fontKerning: "none",
      measureText(this: CanvasStub, text: string) {
        return {
          width: text.length * 6 - (this.fontKerning === "normal" ? 1 : 0),
        };
      },
    };
  }
}

beforeEach(() => {
  __resetWorkerCtxForTests();
  (globalThis as { OffscreenCanvas?: unknown }).OffscreenCanvas =
    FakeOffscreenCanvas;
});

afterEach(() => {
  delete (globalThis as { OffscreenCanvas?: unknown }).OffscreenCanvas;
  __resetWorkerCtxForTests();
});

function req(
  entries: MeasureWorkerRequest["entries"],
  id = 0,
): MeasureWorkerRequest {
  return { type: "measure", id, entries };
}

function entry(overrides: Partial<MeasureRequestEntry>): MeasureRequestEntry {
  const font = overrides.font ?? "11px Arial";
  const horizontalScale = overrides.horizontalScale ?? 1;
  return {
    text: overrides.text ?? "x",
    font,
    ...(overrides.sizeScale === undefined
      ? {}
      : { sizeScale: overrides.sizeScale }),
    fontCacheKey: overrides.fontCacheKey ?? `${font}|scale:${horizontalScale}`,
    fontFingerprintText: overrides.fontFingerprintText ?? overrides.text ?? "x",
    fontFingerprintWidth:
      overrides.fontFingerprintWidth ?? (overrides.text ?? "x").length * 6,
    letterSpacing: overrides.letterSpacing ?? 0,
    horizontalScale,
    fontKerning: overrides.fontKerning ?? "none",
  };
}

describe("handleMeasureRequest", () => {
  test("returns widths from the stubbed OffscreenCanvas", () => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text: "hello",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:1",
          letterSpacing: 0,
          horizontalScale: 1,
        }),
      ]),
    );

    expect(reply.ok).toBe(true);
    if (reply.ok) {
      expect(reply.entries[0]?.width).toBe("hello".length * 6);
      expect(reply.entries[0]?.text).toBe("hello");
      expect(reply.entries[0]?.fontCacheKey).toBe("11px Arial|scale:1");
      expect(reply.entries[0]?.letterSpacing).toBe(0);
    }
  });

  test("brings a width to the exact size before it spaces the letters", () => {
    const reply = handleMeasureRequest(
      req([entry({ text: "abcd", sizeScale: 1.5, letterSpacing: 2 })]),
    );

    // 4 chars * 6 * 1.5 = 36, plus 2 * 3 between them
    expect(reply.ok && reply.entries[0]?.width).toBe(42);
  });

  test("applies the requested kerning mode", () => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text: "AVAV",
          fontCacheKey: "11px Arial|kerning:normal|scale:1",
          fontFingerprintWidth: "AVAV".length * 6 - 1,
          fontKerning: "normal",
        }),
      ]),
    );

    expect(reply.ok && reply.entries[0]?.width).toBe("AVAV".length * 6 - 1);
  });

  test("applies letterSpacing for multi-char text", () => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text: "abcd",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:1",
          letterSpacing: 2,
          horizontalScale: 1,
        }),
      ]),
    );

    // 4 chars * 6 = 24, plus 2 * 3 (between 4 chars) = 30
    expect(reply.ok && reply.entries[0]?.width).toBe(30);
  });

  test("does not apply letterSpacing for single-char text", () => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text: "a",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:1",
          letterSpacing: 99,
          horizontalScale: 1,
        }),
      ]),
    );

    expect(reply.ok && reply.entries[0]?.width).toBe(6);
  });

  test("applies horizontalScale multiplicatively", () => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text: "abc",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:2",
          letterSpacing: 0,
          horizontalScale: 2,
        }),
      ]),
    );

    expect(reply.ok && reply.entries[0]?.width).toBe(36);
  });

  test("skips entries when the worker font metrics do not match the main thread", () => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text: "abc",
          fontFingerprintWidth: 1,
        }),
      ]),
    );

    expect(reply.ok).toBe(true);
    if (reply.ok) {
      expect(reply.entries).toEqual([]);
    }
  });

  test.each([
    "Žluť",
    "Ελληνικά",
    "Кириллица",
    "العربية",
    "हिन्दी",
    "漢字",
    "עברית",
  ])("rejects a mismatched font subset in %s", (text) => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text,
          fontFingerprintText: text,
          // A main-thread font with a different subset width must not be
          // replaced by this worker's Latin-only fallback measurement.
          fontFingerprintWidth: text.length * 6 + 2,
        }),
      ]),
    );
    expect(reply.ok && reply.entries).toEqual([]);
  });

  test("rejects a small subset mismatch inside a long run", () => {
    const text = `${"a".repeat(2_000)}ش`;
    const reply = handleMeasureRequest(
      req([
        entry({
          text,
          fontFingerprintText: text,
          fontFingerprintWidth: text.length * 6 + 1,
        }),
      ]),
    );
    expect(reply.ok && reply.entries).toEqual([]);
  });

  test("returns ok:false when OffscreenCanvas is absent", () => {
    // Wipe the module-scoped ctx the previous test populated, then
    // remove the global. The worker must re-check and report failure.
    __resetWorkerCtxForTests();
    delete (globalThis as { OffscreenCanvas?: unknown }).OffscreenCanvas;

    const reply = handleMeasureRequest(
      req([
        entry({
          text: "x",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:1",
          letterSpacing: 0,
          horizontalScale: 1,
        }),
      ]),
    );

    expect(reply.ok).toBe(false);
    if (!reply.ok) {
      expect(reply.error).toContain("OffscreenCanvas");
    }
  });

  test("echoes the request id back", () => {
    const reply = handleMeasureRequest(
      req(
        [
          entry({
            text: "x",
            font: "11px Arial",
            fontCacheKey: "11px Arial|scale:1",
            letterSpacing: 0,
            horizontalScale: 1,
          }),
        ],
        42,
      ),
    );

    expect(reply.id).toBe(42);
  });

  test("processes batches in input order", () => {
    const reply = handleMeasureRequest(
      req([
        entry({
          text: "a",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:1",
          letterSpacing: 0,
          horizontalScale: 1,
        }),
        entry({
          text: "bb",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:1",
          letterSpacing: 0,
          horizontalScale: 1,
        }),
        entry({
          text: "ccc",
          font: "11px Arial",
          fontCacheKey: "11px Arial|scale:1",
          letterSpacing: 0,
          horizontalScale: 1,
        }),
      ]),
    );

    expect(reply.ok).toBe(true);
    if (reply.ok) {
      expect(reply.entries.map((e) => e.text)).toEqual(["a", "bb", "ccc"]);
      expect(reply.entries.map((e) => e.width)).toEqual([6, 12, 18]);
    }
  });
});

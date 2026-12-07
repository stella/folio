import { describe, expect, test } from "bun:test";

import { PLAYGROUND_URL, PX_TO_PT } from "../config";
import { parseUnsupportedProjectionConsoleError } from "../editorReadiness";
import {
  CLEAN_SCREENSHOT_CSS,
  computeZoomFactor,
  editorWaitFailure,
  FINAL_VIEW_SCREENSHOT_CSS,
  FolioExtractError,
  formatNavigationFailure,
  formatServerStartFailure,
  isFullyClippedByAncestors,
  isPlausibleBaseline,
  localFontContentType,
  localFontRouteUrl,
  meaningfulTextRange,
  parseCssFontFamilies,
  parseFirstFontFamily,
  parseInsetClipPath,
  projectFolioReviewView,
  retryDetachedPageCapture,
  screenshotViewportHeight,
  toPageGeom,
  unresolvedRoutedFontFaces,
} from "../folioExtract";
import type { RawLine, RawPage } from "../folioExtract";
import { countReviewChanges } from "../reviewProjection.mjs";

const rect = (left: number, top: number, width: number, height: number) => ({
  left,
  top,
  width,
  height,
});

describe("local font routes", () => {
  test("uses a private browser route without exposing the local path", () => {
    const source = localFontRouteUrl(3, "/private/fonts/Example.ttf");
    expect(source).toBe(`${PLAYGROUND_URL}/__folio-parity-font/3.ttf`);
    expect(source).not.toContain("/private/fonts");
    expect(localFontContentType("Example.ttf")).toBe("font/ttf");
  });

  test("rejects unsupported files before launching the browser", () => {
    expect(() => localFontContentType("/private/fonts/Example.bin")).toThrow(
      "unsupported local font format: .bin",
    );
  });
});

describe("unresolvedRoutedFontFaces", () => {
  test("is empty once every expected weight/style has loaded", () => {
    const expected = [
      { family: "Title Face", weight: 400 },
      { family: "Title Face", weight: 700 },
    ];
    const observed = [
      { family: "Title Face", weight: 400, status: "loaded" as const },
      { family: "Title Face", weight: 700, status: "loaded" as const },
    ];

    expect(unresolvedRoutedFontFaces(expected, observed)).toEqual([]);
  });

  test("keeps a family pending while only one of its weights has loaded", () => {
    // Regression: a substitute family's regular weight loading first used to
    // be read as the whole family being ready, so a page could be measured
    // before its bold cut (e.g. a title) swapped in.
    const expected = [
      { family: "Title Face", weight: 400 },
      { family: "Title Face", weight: 700 },
    ];
    const observed = [
      { family: "Title Face", weight: 400, status: "loaded" as const },
    ];

    expect(unresolvedRoutedFontFaces(expected, observed)).toEqual([
      { family: "Title Face", weight: 700 },
    ]);
  });

  test("keeps a face pending while it is still loading or unregistered", () => {
    const expected = [{ family: "Body Face", weight: 400 }];

    expect(
      unresolvedRoutedFontFaces(expected, [
        { family: "Body Face", weight: 400, status: "loading" as const },
      ]),
    ).toEqual(expected);
    expect(unresolvedRoutedFontFaces(expected, [])).toEqual(expected);
  });

  test("treats a face that failed to load as still pending", () => {
    const expected = [{ family: "Body Face", weight: 400 }];

    expect(
      unresolvedRoutedFontFaces(expected, [
        { family: "Body Face", weight: 400, status: "error" as const },
      ]),
    ).toEqual(expected);
  });

  test("matches family case-insensitively and ignores quoting, and normalizes weight/style keywords", () => {
    const expected = [
      { family: "Title Face", weight: "bold", style: "italic" },
    ];

    expect(
      unresolvedRoutedFontFaces(expected, [
        {
          family: '"TITLE FACE"',
          weight: 700,
          style: "italic",
          status: "loaded" as const,
        },
      ]),
    ).toEqual([]);
  });

  test("does not conflate distinct styles of the same family/weight", () => {
    const expected = [
      { family: "Title Face", weight: 400, style: "normal" },
      { family: "Title Face", weight: 400, style: "italic" },
    ];
    const observed = [
      {
        family: "Title Face",
        weight: 400,
        style: "normal",
        status: "loaded" as const,
      },
    ];

    expect(unresolvedRoutedFontFaces(expected, observed)).toEqual([
      { family: "Title Face", weight: 400, style: "italic" },
    ]);
  });
});

describe("clean screenshot style", () => {
  test("hides editor and playground chrome that can overlap a page", () => {
    expect(CLEAN_SCREENSHOT_CSS).toContain('[data-folio-toolbar="true"]');
    expect(CLEAN_SCREENSHOT_CSS).toContain(
      '[data-testid="playground-controls"]',
    );
  });

  test("keeps the page and its document content visible", () => {
    expect(CLEAN_SCREENSHOT_CSS).toContain(".layout-page,");
    expect(CLEAN_SCREENSHOT_CSS).toContain(".layout-page *");
  });

  test("suppresses comment decoration in the matched Final view", () => {
    expect(FINAL_VIEW_SCREENSHOT_CSS).toContain("[data-comment-id]");
    expect(FINAL_VIEW_SCREENSHOT_CSS).toContain(
      "background-color: transparent",
    );
  });
});

describe("review-view projection", () => {
  test("resolves tracked changes for Final without changing All Markup", async () => {
    const fixturePath = `${import.meta.dir}/../../tests/visual/fixtures/tracked-insertion-boundary.docx`;
    const source = await Bun.file(fixturePath).arrayBuffer();
    expect(await countReviewChanges(source)).toBeGreaterThan(0);

    const allMarkup = await projectFolioReviewView(source, "all-markup");
    expect(allMarkup).toBe(source);

    const final = await projectFolioReviewView(source, "final");
    expect(await countReviewChanges(final)).toBe(0);
    expect(await countReviewChanges(source)).toBeGreaterThan(0);
  });
});

describe("screenshot viewport height", () => {
  test("grows enough to paint the tallest page above playground chrome", () => {
    expect(screenshotViewportHeight([1123, 794], 1000)).toBe(1323);
  });

  test("does not shrink an already tall viewport", () => {
    expect(screenshotViewportHeight([1123], 1600)).toBe(1600);
  });

  test("ignores invalid page heights", () => {
    expect(
      screenshotViewportHeight([Number.NaN, Number.POSITIVE_INFINITY], 1000),
    ).toBe(1000);
  });
});

describe("detached page capture retry", () => {
  test("retries virtualized page remounts and returns the fresh capture", async () => {
    let attempts = 0;
    const result = await retryDetachedPageCapture(async () => {
      attempts += 1;
      if (attempts < 3) {
        throw new Error("screenshot: Element is not attached to the DOM");
      }
      return "captured";
    });

    expect(result).toBe("captured");
    expect(attempts).toBe(3);
  });

  test("does not retry unrelated capture failures", async () => {
    let attempts = 0;
    await expect(
      retryDetachedPageCapture(async () => {
        attempts += 1;
        throw new Error("page closed");
      }),
    ).rejects.toThrow("page closed");
    expect(attempts).toBe(1);
  });
});

describe("editor error capture", () => {
  test("extracts an unsupported projection without its React stack", () => {
    expect(
      parseUnsupportedProjectionConsoleError(
        "error",
        "React caught UnsupportedDocxToProseMirrorConversionError: A nested break cannot be projected\n    at Editor",
      ),
    ).toBe(
      "UnsupportedDocxToProseMirrorConversionError: A nested break cannot be projected",
    );
  });

  test("ignores non-error and unrelated console output", () => {
    expect(
      parseUnsupportedProjectionConsoleError(
        "warning",
        "UnsupportedDocxToProseMirrorConversionError: diagnostic only",
      ),
    ).toBeUndefined();
    expect(
      parseUnsupportedProjectionConsoleError("error", "failed to load favicon"),
    ).toBeUndefined();
  });
});

describe("playground startup diagnostics", () => {
  test("includes an early exit code and captured output", () => {
    expect(
      formatServerStartFailure(
        "http://localhost:4200",
        90_000,
        127,
        "vite: not found",
      ),
    ).toBe(
      "playground dev server exited with code 127 before becoming ready at http://localhost:4200\n" +
        "Playground output:\n" +
        "vite: not found",
    );
  });

  test("reports a quiet startup timeout without an empty output section", () => {
    expect(
      formatServerStartFailure("http://localhost:4200", 90_000, undefined, ""),
    ).toBe(
      "playground dev server did not become ready at http://localhost:4200 within 90000ms",
    );
  });

  test("includes captured playground output in navigation failures", () => {
    expect(
      formatNavigationFailure(
        "http://localhost:4200/?file=fixture.docx",
        new Error("goto timed out"),
        "vite transform error",
      ),
    ).toBe(
      "playground navigation failed for http://localhost:4200/?file=fixture.docx: goto timed out\n" +
        "Playground output:\n" +
        "vite transform error",
    );
  });

  test("omits an empty playground output section from navigation failures", () => {
    expect(
      formatNavigationFailure("http://localhost:4200", "connection reset", ""),
    ).toBe(
      "playground navigation failed for http://localhost:4200: connection reset",
    );
  });
});

describe("parseCssFontFamilies", () => {
  test("preserves commas inside quoted family names", () => {
    expect(
      parseCssFontFamilies('"Definitely, Missing Font", Arial, sans-serif'),
    ).toEqual(["Definitely, Missing Font", "Arial", "sans-serif"]);
  });

  test("handles single-quoted and unquoted families", () => {
    expect(parseCssFontFamilies("'Times New Roman', serif")).toEqual([
      "Times New Roman",
      "serif",
    ]);
  });
});

const makeRawLine = (
  overrides: Partial<RawLine> & Pick<RawLine, "text" | "rect">,
): RawLine => ({
  region: "body",
  ...overrides,
});

const makeRawPage = (
  overrides: Partial<RawPage> & Pick<RawPage, "lines">,
): RawPage => ({
  pageNumber: 1,
  domIndex: 0,
  pageRect: rect(0, 0, 816, 1056),
  offsetWidth: 816,
  offsetHeight: 1056,
  ...overrides,
});

describe("meaningfulTextRange", () => {
  test("excludes surrounding whitespace and invisible controls from ink bounds", () => {
    expect(
      meaningfulTextRange("   \u00ad\u200bč. NPU-450/74723/2025 \t"),
    ).toEqual({
      start: 5,
      end: 26,
    });
    expect(meaningfulTextRange(" \t\u00ad\u200b")).toBeNull();
  });
});

describe("computeZoomFactor", () => {
  test("is 1 when offsetWidth matches the visual rect width (no CSS zoom)", () => {
    expect(computeZoomFactor(816, 816)).toBe(1);
  });

  test("reflects a CSS transform zoom (visual rect shrinks relative to layout px)", () => {
    // Page is laid out at 816 layout px but rendered at 50% zoom, so the
    // visual bounding rect is 408px wide; zoomFactor normalizes that back.
    expect(computeZoomFactor(816, 408)).toBe(2);
  });

  test("guards divide-by-zero for a zero-width page rect", () => {
    expect(computeZoomFactor(816, 0)).toBe(1);
  });

  test("guards a negative or non-finite page rect width", () => {
    expect(computeZoomFactor(816, -5)).toBe(1);
    expect(computeZoomFactor(816, Number.NaN)).toBe(1);
  });
});

describe("isPlausibleBaseline", () => {
  test("rejects a zero-width probe that wrapped below the extracted ink row", () => {
    expect(isPlausibleBaseline(190, rect(0, 146, 200, 20))).toBe(false);
  });

  test("keeps a baseline near the extracted ink row", () => {
    expect(isPlausibleBaseline(174, rect(0, 146, 200, 20))).toBe(true);
  });
});

describe("CSS clipping geometry", () => {
  test("parses computed inset shorthand in pixels and percentages", () => {
    expect(parseInsetClipPath("inset(10px 5% 20px)", 200, 100)).toEqual({
      top: 10,
      right: 10,
      bottom: 20,
      left: 10,
    });
    expect(parseInsetClipPath("circle(50%)", 200, 100)).toBeNull();
  });

  test("scales inset clips from layout pixels to transformed visual pixels", () => {
    const ancestor = {
      rect: rect(0, 0, 100, 100),
      offsetWidth: 200,
      offsetHeight: 200,
      clipsX: false,
      clipsY: false,
      clipPath: "inset(80px 0 40px)",
    };

    expect(isFullyClippedByAncestors(rect(10, 10, 50, 10), [ancestor])).toBe(
      true,
    );
    expect(isFullyClippedByAncestors(rect(10, 45, 50, 10), [ancestor])).toBe(
      false,
    );
  });
});

describe("parseFirstFontFamily", () => {
  test("takes the first family and strips double quotes", () => {
    expect(parseFirstFontFamily('"Calibri", "Arial", sans-serif')).toBe(
      "Calibri",
    );
  });

  test("strips single quotes", () => {
    expect(parseFirstFontFamily("'Times New Roman', serif")).toBe(
      "Times New Roman",
    );
  });

  test("passes through an unquoted single family unchanged", () => {
    expect(parseFirstFontFamily("Arial")).toBe("Arial");
  });

  test("returns undefined for missing or empty input", () => {
    expect(parseFirstFontFamily(undefined)).toBeUndefined();
    expect(parseFirstFontFamily("")).toBeUndefined();
  });
});

describe("toPageGeom", () => {
  test("converts px geometry to pt at zoomFactor 1 (no CSS zoom)", () => {
    // PX_TO_PT = 0.75: a page laid out at 816x1056 px is 612x792pt (US Letter).
    const rawPage = makeRawPage({
      lines: [makeRawLine({ text: "Hello", rect: rect(96, 96, 200, 20) })],
    });

    const page = toPageGeom(rawPage);

    expect(page.widthPt).toBeCloseTo(612, 5);
    expect(page.heightPt).toBeCloseTo(792, 5);
    expect(page.lines).toHaveLength(1);
    expect(page.lines[0]?.xPt).toBeCloseTo(96 * PX_TO_PT, 5);
    expect(page.lines[0]?.yPt).toBeCloseTo(96 * PX_TO_PT, 5);
    expect(page.lines[0]?.widthPt).toBeCloseTo(200 * PX_TO_PT, 5);
    expect(page.lines[0]?.heightPt).toBeCloseTo(20 * PX_TO_PT, 5);
  });

  test("converts an extracted baseline to page-relative points", () => {
    const rawPage = makeRawPage({
      pageRect: rect(100, 50, 816, 1056),
      lines: [
        makeRawLine({
          text: "Hello",
          rect: rect(196, 146, 200, 20),
          baselineTop: 162,
        }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines[0]?.baselinePt).toBeCloseTo((162 - 50) * PX_TO_PT, 5);
  });

  test("omits a baseline probe that wrapped onto the following visual row", () => {
    const rawPage = makeRawPage({
      pageRect: rect(100, 50, 816, 1056),
      lines: [
        makeRawLine({
          text: "Full line",
          rect: rect(196, 146, 200, 20),
          baselineTop: 190,
        }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines[0]?.baselinePt).toBeUndefined();
  });

  test("normalizes coordinates against a CSS-zoomed page (zoomFactor != 1)", () => {
    // Page laid out at 816 layout px, rendered at 50% zoom (visual rect
    // 408px wide). A line whose visual left edge is 48px from the visual
    // page left should resolve to the same pt offset as if unzoomed: 48px
    // visual * zoomFactor(2) * PX_TO_PT = 72pt, matching a 96px layout
    // offset at zoomFactor 1 (96 * 0.75 = 72pt).
    const rawPage = makeRawPage({
      pageRect: rect(100, 50, 408, 528),
      offsetWidth: 816,
      offsetHeight: 1056,
      lines: [makeRawLine({ text: "Zoomed", rect: rect(148, 74, 100, 10) })],
    });

    const page = toPageGeom(rawPage);

    expect(page.widthPt).toBeCloseTo(612, 5);
    expect(page.lines[0]?.xPt).toBeCloseTo(72, 5);
    expect(page.lines[0]?.yPt).toBeCloseTo(36, 5);
    expect(page.lines[0]?.widthPt).toBeCloseTo(150, 5);
  });

  test("drops zero-size lines", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({ text: "Visible", rect: rect(0, 0, 100, 10) }),
        makeRawLine({ text: "Zero width", rect: rect(0, 0, 0, 10) }),
        makeRawLine({ text: "Zero height", rect: rect(0, 0, 100, 0) }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines).toHaveLength(1);
    expect(page.lines[0]?.text).toBe("Visible");
  });

  test("drops lines fully clipped by an overflow ancestor", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({ text: "Visible", rect: rect(0, 0, 100, 10) }),
        makeRawLine({
          text: "Clipped",
          rect: rect(0, 20, 100, 10),
          fullyClipped: true,
        }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines.map((line) => line.text)).toEqual(["Visible"]);
  });

  test("drops lines fully excluded by a CSS inset clip path", () => {
    const clippingAncestor = {
      rect: rect(0, 0, 100, 100),
      offsetWidth: 100,
      offsetHeight: 100,
      clipsX: false,
      clipsY: true,
      clipPath: "inset(60px 0 0)",
    };
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({
          text: "Clipped",
          rect: rect(0, 20, 100, 10),
          clippingAncestors: [clippingAncestor],
        }),
        makeRawLine({
          text: "Visible",
          rect: rect(0, 70, 100, 10),
          clippingAncestors: [clippingAncestor],
        }),
      ],
    });

    expect(toPageGeom(rawPage).lines.map((line) => line.text)).toEqual([
      "Visible",
    ]);
  });

  test("drops lines whose normalized text is empty (whitespace-only / soft hyphen only)", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({ text: "   ", rect: rect(0, 0, 100, 10) }),
        makeRawLine({ text: "­​", rect: rect(0, 20, 100, 10) }),
        makeRawLine({ text: "Kept", rect: rect(0, 40, 100, 10) }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines).toHaveLength(1);
    expect(page.lines[0]?.normText).toBe("Kept");
  });

  test("sorts lines by (yPt, xPt)", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({ text: "second-line-right", rect: rect(50, 20, 40, 10) }),
        makeRawLine({ text: "first-line", rect: rect(0, 0, 40, 10) }),
        makeRawLine({ text: "second-line-left", rect: rect(0, 20, 40, 10) }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines.map((line) => line.text)).toEqual([
      "first-line",
      "second-line-left",
      "second-line-right",
    ]);
  });

  test("maps region straight through from the raw line", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({
          text: "Header text",
          rect: rect(0, 0, 40, 10),
          region: "header",
        }),
        makeRawLine({
          text: "Body text",
          rect: rect(0, 20, 40, 10),
          region: "body",
        }),
        makeRawLine({
          text: "Footer text",
          rect: rect(0, 40, 40, 10),
          region: "footer",
        }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines.map((line) => line.region)).toEqual([
      "header",
      "body",
      "footer",
    ]);
  });

  test("preserves table-cell visual groups", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({
          text: "Cell text",
          rect: rect(0, 0, 40, 10),
          visualGroup: "table-cell:3",
        }),
      ],
    });

    expect(toPageGeom(rawPage).lines.at(0)?.visualGroup).toBe("table-cell:3");
  });

  test("preserves logical line groups", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({
          text: "Segment",
          rect: rect(96, 96, 200, 20),
          logicalLineGroup: "layout-line:4",
        }),
      ],
    });

    expect(toPageGeom(rawPage).lines.at(0)?.logicalLineGroup).toBe(
      "layout-line:4",
    );
  });

  test("derives segment direction symmetrically from first-strong text", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({ text: "عنوان عربي", rect: rect(0, 0, 40, 10) }),
        makeRawLine({ text: "https://example.com", rect: rect(0, 20, 40, 10) }),
        makeRawLine({ text: "(...) 123", rect: rect(0, 40, 40, 10) }),
      ],
    });

    expect(toPageGeom(rawPage).lines.map((line) => line.direction)).toEqual([
      "rtl",
      "ltr",
      "unknown",
    ]);
  });

  test("computes fontName/fontSizePt from raw px values, omitting when absent", () => {
    const rawPage = makeRawPage({
      lines: [
        makeRawLine({
          text: "Styled",
          rect: rect(0, 0, 40, 10),
          fontFamilyRaw: '"Times New Roman", serif',
          fontSizePx: 16,
        }),
        makeRawLine({ text: "Unstyled", rect: rect(0, 20, 40, 10) }),
      ],
    });

    const page = toPageGeom(rawPage);

    expect(page.lines[0]?.fontName).toBe("Times New Roman");
    expect(page.lines[0]?.fontSizePt).toBeCloseTo(12, 5);
    expect(page.lines[1]?.fontName).toBeUndefined();
    expect(page.lines[1]?.fontSizePt).toBeUndefined();
  });

  test("preserves the raw page number", () => {
    const rawPage = makeRawPage({
      pageNumber: 3,
      lines: [makeRawLine({ text: "Page three", rect: rect(0, 0, 40, 10) })],
    });

    expect(toPageGeom(rawPage).number).toBe(3);
  });
});

describe("editor readiness wait failures", () => {
  const timeoutMessage = "folio never painted a .layout-page element";

  test("reports a genuine wait timeout with the timeout message", () => {
    const timeout = new Error(
      "page.waitForFunction: Timeout 90000ms exceeded.",
    );
    timeout.name = "TimeoutError";
    const failure = editorWaitFailure(timeout, timeoutMessage);
    expect(failure).toBeInstanceOf(FolioExtractError);
    expect(failure.message).toBe(timeoutMessage);
  });

  test("keeps the cause when the page navigates during the wait", () => {
    const failure = editorWaitFailure(
      new Error(
        "page.waitForFunction: Execution context was destroyed, most likely because of a navigation",
      ),
      timeoutMessage,
    );
    expect(failure).toBeInstanceOf(FolioExtractError);
    expect(failure.message).toContain("Execution context was destroyed");
    expect(failure.message).not.toContain(timeoutMessage);
  });

  test("passes editor failures through unchanged", () => {
    const editorFailure = new FolioExtractError("folio editor failed: boom");
    expect(editorWaitFailure(editorFailure, timeoutMessage)).toBe(
      editorFailure,
    );
  });
});

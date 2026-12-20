import { describe, expect, spyOn, test } from "bun:test";

import { getMeasurementFont } from "../layout-engine/measure/measureHelpers";
import { toProseDoc } from "../prosemirror";
import { schema } from "../prosemirror/schema";
import { createEmptyDocument } from "../utils/createDocument";
import * as fontResolver from "../utils/fontResolver";
import { ScriptedFontSet } from "./__tests__/scriptedFontSet";
import {
  collectInitialLayoutFontFaces,
  collectInitialLayoutFontFamilies,
  collectLayoutText,
  readFontSetSignature,
  waitForInitialLayoutFonts,
} from "./fontReadiness";

describe("initial layout font loading", () => {
  test("a loaded face can enter the measured set and change families without being replaced", () => {
    const set = new ScriptedFontSet();
    const face = set.faces.at(0);
    if (!face) throw new TypeError("Expected a scripted font face");
    const unloaded = readFontSetSignature(set);
    const family = "Synthetic Descriptor Test";
    Object.assign(face, { family, status: "loaded" });
    expect(readFontSetSignature(set)).toBe(unloaded);
    getMeasurementFont({ fontFamily: family, fontSize: 11 });
    const measured = readFontSetSignature(set);
    expect(measured).not.toBe(unloaded);
    expect(readFontSetSignature(set)).toBe(measured);
    getMeasurementFont({ fontFamily: "Calibri", fontSize: 11 });
    Object.assign(face, { family: "Carlito" });
    expect(readFontSetSignature(set)).not.toBe(measured);
    Object.assign(face, { family: "Unrelated Descriptor Test" });
    expect(readFontSetSignature(set)).toBe(unloaded);
  });

  test("loads only document-driven font families plus metric-compatible fallbacks", () => {
    const document = createEmptyDocument({ initialText: "Hello" });
    const pmDoc = toProseDoc(document);

    const families = collectInitialLayoutFontFamilies(document, pmDoc);

    expect(families).toContain("Arial");
    expect(families).toContain("Arimo");
    // The face for text that names no font is always ready.
    expect(families).toContain("Times New Roman");
    expect(families).toContain("Tinos");
    expect(families).not.toContain("Calibri");
    expect(families).not.toContain("Cambria");
    expect(families).not.toContain("Courier New");
  });

  test("does not load unused italic font faces for plain document text", () => {
    const document = createEmptyDocument({ initialText: "Hello" });
    const pmDoc = toProseDoc(document);

    const faces = collectInitialLayoutFontFaces(document, pmDoc).map(
      fontFaceKey,
    );

    expect(faces).toContain("Arial|normal|400");
    expect(faces).toContain("Arimo|normal|400");
    expect(faces).not.toContain("Arial|italic|400");
    expect(faces).not.toContain("Arimo|italic|700");
  });

  test("loads only used bold and italic font faces", () => {
    const bold = schema.marks["bold"]?.create();
    const fontFamily = schema.marks["fontFamily"]?.create({
      ascii: "Cambria",
      hAnsi: "Cambria",
    });
    if (!bold || !fontFamily) {
      throw new Error("Expected bold and fontFamily marks in schema");
    }

    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("Bold Cambria", [bold, fontFamily]),
      ]),
    ]);

    const faces = collectInitialLayoutFontFaces(null, pmDoc).map(fontFaceKey);

    expect(faces).toContain("Cambria|normal|700");
    expect(faces).toContain("Caladea|normal|700");
    expect(faces).not.toContain("Cambria|italic|400");
    expect(faces).not.toContain("Cambria|italic|700");
  });

  test("loads the metric-compatible fallback for Aptos before layout", () => {
    const fontFamily = schema.marks["fontFamily"]?.create({
      ascii: "Aptos",
      hAnsi: "Aptos",
    });
    if (!fontFamily) {
      throw new Error("Expected fontFamily mark in schema");
    }

    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Aptos text", [fontFamily])]),
    ]);

    const faces = collectInitialLayoutFontFaces(null, pmDoc).map(fontFaceKey);

    expect(faces).toContain("Aptos|normal|400");
    expect(faces).toContain("Lato|normal|400");
  });

  test("waits for a document font's alternate face and its resolved stack", () => {
    const document = createEmptyDocument({ initialText: "Hello" });
    document.package.fontTable = {
      fonts: [{ name: "Brand Sans", altName: "Calibri" }],
    };
    const fontFamily = schema.marks["fontFamily"]?.create({
      ascii: "Brand Sans",
      hAnsi: "Brand Sans",
    });
    if (!fontFamily) {
      throw new Error("Expected fontFamily mark in schema");
    }
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Brand text", [fontFamily])]),
    ]);

    const families = collectInitialLayoutFontFamilies(document, pmDoc);

    expect(families).toContain("Brand Sans");
    expect(families).toContain("Calibri");
    expect(families).toContain("Carlito");
  });

  test("loads the metric fallback selected by document font-table facts", () => {
    const document = createEmptyDocument({ initialText: "Ledger text" });
    document.package.fontTable = {
      fonts: [{ name: "LedgerFace", family: "roman", pitch: "variable" }],
    };
    const fontFamily = schema.marks["fontFamily"]?.create({
      ascii: "LedgerFace",
      hAnsi: "LedgerFace",
    });
    if (!fontFamily) {
      throw new Error("Expected fontFamily mark in schema");
    }
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("Ledger text", [fontFamily]),
      ]),
    ]);

    const families = collectInitialLayoutFontFamilies(document, pmDoc);

    expect(families).toContain("LedgerFace");
    expect(families).toContain("Times New Roman");
  });

  test("combines inherited text formatting with explicit marks", () => {
    const bold = schema.marks["bold"]?.create();
    if (!bold) {
      throw new Error("Expected bold mark in schema");
    }

    const pmDoc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          defaultTextFormatting: {
            fontFamily: { ascii: "Cambria", hAnsi: "Cambria" },
            italic: true,
          },
        },
        [schema.text("Bold inherited italic", [bold])],
      ),
    ]);

    const faces = collectInitialLayoutFontFaces(null, pmDoc).map(fontFaceKey);

    expect(faces).toContain("Cambria|italic|700");
    expect(faces).toContain("Caladea|italic|700");
  });

  test("loads the complex-script face with its independent emphasis", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          listMarker: "ا.",
          listMarkerFormatting: {
            fontFamily: { ascii: "Cambria", cs: "Noto Sans Arabic" },
            bold: true,
            boldCs: false,
            italic: false,
            italicCs: true,
          },
        },
        [schema.text("بند")],
      ),
    ]);

    const faces = collectInitialLayoutFontFaces(null, pmDoc).map(fontFaceKey);

    expect(faces).toContain("Cambria|normal|700");
    expect(faces).toContain("Noto Sans Arabic|italic|400");
  });

  test("needs no fonts when the document font set is unavailable (SSR/headless)", async () => {
    // Under the bun runner `document` is undefined, so getDocumentFontSet()
    // returns null: the gate must resolve rather than block the first layout
    // forever in a non-browser host, and the font set never changes.
    const document = createEmptyDocument({ initialText: "Hello" });
    expect(
      await waitForInitialLayoutFonts(document, toProseDoc(document)),
    ).toBe(true);
    expect(readFontSetSignature()).toBe(readFontSetSignature());
  });

  // Word writes the Arabic and Hebrew face into `w:cs` and the CJK face into
  // `w:eastAsia`, not into ascii/hAnsi. Collecting only the Latin slots left the
  // first layout measuring a fallback for exactly the scripts whose advances
  // differ most from it, and the painted result then disagreed with it.
  test.each([
    ["cs", "Noto Sans Arabic"],
    ["eastAsia", "Noto Sans JP"],
  ])("waits for the %s font slot", (slot, family) => {
    const fontFamily = schema.marks["fontFamily"]?.create({ [slot]: family });
    if (!fontFamily) {
      throw new Error("Expected a fontFamily mark in schema");
    }
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("text", [fontFamily])]),
    ]);

    expect(collectInitialLayoutFontFamilies(null, pmDoc)).toContain(family);
  });

  // The 64px measure/paint divergence this fixed: every resolved stack ends with
  // folio's bundled Arabic face, so an authored "Arial" run paints its Arabic in
  // that face. Waiting only for authored names released the first layout before
  // it had loaded, and the measurement taken then disagreed with what was drawn.
  test("waits for the substitutes and fallbacks the renderer actually uses", () => {
    const fontFamily = schema.marks["fontFamily"]?.create({
      ascii: "Arial",
      hAnsi: "Arial",
    });
    if (!fontFamily) {
      throw new Error("Expected a fontFamily mark in schema");
    }
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("text", [fontFamily])]),
    ]);

    const families = collectInitialLayoutFontFamilies(null, pmDoc);

    // The authored name, its metric-compatible substitute, and the script
    // fallback the resolver appends.
    expect(families).toContain("Arial");
    expect(families).toContain("Arimo");
    expect(families).toContain("Amiri");
    // Generic CSS families are not loadable faces and must not be requested.
    expect(families).not.toContain("sans-serif");
  });

  test("a quoted stack entry containing a comma stays one family", () => {
    const fontFamily = schema.marks["fontFamily"]?.create({
      ascii: "Foo, Bar",
      hAnsi: "Foo, Bar",
    });
    if (!fontFamily) {
      throw new Error("Expected a fontFamily mark in schema");
    }
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("text", [fontFamily])]),
    ]);

    const families = collectInitialLayoutFontFamilies(null, pmDoc);

    expect(families).toContain("Foo, Bar");
    expect(families).not.toContain("Foo");
    expect(families).not.toContain("Bar");
  });

  test.each([
    { marker: "", header: "", extended: false },
    { marker: "ř", header: "", extended: true },
    { marker: "", header: "ř", extended: true },
  ])(
    "shares directly formatted letters only when reused by another story or marker ($marker, $header)",
    async ({ marker, header, extended }) => {
      const document = createEmptyDocument();
      document.package.styles?.styles.push({
        styleId: "Emphasis",
        type: "character",
        rPr: {
          italic: true,
          fontFamily: { ascii: "Calibri", hAnsi: "Calibri" },
        },
      });
      document.package.headers = new Map([
        [
          "rIdHeader",
          {
            type: "header",
            hdrFtrType: "default",
            content: createEmptyDocument({ initialText: header }).package
              .document.content,
          },
        ],
      ]);
      const pmDoc = schema.node("doc", null, [
        schema.node("paragraph", { listMarker: marker }, [
          schema.text("řΩ", [
            schema.mark("fontFamily", { ascii: "Calibri", hAnsi: "Calibri" }),
            schema.mark("runFormattingOverride", {
              directFontProperties: ["fontFamily"],
            }),
          ]),
        ]),
      ]);
      const fontSet = new ScriptedFontSet();
      const settled = waitForInitialLayoutFonts(document, pmDoc, fontSet);
      for (const face of fontSet.pending()) fontSet.complete(face);
      expect(await settled).toBe(true);
      const loaded = (family: string) =>
        fontSet.faces
          .filter((face) => face.family === family && face.status === "loaded")
          .map((face) => face.subset);
      expect(
        fontSet.faces
          .filter(
            (face) =>
              face.family === "Carlito" &&
              face.status === "loaded" &&
              face.subset === "latin-ext",
          )
          .map((face) => face.style)
          .toSorted(),
      ).toEqual(["italic", "normal"]);
      expect(loaded("Tinos")).toContain("latin");
      expect(loaded("Tinos")).toContain("greek");
      expect(loaded("Tinos").includes("latin-ext")).toBe(extended);
    },
  );

  // A bundled face is a set of `unicode-range` subsets and `FontFaceSet.load`
  // fetches only those covering the text it is given: loading without the
  // document's characters fetched the Latin subset alone, so the first layout
  // measured Czech, Greek and Cyrillic in a fallback.
  test("waits for every subset the text of each story needs", async () => {
    const storyParagraph = (text: string) => {
      const [paragraph] = createEmptyDocument({ initialText: text }).package
        .document.content;
      if (!paragraph) {
        throw new Error("Expected a paragraph");
      }
      return paragraph;
    };
    const document = createEmptyDocument({
      initialText: "Dodavatel dodá zboží",
    });
    document.package.headers = new Map([
      [
        "rIdHeader",
        {
          type: "header",
          hdrFtrType: "default",
          content: [storyParagraph("Αγαθά")],
        },
      ],
    ]);
    document.package.footnotes = [
      { type: "footnote", id: 1, content: [storyParagraph("Поставщик")] },
    ];
    const fontSet = new ScriptedFontSet();

    const settled = waitForInitialLayoutFonts(
      document,
      toProseDoc(document),
      fontSet,
    );
    for (const face of fontSet.pending()) {
      fontSet.complete(face);
    }

    expect(await settled).toBe(true);
    const loadedTinos = fontSet.faces
      .filter(
        (face) =>
          face.family === "Tinos" &&
          face.style === "normal" &&
          face.weight === 400 &&
          face.status === "loaded",
      )
      .map((face) => face.subset);
    expect(loadedTinos.toSorted()).toEqual([
      "cyrillic",
      "greek",
      "latin",
      "latin-ext",
    ]);
  });

  test("always includes the default layout font family for a null document model", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("plain")]),
    ]);
    expect(collectInitialLayoutFontFamilies(null, pmDoc)).toContain(
      "Times New Roman",
    );
  });
});

describe("initial layout font collection cost", () => {
  const cambriaParagraphs = (count: number) => {
    const bold = schema.marks["bold"]?.create();
    const cambria = schema.marks["fontFamily"]?.create({
      ascii: "Cambria",
      hAnsi: "Cambria",
    });
    if (!bold || !cambria) {
      throw new Error("Expected bold and fontFamily marks in schema");
    }
    return schema.node(
      "doc",
      null,
      Array.from({ length: count }, (_, index) =>
        schema.node("paragraph", null, [
          schema.text(`plain ${index} `),
          schema.text("Cambria", [cambria]),
          schema.text(" bold Cambria", [bold, cambria]),
        ]),
      ),
    );
  };

  test("resolves each font family once, however many runs name it", () => {
    const resolve = spyOn(fontResolver, "resolveFontFamily");
    try {
      const short = collectInitialLayoutFontFaces(null, cambriaParagraphs(2));
      const shortCalls = resolve.mock.calls.length;
      resolve.mockClear();
      const long = collectInitialLayoutFontFaces(null, cambriaParagraphs(400));

      expect(resolve.mock.calls.length).toBe(shortCalls);
      expect(long.map(fontFaceKey)).toEqual(short.map(fontFaceKey));
      expect(long.map(fontFaceKey)).toContain("Cambria|normal|700");
      expect(long.map(fontFaceKey)).toContain("Caladea|normal|400");
    } finally {
      resolve.mockRestore();
    }
  });

  test("collects each character once, in first-seen order", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("ba\u00e9\tab \u{1f600}b")]),
      schema.node("paragraph", null, [
        schema.text("\ud800x\u{1f600}\u{1f601}"),
      ]),
    ]);

    expect(collectLayoutText(null, pmDoc)).toBe(
      " ba\u00e9\u{1f600}\ud800x\u{1f601}",
    );
  });
});

function fontFaceKey(face: {
  family: string;
  style: string;
  weight: number;
}): string {
  return `${face.family}|${face.style}|${face.weight}`;
}

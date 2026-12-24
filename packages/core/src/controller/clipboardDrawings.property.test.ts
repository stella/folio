/**
 * What a shape or a text box is painted with is the copied drawing's, not the
 * clipboard HTML's reading of it: within its document a copy saves the same
 * shape properties, and in a document with another theme and color mapping it
 * paints the same colors.
 */

import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import type { Node as ProseNode } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  createCanonicalEditorHarness,
  saveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  boxXml,
  colorElement,
  NAMESPACES,
  openBox,
  SCHEME,
  type Structure,
  structure,
} from "../__tests__/drawingColorPackages";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { findAllDeep, parseXmlDocument } from "../docx/xmlParser";
import { expectShapeAttrs, expectTextBoxAttrs } from "../prosemirror/attrs";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document } from "../types/document";
import { resolveDrawingColor } from "../utils/colorResolver";
import {
  type CanonicalCopy,
  canonicalCopy,
  prepareCanonicalDrop,
  prepareCanonicalPaste,
} from "./canonicalClipboard";

setDefaultTimeout(propertyTestTimeout(30_000));

const MAPPINGS = [
  "",
  '<w:clrSchemeMapping w:bg1="dark1" w:t1="light1" w:bg2="accent2" w:t2="accent3"/>',
] as const;

/** Another theme: every slot differs from the source's. */
const OTHER_SCHEME = {
  dk1: "300000",
  lt1: "FFEEEE",
  dk2: "400000",
  lt2: "FFDDDD",
  accent1: "C00000",
  accent2: "C10000",
  accent3: "C20000",
  accent4: "C30000",
  accent5: "C40000",
  accent6: "C50000",
  hlink: "C60000",
  folHlink: "C70000",
} as const satisfies Record<keyof typeof SCHEME, string>;

const percent = fc.integer({ min: 0, max: 100_000 });

/** A gradient with what the model has no field for around its stops. */
const gradientFill = fc
  .record({
    first: colorElement,
    second: colorElement,
    rotates: fc.constantFrom("", ' rotWithShape="0"', ' rotWithShape="1"'),
    direction: fc.oneof(
      percent.map((edge) => `<a:lin ang="${edge}" scaled="0"/>`),
      fc
        .tuple(percent, percent)
        .map(
          ([left, top]) =>
            `<a:path path="circle"><a:fillToRect l="${left}" t="${top}"/></a:path>`,
        ),
    ),
    tile: fc.oneof(
      fc.constant(""),
      percent.map((edge) => `<a:tileRect r="${edge}"/>`),
    ),
  })
  .map(
    ({ first, second, rotates, direction, tile }) =>
      `<a:gradFill${rotates}><a:gsLst><a:gs pos="0">${first}</a:gs>` +
      `<a:gs pos="100000">${second}</a:gs></a:gsLst>${direction}${tile}</a:gradFill>`,
  );

const drawing = fc.record({
  fill: fc.oneof(
    colorElement.map((color) => `<a:solidFill>${color}</a:solidFill>`),
    gradientFill,
  ),
  line: colorElement,
  textless: fc.boolean(),
  alternateContent: fc.boolean(),
  mapping: fc.constantFrom(...MAPPINGS),
});

const savedXml = async (document: Document): Promise<string> => {
  const { bytes } = await saveCanonicalHarnessDocument(document);
  const zip = await ZipArchive.read(bytes);
  return (
    (await zip.entry("word/document.xml")?.text()) ??
    panic("The saved package has no main part.")
  );
};

/** The markup of each drawing's shape properties, as saved. */
const shapeProperties = (xml: string): string[] =>
  xml.match(/<wps:spPr\b.*?<\/wps:spPr>/gsu) ?? [];

const shapePropertyTrees = (xml: string): Structure[] =>
  findAllDeep(parseXmlDocument(xml), "wps", "spPr").map(structure);

type Paint = {
  name: "shape" | "textBox";
  fill: string | undefined;
  stops: (string | undefined)[] | undefined;
  line: string | undefined;
};

/**
 * The part of `paint` clipboard HTML carries: a text box states no gradient,
 * and a gradient with a color folio does not read is left out whole.
 */
const paintInHtml = (paint: Paint): Paint => ({
  ...paint,
  stops:
    paint.name === "shape" && paint.stops?.includes(undefined) === false
      ? paint.stops
      : undefined,
});

/** What each shape and text box paints, through its own document's theme. */
const paintIn = (doc: ProseNode, document: Document): Paint[] => {
  const { theme, settings } = document.package;
  const css = (color: Parameters<typeof resolveDrawingColor>[0]) =>
    resolveDrawingColor(color, theme, settings?.clrSchemeMapping);
  const painted: Paint[] = [];
  doc.descendants((node) => {
    const name = node.type.name;
    if (name !== "shape" && name !== "textBox") return;
    const { fill, outlineColor } =
      name === "shape" ? expectShapeAttrs(node) : expectTextBoxAttrs(node);
    painted.push({
      name,
      fill: css(fill?.color),
      stops: fill?.gradient?.stops.map(({ color }) => css(color)),
      line: css(outlineColor),
    });
  });
  return painted;
};

/** From the first caret of the story to its last. */
const wholeStory = (doc: ProseNode): TextSelection =>
  TextSelection.create(
    doc,
    TextSelection.atStart(doc).from,
    TextSelection.atEnd(doc).to,
  );

/** Copy everything the view shows, as the keyboard does. */
const copyAll = (
  driver: ReturnType<typeof createCanonicalEditorHarness>,
): { data: DataTransfer; copy: CanonicalCopy } => {
  const { anchor, head } = wholeStory(driver.state.doc);
  driver.history.setSelection(anchor, head);
  const copy = canonicalCopy(driver.state);
  const data = new DataTransfer();
  driver.view.dom.dispatchEvent(
    new ClipboardEvent("copy", {
      bubbles: true,
      cancelable: true,
      clipboardData: data,
    }),
  );
  return { data, copy };
};

/** The paste event a browser sends, read through the clipboard's HTML. */
const pasteData = (
  driver: ReturnType<typeof createCanonicalEditorHarness>,
  data: DataTransfer,
): void => {
  driver.view.dom.dispatchEvent(
    new ClipboardEvent("paste", {
      bubbles: true,
      cancelable: true,
      clipboardData: data,
    }),
  );
  expect(driver.refusals).toEqual([]);
};

const LINE = "<w:p><w:r><w:t>Line</w:t></w:r></w:p>";

/** A story with a drawing between two lines of text. */
const storyXml = (box: Parameters<typeof boxXml>[0]): string =>
  LINE + boxXml(box) + LINE;

const caretAtEnd = (
  driver: ReturnType<typeof createCanonicalEditorHarness>,
): void => {
  const end = TextSelection.atEnd(driver.state.doc).head;
  driver.history.setSelection(end, end);
};

/** A mapped scheme color, its key in the mapping, and the slot it defaults to. */
const MAPPED_SLOTS = [
  ["bg1", "bg1", "lt1"],
  ["tx1", "t1", "dk1"],
  ["bg2", "bg2", "lt2"],
  ["tx2", "t2", "dk2"],
] as const;

/** What a paste into `target` reads from the clipboard. */
const PASTES = ["ownCopy", "html"] as const;

describe("copied drawings", () => {
  test("a copy within its document saves the shape properties it was copied with", async () => {
    await assertProperty(
      fc.asyncProperty(
        drawing,
        fc.constantFrom("keyboard", "drag"),
        async ({ mapping, ...box }, gesture) => {
          const document = await openBox("body", storyXml(box), mapping);
          const driver = createCanonicalEditorHarness(document, "editing");
          let copied: Document;
          try {
            if (gesture === "keyboard") {
              const { data } = copyAll(driver);
              caretAtEnd(driver);
              pasteData(driver, data);
              copied = driver.snapshot();
            } else {
              const session = createCanonicalSession(document).unwrap();
              const state = EditorState.create({
                doc: session.projection.doc,
              });
              const all = wholeStory(state.doc);
              const commit = prepareCanonicalDrop({
                session,
                state,
                slice: all.content(),
                target: TextSelection.atEnd(state.doc).head,
                drag: {
                  type: "copy",
                  selection: all,
                  transform: (slice) => slice,
                },
              }).unwrap();
              publishCanonicalProjection({ session, state, commit }).unwrap();
              copied = session.captureSaveSnapshot().document;
            }
          } finally {
            driver.dispose();
          }
          const saved = shapeProperties(await savedXml(copied));
          const [authored] = shapeProperties(await savedXml(document));
          expect(authored).toBeDefined();
          expect(saved).toEqual([authored, authored].map(String));
        },
      ),
      { numRuns: 60, id: "clipboardDrawings.same-document-markup" },
    );
  });

  test("a copy in another document paints the colors of its source", async () => {
    await assertProperty(
      fc.asyncProperty(
        drawing,
        fc.constantFrom(...MAPPINGS),
        fc.constantFrom(...PASTES),
        async ({ mapping, ...box }, targetMapping, paste) => {
          const source = await openBox("body", storyXml(box), mapping);
          const target = await openBox(
            "body",
            LINE,
            targetMapping,
            OTHER_SCHEME,
          );
          const painted = paintIn(toProseDoc(source), source);
          // HTML holds nothing of a drawing folio keeps whole.
          fc.pre(paste !== "html" || painted.length > 0);
          const from = createCanonicalEditorHarness(source, "editing");
          let clipboard: ReturnType<typeof copyAll>;
          try {
            clipboard = copyAll(from);
          } finally {
            from.dispose();
          }
          const into = createCanonicalEditorHarness(target, "editing");
          let pasted: Document;
          try {
            caretAtEnd(into);
            if (paste === "html") {
              pasteData(into, clipboard.data);
              pasted = into.snapshot();
            } else {
              const session = createCanonicalSession(target).unwrap();
              const state = EditorState.create({
                doc: session.projection.doc,
              });
              const commit = prepareCanonicalPaste({
                session,
                state,
                slice: clipboard.copy.slice,
                pasteTarget: TextSelection.atEnd(state.doc).head,
                sourceDocument: source,
                sourceCopy: clipboard.copy,
              }).unwrap();
              publishCanonicalProjection({ session, state, commit }).unwrap();
              pasted = session.captureSaveSnapshot().document;
            }
          } finally {
            into.dispose();
          }
          expect(paintIn(toProseDoc(pasted), pasted)).toEqual(
            paste === "html" ? painted.map(paintInHtml) : painted,
          );
          if (paste === "html") return;

          // Only the theme references change in the markup.
          const { theme, settings } = source.package;
          const resolved = (tree: Structure): Structure => {
            const themeColor =
              tree.name === "a:schemeClr" ? tree.attrs["val"] : undefined;
            const slot =
              themeColor === undefined
                ? undefined
                : MAPPED_SLOTS.find(([token]) => token === themeColor);
            const name =
              slot === undefined
                ? themeColor
                : (settings?.clrSchemeMapping?.[slot[1]] ?? slot[2]);
            const hex = Object.entries(theme?.colorScheme ?? {}).find(
              ([key]) => key === name,
            )?.[1];
            return {
              ...(hex === undefined
                ? tree
                : { name: "a:srgbClr", attrs: { val: String(hex) } }),
              children: tree.children.map(resolved),
            };
          };
          const [expected] = shapePropertyTrees(
            `<w:hdr ${NAMESPACES}>${boxXml(box)}</w:hdr>`,
          );
          expect(shapePropertyTrees(await savedXml(pasted))).toEqual([
            resolved(expected ?? panic("The source has no drawing.")),
          ]);
        },
      ),
      { numRuns: 60, id: "clipboardDrawings.other-document-paint" },
    );
  });
});

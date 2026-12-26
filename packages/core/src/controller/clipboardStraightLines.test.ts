/**
 * A drawing folio keeps as markup pastes into another document with the text
 * around it: by its own markup from the editor's copy, as a modeled shape from
 * the clipboard's HTML alone. One that cannot cross is left out by itself.
 */
import { describe, expect, test } from "bun:test";
import {
  DOMParser,
  DOMSerializer,
  type Node as ProseNode,
  type Slice,
} from "prosemirror-model";
import { AllSelection, EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import { saveCanonicalHarnessDocument } from "../../../../test/canonicalEditorHarness";
import { acquireHarnessDom } from "../../../../test/harnessDom";
import { openBox, SCHEME } from "../__tests__/drawingColorPackages";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { parseDocx } from "../docx/parser";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import type { Document } from "../types/document";
import { canonicalCopy, prepareCanonicalPaste } from "./canonicalClipboard";
import { withStatedDrawingPaint } from "./clipboardDrawings";

const RED = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>';
const STYLE =
  '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"/></wps:style>';

const graphicDrawing = (uri: string, graphic: string): string =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1828800" cy="0"/><wp:docPr id="1" name="Drawing"/>' +
  `<a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing>`;

const shape = ({
  preset = "line",
  properties = "",
  style = "",
}: {
  preset?: string;
  properties?: string;
  style?: string;
}): string =>
  graphicDrawing(
    "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    `<wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="0"/></a:xfrm><a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${properties}</wps:spPr>${style}<wps:bodyPr/></wps:wsp>`,
  );

const choice = (drawings: string): string =>
  `<mc:AlternateContent><mc:Choice Requires="wps">${drawings}</mc:Choice></mc:AlternateContent>`;

const LINE = shape({ properties: `<a:ln w="19050">${RED}</a:ln>` });
const STYLED = shape({ preset: "straightConnector1", style: STYLE });

/** A line's color as the source paints it, and how many lines there are. */
const LINES = [
  { name: "a styled line", xml: choice(STYLED), color: SCHEME.accent1 },
  { name: "a bare line", xml: LINE, color: "C00000" },
  { name: "a bare styled line", xml: STYLED, color: SCHEME.accent1 },
  { name: "an editable line", xml: choice(LINE), color: "C00000" },
  {
    name: "two lines in one Choice",
    xml: choice(LINE + LINE),
    color: "C00000",
  },
  {
    name: "a line with a gradient",
    xml: choice(
      shape({
        properties:
          '<a:ln w="19050"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="00AA00"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000AA"/></a:gs></a:gsLst></a:gradFill></a:ln>',
      }),
    ),
    color: "00AA00",
  },
];

const around = (drawing: string): string =>
  `<w:p><w:r><w:t>Before</w:t></w:r><w:r>${drawing}</w:r><w:r><w:t>After</w:t></w:r></w:p>`;

const TARGET = "<w:p><w:r><w:t>Target</w:t></w:r></w:p>";

const ACCENTS_SWAPPED = { ...SCHEME, accent1: SCHEME.accent2 };

/** What a browser hands back of a slice written to the clipboard. */
const throughHtml = (state: EditorState, slice: Slice): Slice => {
  const release = acquireHarnessDom();
  try {
    const element = document.createElement("div");
    element.append(
      DOMSerializer.fromSchema(state.schema).serializeFragment(slice.content),
    );
    const html = document.createElement("div");
    html.innerHTML = element.innerHTML;
    return DOMParser.fromSchema(state.schema).parseSlice(html);
  } finally {
    release();
  }
};

type Source = "ownCopy" | "html";

/** The color of every line a page of `doc` paints. */
const paintedColors = (doc: ProseNode, { theme }: Document["package"]) =>
  toFlowBlocks(doc, { theme: theme ?? null }).flatMap((block) =>
    block.kind === "paragraph"
      ? block.runs.flatMap((run) =>
          run.kind === "image" && run.preview?.kind === "line"
            ? [run.preview.stroke?.color]
            : [],
        )
      : [],
  );

const pasteAcross = async (drawing: string, from: Source) => {
  const source = await openBox("body", around(drawing));
  const target = await openBox("body", TARGET, "", ACCENTS_SWAPPED);
  const shown = EditorState.create({
    doc: createCanonicalSession(source).unwrap().projection.doc,
  });
  const copy = canonicalCopy(
    shown.apply(shown.tr.setSelection(new AllSelection(shown.doc))),
  );
  const session = createCanonicalSession(target).unwrap();
  const state = EditorState.create({ doc: session.projection.doc });
  const prepared = prepareCanonicalPaste({
    session,
    state,
    slice: throughHtml(state, withStatedDrawingPaint(copy.slice, source)),
    pasteTarget: TextSelection.atEnd(state.doc).head,
    ...(from === "ownCopy" ? { sourceDocument: source, sourceCopy: copy } : {}),
  });
  if (prepared.isErr()) throw prepared.error;
  const { warnings } = prepared.value;
  const published = publishCanonicalProjection({
    session,
    state,
    commit: prepared.value,
  }).unwrap();
  return {
    warnings,
    painted: paintedColors(published.state.doc, target.package),
    ...(await savedAndReopened(session.captureSaveSnapshot().document)),
  };
};

const savedAndReopened = async (document: Document) => {
  const { bytes } = await saveCanonicalHarnessDocument(document);
  const zip = await ZipArchive.read(bytes);
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  const reopened = await parseDocx(
    (await zip.generate({ compression: "store" })).buffer,
    { preloadFonts: false },
  );
  return {
    xml,
    text: createCanonicalSession(reopened).unwrap().projection.doc.textContent,
  };
};

const shapesIn = (xml: string): string[] =>
  xml.match(/<wps:wsp\b.*?<\/wps:wsp>/gsu) ?? [];

const withoutNamespaces = (xml: string): string =>
  xml.replaceAll(/ xmlns:\w+="[^"]*"/gu, "");

describe("a straight line pasted into another document", () => {
  test.each(LINES)(
    "$name crosses with its markup and the text around it",
    async ({ xml: drawing, color }) => {
      const { xml, text, warnings, painted } = await pasteAcross(
        drawing,
        "ownCopy",
      );
      expect(warnings).toEqual([]);
      expect(text).toContain("TargetBeforeAfter");
      const authored = shapesIn(drawing);
      const pasted = shapesIn(withoutNamespaces(xml));
      expect(pasted).toHaveLength(authored.length);
      expect(painted).toEqual(authored.map(() => `#${color}`));
      if (drawing !== choice(LINE)) {
        // Colors are stated as the source's theme gives them.
        expect(pasted).toEqual(
          authored.map((shapeXml) =>
            shapeXml.replaceAll(
              '<a:schemeClr val="accent1"/>',
              `<a:srgbClr val="${SCHEME.accent1}"/>`,
            ),
          ),
        );
      }
      const ids = [...xml.matchAll(/<wp:docPr\b[^>]* id="(\d+)"/gu)].map(
        (match) => match[1],
      );
      expect(new Set(ids).size).toBe(authored.length);
    },
  );

  test.each(LINES)(
    "$name crosses as a shape where only HTML does",
    async ({ xml: drawing, color }) => {
      const { xml, text, warnings, painted } = await pasteAcross(
        drawing,
        "html",
      );
      expect(painted).toEqual(shapesIn(drawing).map(() => `#${color}`));
      expect(warnings).toEqual([]);
      expect(text).toContain("TargetBeforeAfter");
      const pasted = shapesIn(xml);
      expect(pasted).toHaveLength(shapesIn(drawing).length);
      for (const shapeXml of pasted) {
        expect(shapeXml).toMatch(/prst="(?:line|straightConnector1)"/u);
        expect(shapeXml).toContain(`val="${color}"`);
      }
    },
  );
});

/** A chart, whose part the paste is not given. */
const CHART = graphicDrawing(
  "http://schemas.openxmlformats.org/drawingml/2006/chart",
  '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdHeader"/>',
);

describe("a drawing pasted into another document", () => {
  test("without a relationship crosses with its markup, whatever it draws", async () => {
    const { xml, text, warnings } = await pasteAcross(
      shape({
        preset: "rect",
        properties: `<a:ln w="9525">${RED}</a:ln><a:effectLst><a:glow rad="63500"><a:srgbClr val="00AA00"/></a:glow></a:effectLst>`,
      }),
      "ownCopy",
    );
    expect(warnings).toEqual([]);
    expect(text).toContain("TargetBeforeAfter");
    expect(xml).toContain("<a:glow");
  });

  test.each(["ownCopy", "html"] as const)(
    "that cannot cross is left out by itself, from %s",
    async (from) => {
      const { xml, text, warnings } = await pasteAcross(CHART, from);
      expect(warnings.map(({ code, element }) => `${code} ${element}`)).toEqual(
        ["kept-markup-dropped w:drawing"],
      );
      expect(text).toContain("TargetBeforeAfter");
      expect(xml).not.toContain("<w:drawing");
    },
  );
});

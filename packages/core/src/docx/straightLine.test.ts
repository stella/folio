/**
 * A straight line without text is read for painting and saved as it was
 * written: its own markup, whatever wraps it.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { undo } from "prosemirror-history";
import { EditorState, NodeSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import { createReferenceEditorKit } from "../__tests__/createReferenceEditorKit";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { ExtensionManager } from "../prosemirror/extensions/ExtensionManager";
import type { Document, DrawingContent, RunContent } from "../types/document";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import { parseTheme } from "./themeParser";

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
].join(" ");

const RED = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>';
const STYLE =
  '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></wps:style>';

const drawing = ({
  preset = "straightConnector1",
  outline = "",
  style = STYLE,
  extra = "",
}: {
  preset?: string;
  outline?: string;
  style?: string;
  extra?: string;
} = {}): string =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>100001</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>200003</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1828807" cy="0"/><wp:effectExtent l="0" t="0" r="19050" b="19050"/><wp:wrapNone/><wp:docPr id="7" name="Connector 7"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvCnPr/>' +
  `<wps:spPr><a:xfrm flipV="1"><a:off x="0" y="0"/><a:ext cx="1828807" cy="0"/></a:xfrm><a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${outline}${extra}</wps:spPr>${style}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;

const alternateContent = (choice: string): string =>
  `<mc:AlternateContent><mc:Choice Requires="wps">${choice}</mc:Choice><mc:Fallback><w:pict><v:line id="Connector 7" style="position:absolute;flip:y" from="0,0" to="144pt,0" strokecolor="#4472c4"/></w:pict></mc:Fallback></mc:AlternateContent>`;

const open = async (runContent: string): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document ${NAMESPACES}><w:body><w:p w14:paraId="2A000001"><w:r><w:t>Before</w:t></w:r><w:r>${runContent}</w:r></w:p><w:p w14:paraId="2A000002"><w:r><w:t>After</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
  );
  return parseDocx((await zip.generate({ compression: "store" })).buffer, {
    preloadFonts: false,
  });
};

const contentsOf = (document: Document): RunContent[] =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph"
      ? block.content.flatMap((item) =>
          item.type === "run" ? item.content : [],
        )
      : [],
  );

const lineOf = async (runContent: string): Promise<DrawingContent> => {
  const drawings = contentsOf(await open(runContent)).filter(
    (content) => content.type === "drawing",
  );
  expect(drawings).toHaveLength(1);
  return itemAt(drawings, 0);
};

/** The saved line, without the namespace declarations a saved copy may carry. */
const savedLines = async (document: Document): Promise<string[]> => {
  const saved = await repackDocx(document, { updateModifiedDate: false });
  const part =
    (await (await ZipArchive.read(saved)).entry("word/document.xml")?.text()) ??
    panic("A saved package has a document part.");
  const plain = part.replaceAll(/ xmlns:\w+="[^"]*"/gu, "");
  return (
    plain.match(
      /<mc:AlternateContent>.*?<\/mc:AlternateContent>|<w:drawing>.*?<\/w:drawing>/gsu,
    ) ?? []
  );
};

const editorStateOf = (document: Document): EditorState => {
  const manager = new ExtensionManager(createReferenceEditorKit());
  manager.buildSchema();
  manager.initializeRuntime();
  return EditorState.create({
    doc: toProseDoc(document),
    plugins: manager.getPlugins(),
  });
};

describe("reading a straight line without text", () => {
  test("keeps the authored line, its style reference, place and flip", async () => {
    const { image, rawXmlMode } = await lineOf(
      drawing({
        outline: `<a:ln w="12700">${RED}<a:prstDash val="sysDash"/></a:ln>`,
      }),
    );
    expect(rawXmlMode).toBe("preserveOnly");
    expect(image).toMatchObject({
      size: { width: 1_828_807, height: 0 },
      wrap: { type: "inFront" },
      transform: { flipV: true },
      preview: {
        kind: "line",
        outline: { width: 12_700, dash: "sysDash", color: { rgb: "C00000" } },
        styleLine: { index: 2 },
      },
    });
    // The shape fills its line itself: the style's color does not apply.
    expect(image.preview).not.toHaveProperty("styleLine.color");
  });

  test.each([
    { name: "no line of its own", outline: "" },
    { name: "a line that states a width", outline: '<a:ln w="12700"/>' },
  ])("with $name takes the style's color", async ({ outline }) => {
    const { image } = await lineOf(drawing({ outline }));
    expect(image.preview).toMatchObject({
      kind: "line",
      styleLine: { index: 2, color: { themeColor: "accent1" } },
    });
  });

  test.each([
    {
      name: "a gradient",
      fill: '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="00AA00"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000AA"/></a:gs></a:gsLst></a:gradFill>',
    },
    {
      name: "a pattern",
      fill: '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="00AA00"/></a:fgClr><a:bgClr><a:srgbClr val="0000AA"/></a:bgClr></a:pattFill>',
    },
  ])("with $name paints its first color", async ({ fill }) => {
    for (const style of ["", STYLE]) {
      const { image } = await lineOf(
        alternateContent(drawing({ outline: `<a:ln>${fill}</a:ln>`, style })),
      );
      expect(image.preview).toMatchObject({
        kind: "line",
        outline: { color: { rgb: "00AA00" } },
      });
    }
  });

  test("with no fill has no stroke to paint", async () => {
    const { image } = await lineOf(
      drawing({ outline: "<a:ln><a:noFill/></a:ln>" }),
    );
    expect(image.preview).toEqual({ kind: "line" });
  });

  test("the theme's line styles are read in order", () => {
    const theme = parseTheme(
      `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:fmtScheme name="T"><a:lnStyleLst><a:ln w="6350"><a:prstDash val="solid"/></a:ln><a:ln w="12700"><a:prstDash val="dash"/></a:ln><a:ln/></a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>`,
    );
    expect(theme.formatScheme?.lines).toEqual([
      { width: 6350, dash: "solid" },
      { width: 12_700, dash: "dash" },
      {},
    ]);
  });
});

const SAVED = [
  { name: "a bare line", xml: drawing() },
  { name: "a line of the other preset", xml: drawing({ preset: "line" }) },
  {
    name: "a line with arrow heads and a cap",
    xml: drawing({
      outline: `<a:ln w="12700" cap="rnd">${RED}<a:round/><a:headEnd type="oval"/><a:tailEnd type="triangle" w="lg" len="lg"/></a:ln>`,
    }),
  },
  {
    name: "a line with effects",
    xml: drawing({ extra: "<a:effectLst/>" }),
  },
  { name: "a line with a VML fallback", xml: alternateContent(drawing()) },
  { name: "a bare line without a style", xml: drawing({ style: "" }) },
  {
    name: "a line without a style with a VML fallback",
    xml: alternateContent(
      drawing({ style: "", outline: `<a:ln>${RED}</a:ln>` }),
    ),
  },
  {
    name: "two lines in one Choice",
    xml: alternateContent(drawing() + drawing({ preset: "line" })),
  },
];

describe("saving a straight line without text", () => {
  test.each(SAVED)("$name is written back unchanged", async ({ name, xml }) => {
    const document = await open(xml);
    const throughEditor = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    // Beside another drawing, each line is written with its own markup.
    const expected =
      name === "two lines in one Choice"
        ? [drawing(), drawing({ preset: "line" })]
        : [xml];
    expect(await savedLines(document)).toEqual(expected);
    expect(await savedLines(throughEditor)).toEqual(expected);
  });

  test("a deleted line, or its paragraph, comes back with undo", async () => {
    const xml = alternateContent(drawing());
    const document = await open(xml);
    const initial = editorStateOf(document);
    let position: number | undefined;
    initial.doc.descendants((node, at) => {
      if (node.type.name === "image") position = at;
    });
    const at = position ?? panic("The editor holds the line.");
    const selected = initial.apply(
      initial.tr.setSelection(NodeSelection.create(initial.doc, at)),
    );
    const paragraph =
      initial.doc.firstChild ?? panic("The document has a paragraph.");
    for (const removal of [
      selected.tr.deleteSelection(),
      selected.tr.delete(0, paragraph.nodeSize),
    ]) {
      const removed = selected.apply(removal);
      const save = (state: EditorState) =>
        savedLines(
          fromProseDoc(state.doc, document, {
            stylesheetSource: { type: "package" },
          }),
        );
      expect(await save(removed)).toEqual([]);
      let restored = removed;
      expect(
        undo(removed, (transaction) => {
          restored = removed.apply(transaction);
        }),
      ).toBe(true);
      expect(await save(restored)).toEqual([xml]);
    }
  });
});

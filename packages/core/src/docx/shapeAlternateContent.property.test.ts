/**
 * A shape read from `mc:AlternateContent` keeps its `mc:Fallback`.
 *
 * The text-box enrichment and the run parser model a shape from the Choice
 * branch, and the serializer rebuilt it as a bare `w:drawing`, so an unedited
 * save dropped the Fallback (a VML copy of the shape and its text) that
 * consumers without the Choice's namespace render instead (ECMA-376 Part 3).
 *
 * Two laws, over arbitrary text-box text and an optional edit, through the
 * model and through the editor projection:
 * - an unedited shape writes its element back whole;
 * - a text-only edit updates both branches; structural edits do not replay stale fallback markup.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createReferenceEditorKit } from "../__tests__/createReferenceEditorKit";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { ExtensionManager } from "../prosemirror/extensions/ExtensionManager";
import type { Document, Paragraph, ShapeContent } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import {
  drawingFingerprint,
  replayableShapeAlternateContent,
} from "./shapeAlternateContent";
import { captureVerbatimXml } from "./verbatimCapture";
import {
  cloneWithXmlnsDeclarations,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  parseXmlDocument,
  type XmlElement,
} from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NAMESPACES = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
} as const;
const ROOT_NAMESPACES = Object.entries(NAMESPACES)
  .map(([prefix, uri]) => ` xmlns:${prefix}="${uri}"`)
  .join("");
const ROOT_NAMESPACE_BINDINGS = Object.fromEntries(
  Object.entries(NAMESPACES).map(([prefix, uri]) => [`xmlns:${prefix}`, uri]),
);

const anchor = (id: number, name: string, graphic: string): string =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  `<wp:extent cx="1828800" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
  `<wp:wrapNone/><wp:docPr id="${id}" name="${name}"/>` +
  `<a:graphic><a:graphicData uri="${NAMESPACES.wps}">${graphic}</a:graphicData></a:graphic>` +
  "</wp:anchor></w:drawing>";

/**
 * Package paragraph ids, as hosts stamp them at ingest: the editor mints one
 * for a paragraph that has none, which is an edit to the text box.
 */
const HOST_PARA_ID = "2A000001";
const TEXT_BOX_PARA_ID = "2A000002";

const textBoxParagraph = (text: string): string =>
  `<w:p w14:paraId="${TEXT_BOX_PARA_ID}"><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const textBoxAlternateContent = (text: string): string =>
  '<mc:AlternateContent><mc:Choice Requires="wps">' +
  anchor(
    1,
    "Text Box 1",
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/>' +
      '<a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      "</wps:spPr><wps:txbx><w:txbxContent>" +
      textBoxParagraph(text) +
      '</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz"/></wps:wsp>',
  ) +
  '</mc:Choice><mc:Fallback><w:pict><v:shape id="Text Box 1" o:spid="_x0000_s1" ' +
  'type="#_x0000_t202" style="position:absolute;width:144pt;height:36pt">' +
  `<v:textbox><w:txbxContent>${textBoxParagraph(text)}` +
  "</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>";

const CONNECTOR_ALTERNATE_CONTENT =
  '<mc:AlternateContent><mc:Choice Requires="wps">' +
  anchor(
    2,
    "Straight Connector 2",
    '<wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/>' +
      '<a:ext cx="1828800" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>' +
      '<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>' +
      "</wps:spPr><wps:bodyPr/></wps:wsp>",
  ) +
  '</mc:Choice><mc:Fallback><w:pict><v:line id="Straight Connector 2" o:spid="_x0000_s2" ' +
  'style="position:absolute" from="0,0" to="144pt,0" strokeweight=".75pt"/></w:pict>' +
  "</mc:Fallback></mc:AlternateContent>";

const documentXml = (runContent: string): string =>
  `${XML_DECLARATION}<w:document${ROOT_NAMESPACES}><w:body>` +
  `<w:p w14:paraId="${HOST_PARA_ID}"><w:r><w:t>Host</w:t></w:r><w:r>${runContent}</w:r></w:p>` +
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>';

const selfContainedAlternateContent = (xml: string): string => {
  const alternateContent = parseXmlDocument(xml);
  if (alternateContent === null) {
    throw new Error("expected valid AlternateContent XML");
  }
  return captureVerbatimXml(
    cloneWithXmlnsDeclarations(alternateContent, ROOT_NAMESPACE_BINDINGS),
  );
};

const open = async (xml: string): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set("word/document.xml", xml);
  return parseDocx((await zip.generate({ compression: "store" })).buffer, {
    preloadFonts: false,
  });
};

const savedDocumentPart = async (document: Document): Promise<string> => {
  const saved = await repackDocx(document, { updateModifiedDate: false });
  return (
    (await (await ZipArchive.read(saved)).entry("word/document.xml")?.text()) ??
    ""
  );
};

const throughEditor = (document: Document): Document =>
  fromProseDoc(toProseDoc(document), document, {
    stylesheetSource: { type: "package" },
  });

const shapesOf = (document: Document): ShapeContent[] =>
  document.package.document.content
    .filter((block): block is Paragraph => block.type === "paragraph")
    .flatMap((paragraph) => paragraph.content)
    .flatMap((item) => (item.type === "run" ? item.content : []))
    .filter((content): content is ShapeContent => content.type === "shape");

const textOf = (xml: string): string =>
  [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)]
    .map((match) => match[1])
    .join("");

const branchText = (
  alternateContent: string,
  branch: "Choice" | "Fallback",
): string =>
  textOf(
    new RegExp(`<mc:${branch}\\b[\\s\\S]*?</mc:${branch}>`, "u").exec(
      alternateContent,
    )?.[0] ?? "",
  );

const alternateContentsOf = (xml: string): string[] =>
  [
    ...xml.matchAll(/<mc:AlternateContent\b[\s\S]*?<\/mc:AlternateContent>/gu),
  ].map((match) => match[0]);

/** A Fallback that says something else than its Choice misleads every consumer that reads it. */
const expectFallbacksAgree = (xml: string): void => {
  for (const alternateContent of alternateContentsOf(xml)) {
    expect(branchText(alternateContent, "Fallback")).toBe(
      branchText(alternateContent, "Choice"),
    );
  }
};

const descendants = (root: XmlElement): XmlElement[] => {
  const result: XmlElement[] = [];
  const visit = (element: XmlElement): void => {
    for (const child of getChildElements(element)) {
      result.push(child);
      visit(child);
    }
  };
  visit(root);
  return result;
};

/** Replace the text of the first text box's first run, the way an edit to the model would. */
const editTextBoxInModel = (document: Document, text: string): void => {
  const paragraph = shapesOf(document).at(0)?.shape.textBody?.content.at(0);
  const run =
    paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
  const content = run?.type === "run" ? run.content.at(0) : undefined;
  if (content?.type !== "text") {
    throw new Error("expected text in the text box");
  }
  content.text = text;
};

/** An editor state carrying the plugins the real editor runs. */
const editorStateOf = (document: Document): EditorState => {
  const manager = new ExtensionManager(createReferenceEditorKit());
  manager.buildSchema();
  manager.initializeRuntime();
  return EditorState.create({
    doc: toProseDoc(document),
    plugins: manager.getPlugins(),
  });
};

type EditTarget = "textBox" | "host";

/** Type at the start of the text box or of its host paragraph, the way a user would. */
const typeInEditor = (
  document: Document,
  target: EditTarget,
  text: string,
): Document => {
  const state = editorStateOf(document);
  let textPosition: number | undefined;
  state.doc.descendants((node, position) => {
    if (textPosition !== undefined) {
      return false;
    }
    if (node.type.name === (target === "textBox" ? "textBox" : "paragraph")) {
      textPosition = position + (target === "textBox" ? 2 : 1);
      return false;
    }
    return true;
  });
  if (textPosition === undefined) {
    throw new Error(`expected a ${target} node`);
  }
  const edited = state.apply(
    state.tr
      .setSelection(TextSelection.create(state.doc, textPosition))
      .insertText(text),
  );
  return fromProseDoc(edited.doc, document, {
    stylesheetSource: { type: "package" },
  });
};

const safeText = fc.stringMatching(/^[A-Za-z0-9][A-Za-z0-9 ]{0,24}$/u);

describe("a shape read from mc:AlternateContent", () => {
  test(
    "an unedited text box writes its element back whole, through the model and the editor",
    async () => {
      await fc.assert(
        fc.property(safeText, async (text) => {
          const alternateContent = textBoxAlternateContent(text);
          const parsed = await open(documentXml(alternateContent));

          expect(await savedDocumentPart(parsed)).toContain(
            selfContainedAlternateContent(alternateContent),
          );
          expect(await savedDocumentPart(throughEditor(parsed))).toContain(
            selfContainedAlternateContent(alternateContent),
          );
        }),
        propertyConfig({ numRuns: 20 }),
      );
    },
    propertyTestTimeout(120_000),
  );

  test(
    "a text-only model edit updates the VML fallback",
    async () => {
      await fc.assert(
        fc.property(safeText, safeText, async (original, replacement) => {
          fc.pre(original !== replacement);
          const parsed = await open(
            documentXml(textBoxAlternateContent(original)),
          );
          editTextBoxInModel(parsed, replacement);
          const shape = shapesOf(parsed).at(0)?.shape;
          const beforeSave = shape ? structuredClone(shape) : undefined;
          const saved = await savedDocumentPart(parsed);

          const alternateContent = alternateContentsOf(saved).at(0);
          expect(alternateContent).toBeDefined();
          expect(branchText(alternateContent ?? "", "Choice")).toBe(
            replacement,
          );
          expect(branchText(alternateContent ?? "", "Fallback")).toBe(
            replacement,
          );
          expectFallbacksAgree(saved);
          expect(shape).toEqual(beforeSave);
          expect(await savedDocumentPart(parsed)).toBe(saved);
        }),
        propertyConfig({ numRuns: 20 }),
      );
    },
    propertyTestTimeout(120_000),
  );

  test(
    "typing into a text box in the editor updates the VML fallback",
    async () => {
      await fc.assert(
        fc.property(safeText, safeText, async (original, typed) => {
          const parsed = await open(
            documentXml(textBoxAlternateContent(original)),
          );
          const saved = await savedDocumentPart(
            typeInEditor(parsed, "textBox", typed),
          );

          const alternateContent = alternateContentsOf(saved).at(0) ?? "";
          expect(branchText(alternateContent, "Choice")).toBe(
            `${typed}${original}`,
          );
          expect(branchText(alternateContent, "Fallback")).toBe(
            `${typed}${original}`,
          );
          expectFallbacksAgree(saved);
        }),
        propertyConfig({ numRuns: 20 }),
      );
    },
    propertyTestTimeout(120_000),
  );

  test(
    "typing elsewhere in the document keeps the text box's element whole",
    async () => {
      await fc.assert(
        fc.property(safeText, safeText, async (text, typed) => {
          const alternateContent = textBoxAlternateContent(text);
          const parsed = await open(documentXml(alternateContent));
          const saved = await savedDocumentPart(
            typeInEditor(parsed, "host", typed),
          );

          expect(saved).toContain(
            selfContainedAlternateContent(alternateContent),
          );
          expect(textOf(saved)).toBe(`${typed}Host${text}${text}`);
        }),
        propertyConfig({ numRuns: 20 }),
      );
    },
    propertyTestTimeout(120_000),
  );

  test("a shape without a text body keeps its Fallback until it is edited", async () => {
    const parsed = await open(documentXml(CONNECTOR_ALTERNATE_CONTENT));
    expect(await savedDocumentPart(parsed)).toContain(
      selfContainedAlternateContent(CONNECTOR_ALTERNATE_CONTENT),
    );
    expect(await savedDocumentPart(throughEditor(parsed))).toContain(
      selfContainedAlternateContent(CONNECTOR_ALTERNATE_CONTENT),
    );

    const connector = shapesOf(parsed).at(0);
    if (!connector) {
      throw new Error("expected the connector shape");
    }
    connector.shape.size = {
      ...connector.shape.size,
      width: connector.shape.size.width * 2,
    };
    const saved = await savedDocumentPart(parsed);
    expect(saved).not.toContain("mc:AlternateContent");
    expect(saved).toContain('<wp:extent cx="3657600"');
  });

  test("strict source markup is canonically transitional in both synchronized branches", async () => {
    const strictWordNamespace =
      "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const sourceXml = documentXml(textBoxAlternateContent("Before"))
      .replaceAll("w:", "q:")
      .replaceAll("xmlns:w=", "xmlns:q=")
      .replaceAll(NAMESPACES.w, strictWordNamespace);
    const parsed = await open(sourceXml);
    editTextBoxInModel(parsed, "After");
    const saved = await savedDocumentPart(parsed);

    expectFallbacksAgree(saved);
    const parsedOutput = parseXmlDocument(saved);
    expect(parsedOutput).not.toBeNull();
    const alternateContent = descendants(parsedOutput ?? { elements: [] }).find(
      (element) =>
        getNamespaceUri(element) === NAMESPACES.mc &&
        getLocalName(element.name ?? "") === "AlternateContent",
    ) ?? { elements: [] };
    for (const branchName of ["Choice", "Fallback"] as const) {
      const branch = getChildElements(alternateContent).find(
        (element) =>
          getNamespaceUri(element) === NAMESPACES.mc &&
          getLocalName(element.name ?? "") === branchName,
      );
      const bodies = branch
        ? descendants(branch).filter(
            (element) =>
              getLocalName(element.name ?? "") === "txbxContent" &&
              getNamespaceUri(element) === NAMESPACES.w,
          )
        : [];
      const paragraphs = branch
        ? descendants(branch).filter(
            (element) => getLocalName(element.name ?? "") === "p",
          )
        : [];
      expect(bodies).toHaveLength(1);
      expect(bodies[0]?.name).toBe("w:txbxContent");
      expect(paragraphs).toHaveLength(1);
      expect(
        paragraphs.every(
          (element) => getNamespaceUri(element) === NAMESPACES.w,
        ),
      ).toBe(true);
      expect(
        branchText(alternateContentsOf(saved).at(0) ?? "", branchName),
      ).toBe("After");
      expect(
        branchText(alternateContentsOf(saved).at(0) ?? "", branchName),
      ).not.toContain("Before");
    }
  });

  test("run-scoped namespace bindings survive textbox edits without shadowing Choice bindings", async () => {
    const strictWordNamespace =
      "http://purl.oclc.org/ooxml/wordprocessingml/main";
    for (const wordNamespace of [NAMESPACES.w, strictWordNamespace]) {
      const alternateContent = textBoxAlternateContent("Before")
        .replaceAll("w:", "q:")
        .replace(
          '<mc:Choice Requires="wps">',
          '<mc:Choice xmlns:x="urn:choice" Requires="wps">',
        )
        .replace(
          '<wps:cNvSpPr txBox="1"/>',
          '<wps:cNvSpPr txBox="1"><x:metadata/></wps:cNvSpPr>',
        );
      const sourceXml = documentXml(alternateContent)
        .replace(
          `<w:r>${alternateContent}</w:r>`,
          `<w:r xmlns:q="${wordNamespace}" xmlns:x="urn:run">${alternateContent}</w:r>`,
        )
        .replaceAll(NAMESPACES.w, wordNamespace);
      const parsed = await open(sourceXml);
      editTextBoxInModel(parsed, "After");
      const saved = await savedDocumentPart(parsed);

      expect(branchText(alternateContentsOf(saved).at(0) ?? "", "Choice")).toBe(
        "After",
      );
      const parsedOutput = parseXmlDocument(saved);
      expect(parsedOutput).not.toBeNull();
      const metadata = descendants(parsedOutput ?? { elements: [] }).find(
        (element) => getLocalName(element.name ?? "") === "metadata",
      );
      expect(metadata).toBeDefined();
      expect(getNamespaceUri(metadata ?? { name: "" })).toBe("urn:choice");
    }
  });

  test("a branch holding more than the shape is not replayed in its place", async () => {
    // Two text boxes in one Choice become two shapes; replaying the element
    // for each would write both boxes twice.
    const choice = textBoxAlternateContent("first").replace(
      "</mc:Choice>",
      `${/<w:drawing>[\s\S]*<\/w:drawing>/u.exec(textBoxAlternateContent("second"))?.[0] ?? ""}</mc:Choice>`,
    );
    const parsed = await open(documentXml(choice));

    expect(shapesOf(parsed).map((content) => content.alternateContent)).toEqual(
      [undefined, undefined],
    );
    const saved = await savedDocumentPart(parsed);
    expect(textOf(saved)).toBe("Hostfirstsecond");
  });
});

test("a stored two-branch drawing still matches its original canonical spelling", async () => {
  const parsed = await open(documentXml(textBoxAlternateContent("Legacy")));
  const snapshot = structuredClone(parsed);
  const box = shapesOf(snapshot)[0];
  if (!box?.alternateContent) throw new Error("Missing capture");
  const original = box.alternateContent.verbatimXml;
  box.alternateContent.verbatimFingerprint = canonicalJson(box.shape);
  expect(replayableShapeAlternateContent(box)).toBe(original);
  expect(shapesOf(parsed)[0]?.alternateContent).toEqual(box.alternateContent);
  expect(await savedDocumentPart(snapshot)).toContain(original);
});

test("only a captured picture leaves its own comparison texts out", () => {
  const texts = { fingerprint: "f", verbatimFingerprint: "v", other: "o" };
  for (const key of ["xml", "verbatimXml"]) {
    expect(drawingFingerprint({ [key]: "<w:pict/>", ...texts })).toBe(
      canonicalJson({
        [key]: "<w:pict/>",
        fingerprint: null,
        verbatimFingerprint: null,
        other: "o",
      }),
    );
    const whole = { [key]: "<mc:AlternateContent/>", ...texts };
    expect(drawingFingerprint(whole)).toBe(canonicalJson(whole));
  }
});

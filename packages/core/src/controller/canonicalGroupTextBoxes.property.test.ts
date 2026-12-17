/**
 * The text boxes of a shape group are in the group's markup and are lifted out
 * of it to be edited. Whatever a gesture does to the group, a save writes each
 * of its text boxes once, inside it, or none with the group gone.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import type { Node as ProseNode } from "prosemirror-model";
import { EditorState, NodeSelection, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import { assertExactModel } from "../../../../test/exactModel";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { getTrackedChangesFromDoc } from "../ai-edits/read";
import {
  type CanonicalCommit,
  type CanonicalSession,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { visitParagraphRuns } from "../docx/paragraphTraversal";
import { parseDocx } from "../docx/parser";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";
import { canonicalCopy, prepareCanonicalPaste } from "./canonicalClipboard";
import {
  readClipboardPackageParts,
  sliceKeptMarkup,
} from "./canonicalClipboardParts";

setDefaultTimeout(propertyTestTimeout(60_000));

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const GROUP =
  "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
const ROOT_NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  `xmlns:r="${OFFICE}"`,
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  `xmlns:wpg="${GROUP}"`,
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");
const PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
  ),
  (char) => char.charCodeAt(0),
);

type GroupCase = {
  id: number;
  /** Each text box's text; the last one sits a group further down. */
  texts: readonly string[];
  nested: boolean;
  /** A picture beside the text boxes, which names a part. */
  picture: boolean;
};

const frame = (x: number) =>
  `<a:xfrm><a:off x="${x}" y="0"/><a:ext cx="200" cy="100"/></a:xfrm>`;
const textBoxXml = (text: string, index: number): string =>
  `<wps:wsp><wps:cNvPr id="${20 + index}" name="Box ${index}"/><wps:cNvSpPr txBox="1"/><wps:spPr>${frame(index * 250)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;
const groupXml = ({ id, texts, nested, picture }: GroupCase): string => {
  const boxes = texts.map(textBoxXml);
  if (nested)
    boxes.push(
      `<wpg:grpSp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="500"/><a:chOff x="0" y="0"/><a:chExt cx="1000" cy="500"/></a:xfrm></wpg:grpSpPr>${boxes.pop()}</wpg:grpSp>`,
    );
  if (picture)
    boxes.unshift(
      `<pic:pic><pic:nvPicPr><pic:cNvPr id="30" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${frame(750)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`,
    );
  return `<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="7" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>500000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>250000</wp:posOffset></wp:positionV><wp:extent cx="2000000" cy="1000000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Group"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="${GROUP}"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="1000" cy="500"/></a:xfrm></wpg:grpSpPr>${boxes.join("")}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;
};

/** "One", the group and "two" in one paragraph, then "Tail". */
const packageWith = async (group: GroupCase): Promise<Document> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdImage" Type="${OFFICE}/image" Target="media/dot.png"/></Relationships>`,
  );
  zip.set("word/media/dot.png", PNG);
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ROOT_NAMESPACES}><w:body><w:p w14:paraId="10000001"><w:r><w:t>One</w:t></w:r><w:r>${groupXml(group)}</w:r><w:r><w:t>two</w:t></w:r></w:p><w:p w14:paraId="10000002"><w:r><w:t>Tail</w:t></w:r></w:p></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

/** Write `text` into every lifted text box of `document`, as an edit does. */
const editTextBoxes = (document: Document, text: string): void => {
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph") continue;
    visitParagraphRuns(block, (run) => {
      for (const item of run.content) {
        if (item.type !== "shape") continue;
        for (const inner of item.shape.textBody?.content ?? [])
          if (inner.type === "paragraph")
            inner.content = [
              { type: "run", content: [{ type: "text", text }] },
            ];
      }
    });
  }
};

const savedXml = async (session: CanonicalSession): Promise<string> => {
  const { buffer } = await serializeCanonicalSave({
    snapshot: session.captureSaveSnapshot(),
    options: { mode: FOLIO_DOCX_SERIALIZATION_MODE.full },
    featureFlags: { selectiveSave: true },
  });
  const zip = await ZipArchive.read(buffer);
  return (await zip.entry("word/document.xml")?.text()) ?? "";
};

/** The text boxes of each drawing `xml` holds, in order. */
const drawingTextBoxes = (xml: string): string[][] =>
  [...xml.matchAll(/<w:drawing>.*?<\/w:drawing>/gsu)].map(([drawing]) =>
    [...drawing.matchAll(/<w:txbxContent>.*?<w:t[^>]*>([^<]*)<\/w:t>/gsu)].map(
      ([, text]) => text ?? "",
    ),
  );

const positionOf = (
  doc: ProseNode,
  matches: (node: ProseNode) => boolean,
): number => {
  let found = -1;
  doc.descendants((node, position) => {
    if (found < 0 && matches(node)) found = position;
  });
  if (found < 0) throw new TypeError("The document lacks the node.");
  return found;
};

const group: fc.Arbitrary<GroupCase> = fc.record({
  id: fc.integer({ min: 1, max: 9 }),
  texts: fc.uniqueArray(fc.constantFrom("Alpha", "Beta", "Gamma"), {
    minLength: 1,
    maxLength: 3,
  }),
  nested: fc.boolean(),
  picture: fc.boolean(),
});
type Outcome = "editing" | "pending" | "accept" | "reject";
/** The groups a save writes after a gesture, by how its suggestions stand. */
type Groups = Record<Outcome, number>;
const PLACED = { editing: 2, pending: 2, accept: 2, reject: 1 } as const;
const MOVED = { editing: 1, pending: 2, accept: 1, reject: 1 } as const;
/** Gestures whose copy comes from another document; the rest stay in one. */
const GESTURES = [
  { name: "copyDrawing", groups: PLACED },
  { name: "copyParagraph", groups: PLACED },
  { name: "pasteParagraph", groups: PLACED },
  { name: "moveDrawing", groups: MOVED },
  { name: "cutDrawing", groups: MOVED },
  {
    name: "deleteDrawing",
    groups: { editing: 0, pending: 1, accept: 0, reject: 1 },
  },
  {
    name: "splitAfterDrawing",
    groups: { editing: 1, pending: 1, accept: 1, reject: 1 },
  },
] as const satisfies readonly { name: string; groups: Groups }[];
type GestureName = (typeof GESTURES)[number]["name"];

const publish = (
  session: CanonicalSession,
  state: EditorState,
  commit: CanonicalCommit,
): EditorState =>
  publishCanonicalProjection({ session, state, commit }).unwrap().state;

type Performed = { state: EditorState; commits: number };

/** Publish the gesture's edits, each on what the one before left. */
const perform = async ({
  name,
  session,
  state,
  copiedFrom,
  place,
}: {
  name: GestureName;
  session: CanonicalSession;
  state: EditorState;
  copiedFrom: Document;
  place: "tail" | "beside the group";
}): Promise<Performed> => {
  const { doc } = state;
  const image = positionOf(doc, ({ type }) => type.name === "image");
  const tailOf = (current: ProseNode) =>
    positionOf(current, ({ text }) => text === "Tail") + 2;
  const drawing = NodeSelection.create(doc, image);
  switch (name) {
    case "deleteDrawing": {
      // The picture alone, as a key press on it takes it.
      const selected = state.apply(state.tr.setSelection(drawing));
      const commit = session
        .prepareReplace(selected, {
          from: image,
          to: image + 1,
          text: "",
          semantic: "deleteForward",
        })
        .unwrap();
      return { state: publish(session, selected, commit), commits: 1 };
    }
    case "splitAfterDrawing": {
      const caret = state.apply(
        state.tr.setSelection(TextSelection.create(doc, image + 1)),
      );
      const commit = session.prepareSplit(caret).unwrap();
      return { state: publish(session, caret, commit), commits: 1 };
    }
    case "cutDrawing": {
      const selected = state.apply(state.tr.setSelection(drawing));
      const copy = canonicalCopy(selected);
      const sourceDocument = readModel(session.document);
      const cut = publish(
        session,
        selected,
        session
          .prepareReplace(selected, { from: image, to: image + 1, text: "" })
          .unwrap(),
      );
      const commit = prepareCanonicalPaste({
        session,
        state: cut,
        slice: copy.slice,
        pasteTarget: tailOf(cut.doc),
        sourceDocument,
        sourceCopy: copy,
      }).unwrap();
      expect(commit.warnings).toEqual([]);
      return { state: publish(session, cut, commit), commits: 2 };
    }
    case "copyDrawing":
    case "copyParagraph":
    case "pasteParagraph":
    case "moveDrawing": {
      const copied =
        name === "pasteParagraph"
          ? createCanonicalSession(copiedFrom).unwrap().projection.doc
          : doc;
      // Right after the drawing is ahead of its text boxes' anchors.
      const target =
        place === "tail" || name !== "copyDrawing" ? tailOf(doc) : image + 1;
      const range =
        name === "copyDrawing" || name === "moveDrawing"
          ? { from: image, to: image + 1 }
          : {
              from: 0,
              to: positionOf(copied, ({ text }) => text === "Tail") - 1,
            };
      const copy =
        name === "copyDrawing"
          ? canonicalCopy(state.apply(state.tr.setSelection(drawing)))
          : undefined;
      const slice = copy?.slice ?? copied.slice(range.from, range.to);
      const sourceParts = await readClipboardPackageParts({
        document: copiedFrom,
        markup: sliceKeptMarkup(slice),
      });
      const commit = prepareCanonicalPaste({
        session,
        state,
        slice,
        ...(name === "moveDrawing"
          ? { moveTarget: target, moveSource: range }
          : {
              pasteTarget: target,
              // The editor names the session's own document as a copy's source.
              sourceDocument: readModel(
                name === "pasteParagraph" ? copiedFrom : session.document,
              ),
              ...(copy === undefined ? {} : { sourceCopy: copy }),
              ...(sourceParts === undefined ? {} : { sourceParts }),
            }),
      }).unwrap();
      expect(commit.warnings).toEqual([]);
      return { state: publish(session, state, commit), commits: 1 };
    }
    default:
      return name satisfies never;
  }
};

test("a group is saved with each of its text boxes once, inside it, whatever is done to it", async () => {
  await assertProperty(
    fc.asyncProperty(
      group,
      fc.constantFrom(...GESTURES),
      fc.constantFrom("editing" as const, "accept" as const, "reject" as const),
      fc.constantFrom("tail" as const, "beside the group" as const),
      fc.boolean(),
      async (generated, gesture, outcome, place, edited) => {
        const { name } = gesture;
        const source = await packageWith(generated);
        const copiedFrom =
          name === "pasteParagraph" ? await packageWith(generated) : source;
        const texts = edited
          ? generated.texts.map(() => "Edited")
          : [...generated.texts];
        if (edited) {
          editTextBoxes(source, "Edited");
          if (copiedFrom !== source) editTextBoxes(copiedFrom, "Edited");
        }
        const session = createCanonicalSession(source).unwrap();
        session.setMode(
          outcome === "editing"
            ? { type: "editing" }
            : { type: "suggesting", author: "Reviewer" },
        );
        const before = session.document;
        const performed = await perform({
          name,
          session,
          state: EditorState.create({ doc: session.projection.doc }),
          copiedFrom,
          place,
        });
        let { state } = performed;
        const groups = (count: number) =>
          Array.from({ length: count }, () => texts);
        expect(drawingTextBoxes(await savedXml(session))).toEqual(
          groups(gesture.groups[outcome === "editing" ? "editing" : "pending"]),
        );
        if (outcome !== "editing") {
          const resolved = createCanonicalSession(
            readModel(session.document),
          ).unwrap();
          const pending = EditorState.create({ doc: resolved.projection.doc });
          publishCanonicalProjection({
            session: resolved,
            state: pending,
            commit: resolved
              .prepareResolve(pending, {
                revisionIds: getTrackedChangesFromDoc(pending.doc).map(
                  ({ id }) => id,
                ),
                resolution: outcome,
              })
              .unwrap(),
          }).unwrap();
          expect(drawingTextBoxes(await savedXml(resolved))).toEqual(
            groups(gesture.groups[outcome]),
          );
        }
        for (let undo = 0; undo < performed.commits; undo += 1)
          state = publish(session, state, session.prepareUndo(state).unwrap());
        assertExactModel(session.document, before);
      },
    ),
    {
      numRuns: 80,
      id: "a group is saved with each of its text boxes once, inside it, whatever is done to it",
    },
  );
});

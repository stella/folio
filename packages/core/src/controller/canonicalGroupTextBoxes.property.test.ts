/**
 * The text boxes of a shape group are in the group's markup and are lifted out
 * of it to be edited. Whatever a gesture does to a group, beside another group
 * or not, a save writes each group's text boxes once, inside it, or none with
 * the group gone.
 */
import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import { Fragment, type Node as ProseNode, Slice } from "prosemirror-model";
import {
  EditorState,
  NodeSelection,
  type Selection,
  TextSelection,
} from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { ZipArchive } from "@stll/docx-core/zip";

import { assertExactModel } from "../../../../test/exactModel";
import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { getTrackedChangesFromDoc } from "../ai-edits/read";
import {
  type CanonicalCommit,
  type CanonicalSession,
  createCanonicalSession,
  deletionRange,
  isCanonicalJoinBoundary,
  measuredDeletionRange,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { visitParagraphRuns } from "../docx/paragraphTraversal";
import { parseDocx } from "../docx/parser";
import {
  groupDrawingAnchorIdsIn,
  outsideGroupDrawing,
  textBoxAnchorIdOf,
} from "../prosemirror/anchoredTextBoxes";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";
import { bytesToDataUrl } from "../utils/base64";
import {
  type CanonicalCopy,
  canonicalCopy,
  canonicalCopyContent,
  draggedSelection,
  prepareCanonicalDrop,
  prepareCanonicalPaste,
} from "./canonicalClipboard";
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
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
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

/**
 * A drawing that lifts no text boxes though its markup holds a group: a group
 * with a child no preview draws, kept as it was read; or a text box, with a
 * picture for a fallback, holding a group's drawing in its text.
 */
const UNLIFTED_HOSTS = ["declined", "textBox"] as const;
type UnliftedHost = (typeof UNLIFTED_HOSTS)[number];

const unliftedHostXml = (host: UnliftedHost, group: GroupCase): string => {
  const held = groupXml({ ...group, id: group.id + 20 });
  switch (host) {
    case "declined":
      return held.replace("</wpg:wgp>", "<wpg:graphicFrame/></wpg:wgp>");
    case "textBox":
      return `<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="8" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="2000000" cy="1000000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${group.id + 40}" name="Text box"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>${frame(0)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r>${held}</w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2000000" cy="1000000"/><wp:docPr id="${group.id + 60}" name="Fallback"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${group.id + 60}" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${frame(0)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Fallback></mc:AlternateContent>`;
    default:
      return host satisfies never;
  }
};

type PackageOptions = {
  group: GroupCase;
  other?: GroupCase | null;
  /** The text right after the group; none ends its paragraph there. */
  after?: string;
  /** A drawing right before the group. */
  before?: UnliftedHost;
};

/** A package whose body is `body`, with a picture part. */
const packageOf = async (body: string): Promise<Document> => {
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
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ROOT_NAMESPACES}><w:body>${body}</w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

/**
 * "One", the group, `after`, the other group if any and "three" in one
 * paragraph, then "Tail".
 */
const packageWith = async ({
  group,
  other = null,
  after = "two",
  before,
}: PackageOptions): Promise<Document> => {
  const second =
    other === null
      ? ""
      : `<w:r>${groupXml({ ...other, id: other.id + 10 })}</w:r><w:r><w:t>three</w:t></w:r>`;
  return packageOf(
    `<w:p w14:paraId="10000001"><w:r><w:t>One</w:t></w:r>${before === undefined ? "" : `<w:r>${unliftedHostXml(before, group)}</w:r>`}<w:r>${groupXml(group)}</w:r>${after === "" ? "" : `<w:r><w:t>${after}</w:t></w:r>`}${second}</w:p><w:p w14:paraId="10000002"><w:r><w:t>Tail</w:t></w:r></w:p>`,
  );
};

/** Mark the text of every lifted text box of `document` edited, as typing does. */
const EDITED = "*";
const editTextBoxes = (document: Document): void => {
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph") continue;
    visitParagraphRuns(block, (run) => {
      for (const item of run.content) {
        if (item.type !== "shape") continue;
        for (const inner of item.shape.textBody?.content ?? [])
          if (inner.type === "paragraph")
            for (const piece of inner.content)
              if (piece.type === "run")
                for (const text of piece.content)
                  if (text.type === "text") text.text += EDITED;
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

/** The text boxes of each drawing `xml` holds, the drawings in any order. */
const drawingTextBoxes = (xml: string): string[] =>
  [...xml.matchAll(/<w:drawing>.*?<\/w:drawing>/gsu)]
    .map(([drawing]) =>
      [...drawing.matchAll(/<w:txbxContent>.*?<w:t[^>]*>([^<]*)<\/w:t>/gsu)]
        .map(([, text]) => text ?? "")
        .join("|"),
    )
    .toSorted();

const positionsOf = (
  doc: ProseNode,
  matches: (node: ProseNode) => boolean,
): number[] => {
  const found: number[] = [];
  doc.descendants((node, position) => {
    if (matches(node)) found.push(position);
  });
  return found;
};

const positionOf = (
  doc: ProseNode,
  matches: (node: ProseNode) => boolean,
): number => {
  const [found] = positionsOf(doc, matches);
  if (found === undefined) throw new TypeError("The document lacks the node.");
  return found;
};

const isImage = ({ type }: ProseNode) => type.name === "image";

/** The clipboard transforms of an editor that has none. */
const UNTRANSFORMED = (slice: Slice): Slice => slice;

/** Where the caret stands right after the picture at `image` and its anchors. */
const afterAnchors = (doc: ProseNode, image: number): number => {
  let position = image + 1;
  while (doc.resolve(position).nodeAfter?.type.name === "textBoxAnchor")
    position += 1;
  return position;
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
/** The copies of a group a save writes after a gesture, by how its suggestions stand. */
type Groups = Record<Outcome, number>;
const PLACED = { editing: 2, pending: 2, accept: 2, reject: 1 } as const;
const MOVED = { editing: 1, pending: 2, accept: 1, reject: 1 } as const;
const DELETED = { editing: 0, pending: 1, accept: 0, reject: 1 } as const;
const KEPT = { editing: 1, pending: 1, accept: 1, reject: 1 } as const;
/**
 * What each gesture does to the first group, or, for a paragraph, to both.
 * `copyDrawingAcross` and `pasteParagraph` copy from another document; the
 * clipboard carries no picture's markup across, so a group copied through it
 * does not paste. A gesture `AfterPicture` takes a range that starts past the
 * picture, among its text box anchors, and so leaves the group alone.
 */
const GESTURES = [
  { name: "copyDrawing", takes: "drawing", groups: PLACED },
  { name: "dragCopyDrawing", takes: "drawing", groups: PLACED },
  { name: "dragCopyUnselected", takes: "drawing", groups: PLACED },
  { name: "dragMoveUnselected", takes: "drawing", groups: MOVED },
  { name: "copyDrawingAcross", takes: "drawing", groups: KEPT },
  { name: "replaceAfterPicture", takes: "drawing", groups: KEPT },
  { name: "deleteAfterPicture", takes: "drawing", groups: KEPT },
  { name: "copyAfterPicture", takes: "drawing", groups: KEPT },
  { name: "cutAfterPicture", takes: "drawing", groups: KEPT },
  { name: "copyParagraph", takes: "paragraph", groups: PLACED },
  { name: "pasteParagraph", takes: "paragraph", groups: PLACED },
  { name: "moveDrawing", takes: "drawing", groups: MOVED },
  { name: "cutDrawing", takes: "drawing", groups: MOVED },
  { name: "deleteForward", takes: "drawing", groups: DELETED },
  { name: "deleteBackward", takes: "drawing", groups: DELETED },
  { name: "splitAfterDrawing", takes: "drawing", groups: KEPT },
] as const satisfies readonly {
  name: string;
  takes: "drawing" | "paragraph";
  groups: Groups;
}[];
type GestureName = (typeof GESTURES)[number]["name"];

const publish = (
  session: CanonicalSession,
  state: EditorState,
  commit: CanonicalCommit,
): EditorState =>
  publishCanonicalProjection({ session, state, commit }).unwrap().state;

type Performed = { state: EditorState; commits: number };

/**
 * The slice the editor showing `state` reads from the clipboard HTML a copy
 * of `slice` writes, which carries no picture's markup.
 */
const throughClipboard = (state: EditorState, slice: Slice): Slice => {
  const release = acquireHarnessDom();
  try {
    let pasted: Slice | undefined;
    const view = new EditorView(document.createElement("div"), {
      state,
      handlePaste: (_view, _event, read) => {
        pasted = read;
        return true;
      },
    });
    view.pasteHTML(view.serializeForClipboard(slice).dom.innerHTML);
    view.destroy();
    return pasted ?? panic("The clipboard HTML pasted nothing.");
  } finally {
    release();
  }
};

type PasteCopyOptions = {
  session: CanonicalSession;
  state: EditorState;
  copy: CanonicalCopy;
  from: Document;
  target: number;
};

/**
 * Prepare a paste of what `copy` took from `from` into `session` at
 * `target`, read from the clipboard as the editor reads it.
 */
const preparePasteCopy = async ({
  session,
  state,
  copy,
  from,
  target,
}: PasteCopyOptions) => {
  const sourceParts = await readClipboardPackageParts({
    document: from,
    markup: sliceKeptMarkup(new Slice(canonicalCopyContent(copy), 0, 0)),
  });
  return prepareCanonicalPaste({
    session,
    state,
    slice: throughClipboard(state, copy.slice),
    pasteTarget: target,
    sourceDocument: from,
    sourceCopy: copy,
    ...(sourceParts === undefined ? {} : { sourceParts }),
  });
};

/**
 * Start a drag of the first picture the editor showing `state` draws, as a
 * pointer does: what the editor drags, and what was selected.
 */
const dragPicture = (
  state: EditorState,
): {
  dragging: NonNullable<EditorView["dragging"]>;
  captured: Selection;
} => {
  const release = acquireHarnessDom();
  try {
    const view = new EditorView(document.createElement("div"), { state });
    const event = new DragEvent("dragstart", {
      bubbles: true,
      cancelable: true,
    });
    // The DOM this runs in leaves a constructed drag event without one.
    Object.defineProperty(event, "dataTransfer", { value: new DataTransfer() });
    const captured = view.state.selection;
    view.dom.querySelector("img")?.dispatchEvent(event);
    const { dragging } = view;
    view.destroy();
    return {
      dragging: dragging ?? panic("The picture did not start a drag."),
      captured,
    };
  } finally {
    release();
  }
};

/** Paste what `copy` took from `from` into `session` at `target`. */
const pasteCopy = async (options: PasteCopyOptions): Promise<EditorState> => {
  const commit = (await preparePasteCopy(options)).unwrap();
  expect(commit.warnings).toEqual([]);
  return publish(options.session, options.state, commit);
};

/** Publish the gesture's edits, each on what the one before left. */
const perform = async ({
  name,
  session,
  state,
  copiedFrom,
  beside,
  extent,
}: {
  name: GestureName;
  session: CanonicalSession;
  state: EditorState;
  copiedFrom: Document;
  /** Paste right after the last group's picture, ahead of its anchors. */
  beside: boolean;
  /**
   * Where a range `AfterPicture` starts, from right after the picture to
   * right after its last anchor, and how far into "two" it ends.
   */
  extent: { start: number; end: number };
}): Promise<Performed> => {
  const { doc } = state;
  const [image = -1] = positionsOf(doc, isImage);
  const tailOf = (current: ProseNode) =>
    positionOf(current, ({ text }) => text === "Tail") + 2;
  const besideOrTail = (current: ProseNode) => {
    const last = positionsOf(current, isImage).at(-1);
    return beside && last !== undefined ? last + 1 : tailOf(current);
  };
  const drawing = NodeSelection.create(doc, image);
  const anchorsEnd = afterAnchors(doc, image);
  const afterPicture = state.apply(
    state.tr.setSelection(
      TextSelection.create(
        doc,
        image + 1 + (extent.start % (anchorsEnd - image)),
        anchorsEnd + extent.end,
      ),
    ),
  );
  switch (name) {
    case "replaceAfterPicture":
    case "deleteAfterPicture": {
      const { from, to } = afterPicture.selection;
      const commit = session
        .prepareReplace(afterPicture, {
          from,
          to,
          text: name === "replaceAfterPicture" ? "x" : "",
        })
        .unwrap();
      return { state: publish(session, afterPicture, commit), commits: 1 };
    }
    case "copyAfterPicture":
      return {
        state: await pasteCopy({
          session,
          state,
          copy: canonicalCopy(afterPicture),
          from: readModel(session.document),
          target: tailOf(doc),
        }),
        commits: 1,
      };
    case "cutAfterPicture": {
      const copy = canonicalCopy(afterPicture);
      const from = readModel(session.document);
      const { selection } = afterPicture;
      const cut = publish(
        session,
        afterPicture,
        session
          .prepareReplace(afterPicture, {
            from: selection.from,
            to: selection.to,
            text: "",
          })
          .unwrap(),
      );
      return {
        state: await pasteCopy({
          session,
          state: cut,
          copy,
          from,
          target: tailOf(cut.doc),
        }),
        commits: 2,
      };
    }
    case "dragCopyDrawing": {
      // The editor drags the selected picture, without its anchors.
      const commit = prepareCanonicalDrop({
        session,
        state,
        slice: drawing.content(),
        target: beside ? image + 1 : tailOf(doc),
        drag: { type: "copy", selection: drawing, transform: UNTRANSFORMED },
      }).unwrap();
      expect(commit.warnings).toEqual([]);
      return { state: publish(session, state, commit), commits: 1 };
    }
    case "dragCopyUnselected":
    case "dragMoveUnselected": {
      // A drag of the picture while something else is selected: a caret in
      // "One", or "On" itself.
      const selected = state.apply(
        state.tr.setSelection(
          extent.start % 2 === 0
            ? TextSelection.create(doc, 2)
            : TextSelection.create(doc, 1, 3),
        ),
      );
      const { dragging, captured } = dragPicture(selected);
      const move = name === "dragMoveUnselected";
      const commit = prepareCanonicalDrop({
        session,
        state: selected,
        slice: dragging.slice,
        target: besideOrTail(doc),
        drag: {
          type: move ? "move" : "copy",
          selection: draggedSelection(dragging, captured),
          transform: UNTRANSFORMED,
        },
      }).unwrap();
      expect(commit.warnings).toEqual([]);
      return { state: publish(session, selected, commit), commits: 1 };
    }
    case "deleteForward":
    case "deleteBackward": {
      // A key press beside the picture, as the editor reads it.
      const direction = name === "deleteForward" ? "forward" : "backward";
      const caret = state.apply(
        state.tr.setSelection(
          TextSelection.create(
            doc,
            direction === "forward" ? image : afterAnchors(doc, image),
          ),
        ),
      );
      const range = deletionRange(caret, direction).unwrap();
      const commit = session
        .prepareReplace(caret, {
          ...range,
          text: "",
          semantic: name,
        })
        .unwrap();
      return { state: publish(session, caret, commit), commits: 1 };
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
      const from = readModel(session.document);
      const cut = publish(
        session,
        selected,
        session
          .prepareReplace(selected, { from: image, to: image + 1, text: "" })
          .unwrap(),
      );
      return {
        state: await pasteCopy({
          session,
          state: cut,
          copy,
          from,
          target: besideOrTail(cut.doc),
        }),
        commits: 2,
      };
    }
    case "copyDrawing": {
      const copy = canonicalCopy(state.apply(state.tr.setSelection(drawing)));
      return {
        state: await pasteCopy({
          session,
          state,
          copy,
          from: readModel(session.document),
          target: beside ? image + 1 : tailOf(doc),
        }),
        commits: 1,
      };
    }
    case "copyDrawingAcross": {
      const other = createCanonicalSession(copiedFrom).unwrap();
      const shown = EditorState.create({ doc: other.projection.doc });
      const copy = canonicalCopy(
        shown.apply(
          shown.tr.setSelection(
            NodeSelection.create(shown.doc, positionOf(shown.doc, isImage)),
          ),
        ),
      );
      // The clipboard carries the group's preview, not its markup: a picture
      // the paste cannot import.
      const refused = await preparePasteCopy({
        session,
        state,
        copy,
        from: readModel(other.document),
        target: besideOrTail(doc),
      });
      expect(refused.isErr() && refused.error.message).toBe(
        "Clipboard images require image bytes or an HTTP image URL.",
      );
      return { state, commits: 0 };
    }
    case "moveDrawing": {
      // A move ahead of the anchors of the group it leaves: the drop lands
      // after them, past the moved group itself.
      const commit = prepareCanonicalDrop({
        session,
        state,
        slice: doc.slice(image, image + 1),
        target: besideOrTail(doc),
        drag: {
          type: "move",
          selection: NodeSelection.create(doc, image),
          transform: UNTRANSFORMED,
        },
      }).unwrap();
      expect(commit.warnings).toEqual([]);
      return { state: publish(session, state, commit), commits: 1 };
    }
    case "copyParagraph":
    case "pasteParagraph": {
      const copied =
        name === "pasteParagraph"
          ? createCanonicalSession(copiedFrom).unwrap().projection.doc
          : doc;
      const slice = copied.slice(
        0,
        positionOf(copied, ({ text }) => text === "Tail") - 1,
      );
      const sourceParts = await readClipboardPackageParts({
        document: copiedFrom,
        markup: sliceKeptMarkup(slice),
      });
      const commit = prepareCanonicalPaste({
        session,
        state,
        slice,
        pasteTarget: besideOrTail(doc),
        // The editor names the session's own document as a copy's source.
        sourceDocument: readModel(
          name === "pasteParagraph" ? copiedFrom : session.document,
        ),
        ...(sourceParts === undefined ? {} : { sourceParts }),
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
      fc.option(group, { nil: null }),
      fc.constantFrom(...GESTURES),
      fc.constantFrom("editing" as const, "accept" as const, "reject" as const),
      fc.boolean(),
      fc.boolean(),
      fc.record({
        start: fc.nat({ max: 8 }),
        end: fc.integer({ min: 1, max: 3 }),
      }),
      async (generated, other, gesture, outcome, beside, edited, extent) => {
        const { name } = gesture;
        // A move onto its own group lands where it was: give it another.
        if (
          (name === "moveDrawing" || name === "dragMoveUnselected") &&
          beside &&
          other === null
        )
          return;
        const source = await packageWith({ group: generated, other });
        const copiedFrom =
          name === "pasteParagraph" || name === "copyDrawingAcross"
            ? await packageWith({ group: generated, other })
            : source;
        if (edited) {
          editTextBoxes(source);
          if (copiedFrom !== source) editTextBoxes(copiedFrom);
        }
        const textsOf = ({ texts }: GroupCase) =>
          texts.map((text) => (edited ? `${text}${EDITED}` : text)).join("|");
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
          beside,
          extent,
        });
        let { state } = performed;
        const expected = (stands: Outcome) =>
          [
            ...Array.from({ length: gesture.groups[stands] }, () =>
              textsOf(generated),
            ),
            ...(other === null
              ? []
              : Array.from(
                  {
                    length:
                      gesture.takes === "paragraph"
                        ? gesture.groups[stands]
                        : 1,
                  },
                  () => textsOf(other),
                )),
          ].toSorted();
        expect(drawingTextBoxes(await savedXml(session))).toEqual(
          expected(outcome === "editing" ? "editing" : "pending"),
        );
        // A gesture the editor refused leaves nothing to resolve.
        if (outcome !== "editing" && performed.commits > 0) {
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
            expected(outcome),
          );
        }
        for (let undo = 0; undo < performed.commits; undo += 1)
          state = publish(session, state, session.prepareUndo(state).unwrap());
        assertExactModel(session.document, before);
      },
    ),
    {
      numRuns: 100,
      id: "a group is saved with each of its text boxes once, inside it, whatever is done to it",
    },
  );
});

test("a picture pasted without its group's markup takes none of the group's text boxes", async () => {
  await assertProperty(
    fc.asyncProperty(group, async (generated) => {
      const from = await packageWith({ group: generated });
      const shown = createCanonicalSession(from).unwrap().projection.doc;
      const copy = canonicalCopy(
        EditorState.create({
          doc: shown,
          selection: NodeSelection.create(shown, positionOf(shown, isImage)),
        }),
      );
      // A picture read without the markup the clipboard does not carry,
      // which another package pastes from its bytes.
      const withoutMarkup = (fragment: Fragment): Fragment => {
        const nodes: ProseNode[] = [];
        fragment.forEach((node) => {
          if (isImage(node))
            nodes.push(
              node.type.create({
                ...node.attrs,
                src: bytesToDataUrl(PNG, "image/png"),
                _docxRawXml: null,
                _docxRawXmlMode: null,
                _docxRawImageFingerprint: null,
                _docxLiftedTextBoxes: null,
              }),
            );
          else
            nodes.push(
              node.isLeaf ? node : node.copy(withoutMarkup(node.content)),
            );
        });
        return Fragment.from(nodes);
      };
      const received = new Slice(
        withoutMarkup(copy.slice.content),
        copy.slice.openStart,
        copy.slice.openEnd,
      );
      const session = createCanonicalSession(
        await packageWith({ group: generated }),
      ).unwrap();
      const state = EditorState.create({ doc: session.projection.doc });
      const commit = prepareCanonicalPaste({
        session,
        state,
        slice: received,
        pasteTarget: positionOf(state.doc, ({ text }) => text === "Tail") + 2,
        sourceDocument: readModel(from),
        sourceCopy: copy,
      }).unwrap();
      publish(session, state, commit);
      expect(drawingTextBoxes(await savedXml(session))).toEqual(
        [generated.texts.join("|"), ""].toSorted(),
      );
    }),
    {
      numRuns: 20,
      id: "a picture pasted without its group's markup takes none of the group's text boxes",
    },
  );
});

const DELETION_KEYS = [
  "Backspace",
  "Delete",
  "wordBackward",
  "wordForward",
] as const;
const DELETION_MODES = ["editing", "suggesting"] as const;

/** The commit `prepared` makes, none for a request that changes nothing. */
const changing = (
  prepared: ReturnType<CanonicalSession["prepareReplace"]>,
): CanonicalCommit | undefined =>
  prepared.isErr() && prepared.error.reason === "noChange"
    ? undefined
    : prepared.unwrap();

test("a key deletes a group drawing only from right behind it", async () => {
  await assertProperty(
    fc.asyncProperty(
      group,
      fc.boolean(),
      fc.constantFrom(...DELETION_KEYS),
      fc.constantFrom(...DELETION_MODES),
      fc.record({
        place: fc.nat({ max: 8 }),
        span: fc.nat({ max: 8 }),
        reach: fc.nat({ max: 8 }),
      }),
      async (generated, ends, key, mode, { place, span, reach }) => {
        const session = createCanonicalSession(
          await packageWith({ group: generated, after: ends ? "" : "two" }),
        ).unwrap();
        session.setMode(
          mode === "editing"
            ? { type: "editing" }
            : { type: "suggesting", author: "Reviewer" },
        );
        const before = session.document;
        const { doc } = session.projection;
        const image = positionOf(doc, isImage);
        const anchorsEnd = afterAnchors(doc, image);
        const paragraphEnd = doc.resolve(image).end();
        // Before the picture, at it, right after it, between its anchors or
        // after them; collapsed or reaching on.
        const from = image - 1 + (place % (anchorsEnd - image + 2));
        const to = Math.min(paragraphEnd, from + span);
        let state = EditorState.create({
          doc,
          selection: TextSelection.create(doc, from, to),
        });
        const direction =
          key === "Backspace" || key === "wordBackward"
            ? "backward"
            : "forward";
        const semantic =
          direction === "backward" ? "deleteBackward" : "deleteForward";
        // As the editor routes the key: a plain key joins at a paragraph
        // edge, else deletes a character or the selection; a word deletion
        // takes the range the browser measured, the selection or a word
        // from the caret.
        const measured = {
          from:
            from === to && direction === "backward"
              ? Math.max(image - 3, from - 1 - reach)
              : from,
          to:
            from === to && direction === "forward"
              ? Math.min(paragraphEnd, from + 1 + reach)
              : to,
        };
        let commit: CanonicalCommit | undefined;
        if (key === "wordBackward" || key === "wordForward") {
          const range = measuredDeletionRange({
            state,
            measured,
            direction,
          }).unwrap();
          if (range !== null)
            commit = changing(
              session.prepareReplace(state, { ...range, text: "", semantic }),
            );
        } else if (from === to && isCanonicalJoinBoundary(state, direction))
          commit = session.prepareJoin(state, direction).unwrap();
        else
          commit = changing(
            session.prepareReplace(state, {
              ...deletionRange(state, direction).unwrap(),
              text: "",
              semantic,
            }),
          );
        if (commit !== undefined) state = publish(session, state, commit);
        // A deletion takes the picture, and its anchors with it, only from
        // right behind it, or over a range holding it.
        const gone =
          from === to && direction === "backward"
            ? from > image
            : measured.from <= image &&
              (key === "Delete" && from === to
                ? from === image
                : measured.to > image);
        const texts = generated.texts.join("|");
        if (mode === "editing")
          expect(drawingTextBoxes(await savedXml(session))).toEqual(
            gone ? [] : [texts],
          );
        else {
          expect(drawingTextBoxes(await savedXml(session))).toEqual([texts]);
          const resolved = createCanonicalSession(
            readModel(session.document),
          ).unwrap();
          const pending = EditorState.create({ doc: resolved.projection.doc });
          const revisionIds = getTrackedChangesFromDoc(pending.doc).map(
            ({ id }) => id,
          );
          if (revisionIds.length > 0)
            publishCanonicalProjection({
              session: resolved,
              state: pending,
              commit: resolved
                .prepareResolve(pending, { revisionIds, resolution: "accept" })
                .unwrap(),
            }).unwrap();
          expect(drawingTextBoxes(await savedXml(resolved))).toEqual(
            gone ? [] : [texts],
          );
        }
        if (commit !== undefined)
          publish(session, state, session.prepareUndo(state).unwrap());
        assertExactModel(session.document, before);
      },
    ),
    {
      numRuns: 200,
      id: "a key deletes a group drawing only from right behind it",
    },
  );
});

const DRAGGED = ["picture", "word", "acrossDrawing"] as const;

test("a drag dropped onto itself changes nothing", async () => {
  await assertProperty(
    fc.asyncProperty(
      group,
      fc.constantFrom(...DELETION_MODES),
      fc.constantFrom(...DRAGGED),
      async (generated, mode, dragged) => {
        const session = createCanonicalSession(
          await packageWith({ group: generated }),
        ).unwrap();
        session.setMode(
          mode === "editing"
            ? { type: "editing" }
            : { type: "suggesting", author: "Reviewer" },
        );
        const before = session.document;
        const { doc } = session.projection;
        const image = positionOf(doc, isImage);
        const anchorsEnd = afterAnchors(doc, image);
        const state = EditorState.create({ doc });
        // The picture as the editor drags it, "One", or "ne", the group
        // drawing and "t".
        const drag = (): { slice: Slice; selection: Selection } => {
          switch (dragged) {
            case "picture": {
              const { dragging, captured } = dragPicture(state);
              return {
                slice: dragging.slice,
                selection: draggedSelection(dragging, captured),
              };
            }
            case "word":
              return {
                slice: doc.slice(1, 4),
                selection: TextSelection.create(doc, 1, 4),
              };
            case "acrossDrawing":
              return {
                slice: doc.slice(2, anchorsEnd + 1),
                selection: TextSelection.create(doc, 2, anchorsEnd + 1),
              };
            default:
              return dragged satisfies never;
          }
        };
        const { slice, selection } = drag();
        // Anywhere from its start to its end, the end of a picture past its
        // text box anchors.
        const end = dragged === "picture" ? anchorsEnd : selection.to;
        for (let target = selection.from; target <= end; target += 1) {
          const prepared = prepareCanonicalDrop({
            session,
            state,
            slice,
            target,
            drag: { type: "move", selection, transform: UNTRANSFORMED },
          });
          expect(prepared.isErr() && prepared.error.reason).toBe("noChange");
          // Nothing is read from the paste, so nothing warns either.
          expect(prepared.isErr() && (prepared.error.warnings ?? [])).toEqual(
            [],
          );
        }
        assertExactModel(session.document, before);
      },
    ),
    {
      numRuns: 40,
      id: "a drag dropped onto itself changes nothing",
    },
  );
});

test("a drawing that lifted no text boxes holds none of those standing after it", async () => {
  await assertProperty(
    fc.asyncProperty(
      group,
      fc.constantFrom(...UNLIFTED_HOSTS),
      async (generated, host) => {
        const session = createCanonicalSession(
          await packageWith({ group: generated, before: host }),
        ).unwrap();
        const { doc } = session.projection;
        // The group's picture gone and its text boxes left behind, as a
        // model can hold them: they now stand right after the drawing
        // before it.
        const image = positionsOf(doc, isImage).find(
          (position) =>
            doc.resolve(position + 1).nodeAfter?.type.name === "textBoxAnchor",
        );
        if (image === undefined) panic("The group drew no picture.");
        const left = EditorState.create({ doc }).tr.delete(
          image,
          image + 1,
        ).doc;
        const anchorsEnd = afterAnchors(left, image - 1);
        const orphans = new Set<string>();
        left.nodesBetween(image, anchorsEnd, (node) => {
          const anchorId = textBoxAnchorIdOf(node);
          if (anchorId !== undefined) orphans.add(anchorId);
        });
        expect(orphans.size).toBe(generated.texts.length);
        for (let position = image; position <= anchorsEnd; position += 1)
          expect(outsideGroupDrawing(left, position)).toBe(position);
        const held = groupDrawingAnchorIdsIn(left.content);
        expect([...orphans].filter((anchorId) => held.has(anchorId))).toEqual(
          [],
        );
      },
    ),
    {
      numRuns: 40,
      id: "a drawing that lifted no text boxes holds none of those standing after it",
    },
  );
});

/** The paragraph a group sits in, inside each container that holds one. */
const GROUP_HOSTS = {
  contentControl: (paragraph: string) =>
    paragraph.replace(
      /<w:r>(<w:drawing>.*<\/w:drawing>)<\/w:r>/su,
      '<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent><w:r>$1</w:r></w:sdtContent></w:sdt>',
    ),
  textBoxTable: (paragraph: string) =>
    `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="8" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="2000000" cy="1000000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="90" name="Text box"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>${frame(0)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${paragraph}</w:tc></w:tr></w:tbl><w:p/></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`,
} as const;

test.each(Object.entries(GROUP_HOSTS))(
  "a copy of a group's picture in a %s takes its text boxes along",
  async (_host, wrap) => {
    const texts = ["Alpha", "Beta"];
    const doc = toProseDoc(
      await packageOf(
        wrap(
          `<w:p><w:r><w:t>One</w:t></w:r><w:r>${groupXml({ id: 1, texts, nested: false, picture: true })}</w:r><w:r><w:t>two</w:t></w:r></w:p>`,
        ),
      ),
    );
    const image = positionOf(doc, isImage);
    const copy = canonicalCopy(
      EditorState.create({
        doc,
        selection: NodeSelection.create(doc, image),
      }),
    );
    expect(groupDrawingAnchorIdsIn(copy.slice.content).size).toBe(texts.length);
    expect(copy.textBoxes.size).toBe(texts.length);
    expect(outsideGroupDrawing(doc, image + 1)).toBe(image + 1 + texts.length);
  },
);

test("a drop takes what the editor's clipboard transforms made of the drag", async () => {
  const session = createCanonicalSession(
    await packageWith({
      group: { id: 1, texts: ["Alpha"], nested: false, picture: false },
    }),
  ).unwrap();
  const { doc } = session.projection;
  const state = EditorState.create({ doc });
  const image = positionOf(doc, isImage);
  const target = positionOf(doc, ({ text }) => text === "Tail") + 2;
  const transformed: Slice[] = [];
  const transform = (slice: Slice): Slice => {
    transformed.push(slice);
    return slice;
  };

  // What the view dropped already went through the transforms.
  const one = TextSelection.create(doc, 1, 4);
  const word = prepareCanonicalDrop({
    session,
    state,
    slice: new Slice(Fragment.from(state.schema.text("Uno")), 0, 0),
    target,
    drag: { type: "copy", selection: one, transform },
  }).unwrap();
  expect(transformed).toEqual([]);

  // A picture dragged alone: its anchors come along, through the transforms.
  const picture = NodeSelection.create(doc, image);
  prepareCanonicalDrop({
    session,
    state,
    slice: picture.content(),
    target,
    drag: { type: "copy", selection: picture, transform },
  }).unwrap();
  expect(
    transformed.map((slice) => groupDrawingAnchorIdsIn(slice.content).size),
  ).toEqual([1]);
  expect(publish(session, state, word).doc.textContent).toContain("TaUnoil");
});

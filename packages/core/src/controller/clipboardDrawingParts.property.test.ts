/**
 * A text box or shape pasted from any story of a document into any other
 * names, in the part it lands in, what it named in the part it was copied
 * from: the picture that fills it, the links on it, the links and pictures in
 * its text, and the same again in the fallback of its captured markup. Every
 * part names its own picture and link by the same ids, so an id carried along
 * unchanged resolves to the destination's own.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";
import {
  DOMParser,
  DOMSerializer,
  type Node as ProseNode,
  type Slice,
} from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import { OP_STORIES, type OpStory } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  type CanonicalSession,
  createCanonicalSession,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import {
  relationshipsPartOf,
  relationshipTargetPath,
} from "../docx/copiedPackageParts";
import { parseDocx } from "../docx/parser";
import { parseRelationships } from "../docx/relsParser";
import {
  findAllDeep,
  findAttributeByNamespaceUri,
  getLocalName,
  OFFICE_RELATIONSHIP_NAMESPACE_URIS,
  parseXmlDocument,
  type XmlElement,
} from "../docx/xmlParser";
import { schema } from "../prosemirror/schema";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";
import {
  linkTarget,
  STORY_PARTS,
  type StoryPartName,
  storyRelationshipPackage,
} from "./__fixtures__/storyRelationshipPackage";
import {
  CANONICAL_PASTE_WARNING_CODES,
  canonicalCopy,
  prepareCanonicalDrop,
  prepareCanonicalPaste,
} from "./canonicalClipboard";
import {
  readClipboardPackageParts,
  sliceKeptMarkup,
} from "./canonicalClipboardParts";

type EditedStory = { name: StoryPartName; story: OpStory; path: string };

const PART_PATHS = {
  body: "word/document.xml",
  header: "word/header1.xml",
  footer: "word/footer1.xml",
  footnote: "word/footnotes.xml",
  endnote: "word/endnotes.xml",
  comment: "word/comments.xml",
} as const satisfies Record<StoryPartName, string>;

const STORIES: readonly EditedStory[] = STORY_PARTS.flatMap(
  ({ name, story }) =>
    story === "comments" ? [] : [{ name, story, path: PART_PATHS[name] }],
);

const DECLARED = [
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
].join(" ");

const FILLS = {
  picture:
    '<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rIdPic"/><a:srcRect/>' +
    "<a:stretch><a:fillRect/></a:stretch></a:blipFill>",
  solid: '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>',
} as const;

const TEXTS = {
  none: "",
  words: "<w:r><w:t>Boxed</w:t></w:r>",
  link: '<w:hyperlink r:id="rIdLink"><w:r><w:t>Boxed link</w:t></w:r></w:hyperlink>',
  picture:
    '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="95250" cy="95250"/><wp:docPr id="900" name="Inner"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="900" name="inner.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
    "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>",
} as const;

const keysOf = <Key extends string>(record: Record<Key, string>): Key[] =>
  // SAFETY: the records above are literals, whose keys are their own.
  Object.keys(record) as Key[];

const boxShape = fc.record({
  fill: fc.constantFrom(...keysOf(FILLS)),
  text: fc.constantFrom(...keysOf(TEXTS)),
  /** A link on the drawing itself. */
  linked: fc.boolean(),
  wrapper: fc.constantFrom("drawing", "choice", "fallback"),
});
type BoxShape =
  typeof boxShape extends fc.Arbitrary<infer Shape> ? Shape : never;

const BOX = "Placed box";

const boxXml = (
  { fill, text, linked, wrapper }: BoxShape,
  id: number,
): string => {
  const content =
    text === "none"
      ? ""
      : `<w:p>${TEXTS[text].replaceAll("900", `${id}0`)}</w:p>`;
  const click = linked ? '<a:hlinkClick r:id="rIdLink"/>' : "";
  const drawing =
    `<w:drawing ${DECLARED}><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="1828800" cy="914400"/><wp:docPr id="${id}" name="${BOX}">${click}</wp:docPr>` +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:cNvSpPr${content === "" ? "" : ' txBox="1"'}/>` +
    '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>' +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${FILLS[fill]}</wps:spPr>` +
    (content === ""
      ? ""
      : `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>`) +
    "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>";
  if (wrapper === "drawing") return `<w:p><w:r>${drawing}</w:r></w:p>`;
  const vml =
    `<w:pict><v:rect id="Box ${id}" style="width:144pt;height:72pt">` +
    (fill === "picture" ? '<v:fill r:id="rIdPic" type="frame"/>' : "") +
    (content === ""
      ? ""
      : `<v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox>`) +
    "</v:rect></w:pict>";
  return (
    `<w:p><w:r><mc:AlternateContent ${DECLARED}><mc:Choice Requires="wps">${drawing}</mc:Choice>` +
    (wrapper === "fallback" ? `<mc:Fallback>${vml}</mc:Fallback>` : "") +
    "</mc:AlternateContent></w:r></w:p>"
  );
};

const read = (bytes: ArrayBuffer): Promise<Document> =>
  parseDocx(bytes, { preloadFonts: false, detectVariables: false });

const openWith = async (box: BoxShape): Promise<Document> =>
  read(
    await storyRelationshipPackage({
      extra: (name) =>
        boxXml(box, 20 + STORY_PARTS.findIndex((part) => part.name === name)) +
        "<w:p><w:r><w:t>After</w:t></w:r></w:p>",
    }),
  );

const stateOf = (session: CanonicalSession, story: OpStory): EditorState =>
  EditorState.create({
    schema,
    doc:
      story === OP_STORIES.MAIN
        ? session.projection.doc
        : session.projectStory(story).unwrap().doc,
  });

const holdsBox = (node: ProseNode): boolean => {
  const { name } = node.type;
  if (name === "shape" || name === "textBox") return true;
  const kept: unknown = node.attrs["_docxRawXml"];
  return typeof kept === "string" && kept.includes(BOX);
};

/** From the last caret before the story's box to the first one after it. */
const aroundBox = (doc: ProseNode): TextSelection => {
  let box: { from: number; to: number } | undefined;
  doc.descendants((node, position) => {
    if (box !== undefined) return false;
    if (!holdsBox(node)) return true;
    box = { from: position, to: position + node.nodeSize };
    return false;
  });
  if (box === undefined) return panic("The story shows no box.");
  const { from, to } = box;
  const at = doc.resolve(from);
  if (at.parent.isTextblock)
    return TextSelection.create(doc, at.start(), at.end());
  return TextSelection.create(
    doc,
    TextSelection.near(doc.resolve(from), -1).to,
    TextSelection.near(doc.resolve(to), 1).from,
  );
};

/** What a browser hands back of `slice`: the clipboard's HTML, read again. */
const throughHtml = (slice: Slice): Slice => {
  const host = document.createElement("div");
  host.append(
    DOMSerializer.fromSchema(schema).serializeFragment(slice.content),
  );
  return DOMParser.fromSchema(schema).parseSlice(host);
};

/** What `id` names in the part at `path`, as a path or an address. */
type Resolve = (id: string) => string | undefined;

type SavedPart = { root: XmlElement; target: Resolve };

const savedPart = async (zip: ZipArchive, path: string): Promise<SavedPart> => {
  const text = async (entry: string) =>
    (await zip.entry(entry)?.text()) ?? panic(`The package has no ${entry}.`);
  const relationships = parseRelationships(
    await text(relationshipsPartOf(path)),
  );
  return {
    root:
      parseXmlDocument(await text(path)) ?? panic(`${path} cannot be read.`),
    target: (id) => {
      const relationship = relationships.get(id);
      if (relationship === undefined) return undefined;
      return relationship.targetMode === "External"
        ? relationship.target
        : relationshipTargetPath(path, relationship.target);
    },
  };
};

/** Each relationship attribute below `element`, by the element stating it. */
const relationshipIds = (
  element: XmlElement,
): { element: string; id: string }[] => [
  ...Object.keys(element.attributes ?? {}).flatMap((name) => {
    const attribute = findAttributeByNamespaceUri(
      element,
      OFFICE_RELATIONSHIP_NAMESPACE_URIS,
      getLocalName(name),
    );
    return attribute?.name === name
      ? [{ element: element.name ?? "", id: attribute.value }]
      : [];
  }),
  ...(element.elements ?? []).flatMap(relationshipIds),
];

/** Every drawing number; a fallback repeats those of the choice it stands for. */
const docPrIds = (element: XmlElement): string[] => {
  if (element.name === "mc:Fallback") return [];
  return [
    ...(element.name === "wp:docPr"
      ? [String(element.attributes?.["id"])]
      : []),
    ...(element.elements ?? []).flatMap(docPrIds),
  ];
};

/** The runs of `root` drawing the generated box. */
const boxRuns = (root: XmlElement): XmlElement[] =>
  findAllDeep(root, "w", "r").filter((run) =>
    (run.elements ?? []).some(
      (child) =>
        ["w:drawing", "mc:AlternateContent"].includes(child.name ?? "") &&
        findAllDeep(child, "wp", "docPr").some(
          ({ attributes }) => attributes?.["name"] === BOX,
        ),
    ),
  );

/** The body's editor is the one that takes a drop, of what it shows itself. */
const BODY = STORIES[0] ?? panic("The package has no body.");

const placement = fc.oneof(
  fc.record({
    box: boxShape,
    from: fc.constantFrom(...STORIES),
    into: fc.constantFrom(...STORIES),
    gesture: fc.constantFrom("keyboard" as const, "ownCopy" as const),
  }),
  fc.record({
    box: boxShape,
    from: fc.constant(BODY),
    into: fc.constant(BODY),
    gesture: fc.constant("drag" as const),
  }),
);
type Placement =
  typeof placement extends fc.Arbitrary<infer Value> ? Value : never;

/** Every ordered pair of stories, each with the box naming the most. */
const EVERY_PAIR = STORIES.flatMap((from) =>
  STORIES.map((into): [Placement] => [
    {
      box: { fill: "picture", text: "link", linked: true, wrapper: "fallback" },
      from,
      into,
      gesture: "keyboard",
    },
  ]),
);

describe("drawings copied between stories", () => {
  test(
    "a pasted box names in its part what it named in the part it was copied from",
    async () => {
      const releaseDom = acquireHarnessDom();
      try {
        await assertProperty(
          fc.asyncProperty(placement, async ({ box, from, into, gesture }) => {
            const opened = await openWith(box);
            const session = createCanonicalSession(opened).unwrap();
            const sourceDoc = stateOf(session, from.story);
            const selection = aroundBox(sourceDoc.doc);
            const copy = canonicalCopy(
              sourceDoc.apply(sourceDoc.tr.setSelection(selection)),
            );
            const state = stateOf(session, into.story);
            const at = TextSelection.atEnd(state.doc).head;
            const commit = (
              gesture === "drag"
                ? prepareCanonicalDrop({
                    session,
                    state: sourceDoc,
                    slice: copy.slice,
                    target: TextSelection.atEnd(sourceDoc.doc).head,
                    drag: {
                      type: "copy",
                      selection,
                      transform: (slice) => slice,
                    },
                  })
                : prepareCanonicalPaste({
                    session,
                    state,
                    slice:
                      gesture === "keyboard"
                        ? throughHtml(copy.slice)
                        : copy.slice,
                    pasteTarget: at,
                    sourceDocument: readModel(session.document),
                    sourceCopy: copy,
                    sourceStory: from.story,
                    story: into.story,
                  })
            ).unwrap();
            commit.publish().unwrap();

            const { buffer } = await serializeCanonicalSave({
              snapshot: session.captureSaveSnapshot(),
              options: { mode: "full" },
            });
            const zip = await ZipArchive.read(buffer);
            const numbers: string[] = [];
            for (const { path } of STORIES) {
              const { root, target } = await savedPart(zip, path);
              for (const { element, id } of relationshipIds(root))
                expect({
                  path,
                  element,
                  id,
                  held: target(id) !== undefined,
                }).toEqual({ path, element, id, held: true });
              numbers.push(...docPrIds(root));
            }
            expect(new Set(numbers).size).toBe(numbers.length);

            const { root, target } = await savedPart(zip, into.path);
            const runs = boxRuns(root);
            /** Whether all a run names is what the part `name` named. */
            const namesOnly = (
              run: XmlElement | undefined,
              name: StoryPartName,
            ) =>
              run !== undefined &&
              relationshipIds(run).every(({ id }) =>
                [`word/media/${name}.png`, linkTarget(name)].includes(
                  target(id) ?? "",
                ),
              );
            expect(runs).toHaveLength(2);
            // The part's own box and the pasted one, in either order.
            const [first, second] = runs;
            expect(
              (namesOnly(first, into.name) && namesOnly(second, from.name)) ||
                (namesOnly(first, from.name) && namesOnly(second, into.name)),
            ).toBe(true);
            // The model holds no picture fill of a text box: a copy keeps it in
            // the capture its text goes back into, which takes a fallback.
            const keepsFill = box.text === "none" || box.wrapper === "fallback";
            if (box.fill === "picture" && keepsFill)
              for (const run of runs)
                expect(
                  findAllDeep(run, "wps", "spPr").flatMap(relationshipIds),
                ).toHaveLength(1);
            // Its text keeps its link.
            for (const run of runs)
              expect(findAllDeep(run, "w", "hyperlink").length > 0).toBe(
                box.text === "link",
              );
          }),
          {
            numRuns: 60,
            id: "clipboardDrawingParts.every-story-pair",
            examples: EVERY_PAIR,
          },
        );
      } finally {
        releaseDom();
      }
    },
    propertyTestTimeout(240_000),
  );

  for (const reading of ["read", "unread"] as const)
    test(`a box pasted into another document's header with its package's parts ${reading} names only what the header holds`, async () => {
      const box: BoxShape = {
        fill: "picture",
        text: "words",
        linked: false,
        wrapper: "fallback",
      };
      const source = await openWith(box);
      const from = createCanonicalSession(source).unwrap();
      const shown = stateOf(from, OP_STORIES.MAIN);
      const copy = canonicalCopy(
        shown.apply(shown.tr.setSelection(aroundBox(shown.doc))),
      );
      const parts = await readClipboardPackageParts({
        document: source,
        markup: sliceKeptMarkup(copy.slice),
      });
      const session = createCanonicalSession(
        await read(await storyRelationshipPackage()),
      ).unwrap();
      const { story, path } = STORIES[1] ?? panic("There is no header.");
      const state = stateOf(session, story);
      const commit = prepareCanonicalPaste({
        session,
        state,
        slice: copy.slice,
        pasteTarget: TextSelection.atEnd(state.doc).head,
        sourceDocument: source,
        sourceCopy: copy,
        ...(reading === "read" && parts !== undefined
          ? { sourceParts: parts }
          : {}),
        story,
      }).unwrap();
      commit.publish().unwrap();
      const { buffer } = await serializeCanonicalSave({
        snapshot: session.captureSaveSnapshot(),
        options: { mode: "full" },
      });
      const zip = await ZipArchive.read(buffer);
      const { root, target } = await savedPart(zip, path);
      const [run] = boxRuns(root);
      const targets = relationshipIds(
        run ?? panic("The box was not pasted."),
      ).map(({ id }) => target(id));
      if (reading === "unread") {
        expect(targets).toEqual([]);
        expect(commit.warnings.map(({ code }) => code)).toContain(
          CANONICAL_PASTE_WARNING_CODES.keptMarkupDropped,
        );
        return;
      }
      expect(targets.length).toBeGreaterThan(0);
      const original = await ZipArchive.read(
        source.originalBuffer ?? panic("The source has no package."),
      );
      for (const held of targets)
        // oxlint-disable-next-line no-await-in-loop -- each named part is read once
        expect(await zip.entry(held ?? "")?.bytes()).toEqual(
          // oxlint-disable-next-line no-await-in-loop -- as above
          (await original.entry("word/media/body.png")?.bytes()) ??
            panic("The source has no picture."),
        );
    });
});

/**
 * A save puts each text box lifted out of a shape group back into the group
 * it was read from, or writes it as a text box of its own: whatever happened
 * to the groups and their text boxes around it, no text box's text is lost,
 * and none is written into a group that did not lift it, or that it does not
 * stand behind, even where another group holds the same text, a group the
 * preview declines or a text box holding a group stands there instead.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  Paragraph,
  ParagraphContent,
  Run,
  RunContent,
} from "../types/document";
import { parseDocumentBody } from "./documentParser";
import { RELATIONSHIP_TYPES } from "./relsParser";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import {
  getChildElements,
  getLocalName,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  type XmlElement,
} from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"',
  'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
].join(" ");

const RELS = new Map([
  [
    "rIdImage",
    {
      id: "rIdImage",
      type: RELATIONSHIP_TYPES.image,
      target: "media/dot.png",
    },
  ],
]);
const MEDIA = new Map([
  [
    "word/media/dot.png",
    {
      path: "word/media/dot.png",
      mimeType: "image/png",
      data: new ArrayBuffer(1),
      dataUrl: "data:image/png;base64,AA==",
    },
  ],
]);

const FLOATING =
  '<wp:positionH relativeFrom="page"><wp:posOffset>500000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>250000</wp:posOffset></wp:positionV>';
/** Placed by alignment: the editor keeps its text boxes in the group. */
const ALIGNED =
  '<wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>250000</wp:posOffset></wp:positionV>';

const textBoxXml = (text: string, index: number): string =>
  `<wps:wsp><wps:cNvPr id="${20 + index}" name="Box ${index}"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="${index * 250}" y="0"/><a:ext cx="200" cy="100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;

/** A group maps a child space onto its frame; a canvas places in its own EMUs. */
const GROUP_PAYLOADS = {
  group: {
    uri: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    open: '<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="1000" cy="500"/></a:xfrm></wpg:grpSpPr>',
    close: "</wpg:wgp>",
  },
  canvas: {
    uri: "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    open: "<wpc:wpc><wpc:bg/><wpc:whole/>",
    close: "</wpc:wpc>",
  },
} as const;
type GroupKind = keyof typeof GROUP_PAYLOADS;

type DrawingXmlOptions = { id: number; placement: string; graphicData: string };

const drawingXml = ({
  id,
  placement,
  graphicData,
}: DrawingXmlOptions): string =>
  `<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="7" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${placement}<wp:extent cx="2000000" cy="1000000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Drawing ${id}"/><wp:cNvGraphicFramePr/><a:graphic>${graphicData}</a:graphic></wp:anchor></w:drawing>`;

/**
 * What holds a group: its own drawing, previewed; the same with a child no
 * preview draws, so the group is kept as it was read; or a text box, with a
 * picture for a fallback, holding the group's drawing in its text.
 */
const HOSTS = ["preview", "declined", "textBox"] as const;
type Host = (typeof HOSTS)[number];

type GroupXmlOptions = {
  id: number;
  kind: GroupKind;
  host: Host;
  placement: string;
  texts: readonly string[];
};

const groupXml = ({
  id,
  kind,
  host,
  placement,
  texts,
}: GroupXmlOptions): string => {
  const { uri, open, close } = GROUP_PAYLOADS[kind];
  const undrawn = host === "declined" ? "<wpg:graphicFrame/>" : "";
  const group = drawingXml({
    id,
    placement,
    graphicData: `<a:graphicData uri="${uri}">${open}${texts.map(textBoxXml).join("")}${undrawn}${close}</a:graphicData>`,
  });
  if (host !== "textBox") return group;
  const textBox = drawingXml({
    id: id + 100,
    placement: FLOATING,
    graphicData: `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r>${group}</w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData>`,
  });
  const picture = drawingXml({
    id: id + 200,
    placement: FLOATING,
    graphicData: `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id + 200}" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData>`,
  });
  return `<mc:AlternateContent><mc:Choice Requires="wps">${textBox}</mc:Choice><mc:Fallback>${picture}</mc:Fallback></mc:AlternateContent>`;
};

/** The drawing and the text boxes lifted out of it, as the parser reads them. */
const parsedGroup = (xml: string): RunContent[] => {
  const [paragraph] = parseDocumentBody(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body><w:p><w:r>${xml}</w:r></w:p></w:body></w:document>`,
    null,
    null,
    null,
    RELS,
    MEDIA,
  ).content;
  if (paragraph?.type !== "paragraph")
    throw new TypeError("The group's paragraph did not parse.");
  return paragraph.content.flatMap((item) =>
    item.type === "run" ? item.content : [],
  );
};

/** A tracked change a drawing or its text boxes can stand in, or none. */
const REVISIONS = [
  null,
  { type: "insertion", id: 1 },
  { type: "insertion", id: 2 },
  { type: "deletion", id: 3 },
  { type: "moveFrom", id: 4 },
  { type: "moveTo", id: 5 },
] as const;
type Revision = (typeof REVISIONS)[number];

type GroupCase = {
  kind: GroupKind;
  host: Host;
  aligned: boolean;
  /** The drawing deleted, its lifted text boxes left behind. */
  deleted: boolean;
  /** Text between this group and what comes before it. */
  separated: boolean;
  /** The tracked change holding the drawing, and the one holding its text boxes. */
  revisions: { drawing: Revision; boxes: Revision };
  boxes: readonly { text: string; kept: boolean; edited: boolean }[];
};

const isGroupKind = (key: string): key is GroupKind => key in GROUP_PAYLOADS;

const groupCase: fc.Arbitrary<GroupCase> = fc.record({
  kind: fc.constantFrom(...Object.keys(GROUP_PAYLOADS).filter(isGroupKind)),
  host: fc.constantFrom(...HOSTS),
  aligned: fc.boolean(),
  deleted: fc.boolean(),
  separated: fc.boolean(),
  revisions: fc.record({
    drawing: fc.constantFrom(...REVISIONS),
    boxes: fc.constantFrom(...REVISIONS),
  }),
  // Texts repeat across groups and within one, and may be empty.
  boxes: fc.array(
    fc.record({
      text: fc.constantFrom("", "a", "b"),
      kept: fc.boolean(),
      edited: fc.boolean(),
    }),
    { minLength: 1, maxLength: 3 },
  ),
});

const within = (revision: Revision, run: Run): ParagraphContent =>
  revision === null
    ? run
    : {
        type: revision.type,
        info: { id: revision.id, author: "Reviewer" },
        content: [run],
      };

const textOf = (shape: RunContent): string => {
  if (shape.type !== "shape") throw new TypeError("Expected a text box.");
  const [paragraph] = shape.shape.textBody?.content ?? [];
  const [run] = paragraph?.type === "paragraph" ? paragraph.content : [];
  const [text] = run?.type === "run" ? run.content : [];
  return text?.type === "text" ? text.text : "";
};

/** The text of `element`, past the drawings in it. */
const ownText = (element: XmlElement): string =>
  getChildElements(element)
    .map((child) => {
      const name = getLocalName(child.name ?? "");
      if (name === "drawing") return "";
      if (name === "t" || name === "delText")
        return (child.elements ?? [])
          .map(({ text }) => `${text ?? ""}`)
          .join("");
      return ownText(child);
    })
    .join("");

/** Each written group's text box texts, apart from text boxes of their own. */
const written = (xml: string): { groups: string[][]; boxes: string[] } => {
  const groups: string[][] = [];
  const boxes: string[] = [];
  const walk = (element: XmlElement, group: string[] | undefined): void => {
    const name = getLocalName(element.name ?? "");
    if (name === "wgp" || name === "wpc") {
      const texts: string[] = [];
      groups.push(texts);
      for (const child of getChildElements(element)) walk(child, texts);
      return;
    }
    if (name === "txbx") {
      (group ?? boxes).push(ownText(element));
      for (const child of getChildElements(element)) walk(child, undefined);
      return;
    }
    for (const child of getChildElements(element)) walk(child, group);
  };
  walk(parseXml(xml, OOXML_NAMESPACE_SCOPE), undefined);
  return { groups, boxes: boxes.toSorted() };
};

/**
 * The group a text box was lifted out of stands right before it, past the
 * other text boxes lifted out of it: the editor keeps them together.
 */
type Head = {
  aligned: boolean;
  revision: Revision;
  texts: readonly string[];
  shown: string[];
  /** The first place a later text box can still go back into. */
  next: number;
};

test("a lifted text box goes back only into the group it stands behind, which holds its text", async () => {
  await assertProperty(
    fc.property(
      fc.array(groupCase, { minLength: 1, maxLength: 3 }),
      (cases) => {
        const content: ParagraphContent[] = [];
        const groups: string[][] = [];
        const boxes: string[] = [];
        let head: Head | undefined;
        for (const [index, group] of cases.entries()) {
          const texts = group.boxes.map(({ text }) => text);
          const [drawing, ...lifted] = parsedGroup(
            groupXml({
              id: index + 1,
              kind: group.kind,
              host: group.host,
              placement: group.aligned ? ALIGNED : FLOATING,
              texts,
            }),
          );
          if (drawing === undefined) throw new TypeError("No drawing parsed.");
          // An aligned group keeps its text boxes, which nothing lifts out,
          // and so does one the preview does not draw. One in a text box is
          // lifted inside the text box.
          const lifts = group.host === "preview" && !group.aligned;
          expect(lifted).toHaveLength(lifts ? texts.length : 0);
          if (group.separated) {
            content.push({
              type: "run",
              content: [{ type: "text", text: "between" }],
            });
            head = undefined;
          }
          if (!group.deleted) {
            content.push(
              within(group.revisions.drawing, {
                type: "run",
                content: [drawing],
              }),
            );
            const shown = [...texts];
            groups.push(shown);
            // A text box goes back only into a group the preview draws.
            if (group.host === "textBox") boxes.push("");
            head =
              group.host === "preview"
                ? {
                    aligned: group.aligned,
                    revision: group.revisions.drawing,
                    texts,
                    shown,
                    next: 0,
                  }
                : undefined;
          }
          const kept: RunContent[] = [];
          for (const [box, shape] of lifted.entries()) {
            const { kept: stays, edited } = group.boxes[box] ?? {};
            if (!stays || shape.type !== "shape") continue;
            if (edited)
              shape.shape.textBody = {
                content: [
                  {
                    type: "paragraph",
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: `e${index}b${box}` }],
                      },
                    ],
                  },
                ],
              };
            kept.push(shape);
            // A text box goes back into the group it stands behind, in its
            // revision, where that group lifts one holding the text it was
            // read from and no text box before it went back there or later.
            // Left behind by its own group, it cannot be told from one of
            // the group it then stands behind.
            if (
              head !== undefined &&
              !head.aligned &&
              head.revision === group.revisions.boxes &&
              box >= head.next &&
              head.texts[box] === texts[box]
            ) {
              head.shown[box] = textOf(shape);
              head.next = box + 1;
            } else boxes.push(textOf(shape));
          }
          if (kept.length > 0)
            content.push(
              within(group.revisions.boxes, { type: "run", content: kept }),
            );
        }
        const paragraph: Paragraph = { type: "paragraph", content };
        expect(written(serializeParagraph(paragraph))).toEqual({
          groups,
          boxes: boxes.toSorted(),
        });
      },
    ),
    {
      numRuns: 300,
      id: "a lifted text box goes back only into the group it stands behind, which holds its text",
    },
  );
});

test("a text box left behind goes back into no drawing that lifted none", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom(...Object.keys(GROUP_PAYLOADS).filter(isGroupKind)),
      fc.constantFrom(...HOSTS.filter((host) => host !== "preview")),
      fc.constantFrom(...REVISIONS),
      fc.array(
        fc.record({ text: fc.constantFrom("", "a"), edited: fc.boolean() }),
        {
          minLength: 1,
          maxLength: 3,
        },
      ),
      (kind, host, revision, generated) => {
        const texts = generated.map(({ text }) => text);
        const [hostDrawing, ...hostLifted] = parsedGroup(
          groupXml({ id: 1, kind, host, placement: FLOATING, texts }),
        );
        if (hostDrawing === undefined)
          throw new TypeError("No drawing parsed.");
        expect(hostLifted).toEqual([]);
        // A group holding the same text boxes, its drawing gone and its
        // lifted text boxes left right behind the other drawing.
        const [, ...lifted] = parsedGroup(
          groupXml({
            id: 2,
            kind,
            host: "preview",
            placement: FLOATING,
            texts,
          }),
        );
        const boxes = host === "textBox" ? [""] : [];
        for (const [index, shape] of lifted.entries()) {
          if (shape.type !== "shape") continue;
          if (generated[index]?.edited)
            shape.shape.textBody = {
              content: [
                {
                  type: "paragraph",
                  content: [
                    {
                      type: "run",
                      content: [{ type: "text", text: `e${index}` }],
                    },
                  ],
                },
              ],
            };
          boxes.push(textOf(shape));
        }
        expect(lifted).toHaveLength(texts.length);
        const paragraph: Paragraph = {
          type: "paragraph",
          content: [
            within(revision, { type: "run", content: [hostDrawing] }),
            within(revision, { type: "run", content: lifted }),
          ],
        };
        expect(written(serializeParagraph(paragraph))).toEqual({
          groups: [texts],
          boxes: boxes.toSorted(),
        });
      },
    ),
    {
      numRuns: 100,
      id: "a text box left behind goes back into no drawing that lifted none",
    },
  );
});

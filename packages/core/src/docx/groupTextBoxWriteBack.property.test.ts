/**
 * A save puts each text box lifted out of a shape group back into the group
 * it was read from, or writes it as a text box of its own: whatever happened
 * to the groups and their text boxes around it, no text box's text is lost,
 * and none is written into a group that did not hold it.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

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
import { serializeParagraph } from "./serializer/paragraphSerializer";

setDefaultTimeout(propertyTestTimeout(30_000));

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
].join(" ");

const FLOATING =
  '<wp:positionH relativeFrom="page"><wp:posOffset>500000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>250000</wp:posOffset></wp:positionV>';
/** Placed by alignment: the editor keeps its text boxes in the group. */
const ALIGNED =
  '<wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>250000</wp:posOffset></wp:positionV>';

const textBoxXml = (text: string, index: number): string =>
  `<wps:wsp><wps:cNvPr id="${20 + index}" name="Box ${index}"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="${index * 250}" y="0"/><a:ext cx="200" cy="100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;

const groupXml = (id: number, placement: string, texts: readonly string[]) =>
  `<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="7" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${placement}<wp:extent cx="2000000" cy="1000000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Group ${id}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="1000" cy="500"/></a:xfrm></wpg:grpSpPr>${texts.map(textBoxXml).join("")}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;

/** The drawing and the text boxes lifted out of it, as the parser reads them. */
const parsedGroup = (xml: string): RunContent[] => {
  const [paragraph] = parseDocumentBody(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body><w:p><w:r>${xml}</w:r></w:p></w:body></w:document>`,
  ).content;
  if (paragraph?.type !== "paragraph")
    throw new TypeError("The group's paragraph did not parse.");
  return paragraph.content.flatMap((item) =>
    item.type === "run" ? item.content : [],
  );
};

type GroupCase = {
  aligned: boolean;
  /** The drawing deleted, its lifted text boxes left behind. */
  deleted: boolean;
  /** Which tracked insertion holds the drawing and its text boxes. */
  revisions: { drawing: number; boxes: number };
  boxes: readonly { kept: boolean; edited: boolean }[];
};

const groupCase: fc.Arbitrary<GroupCase> = fc.record({
  aligned: fc.boolean(),
  deleted: fc.boolean(),
  revisions: fc.record({
    drawing: fc.constantFrom(0, 1, 2),
    boxes: fc.constantFrom(0, 1, 2),
  }),
  boxes: fc.array(fc.record({ kept: fc.boolean(), edited: fc.boolean() }), {
    minLength: 1,
    maxLength: 3,
  }),
});

const within = (revision: number, run: Run): ParagraphContent =>
  revision === 0
    ? run
    : {
        type: "insertion",
        info: { id: revision, author: "Reviewer" },
        content: [run],
      };

const textOf = (shape: RunContent): string => {
  if (shape.type !== "shape") throw new TypeError("Expected a text box.");
  const [paragraph] = shape.shape.textBody?.content ?? [];
  const [run] = paragraph?.type === "paragraph" ? paragraph.content : [];
  const [text] = run?.type === "run" ? run.content : [];
  return text?.type === "text" ? text.text : "";
};

/** Each written drawing's text box texts, groups apart from text boxes of their own. */
const written = (xml: string): { groups: string[][]; boxes: string[] } => {
  const groups: string[][] = [];
  const boxes: string[] = [];
  for (const [drawing] of xml.matchAll(/<w:drawing>.*?<\/w:drawing>/gsu)) {
    const texts = [
      ...drawing.matchAll(/<wps:txbx>.*?<w:t[^>]*>([^<]*)<\/w:t>/gsu),
    ].map(([, text]) => text ?? "");
    if (drawing.includes("<wpg:wgp>")) groups.push(texts);
    else boxes.push(...texts);
  }
  return { groups, boxes: boxes.toSorted() };
};

test("a lifted text box goes back only into a group that held its text", () => {
  assertProperty(
    fc.property(
      fc.array(groupCase, { minLength: 1, maxLength: 3 }),
      (cases) => {
        const content: ParagraphContent[] = [];
        const groups: string[][] = [];
        const boxes: string[] = [];
        for (const [index, group] of cases.entries()) {
          const texts = group.boxes.map((_, box) => `g${index}b${box}`);
          const [drawing, ...lifted] = parsedGroup(
            groupXml(index + 1, group.aligned ? ALIGNED : FLOATING, texts),
          );
          if (drawing === undefined) throw new TypeError("No drawing parsed.");
          // An aligned group keeps its text boxes, which nothing lifts out.
          expect(lifted).toHaveLength(group.aligned ? 0 : texts.length);
          const kept: RunContent[] = [];
          const shown = [...texts];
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
            // A text box goes back only beside its group, in its revision.
            if (
              !group.deleted &&
              group.revisions.drawing === group.revisions.boxes
            )
              shown[box] = textOf(shape);
            else boxes.push(textOf(shape));
          }
          if (!group.deleted) {
            content.push(
              within(group.revisions.drawing, {
                type: "run",
                content: [drawing],
              }),
            );
            groups.push(shown);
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
      numRuns: 200,
      id: "a lifted text box goes back only into a group that held its text",
    },
  );
});

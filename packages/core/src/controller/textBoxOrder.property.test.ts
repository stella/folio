/**
 * Which drawing covers which is the same before and after a save, whichever
 * of the two drawing formats each is written in.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import { publishCanonicalProjection } from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { createEmptyDocx } from "../docx/rezip";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
/** `z-index` of a drawing behind the text, less its `relativeHeight`. */
const BEHIND = -503_316_480;

type Drawing = { kind: "line" | "box" | "modern"; z: number };
const story = (text: string) =>
  `<w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent>`;
const markup = ({ kind, z }: Drawing, index: number) => {
  const style = `position:absolute;margin-left:0;margin-top:0;width:100pt;height:50pt;z-index:${z}`;
  if (kind === "line")
    return `<w:pict><v:line id="Item${index}" style="${style}" from="0,0" to="100pt,50pt"/></w:pict>`;
  if (kind === "box")
    return `<w:pict><v:shape id="Item${index}" type="#_x0000_t202" style="${style}"><v:textbox>${story(`Text${index}`)}</v:textbox></v:shape></w:pict>`;
  return `<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${z < 0 ? z - BEHIND : z}" behindDoc="${z < 0 ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="${index + 50}" name="Item${index}"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx>${story(`Text${index}`)}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;
};
const packageOf = async (drawings: readonly Drawing[]) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document ${NS}><w:body><w:p>${drawings
      .map((drawing, index) => `<w:r>${markup(drawing, index)}</w:r>`)
      .join(
        "",
      )}<w:r><w:t>Host</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
  );
  return (await zip.generate()).slice().buffer;
};
const bodyOf = async (buffer: ArrayBuffer) =>
  (
    (await ZipArchive.read(buffer)).entry("word/document.xml") ??
    panic("Missing body")
  ).text();

/** The drawings from the lowest to the topmost, each by its line or text. */
const orderOf = (xml: string) => {
  const read = xml.replaceAll(/<mc:Fallback>.*?<\/mc:Fallback>/gsu, "");
  const found = [
    ...read.matchAll(/<wp:anchor\b.*?<\/wp:anchor>|<w:pict\b.*?<\/w:pict>/gsu),
  ].map(([drawing], at) => {
    const name =
      /Text\d+/u.exec(drawing)?.at(0) ??
      /Item\d+/u.exec(drawing)?.at(0) ??
      panic("Unnamed drawing");
    const height = /relativeHeight="(\d+)"/u.exec(drawing)?.at(1);
    const z =
      height === undefined
        ? Number(/z-index:(-?\d+)/u.exec(drawing)?.at(1))
        : Number(height) + (drawing.includes('behindDoc="1"') ? BEHIND : 0);
    return { name, z, at };
  });
  return found
    .toSorted((left, right) => left.z - right.z || left.at - right.at)
    .map(({ name }) => name);
};

/** Both saves after typing into the text `target`. */
const savesAfterTyping = async (bytes: ArrayBuffer, target: string) => {
  const { session } = (await openCanonicalDocxSession(bytes)).unwrap();
  const state = EditorState.create({ doc: session.projection.doc });
  let from = -1;
  state.doc.descendants((node, at) => {
    if (node.text?.includes(target)) from = at;
  });
  const commit = session
    .prepareReplace(state, { from, to: from, text: "X", semantic: "typing" })
    .unwrap();
  publishCanonicalProjection({ session, state, commit }).unwrap();
  return Promise.all(
    [true, false].map(async (selectiveSave) =>
      bodyOf(
        (
          await serializeCanonicalSave({
            snapshot: session.captureSaveSnapshot(),
            featureFlags: { selectiveSave },
          })
        ).buffer,
      ),
    ),
  );
};

// Heights authors' files hold: the same number in front of the text, and one
// fixed distance apart behind it.
for (const [z, attributes] of [
  [251_660_000, 'relativeHeight="251660000" behindDoc="0"'],
  [7, 'relativeHeight="7" behindDoc="0"'],
  [0, 'relativeHeight="0" behindDoc="0"'],
  [-251_657_216, 'relativeHeight="251659264" behindDoc="1"'],
  [-254_867_456, 'relativeHeight="248449024" behindDoc="1"'],
  [-1, 'relativeHeight="503316479" behindDoc="1"'],
  [99_999_999_999, 'relativeHeight="4294967295" behindDoc="0"'],
  [-99_999_999_999, 'relativeHeight="0" behindDoc="1"'],
] as const)
  test(`a box at z-index ${z} keeps its height`, async () => {
    const bytes = await packageOf([{ kind: "box", z }]);
    const [inPlace, rewritten] = await savesAfterTyping(bytes, "Text0");
    expect(inPlace).toContain(`z-index:${z}`);
    expect(rewritten).toContain("XText0");
    expect(rewritten).toContain(attributes);
  });

for (const under of ["line", "box"] as const)
  test(`a ${under} under a box stays under it`, async () => {
    const bytes = await packageOf([
      { kind: "box", z: 251_660_000 },
      { kind: under, z: 251_659_000 },
    ]);
    const before = orderOf(await bodyOf(bytes));
    for (const xml of await savesAfterTyping(bytes, "Text0"))
      expect(orderOf(xml)).toEqual(before);
  });

test(
  "the order of all drawings is the same after a save",
  async () => {
    await fc.assert(
      fc.asyncProperty(
        fc.uniqueArray(
          fc.record({
            kind: fc.constantFrom("line", "box", "modern"),
            z: fc.oneof(
              fc.integer({ min: 0, max: 5 }),
              fc.integer({ min: 251_650_000, max: 251_670_000 }),
              fc.integer({ min: -251_670_000, max: -251_640_000 }),
            ),
          }),
          { minLength: 1, maxLength: 5, selector: ({ z }) => z },
        ),
        async (others) => {
          const drawings: Drawing[] = [
            ...others,
            { kind: "box", z: 251_661_500 },
          ];
          const bytes = await packageOf(drawings);
          const before = orderOf(await bodyOf(bytes));
          const target = `Text${drawings.length - 1}`;
          for (const xml of await savesAfterTyping(bytes, target))
            expect(orderOf(xml)).toEqual(before);
        },
      ),
      propertyConfig({ numRuns: 60 }),
    );
  },
  propertyTestTimeout(30_000),
);

/**
 * A text box is in a saved file as often as it was in the opened one,
 * whatever wraps the run that draws it.
 *
 * The run parser keeps every text box as its markup, and the text-box pass
 * exchanges the ones it reaches for editable shapes. The wrappers here nest in
 * each other, so a wrapper the pass does not enter, or does not know, is part
 * of the input rather than a case somebody has to remember.
 */

import { isTaggedError, panic, Result } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import { publishCanonicalProjection } from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocumentBodyTree } from "../docx/documentParser";
import { parseDocx } from "../docx/parser";
import { standalonePreviewLedger } from "../docx/previewBudget";
import { createDocx, createEmptyDocx } from "../docx/rezip";
import { parseXml, type XmlElement } from "../docx/xmlParser";
import type { Run } from "../types/document";
import { readModel } from "../types/documentModel";
import { canonicalCopy, prepareCanonicalPaste } from "./canonicalClipboard";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:x="urn:sample:unknown"';

const story = (text: string) =>
  `<w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent>`;
const rect = (text: string) =>
  `<v:rect style="width:100pt;height:50pt"><v:textbox>${story(text)}</v:textbox></v:rect>`;
const wps = (text: string) =>
  `<w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="41" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx>${story(text)}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const member = (id: number, body = "") =>
  `<wps:wsp><wps:cNvPr id="${id}" name="Member"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr>${body}<wps:bodyPr/></wps:wsp>`;
const members = `${member(52)}${member(53, `<wps:txbx>${story("Alpha")}</wps:txbx>`)}${member(54, `<wps:txbx>${story("Bravo")}</wps:txbx>`)}`;
const BOXES = {
  single: `<w:pict>${rect("Alpha")}</w:pict>`,
  group: `<w:pict><v:group style="width:300pt;height:60pt" coordsize="300,60">${rect("Alpha")}${rect("Bravo")}</v:group></w:pict>`,
  modern: `<mc:AlternateContent><mc:Choice Requires="wps">${wps("Alpha")}</mc:Choice><mc:Fallback><w:pict>${rect("Alpha")}</w:pict></mc:Fallback></mc:AlternateContent>`,
  bare: wps("Alpha"),
  pair: `<mc:AlternateContent><mc:Choice Requires="wps">${wps("Alpha")}${wps("Bravo").replace('id="41"', 'id="43"')}</mc:Choice><mc:Fallback><w:pict>${rect("Alpha")}</w:pict></mc:Fallback></mc:AlternateContent>`,
  modernGroup: `<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="51" name="Group"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/><a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="635000"/></a:xfrm></wpg:grpSpPr>${members}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing>`,
};
const run = (inner: string) => `<w:r>${inner}</w:r>`;
const wrap =
  (tag: string, attributes = "") =>
  (inner: string) =>
    `<w:${tag}${attributes && " " + attributes}>${inner}</w:${tag}>`;
const review = 'w:id="7" w:author="Reviewer"';
const char = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
const WRAPPERS: Record<string, (inner: string) => string> = {
  none: (inner) => inner,
  hyperlink: wrap("hyperlink", 'w:anchor="mark"'),
  fldSimple: wrap("fldSimple", 'w:instr=" DOCPROPERTY Title "'),
  complexField: (inner) =>
    char("begin") +
    run("<w:instrText> DOCPROPERTY Title </w:instrText>") +
    char("separate") +
    inner +
    char("end"),
  smartTag: wrap("smartTag", 'w:element="place" w:uri="urn:sample"'),
  customXml: wrap("customXml", 'w:element="part" w:uri="urn:sample"'),
  dir: wrap("dir", 'w:val="rtl"'),
  bdo: wrap("bdo", 'w:val="rtl"'),
  sdt: (inner) =>
    `<w:sdt><w:sdtPr><w:id w:val="98"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`,
  ins: wrap("ins", review),
  del: wrap("del", review),
  moveFrom: wrap("moveFrom", review),
  moveTo: wrap("moveTo", review),
  ruby: (inner) =>
    run(
      `<w:ruby><w:rubyPr/><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase>${inner}</w:rubyBase></w:ruby>`,
    ),
  alternate: (inner) =>
    `<mc:AlternateContent><mc:Choice Requires="wps">${inner}</mc:Choice></mc:AlternateContent>`,
  unknown: (inner) => `<x:holder>${inner}</x:holder>`,
};
const packageOf = async (inline: string) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document ${NS}><w:body><w:p><w:r><w:t>Host</w:t></w:r>${inline}<w:r><w:t>End</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
  );
  return (await zip.generate()).slice().buffer;
};
const bodyOf = async (buffer: ArrayBuffer) =>
  (
    (await ZipArchive.read(buffer)).entry("word/document.xml") ??
    panic("Missing body")
  ).text();
/** Both saves after typing at the start, or none where the edit is refused. */
const typedSaves = async (bytes: ArrayBuffer) => {
  const { session } = (await openCanonicalDocxSession(bytes)).unwrap();
  const state = EditorState.create({ doc: session.projection.doc });
  let from = -1;
  state.doc.descendants((node, at) => {
    if (from < 0 && node.text?.includes("Host")) from = at;
  });
  const commit = session.prepareReplace(state, {
    from,
    to: from,
    text: "X",
    semantic: "typing",
  });
  if (commit.isErr()) return [];
  publishCanonicalProjection({
    session,
    state,
    commit: commit.value,
  }).unwrap();
  const saves: ArrayBuffer[] = [];
  for (const selectiveSave of [true, false])
    saves.push(
      (
        await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          featureFlags: { selectiveSave },
        })
      ).buffer,
    );
  return saves;
};
const REFUSALS = new Set([
  "UnrepresentableTrackedCaptureError",
  "UnrepresentableTrackedFieldChildError",
]);
/** The file written from the opened model, or the refusal of its nesting. */
const savedAsOpened = async (bytes: ArrayBuffer) => {
  const document = await parseDocx(bytes);
  const saved = await Result.tryPromise({
    try: async () => await createDocx(document),
    catch: (cause) => cause,
  });
  if (saved.isOk()) return { type: "saved", buffer: saved.value } as const;
  const { error } = saved;
  if (!isTaggedError(error) || !REFUSALS.has(error._tag)) throw error;
  return { type: "refused", tag: error._tag } as const;
};
/** The body after typing, saving over the opened file, undoing and saving. */
const undoneAfterSave = async (bytes: ArrayBuffer, selectiveSave: boolean) => {
  const { session } = (await openCanonicalDocxSession(bytes)).unwrap();
  const save = () =>
    serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      featureFlags: { selectiveSave },
    });
  const typing = EditorState.create({ doc: session.projection.doc });
  publishCanonicalProjection({
    session,
    state: typing,
    commit: session
      .prepareReplace(typing, { from: 1, to: 1, text: "X", semantic: "typing" })
      .unwrap(),
  }).unwrap();
  const { version } = session.captureSaveSnapshot();
  const { buffer } = await save();
  if (session.beginSaveBaseline(version))
    session.completeSaveBaseline(version, await parseDocx(buffer.slice(0)));
  const undoing = EditorState.create({ doc: session.projection.doc });
  publishCanonicalProjection({
    session,
    state: undoing,
    commit: session.prepareUndo(undoing).unwrap(),
  }).unwrap();
  return bodyOf((await save()).buffer);
};
const isGroupRun = (value: object): value is Run =>
  "type" in value &&
  value.type === "run" &&
  "content" in value &&
  Array.isArray(value.content) &&
  value.content.some(
    (item: object) => "liftedTextBoxes" in item && item.liftedTextBoxes,
  );
/** How often each box text stands, counting a compatibility pair once. */
const boxTexts = (xml: string) => {
  const read = xml.replaceAll(/<mc:Fallback>.*?<\/mc:Fallback>/gsu, "");
  return ["Alpha", "Bravo"].map((text) => read.split(text).length - 1);
};

const kindArbitrary = fc.constantFrom(...Object.values(BOXES));
const wrapperArbitrary = fc.constantFrom(...Object.keys(WRAPPERS));
const nested = (names: readonly string[], inner: string) => {
  let within = inner;
  for (const name of names.toReversed())
    within = (WRAPPERS[name] ?? panic("Unknown wrapper"))(within);
  return within;
};

test(
  "every box text of the source is in the saved file exactly once",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.array(wrapperArbitrary, { maxLength: 3 }),
        kindArbitrary,
        async (names, box) => {
          const inline = nested(names, run(box));
          const bytes = await packageOf(inline);
          const expected = boxTexts(inline);
          const typed = await typedSaves(bytes);
          // A nesting that refuses typing does so around plain text as well.
          if (typed.length === 0) {
            const plain = await packageOf(
              nested(names, run("<w:t>Text</w:t>")),
            );
            expect(await typedSaves(plain)).toEqual([]);
          }
          const opened = await savedAsOpened(bytes);
          // So does one the writer refuses, and with the same refusal.
          if (opened.type === "refused") {
            const plain = await packageOf(
              nested(names, run("<w:t>Text</w:t>")),
            );
            expect(await savedAsOpened(plain)).toEqual(opened);
          }
          const saves =
            opened.type === "saved" ? [...typed, opened.buffer] : typed;
          for (const saved of saves) {
            expect(boxTexts(await bodyOf(saved))).toEqual(expected);
            // Opening the saved file again, editing and saving keeps it so.
            for (const again of await typedSaves(saved))
              expect(boxTexts(await bodyOf(again))).toEqual(expected);
          }
        },
      ),
      {
        id: "every box text of the source is in the saved file exactly once",
        numRuns: 60,
      },
    );
  },
  propertyTestTimeout(30_000),
);

test("every box in every wrapper is written once, round after round", async () => {
  for (const [name, box] of Object.entries(BOXES))
    for (const wrapper of Object.keys(WRAPPERS)) {
      const inline = nested([wrapper], run(box));
      let bytes = await packageOf(inline);
      for (const round of [1, 2, 3]) {
        const document = await parseDocx(bytes);
        // Without the source package the body is written from the model.
        delete document.originalBuffer;
        bytes = await createDocx(document);
        expect([
          name,
          wrapper,
          round,
          ...boxTexts(await bodyOf(bytes)),
        ]).toEqual([name, wrapper, round, ...boxTexts(inline)]);
      }
    }
});

for (const [name, box] of Object.entries(BOXES)) {
  const linked = nested(["hyperlink"], run(box));

  test(`a ${name} box in a link survives in notes, headers and comments`, async () => {
    const zip = await ZipArchive.read(await packageOf(""));
    const part = (kind: string, content: string) =>
      `<w:${kind} ${NS}>${content}</w:${kind}>`;
    const paragraph = `<w:p><w:r><w:t>Host</w:t></w:r>${linked}</w:p>`;
    const parts = {
      header: part("hdr", paragraph),
      footnotes: part(
        "footnotes",
        `<w:footnote w:id="1">${paragraph}</w:footnote>`,
      ),
      comments: part(
        "comments",
        `<w:comment w:id="1" w:author="Reviewer">${paragraph}</w:comment>`,
      ),
    };
    const append = async (file: string, end: string, added: string) => {
      const xml = await (zip.entry(file) ?? panic("Missing part")).text();
      zip.set(file, xml.replace(end, added + end));
    };
    const office =
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    for (const [file, xml] of Object.entries(parts)) {
      zip.set(`word/${file}.xml`, xml);
      await append(
        "[Content_Types].xml",
        "</Types>",
        `<Override PartName="/word/${file}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${file}+xml"/>`,
      );
      await append(
        "word/_rels/document.xml.rels",
        "</Relationships>",
        `<Relationship Id="rId_${file}" Type="${office}/${file}" Target="${file}.xml"/>`,
      );
    }
    await append(
      "word/document.xml",
      "</w:p><w:sectPr/>",
      '<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:commentReference w:id="1"/></w:r>',
    );
    zip.set(
      "word/document.xml",
      (
        await (zip.entry("word/document.xml") ?? panic("Missing body")).text()
      ).replace(
        "<w:sectPr/>",
        '<w:sectPr><w:headerReference w:type="default" r:id="rId_header"/></w:sectPr>',
      ),
    );
    const document = await parseDocx((await zip.generate()).slice().buffer);
    // Without the source package every part is written from the model.
    delete document.originalBuffer;
    const saved = await ZipArchive.read(await createDocx(document));
    const texts: number[][] = [];
    for (const file of saved.paths())
      if (/^word\/(?:header|footnotes|comments)\d*\.xml$/u.test(file)) {
        const xml = await (saved.entry(file) ?? panic("Missing part")).text();
        if (xml.includes("Host")) texts.push(boxTexts(xml));
      }
    expect(texts).toEqual([
      boxTexts(linked),
      boxTexts(linked),
      boxTexts(linked),
    ]);
  });

  for (const wrapper of ["none", "hyperlink", "fldSimple", "smartTag"])
    test(`copying a paragraph with a ${name} box in ${wrapper} repeats it once under its own ids`, async () => {
      const inline = nested([wrapper], run(box));
      const { session } = (
        await openCanonicalDocxSession(await packageOf(inline))
      ).unwrap();
      const { doc } = session.projection;
      const state = EditorState.create({
        doc,
        selection: TextSelection.create(doc, 1, doc.content.size - 2),
      });
      const copy = canonicalCopy(state);
      const commit = prepareCanonicalPaste({
        session,
        state,
        slice: copy.slice,
        pasteTarget: 1,
        sourceDocument: readModel(session.document),
        sourceCopy: copy,
      }).unwrap();
      publishCanonicalProjection({ session, state, commit }).unwrap();
      const xml = await bodyOf(await createDocx(readModel(session.document)));
      // A pasted group keeps its first box only, wrapped or not.
      expect(boxTexts(xml).at(0)).toBe(2);
      const ids = [...xml.matchAll(/<wp:docPr id="(\d+)"/gu)].map(
        ([, id]) => id,
      );
      expect(new Set(ids).size).toBe(ids.length);
    });

  test(`undo after a save keeps a ${name} box in a wrapper`, async () => {
    for (const wrapper of ["none", "hyperlink", "fldSimple"])
      for (const selectiveSave of [true, false]) {
        const inline = nested([wrapper], run(box));
        const saved = await undoneAfterSave(
          await packageOf(inline),
          selectiveSave,
        );
        expect(saved).not.toContain("XHost");
        expect(boxTexts(saved)).toEqual(boxTexts(inline));
      }
  });

  for (const decision of ["accept", "reject"] as const)
    test(`${decision} beside and around a ${name} box in a link`, async () => {
      for (const [inline, kept] of [
        [nested(["ins"], run("<w:t>New</w:t>")) + linked, true],
        [nested(["ins"], linked), decision === "accept"],
      ] as const) {
        const reviewer = await FolioDocxReviewer.fromBuffer(
          await packageOf(inline),
        );
        const result =
          decision === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
        expect(result.skipped).toEqual([]);
        expect(boxTexts(await bodyOf(await reviewer.toBuffer()))).toEqual(
          kept ? boxTexts(linked) : [0, 0],
        );
      }
    });
}

test("a box stays where its run stands, after a field and among other content", async () => {
  const field = nested(["complexField"], run("<w:t>Result</w:t>"));
  for (const box of Object.values(BOXES)) {
    const saved = await bodyOf(
      await createDocx(
        await parseDocx(
          await packageOf(
            field + run("<w:rPr><w:b/></w:rPr>" + box + "<w:t>After</w:t>"),
          ),
        ),
      ),
    );
    const order = ["Host", "Result", "Alpha", "After", "End"].map((text) =>
      saved.indexOf(text),
    );
    expect(order).toEqual(order.toSorted((left, right) => left - right));
    expect(order).not.toContain(-1);
  }
});

test("a box in a field result stays in it, in its order", async () => {
  const text = (value: string) => run(`<w:t>${value}</w:t>`);
  const field = (instruction: string, ...result: string[]) =>
    char("begin") +
    run(`<w:instrText>${instruction}</w:instrText>`) +
    char("separate") +
    result.join("") +
    char("end");
  const link = ' HYPERLINK "https://example.com" ';
  for (const box of [BOXES.single, BOXES.modern, BOXES.bare]) {
    const alpha = run(box);
    const bravo = run(box.replaceAll("Alpha", "Bravo"));
    const mixed = [text("Left"), alpha, text("Mid"), bravo, text("Right")];
    for (const inline of [
      field(link, alpha),
      field(link, ...mixed),
      field(link, mixed.join("").replaceAll("</w:r><w:r>", "")),
      field(" DOCPROPERTY Title ", field(" DOCPROPERTY Subject ", alpha)),
      nested(["ins"], field(link, ...mixed)),
    ]) {
      const bytes = await packageOf(inline);
      const order = (xml: string) =>
        [
          ...xml
            .replaceAll(/<mc:Fallback>.*?<\/mc:Fallback>/gsu, "")
            .matchAll(
              /fldCharType="\w+"|(?<=>)(?:Left|Alpha|Mid|Bravo|Right)(?=<)/gu,
            ),
        ].map(([part]) => part);
      const saves = [
        ...(await typedSaves(bytes)),
        await createDocx(await parseDocx(bytes)),
      ];
      expect(saves).toHaveLength(3);
      for (const saved of saves)
        expect(order(await bodyOf(saved))).toEqual(order(inline));
    }
  }
});

test("a box in a wrapper does not go back into a group outside it", async () => {
  for (const wrapped of [0, 1]) {
    const group = run(BOXES.modernGroup);
    const parts = [group, group.replace('id="51"', 'id="55"')].map(
      (inline, index) =>
        index === wrapped ? nested(["smartTag"], inline) : inline,
    );
    const document = await parseDocx(await packageOf(parts.join("")));
    delete document.originalBuffer;
    const groups: Run[] = [];
    const visit = (value: unknown) => {
      if (value === null || typeof value !== "object") return;
      if (isGroupRun(value)) groups.push(value);
      for (const child of Object.values(value)) visit(child);
    };
    visit(document.package.document.content);
    const [first, second] = groups;
    if (!first || !second || groups.length !== 2)
      return panic("Expected two groups");
    // The first group keeps its drawing only, the second its boxes only.
    first.content = first.content.filter(({ type }) => type !== "shape");
    second.content = second.content.filter(({ type }) => type !== "drawing");
    const alpha = second.content.at(0);
    const paragraph =
      alpha?.type === "shape" ? alpha.shape.textBody?.content.at(0) : undefined;
    const text =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    if (text?.type !== "run") return panic("Expected the box text");
    text.content = [{ type: "text", text: "Changed" }];
    const xml = await bodyOf(await createDocx(document));
    const written = /<wpg:wgp>.*?<\/wpg:wgp>/su.exec(xml)?.at(0);
    expect(written).toContain("Alpha");
    expect(written).not.toContain("Changed");
    expect(xml).toContain("Changed");
  }
});

test("a box kept as markup no longer needs the source it was read from", () => {
  const empty = (element: XmlElement) => {
    for (const child of element.elements ?? []) empty(child);
    element.elements = [];
    element.attributes = {};
  };
  const expectPlain = (value: unknown) => {
    if (value === null || typeof value !== "object") return;
    for (const property of Object.values(
      Object.getOwnPropertyDescriptors(value),
    )) {
      expect(property.get).toBeUndefined();
      expectPlain(property.value);
    }
  };
  let kept = 0;
  for (const box of Object.values(BOXES))
    for (const wrapper of Object.values(WRAPPERS)) {
      const doc = parseXml(
        `<w:document ${NS}><w:body><w:p>${wrapper(run(box))}</w:p></w:body></w:document>`,
      );
      const body = parseDocumentBodyTree({
        doc,
        styles: null,
        theme: null,
        numbering: null,
        rels: null,
        media: null,
        previews: standalonePreviewLedger(),
      });
      empty(doc);
      expectPlain(body);
      const read = JSON.stringify(body);
      expect(read).toContain("Alpha");
      expect(JSON.stringify(body)).toBe(read);
      expect(JSON.stringify(structuredClone(body))).toBe(read);
      kept += Number(read.includes('"rawXmlMode":"preserveOnly"'));
    }
  expect(kept).toBeGreaterThan(0);
});

test("an alternate that holds more than one drawing keeps them all", async () => {
  const bravo = BOXES.bare.replaceAll("Alpha", "Bravo");
  const picture =
    '<w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="42" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic></wp:inline></w:drawing>';
  const artwork =
    '<w:pict><v:rect style="width:20pt;height:10pt" fillcolor="#336699"/></w:pict>';
  for (const [content, held] of [
    [BOXES.bare + bravo, ["Alpha", "Bravo"]],
    [BOXES.bare + picture, ["Alpha", 'name="Picture"']],
    [picture + BOXES.bare, ["Alpha", 'name="Picture"']],
    [BOXES.single + bravo, ["Alpha", "Bravo"]],
    [bravo + BOXES.single, ["Alpha", "Bravo"]],
    [artwork + bravo, ['fillcolor="#336699"', "Bravo"]],
    [bravo + artwork, ['fillcolor="#336699"', "Bravo"]],
  ] as const)
    for (const alternate of [
      `<mc:Choice Requires="x"/><mc:Fallback>${content}</mc:Fallback>`,
      `<mc:Fallback>${content}</mc:Fallback>`,
      `<mc:Choice Requires="wps">${content}</mc:Choice>`,
    ]) {
      const bytes = await packageOf(
        run(`<mc:AlternateContent>${alternate}</mc:AlternateContent>`),
      );
      const saves = [
        ...(await typedSaves(bytes)),
        await createDocx(await parseDocx(bytes)),
      ];
      expect(saves).toHaveLength(3);
      for (const saved of saves) {
        const xml = await bodyOf(saved);
        for (const part of held) expect(xml.split(part)).toHaveLength(2);
      }
    }
});

test("a box inside a box is held by the one around it", async () => {
  const inner = run(BOXES.single.replace("Alpha", "Bravo"));
  const outer = run(BOXES.bare.replace("</w:r></w:p>", `</w:r>${inner}</w:p>`));
  const document = await parseDocx(await packageOf(outer));
  delete document.originalBuffer;
  expect(boxTexts(await bodyOf(await createDocx(document)))).toEqual([1, 1]);
});

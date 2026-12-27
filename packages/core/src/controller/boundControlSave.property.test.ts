/**
 * A control bound to a custom XML part shows the value of one node, and
 * opening fills it from there: an edit survives a reopen only when the save
 * writes it to the node and to every other control bound to it.
 */
import { panic } from "better-result";
import { expect, setDefaultTimeout, spyOn, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState, TextSelection } from "prosemirror-state";

import { escapeXmlAttribute, escapeXmlText } from "@stll/docx-core";
import {
  type ClientChangeBatch,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type EditorIntent,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  type CanonicalSession,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import * as canonicalSave from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createEmptyDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import type {
  BlockContent,
  InlineSdt,
  Paragraph,
  ParagraphContent,
} from "../types/document";
import { readModel, type ReadonlyDocument } from "../types/documentModel";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";

setDefaultTimeout(propertyTestTimeout(120_000));

const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const STORE_IDS = [
  "{40F1E010-9EA5-11D5-BC2B-00B0D01368D7}",
  "{40F1E010-9EA5-11D5-BC2B-00B0D01368D8}",
] as const;
const PREFIXES = `xmlns:p='urn:contract'`;

/** Where a store holds a value: how a binding names it and how it is spelled. */
const NODES = [
  { xpath: "/p:deal/p:party[1]", spell: escapeXmlText },
  { xpath: "/p:deal[1]/p:party[2]/text()", spell: escapeXmlText },
  { xpath: "/p:deal/p:terms/@place", spell: escapeXmlAttribute },
  { xpath: "/p:deal/p:terms/p:note", spell: escapeXmlText },
] as const;

type RawValues = readonly string[];

/** A store whose text holds each node's value between markup a save keeps. */
const storeXml = ([first, second, place, note]: RawValues): string =>
  `<?xml version="1.0" encoding="UTF-8"?>\n<!-- kept </note> --><c:deal xmlns:c="urn:contract"  xmlns="urn:other"><party>other</party>\n  <c:party kind='a>b'>${first ?? ""}</c:party><c:party>${second ?? ""}</c:party><c:terms place="${place ?? ""}" kept='1' ><c:note\n>${note ?? ""}</c:note></c:terms></c:deal>\n`;

const valueArb = fc.constantFrom(
  "First & Co",
  "two  words",
  "a<b",
  "x",
  "Ž",
  "",
);

/** What a control shows in place of a value, marked `w:showingPlcHdr`. */
const PROMPT = "Click here";

/** Leans to the first, so that controls often share a node. */
const placeArb = (count: number) =>
  fc.oneof(
    { weight: 2, arbitrary: fc.constant(0) },
    { weight: 1, arbitrary: fc.nat({ max: count - 1 }) },
  );

const controlArb = fc.record({
  store: placeArb(STORE_IDS.length),
  node: placeArb(NODES.length),
  place: fc.constantFrom("inline", "block", "header"),
  /**
   * The control's text may be older than its store, a prompt, or hold a
   * reviewer's suggestion no one has judged: an insertion its store already
   * holds, or, of a control around paragraphs, a break it does not hold yet
   * ("broken") or one it no longer holds ("joined").
   */
  shown: fc.constantFrom(
    "store",
    "stale",
    "stale",
    "prompt",
    "pending",
    "pending",
    "broken",
    "joined",
  ),
  id: fc.constantFrom("stated", "missing"),
  runs: fc.constantFrom("one", "two"),
});
const packageArb = fc.record({
  values: fc.array(
    fc.array(valueArb, { minLength: NODES.length, maxLength: NODES.length }),
    { minLength: STORE_IDS.length, maxLength: STORE_IDS.length },
  ),
  controls: fc.array(controlArb, { minLength: 1, maxLength: 5 }),
});
type GeneratedPackage = ReturnType<typeof packageArb.generate>["value"];
type GeneratedControl = GeneratedPackage["controls"][number];

const sourceStores = ({ values }: GeneratedPackage): string[][] =>
  values.map((store) =>
    store.map((value, node) => NODES[node]?.spell(value) ?? ""),
  );

/** What every node holds in the documents of twins. */
const TWIN_VALUE = "alpha";

const bindingXml = (store: number, node: number) =>
  `<w:dataBinding w:prefixMappings="${PREFIXES}" w:xpath="${NODES[node]?.xpath ?? ""}" w:storeItemID="${STORE_IDS[store] ?? ""}"/><w:text/>`;

const twinXml = (node: number, id: number | undefined) =>
  `<w:sdt><w:sdtPr><w:tag w:val="twin"/>${id === undefined ? "" : `<w:id w:val="${String(id)}"/>`}${bindingXml(0, node)}</w:sdtPr><w:sdtContent><w:r><w:t>${TWIN_VALUE}</w:t></w:r></w:sdtContent></w:sdt>`;

const isSplit = (shown: GeneratedControl["shown"]) =>
  shown === "broken" || shown === "joined";

const controlXml = (
  { store, node, shown, runs, place, id }: GeneratedControl,
  index: number,
  value: string,
) => {
  const texts = {
    store: value,
    stale: `old ${value}`,
    prompt: PROMPT,
    pending: value,
    broken: value,
    joined: value,
  } as const satisfies Record<GeneratedControl["shown"], string>;
  const text = texts[shown];
  const run = (piece: string, properties = "") =>
    `<w:r>${properties}<w:t xml:space="preserve">${escapeXmlText(piece)}</w:t></w:r>`;
  const [first = "", ...rest] = text;
  const pending = `${run(first)}<w:ins w:id="${String(index + 60)}" w:author="Reviewer">${run(rest.join(""))}</w:ins>`;
  const plain =
    runs === "one" || rest.length === 0
      ? run(text)
      : `${run(first, "<w:rPr><w:b/></w:rPr>")}${run(rest.join(""))}`;
  const content = shown === "pending" && rest.length > 0 ? pending : plain;
  const paragraph = (inner: string, series = 1) =>
    `<w:p w14:paraId="${String(series)}000000${String(index + 1)}">${inner}</w:p>`;
  const control = (inner: string) =>
    `<w:sdt><w:sdtPr><w:tag w:val="${String(index)}"/>${id === "stated" ? `<w:id w:val="${String(index + 40)}"/>` : ""}${shown === "prompt" ? "<w:showingPlcHdr/>" : ""}${bindingXml(store, node)}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  if (place === "block" && isSplit(shown) && rest.length > 0) {
    const mark = `<w:pPr><w:rPr><w:${shown === "broken" ? "ins" : "del"} w:id="${String(index + 60)}" w:author="Reviewer"/></w:rPr></w:pPr>`;
    return control(
      `${paragraph(`${mark}${run(first)}`)}${paragraph(run(rest.join("")), 4)}`,
    );
  }
  return place === "block"
    ? control(paragraph(content))
    : paragraph(`${run("L")}${control(content)}${run("R")}`);
};

const buildPackage = (generated: GeneratedPackage): Promise<ArrayBuffer> => {
  const controls = generated.controls.map((control, index) => ({
    place: control.place,
    xml: controlXml(
      control,
      index,
      generated.values[control.store]?.[control.node] ?? "",
    ),
  }));
  const inHeader = controls.filter(({ place }) => place === "header");
  const inBody = controls.filter(({ place }) => place !== "header");
  const xmlOf = (parts: typeof controls) =>
    parts.map(({ xml }) => xml).join("");
  return packageOf({
    values: sourceStores(generated),
    body: xmlOf(inBody),
    header: xmlOf(inHeader),
  });
};

type PackageParts = {
  /** The values of each store, as it spells them. */
  values: readonly RawValues[];
  body: string;
  header: string;
};

const packageOf = async ({ values, body, header }: PackageParts) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const namespaces = `xmlns:w="${WORD}" xmlns:w14="${W14}" xmlns:r="${OFFICE}/relationships"`;
  const relationship = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="${OFFICE}/relationships/${type}" Target="${target}"/>`;
  const relationships = (inner: string) =>
    `<Relationships xmlns="${RELS}">${inner}</Relationships>`;
  zip.set(
    "word/_rels/document.xml.rels",
    relationships(
      `${relationship("rId1", "customXml", "../customXml/item1.xml")}${relationship("rId2", "customXml", "../customXml/item2.xml")}${relationship("rId3", "header", "header1.xml")}`,
    ),
  );
  for (const [index, id] of STORE_IDS.entries()) {
    const number = String(index + 1);
    zip.set(`customXml/item${number}.xml`, storeXml(values[index] ?? []));
    zip.set(
      `customXml/_rels/item${number}.xml.rels`,
      relationships(
        relationship("rId1", "customXmlProps", `itemProps${number}.xml`),
      ),
    );
    zip.set(
      `customXml/itemProps${number}.xml`,
      `<d:datastoreItem xmlns:d="${OFFICE}/customXml" d:itemID="${id}"/>`,
    );
  }
  const types =
    (await zip.entry("[Content_Types].xml")?.text()) ??
    panic("Expected the content types.");
  zip.set(
    "[Content_Types].xml",
    types.replace(
      "</Types>",
      '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
    ),
  );
  zip.set(
    "word/header1.xml",
    `<w:hdr ${namespaces}>${header}<w:p w14:paraId="20000001"/></w:hdr>`,
  );
  zip.set(
    "word/document.xml",
    `<w:document ${namespaces}><w:body>${body}<w:p w14:paraId="20000002"/><w:sectPr><w:headerReference w:type="default" r:id="rId3"/></w:sectPr></w:body></w:document>`,
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

const paragraphsIn = (value: unknown): Paragraph[] =>
  Array.isArray(value)
    ? value.filter(
        (item): item is Paragraph =>
          typeof item === "object" &&
          item !== null &&
          "type" in item &&
          item.type === "paragraph",
      )
    : [];

/** The changes no one has judged of the breaks inside a control. */
const breakMarks = (content: unknown) =>
  paragraphsIn(content)
    .slice(0, -1)
    .map(({ pPrMark }) => pPrMark);

/**
 * Each control's text by tag, a prompt as no text: as `shown`, with tracked
 * changes made, or as `stated`, with every one rejected. A saved control is
 * marked as showing a prompt only beside one.
 */
const controlTexts = (
  document: ReadonlyDocument,
  {
    of = "session",
    view,
  }: { of?: "session" | "file"; view: "shown" | "stated" },
): Map<string, string> => {
  const left = view === "shown" ? "deletion" : "insertion";
  const texts = new Map<string, string>();
  const textOf = (value: unknown): string => {
    if (typeof value !== "object" || value === null) return "";
    if (Array.isArray(value)) {
      const breaks = breakMarks(value);
      const gone = view === "shown" ? ["del", "moveFrom"] : ["ins", "moveTo"];
      return value
        .map((item, index) => {
          if (index >= breaks.length) return textOf(item);
          const mark = breaks[index];
          const isGone =
            mark !== undefined &&
            (gone.includes(mark.kind) ||
              (view === "shown" && mark.deletion !== undefined));
          return `${textOf(item)}${isGone ? "" : "\n"}`;
        })
        .join("");
    }
    if ("type" in value && value.type === left) return "";
    if ("type" in value && value.type === "break") return "\n";
    if ("type" in value && value.type === "text" && "text" in value)
      return String(value.text);
    return Object.values(value).map(textOf).join("");
  };
  const visit = (value: unknown): void => {
    if (typeof value !== "object" || value === null) return;
    if (value instanceof Map || Array.isArray(value)) {
      for (const item of value.values()) visit(item);
      return;
    }
    // Shown as made, a deletion takes the controls in it away; rejected, an
    // insertion does.
    if ("type" in value && value.type === left) return;
    if (
      "type" in value &&
      (value.type === "inlineSdt" || value.type === "blockSdt") &&
      "properties" in value &&
      "content" in value
    ) {
      const { properties } = value;
      if (
        typeof properties === "object" &&
        properties !== null &&
        "tag" in properties
      ) {
        const text = textOf(value.content);
        const isPrompt =
          "showingPlaceholder" in properties &&
          properties.showingPlaceholder === true;
        if (isPrompt && of === "file") expect(text).toBe(PROMPT);
        texts.set(
          String(properties.tag),
          isPrompt && text === PROMPT ? "" : text,
        );
      }
    }
    for (const field of Object.values(value)) visit(field);
  };
  const { document: body, headers } = document.package;
  visit(body.content);
  visit(headers);
  return texts;
};

/** The controls that hold a tracked change or stand in one, by tag. */
const pendingControls = (document: ReadonlyDocument): Set<string> => {
  const pending = new Set<string>();
  const visit = (
    value: unknown,
    inside: readonly string[],
    isInserted = false,
  ): void => {
    if (typeof value !== "object" || value === null) return;
    if (value instanceof Map || Array.isArray(value)) {
      for (const item of value.values()) visit(item, inside, isInserted);
      return;
    }
    let within = inside;
    let isWithin = isInserted;
    if ("type" in value) {
      if (value.type === "insertion" || value.type === "deletion")
        for (const tag of inside) pending.add(tag);
      if (value.type === "deletion") return;
      if (value.type === "insertion") isWithin = true;
      if (
        (value.type === "inlineSdt" || value.type === "blockSdt") &&
        "properties" in value &&
        typeof value.properties === "object" &&
        value.properties !== null &&
        "tag" in value.properties
      ) {
        const tag = String(value.properties.tag);
        within = [...inside, tag];
        if (
          isInserted ||
          ("content" in value && breakMarks(value.content).some(Boolean))
        )
          pending.add(tag);
      }
    }
    for (const field of Object.values(value)) visit(field, within, isWithin);
  };
  const { document: body, headers } = document.package;
  visit(body.content, []);
  visit(headers, []);
  return pending;
};

/** The controls around several paragraphs, which take no value of another. */
const severalParagraphs = (document: ReadonlyDocument): Set<string> =>
  new Set(
    readModel(document).package.document.content.flatMap((block) =>
      block.type === "blockSdt" && breakMarks(block.content).length > 0
        ? (block.properties.tag ?? [])
        : [],
    ),
  );

const nodeKey = ({ store, node }: GeneratedControl) => `${store}:${node}`;

type ExpectedSaveOptions = {
  generated: GeneratedPackage;
  opened: ReadonlyMap<string, string>;
  /** The text each control states, one no longer there as it was last. */
  now: ReadonlyMap<string, string>;
  /** The text each control shows, suggestions included. */
  shown: ReadonlyMap<string, string>;
  /** The controls that are there. */
  present: ReadonlySet<string>;
  /** The controls holding a tracked change. */
  pending: ReadonlySet<string>;
  /** The controls around several paragraphs. */
  several: ReadonlySet<string>;
  order: readonly string[];
  /** The controls whose text accepting a suggestion last changed. */
  accepted?: ReadonlySet<string>;
  /**
   * The controls that came with a suggestion and held none once since, in
   * document order, one no longer there last.
   */
  judged?: ReadonlySet<string>;
};

/**
 * What a save must hold: `order` names the edited controls, latest last. A
 * control whose text is again the opened one is not edited: with A edited and
 * then its twin B set back to the opened text by hand, A's edit stands. An
 * edited control an edit then removed still has its say, and a control with a
 * pending change states what stands without it and keeps its own content. An
 * accepted suggestion says so when it replaces another's edit. The store can
 * already hold a rejected one, so what judging leaves counts as well, as an
 * edit made before every other one where it changed no text.
 */
const expectedSave = ({
  generated,
  opened,
  now,
  shown,
  present,
  pending,
  several,
  order,
  accepted = new Set(),
  judged = new Set(),
}: ExpectedSaveOptions) => {
  const winners = new Map<string, string>();
  let isReplaced = false;
  for (const tag of [
    ...[...judged].filter((each) => !order.includes(each)),
    ...order,
  ]) {
    const control = generated.controls[Number(tag)];
    const text = now.get(tag);
    if (control === undefined || text === undefined) continue;
    const isRestored =
      judged.has(tag) &&
      text !== generated.values[control.store]?.[control.node];
    if (text === opened.get(tag) && !isRestored) continue;
    const winner = winners.get(nodeKey(control));
    isReplaced ||= accepted.has(tag) && winner !== undefined && winner !== text;
    winners.set(nodeKey(control), text);
  }
  const raw = sourceStores(generated).map((store, storeIndex) =>
    store.map((spelled, node) => {
      const value = winners.get(`${storeIndex}:${node}`);
      return value === undefined ? spelled : (NODES[node]?.spell(value) ?? "");
    }),
  );
  let isUnmatched = false;
  const controls = generated.controls.flatMap((control, index) => {
    const tag = String(index);
    if (!present.has(tag)) return [];
    const winner = winners.get(nodeKey(control));
    if (pending.has(tag) || several.has(tag)) {
      isUnmatched ||= winner !== undefined && now.get(tag) !== winner;
      return [[tag, shown.get(tag)]];
    }
    return [[tag, winner ?? generated.values[control.store]?.[control.node]]];
  });
  return {
    stores: raw.map(storeXml),
    controls,
    diagnostics: [
      ...(isReplaced ? ["boundControlReplaced"] : []),
      ...(isUnmatched ? ["boundControlUnmatched"] : []),
    ],
  };
};

const savedState = async (buffer: ArrayBuffer) => {
  const zip = await ZipArchive.read(buffer);
  const reopened = controlTexts(
    await parseDocx(buffer, { preloadFonts: false }),
    { of: "file", view: "shown" },
  );
  return {
    stores: await Promise.all(
      STORE_IDS.map((_, index) =>
        zip.entry(`customXml/item${String(index + 1)}.xml`)?.text(),
      ),
    ),
    controls: [...reopened.keys()]
      .toSorted((left, right) => Number(left) - Number(right))
      .map((tag) => [tag, reopened.get(tag)]),
  };
};

const boundDiagnostics = ({
  diagnostics,
}: {
  diagnostics: readonly { type: string }[];
}): string[] =>
  diagnostics
    .map(({ type }) => type)
    .filter((type) => type.startsWith("boundControl"));

/** A place in a control, its two ends more often than any other. */
const fractionArb = fc.oneof(
  { weight: 1, arbitrary: fc.constant(0) },
  { weight: 1, arbitrary: fc.constant(1) },
  { weight: 3, arbitrary: fc.double({ min: 0, max: 1, noNaN: true }) },
);

const stepArb = fc.oneof(
  {
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constantFrom("type", "suggest", "delete"),
      control: fc.nat(),
      from: fractionArb,
      to: fractionArb,
      text: fc.constantFrom("n", "<&>'\"", " é ", "🙂"),
      /** Whether an edit at the control's edge belongs to the control. */
      edge: fc.constantFrom("inside", "outside"),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      kind: fc.constantFrom("move", "remove"),
      control: fc.nat(),
    }),
  },
  {
    // Judges every suggestion in a control.
    weight: 3,
    arbitrary: fc.record({
      kind: fc.constantFrom("accept", "reject"),
      control: fc.nat(),
    }),
  },
  {
    // The controls on its node are typed over, the last ones with what it
    // shows, and then its suggestions are judged or left. Before that, all of
    // it can be suggested over, as it came or once it was typed over.
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constant("contest"),
      over: fc.constantFrom("nothing", "opened", "typed"),
      end: fc.constantFrom("accept", "accept", "reject", "leave"),
      control: fc.nat(),
    }),
  },
  {
    // Judges the suggestions a control came with, then removes it or suggests
    // over all of it.
    weight: 8,
    arbitrary: fc.record({
      kind: fc.constant("retire"),
      after: fc.constantFrom("remove", "suggestOver"),
      resolution: fc.constantFrom("accept", "reject"),
      control: fc.nat(),
    }),
  },
  {
    // A break in a control around paragraphs, one opening filled where there
    // is any: before all of its text, that paragraph is as it was opened.
    weight: 6,
    arbitrary: fc.record({
      kind: fc.constantFrom("split", "suggestSplit"),
      control: fc.nat(),
      from: fc.oneof(fc.constant(0), fractionArb),
    }),
  },
  { weight: 1, arbitrary: fc.record({ kind: fc.constant("undo") }) },
  {
    weight: 1,
    arbitrary: fc.record({
      kind: fc.constant("save"),
      mode: fc.constantFrom("selective", "full"),
    }),
  },
);

type Step = ReturnType<typeof stepArb.generate>["value"];
/** A step as it is taken: a "retire" is two. */
type TakenStep =
  | Exclude<Step, { kind: "retire" }>
  | {
      kind: "accept" | "reject" | "remove" | "suggestOver";
      control: number;
    };

const HEADER = { kind: "header", rId: "rId3" } as const;
type Story = "main" | typeof HEADER;

/** Where moved controls land, one before the other. */
const landingOf = (story: Story) =>
  story === "main" ? "20000002" : "20000001";

/** The text of inline content, tracked deletions included, as offsets count it. */
const lengthOf = (content: readonly ParagraphContent[]): number => {
  let length = 0;
  for (const item of content)
    if (item.type === "run") {
      for (const child of item.content)
        if (child.type === "text") length += child.text.length;
        else if (child.type === "break") length += 1;
    } else if (
      item.type === "insertion" ||
      item.type === "deletion" ||
      item.type === "inlineSdt"
    )
      length += lengthOf(item.content);
  return length;
};

type ControlPlace = {
  blockId: string;
  start: number;
  length: number;
  inline?: InlineSdt;
};

/** Where the control with `tag` stands among a story's top-level blocks. */
const placeOf = (
  blocks: readonly BlockContent[],
  tag: string,
): ControlPlace | undefined => {
  const inParagraph = (
    { paraId, content }: Paragraph,
    whole: boolean,
  ): ControlPlace | undefined => {
    const blockId = paraId ?? panic("Expected a paragraph id.");
    if (whole) return { blockId, start: 0, length: lengthOf(content) };
    const at = content.findIndex(
      (item) => item.type === "inlineSdt" && item.properties.tag === tag,
    );
    const inline = content[at];
    return inline?.type === "inlineSdt"
      ? {
          blockId,
          start: lengthOf(content.slice(0, at)),
          length: lengthOf(inline.content),
          inline,
        }
      : undefined;
  };
  for (const block of blocks) {
    const [first] = block.type === "blockSdt" ? block.content : [];
    const place =
      block.type === "paragraph"
        ? inParagraph(block, false)
        : block.type === "blockSdt" &&
          block.properties.tag === tag &&
          first?.type === "paragraph" &&
          inParagraph(first, true);
    if (place) return place;
  }
  return undefined;
};

/** The tracked changes in the control with `tag`, its breaks' included. */
const revisionsIn = (blocks: readonly BlockContent[], tag: string) => {
  const found: number[] = [];
  const visit = (content: readonly ParagraphContent[], isInside: boolean) => {
    for (const item of content) {
      if (item.type === "inlineSdt")
        visit(item.content, isInside || item.properties.tag === tag);
      if (item.type !== "insertion" && item.type !== "deletion") continue;
      const isAround = item.content.some(
        (held) => held.type === "inlineSdt" && held.properties.tag === tag,
      );
      if (isInside || isAround) found.push(item.info.id);
      visit(item.content, isInside);
    }
  };
  for (const block of blocks) {
    const isWhole = block.type === "blockSdt" && block.properties.tag === tag;
    if (isWhole)
      for (const mark of breakMarks(block.content))
        if (mark !== undefined)
          found.push(
            mark.info.id,
            ...(mark.deletion === undefined ? [] : [mark.deletion.info.id]),
          );
    for (const { content } of paragraphsIn(
      block.type === "blockSdt" ? block.content : [block],
    ))
      visit(content, isWhole);
  }
  return [...new Set(found)];
};

const blocksOf = (session: CanonicalSession, story: Story) => {
  const { document, headers } = readModel(session.document).package;
  return story === "main"
    ? document.content
    : (headers?.get(story.rId)?.content ?? []);
};

test("an edit of a bound control in the editor is saved to its store and every control on the node", async () => {
  await assertProperty(
    fc.property(
      packageArb,
      fc.array(stepArb, { minLength: 1, maxLength: 8 }),
      async (generated, steps) => {
        const source = await buildPackage(generated);
        const session = createCanonicalSession(
          await parseDocx(source, { preloadFonts: false }),
        ).unwrap();
        const opened = controlTexts(session.document, { view: "stated" });
        /** The text of every control, one no longer there as it was last. */
        const now = new Map(opened);
        let order: string[] = [];
        let accepted = new Set<string>();
        const arrived = pendingControls(session.document);
        /** Those that arrived pending and held nothing pending once since. */
        let judged = new Set<string>();
        type Past = {
          order: string[];
          accepted: Set<string>;
          judged: Set<string>;
          story: Story;
        };
        const undo: Past[] = [];
        let splits = 0;
        const judge = () => {
          const pending = pendingControls(session.document);
          const present = [
            ...controlTexts(session.document, { view: "shown" }).keys(),
          ];
          judged = new Set([
            ...present.filter(
              (tag) =>
                arrived.has(tag) && (!pending.has(tag) || judged.has(tag)),
            ),
            ...[...judged].filter((tag) => !present.includes(tag)),
          ]);
        };
        const stateOf = (story: Story) =>
          EditorState.create({
            schema,
            doc: session.projectStory(story).unwrap().doc,
          });
        const publish = (
          story: Story,
          prepare: (
            state: EditorState,
          ) => ReturnType<CanonicalSession["prepareIntent"]>,
        ): boolean => {
          const state = stateOf(story);
          const prepared = prepare(state);
          if (prepared.isErr()) return false;
          return publishCanonicalProjection({
            session,
            state,
            commit: prepared.value,
          }).isOk();
        };
        const change = (
          story: Story,
          prepare: Parameters<typeof publish>[1],
          isAccepting = false,
        ): boolean => {
          const previous = { order, accepted, judged, story };
          const shownBefore = controlTexts(session.document, { view: "shown" });
          if (!publish(story, prepare)) return false;
          session.breakUndoGroup();
          undo.push(previous);
          accepted = new Set(accepted);
          const shown = controlTexts(session.document, { view: "shown" });
          for (const [tag, text] of controlTexts(session.document, {
            view: "stated",
          })) {
            if (text !== now.get(tag)) {
              order = [...order.filter((other) => other !== tag), tag];
              // Typing what a suggestion shows takes it as accepting it does.
              if (isAccepting || shown.get(tag) === shownBefore.get(tag))
                accepted.add(tag);
              else accepted.delete(tag);
            }
            now.set(tag, text);
          }
          judge();
          return true;
        };
        const edit = (story: Story, intent: EditorIntent): boolean =>
          change(story, (state) => session.prepareIntent(state, intent));
        /**
         * One of the controls that arrived pending, where there is any. Only
         * one in a line can be removed.
         */
        const arrivedAt = (choice: number, after: "remove" | "suggestOver") => {
          const inLine = [...arrived].filter(
            (tag) => generated.controls[Number(tag)]?.place !== "block",
          );
          const tags =
            after === "remove" && inLine.length > 0 ? inLine : [...arrived];
          return Number(tags[choice % Math.max(1, tags.length)] ?? choice);
        };
        /** One of the controls on the node that has the most. */
        const contestedAt = (choice: number) => {
          const onNode = Map.groupBy(generated.controls.keys(), (index) =>
            nodeKey(generated.controls[index] ?? panic("Expected a control.")),
          );
          const [most = []] = [...onNode.values()].toSorted(
            (left, right) => right.length - left.length,
          );
          return most[choice % Math.max(1, most.length)] ?? choice;
        };
        const storyOf = (index: number): Story =>
          generated.controls[index]?.place === "header" ? HEADER : "main";
        const typeOver = (tag: string, text: string) => {
          const story = storyOf(Number(tag));
          const place = placeOf(blocksOf(session, story), tag);
          if (place === undefined) return;
          const { blockId, start, length } = place;
          edit(story, {
            type: "replaceText",
            from: { story, blockId, offset: start },
            to: { story, blockId, offset: start + length },
            text,
            inside: { start: true, end: true },
          });
        };
        const resolveIn = (index: number, resolution: "accept" | "reject") => {
          const story = storyOf(index);
          const revisionIds = revisionsIn(
            blocksOf(session, story),
            String(index),
          );
          session.setMode({ type: "editing" });
          if (revisionIds.length === 0) return;
          const isResolved = change(
            "main",
            (state) =>
              story === "main"
                ? session.prepareResolve(state, { revisionIds, resolution })
                : session.prepareOperations(state, [
                    {
                      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
                      story,
                      revisionIds,
                      decision: resolution,
                    },
                  ]),
            resolution === "accept",
          );
          expect(isResolved).toBe(true);
        };
        /** One of the controls around paragraphs, one opening filled first. */
        const splittableAt = (choice: number) => {
          const blocks = [...generated.controls.entries()].filter(
            ([, { place }]) => place === "block",
          );
          const filled = blocks.filter(
            ([, { shown }]) => shown === "stale" || shown === "prompt",
          );
          const from = filled.length > 0 ? filled : blocks;
          return from[choice % Math.max(1, from.length)]?.[0] ?? choice;
        };
        const taken = (step: Step): TakenStep[] => {
          if (step.kind === "split" || step.kind === "suggestSplit")
            return [{ ...step, control: splittableAt(step.control) }];
          if (step.kind === "contest")
            return [{ ...step, control: contestedAt(step.control) }];
          if (step.kind !== "retire") return [step];
          const control = arrivedAt(step.control, step.after);
          return [
            { kind: step.resolution, control },
            { kind: step.after, control },
          ];
        };
        for (const step of [
          ...steps.flatMap(taken),
          { kind: "save", mode: "selective" } as const,
        ]) {
          if (step.kind === "undo") {
            const last = undo.at(-1);
            if (
              last === undefined ||
              !publish(last.story, (state) =>
                session.prepareUndo(state, last.story),
              )
            )
              continue;
            undo.pop();
            ({ order, accepted, judged } = last);
            for (const [tag, text] of controlTexts(session.document, {
              view: "stated",
            }))
              now.set(tag, text);
            judge();
            continue;
          }
          if (step.kind !== "save") {
            if (!("control" in step)) continue;
            const index = step.control % generated.controls.length;
            const control =
              generated.controls[index] ?? panic("Expected a control.");
            const story = storyOf(index);
            const place = placeOf(blocksOf(session, story), String(index));
            if (place === undefined) continue;
            const at = (offset: number, blockId = place.blockId) => ({
              story,
              blockId,
              offset,
            });
            if (step.kind === "suggestOver") {
              session.setMode({ type: "suggesting", author: "Reviewer" });
              typeOver(String(index), "🙂");
              continue;
            }
            if (step.kind === "contest") {
              session.setMode({ type: "editing" });
              if (step.over === "typed") typeOver(String(index), "é");
              session.setMode({ type: "suggesting", author: "Reviewer" });
              if (step.over !== "nothing") typeOver(String(index), "🙂");
              const text =
                controlTexts(session.document, { view: "shown" }).get(
                  String(index),
                ) ?? "";
              session.setMode({ type: "editing" });
              for (const [turn, tag] of generated.controls
                .flatMap((other, otherIndex) =>
                  otherIndex !== index && nodeKey(other) === nodeKey(control)
                    ? String(otherIndex)
                    : [],
                )
                .entries())
                typeOver(tag, turn === 0 ? "n" : text);
              if (step.end !== "leave") resolveIn(index, step.end);
              continue;
            }
            if (step.kind === "accept" || step.kind === "reject") {
              resolveIn(index, step.kind);
              continue;
            }
            if (step.kind === "split" || step.kind === "suggestSplit") {
              if (control.place !== "block") continue;
              session.setMode(
                step.kind === "split"
                  ? { type: "editing" }
                  : { type: "suggesting", author: "Reviewer" },
              );
              splits += 1;
              edit(story, {
                type: "splitParagraph",
                at: at(Math.floor(step.from * place.length)),
                newBlockId: `5000${String(splits).padStart(4, "0")}`,
              });
              continue;
            }
            if (step.kind === "move" || step.kind === "remove") {
              const { inline, start, length } = place;
              if (inline === undefined || length === 0) continue;
              session.setMode({ type: "editing" });
              const isCut = edit(story, {
                type: "replaceText",
                from: at(start),
                to: at(start + length),
                text: "",
              });
              if (
                !isCut ||
                step.kind === "remove" ||
                placeOf(blocksOf(session, story), String(index)) !== undefined
              )
                continue;
              const landing = at(0, landingOf(story));
              expect(
                edit(story, {
                  type: "replaceFragment",
                  from: landing,
                  to: landing,
                  paragraphs: [
                    {
                      type: "paragraph",
                      paraId: "30000001",
                      content: [inline],
                    },
                  ],
                  openStart: 1,
                  openEnd: 1,
                }),
              ).toBe(true);
              continue;
            }
            if (!("edge" in step)) continue;
            const ends = [step.from, step.to]
              .map(
                (fraction) => place.start + Math.floor(fraction * place.length),
              )
              .toSorted((left, right) => left - right);
            const [from = 0, to = 0] = ends;
            session.setMode(
              step.kind === "suggest"
                ? { type: "suggesting", author: "Reviewer" }
                : { type: "editing" },
            );
            edit(story, {
              type: "replaceText",
              from: at(from),
              to: at(to),
              text: step.kind === "delete" ? "" : step.text,
              ...(step.edge === "inside"
                ? {
                    inside: {
                      ...(from === place.start ? { start: true } : {}),
                      ...(to === place.start + place.length
                        ? { end: true }
                        : {}),
                    },
                  }
                : {}),
            });
            continue;
          }
          const snapshot = session.captureSaveSnapshot();
          const saved = await canonicalSave.serializeCanonicalSave({
            snapshot,
            ...("mode" in step && step.mode === "full"
              ? { options: { mode: FOLIO_DOCX_SERIALIZATION_MODE.full } }
              : {}),
            featureFlags: { selectiveSave: true },
          });
          expect({
            ...(await savedState(saved.buffer)),
            diagnostics: boundDiagnostics(saved).toSorted(),
          }).toEqual(
            expectedSave({
              generated,
              opened,
              now,
              shown: controlTexts(session.document, { view: "shown" }),
              present: new Set(
                controlTexts(session.document, { view: "shown" }).keys(),
              ),
              pending: pendingControls(session.document),
              several: severalParagraphs(session.document),
              order,
              accepted,
              judged,
            }),
          );
          if (session.beginSaveBaseline(snapshot.version))
            session.completeSaveBaseline(
              snapshot.version,
              await parseDocx(saved.buffer.slice(0), { preloadFonts: false }),
            );
        }
      },
    ),
    {
      id: "an edit of a bound control in the editor is saved to its store and every control on the node",
      numRuns: 150,
      examples: [
        // One suggested over another and accepted is not the one struck.
        [
          {
            values: [
              ["First & Co", "First & Co", "First & Co", "First & Co"],
              ["First & Co", "First & Co", "First & Co", "First & Co"],
            ],
            controls: [
              {
                store: 0,
                node: 0,
                place: "inline",
                shown: "store",
                id: "missing",
                runs: "one",
              },
            ],
          },
          [
            { kind: "contest", over: "typed", end: "reject", control: 0 },
            {
              kind: "retire",
              after: "suggestOver",
              resolution: "accept",
              control: 0,
            },
          ],
        ],
      ],
    },
  );
});

const FOREIGN_VALUE = "other";

/** Paragraphs of twins alike in tag and binding, by the node each is bound to. */
const twinsArb = fc.array(
  fc.array(placeArb(2), { minLength: 1, maxLength: 2 }),
  { minLength: 2, maxLength: 3 },
);
const twinStepArb = fc.oneof(
  {
    weight: 5,
    arbitrary: fc.record({
      kind: fc.constantFrom("type", "suggest"),
      control: fc.nat({ max: 9 }),
      text: fc.constantFrom("N", "M", "Q"),
    }),
  },
  {
    weight: 5,
    arbitrary: fc.record({
      // "foreign" pastes, beside it, one showing a text no control here had.
      // "drop" deletes one control and leaves the others of its paragraph.
      kind: fc.constantFrom("half", "bold", "foreign", "drop", "drop"),
      control: fc.nat({ max: 9 }),
    }),
  },
  {
    // Characters typed one by one, which one undo takes back.
    weight: 5,
    arbitrary: fc.record({
      kind: fc.constant("keys"),
      control: fc.nat({ max: 9 }),
      text: fc.constantFrom("NM", "QQQ"),
    }),
  },
  {
    // Another's edit: in a control, in the text before it, or a new control
    // there. One that replaces the document drops the session's history.
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constantFrom("remote", "remote", "remote", "replace"),
      control: fc.nat({ max: 9 }),
      where: fc.constantFrom("control", "text", "beside", "remove", "move"),
    }),
  },
  {
    // Two edits a fork made in turn, taken over as one step.
    weight: 2,
    arbitrary: fc.record({
      kind: fc.constant("batches"),
      control: fc.nat({ max: 9 }),
      last: fc.nat({ max: 9 }),
    }),
  },
  {
    // A copy a fork pasted, typed in and deleted again, taken over as one step.
    weight: 1,
    arbitrary: fc.record({
      kind: fc.constant("visit"),
      control: fc.nat({ max: 9 }),
    }),
  },
  {
    weight: 8,
    arbitrary: fc.record({
      kind: fc.constantFrom(
        "drag",
        "cut",
        "copy",
        "duplicate",
        "duplicate",
        "paste",
        "paste",
        "delete",
      ),
      from: fc.nat({ max: 9 }),
      to: fc.nat({ max: 9 }),
    }),
  },
  {
    weight: 5,
    arbitrary: fc.record({
      kind: fc.constantFrom("undo", "undo", "redo", "accept", "reject", "save"),
    }),
  },
  {
    // Everything undone, then redone; "crossed" after another's edit.
    weight: 3,
    arbitrary: fc.record({ kind: fc.constant("replay") }),
  },
  {
    // The same, once the control after this one was typed in and this one was
    // deleted, and another's edit then reached the first.
    weight: 6,
    arbitrary: fc.record({
      kind: fc.constant("swept"),
      control: fc.nat({ max: 5 }),
      where: fc.constantFrom("beside", "beside", "remove", "move"),
    }),
  },
  {
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constant("crossed"),
      control: fc.nat({ max: 9 }),
      where: fc.constantFrom("control", "text", "beside", "remove", "move"),
    }),
  },
);
type TwinStep = ReturnType<typeof twinStepArb.generate>["value"];

const make = {
  type: (
    control: number,
    text: "N" | "M" | "Q",
    kind: "type" | "suggest" = "type",
  ) =>
    ({
      kind,
      control,
      text,
    }) as const,
  keys: (control: number) =>
    ({
      kind: "keys",
      control,
      text: "QQQ",
    }) as const,
  remote: (
    control: number,
    where: "control" | "text" | "beside" | "remove" | "move" = "control",
  ) =>
    ({
      kind: "remote",
      control,
      where,
    }) as const,
  drop: (control: number) =>
    ({
      kind: "drop",
      control,
    }) as const,
  half: (control: number) =>
    ({
      kind: "half",
      control,
    }) as const,
  foreign: (control: number) =>
    ({
      kind: "foreign",
      control,
    }) as const,
  bold: (control: number) =>
    ({
      kind: "bold",
      control,
    }) as const,
  visit: (control: number) =>
    ({
      kind: "visit",
      control,
    }) as const,
  at: (kind: "drag" | "cut" | "copy" | "paste" | "delete", from = 0, to = 0) =>
    ({
      kind,
      from,
      to,
    }) as const,
  undo: { kind: "undo" },
  redo: { kind: "redo" },
} as const;

/** The text of inline content with tracked changes made, or rejected. */
const textIn = (
  content: readonly ParagraphContent[],
  view: "shown" | "stated",
): string =>
  content
    .map((item) => {
      if (item.type === "run")
        return item.content
          .map((child) => (child.type === "text" ? child.text : ""))
          .join("");
      return item.type === (view === "shown" ? "insertion" : "deletion")
        ? textIn(item.content, view)
        : "";
    })
    .join("");

/** What the steps did to one control, going by the steps alone. */
type Twin = {
  name: number;
  node: number;
  /** The text it states: a suggestion adds nothing until it is accepted. */
  text: string;
  /** The text it shows, suggestions included. */
  shown: string;
  /** The text it came with. */
  base: string;
  /** When its text last changed. */
  at: number;
  isPending: boolean;
  /** Whether accepting a suggestion last changed its text. */
  isAccepted: boolean;
  /** How a paste put it there, unless it moved. */
  pasted?: "copy" | "piece";
  /** Whether another changed its text since the session left this state. */
  isBehind?: boolean;
};
type TwinModel = {
  /** The controls of each paragraph. */
  places: Map<string, Twin[]>;
  deleted: Twin[];
  /** Each text a piece holds or held since it was cut, by {@link pieceKey}. */
  pieces: Set<string>;
};
const pieceKey = ({ node, shown }: Pick<Twin, "node" | "shown">) =>
  `${String(node)} ${shown}`;

const isBoundTwin = (item: ParagraphContent): item is InlineSdt =>
  item.type === "inlineSdt";

/** What a save must write for the model, and what the file must show. */
const expectedTwins = (twins: readonly Twin[], deleted: readonly Twin[]) => {
  const saved = new Map<number, string>();
  const diagnostics = new Set<string>();
  const save = ({ node, text, isAccepted }: Twin) => {
    if (isAccepted && (saved.get(node) ?? text) !== text)
      diagnostics.add("boundControlReplaced");
    saved.set(node, text);
  };
  const isLastOne = (twin: Twin) =>
    twin.pasted !== undefined &&
    twins.includes(twin) &&
    twins.every((other) => other === twin || other.node !== twin.node);
  for (const twin of [...twins, ...deleted].toSorted(
    (left, right) => left.at - right.at,
  ))
    if (twin.pasted !== "piece" && twin.text !== twin.base && !isLastOne(twin))
      save(twin);
  for (const twin of twins) if (isLastOne(twin)) save(twin);
  const controls = twins.map(({ node, text, shown, pasted, isPending }) => {
    const value = saved.get(node) ?? (pasted === undefined ? text : TWIN_VALUE);
    if (text === value) return { text: shown, isBound: true };
    if (pasted === "piece") {
      diagnostics.add("boundControlUnbound");
      return { text: shown, isBound: false };
    }
    if (isPending) diagnostics.add("boundControlUnmatched");
    return { text: isPending ? shown : value, isBound: true };
  });
  return {
    store: storeXml(NODES.map((_, node) => saved.get(node) ?? TWIN_VALUE)),
    controls,
    diagnostics: [...diagnostics].toSorted(),
  };
};

/**
 * Runs the steps on a document of twins, holding every save, and one at the
 * end, against a model that follows each control through the steps by itself.
 */
const checkTwins = async (
  twins: readonly (readonly number[])[],
  steps: readonly TwinStep[],
  id: "stated" | "missing",
) => {
  let count = 0;
  const body = twins
    .map((nodes, index) => {
      const controls = nodes.map((node) => {
        count += 1;
        return twinXml(node, id === "stated" ? count : undefined);
      });
      return `<w:p w14:paraId="1000000${String(index + 1)}">${controls.join("<w:r><w:t>-</w:t></w:r>")}</w:p>`;
    })
    .join("");
  const values = STORE_IDS.map(() => NODES.map(() => TWIN_VALUE));
  const session = createCanonicalSession(
    await parseDocx(await packageOf({ values, body, header: "" }), {
      preloadFonts: false,
    }),
  ).unwrap();
  let drops = 0;
  type Prepare = (
    state: EditorState,
  ) => ReturnType<CanonicalSession["prepareIntent"]>;
  const publish = (prepare: Prepare, isLast = true): boolean => {
    const state = EditorState.create({
      schema,
      doc: session.projectStory("main").unwrap().doc,
    });
    const known = drops;
    const prepared = prepare(state);
    // Text already bold can be made bold again, which is no edit.
    // Nor is a step that no longer applies after another's edit: it is dropped.
    if (
      prepared.isErr() &&
      (prepared.error.reason === "noChange" || drops > known)
    )
      return false;
    publishCanonicalProjection({
      session,
      state,
      commit: prepared.unwrap(),
    }).unwrap();
    if (isLast) session.breakUndoGroup();
    return true;
  };
  const paragraphs = () =>
    blocksOf(session, "main").flatMap((block) =>
      block.type === "paragraph"
        ? {
            type: block.type,
            paraId: block.paraId ?? panic("Expected an id."),
            content: block.content,
          }
        : [],
    );
  const at = (blockId: string, offset: number) =>
    ({
      story: "main",
      blockId,
      offset,
    }) as const;
  let names = 0;
  const newTwin = (node: number, text = TWIN_VALUE): Twin => {
    names += 1;
    return {
      name: names,
      node,
      text,
      shown: text,
      base: text,
      at: 0,
      isPending: false,
      isAccepted: false,
    };
  };

  let model: TwinModel = {
    places: new Map([
      ...twins.map(
        (nodes, index) =>
          [
            `1000000${String(index + 1)}`,
            nodes.map((node) => newTwin(node)),
          ] as const,
      ),
      [landingOf("main"), []] as const,
    ]),
    deleted: [],
    pieces: new Set(),
  };
  const past: TwinModel[] = [];
  const undone: TwinModel[] = [];
  session.onHistoryDrop(({ undo, redo }) => {
    drops += 1;
    past.splice(0, undo);
    undone.splice(0, redo);
  });
  let edits = 0;
  /** Makes an edit, and `move` its move of the model's controls. */
  const edit = (
    prepare: Prepare | readonly Prepare[],
    move: (next: TwinModel) => unknown = () => undefined,
  ) => {
    const all = [prepare].flat();
    if (
      !all
        .map((each, index) => publish(each, index === all.length - 1))
        .some(Boolean)
    )
      return;
    past.push(model);
    undone.length = 0;
    edits += 1;
    model = structuredClone(model);
    move(model);
    for (const { paraId, content } of paragraphs()) {
      const known = model.places.get(paraId) ?? [];
      const shown = content.filter(isBoundTwin);
      expect(shown).toHaveLength(known.length);
      for (const [index, twin] of known.entries()) {
        const held = shown[index]?.content ?? [];
        const text = textIn(held, "stated");
        const shownText = textIn(held, "shown");
        if (text !== twin.text) {
          twin.at = edits;
          twin.isAccepted = shownText === twin.shown;
        }
        twin.text = text;
        twin.shown = shownText;
        if (twin.pasted === "piece") model.pieces.add(pieceKey(twin));
        twin.isPending = held.some(
          ({ type }) => type === "insertion" || type === "deletion",
        );
      }
    }
  };
  const intend = (intent: EditorIntent, move?: (next: TwinModel) => unknown) =>
    edit((state) => session.prepareIntent(state, intent), move);
  const remove = (blockId: string) => (next: TwinModel) => {
    next.deleted.push(...(next.places.get(blockId) ?? []));
    next.places.set(blockId, []);
  };
  let pastes = 0;
  const fragment = (content: readonly ParagraphContent[]) => {
    pastes += 1;
    return {
      paragraphs: [
        {
          type: "paragraph",
          paraId: `3000${String(pastes).padStart(4, "0")}`,
          content: structuredClone([...content]),
        },
      ],
      openStart: 1,
      openEnd: 1,
    } as const;
  };
  let clipboard:
    { content: readonly ParagraphContent[]; twins: Twin[] } | undefined;
  /** The twin that a copy of `twin` becomes. */
  const landingTwin = (next: TwinModel, twin: Twin): Twin => {
    // One that shows what a deleted one showed is that one, moved.
    const index = next.deleted.findLastIndex(
      ({ node, shown }) => node === twin.node && shown === twin.shown,
    );
    const [moved] = index === -1 ? [] : next.deleted.splice(index, 1);
    return (
      moved ??
      Object.assign(newTwin(twin.node, twin.text), {
        shown: twin.shown,
        isPending: twin.isPending,
        pasted: next.pieces.has(pieceKey(twin)) ? "piece" : "copy",
      } as const)
    );
  };
  const paste = (blockId: string) => {
    if (clipboard === undefined) return;
    const { content, twins: pasted } = clipboard;
    intend(
      {
        type: "replaceFragment",
        from: at(blockId, 0),
        to: at(blockId, 0),
        ...fragment(content),
      },
      (next) => {
        const landed = pasted.map((twin) => landingTwin(next, twin));
        next.places.get(blockId)?.unshift(...landed);
      },
    );
  };
  /** Every batch the intents make on a fork, in turn. */
  const forkedBatches = (intents: readonly EditorIntent[]) => {
    const other = session.fork().unwrap();
    const batches: (readonly DocumentOp[])[] = [];
    other.onCommitted((committed) => {
      for (const { ops } of committed.batches) batches.push(ops);
    });
    for (const intent of intents) {
      const state = EditorState.create({ schema, doc: other.projection.doc });
      publishCanonicalProjection({
        session: other,
        state,
        commit: other.prepareIntent(state, intent).unwrap(),
      }).unwrap();
    }
    return batches;
  };
  /** Takes over a fork that pasted a copy of `twin`, typed in it and deleted it. */
  const visit = (item: InlineSdt, twin: Twin) => {
    const length = lengthOf(item.content);
    const landing = landingOf("main");
    const batches = forkedBatches([
      {
        type: "replaceFragment",
        from: at(landing, 0),
        to: at(landing, 0),
        ...fragment([item]),
      },
      {
        type: "replaceText",
        from: at(landing, 1),
        to: at(landing, 1),
        text: "V",
      },
      {
        type: "replaceText",
        from: at(landing, 0),
        to: at(landing, length + 1),
        text: "",
      },
    ]);
    edit(
      (state) => session.prepareBatches(state, batches),
      (next) => {
        const visitor = landingTwin(next, twin);
        visitor.text = `${twin.text.slice(0, 1)}V${twin.text.slice(1)}`;
        visitor.shown = `${twin.shown.slice(0, 1)}V${twin.shown.slice(1)}`;
        visitor.at = edits;
        if (visitor.pasted === "piece") next.pieces.add(pieceKey(visitor));
        next.deleted.push(visitor);
      },
    );
  };
  /** Makes another's edit, which every step the session keeps stands on. */
  const remotely = (
    { kind, where }: Extract<TwinStep, { where: unknown }>,
    {
      paraId,
      item,
      start,
      twin,
    }: { paraId: string; item: InlineSdt; start: number; twin: Twin },
  ) => {
    const other = session.fork().unwrap();
    const batches: ClientChangeBatch[] = [];
    other.onCommitted((committed) => {
      for (const batch of committed.batches)
        batches.push({
          ...batch,
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          actor: "another",
          baseRev: edits,
          revision: edits + 1,
        });
    });
    const state = EditorState.create({ schema, doc: other.projection.doc });
    const added = newTwin(twin.node, `else${String(names)}`);
    const whole = {
      from: at(paraId, start),
      to: at(paraId, start + lengthOf(item.content)),
    };
    const landing =
      paragraphs().findLast((paragraph) => paragraph.paraId !== paraId) ??
      panic("Expected another paragraph.");
    const typed = at(paraId, where === "control" ? start + 1 : 0);
    const typing = {
      type: "replaceText",
      from: typed,
      to: typed,
      text: "R",
    } as const;
    const intents = {
      control: typing,
      text: typing,
      beside: {
        type: "replaceFragment",
        from: at(paraId, 0),
        to: at(paraId, 0),
        ...fragment([
          {
            ...item,
            content: [
              { type: "run", content: [{ type: "text", text: added.text }] },
            ],
          },
        ]),
      },
      remove: { type: "replaceText", ...whole, text: "" },
      move: {
        type: "moveFragment",
        ...whole,
        target: at(landing.paraId, 0),
        ...fragment([item]),
      },
    } as const satisfies Record<typeof where, EditorIntent>;
    publishCanonicalProjection({
      session: other,
      state,
      commit: other.prepareIntent(state, intents[where]).unwrap(),
    }).unwrap();
    publish((shown) =>
      session.prepareRemote(shown, {
        type: kind === "remote" ? "rebased" : "replaced",
        batches,
      }),
    );
    edits += 1;
    if (where === "remove" || where === "move") {
      const shown = structuredClone(twin);
      for (const held of [model, ...past, ...undone])
        for (const place of held.places.values()) {
          const [taken] = place.splice(
            place.findIndex(({ name }) => name === shown.name) >>> 0,
            1,
          );
          if (taken === undefined) continue;
          if (where === "remove") held.deleted.push(structuredClone(shown));
          else held.places.get(landing.paraId)?.unshift(taken);
          break;
        }
      return;
    }
    const [now] = paragraphs().flatMap(({ paraId: host, content }) => {
      const index = model.places.get(host)?.indexOf(twin) ?? -1;
      const held = content.filter(isBoundTwin)[index];
      return held === undefined
        ? []
        : {
            text: textIn(held.content, "stated"),
            shown: textIn(held.content, "shown"),
          };
    });
    for (const held of [model, ...past, ...undone]) {
      if (where === "beside")
        held.places.get(paraId)?.unshift({ ...added, pasted: "copy" });
      if (where !== "control" || now === undefined) continue;
      for (const each of [...held.places.values(), held.deleted].flat()) {
        if (each.name !== twin.name) continue;
        Object.assign(each, { at: edits, isAccepted: false });
        // Another state can hold other suggestions: the document tells its
        // text once an undo or a redo is back at it.
        if (held !== model && !held.deleted.includes(each)) {
          each.isBehind = true;
          continue;
        }
        Object.assign(each, now);
        if (each.pasted === "piece") held.pieces.add(pieceKey(each));
      }
    }
  };
  const twinsInOrder = () =>
    paragraphs().flatMap(({ paraId }) => model.places.get(paraId) ?? []);
  const check = async (isBaseline = false) => {
    const snapshot = session.captureSaveSnapshot();
    const saved = await canonicalSave.serializeCanonicalSave({
      snapshot,
      featureFlags: { selectiveSave: true },
    });
    const zip = await ZipArchive.read(saved.buffer);
    const reopened = await parseDocx(saved.buffer.slice(0), {
      preloadFonts: false,
    });
    expect({
      store: await zip.entry("customXml/item1.xml")?.text(),
      controls: reopened.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content
              .filter(isBoundTwin)
              .map(({ content, properties }) => ({
                text: textIn(content, "shown"),
                isBound: JSON.stringify(properties).includes("dataBinding"),
              }))
          : [],
      ),
      diagnostics: boundDiagnostics(saved).toSorted(),
    }).toEqual(expectedTwins(twinsInOrder(), model.deleted));
    if (isBaseline && session.beginSaveBaseline(snapshot.version))
      session.completeSaveBaseline(snapshot.version, reopened);
  };
  for (const step of steps.flatMap((each) =>
    each.kind === "replay" || each.kind === "crossed" || each.kind === "swept"
      ? [
          ...(each.kind === "swept"
            ? [make.type(each.control + 1, "N"), make.drop(each.control)]
            : []),
          ...(each.kind === "replay"
            ? []
            : [make.remote(each.control, each.where)]),
          ...[make.undo, make.redo].flatMap((again) =>
            Array.from({ length: steps.length }, () => again),
          ),
        ]
      : each,
  )) {
    session.setMode(
      step.kind === "suggest"
        ? { type: "suggesting", author: "Reviewer" }
        : { type: "editing" },
    );
    if (step.kind === "save") {
      await check(true);
      continue;
    }
    if (step.kind === "undo" || step.kind === "redo") {
      const isUndo = step.kind === "undo";
      const [from, to] = isUndo ? [past, undone] : [undone, past];
      expect(isUndo ? session.canUndo : session.canRedo).toBe(from.length > 0);
      if (from.length === 0) continue;
      const isTaken = publish((state) =>
        isUndo
          ? session.prepareUndo(state, "main")
          : session.prepareRedo(state, "main"),
      );
      const restored = from.pop();
      if (!isTaken || restored === undefined) continue;
      to.push(model);
      model = restored;
      for (const { paraId, content } of paragraphs())
        for (const [index, { content: held }] of content
          .filter(isBoundTwin)
          .entries()) {
          const twin = model.places.get(paraId)?.at(index);
          if (twin?.isBehind !== true) continue;
          delete twin.isBehind;
          twin.text = textIn(held, "stated");
          twin.shown = textIn(held, "shown");
          if (twin.pasted === "piece") model.pieces.add(pieceKey(twin));
        }
      await check();
      continue;
    }
    if (step.kind === "accept" || step.kind === "reject") {
      const resolution = step.kind;
      const revisionIds = paragraphs().flatMap(({ content }) =>
        content
          .filter(isBoundTwin)
          .flatMap((control) =>
            control.content.flatMap((item) =>
              item.type === "insertion" || item.type === "deletion"
                ? item.info.id
                : [],
            ),
          ),
      );
      if (revisionIds.length > 0)
        edit((state) =>
          session.prepareResolve(state, {
            revisionIds,
            resolution,
          }),
        );
      continue;
    }
    if ("control" in step) {
      const places = paragraphs().flatMap(({ paraId, content }) =>
        content.flatMap((item, index) =>
          isBoundTwin(item)
            ? { paraId, item, start: lengthOf(content.slice(0, index)) }
            : [],
        ),
      );
      const index = step.control % Math.max(1, places.length);
      const place = places[index];
      const twin = twinsInOrder()[index];
      if (place === undefined || twin === undefined) continue;
      const { paraId, item, start } = place;
      const length = lengthOf(item.content);
      if (step.kind === "batches") {
        const last = step.last % places.length;
        const wasLast = twinsInOrder()[last] ?? panic("Expected one.");
        if (twin.isPending || wasLast.isPending) continue;
        const batches = forkedBatches(
          (
            [
              [index, "N"],
              [last, "M"],
            ] as const
          ).map(([typedIn, text]) => {
            const spot = places[typedIn] ?? panic("Expected one.");
            const isShifted =
              text === "M" && spot.paraId === paraId && spot.start > start;
            const position = at(spot.paraId, spot.start + (isShifted ? 2 : 1));
            return { type: "replaceText", from: position, to: position, text };
          }),
        );
        edit((state) => session.prepareBatches(state, batches));
        const edited = twinsInOrder()[last] ?? panic("Expected one.");
        edited.at += 0.5;
        continue;
      }
      if (step.kind === "visit") {
        if (!twin.isPending && length > 0) visit(item, twin);
        continue;
      }
      if (step.kind === "remote" || step.kind === "replace") {
        remotely(step, { paraId, item, start, twin });
        continue;
      }
      if (length < 2 || (twin.isPending && step.kind !== "type")) continue;
      const range = {
        from: at(paraId, start + (step.kind === "half" ? 2 : 0)),
        to: at(paraId, start + length),
      };
      if (step.kind === "drop")
        intend({ type: "replaceText", ...range, text: "" }, (next) => {
          const held = next.places.get(paraId) ?? [];
          next.deleted.push(
            ...held.splice(
              held.findIndex(({ name }) => name === twin.name),
              1,
            ),
          );
        });
      else if (step.kind === "keys")
        edit(
          [...step.text].map((text, typed) => (state) => {
            const position = session.projection
              .positionAt(at(paraId, start + 1 + typed))
              .unwrap();
            return session.prepareReplace(
              state.apply(
                state.tr.setSelection(
                  TextSelection.create(state.doc, position),
                ),
              ),
              {
                from: position,
                to: position,
                text,
                semantic: "typing",
                time: 0,
              },
            );
          }),
        );
      else if (step.kind === "bold")
        intend({ type: "formatRun", ...range, patch: { bold: true } });
      else if (step.kind === "half" || step.kind === "foreign") {
        if (length < 4) continue;
        const text = step.kind === "half" ? twin.shown.slice(2) : FOREIGN_VALUE;
        clipboard = {
          content: [
            {
              ...item,
              content: [{ type: "run", content: [{ type: "text", text }] }],
            },
          ],
          twins: [{ ...twin, text, shown: text, isPending: false }],
        };
        if (step.kind === "foreign") {
          paste(paraId);
          continue;
        }
        intend({ type: "replaceText", ...range, text: "" }, ({ pieces }) =>
          pieces.add(pieceKey({ node: twin.node, shown: text })),
        );
      } else {
        const position = at(paraId, start + 1);
        intend({
          type: "replaceText",
          from: position,
          to: position,
          text: "text" in step ? step.text : "",
        });
      }
      continue;
    }
    if (!("from" in step)) continue;
    const all = paragraphs();
    const source = all[step.from % all.length] ?? panic("Expected one.");
    const target = all[step.to % all.length] ?? panic("Expected one.");
    if (step.kind === "paste") {
      paste(target.paraId);
      continue;
    }
    const held = model.places.get(source.paraId) ?? [];
    if (held.length === 0 || held.some(({ isPending }) => isPending)) continue;
    const range = {
      from: at(source.paraId, 0),
      to: at(source.paraId, lengthOf(source.content)),
    };
    if (step.kind === "drag") {
      if (source === target) continue;
      intend(
        {
          type: "moveFragment",
          ...range,
          target: at(target.paraId, 0),
          ...fragment(source.content),
        },
        ({ places }) => {
          const moved = places.get(source.paraId) ?? [];
          places.set(source.paraId, []);
          places.get(target.paraId)?.unshift(...moved);
        },
      );
      continue;
    }
    if (step.kind !== "delete")
      clipboard = {
        content: source.content,
        twins: structuredClone(held),
      };
    if (step.kind !== "copy" && step.kind !== "duplicate")
      intend(
        { type: "replaceText", ...range, text: "" },
        remove(source.paraId),
      );
    if (step.kind === "cut" || step.kind === "duplicate") paste(target.paraId);
  }
  await check();
};

test("of twins alike in tag and binding a save writes what was typed last and loses no text", async () => {
  await assertProperty(
    fc.property(
      twinsArb,
      fc.array(twinStepArb, { minLength: 2, maxLength: 12 }),
      fc.constantFrom("missing", "stated"),
      checkTwins,
    ),
    {
      id: "of twins alike in tag and binding a save writes what was typed last and loses no text",
      numRuns: 100,
      examples: [
        // A twin with a suggestion in it shows what the one beside it does.
        [
          [[0], [0, 0]],
          [
            { kind: "swept", control: 0, where: "move" },
            { kind: "foreign", control: 3 },
            { kind: "suggest", control: 0, text: "N" },
            { kind: "remote", control: 0, where: "move" },
            { kind: "swept", control: 0, where: "remove" },
          ],
          "missing",
        ],
        // A part taken out of a twin that went since is no piece of it.
        [
          [[0], [0]],
          [
            { kind: "half", control: 0 },
            { kind: "remote", control: 0, where: "remove" },
            { kind: "paste", from: 0, to: 0 },
            { kind: "swept", control: 0, where: "beside" },
            { kind: "suggest", control: 1, text: "N" },
            { kind: "accept" },
          ],
          "missing",
        ],
        // Another types beside a suggestion that is undone, and made again.
        [
          [[0], [0]],
          [
            { kind: "suggest", control: 0, text: "N" },
            { kind: "undo" },
            { kind: "crossed", control: 0, where: "control" },
          ],
          "missing",
        ],
        [
          [[0], [0]],
          [
            { kind: "suggest", control: 0, text: "N" },
            { kind: "undo" },
            { kind: "crossed", control: 0, where: "control" },
            { kind: "drag", from: 0, to: 0 },
          ],
          "missing",
        ],
      ],
    },
  );
});

/** Each on two paragraphs of one twin, before an empty third. */
test.each([
  [
    "redone edits keep their order",
    [
      make.at("copy", 0),
      make.at("paste", 0, 2),
      make.type(2, "N"),
      make.type(0, "M"),
      { kind: "replay" },
    ],
  ],
  [
    "suggestions rejected together leave each control its own text",
    [
      make.type(1, "N", "suggest"),
      make.type(0, "M", "suggest"),
      make.type(1, "M"),
      { kind: "reject" },
    ],
  ],
  [
    "a piece typed in and moved again keeps its text",
    [
      make.half(0),
      make.at("paste", 0, 2),
      make.type(2, "Q"),
      make.at("cut", 2, 1),
    ],
  ],
  [
    "a piece keeps its text when its source is deleted",
    [make.half(0), make.at("paste", 0, 2), make.at("delete", 0)],
  ],
  ["a formatted copy states nothing", [make.foreign(0), make.bold(0)]],
  [
    "a copy a fork typed in and deleted leaves its value to the others",
    [make.visit(0), make.type(1, "N"), make.undo],
  ],
  [
    "the last control left, a copy, keeps what it shows",
    [
      make.at("copy", 0),
      make.type(0, "N"),
      make.at("paste", 0, 2),
      make.at("delete", 0),
      make.at("delete", 1),
    ],
  ],
] satisfies [string, TwinStep[]][])("%s", async (_, taken) => {
  for (const id of ["missing", "stated"] as const)
    await checkTwins([[0], [0]], taken, id);
});

/** Each on two twins, a control on another value and an empty paragraph. */
test.each([
  [
    "a step of several edits is taken back whole after another's edit",
    [
      make.type(0, "Q"),
      make.type(1, "M"),
      make.keys(0),
      make.remote(2),
      make.undo,
    ],
  ],
  [
    "a piece put back after another's edit keeps its text",
    [
      make.half(0),
      make.at("paste", 0, 3),
      make.type(3, "Q"),
      make.type(1, "M"),
      make.at("delete", 3),
      make.keys(2),
      make.remote(0),
      make.undo,
      make.undo,
    ],
  ],
  [
    "a control another's edit moved is taken back by its own record",
    [
      make.type(0, "Q"),
      make.type(1, "M"),
      make.keys(0),
      make.remote(0, "beside"),
      make.undo,
    ],
  ],
  [
    "a drag among controls on two values leaves each its own text",
    [
      make.type(1, "N"),
      make.remote(1, "beside"),
      make.foreign(1),
      make.at("drag", 1, 2),
      make.type(4, "N"),
      make.at("drag", 2, 0),
    ],
  ],
  [
    "each copy of a piece keeps the piece's text",
    [
      make.half(0),
      make.at("paste", 0, 3),
      make.type(3, "Q"),
      make.at("copy", 3),
      make.at("paste", 0, 1),
      make.at("paste", 0, 1),
    ],
  ],
] satisfies [string, TwinStep[]][])("%s", async (_, taken) => {
  for (const id of ["missing", "stated"] as const)
    await checkTwins([[0], [0], [1]], taken, id);
});

/** Each on two twins in one paragraph, a third and an empty paragraph. */
test.each([
  [
    "a control put back beside a new one leaves the others their order",
    [
      make.type(1, "Q"),
      make.type(2, "M"),
      make.type(1, "N"),
      make.drop(0),
      make.remote(0, "beside"),
      make.undo,
    ],
  ],
  [
    "a control put back beside a new one leaves a piece its text",
    [
      make.half(2),
      make.at("paste", 0, 2),
      make.type(3, "Q"),
      make.at("copy", 1),
      make.at("paste", 0, 2),
      make.drop(3),
      make.remote(3, "beside"),
      make.undo,
    ],
  ],
  [
    "a control another removed since stays removed when the edit is undone",
    [make.type(1, "Q"), make.keys(0), make.remote(0, "remove"), make.undo],
  ],
  [
    "a control put back where another removed its neighbour keeps its text",
    [
      make.type(0, "Q"),
      make.type(1, "M"),
      make.drop(0),
      make.remote(0, "remove"),
      make.undo,
    ],
  ],
  [
    "a control put back where another moved its neighbour keeps its text",
    [
      make.type(1, "Q"),
      make.type(0, "M"),
      make.drop(0),
      make.remote(0, "move"),
      make.undo,
    ],
  ],
  [
    "the last of a fork's edits taken over together is the one written",
    [{ kind: "batches", control: 1, last: 0 }],
  ],
  [
    "a control nobody edited keeps what another types in it",
    [make.type(0, "N"), make.remote(0), make.undo],
  ],
] satisfies [string, TwinStep[]][])("%s", async (_, taken) => {
  for (const id of ["missing", "stated"] as const)
    await checkTwins([[0, 0], [0]], taken, id);
});

test("suggestions rejected in one paragraph leave each control its own text", async () => {
  for (const id of ["missing", "stated"] as const)
    await checkTwins(
      [
        [0, 0],
        [0, 0],
      ],
      [
        make.type(2, "N", "suggest"),
        make.type(3, "M", "suggest"),
        make.type(2, "M"),
        make.half(0),
        { kind: "reject" },
      ],
      id,
    );
});

const operationArb = fc.record({
  control: fc.nat(),
  mode: fc.constantFrom("direct", "tracked-changes"),
  text: fc.constantFrom("Agreed <A&B>", "n", "é 🙂"),
  next: fc.constantFrom("save", "undo", "acceptAll", "rejectAll"),
});

test("an operation on a bound control is saved to its store and every control on the node", async () => {
  await assertProperty(
    fc.property(packageArb, operationArb, async (generated, step) => {
      const source = await buildPackage(generated);
      const reviewer = await FolioDocxReviewer.fromBuffer(source);
      const openedDocument = await parseDocx(source, { preloadFonts: false });
      const opened = controlTexts(openedDocument, { view: "stated" });
      const openedAsShown = controlTexts(openedDocument, { view: "shown" });
      const pending = pendingControls(openedDocument);
      const body = generated.controls.flatMap((control, index) => {
        const value = openedAsShown.get(String(index)) ?? "";
        const find =
          control.shown === "prompt" && value === "" ? PROMPT : value;
        return control.place === "header" ||
          find === "" ||
          pending.has(String(index))
          ? []
          : [{ control, index, find }];
      });
      const chosen = body[step.control % Math.max(1, body.length)];
      fc.pre(chosen !== undefined);
      const { control, index, find } = chosen;
      const operation: FolioDocumentOperation = {
        id: "edit",
        type: "replaceInBlock",
        blockId: `1000000${String(index + 1)}`,
        find,
        replace: step.text,
      };
      const applied = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: step.mode,
          operations: [operation],
        },
        { undefinedReferences: "refuse" },
      );
      expect(applied.applied).toHaveLength(1);
      if (step.next === "undo")
        reviewer.undoDocumentOperations(
          applied.undoHandle ?? panic("Expected an undo handle."),
        );
      if (step.next === "acceptAll") reviewer.acceptAll();
      if (step.next === "rejectAll") reviewer.rejectAll();
      const isTracked = step.mode === "tracked-changes";
      const isJudged = step.next === "acceptAll" || step.next === "rejectAll";
      const now = new Map(opened);
      const shown = new Map(openedAsShown);
      // A suggestion states its text once it is accepted.
      if (step.next !== "undo" && !(isTracked && step.next !== "acceptAll"))
        now.set(String(index), step.text);
      if (isTracked && step.next === "save") {
        shown.set(String(index), step.text);
        pending.add(String(index));
      }
      if (step.next === "rejectAll")
        for (const tag of pending) shown.set(tag, opened.get(tag) ?? "");
      if (step.next === "acceptAll")
        for (const tag of pending) now.set(tag, openedAsShown.get(tag) ?? "");
      expect(control.place).not.toBe("header");
      // All accepted in one step, the last in the document counts as the latest,
      // a header after the body.
      const inOrder = [...new Set([String(index), ...pending])].toSorted(
        (left, right) => Number(left) - Number(right),
      );
      const isInHeader = (tag: string) =>
        generated.controls[Number(tag)]?.place === "header";
      const documentOrder = [
        ...inOrder.filter((tag) => !isInHeader(tag)),
        ...inOrder.filter(isInHeader),
      ];
      const order =
        isTracked && step.next === "acceptAll"
          ? documentOrder
          : [
              String(index),
              // Rejecting a suggestion changes no text a control states.
              ...documentOrder.filter(
                (tag) => tag !== String(index) && step.next !== "rejectAll",
              ),
            ];
      const expected = expectedSave({
        generated,
        opened,
        now,
        shown,
        present: new Set(opened.keys()),
        pending: isJudged ? new Set() : pending,
        several: new Set(
          generated.controls.flatMap((held, at) => {
            const tag = String(at);
            if (held.place !== "block" || !isSplit(held.shown)) return [];
            if (!pending.has(tag)) return [];
            const isJoined =
              step.next === "acceptAll"
                ? held.shown === "joined"
                : step.next === "rejectAll" && held.shown === "broken";
            return isJoined ? [] : tag;
          }),
        ),
        order,
        ...(step.next === "acceptAll" && {
          accepted: isTracked ? new Set(order) : pending,
        }),
        ...(step.next === "rejectAll" && {
          judged: new Set(
            [...pending].toSorted(
              (left, right) =>
                Number(isInHeader(left)) - Number(isInHeader(right)) ||
                Number(left) - Number(right),
            ),
          ),
        }),
      });
      // The reviewer returns no diagnostics, so they are read off its save.
      const { serializeCanonicalSave } = canonicalSave;
      const diagnostics: string[][] = [];
      const save = spyOn(
        canonicalSave,
        "serializeCanonicalSave",
      ).mockImplementation(async (options) => {
        const saved = await serializeCanonicalSave(options);
        diagnostics.push(boundDiagnostics(saved));
        return saved;
      });
      try {
        const buffer = await reviewer.toBuffer();
        expect(diagnostics.map((types) => types.toSorted())).toEqual([
          expected.diagnostics,
        ]);
        expect(await savedState(buffer)).toEqual({
          stores: expected.stores,
          controls: expected.controls,
        });
      } finally {
        save.mockRestore();
      }
    }),
    {
      id: "an operation on a bound control is saved to its store and every control on the node",
      numRuns: 40,
    },
  );
});

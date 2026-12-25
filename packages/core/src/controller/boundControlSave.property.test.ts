/**
 * A control bound to a custom XML part shows the value of one node, and
 * opening fills it from there: an edit survives a reopen only when the save
 * writes it to the node and to every other control bound to it.
 */
import { panic } from "better-result";
import { expect, setDefaultTimeout, spyOn, test } from "bun:test";
import fc from "fast-check";
import { EditorState } from "prosemirror-state";

import { escapeXmlAttribute, escapeXmlText } from "@stll/docx-core";
import type { EditorIntent } from "@stll/docx-core/ops";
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
   * reviewer's insertion no one has judged.
   */
  shown: fc.constantFrom("store", "stale", "prompt", "pending"),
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
  const paragraph = (inner: string) =>
    `<w:p w14:paraId="1000000${String(index + 1)}">${inner}</w:p>`;
  const control = (inner: string) =>
    `<w:sdt><w:sdtPr><w:tag w:val="${String(index)}"/>${id === "stated" ? `<w:id w:val="${String(index + 40)}"/>` : ""}${shown === "prompt" ? "<w:showingPlcHdr/>" : ""}${bindingXml(store, node)}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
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

/**
 * Each control's text by tag, with tracked changes shown as made and a prompt
 * as no text. A saved control is marked as showing a prompt only beside one.
 */
const controlTexts = (
  document: ReadonlyDocument,
  of: "session" | "file" = "session",
): Map<string, string> => {
  const texts = new Map<string, string>();
  const textOf = (value: unknown): string => {
    if (typeof value !== "object" || value === null) return "";
    if (Array.isArray(value)) return value.map(textOf).join("");
    if ("type" in value && value.type === "deletion") return "";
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
    // Shown as made, a deletion takes the controls in it away.
    if ("type" in value && value.type === "deletion") return;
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
        if (isInserted) pending.add(tag);
      }
    }
    for (const field of Object.values(value)) visit(field, within, isWithin);
  };
  const { document: body, headers } = document.package;
  visit(body.content, []);
  visit(headers, []);
  return pending;
};

const nodeKey = ({ store, node }: GeneratedControl) => `${store}:${node}`;

type ExpectedSaveOptions = {
  generated: GeneratedPackage;
  opened: ReadonlyMap<string, string>;
  /** The text of every control, one no longer there with the text it had last. */
  now: ReadonlyMap<string, string>;
  /** The controls that are there. */
  present: ReadonlySet<string>;
  /** The controls holding a tracked change. */
  pending: ReadonlySet<string>;
  order: readonly string[];
};

/**
 * What a save must hold: `order` names the edited controls, latest last. A
 * control whose text is again the opened one is not edited: with A edited and
 * then its twin B set back to the opened text by hand, A's edit stands. An
 * edited control an edit then removed still has its say, and a control with a
 * pending change keeps its own text beside another's value.
 */
const expectedSave = ({
  generated,
  opened,
  now,
  present,
  pending,
  order,
}: ExpectedSaveOptions) => {
  const winners = new Map<string, string>();
  for (const tag of order) {
    const control = generated.controls[Number(tag)];
    const text = now.get(tag);
    if (control !== undefined && text !== undefined && text !== opened.get(tag))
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
    if (winner !== undefined && pending.has(tag) && now.get(tag) !== winner) {
      isUnmatched = true;
      return [[tag, now.get(tag)]];
    }
    return [[tag, winner ?? generated.values[control.store]?.[control.node]]];
  });
  return {
    stores: raw.map(storeXml),
    controls,
    diagnostics: isUnmatched ? ["boundControlUnmatched"] : [],
  };
};

const savedState = async (buffer: ArrayBuffer) => {
  const zip = await ZipArchive.read(buffer);
  const reopened = controlTexts(
    await parseDocx(buffer, { preloadFonts: false }),
    "file",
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

const stepArb = fc.oneof(
  {
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constantFrom("type", "suggest", "delete"),
      control: fc.nat(),
      from: fc.double({ min: 0, max: 1, noNaN: true }),
      to: fc.double({ min: 0, max: 1, noNaN: true }),
      text: fc.constantFrom("n", "<&>'\"", " é ", "🙂"),
      /** Whether an edit at the control's edge belongs to the control. */
      edge: fc.constantFrom("inside", "outside"),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      kind: fc.constant("move"),
      control: fc.nat(),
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

const blocksOf = (session: CanonicalSession, story: Story) => {
  const { document, headers } = readModel(session.document).package;
  return story === "main"
    ? document.content
    : (headers?.get(story.rId)?.content ?? []);
};

test("an edit of a bound control in the editor is saved to its store and every control on the node", async () => {
  await assertProperty(
    fc.asyncProperty(
      packageArb,
      fc.array(stepArb, { minLength: 1, maxLength: 8 }),
      async (generated, steps) => {
        const source = await buildPackage(generated);
        const session = createCanonicalSession(
          await parseDocx(source, { preloadFonts: false }),
        ).unwrap();
        const opened = controlTexts(session.document);
        /** The text of every control, one no longer there as it was last. */
        const now = new Map(opened);
        let order: string[] = [];
        const undo: { order: string[]; story: Story }[] = [];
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
        const edit = (story: Story, intent: EditorIntent): boolean => {
          const previous = [...order];
          if (!publish(story, (state) => session.prepareIntent(state, intent)))
            return false;
          session.breakUndoGroup();
          undo.push({ order: previous, story });
          for (const [tag, text] of controlTexts(session.document)) {
            if (text !== now.get(tag))
              order = [...order.filter((other) => other !== tag), tag];
            now.set(tag, text);
          }
          return true;
        };
        for (const step of [
          ...steps,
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
            ({ order } = last);
            for (const [tag, text] of controlTexts(session.document))
              now.set(tag, text);
            continue;
          }
          if (step.kind !== "save") {
            if (!("control" in step)) continue;
            const index = step.control % generated.controls.length;
            const control =
              generated.controls[index] ?? panic("Expected a control.");
            const story: Story = control.place === "header" ? HEADER : "main";
            const place = placeOf(blocksOf(session, story), String(index));
            if (place === undefined) continue;
            const at = (offset: number, blockId = place.blockId) => ({
              story,
              blockId,
              offset,
            });
            if (step.kind === "move") {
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
            diagnostics: boundDiagnostics(saved),
          }).toEqual(
            expectedSave({
              generated,
              opened,
              now,
              present: new Set(controlTexts(session.document).keys()),
              pending: pendingControls(session.document),
              order,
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
      numRuns: 40,
    },
  );
});

/** Paragraphs of twins alike in tag and binding, by the node each is bound to. */
const twinsArb = fc.array(
  fc.array(placeArb(2), { minLength: 1, maxLength: 2 }),
  {
    minLength: 2,
    maxLength: 3,
  },
);
const twinStepArb = fc.oneof(
  {
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constant("type"),
      control: fc.nat(),
      text: fc.constantFrom("N", "M", "Q"),
    }),
  },
  {
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constantFrom("drag", "cut", "copy", "paste"),
      from: fc.nat(),
      to: fc.nat(),
    }),
  },
  { weight: 1, arbitrary: fc.record({ kind: fc.constant("undo") }) },
);
type TwinStep = ReturnType<typeof twinStepArb.generate>["value"];

/**
 * Runs the steps on a document of twins and saves it. The model of what must
 * be saved follows each control through the steps by itself.
 */
const editTwins = async (
  twins: readonly (readonly number[])[],
  steps: readonly TwinStep[],
  id: "stated" | "missing",
) => {
  const values = STORE_IDS.map(() => NODES.map(() => TWIN_VALUE));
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
  const session = createCanonicalSession(
    await parseDocx(await packageOf({ values, body, header: "" }), {
      preloadFonts: false,
    }),
  ).unwrap();
  const publish = (
    prepare: (
      state: EditorState,
    ) => ReturnType<CanonicalSession["prepareIntent"]>,
  ) => {
    const state = EditorState.create({
      schema,
      doc: session.projectStory("main").unwrap().doc,
    });
    publishCanonicalProjection({
      session,
      state,
      commit: prepare(state).unwrap(),
    }).unwrap();
    session.breakUndoGroup();
  };
  const edit = (intent: EditorIntent) =>
    publish((state) => session.prepareIntent(state, intent));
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
    ({ story: "main", blockId, offset }) as const;

  /** The controls of each paragraph, and the edits of each node, latest last. */
  type Model = {
    places: Map<string, Twin[]>;
    edits: { twin: number; node: number; text: string }[];
  };
  type Twin = { twin: number; node: number; text: string };
  let made = 0;
  const twin = (node: number, text: string): Twin => {
    made += 1;
    return { twin: made, node, text };
  };
  let model: Model = {
    places: new Map([
      ...twins.map(
        (nodes, index) =>
          [
            `1000000${String(index + 1)}`,
            nodes.map((node) => twin(node, TWIN_VALUE)),
          ] as const,
      ),
      [landingOf("main"), []] as const,
    ]),
    edits: [],
  };
  const past: Model[] = [];
  let clipboard: { paragraph: Paragraph; twins: Twin[] } | undefined;
  let pastes = 0;
  const fragment = (paragraph: Paragraph) => {
    pastes += 1;
    return {
      paragraphs: [
        {
          ...structuredClone(paragraph),
          paraId: `3000${String(pastes).padStart(4, "0")}`,
        },
      ],
      openStart: 1,
      openEnd: 1,
    } as const;
  };
  const pick = (index: number) => {
    const all = paragraphs();
    return all[index % all.length] ?? panic("Expected a paragraph.");
  };
  for (const step of steps) {
    const next = structuredClone(model);
    const twinsOf = (blockId: string) =>
      next.places.get(blockId) ?? panic("Expected a known paragraph.");
    if (step.kind === "undo") {
      const last = past.pop();
      if (last === undefined) continue;
      publish((state) => session.prepareUndo(state, "main"));
      model = last;
      continue;
    }
    if (step.kind === "type") {
      const places = paragraphs().flatMap(({ paraId, content }) =>
        content.flatMap((item, index) =>
          item.type === "inlineSdt"
            ? { paraId, offset: lengthOf(content.slice(0, index)) + 1 }
            : [],
        ),
      );
      const index = step.control % Math.max(1, places.length);
      const place = places[index];
      if (place === undefined) continue;
      const position = at(place.paraId, place.offset);
      const typed =
        paragraphs().flatMap(({ paraId }) => twinsOf(paraId))[index] ??
        panic("Expected a known control.");
      edit({
        type: "replaceText",
        from: position,
        to: position,
        text: step.text,
      });
      typed.text = `${typed.text.slice(0, 1)}${step.text}${typed.text.slice(1)}`;
      next.edits.push({ ...typed });
    } else {
      const source = pick(step.from);
      const target = pick(step.to);
      const length = lengthOf(source.content);
      if (step.kind === "copy") {
        if (twinsOf(source.paraId).length > 0)
          clipboard = {
            paragraph: structuredClone(source),
            twins: structuredClone(twinsOf(source.paraId)),
          };
        continue;
      }
      const start = at(target.paraId, 0);
      if (step.kind === "paste") {
        if (clipboard === undefined) continue;
        edit({
          type: "replaceFragment",
          from: start,
          to: start,
          ...fragment(clipboard.paragraph),
        });
        twinsOf(target.paraId).unshift(
          ...clipboard.twins.map(({ node, text }) => twin(node, text)),
        );
      } else {
        const moved = twinsOf(source.paraId);
        if (source.paraId === target.paraId || moved.length === 0) continue;
        const range = {
          from: at(source.paraId, 0),
          to: at(source.paraId, length),
        };
        if (step.kind === "drag")
          edit({
            type: "moveFragment",
            ...range,
            target: start,
            ...fragment(source),
          });
        else {
          edit({ type: "replaceText", ...range, text: "" });
          past.push(model);
          model = structuredClone(next);
          model.places.set(source.paraId, []);
          edit({
            type: "replaceFragment",
            from: start,
            to: start,
            ...fragment(source),
          });
        }
        next.places.set(source.paraId, []);
        twinsOf(target.paraId).unshift(...moved);
      }
    }
    past.push(model);
    model = next;
  }
  const saved = await canonicalSave.serializeCanonicalSave({
    snapshot: session.captureSaveSnapshot(),
    featureFlags: { selectiveSave: true },
  });
  const zip = await ZipArchive.read(saved.buffer);
  const winners = new Map(model.edits.map(({ node, text }) => [node, text]));
  const valueOf = (node: number) => winners.get(node) ?? TWIN_VALUE;
  const reopened = await parseDocx(saved.buffer, { preloadFonts: false });
  return {
    saved: {
      store: await zip.entry("customXml/item1.xml")?.text(),
      controls: reopened.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.flatMap((item) =>
              item.type === "inlineSdt" ? textIn(item.content) : [],
            )
          : [],
      ),
      diagnostics: boundDiagnostics(saved),
    },
    expected: {
      store: storeXml(
        NODES.map((_, node) => (node < 2 ? valueOf(node) : TWIN_VALUE)),
      ),
      controls: paragraphs().flatMap(({ paraId }) =>
        (model.places.get(paraId) ?? []).map(({ node }) => valueOf(node)),
      ),
      diagnostics: [],
    },
  };
};

const textIn = (content: readonly ParagraphContent[]): string =>
  content
    .flatMap((item) =>
      item.type === "run"
        ? item.content.map((child) => (child.type === "text" ? child.text : ""))
        : [],
    )
    .join("");

test("of twins alike in tag and binding the one edited last is saved, wherever they are moved", async () => {
  await assertProperty(
    fc.asyncProperty(
      twinsArb,
      fc.array(twinStepArb, { minLength: 2, maxLength: 8 }),
      fc.constantFrom("missing", "stated"),
      async (twins, steps, id) => {
        const { saved, expected } = await editTwins(twins, steps, id);
        expect(saved).toEqual(expected);
      },
    ),
    {
      id: "of twins alike in tag and binding the one edited last is saved, wherever they are moved",
      numRuns: 60,
    },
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
    fc.asyncProperty(packageArb, operationArb, async (generated, step) => {
      const source = await buildPackage(generated);
      const reviewer = await FolioDocxReviewer.fromBuffer(source);
      const openedDocument = await parseDocx(source, { preloadFonts: false });
      const opened = controlTexts(openedDocument);
      const pending = pendingControls(openedDocument);
      const body = generated.controls.flatMap((control, index) => {
        const value = opened.get(String(index)) ?? "";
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
      const reverted =
        step.next === "undo" ||
        (step.next === "rejectAll" && step.mode === "tracked-changes");
      const now = new Map(opened);
      if (!reverted) now.set(String(index), step.text);
      // Rejecting an insertion, the later change, leaves plain text the store
      // never agreed with.
      if (step.next === "rejectAll")
        for (const tag of pending) now.set(tag, opened.get(tag)?.at(0) ?? "");
      const isJudged = step.next === "acceptAll" || step.next === "rejectAll";
      expect(control.place).not.toBe("header");
      const expected = expectedSave({
        generated,
        opened,
        now,
        present: new Set(opened.keys()),
        pending: isJudged ? new Set() : pending,
        order: [String(index), ...pending],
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
        expect(diagnostics).toEqual([expected.diagnostics]);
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

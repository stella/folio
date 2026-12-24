/**
 * A control bound to a custom XML part shows the value of one node, and
 * opening fills it from there: an edit survives a reopen only when the save
 * writes it to the node and to every other control bound to it.
 */
import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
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
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createEmptyDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import type { ReadonlyDocument } from "../types/documentModel";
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

const valueArb = fc.constantFrom("First & Co", "two  words", "a<b", "x", "Ž");

const controlArb = fc.record({
  store: fc.nat({ max: STORE_IDS.length - 1 }),
  node: fc.nat({ max: NODES.length - 1 }),
  place: fc.constantFrom("inline", "block", "header"),
  /** The control's text may be older than its store. */
  shown: fc.constantFrom("store", "stale"),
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

const controlXml = (
  { store, node, shown, runs, place }: GeneratedControl,
  index: number,
  value: string,
) => {
  const text = shown === "stale" ? `old ${value}` : value;
  const run = (piece: string, properties = "") =>
    `<w:r>${properties}<w:t xml:space="preserve">${escapeXmlText(piece)}</w:t></w:r>`;
  const [first = "", ...rest] = text;
  const content =
    runs === "one" || rest.length === 0
      ? run(text)
      : `${run(first, "<w:rPr><w:b/></w:rPr>")}${run(rest.join(""))}`;
  const paragraph = (inner: string) =>
    `<w:p w14:paraId="1000000${String(index + 1)}">${inner}</w:p>`;
  const control = (inner: string) =>
    `<w:sdt><w:sdtPr><w:tag w:val="${String(index)}"/><w:id w:val="${String(index + 40)}"/><w:dataBinding w:prefixMappings="${PREFIXES}" w:xpath="${NODES[node]?.xpath ?? ""}" w:storeItemID="${STORE_IDS[store] ?? ""}"/><w:text/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  return place === "block"
    ? control(paragraph(content))
    : paragraph(`${run("L")}${control(content)}${run("R")}`);
};

const buildPackage = async (generated: GeneratedPackage) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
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
  const namespaces = `xmlns:w="${WORD}" xmlns:w14="${W14}" xmlns:r="${OFFICE}/relationships"`;
  const xmlOf = (parts: typeof controls) =>
    parts.map(({ xml }) => xml).join("");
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
    zip.set(
      `customXml/item${number}.xml`,
      storeXml(sourceStores(generated)[index] ?? []),
    );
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
    `<w:hdr ${namespaces}>${xmlOf(inHeader)}<w:p w14:paraId="20000001"/></w:hdr>`,
  );
  zip.set(
    "word/document.xml",
    `<w:document ${namespaces}><w:body>${xmlOf(inBody)}<w:p w14:paraId="20000002"/><w:sectPr><w:headerReference w:type="default" r:id="rId3"/></w:sectPr></w:body></w:document>`,
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

/** Each control's text by tag, with tracked changes shown as made. */
const controlTexts = (document: ReadonlyDocument): Map<string, string> => {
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
      )
        texts.set(String(properties.tag), textOf(value.content));
    }
    for (const field of Object.values(value)) visit(field);
  };
  const { document: body, headers } = document.package;
  visit(body.content);
  visit(headers);
  return texts;
};

const nodeKey = ({ store, node }: GeneratedControl) => `${store}:${node}`;

/**
 * What a save must hold: `order` names the edited controls, latest last. A
 * control whose text is again the opened one is not edited.
 */
const expectedSave = (
  generated: GeneratedPackage,
  opened: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  order: readonly string[],
) => {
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
  return {
    stores: raw.map(storeXml),
    controls: generated.controls.map(
      (control) =>
        winners.get(nodeKey(control)) ??
        generated.values[control.store]?.[control.node],
    ),
  };
};

const savedState = async (buffer: ArrayBuffer) => {
  const zip = await ZipArchive.read(buffer);
  const reopened = controlTexts(
    await parseDocx(buffer, { preloadFonts: false }),
  );
  return {
    stores: await Promise.all(
      STORE_IDS.map((_, index) =>
        zip.entry(`customXml/item${String(index + 1)}.xml`)?.text(),
      ),
    ),
    controls: [...reopened.keys()]
      .toSorted((left, right) => Number(left) - Number(right))
      .map((tag) => reopened.get(tag)),
  };
};

const stepArb = fc.oneof(
  {
    weight: 4,
    arbitrary: fc.record({
      kind: fc.constantFrom("type", "suggest", "delete"),
      control: fc.nat(),
      from: fc.double({ min: 0, max: 1, noNaN: true }),
      to: fc.double({ min: 0, max: 1, noNaN: true }),
      text: fc.constantFrom("n", "<&>'\"", " é ", "🙂"),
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

/** The control's place in its paragraph's text, tracked deletions included. */
const editRange = (
  session: CanonicalSession,
  control: GeneratedControl,
  blockId: string,
  step: { from: number; to: number },
) => {
  const length = session.projection.paragraph(blockId)?.text.length ?? 0;
  const edge = control.place === "block" ? 0 : 1;
  const at = (fraction: number) =>
    edge + Math.floor(fraction * Math.max(0, length - 2 * edge));
  return {
    from: Math.min(at(step.from), at(step.to)),
    to: Math.max(at(step.from), at(step.to)),
  };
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
        let state = EditorState.create({ schema, doc: session.projection.doc });
        const opened = controlTexts(session.document);
        const body = generated.controls.flatMap((control, index) =>
          control.place === "header" ? [] : [{ control, index }],
        );
        let order: string[] = [];
        const undo: string[][] = [];
        const publish = (
          prepared: ReturnType<CanonicalSession["prepareIntent"]>,
        ): boolean => {
          if (prepared.isErr()) return false;
          const published = publishCanonicalProjection({
            session,
            state,
            commit: prepared.value,
          });
          if (published.isErr()) return false;
          ({ state } = published.value);
          return true;
        };
        for (const step of [
          ...steps,
          { kind: "save", mode: "selective" } as const,
        ]) {
          if (step.kind === "undo") {
            if (publish(session.prepareUndo(state))) order = undo.pop() ?? [];
            continue;
          }
          if (step.kind !== "save") {
            if (!("control" in step) || body.length === 0) continue;
            const { control, index } =
              body[step.control % body.length] ?? panic("Expected a control.");
            const blockId = `1000000${String(index + 1)}`;
            const range = editRange(session, control, blockId, step);
            const at = (offset: number) => ({
              story: "main" as const,
              blockId,
              offset,
            });
            session.setMode(
              step.kind === "suggest"
                ? { type: "suggesting", author: "Reviewer" }
                : { type: "editing" },
            );
            const intent: EditorIntent = {
              type: "replaceText",
              from: at(range.from),
              to: at(range.to),
              text: step.kind === "delete" ? "" : step.text,
            };
            const before = controlTexts(session.document);
            const previous = [...order];
            if (!publish(session.prepareIntent(state, intent))) continue;
            session.breakUndoGroup();
            undo.push(previous);
            const after = controlTexts(session.document);
            for (const [tag, text] of after)
              if (text !== before.get(tag))
                order = [...order.filter((other) => other !== tag), tag];
            continue;
          }
          const snapshot = session.captureSaveSnapshot();
          const saved = await serializeCanonicalSave({
            snapshot,
            ...("mode" in step && step.mode === "full"
              ? { options: { mode: FOLIO_DOCX_SERIALIZATION_MODE.full } }
              : {}),
            featureFlags: { selectiveSave: true },
          });
          expect(await savedState(saved.buffer)).toEqual(
            expectedSave(
              generated,
              opened,
              controlTexts(session.document),
              order,
            ),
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
      const body = generated.controls.flatMap((control, index) =>
        control.place === "header" ? [] : [{ control, index }],
      );
      const chosen = body[step.control % Math.max(1, body.length)];
      fc.pre(chosen !== undefined);
      const { control, index } = chosen;
      const opened = controlTexts(
        await parseDocx(source, { preloadFonts: false }),
      );
      const operation: FolioDocumentOperation = {
        id: "edit",
        type: "replaceInBlock",
        blockId: `1000000${String(index + 1)}`,
        find: opened.get(String(index)) ?? panic("Expected the control."),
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
      expect(control.place).not.toBe("header");
      expect(await savedState(await reviewer.toBuffer())).toEqual(
        expectedSave(generated, opened, now, [String(index)]),
      );
    }),
    {
      id: "an operation on a bound control is saved to its store and every control on the node",
      numRuns: 40,
    },
  );
});

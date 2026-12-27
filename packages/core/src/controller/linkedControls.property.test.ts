/**
 * Controls bound to one value, in the body, a header, a footer and the notes,
 * under suggestions made, struck, decided one at a time and undone, with saves
 * in between. The rule, for what each control states with nothing accepted
 * that is still pending: the edit made last is the value, and the file saved
 * holds it in the value and in every control still bound to it. A strike is
 * one change, whatever pending text of the same author it takes with it.
 *
 * While a control stands in pieces, and once one was edited so, the save may
 * hold another value than the text of all of them, but says so. Named where
 * they are allowed: a piece struck whole and not yet decided, also as the only
 * one left, and a control taken out whole after a part of it or while it stands
 * in pieces. What each piece reads in the file is exact in every case.
 */
import { afterAll, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState } from "prosemirror-state";

import {
  DOCUMENT_OP_TYPES,
  type EditorIntent,
  type OpStory,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createEmptyDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import { readModel } from "../types/documentModel";

setDefaultTimeout(propertyTestTimeout(120_000));

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships";
const NAMESPACES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${OFFICE}/relationships"`;
const STORE = "{40F1E010-9EA5-11D5-BC2B-00B0D01368D7}";
const VALUE = "abcd";

/** Where a control stands, the part that holds it and its paragraph. */
const PLACES = [
  { story: "main", path: "word/document.xml", block: "10000001" },
  { story: "main", path: "word/document.xml", block: "10000002" },
  {
    story: { kind: "header", rId: "rId3" },
    path: "word/header1.xml",
    block: "10000003",
  },
  {
    story: { kind: "footer", rId: "rId4" },
    path: "word/footer1.xml",
    block: "10000004",
  },
  {
    story: { kind: "footnote", id: 1 },
    path: "word/footnotes.xml",
    block: "10000005",
  },
] as const satisfies readonly { story: OpStory; path: string; block: string }[];
type PlaceIndex = 0 | 1 | 2 | 3 | 4;
const PLACE_INDEXES = [0, 1, 2, 3, 4] as const satisfies PlaceIndex[];

const paragraphXml = (
  index: PlaceIndex,
  { isLinked, hasIds }: { isLinked: boolean; hasIds: boolean },
): string => {
  const text = `<w:r><w:t>${VALUE}</w:t></w:r>`;
  const control = `<w:sdt><w:sdtPr><w:tag w:val="party"/>${hasIds ? `<w:id w:val="${String(40 + index)}"/>` : ""}<w:dataBinding w:prefixMappings="xmlns:p='urn:contract'" w:xpath="/p:deal/p:party" w:storeItemID="${STORE}"/><w:text/></w:sdtPr><w:sdtContent>${text}</w:sdtContent></w:sdt>`;
  return `<w:p w14:paraId="${PLACES[index].block}"><w:r><w:t>L</w:t></w:r>${isLinked ? control : ""}<w:r><w:t>R</w:t></w:r></w:p>`;
};

const packageOf = async (
  linked: ReadonlySet<number>,
  hasIds: boolean,
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const at = (index: PlaceIndex) =>
    paragraphXml(index, { isLinked: linked.has(index), hasIds });
  const relationship = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="${OFFICE}/relationships/${type}" Target="${target}"/>`;
  const relationships = (inner: string) =>
    `<Relationships xmlns="${PACKAGE}">${inner}</Relationships>`;
  const types = (await zip.entry("[Content_Types].xml")?.text()) ?? "";
  const part = (name: string, type: string) =>
    `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`;
  const parts: [string, string][] = [
    [
      "[Content_Types].xml",
      types.replace(
        "</Types>",
        `${part("header1", "header")}${part("footer1", "footer")}${part("footnotes", "footnotes")}</Types>`,
      ),
    ],
    [
      "word/_rels/document.xml.rels",
      relationships(
        [
          relationship("rId1", "customXml", "../customXml/item1.xml"),
          relationship("rId2", "footnotes", "footnotes.xml"),
          relationship("rId3", "header", "header1.xml"),
          relationship("rId4", "footer", "footer1.xml"),
        ].join(""),
      ),
    ],
    ["word/header1.xml", `<w:hdr ${NAMESPACES}>${at(2)}</w:hdr>`],
    ["word/footer1.xml", `<w:ftr ${NAMESPACES}>${at(3)}</w:ftr>`],
    [
      "word/footnotes.xml",
      `<w:footnotes ${NAMESPACES}><w:footnote w:id="1">${at(4)}</w:footnote></w:footnotes>`,
    ],
    [
      "word/document.xml",
      `<w:document ${NAMESPACES}><w:body>${at(0)}${at(1)}<w:p w14:paraId="10000006"><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/></w:sectPr></w:body></w:document>`,
    ],
    [
      "customXml/_rels/item1.xml.rels",
      relationships(relationship("rId1", "customXmlProps", "itemProps1.xml")),
    ],
    [
      "customXml/itemProps1.xml",
      `<d:datastoreItem xmlns:d="${OFFICE}/customXml" d:itemID="${STORE}"/>`,
    ],
    [
      "customXml/item1.xml",
      `<deal xmlns="urn:contract"><party>${VALUE}</party></deal>`,
    ],
  ];
  for (const [path, xml] of parts) zip.set(path, xml);
  return (await zip.generate({ compression: "store" })).buffer;
};

type Shown = {
  stated: string;
  isPending: boolean;
  isStruck: boolean;
  hasBinding: boolean;
};

/** Each control a part's paragraph holds, as the saved XML has it. */
const controlsIn = (xml: string, block: string): Shown[] => {
  const paragraph =
    xml
      .split("<w:p ")
      .find((candidate) => candidate.includes(`w14:paraId="${block}"`)) ?? "";
  return [...paragraph.matchAll(/<w:sdt>.*?<\/w:sdt>/gsu)].map((match) => {
    const [control] = match;
    const before = paragraph.slice(0, match.index);
    const opened = before.match(/<w:(?:ins|del) /gu)?.length ?? 0;
    const closed = before.match(/<\/w:(?:ins|del)>/gu)?.length ?? 0;
    return {
      stated: [
        ...control
          .replace(/<w:ins [^>]*>.*?<\/w:ins>/gsu, "")
          .matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</gu),
      ]
        .map(([, text]) => text)
        .join(""),
      // A change around the control is one of the control as well.
      isPending:
        opened > closed ||
        /<w:customXml(?:Ins|Del)RangeStart /u.test(before) ||
        /<w:(?:ins|del) /u.test(control),
      isStruck:
        before.lastIndexOf("<w:del ") > before.lastIndexOf("</w:del>") ||
        before.lastIndexOf("<w:customXmlDelRangeStart ") >
          before.lastIndexOf("<w:customXmlDelRangeEnd "),
      hasBinding: control.includes("<w:dataBinding"),
    };
  });
};

/** Whether a control stands in pieces of which one is struck whole. */
const isLeftWithRestStruck = (controls: readonly Shown[]): boolean =>
  controls.length > 1 && controls.some(({ isStruck }) => isStruck);

type LinkedNode = { type?: unknown; info?: { id?: unknown } };
/** Every change no one decided, by id, wherever it stands. */
const changesIn = (value: unknown, kind?: string): Set<number> => {
  const ids = new Set<number>();
  const visit = (node: unknown): void => {
    if (Array.isArray(node)) return node.forEach(visit);
    if (node instanceof Map) return [...node.values()].forEach(visit);
    if (typeof node !== "object" || node === null) return;
    const { type, info } = node as LinkedNode;
    if (
      (type === "insertion" || type === "deletion") &&
      (kind === undefined || type === kind) &&
      typeof info?.id === "number"
    )
      ids.add(info.id);
    Object.values(node).forEach(visit);
  };
  visit(value);
  return ids;
};

/** The paragraph with this id, in whichever story holds it. */
const paragraphIn = (value: unknown, block: string): unknown => {
  if (value instanceof Map) return paragraphIn([...value.values()], block);
  if (typeof value !== "object" || value === null) return undefined;
  if (Reflect.get(value, "paraId") === block) return value;
  for (const item of Object.values(value)) {
    const found = paragraphIn(item, block);
    if (found !== undefined) return found;
  }
  return undefined;
};

type Stated = {
  text: string;
  isStruck: boolean;
  /** Whether a strike inside it leaves nothing of it. */
  isEmptied: boolean;
};

/** What each paragraph's controls state, one entry a control. */
const statedIn = (value: unknown): Map<string, Stated[]> => {
  const stated = new Map<string, Stated[]>();
  const seen = new Set<string>();
  const textOf = (node: unknown): string => {
    if (Array.isArray(node)) return node.map(textOf).join("");
    if (typeof node !== "object" || node === null) return "";
    const type: unknown = Reflect.get(node, "type");
    if (type === "insertion") return "";
    if (type === "text") return String(Reflect.get(node, "text"));
    return textOf(Reflect.get(node, "content"));
  };
  const isEmptied = (node: object): boolean => {
    const content: unknown = Reflect.get(node, "content");
    return (
      Array.isArray(content) &&
      content.length > 0 &&
      content.every(
        (item: { type?: unknown } | null) => item?.type === "deletion",
      )
    );
  };
  const visit = (
    node: unknown,
    block: string | undefined,
    isStruck: boolean,
  ): void => {
    if (Array.isArray(node))
      return node.forEach((item) => visit(item, block, isStruck));
    if (node instanceof Map) return visit([...node.values()], block, isStruck);
    if (typeof node !== "object" || node === null) return;
    const paraId: unknown = Reflect.get(node, "paraId");
    // The document lists its paragraphs by section as well.
    if (typeof paraId === "string" && seen.has(paraId)) return;
    if (typeof paraId === "string") seen.add(paraId);
    const own = typeof paraId === "string" ? paraId : block;
    const type: unknown = Reflect.get(node, "type");
    if (type === "inlineSdt" && own !== undefined) {
      stated.set(own, [
        ...(stated.get(own) ?? []),
        { text: textOf(node), isStruck, isEmptied: isEmptied(node) },
      ]);
      return;
    }
    visit(Object.values(node), own, isStruck || type === "deletion");
  };
  visit(value, undefined, false);
  return stated;
};

/** The most deletions no one decided that stand inside one control. */
const mostStrikesInControl = (value: unknown): number => {
  let most = 0;
  const visit = (node: unknown): void => {
    if (Array.isArray(node)) return node.forEach(visit);
    if (node instanceof Map) return [...node.values()].forEach(visit);
    if (typeof node !== "object" || node === null) return;
    if (Reflect.get(node, "type") === "inlineSdt") {
      most = Math.max(most, changesIn(node, "deletion").size);
      return;
    }
    Object.values(node).forEach(visit);
  };
  visit(value);
  return most;
};

const offset = fc.integer({ min: 0, max: 5 });
const suggested = {
  isSuggested: fc.boolean(),
  control: fc.nat(2),
  at: offset,
};
const text = fc.constantFrom("Q", "Z");
const stepArb = fc.oneof(
  {
    weight: 2,
    arbitrary: fc.record({ type: fc.constant("type"), ...suggested, text }),
  },
  {
    weight: 2,
    arbitrary: fc.record({ type: fc.constant("paste"), ...suggested, text }),
  },
  {
    weight: 4,
    arbitrary: fc.record({
      type: fc.constant("strike"),
      ...suggested,
      length: fc.integer({ min: 1, max: 5 }),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({ type: fc.constant("accept"), change: fc.nat(5) }),
  },
  {
    weight: 2,
    arbitrary: fc.record({ type: fc.constant("reject"), change: fc.nat(5) }),
  },
  { weight: 1, arbitrary: fc.record({ type: fc.constant("undo") }) },
  { weight: 1, arbitrary: fc.record({ type: fc.constant("save") }) },
);
type Step = ReturnType<typeof stepArb.generate>["value"];

/** The places edited, by what they state, the last one last. */
type Edited = readonly PlaceIndex[];

type Resolution = "accept" | "reject";
type CheckOptions = {
  hasIds: boolean;
  /** With nothing but suggestions: which one to reject next at the end. */
  rejects?: readonly number[];
  /** What becomes of the changes left at the end, after a save with them. */
  end?: Resolution;
};

/** How many saves met the listed limit: its size is printed with the results. */
let listedSaves = 0;
afterAll(() => {
  console.info(`first piece deleted beside a struck one: ${listedSaves} saves`);
});

/** When a struck place lost a part, and what it and its first piece stated. */
type Waiting = { at: number; stood: string; first: string | undefined };

const checkSteps = async (
  places: readonly PlaceIndex[],
  steps: readonly Step[],
  { hasIds, rejects, end }: CheckOptions,
): Promise<void> => {
  const session = createCanonicalSession(
    await parseDocx(await packageOf(new Set(places), hasIds), {
      preloadFonts: false,
    }),
  ).unwrap();
  // With nothing but suggestions, all of them rejected.
  const isRejected = rejects !== undefined;
  let edited: Edited = [];
  const undone: {
    edited: Edited;
    known: Map<PlaceIndex, string>;
    pieces: Map<PlaceIndex, number>;
    editedAt: Map<PlaceIndex, number>;
    firstEditedAt: Map<PlaceIndex, number>;
    waiting: Map<PlaceIndex, Waiting>;
    besideStruck: Set<PlaceIndex>;
    firstStated: Map<PlaceIndex, string>;
    story: OpStory;
  }[] = [];

  const stateOf = (story: OpStory) =>
    EditorState.create({
      schema,
      doc: session.projectStory(story).unwrap().doc,
    });
  type Prepare = (
    state: EditorState,
  ) => ReturnType<typeof session.prepareIntent>;
  /** Whether the step made an edit: one that reaches nothing makes none. */
  const publish = (story: OpStory, prepare: Prepare): boolean => {
    const state = stateOf(story);
    const prepared = prepare(state);
    if (prepared.isErr()) return false;
    publishCanonicalProjection({
      session,
      state,
      commit: prepared.unwrap(),
    }).unwrap();
    session.breakUndoGroup();
    return true;
  };
  /**
   * What each place stated last. One struck whole states that until someone
   * decides the strike, whatever is decided inside it, unless a piece of it
   * goes. One taken out whole leaves it.
   */
  let known = new Map<PlaceIndex, string>();
  /** How many controls each place held last. */
  let pieces = new Map<PlaceIndex, number>();
  let edits = 0;
  /** Which edit changed each place last. */
  let editedAt = new Map<PlaceIndex, number>();
  /**
   * Which one changed the piece that states its value: a later piece has no say
   * until the pieces join, and then its edit counts from when it was made.
   */
  let firstEditedAt = new Map<PlaceIndex, number>();
  /**
   * The places where a part was accepted as deleted with the rest still struck:
   * the loss counts from then, once that is back.
   */
  let waiting = new Map<PlaceIndex, Waiting>();
  /** The places whose first piece was deleted with a struck one next to it. */
  let besideStruck = new Set<PlaceIndex>();
  /** What the first piece of each place stated, last shown or edited. */
  let firstStated = new Map<PlaceIndex, string>();
  const statedAt = (index: PlaceIndex): string | undefined => {
    const { block } = PLACES[index];
    const controls = statedIn(readModel(session.document)).get(block);
    if (controls === undefined) return known.get(index);
    const isLess = controls.length < (pieces.get(index) ?? 0);
    pieces.set(index, controls.length);
    const isStruck = !isLess && controls.every((control) => control.isStruck);
    const stated = isStruck
      ? known.get(index)
      : controls.map((control) => control.text).join("");
    if (stated !== undefined) known.set(index, stated);
    if (!isStruck) firstPiece.set(index, controls[0]?.text ?? "");
    return stated;
  };
  /** Every change no one decided, with the story to decide it in. */
  const pending = () =>
    places.flatMap((place) => {
      const { story, block } = PLACES[place];
      return [
        ...changesIn(paragraphIn(readModel(session.document), block)),
      ].map((id) => ({ id, story, block }));
    });
  /** The body's changes go the way of an editor, the others as operations. */
  const resolving =
    (
      resolution: Resolution,
      { id, story, block }: ReturnType<typeof pending>[number],
    ): Prepare =>
    (state) => {
      if (story === "main")
        return session.prepareResolve(state, { resolution, revisionIds: [id] });
      const at = { story, blockId: block, offset: 0 };
      return session.prepareOps(
        state,
        [
          {
            type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
            story,
            revisionIds: [id],
            decision: resolution,
          },
        ],
        { type: "text", anchor: at, head: at },
      );
    };
  /** Whether a place has controls and every one of them is struck. */
  const isStruckWhole = (place: PlaceIndex): boolean =>
    statedIn(readModel(session.document))
      .get(PLACES[place].block)
      ?.every((control) => control.isStruck) === true;
  const edit = (
    story: OpStory,
    prepare: Prepare,
    kind: "edit" | "suggestion" | Resolution,
  ): void => {
    const isEdit = kind === "edit" || kind === "accept";
    const isDecision = kind === "accept" || kind === "reject";
    const cutBefore = inPieces();
    const before = places.map(statedAt);
    const piecesBefore = new Map(
      places.map((place) => [
        place,
        statedIn(readModel(session.document)).get(PLACES[place].block) ?? [],
      ]),
    );
    const firstBefore = new Map(
      [...piecesBefore].map(([place, [first]]) => [place, first?.text]),
    );
    const struckBefore = new Set(places.filter(isStruckWhole));
    const earlier = {
      edited,
      known: new Map(known),
      pieces: new Map(pieces),
      editedAt: new Map(editedAt),
      firstEditedAt: new Map(firstEditedAt),
      waiting: new Map(waiting),
      besideStruck: new Set(besideStruck),
      firstStated: new Map(firstStated),
    };
    if (!publish(story, prepare)) return;
    undone.push({ ...earlier, story });
    const changed = places.filter(
      (place, at) => statedAt(place) !== before[at],
    );
    edits += 1;
    for (const place of places) {
      const controls = statedIn(readModel(session.document)).get(
        PLACES[place].block,
      );
      if (controls === undefined) continue;
      const isWhole = controls.length === 1;
      const [first, ...others] = piecesBefore.get(place) ?? [];
      // Accepted out of the way of struck ones, the first piece leaves the value
      // as it stated it: those that are left say nothing until they are decided.
      if (
        isDecision &&
        first !== undefined &&
        controls.length <= others.length &&
        controls[0]?.text !== first.text &&
        isStruckWhole(place) &&
        !struckBefore.has(place)
      ) {
        known.set(place, firstStated.get(place) ?? VALUE);
        continue;
      }
      const [now] = controls;
      if (
        now !== undefined &&
        ((!now.isStruck && !now.isEmptied) ||
          (kind === "edit" && changed.includes(place)))
      )
        firstStated.set(place, now.text);
      const lost = waiting.get(place);
      if (isStruckWhole(place) && struckBefore.has(place)) {
        const stood = lost?.stood ?? before[places.indexOf(place)] ?? VALUE;
        if (changed.includes(place))
          waiting.set(place, {
            at: edits,
            stood,
            first: lost?.first ?? first?.text,
          });
        // It still states what it stood for.
        if (waiting.has(place)) known.set(place, stood);
        continue;
      }
      if (lost !== undefined && !isStruckWhole(place)) {
        waiting.delete(place);
        editedAt.set(place, lost.at);
        // Back in pieces, the first one goes by its own text until they join.
        if (isWhole || controls[0]?.text !== lost.first)
          firstEditedAt.set(place, lost.at);
        if (isDecision) continue;
      }
      if (changed.includes(place)) {
        editedAt.set(place, edits);
        if (isWhole || controls[0]?.text !== firstBefore.get(place))
          firstEditedAt.set(place, edits);
      } else if (isWhole) firstEditedAt.set(place, editedAt.get(place) ?? 0);
    }
    for (const place of cutBefore)
      if (!statedIn(readModel(session.document)).has(PLACES[place].block))
        goneInPieces.add(place);
    for (const place of changed) {
      const { block } = PLACES[place];
      const left = statedIn(readModel(session.document)).get(block);
      const were = piecesBefore.get(place) ?? [];
      if (
        !isDecision &&
        left !== undefined &&
        left.length < were.length &&
        left[0]?.text !== were[0]?.text &&
        were[0]?.isStruck === false &&
        left[0]?.isStruck === true
      )
        besideStruck.add(place);
      // The first piece is gone and the next one struck, not yet decided.
      if (
        cutBefore.includes(place) &&
        left?.[0]?.isStruck === true &&
        left[0].text !== firstBefore.get(place)
      )
        laterStruck.set(
          place,
          new Set([
            before[places.indexOf(place)] ?? VALUE,
            // The first piece stated the value: the next one, once it goes as
            // well, leaves it so.
            firstBefore.get(place) ?? VALUE,
          ]),
        );
    }
    for (const [place, texts] of laterStruck)
      for (const { text: part } of statedIn(readModel(session.document)).get(
        PLACES[place].block,
      ) ?? [])
        texts.add(part);
    if (isEdit)
      for (const place of [...cutBefore, ...inPieces()])
        if (PLACES[place].story === story) cut.add(place);
    if (isEdit)
      for (const place of cutBefore)
        if (changed.includes(place)) editedInPieces.add(place);
    edited = [
      ...edited.filter((place) => !changed.some((other) => other === place)),
      ...changed,
    ];
  };

  /** The places where an edit, not a suggestion, met or made pieces. */
  const cut = new Set<PlaceIndex>();
  /** Those of them whose text it changed, as long as they stand in pieces. */
  const editedInPieces = new Set<PlaceIndex>();
  /**
   * What each place left with only a later piece, struck, stated then, and what
   * each of its parts did since.
   */
  const laterStruck = new Map<PlaceIndex, Set<string>>();
  /** The places taken out whole while they stood in pieces. */
  const goneInPieces = new Set<PlaceIndex>();
  /** What the first piece of each place stated last. */
  const firstPiece = new Map<PlaceIndex, string>();
  const inPieces = (): PlaceIndex[] => {
    const document = readModel(session.document);
    return places.filter((place) => {
      const { block } = PLACES[place];
      const stated = statedIn(paragraphIn(document, block)).get(block);
      return stated !== undefined && stated.length > 1;
    });
  };

  const expectSaved = async (isWhole = false): Promise<void> => {
    const { buffer, diagnostics } = await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
    });
    const zip = await ZipArchive.read(buffer);
    const store = (await zip.entry("customXml/item1.xml")?.text()) ?? "";
    const value = /<party>(.*)<\/party>/su.exec(store)?.[1] ?? "";
    const held = await Promise.all(
      places.map(async (place) => {
        const { path, block } = PLACES[place];
        return controlsIn((await zip.entry(path)?.text()) ?? "", block);
      }),
    );
    if (isWhole)
      expect(
        places.filter((place, at) => held[at]?.length !== 1 && !cut.has(place)),
      ).toEqual([]);
    // A part lost while the rest was struck counts from then, not from when the
    // rest came back.
    const inOrder = edited.toSorted(
      (left, right) => (editedAt.get(left) ?? 0) - (editedAt.get(right) ?? 0),
    );
    const last = inOrder.findLast((place) => statedAt(place) !== VALUE);
    const expected = last === undefined ? VALUE : (statedAt(last) ?? VALUE);
    const isTold = diagnostics.some(({ type }) =>
      type.startsWith("boundControl"),
    );
    // Each later piece keeps the text the document shows, and so does the first
    // unless another control was edited since: then it holds what that states.
    const shown = statedIn(readModel(session.document));
    // Listed limit: with the first piece deleted and the next one struck, that
    // one lost its binding. It keeps its text, the save reports it, and the
    // value goes by the other controls.
    const isUnbound = diagnostics.some(
      ({ type }) => type === "boundControlUnbound",
    );
    const lostBinding = places.filter((place, at) => {
      const [first] = held[at] ?? [];
      return (
        besideStruck.has(place) &&
        isUnbound &&
        first !== undefined &&
        !first.isPending &&
        !first.hasBinding
      );
    });
    // Struck and not yet decided, or gone since, it states nothing either.
    const listed = new Set([
      ...lostBinding,
      ...places.filter(
        (place, at) =>
          besideStruck.has(place) && held[at]?.[0]?.isPending !== false,
      ),
    ]);
    if (lostBinding.length > 0) listedSaves += 1;
    // The control edited last states the value. A cut is no edit: with none
    // edited, it is the first piece of the last one in the document.
    const stating = places
      .flatMap((place) => {
        const standing = shown.get(PLACES[place].block) ?? [];
        const isCut = standing.length > 1;
        if (listed.has(place)) return [];
        const own =
          waiting.get(place)?.stood ??
          (isCut ? standing[0]?.text : statedAt(place));
        if (own === undefined || own === VALUE) return [];
        if (isCut && standing[0]?.isStruck === true) return [];
        return [{ place, own, at: firstEditedAt.get(place) ?? 0 }];
      })
      .toSorted((left, right) => left.at - right.at || left.place - right.place)
      .at(-1);
    for (const [index, controls] of held.entries()) {
      const place = places[index];
      const standing =
        place === undefined ? undefined : shown.get(PLACES[place].block);
      if (standing === undefined || place === undefined) continue;
      if (controls.length < 2 && !listed.has(place)) continue;
      const first =
        stating === undefined ||
        stating.place === place ||
        listed.has(place) ||
        // A save writes no value over a suggestion no one decided.
        controls[0]?.isPending === true
          ? standing[0]?.text
          : stating.own;
      expect(controls.map(({ stated }) => stated)).toEqual(
        controls.map((_, at) => (at === 0 ? first : standing[at]?.text) ?? ""),
      );
    }
    if (listed.size > 0) expect(value).toBe(stating?.own ?? VALUE);
    if (cut.size > 0 || held.some((controls) => controls.length > 1)) {
      // Another value than the last one stated, or shown, is never left unsaid,
      // but for a control whose rest is struck and not yet decided.
      if (isTold || held.some(isLeftWithRestStruck)) return;
      // The first piece states the value: one gone whole leaves what that held,
      // and an edit of another piece leaves the value to the edit before it.
      const isApart = (place: PlaceIndex) =>
        laterStruck.has(place) ||
        goneInPieces.has(place) ||
        (editedInPieces.has(place) &&
          held[places.indexOf(place)]?.length !== 1);
      const before = inOrder.findLast(
        (place) => !isApart(place) && statedAt(place) !== VALUE,
      );
      expect([
        expected,
        ...(last !== undefined && isApart(last)
          ? [
              firstPiece.get(last),
              ...(laterStruck.get(last) ?? []),
              before === undefined ? VALUE : statedAt(before),
            ]
          : []),
      ]).toContain(value);
      for (const { stated, isPending } of held.flat())
        if (!isPending) expect(stated).toBe(value);
      return;
    }
    if (last === undefined || !laterStruck.has(last))
      expect(value).toBe(expected);
    for (const { hasBinding, isPending, stated } of held.flat()) {
      expect(hasBinding).toBe(true);
      if (!isPending) expect(stated).toBe(value);
    }
  };

  for (const step of steps) {
    if (step.type === "save") {
      await expectSaved();
      continue;
    }
    if (step.type === "undo") {
      const last = undone.pop();
      if (last === undefined) continue;
      expect(
        publish(last.story, (state) => session.prepareUndo(state, last.story)),
      ).toBe(true);
      ({
        edited,
        known,
        pieces,
        editedAt,
        firstEditedAt,
        waiting,
        besideStruck,
        firstStated,
      } = last);
      continue;
    }
    if (step.type === "accept" || step.type === "reject") {
      const changes = pending();
      const change = changes[step.change % Math.max(changes.length, 1)];
      if (change === undefined) continue;
      const resolution = isRejected ? "reject" : step.type;
      edit(change.story, resolving(resolution, change), resolution);
      continue;
    }
    const { story, block } = PLACES[places[step.control % places.length] ?? 0];
    const at = (position: number) => ({
      story,
      blockId: block,
      offset: position,
    });
    const intent = (): EditorIntent => {
      if (step.type === "strike")
        return {
          type: "replaceText",
          from: at(step.at),
          to: at(step.at + step.length),
          text: "",
        };
      if (step.type === "type")
        return {
          type: "replaceText",
          from: at(step.at),
          to: at(step.at),
          text: step.text,
        };
      return {
        type: "replaceFragment",
        from: at(step.at),
        to: at(step.at),
        paragraphs: [
          {
            type: "paragraph",
            paraId: "1000000F",
            content: [
              { type: "run", content: [{ type: "text", text: step.text }] },
            ],
          },
        ],
        openStart: 1,
        openEnd: 1,
      };
    };
    const strikes = changesIn(readModel(session.document), "deletion");
    session.setMode(
      step.isSuggested || isRejected
        ? { type: "suggesting", author: "Reviewer" }
        : { type: "editing" },
    );
    edit(
      story,
      (state) => session.prepareIntent(state, intent()),
      step.isSuggested || isRejected ? "suggestion" : "edit",
    );
    session.setMode({ type: "editing" });
    // One reaching past a control is a change inside it and one beside it.
    if (step.type === "strike" && strikes.size === 0)
      expect(
        mostStrikesInControl(readModel(session.document)),
      ).toBeLessThanOrEqual(1);
  }
  if (!isRejected) {
    await expectSaved();
    if (end === undefined) return;
    for (let changes = pending(); changes.length > 0; changes = pending()) {
      const [change] = changes;
      if (change === undefined) break;
      edit(change.story, resolving(end, change), end);
      expect(pending().length).toBeLessThan(changes.length);
    }
    return expectSaved();
  }
  const order = [...rejects];
  for (let changes = pending(); changes.length > 0; changes = pending()) {
    const change = changes[(order.shift() ?? 0) % changes.length];
    if (change === undefined) break;
    expect(publish(change.story, resolving("reject", change))).toBe(true);
  }
  edited = [];
  expect(places.map(statedAt)).toEqual(places.map(() => VALUE));
  await expectSaved(true);
};

/** Pieces that came back from a strike, or joined, and were mistaken once. */
const LAST_EDIT_EXAMPLES: [PlaceIndex[], Step[], boolean][] = [
  [
    [0, 3],
    [
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: true, control: 0, at: 1, length: 4 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
      { type: "paste", isSuggested: true, control: 1, at: 2, text: "Q" },
    ],
    true,
  ],
  [
    [0, 2],
    [
      { type: "paste", isSuggested: true, control: 0, at: 4, text: "Q" },
      { type: "reject", change: 0 },
      { type: "strike", isSuggested: false, control: 0, at: 4, length: 1 },
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 4 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
    ],
    true,
  ],
  [
    [0, 3],
    [
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: false, control: 1, at: 1, length: 1 },
      { type: "strike", isSuggested: false, control: 0, at: 3, length: 3 },
      { type: "save" },
    ],
    true,
  ],
  [
    [0, 4],
    [
      { type: "strike", isSuggested: false, control: 1, at: 0, length: 2 },
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: false, control: 0, at: 2, length: 4 },
      { type: "type", isSuggested: false, control: 0, at: 0, text: "Q" },
    ],
    true,
  ],
  [
    [3, 0],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 4 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
      { type: "paste", isSuggested: true, control: 1, at: 4, text: "Q" },
      { type: "strike", isSuggested: true, control: 1, at: 1, length: 4 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
    ],
    true,
  ],
  [
    [0, 1],
    [
      { type: "strike", isSuggested: true, control: 1, at: 0, length: 5 },
      { type: "paste", isSuggested: false, control: 1, at: 2, text: "Q" },
      { type: "reject", change: 0 },
      { type: "accept", change: 0 },
      { type: "accept", change: 0 },
    ],
    false,
  ],
  [
    [0, 1],
    [
      { type: "strike", isSuggested: true, control: 0, at: 1, length: 4 },
      { type: "type", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "accept", change: 0 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
      { type: "reject", change: 0 },
    ],
    false,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
      { type: "type", isSuggested: false, control: 0, at: 1, text: "Q" },
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 3, length: 3 },
    ],
    false,
  ],
  [
    [0, 2],
    [
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 3, length: 3 },
      { type: "paste", isSuggested: false, control: 0, at: 0, text: "Q" },
    ],
    false,
  ],
  [
    [0, 4],
    [
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 4 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 4 },
    ],
    false,
  ],
  [
    [0, 4],
    [
      { type: "paste", isSuggested: true, control: 0, at: 2, text: "Q" },
      { type: "paste", isSuggested: false, control: 0, at: 4, text: "Q" },
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 4 },
      { type: "reject", change: 0 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 4 },
    ],
    true,
  ],
  [
    [0, 4],
    [
      { type: "strike", isSuggested: true, control: 0, at: 1, length: 4 },
      { type: "type", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "reject", change: 0 },
      { type: "reject", change: 0 },
    ],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 5 },
      { type: "type", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "reject", change: 3 },
      { type: "strike", isSuggested: false, control: 0, at: 1, length: 3 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 4 },
    ],
    false,
  ],
  [
    [0, 2],
    [
      { type: "paste", isSuggested: true, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: true, control: 0, at: 1, length: 5 },
      { type: "accept", change: 0 },
      { type: "paste", isSuggested: false, control: 0, at: 0, text: "Q" },
    ],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 2 },
      { type: "paste", isSuggested: false, control: 0, at: 1, text: "Q" },
      { type: "accept", change: 0 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 4 },
    ],
    false,
  ],
  // Pieces one strike joins again.
  [
    [0, 3],
    [
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 1 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 2 },
      { type: "paste", isSuggested: true, control: 0, at: 2, text: "Q" },
      { type: "accept", change: 0 },
      { type: "strike", isSuggested: true, control: 0, at: 0, length: 4 },
    ],
    false,
  ],
  [
    [0, 1],
    [
      { type: "paste", isSuggested: true, control: 0, at: 2, text: "Q" },
      { type: "paste", isSuggested: true, control: 0, at: 4, text: "Z" },
      { type: "strike", isSuggested: true, control: 0, at: 1, length: 3 },
      { type: "reject", change: 0 },
      { type: "accept", change: 0 },
    ],
    false,
  ],
];
const REJECTED_EXAMPLES: [PlaceIndex[], Step[], number[], boolean][] = [
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 1, length: 1 },
      { type: "paste", isSuggested: false, control: 0, at: 0, text: "Q" },
      { type: "paste", isSuggested: false, control: 0, at: 3, text: "Q" },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 3 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 3 },
    ],
    [],
    true,
  ],
  [
    [0, 4],
    [
      { type: "paste", isSuggested: true, control: 0, at: 2, text: "Q" },
      { type: "type", isSuggested: true, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: true, control: 0, at: 4, length: 3 },
      { type: "paste", isSuggested: true, control: 0, at: 5, text: "Q" },
    ],
    [1, 4, 3],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 1, length: 4 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
      { type: "paste", isSuggested: false, control: 1, at: 2, text: "Q" },
    ],
    [],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 1, length: 4 },
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "reject", change: 0 },
      { type: "paste", isSuggested: false, control: 1, at: 0, text: "Q" },
      { type: "paste", isSuggested: false, control: 0, at: 0, text: "Q" },
    ],
    [0, 0, 4],
    true,
  ],
  [
    [2, 0],
    [
      { type: "paste", isSuggested: false, control: 1, at: 0, text: "Q" },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 4 },
      { type: "strike", isSuggested: false, control: 0, at: 1, length: 4 },
      { type: "paste", isSuggested: false, control: 1, at: 5, text: "Q" },
      { type: "accept", change: 0 },
    ],
    [],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 5 },
      { type: "paste", isSuggested: false, control: 1, at: 2, text: "Q" },
      { type: "type", isSuggested: false, control: 0, at: 0, text: "Q" },
    ],
    [],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 5 },
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 1 },
      { type: "accept", change: 3 },
    ],
    [],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 1, length: 2 },
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 5 },
      { type: "reject", change: 1 },
      { type: "paste", isSuggested: false, control: 0, at: 3, text: "Q" },
      { type: "type", isSuggested: false, control: 0, at: 0, text: "Q" },
    ],
    [1, 2],
    true,
  ],
  [
    [0, 3],
    [
      { type: "strike", isSuggested: false, control: 0, at: 0, length: 5 },
      { type: "type", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "reject", change: 0 },
      { type: "strike", isSuggested: false, control: 0, at: 1, length: 1 },
      { type: "save" },
    ],
    [4, 3],
    true,
  ],
  [
    [0, 4],
    [
      { type: "paste", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "type", isSuggested: false, control: 0, at: 2, text: "Q" },
      { type: "strike", isSuggested: false, control: 0, at: 4, length: 3 },
      { type: "paste", isSuggested: false, control: 0, at: 5, text: "Q" },
    ],
    [1, 1, 3],
    false,
  ],
];

test("controls on one value hold what was edited last after any suggestions and decisions", async () => {
  await assertProperty(
    fc.property(
      fc.uniqueArray(fc.constantFrom(...PLACE_INDEXES), {
        minLength: 2,
        maxLength: 3,
      }),
      fc.array(stepArb, { minLength: 2, maxLength: 8 }),
      fc.boolean(),
      async (places, steps, hasIds) => {
        for (const end of ["reject", "accept"] as const)
          await checkSteps(places, steps, { hasIds, end });
      },
    ),
    {
      id: "controls on one value hold what was edited last after any suggestions and decisions",
      numRuns: 150,
      examples: LAST_EDIT_EXAMPLES,
    },
  );
});

test("suggestions all rejected leave the value and every control on it as they were", async () => {
  await assertProperty(
    fc.property(
      fc.uniqueArray(fc.constantFrom(...PLACE_INDEXES), {
        minLength: 2,
        maxLength: 3,
      }),
      fc.array(stepArb, { minLength: 2, maxLength: 8 }),
      fc.array(fc.nat(5), { maxLength: 4 }),
      fc.boolean(),
      (places, steps, rejects, hasIds) =>
        checkSteps(places, steps, { rejects, hasIds }),
    ),
    {
      id: "suggestions all rejected leave the value and every control on it as they were",
      numRuns: 150,
      examples: REJECTED_EXAMPLES,
    },
  );
});

import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  type CanonicalSession,
  createCanonicalSession,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { getCanonicalCommandIntents } from "../prosemirror/canonicalCommands";
import { schema, singletonManager } from "../prosemirror/schema";
import type { SectionBreakType } from "../prosemirror/sectionCarrier";
import { CANONICAL_RULE } from "../types/canonicalCapabilities";
import type { Document, SectionProperties } from "../types/document";
import { readModel } from "../types/documentModel";
import { createEmptyDocument } from "../utils/createDocument";
import { prepareCanonicalCommands } from "./canonicalStructure";

setDefaultTimeout(propertyTestTimeout(60_000));

const AUTHOR = "Reviewer";
const SUGGESTING = { type: "suggesting", author: AUTHOR } as const;
const EDITING = { type: "editing" } as const;

const documentOf = (
  sections: readonly (SectionProperties | undefined)[],
): Document => {
  const document = createEmptyDocument();
  document.package.document.content = sections.map(
    (sectionProperties, index) => ({
      type: "paragraph",
      paraId: (0x51000000 + index).toString(16).toUpperCase(),
      ...(sectionProperties === undefined ? {} : { sectionProperties }),
      content: [
        { type: "run", content: [{ type: "text", text: `Text ${index}` }] },
      ],
    }),
  );
  return document;
};

const openPackage = async (docx: ArrayBuffer) =>
  createCanonicalSession(
    await parseDocx((await prepareCanonicalDocxInput(docx)).unwrap(), {
      preloadFonts: false,
      detectVariables: false,
    }),
  ).unwrap();

const open = async (document: Document) =>
  openPackage(await createDocx(document));

const stateOf = (session: CanonicalSession) =>
  EditorState.create({ schema, doc: session.projection.doc });

/** A cursor or selection from inside paragraph `from` to inside `to`. */
const selectParagraphs = (state: EditorState, from: number, to: number) => {
  const inside: number[] = [];
  state.doc.forEach((node, offset) => {
    if (node.type.name === "paragraph") inside.push(offset + 2);
  });
  return state.apply(
    state.tr.setSelection(
      TextSelection.create(
        state.doc,
        inside[from] ?? panic("No such paragraph."),
        inside[to] ?? panic("No such paragraph."),
      ),
    ),
  );
};

type SectionCommand = {
  from: number;
  to: number;
  breakType: SectionBreakType | null;
};

const prepare = (
  session: CanonicalSession,
  state: EditorState,
  breakType: SectionBreakType | null,
) => {
  const command =
    breakType === null
      ? singletonManager.requireCommand("removeSectionBreak")()
      : singletonManager.requireCommand("insertSectionBreak")(breakType);
  return prepareCanonicalCommands(
    session,
    state,
    getCanonicalCommandIntents(command, state) ??
      panic("Missing section descriptor."),
  );
};

const run = (
  session: CanonicalSession,
  { from, to, breakType }: SectionCommand,
) => {
  const prepared = prepare(
    session,
    selectParagraphs(stateOf(session), from, to),
    breakType,
  );
  // Setting a break to the type it has changes nothing.
  if (prepared.isErr()) {
    expect(prepared.error.reason).toBe("noChange");
    return;
  }
  expect(prepared.value.publish().isOk()).toBe(true);
};

const contentOf = (session: CanonicalSession) =>
  readModel(session.document).package.document;

/**
 * What the document states. A paragraph read from a package also holds a
 * handle to its source `w:pPr`, which a clone leaves behind.
 */
const statedContentOf = (session: CanonicalSession) =>
  structuredClone(contentOf(session));

const sectionsOf = (session: CanonicalSession) =>
  contentOf(session).content.map((block) =>
    block.type === "paragraph" ? block.sectionProperties : undefined,
  );

const pendingIds = (session: CanonicalSession) =>
  sectionsOf(session).flatMap((section) =>
    (section?.propertyChanges ?? []).map(({ info }) => info.id),
  );

const resolveAll = (
  session: CanonicalSession,
  resolution: "accept" | "reject",
) => {
  const revisionIds = pendingIds(session);
  if (revisionIds.length === 0) return;
  const commit = session
    .prepareResolve(stateOf(session), { revisionIds, resolution })
    .unwrap();
  expect(commit.publish().isOk()).toBe(true);
};

const reopen = async (session: CanonicalSession) => {
  const { buffer } = await serializeCanonicalSave({
    snapshot: session.captureSaveSnapshot(),
    featureFlags: { selectiveSave: true },
  });
  return openPackage(buffer);
};

const breakTypeArbitrary = fc.constantFrom<SectionBreakType[]>(
  "nextPage",
  "continuous",
  "evenPage",
  "oddPage",
);

/** No section, or one that states something. */
const sectionArbitrary = fc.option(
  fc
    .record(
      {
        sectionStart: breakTypeArbitrary,
        pageWidth: fc.constantFrom(11906, 12240),
        titlePg: fc.constant(true),
      },
      { requiredKeys: [] },
    )
    .filter((properties) => Object.keys(properties).length > 0),
  { nil: undefined },
);

const scenarioArbitrary = fc
  .array(sectionArbitrary, { minLength: 2, maxLength: 5 })
  .chain((sections) => {
    const paragraph = fc.nat({ max: sections.length - 1 });
    return fc.record({
      sections: fc.constant(sections),
      commands: fc.array(
        fc
          .tuple(paragraph, paragraph, breakTypeArbitrary)
          .map(([first, second, breakType]) => ({
            from: Math.min(first, second),
            to: Math.max(first, second),
            breakType,
          })),
        { minLength: 1, maxLength: 4 },
      ),
    });
  });

test("suggested section breaks accept to the edited document and reject to the original, before and after a save", async () => {
  await assertProperty(
    fc.asyncProperty(scenarioArbitrary, async ({ sections, commands }) => {
      const source = documentOf(sections);
      const suggest = async () => {
        const session = await open(source);
        session.setMode(SUGGESTING);
        for (const command of commands) run(session, command);
        return session;
      };
      const original = contentOf(await open(source));
      const edited = await open(source);
      for (const command of commands) run(edited, command);

      const suggested = await suggest();
      const ids = pendingIds(suggested);
      expect(new Set(ids).size).toBe(ids.length);
      for (const [index, section] of sectionsOf(suggested).entries()) {
        const changes = section?.propertyChanges ?? [];
        expect(changes.length).toBeLessThanOrEqual(1);
        for (const { info } of changes) expect(info.author).toBe(AUTHOR);
        // A section that differs from the original always says so.
        const { propertyChanges: _changes, ...live } = section ?? {};
        const first = original.content[index];
        const before =
          first?.type === "paragraph" ? first.sectionProperties : undefined;
        expect(changes.length === 0).toBe(
          Bun.deepEquals(section === undefined ? undefined : live, before),
        );
      }

      for (const decision of ["accept", "reject"] as const) {
        const resolved = decision === "accept" ? edited : await open(source);
        const session = await suggest();
        const saved = await reopen(session);
        resolveAll(session, decision);
        expect(contentOf(session)).toEqual(contentOf(resolved));
        resolveAll(saved, decision);
        const expected = statedContentOf(await reopen(resolved));
        expect(statedContentOf(saved)).toEqual(expected);
        // Nor does the settled change come back with the next save.
        expect(statedContentOf(await reopen(saved))).toEqual(expected);
      }

      while (suggested.canUndo)
        expect(
          suggested.prepareUndo(stateOf(suggested)).unwrap().publish().isOk(),
        ).toBe(true);
      expect(contentOf(suggested)).toEqual(original);
    }),
    { id: "core:suggested-section-breaks", numRuns: 25 },
  );
});

test("each suggested break of a selection is its own decision", async () => {
  const session = await open(documentOf([undefined, undefined, undefined]));
  session.setMode(SUGGESTING);
  run(session, { from: 0, to: 1, breakType: "nextPage" });
  const [first] = pendingIds(session);
  const commit = session
    .prepareResolve(stateOf(session), {
      revisionIds: [first ?? panic("No pending break.")],
      resolution: "reject",
    })
    .unwrap();
  expect(commit.publish().isOk()).toBe(true);
  expect(sectionsOf(session).map((section) => section?.sectionStart)).toEqual([
    undefined,
    "nextPage",
    undefined,
  ]);
  expect(pendingIds(session)).toHaveLength(1);
});

test("removing one's own suggested break takes it back", async () => {
  const session = await open(documentOf([undefined, undefined]));
  const original = contentOf(session);
  session.setMode(SUGGESTING);
  run(session, { from: 0, to: 0, breakType: "nextPage" });
  run(session, { from: 0, to: 0, breakType: null });
  expect(contentOf(session)).toEqual(original);
});

const otherAuthorsBreak = (
  previous?: SectionProperties,
): SectionProperties => ({
  sectionStart: "nextPage",
  propertyChanges: [
    {
      type: "sectionPropertyChange",
      info: { id: 7, author: "Colleague", date: "2026-11-20T00:00:00Z" },
      ...(previous === undefined
        ? { previousReferences: {} }
        : { previousProperties: previous }),
    },
  ],
});

for (const [name, section, breakType] of [
  ["removing a break", { sectionStart: "nextPage" }, null],
  ["removing another author's suggested break", otherAuthorsBreak(), null],
  [
    "changing another author's suggested break",
    otherAuthorsBreak(),
    "continuous",
  ],
  [
    "changing a break another author changed",
    otherAuthorsBreak({ sectionStart: "oddPage" }),
    "continuous",
  ],
  ["changing a break that states nothing", {}, "continuous"],
] as const)
  test(`${name} is refused in suggesting mode and applies in editing mode`, async () => {
    // The first paragraph alone could take the change: none is applied.
    const session = await open(documentOf([undefined, section, undefined]));
    const original = session.document;
    session.setMode(SUGGESTING);
    const refused = prepare(
      session,
      selectParagraphs(stateOf(session), 0, 1),
      breakType,
    );
    expect(refused.isErr() && refused.error.ground).toEqual({
      rule: CANONICAL_RULE.revisionContentShape,
    });
    expect(session.document).toBe(original);
    session.setMode(EDITING);
    expect(
      prepare(
        session,
        selectParagraphs(stateOf(session), 0, 1),
        breakType,
      ).isOk(),
    ).toBe(true);
  });

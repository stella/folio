import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  finalizeParagraphFormatting,
  paragraphNumberingReference,
} from "@stll/docx-core/model";
import {
  paragraphIdsIn,
  paragraphLogicalText,
  type TextPosition,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { projectCanonicalInline } from "../canonical/canonicalInlineProjection";
import {
  type CanonicalCommit,
  type CanonicalSession,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import {
  assignDocumentParagraphPropertySourceContract,
  assignParagraphPropertySource,
  cloneDocumentWithParagraphPropertySources,
  getParagraphPropertySource,
  getParagraphPropertySourceToken,
} from "../docx/paragraphPropertySource";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { expectParagraphAttrs } from "../prosemirror/attrs";
import {
  applyListPreset,
  getCanonicalCommandIntents,
} from "../prosemirror/canonicalCommands";
import { collectPairedBookmarkIds } from "../prosemirror/conversion/toProseDoc";
import { directionToAuthoredBidi } from "../prosemirror/paragraphDirection";
import { schema, singletonManager } from "../prosemirror/schema";
import type { BlockContent, Document } from "../types/document";
import {
  TAB_LEADER_VALUES,
  TAB_STOP_ALIGNMENT_VALUES,
} from "../types/documentEnumValues";
import { type DeepReadonly, readModel } from "../types/documentModel";
import {
  prepareCanonicalAutoformat,
  prepareCanonicalCommands,
} from "./canonicalStructure";

setDefaultTimeout(propertyTestTimeout(240_000));

const seed = (): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "12345678",
          content: [
            { type: "run", content: [{ type: "text", text: "ab😀cd" }] },
          ],
        },
        {
          type: "paragraph",
          paraId: "00000001",
          content: [{ type: "run", content: [{ type: "text", text: "EF" }] }],
        },
      ],
    },
  },
});

const paragraphs = (session: CanonicalSession) =>
  readModel(session.document).package.document.content.map((paragraph) => {
    if (paragraph.type !== "paragraph" || paragraph.paraId === undefined)
      return panic("Canonical test lost a paragraph identity.");
    return paragraph;
  });
const texts = (session: CanonicalSession) =>
  paragraphs(session).map(paragraphLogicalText);
const accept = (
  session: CanonicalSession,
  state: EditorState,
  commit: CanonicalCommit,
) => {
  const applied = publishCanonicalProjection({
    session,
    state,
    commit,
  }).unwrap();
  expect(applied.state.doc.eq(session.projection.doc)).toBe(true);
  const identities = paragraphs(session).map(({ paraId }) => paraId);
  expect(new Set(identities).size).toBe(identities.length);
  const sourceTokens = paragraphs(session).flatMap((paragraph) => {
    const token = getParagraphPropertySourceToken(paragraph);
    return token === undefined ? [] : [token];
  });
  expect(new Set(sourceTokens).size).toBe(sourceTokens.length);
  const pairedBookmarkIds = collectPairedBookmarkIds(paragraphs(session));
  for (const paragraph of paragraphs(session)) {
    const address =
      session.projection.paragraph(paragraph.paraId ?? "") ??
      panic("Projection lost a paragraph.");
    const projected = projectCanonicalInline({
      source: paragraph,
      paragraph: address.node,
      pairedBookmarkIds,
    }).unwrap();
    expect(projected.text).toBe(paragraphLogicalText(paragraph));
  }
  return applied.state;
};
const select = (state: EditorState, from: number, to = from) =>
  state.apply(state.tr.setSelection(TextSelection.create(state.doc, from, to)));
/** Types the trigger space at the caret, as the editor commits it first. */
const typeTrigger = (session: CanonicalSession, state: EditorState) => {
  const typed = {
    from: state.selection.head,
    to: state.selection.head,
    text: " ",
  };
  const next = accept(
    session,
    state,
    session.prepareReplace(state, { ...typed, semantic: "typing" }).unwrap(),
  );
  return { state: next, typed };
};

test.each([
  ["toggle bullet", { type: "toggleList", kind: "bullet" } as const],
  ["toggle numbered", { type: "toggleList", kind: "decimal" } as const],
  ["restart numbering", { type: "restartNumbering", start: 4 } as const],
  ["continue numbering", { type: "continueNumbering" } as const],
])(
  "%s stays inside a table-cell block container with exact undo",
  (_name, command) => {
    const document = fromMarkdown(
      "1. Before\n\n| Head |\n|---|\n| Target |\n\n1. After",
    );
    const table = document.package.document.content.at(1);
    if (table?.type !== "table") return panic("Expected the table fixture.");
    const cell = table.rows.at(1)?.cells.at(0);
    const target = cell?.content.at(0);
    if (cell === undefined || target?.type !== "paragraph")
      return panic("Expected the target cell paragraph.");
    const preceding = structuredClone(target);
    preceding.content = [
      { type: "run", content: [{ type: "text", text: "Cell list" }] },
    ];
    preceding.formatting = {
      numPr: paragraphNumberingReference({
        numId: command.type === "toggleList" ? 2 : 1,
        ilvl: 0,
      }),
    };
    // The canonical model has no empty formatting: an unformatted paragraph omits it.
    if (command.type === "toggleList")
      Reflect.deleteProperty(target, "formatting");
    else
      target.formatting = {
        numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
      };
    cell.content = [preceding, target];
    let paragraphId = 1;
    for (const block of document.package.document.content) {
      if (block.type === "paragraph")
        block.paraId = (paragraphId++).toString(16).padStart(8, "0");
      if (block.type !== "table") continue;
      for (const row of block.rows)
        for (const tableCell of row.cells)
          for (const paragraph of tableCell.content)
            if (paragraph.type === "paragraph")
              paragraph.paraId = (paragraphId++).toString(16).padStart(8, "0");
    }

    const session = createCanonicalSession(document).unwrap();
    let state = EditorState.create({ schema, doc: session.projection.doc });
    let targetPosition: number | undefined;
    state.doc.descendants((node, position) => {
      if (node.type.name === "paragraph" && node.textContent === "Target")
        targetPosition = position;
    });
    if (targetPosition === undefined)
      return panic("Projection lost the target cell paragraph.");
    state = select(state, targetPosition + 1);
    const before = session.document;
    const bodyBefore = [
      before.package.document.content.at(0),
      before.package.document.content.at(2),
    ];
    state = publishCanonicalProjection({
      session,
      state,
      commit: prepareCanonicalCommands(session, state, [command]).unwrap(),
    }).unwrap().state;
    // Numbering continues through the table's cells, so the list paragraph
    // after the table may count on; nothing else of the body changes.
    const withoutMarker = (block: DeepReadonly<BlockContent> | undefined) =>
      block?.type === "paragraph" && block.listRendering !== undefined
        ? { ...block, listRendering: { ...block.listRendering, marker: "" } }
        : block;
    expect(
      [
        session.document.package.document.content.at(0),
        session.document.package.document.content.at(2),
      ].map(withoutMarker),
    ).toStrictEqual(bodyBefore.map(withoutMarker));
    const changedTable = session.document.package.document.content.at(1);
    const changed =
      changedTable?.type === "table"
        ? changedTable.rows.at(1)?.cells.at(0)?.content.at(1)
        : undefined;
    expect(changed).not.toStrictEqual(target);
    if (command.type === "toggleList" && command.kind === "decimal")
      expect(
        changed?.type === "paragraph" ? changed.formatting?.numPr : undefined,
      ).toEqual(paragraphNumberingReference({ numId: 2, ilvl: 0 }));
    state = publishCanonicalProjection({
      session,
      state,
      commit: session.prepareUndo(state).unwrap(),
    }).unwrap().state;
    expect(session.document).toStrictEqual(before);
    expect(session.canUndo).toBe(false);
  },
);

const kinds = [
  "split",
  "join",
  "run",
  "paragraph",
  "atom",
  "list",
  "input",
] as const;
const inputArbitrary = fc.record({
  kind: fc.constantFrom(...kinds),
  offset: fc.nat(1000),
  reverse: fc.boolean(),
  bold: fc.boolean(),
});

test("section and note command batches have exact canonical inverses", () => {
  const document = seed();
  const session = createCanonicalSession(document).unwrap();
  let state = EditorState.create({ schema, doc: session.projection.doc });
  state = select(state, 3);
  const original = session.document;

  const sectionCommand =
    singletonManager.requireCommand("insertSectionBreak")("continuous");
  const sectionIntents =
    getCanonicalCommandIntents(sectionCommand, state) ??
    panic("Missing section descriptor.");
  state = accept(
    session,
    state,
    prepareCanonicalCommands(session, state, sectionIntents).unwrap(),
  );
  expect(paragraphs(session).at(0)?.sectionProperties?.sectionStart).toBe(
    "continuous",
  );
  state = accept(session, state, session.prepareUndo(state).unwrap());
  expect(session.document).toStrictEqual(original);

  const content = [
    {
      type: "paragraph" as const,
      content: [
        {
          type: "run" as const,
          content: [{ type: "text" as const, text: "A note." }],
        },
      ],
    },
  ];
  const noteCommand = singletonManager.requireCommand("insertFootnote")(
    1,
    content,
  );
  const noteIntents =
    getCanonicalCommandIntents(noteCommand, state) ??
    panic("Missing note descriptor.");
  state = accept(
    session,
    state,
    prepareCanonicalCommands(session, state, noteIntents).unwrap(),
  );
  expect(session.document.package.footnotes?.at(0)?.content).toHaveLength(1);
  expect(state.doc.textContent).toContain("1");
  state = accept(session, state, session.prepareUndo(state).unwrap());
  expect(session.document).toStrictEqual(original);
});

test("section break commands apply to every selected paragraph in both editor modes", () => {
  for (const mode of [
    { type: "editing" },
    { type: "suggesting", author: "Reviewer" },
  ] as const) {
    const session = createCanonicalSession(seed()).unwrap();
    session.setMode(mode);
    let state = EditorState.create({ schema, doc: session.projection.doc });
    state = select(state, 2, state.doc.content.size - 2);
    const original = session.document;
    const command =
      singletonManager.requireCommand("insertSectionBreak")("nextPage");
    const intents =
      getCanonicalCommandIntents(command, state) ??
      panic("Missing section descriptor.");
    state = accept(
      session,
      state,
      prepareCanonicalCommands(session, state, intents).unwrap(),
    );
    expect(
      paragraphs(session).map(
        ({ sectionProperties }) => sectionProperties?.sectionStart,
      ),
    ).toEqual(["nextPage", "nextPage"]);
    // A suggestion is recorded on each break; a direct edit records none.
    expect(
      paragraphs(session).map(({ sectionProperties }) =>
        sectionProperties?.propertyChanges?.map(({ info }) => info.author),
      ),
    ).toEqual(
      mode.type === "suggesting"
        ? [[mode.author], [mode.author]]
        : [undefined, undefined],
    );
    state = accept(session, state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(original);
  }
});

test("note commands insert after selected text in both editor modes with exact undo", () => {
  for (const mode of [
    { type: "editing" },
    { type: "suggesting", author: "Reviewer" },
  ] as const) {
    for (const commandName of ["insertFootnote", "insertEndnote"] as const) {
      const session = createCanonicalSession(seed()).unwrap();
      session.setMode(mode);
      let state = select(
        EditorState.create({ schema, doc: session.projection.doc }),
        2,
        3,
      );
      const original = session.document;
      const originalDoc = state.doc;
      const command = singletonManager.requireCommand(commandName)(1, [
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "A note." }] },
          ],
        },
      ]);
      const intents =
        getCanonicalCommandIntents(command, state) ??
        panic("Missing note insertion descriptor.");

      state = accept(
        session,
        state,
        prepareCanonicalCommands(session, state, intents).unwrap(),
      );

      expect(state.doc.textContent).toBe("ab1😀cdEF");
      expect(state.selection.empty).toBe(true);
      expect(state.selection.from).toBe(4);
      if (mode.type === "suggesting") {
        expect(
          JSON.stringify(session.document.package.document.content),
        ).toContain('"author":"Reviewer"');
      }

      state = accept(session, state, session.prepareUndo(state).unwrap());
      expect(session.document).toStrictEqual(original);
      expect(state.doc.eq(originalDoc)).toBe(true);
      expect(state.selection.toJSON()).toEqual({
        type: "text",
        anchor: 2,
        head: 3,
      });
    }
  }
});

test("a note batch across paragraphs leaves the caret after its own paragraph's reference", () => {
  const session = createCanonicalSession(seed()).unwrap();
  let state = select(
    EditorState.create({ schema, doc: session.projection.doc }),
    3,
  );
  const content = [
    {
      type: "paragraph" as const,
      content: [
        {
          type: "run" as const,
          content: [{ type: "text" as const, text: "A note." }],
        },
      ],
    },
  ];
  // The caret sits after "ab"; the second note goes after "E" in the next paragraph.
  const intents = [
    ...(getCanonicalCommandIntents(
      singletonManager.requireCommand("insertFootnote")(1, content),
      state,
    ) ?? panic("Missing note descriptor.")),
    ...(getCanonicalCommandIntents(
      singletonManager.requireCommand("insertEndnote")(1, content),
      select(state, 10),
    ) ?? panic("Missing note descriptor.")),
  ];

  state = accept(
    session,
    state,
    prepareCanonicalCommands(session, state, intents).unwrap(),
  );
  expect(session.document.package.footnotes).toHaveLength(1);
  expect(session.document.package.endnotes).toHaveLength(1);
  expect(state.selection.toJSON()).toEqual({
    type: "text",
    anchor: 4,
    head: 4,
  });

  state = accept(session, state, session.prepareUndo(state).unwrap());
  state = accept(session, state, session.prepareRedo(state).unwrap());
  expect(state.selection.toJSON()).toEqual({
    type: "text",
    anchor: 4,
    head: 4,
  });
});

test("note-reference descriptors delete beside a caret or across a range with exact undo", () => {
  for (const mode of [
    { type: "editing" },
    { type: "suggesting", author: "Reviewer" },
  ] as const) {
    for (const selection of ["before", "after", "range"] as const) {
      const session = createCanonicalSession(seed()).unwrap();
      let state = select(
        EditorState.create({ schema, doc: session.projection.doc }),
        3,
      );
      const insert = singletonManager.requireCommand("insertFootnote")(1, [
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "A note." }] },
          ],
        },
      ]);
      const insertIntents =
        getCanonicalCommandIntents(insert, state) ??
        panic("Missing note insertion descriptor.");
      state = accept(
        session,
        state,
        prepareCanonicalCommands(session, state, insertIntents).unwrap(),
      );
      const inserted = session.document;
      session.setMode(mode);
      let referenceFrom: number | undefined;
      state.doc.descendants((node, position) => {
        if (node.marks.some((mark) => mark.type.name === "footnoteRef"))
          referenceFrom = position;
      });
      if (referenceFrom === undefined)
        panic("Inserted note has no projected reference.");
      if (selection === "before") state = select(state, referenceFrom);
      else if (selection === "after") state = select(state, referenceFrom + 1);
      else state = select(state, referenceFrom, referenceFrom + 1);
      const remove = singletonManager.requireCommand("deleteNoteRef")();
      const removeIntents =
        getCanonicalCommandIntents(remove, state) ??
        panic("Missing note deletion descriptor.");
      state = accept(
        session,
        state,
        prepareCanonicalCommands(session, state, removeIntents).unwrap(),
      );
      if (mode.type === "suggesting") {
        expect(session.document.package.footnotes).toStrictEqual(
          inserted.package.footnotes,
        );
        expect(
          JSON.stringify(session.document.package.document.content),
        ).toContain('"author":"Reviewer"');
      }
      state = accept(session, state, session.prepareUndo(state).unwrap());
      expect(session.document).toStrictEqual(inserted);
    }
  }
});

test("list-level commands preserve plain paragraphs and refuse all-plain selections without history", async () => {
  const law = (counts: { cases: number }) =>
    fc.property(
      fc.record({
        indent: fc.integer({ min: 1, max: 4000 }),
        level: fc.integer({ min: 1, max: 7 }),
        reverse: fc.boolean(),
      }),
      ({ indent: generatedIndent, level, reverse }) => {
        counts.cases += 1;
        for (const indent of [undefined, 0, generatedIndent]) {
          for (const direction of ["increase", "decrease"] as const) {
            for (const kind of ["plain", "mixed"] as const) {
              const document = seed();
              for (const paragraph of document.package.document.content) {
                if (paragraph.type !== "paragraph")
                  panic("Expected paragraph fixture.");
                paragraph.formatting =
                  indent === undefined ? {} : { indentLeft: indent };
              }
              if (kind === "mixed") {
                const builder = createCanonicalSession(document).unwrap();
                let state = EditorState.create({
                  schema,
                  doc: builder.projection.doc,
                });
                const last = builder.projection.doc.child(0).nodeSize + 1;
                state = select(state, last);
                accept(
                  builder,
                  state,
                  prepareCanonicalCommands(builder, state, [
                    { type: "toggleList", kind: "decimal" },
                  ]).unwrap(),
                );
                Object.assign(document, builder.document);
                const list = document.package.document.content.at(1);
                if (
                  list?.type !== "paragraph" ||
                  list.formatting?.numPr?.kind !== "reference"
                )
                  panic("Expected list fixture.");
                list.formatting.numPr.ilvl = level;
              }
              const session = createCanonicalSession(document).unwrap();
              let state = EditorState.create({
                schema,
                doc: session.projection.doc,
              });
              const end = state.doc.content.size - 1;
              state = reverse ? select(state, end, 1) : select(state, 1, end);
              const before = session.document;
              const selection = state.selection.toJSON();
              const prepared = prepareCanonicalCommands(session, state, [
                { type: "changeListLevel", direction },
              ]);
              if (kind === "plain") {
                expect(prepared.isErr()).toBe(true);
                if (prepared.isErr())
                  expect(prepared.error.reason).toBe("noChange");
                expect(session.document).toStrictEqual(before);
                expect(session.version).toBe(0);
                expect(session.canUndo).toBe(false);
                continue;
              }
              state = accept(session, state, prepared.unwrap());
              expect(
                session.document.package.document.content.at(0),
              ).toStrictEqual(before.package.document.content.at(0));
              const list = paragraphs(session).at(1);
              expect(
                list?.formatting?.numPr?.kind === "reference"
                  ? list.formatting.numPr.ilvl
                  : undefined,
              ).toBe(level + (direction === "increase" ? 1 : -1));
              state = accept(
                session,
                state,
                session.prepareUndo(state).unwrap(),
              );
              expect(session.document).toStrictEqual(before);
              expect(state.selection.toJSON()).toEqual(selection);
              expect(session.canUndo).toBe(false);
            }
          }
        }
      },
    );
  await assertProperty(law({ cases: 0 }), {
    id: "list-level commands preserve plain paragraphs and refuse all-plain selections without history",
  });
  // A fixed sample runs the check; each case runs twelve command sequences,
  // and one case is enough.
  const RUNS = 3;
  const counts = { cases: 0 };
  await checkCoverageSample(law(counts), RUNS);
  expect(counts.cases).toBeGreaterThan(0);
});

const autoformatMarkerArbitrary = fc.oneof(
  fc.constantFrom("*", "-").map(
    (marker) =>
      ({
        type: "bullet",
        marker,
      }) as const,
  ),
  fc
    .record({
      start: fc.integer({ min: 1, max: 999 }),
      punctuation: fc.constantFrom(".", ")"),
    })
    .map(
      ({ start, punctuation }) =>
        ({
          type: "numbered",
          marker: `${start}${punctuation}`,
          start,
          punctuation,
        }) as const,
    ),
  fc.integer({ min: 1, max: 6 }).map(
    (level) =>
      ({
        type: "heading",
        marker: "#".repeat(level),
        level,
      }) as const,
  ),
);

describe("canonical structural commands", () => {
  test("generated structural sequences preserve text, identities, projection and exact history selections", async () => {
    await assertProperty(
      fc.property(
        fc.array(inputArbitrary, { minLength: 14, maxLength: 28 }),
        async (generated) => {
          const document = seed();
          assignDocumentParagraphPropertySourceContract(
            document,
            "b".repeat(64),
          );
          const session = createCanonicalSession(document).unwrap();
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          const oracle = ["ab😀cd", "EF"];
          const history: {
            before: Document;
            after: Document;
            preSelection: ReturnType<typeof state.selection.toJSON>;
            postSelection: ReturnType<typeof state.selection.toJSON>;
          }[] = [];
          const outcomes = { applied: 0, noChange: 0 };
          const exercised = new Set<(typeof kinds)[number]>();
          const repeatedSplits = [0, 1].map(
            (offset) =>
              ({
                kind: "split",
                offset,
                reverse: false,
                bold: false,
              }) as const,
          );
          const inputs = [
            ...kinds.map((kind) => ({
              kind,
              offset: 2,
              reverse: false,
              bold: true,
            })),
            ...repeatedSplits,
            ...generated,
          ];
          for (const input of inputs) {
            exercised.add(input.kind);
            const sources = paragraphs(session);
            const index =
              input.kind === "run"
                ? sources.findIndex(
                    (paragraph) => paragraphLogicalText(paragraph).length > 0,
                  )
                : input.offset % sources.length;
            const source = itemAt(sources, index);
            const address =
              session.projection.paragraph(source.paraId ?? "") ??
              panic("Sequence lost its address.");
            const gaps = [0];
            for (const character of address.text)
              gaps.push((gaps.at(-1) ?? 0) + character.length);
            const offset = itemAt(gaps, input.offset % gaps.length);
            state = select(state, address.start + offset);
            let prepare: ReturnType<typeof session.prepareIntent>;
            let expectedCaret: TextPosition | undefined;
            const before = readModel(session.document);
            const previousVersion = session.version;
            const previousUndo = session.canUndo;
            const previousRedo = session.canRedo;
            let preSelection = state.selection.toJSON();
            switch (input.kind) {
              case "split": {
                prepare = session.prepareSplit(state);
                expectedCaret = {
                  story: "main",
                  blockId: source.paraId ?? "",
                  offset: 0,
                };
                const original = itemAt(oracle, index);
                oracle.splice(
                  index,
                  1,
                  original.slice(0, offset),
                  original.slice(offset),
                );
                break;
              }
              case "join": {
                if (sources.length === 1) {
                  prepare = session.prepareJoin(
                    select(state, address.start),
                    "backward",
                  );
                  break;
                }
                const firstIndex = input.offset % (sources.length - 1);
                const first = itemAt(sources, firstIndex);
                const firstAddress =
                  session.projection.paragraph(first.paraId ?? "") ??
                  panic("Missing join address.");
                state = select(
                  state,
                  firstAddress.start + firstAddress.text.length,
                );
                preSelection = state.selection.toJSON();
                prepare = session.prepareJoin(state, "forward");
                expectedCaret = {
                  story: "main",
                  blockId: sources.at(firstIndex + 1)?.paraId ?? "",
                  offset: firstAddress.text.length,
                };
                oracle.splice(
                  firstIndex,
                  2,
                  (oracle.at(firstIndex) ?? "") +
                    (oracle.at(firstIndex + 1) ?? ""),
                );
                break;
              }
              case "run": {
                const from = address.start;
                const to = from + address.text.length;
                state = select(
                  state,
                  input.reverse ? to : from,
                  input.reverse ? from : to,
                );
                preSelection = state.selection.toJSON();
                prepare = prepareCanonicalCommands(session, state, [
                  { type: "formatRun", from, to, patch: { bold: input.bold } },
                ]);
                break;
              }
              case "paragraph":
                prepare = prepareCanonicalCommands(session, state, [
                  {
                    type: "formatParagraph",
                    at: state.selection.head,
                    patch: { alignment: input.reverse ? "right" : "center" },
                  },
                ]);
                break;
              case "atom": {
                const at = session.projection
                  .addressAt(state.selection.head)
                  .unwrap();
                expectedCaret = { ...at, offset: at.offset + 1 };
                const atom = (() => {
                  if (input.offset % 3 === 0)
                    return { type: "break", breakType: "page" } as const;
                  if (input.reverse)
                    return {
                      type: "break",
                      breakType: "textWrapping",
                    } as const;
                  return { type: "tab" } as const;
                })();
                prepare = session.prepareIntent(state, {
                  type: "insertAtom",
                  from: at,
                  to: at,
                  atom,
                });
                const original = itemAt(oracle, index);
                oracle[index] =
                  original.slice(0, offset) + "\uFFFC" + original.slice(offset);
                break;
              }
              case "list":
                prepare = prepareCanonicalCommands(session, state, [
                  {
                    type: "toggleList",
                    kind: input.reverse ? "bullet" : "decimal",
                  },
                ]);
                break;
              case "input": {
                expectedCaret = {
                  story: "main",
                  blockId: source.paraId ?? "",
                  offset: offset + 1,
                };
                prepare = session.prepareReplace(state, {
                  from: state.selection.head,
                  to: state.selection.head,
                  text: "é",
                  semantic: "replacement",
                });
                const original = itemAt(oracle, index);
                oracle[index] =
                  original.slice(0, offset) + "é" + original.slice(offset);
                break;
              }
              default: {
                const unreachable: never = input.kind;
                return panic(`Unknown sequence kind ${unreachable}`);
              }
            }
            if (prepare.isErr()) {
              expect(prepare.error.reason).toBe("noChange");
              expect(["run", "paragraph", "join"]).toContain(input.kind);
              if (input.kind === "join") expect(sources.length).toBe(1);
              outcomes.noChange += 1;
              expect(session.document).toStrictEqual(before);
              expect(session.version).toBe(previousVersion);
              expect(session.canUndo).toBe(previousUndo);
              expect(session.canRedo).toBe(previousRedo);
              expect(state.selection.toJSON()).toEqual(preSelection);
              expect(texts(session)).toEqual(oracle);
              continue;
            }
            outcomes.applied += 1;
            state = accept(session, state, prepare.value);
            expect(texts(session)).toEqual(oracle);
            if (expectedCaret !== undefined) {
              const selection = session.projection.selectionAt(state).unwrap();
              expect(selection.anchor.blockId).toBe(expectedCaret.blockId);
              expect(selection.anchor.offset).toBe(expectedCaret.offset);
              expect(selection.head).toEqual(selection.anchor);
            }
            if (
              input.kind === "run" ||
              input.kind === "paragraph" ||
              input.kind === "list"
            )
              expect(state.selection.toJSON()).toEqual(preSelection);
            if (input.kind === "run") {
              const updated = itemAt(paragraphs(session), index);
              expect(
                updated.content.every(
                  (run) =>
                    run.type === "run" && run.formatting?.bold === input.bold,
                ),
              ).toBe(true);
            }
            if (input.kind === "paragraph")
              expect(paragraphs(session).at(index)?.formatting?.alignment).toBe(
                input.reverse ? "right" : "center",
              );
            history.push({
              before,
              after: readModel(session.document),
              preSelection,
              postSelection: state.selection.toJSON(),
            });
          }
          expect(outcomes.applied + outcomes.noChange).toBe(inputs.length);
          expect(outcomes.applied).toBe(history.length);
          expect(outcomes.applied).toBeGreaterThanOrEqual(kinds.length);
          expect([...exercised].sort()).toEqual([...kinds].sort());
          for (const entry of history.toReversed()) {
            state = accept(session, state, session.prepareUndo(state).unwrap());
            expect(session.document).toStrictEqual(entry.before);
            expect(state.selection.toJSON()).toEqual(entry.preSelection);
          }
          expect(session.canUndo).toBe(false);
          for (const entry of history) {
            state = accept(session, state, session.prepareRedo(state).unwrap());
            expect(session.document).toStrictEqual(entry.after);
            expect(state.selection.toJSON()).toEqual(entry.postSelection);
          }
          expect(session.canRedo).toBe(false);
        },
      ),
      {
        numRuns: 24,
        id: "generated structural sequences preserve text, identities, projection and exact history selections",
      },
    );
  });

  test("marker rules atomically remove their marker, apply paragraph meaning and restore exactly what was typed on undo", async () => {
    await assertProperty(
      fc.property(
        autoformatMarkerArbitrary,
        fc.boolean(),
        async (generated, styleAvailable) => {
          const { marker } = generated;
          const document = seed();
          document.package.document.content = [
            {
              type: "paragraph",
              paraId: "12345678",
              content: [
                { type: "run", content: [{ type: "text", text: marker }] },
              ],
            },
          ];
          if (generated.type === "heading" && styleAvailable) {
            document.package.styles = {
              styles: [
                {
                  styleId: `Heading${generated.level}`,
                  type: "paragraph",
                  name: `Heading ${generated.level}`,
                },
              ],
            };
          }
          const session = createCanonicalSession(document).unwrap();
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          state = select(state, marker.length + 1);
          const before = session.document;
          const triggered = typeTrigger(session, state);
          state = triggered.state;
          const typedDocument = session.document;
          const selection = state.selection.toJSON();
          expect(texts(session)).toEqual([`${marker} `]);
          const prepared = prepareCanonicalAutoformat(
            session,
            state,
            triggered.typed,
          );
          if (generated.type === "heading" && !styleAvailable) {
            expect(prepared).toBeUndefined();
            expect(session.document).toStrictEqual(typedDocument);
            expect(state.selection.toJSON()).toEqual(selection);
            return;
          }
          const commit =
            prepared ?? panic("Declared marker was not recognized.");
          state = accept(session, state, commit.unwrap());
          expect(texts(session)).toEqual([""]);
          expect(state.selection.head).toBe(1);
          const paragraph = itemAt(paragraphs(session), 0);
          if (generated.type === "heading")
            expect(paragraph.formatting?.styleId).toBe(
              `Heading${generated.level}`,
            );
          else {
            expect(paragraph.formatting?.numPr?.kind).toBe("reference");
            expect(session.document.package.numbering?.nums.length).toBe(1);
            expect(state.doc.firstChild?.attrs["listNumFmt"]).toBe(
              generated.type === "bullet" ? "bullet" : "decimal",
            );
            if (generated.type === "numbered") {
              const levels =
                session.document.package.numbering?.abstractNums.at(0)?.levels;
              expect(levels?.map(({ start }) => start)).toEqual([
                generated.start,
                ...Array.from({ length: 8 }, () => 1),
              ]);
              expect(levels?.map(({ lvlText }) => lvlText)).toEqual(
                Array.from(
                  { length: 9 },
                  (_, index) => `%${index + 1}${generated.punctuation}`,
                ),
              );
            }
          }
          // Undoing the rule gives back exactly what was typed, the space too.
          state = accept(session, state, session.prepareUndo(state).unwrap());
          expect(session.document).toEqual(typedDocument);
          expect(texts(session)).toEqual([`${marker} `]);
          expect(state.selection.toJSON()).toEqual(selection);
          state = accept(session, state, session.prepareUndo(state).unwrap());
          expect(session.document).toEqual(before);
          expect(session.canUndo).toBe(false);
          state = accept(session, state, session.prepareRedo(state).unwrap());
          state = accept(session, state, session.prepareRedo(state).unwrap());
          expect(texts(session)).toEqual([""]);
        },
      ),
      {
        numRuns: 30,
        id: "marker rules atomically remove their marker, apply paragraph meaning and restore exactly what was typed on undo",
      },
    );
  });

  test.each([
    ["no paragraph refers to it", "unused", 901],
    ["a paragraph refers to it", "used", undefined],
    ["only a paragraph accepting removes refers to it", "outgoing", 901],
  ] as const)(
    "a numbered marker takes the defined instance when %s, as the legacy editor does",
    (_name, use, expected) => {
      const info = { id: 7, author: "Reviewer", date: "2026-01-01T00:00:00Z" };
      const levels = Array.from({ length: 9 }, (_, ilvl) => ({
        ilvl,
        start: 1,
        numFmt: "decimal" as const,
        lvlText: `%${ilvl + 1}.`,
      }));
      const document = seed();
      document.package.numbering = {
        abstractNums: [
          { abstractNumId: 901, multiLevelType: "hybridMultilevel", levels },
        ],
        nums: [{ numId: 901, abstractNumId: 901 }],
      };
      const user = {
        type: "paragraph" as const,
        paraId: "00000002",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 901, ilvl: 0 }),
        },
        ...(use === "outgoing"
          ? { pPrMark: { kind: "del" as const, info: { ...info, id: 8 } } }
          : {}),
        content: [
          use === "outgoing"
            ? {
                type: "deletion" as const,
                info,
                content: [
                  {
                    type: "run" as const,
                    content: [{ type: "text" as const, text: "Gone" }],
                  },
                ],
              }
            : {
                type: "run" as const,
                content: [{ type: "text" as const, text: "Kept" }],
              },
        ],
      };
      document.package.document.content = [
        {
          type: "paragraph",
          paraId: "12345678",
          content: [{ type: "run", content: [{ type: "text", text: "1." }] }],
        },
        { type: "paragraph", paraId: "00000001", content: [] },
        ...(use === "unused" ? [] : [user]),
      ];
      const session = createCanonicalSession(document).unwrap();
      let state = EditorState.create({ schema, doc: session.projection.doc });
      state = select(state, 3);
      const triggered = typeTrigger(session, state);
      state = triggered.state;
      const commit =
        prepareCanonicalAutoformat(session, state, triggered.typed) ??
        panic("Declared marker was not recognized.");
      accept(session, state, commit.unwrap());
      const numPr = paragraphs(session).at(0)?.formatting?.numPr;
      if (numPr?.kind !== "reference") return panic("The marker made no list.");
      if (expected === undefined) {
        expect(numPr.numId).not.toBe(901);
        expect(session.document.package.numbering?.nums.length).toBe(2);
      } else {
        expect(numPr.numId).toBe(expected);
        expect(session.document.package.numbering?.nums.length).toBe(1);
      }
    },
  );

  test("numbered autoformat keeps its start at level zero through every nested level", async () => {
    await assertProperty(
      fc.property(
        fc.record({
          start: fc.integer({ min: 2, max: 999 }),
          punctuation: fc.constantFrom(".", ")"),
        }),
        async ({ start, punctuation }) => {
          const document = seed();
          const marker = `${start}${punctuation}`;
          document.package.document.content = [
            {
              type: "paragraph",
              paraId: "12345678",
              content: [
                { type: "run", content: [{ type: "text", text: marker }] },
              ],
            },
          ];
          const session = createCanonicalSession(document).unwrap();
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          state = select(state, marker.length + 1);
          const history: {
            before: Document;
            after: Document;
            preSelection: ReturnType<typeof state.selection.toJSON>;
            postSelection: ReturnType<typeof state.selection.toJSON>;
          }[] = [];
          const apply = (commit: CanonicalCommit) => {
            const before = cloneDocumentWithParagraphPropertySources(
              session.document,
            );
            const preSelection = state.selection.toJSON();
            state = accept(session, state, commit);
            history.push({
              before,
              after: cloneDocumentWithParagraphPropertySources(
                session.document,
              ),
              preSelection,
              postSelection: state.selection.toJSON(),
            });
          };
          const initial = cloneDocumentWithParagraphPropertySources(
            session.document,
          );
          const initialSelection = state.selection.toJSON();
          const trigger = {
            from: state.selection.head,
            to: state.selection.head,
            text: " ",
          };
          apply(
            session
              .prepareReplace(state, { ...trigger, semantic: "typing" })
              .unwrap(),
          );
          const prepared = prepareCanonicalAutoformat(session, state, trigger);
          apply(
            prepared?.unwrap() ?? panic("Numbered marker was not recognized."),
          );

          const expectedStarts = [start, ...Array.from({ length: 8 }, () => 1)];
          const expectedFormats = Array.from({ length: 9 }, () => "decimal");
          for (let level = 0; level <= 8; level += 1) {
            if (level > 0) {
              apply(
                prepareCanonicalCommands(session, state, [
                  { type: "changeListLevel", direction: "increase" },
                ]).unwrap(),
              );
            }
            const paragraph = itemAt(paragraphs(session), 0);
            const numbering = paragraph.formatting?.numPr;
            expect(
              numbering?.kind === "reference" ? numbering.ilvl : undefined,
            ).toBe(level);
            const attrs =
              state.doc.firstChild?.attrs ??
              panic("Rendered list paragraph disappeared.");
            expect(attrs["listLevelStarts"]).toEqual(
              expectedStarts.slice(0, level + 1),
            );
            expect(attrs["listLevelNumFmts"]).toEqual(
              expectedFormats.slice(0, level + 1),
            );
            expect(attrs["listMarkerTemplate"]).toBe(
              `%${level + 1}${punctuation}`,
            );
          }

          for (const entry of history.toReversed()) {
            state = accept(session, state, session.prepareUndo(state).unwrap());
            expect(session.document).toStrictEqual(entry.before);
            expect(state.selection.toJSON()).toStrictEqual(entry.preSelection);
          }
          expect(session.document).toStrictEqual(initial);
          expect(state.selection.toJSON()).toStrictEqual(initialSelection);
          expect(session.canUndo).toBe(false);
          for (const entry of history) {
            state = accept(session, state, session.prepareRedo(state).unwrap());
            expect(session.document).toStrictEqual(entry.after);
            expect(state.selection.toJSON()).toStrictEqual(entry.postSelection);
          }
        },
      ),
      {
        numRuns: 16,
        id: "numbered autoformat keeps its start at level zero through every nested level",
      },
    );
  });

  test("note-reference digits and inline atoms do not become autoformat markers", async () => {
    await assertProperty(
      fc.property(fc.constantFrom(".", ")"), async (punctuation) => {
        for (const type of ["footnoteRef", "endnoteRef"] as const) {
          for (const id of [1, 12]) {
            for (const atom of ["none", "tab", "break"] as const) {
              const document = seed();
              document.package.document.content = [
                {
                  type: "paragraph",
                  paraId: "12345678",
                  content: [
                    {
                      type: "run",
                      content: [
                        { type, id },
                        ...(atom === "tab" ? [{ type: "tab" as const }] : []),
                        ...(atom === "break"
                          ? [
                              {
                                type: "break" as const,
                                breakType: "page" as const,
                              },
                            ]
                          : []),
                        { type: "text", text: punctuation },
                      ],
                    },
                  ],
                },
              ];
              const session = createCanonicalSession(document).unwrap();
              let state = EditorState.create({
                schema,
                doc: session.projection.doc,
              });
              const address =
                session.projection.paragraph("12345678") ??
                panic("Note paragraph is absent.");
              const logicalEnd = session.projection
                .positionAt({
                  story: session.projection.story,
                  blockId: address.blockId,
                  offset: address.text.length,
                })
                .unwrap();
              expect(
                session.projection.addressAt(logicalEnd).unwrap().offset,
              ).toBe(address.text.length);
              expect(logicalEnd).toBe(
                address.start + address.node.content.size,
              );
              state = select(state, logicalEnd);
              const triggered = typeTrigger(session, state);
              state = triggered.state;
              const before = structuredClone(session.document);
              const selection = state.selection.toJSON();
              const prepared = prepareCanonicalAutoformat(
                session,
                state,
                triggered.typed,
              );
              expect(prepared).toBeUndefined();
              expect(session.document).toStrictEqual(before);
              expect(state.selection.toJSON()).toStrictEqual(selection);
            }
          }
        }
      }),
      {
        numRuns: 4,
        id: "note-reference digits and inline atoms do not become autoformat markers",
      },
    );
  });

  test("generated restart, continue and nesting commands preserve zero starts and exact history", async () => {
    await assertProperty(
      fc.property(
        fc.array(
          fc.record({
            start: fc.integer({ min: 0, max: 30 }),
            depth: fc.integer({ min: 1, max: 3 }),
          }),
          { minLength: 2, maxLength: 5 },
        ),
        async (generated) => {
          const document = seed();
          for (const [
            index,
            paragraph,
          ] of document.package.document.content.entries()) {
            if (paragraph.type === "paragraph")
              assignParagraphPropertySource(
                paragraph,
                `<w:pPr><w:rsidRPr w:val="${index}"/></w:pPr>`,
              );
          }
          assignDocumentParagraphPropertySourceContract(
            document,
            "b".repeat(64),
          );
          const session = createCanonicalSession(document).unwrap();
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          const history: {
            before: Document;
            after: Document;
            preSelection: ReturnType<typeof state.selection.toJSON>;
            postSelection: ReturnType<typeof state.selection.toJSON>;
          }[] = [];
          const apply = (
            commands: Parameters<typeof prepareCanonicalCommands>[2],
          ) => {
            const before = readModel(session.document);
            const preSelection = state.selection.toJSON();
            state = accept(
              session,
              state,
              prepareCanonicalCommands(session, state, commands).unwrap(),
            );
            history.push({
              before,
              after: readModel(session.document),
              preSelection,
              postSelection: state.selection.toJSON(),
            });
            expect(state.selection.toJSON()).toEqual(preSelection);
            expect(texts(session)).toEqual(["ab😀cd", "EF"]);
          };
          state = select(state, 1, state.doc.content.size - 1);
          apply([{ type: "toggleList", kind: "decimal" }]);
          const firstNumbering = paragraphs(session).at(0)?.formatting?.numPr;
          if (firstNumbering?.kind !== "reference")
            return panic("List creation omitted first numbering.");
          const firstId = firstNumbering.numId;
          const exercised = new Set<string>();
          for (const { start, depth } of [
            { start: 0, depth: 2 },
            ...generated,
          ]) {
            const second = itemAt(paragraphs(session), 1);
            const address =
              session.projection.paragraph(second.paraId ?? "") ??
              panic("Numbering sequence lost its address.");
            state = select(state, address.start + 1, address.start);
            const count = session.document.package.numbering?.nums.length ?? 0;
            apply([{ type: "restartNumbering", start }]);
            exercised.add("restartNumbering");
            const restarted = paragraphs(session).at(1)?.formatting?.numPr;
            if (restarted?.kind !== "reference")
              return panic("Restart removed numbering.");
            expect(restarted.numId).not.toBe(firstId);
            expect(session.document.package.numbering?.nums.length).toBe(
              count + 1,
            );
            expect(
              session.document.package.numbering?.nums
                .find(({ numId }) => numId === restarted.numId)
                ?.levelOverrides?.find(({ ilvl }) => ilvl === 0)?.startOverride,
            ).toBe(start);
            expect(state.doc.child(1).attrs["listStartOverride"]).toBe(start);
            for (let level = 1; level <= depth; level += 1) {
              apply([{ type: "changeListLevel", direction: "increase" }]);
              exercised.add("indent");
              const numbered = paragraphs(session).at(1)?.formatting?.numPr;
              expect(
                numbered?.kind === "reference" ? numbered.ilvl : undefined,
              ).toBe(level);
            }
            for (let level = depth - 1; level >= 0; level -= 1) {
              apply([{ type: "changeListLevel", direction: "decrease" }]);
              exercised.add("outdent");
              const numbered = paragraphs(session).at(1)?.formatting?.numPr;
              expect(
                numbered?.kind === "reference" ? numbered.ilvl : undefined,
              ).toBe(level);
            }
            apply([{ type: "continueNumbering" }]);
            exercised.add("continueNumbering");
            const continued = paragraphs(session).at(1)?.formatting?.numPr;
            expect(
              continued?.kind === "reference" ? continued.numId : undefined,
            ).toBe(firstId);
          }
          expect([...exercised].sort()).toEqual([
            "continueNumbering",
            "indent",
            "outdent",
            "restartNumbering",
          ]);
          const saved = await createDocx(readModel(session.document));
          const reopened = await parseDocx(saved, { preloadFonts: false });
          expect(reopened.package.numbering?.nums).toEqual(
            session.document.package.numbering?.nums,
          );
          expect(
            reopened.package.numbering?.nums.some(({ levelOverrides }) =>
              levelOverrides?.some(({ startOverride }) => startOverride === 0),
            ),
          ).toBe(true);
          for (const entry of history.toReversed()) {
            state = accept(session, state, session.prepareUndo(state).unwrap());
            expect(session.document).toStrictEqual(entry.before);
            expect(state.selection.toJSON()).toEqual(entry.preSelection);
          }
          expect(session.canUndo).toBe(false);
          for (const entry of history) {
            state = accept(session, state, session.prepareRedo(state).unwrap());
            expect(session.document).toStrictEqual(entry.after);
            expect(state.selection.toJSON()).toEqual(entry.postSelection);
          }
          expect(session.canRedo).toBe(false);
        },
      ),
      {
        numRuns: 12,
        id: "generated restart, continue and nesting commands preserve zero starts and exact history",
      },
    );
  });

  test("generated cross-paragraph selections format and replace across run boundaries with exact undo", async () => {
    await assertProperty(
      fc.property(
        fc.constantFrom(0, 1, 2, 4, 5),
        fc.integer({ min: 1, max: 2 }),
        fc.boolean(),
        fc.constantFrom("Z", "é", "😀"),
        async (firstOffset, secondOffset, reverse, replacement) => {
          const document = seed();
          const first = document.package.document.content.at(0);
          const second = document.package.document.content.at(1);
          if (first?.type !== "paragraph" || second?.type !== "paragraph")
            return panic("Cross-paragraph fixture lost its paragraphs.");
          first.content = [
            {
              type: "run",
              formatting: { italic: true },
              content: [{ type: "text", text: "ab" }],
            },
            {
              type: "run",
              formatting: { underline: { style: "single" } },
              content: [{ type: "text", text: "😀cd" }],
            },
          ];
          const session = createCanonicalSession(document).unwrap();
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          const firstAddress =
            session.projection.paragraph(first.paraId ?? "") ??
            panic("Missing first selection address.");
          const secondAddress =
            session.projection.paragraph(second.paraId ?? "") ??
            panic("Missing second selection address.");
          const from = firstAddress.start + firstOffset;
          const to = secondAddress.start + secondOffset;
          state = select(state, reverse ? to : from, reverse ? from : to);
          const original = session.document;
          const originalSelection = state.selection.toJSON();
          state = accept(
            session,
            state,
            prepareCanonicalCommands(session, state, [
              { type: "formatRun", from, to, patch: { bold: true } },
            ]).unwrap(),
          );
          expect(state.selection.toJSON()).toEqual(originalSelection);
          state.doc.nodesBetween(from, to, (node) => {
            if (node.isText)
              expect(node.marks.some(({ type }) => type.name === "bold")).toBe(
                true,
              );
          });
          const formatted = session.document;
          state = accept(
            session,
            state,
            session
              .prepareReplace(state, { from, to, text: replacement })
              .unwrap(),
          );
          const replaced = session.document;
          const expected =
            "ab😀cd".slice(0, firstOffset) +
            replacement +
            "EF".slice(secondOffset);
          expect(texts(session)).toEqual([expected]);
          expect(paragraphs(session).at(0)?.paraId).toBe(second.paraId);
          expect(
            session.projection.selectionAt(state).unwrap().head.offset,
          ).toBe(firstOffset + replacement.length);
          const postSelection = state.selection.toJSON();
          state = accept(session, state, session.prepareUndo(state).unwrap());
          expect(session.document).toEqual(formatted);
          expect(state.selection.toJSON()).toEqual(originalSelection);
          state = accept(session, state, session.prepareUndo(state).unwrap());
          expect(session.document).toEqual(original);
          expect(state.selection.toJSON()).toEqual(originalSelection);
          state = accept(session, state, session.prepareRedo(state).unwrap());
          expect(session.document).toEqual(formatted);
          state = accept(session, state, session.prepareRedo(state).unwrap());
          expect(session.document).toEqual(replaced);
          expect(state.selection.toJSON()).toEqual(postSelection);
        },
      ),
      {
        numRuns: 24,
        id: "generated cross-paragraph selections format and replace across run boundaries with exact undo",
      },
    );
  });

  test("split identities never reuse retired identities and undo restores each source lineage", async () => {
    await assertProperty(
      fc.property(
        fc.array(fc.constantFrom(0, 1, 2, 4, 5, 6, 7, 8), {
          minLength: 1,
          maxLength: 8,
        }),
        async (offsets) => {
          const document = seed();
          const first = document.package.document.content.at(0);
          const second = document.package.document.content.at(1);
          if (first?.type !== "paragraph" || second?.type !== "paragraph")
            return panic("Missing lineage fixture.");
          first.paraId = "00000001";
          second.paraId = "00000002";
          const xml = "<w:pPr><w:keepNext/></w:pPr>";
          assignParagraphPropertySource(first, xml);
          assignDocumentParagraphPropertySourceContract(
            document,
            "a".repeat(64),
          );
          const token = getParagraphPropertySourceToken(first);
          const session = createCanonicalSession(document).unwrap();
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          state = select(state, 7);
          state = accept(
            session,
            state,
            session.prepareJoin(state, "forward").unwrap(),
          );
          const joined = session.document;
          const retired = new Set(["00000001"]);
          for (const offset of offsets) {
            state = select(state, offset + 1);
            state = accept(
              session,
              state,
              session.prepareSplit(state).unwrap(),
            );
            const allocated = paragraphs(session).find(
              ({ paraId }) => paraId !== "00000002",
            );
            if (allocated?.paraId === undefined)
              return panic("Split omitted its new identity.");
            expect(retired.has(allocated.paraId)).toBe(false);
            retired.add(allocated.paraId);
            expect(getParagraphPropertySource(allocated)).toBeUndefined();
            expect(getParagraphPropertySourceToken(allocated)).toBeUndefined();
            const split = session.document;
            state = accept(session, state, session.prepareUndo(state).unwrap());
            expect(session.document).toStrictEqual(joined);
            state = accept(session, state, session.prepareRedo(state).unwrap());
            expect(session.document).toStrictEqual(split);
            state = accept(session, state, session.prepareUndo(state).unwrap());
          }
          state = accept(session, state, session.prepareUndo(state).unwrap());
          const restored = itemAt(paragraphs(session), 0);
          expect(restored.paraId).toBe("00000001");
          expect(getParagraphPropertySource(restored)?.xml).toBe(xml);
          expect(getParagraphPropertySourceToken(restored)).toBe(token);
          expect(texts(session)).toEqual(["ab😀cd", "EF"]);
        },
      ),
      {
        numRuns: 24,
        id: "split identities never reuse retired identities and undo restores each source lineage",
      },
    );
  });

  test("numbering definitions survive DOCX save and reopen after list commands", async () => {
    const session = createCanonicalSession(seed()).unwrap();
    let state = EditorState.create({ schema, doc: session.projection.doc });
    state = select(state, 1);
    state = accept(
      session,
      state,
      prepareCanonicalCommands(session, state, [
        { type: "toggleList", kind: "decimal" },
      ]).unwrap(),
    );
    const authored = paragraphs(session).at(0)?.formatting?.numPr;
    expect(authored?.kind).toBe("reference");
    const buffer = await createDocx(readModel(session.document));
    const zip = await ZipArchive.read(buffer);
    expect(await zip.entry("word/numbering.xml")?.text()).toContain(
      'w:numFmt w:val="decimal"',
    );
    const reopened = await parseDocx(buffer, { preloadFonts: false });
    expect(reopened.package.numbering?.nums).toEqual(
      session.document.package.numbering?.nums,
    );
    const paragraph = reopened.package.document.content.at(0);
    expect(
      paragraph?.type === "paragraph" ? paragraph.formatting?.numPr : undefined,
    ).toEqual(authored);
  });
});

const tabStopArbitrary = fc.record({
  position: fc.integer({ min: 0, max: 5000 }),
  alignment: fc.constantFrom(...TAB_STOP_ALIGNMENT_VALUES),
  leader: fc.constantFrom(...TAB_LEADER_VALUES),
});
const paragraphCommandArbitrary = fc.record({
  position: fc.integer({ min: 0, max: 5000 }),
  alignment: fc.constantFrom(...TAB_STOP_ALIGNMENT_VALUES),
  leader: fc.constantFrom(...TAB_LEADER_VALUES),
  tabs: fc.uniqueArray(tabStopArbitrary, {
    maxLength: 4,
    selector: (tab) => tab.position,
  }),
  reverse: fc.boolean(),
  selection: fc.constantFrom("caret", "first", "all"),
});
type ParagraphCommandInput = ReturnType<
  typeof paragraphCommandArbitrary.generate
>["value"];
const paragraphCommandFactories = {
  toggleBidi: () => singletonManager.requireCommand("toggleBidi")(),
  setRtl: () => singletonManager.requireCommand("setRtl")(),
  setLtr: () => singletonManager.requireCommand("setLtr")(),
  setTabs: ({ tabs }: ParagraphCommandInput) =>
    singletonManager.requireCommand("setTabs")(tabs),
  addTabStop: ({ position, alignment, leader }: ParagraphCommandInput) =>
    singletonManager.requireCommand("addTabStop")(position, alignment, leader),
  removeTabStop: ({ position }: ParagraphCommandInput) =>
    singletonManager.requireCommand("removeTabStop")(position),
};

test("generated direction and tab command histories preserve authored values and exact inverse", async () => {
  await assertProperty(
    fc.property(
      fc.tuple(
        fc.constantFrom(undefined, false, true),
        fc.constantFrom(undefined, false, true),
      ),
      fc.tuple(
        fc.option(
          fc.uniqueArray(tabStopArbitrary, {
            maxLength: 4,
            selector: (tab) => tab.position,
          }),
          { nil: undefined },
        ),
        fc.option(
          fc.uniqueArray(tabStopArbitrary, {
            maxLength: 4,
            selector: (tab) => tab.position,
          }),
          { nil: undefined },
        ),
      ),
      fc.boolean(),
      fc.array(paragraphCommandArbitrary, { minLength: 6, maxLength: 12 }),
      async (directions, tabSets, empty, inputs) => {
        const document = seed();
        for (const [
          index,
          paragraph,
        ] of document.package.document.content.entries()) {
          if (paragraph.type !== "paragraph")
            return panic("Paragraph command seed has a nonparagraph.");
          const bidi = directions.at(index);
          const tabs = tabSets.at(index);
          const formatting = finalizeParagraphFormatting({
            ...(bidi === undefined ? {} : { bidi }),
            ...(tabs === undefined ? {} : { tabs }),
          });
          if (formatting === undefined) delete paragraph.formatting;
          else paragraph.formatting = formatting;
          if (empty) paragraph.content = [];
        }
        for (const mode of [
          { type: "editing" },
          { type: "suggesting", author: "Reviewer" },
        ] as const) {
          const session = createCanonicalSession(document).unwrap();
          session.setMode(mode);
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          const baseline = session.document;
          const history: {
            before: Document;
            after: Document;
            preSelection: ReturnType<typeof state.selection.toJSON>;
            postSelection: ReturnType<typeof state.selection.toJSON>;
          }[] = [];
          const exercised = new Set<string>();
          const commands = Object.entries(paragraphCommandFactories);
          for (const [index, input] of inputs.entries()) {
            const [name, factory] = itemAt(commands, index % commands.length);
            exercised.add(name);
            const first =
              session.projection.paragraph("12345678") ??
              panic("Missing first paragraph address.");
            const last =
              session.projection.paragraph("00000001") ??
              panic("Missing last paragraph address.");
            const from = first.start;
            let to = from;
            if (input.selection === "first")
              to = first.start + first.text.length;
            if (input.selection === "all") to = last.start + last.text.length;
            state = select(
              state,
              input.reverse ? to : from,
              input.reverse ? from : to,
            );
            const command = factory(input);
            const before = readModel(session.document);
            const version = session.version;
            const preSelection = state.selection.toJSON();
            const storedMarks = state.storedMarks;
            command(state);
            const intents =
              getCanonicalCommandIntents(command, state) ??
              panic(`Missing descriptor for ${name}`);
            expect(getCanonicalCommandIntents(command, state)).toEqual(intents);
            expect(session.document).toBe(before);
            expect(session.version).toBe(version);
            expect(state.selection.toJSON()).toEqual(preSelection);
            expect(state.storedMarks).toBe(storedMarks);
            const legacyBefore = state;
            let legacy = legacyBefore;
            expect(
              command(legacyBefore, (transaction) => {
                legacy = legacyBefore.apply(transaction);
              }),
            ).toBe(true);
            // Compare the command's current attrs, not PM-to-model serialization:
            // imported paragraphs retain original tabs in that legacy serializer.
            const authored: {
              bidi: boolean | undefined;
              tabs: ReturnType<typeof expectParagraphAttrs>["tabs"] | undefined;
            }[] = [];
            legacy.doc.forEach((paragraph) => {
              const attrs = expectParagraphAttrs(paragraph);
              authored.push({
                bidi: directionToAuthoredBidi(attrs.direction),
                tabs: attrs.tabs ?? undefined,
              });
            });
            session.breakUndoGroup();
            const prepared = prepareCanonicalCommands(session, state, intents);
            if (prepared.isErr()) {
              expect(prepared.error.reason).toBe("noChange");
              expect(session.document).toBe(before);
              expect(session.version).toBe(version);
              expect(state.selection.toJSON()).toEqual(preSelection);
            } else {
              state = accept(session, state, prepared.value);
              history.push({
                before,
                after: readModel(session.document),
                preSelection,
                postSelection: state.selection.toJSON(),
              });
            }
            const ordered = (formatting: (typeof authored)[number]) => ({
              ...formatting,
              tabs: formatting.tabs?.toSorted(
                (a, b) => a.position - b.position,
              ),
            });
            expect(
              paragraphs(session).map((paragraph) =>
                ordered({
                  bidi: paragraph.formatting?.bidi,
                  tabs: paragraph.formatting?.tabs,
                }),
              ),
            ).toEqual(authored.map(ordered));
            expect(state.selection.toJSON()).toEqual(legacy.selection.toJSON());
          }
          expect([...exercised].sort()).toEqual(
            Object.keys(paragraphCommandFactories).sort(),
          );
          const saved = await parseDocx(
            await createDocx(readModel(session.document)),
          );
          // OOXML omits empty tabs and the default leader; compare their semantic values.
          // History below separately checks exact authored arrays and optional fields.
          const emittedFormatting = (
            paragraph: Document["package"]["document"]["content"][number],
          ) => {
            if (paragraph.type !== "paragraph")
              return panic("Reopen lost a paragraph.");
            return {
              bidi: paragraph.formatting?.bidi,
              tabs: (paragraph.formatting?.tabs ?? [])
                .toSorted((a, b) => a.position - b.position)
                .map((tab) =>
                  Object.assign({}, tab, { leader: tab.leader ?? "none" }),
                ),
            };
          };
          expect(saved.package.document.content.map(emittedFormatting)).toEqual(
            paragraphs(session).map(emittedFormatting),
          );
          for (const entry of history.toReversed()) {
            state = accept(session, state, session.prepareUndo(state).unwrap());
            expect(session.document).toStrictEqual(entry.before);
            expect(state.selection.toJSON()).toEqual(entry.preSelection);
          }
          expect(session.document).toStrictEqual(baseline);
          for (const entry of history) {
            state = accept(session, state, session.prepareRedo(state).unwrap());
            expect(session.document).toStrictEqual(entry.after);
            expect(state.selection.toJSON()).toEqual(entry.postSelection);
          }
        }
      },
    ),
    {
      numRuns: 12,
      id: "generated direction and tab command histories preserve authored values and exact inverse",
    },
  );
});

test("inserted note paragraphs take fresh identities that undo never hands out again", () => {
  const session = createCanonicalSession(seed()).unwrap();
  let state = select(
    EditorState.create({ schema, doc: session.projection.doc }),
    3,
  );
  const bodyIds = new Set(paragraphs(session).map(({ paraId }) => paraId));
  const content = [
    {
      type: "paragraph" as const,
      paraId: "12345678",
      content: [
        {
          type: "run" as const,
          content: [{ type: "text" as const, text: "First." }],
        },
      ],
    },
    {
      type: "paragraph" as const,
      content: [
        {
          type: "run" as const,
          content: [{ type: "text" as const, text: "Second." }],
        },
      ],
    },
  ];
  const insert = () => {
    const command = singletonManager.requireCommand("insertFootnote")(
      1,
      content,
    );
    const intents =
      getCanonicalCommandIntents(command, state) ??
      panic("Missing note descriptor.");
    state = accept(
      session,
      state,
      prepareCanonicalCommands(session, state, intents).unwrap(),
    );
    return paragraphIdsIn(session.document.package.footnotes ?? []);
  };

  const first = insert();
  expect(first).toHaveLength(2);
  expect(new Set(first).size).toBe(2);
  expect(first.filter((id) => bodyIds.has(id))).toEqual([]);

  state = accept(session, state, session.prepareUndo(state).unwrap());
  const second = insert();
  expect(second).toHaveLength(2);
  expect(second.filter((id) => first.includes(id))).toEqual([]);
});

test("notes inserted in one batch take disjoint fresh identities", () => {
  const session = createCanonicalSession(seed()).unwrap();
  let state = select(
    EditorState.create({ schema, doc: session.projection.doc }),
    3,
  );
  const bodyIds = new Set(paragraphs(session).map(({ paraId }) => paraId));
  const content = (label: string) =>
    ["First", "Second"].map((text) => ({
      type: "paragraph" as const,
      content: [
        {
          type: "run" as const,
          content: [{ type: "text" as const, text: `${label} ${text}.` }],
        },
      ],
    }));
  const intents = [
    singletonManager.requireCommand("insertFootnote")(1, content("Footnote")),
    singletonManager.requireCommand("insertEndnote")(1, content("Endnote")),
  ].flatMap(
    (command) =>
      getCanonicalCommandIntents(command, state) ??
      panic("Missing note descriptor."),
  );
  state = accept(
    session,
    state,
    prepareCanonicalCommands(session, state, intents).unwrap(),
  );

  const inserted = [
    ...paragraphIdsIn(session.document.package.footnotes ?? []),
    ...paragraphIdsIn(session.document.package.endnotes ?? []),
  ];
  expect(inserted).toHaveLength(4);
  expect(new Set(inserted).size).toBe(4);
  expect(inserted.filter((id) => bodyIds.has(id))).toEqual([]);
});

test("list presets scope new levels to stable paragraph identities and undo together", () => {
  const session = createCanonicalSession(seed()).unwrap();
  let state = EditorState.create({ schema, doc: session.projection.doc });
  const levels = [
    { numFmt: "decimal", lvlText: "%1.", start: 0, lvlRestart: 0 },
    { numFmt: "lowerLetter", lvlText: "%1.%2)" },
  ] as const;
  const first = { paraId: "12345678", ilvl: 0 };
  const second = { paraId: "00000001", ilvl: 1 };
  const prepare = (preset: Parameters<typeof applyListPreset>[0]) => {
    const commands =
      getCanonicalCommandIntents(applyListPreset(preset), state) ??
      panic("Missing preset command.");
    return prepareCanonicalCommands(session, state, commands);
  };
  for (const items of [
    [],
    [first, first],
    [{ ...first, ilvl: 2 }],
    [first, { ...second, paraId: "FFFFFFFF" }],
  ]) {
    expect(prepare({ items, levels }).isErr()).toBe(true);
  }
  expect(prepare({ items: [first], levels: [] }).isErr()).toBe(true);
  expect(
    prepare({ items: [first], levels: [{ ...levels[0], start: -1 }] }).isErr(),
  ).toBe(true);
  for (const lvlRestart of [-1, 0.5, 1]) {
    expect(
      prepare({
        items: [first],
        levels: [{ ...levels[0], lvlRestart }],
      }).isErr(),
    ).toBe(true);
  }
  const original = session.document;
  state = accept(
    session,
    state,
    prepare({ levels, items: [first, second] }).unwrap(),
  );
  expect(paragraphs(session).map((p) => p.formatting?.numPr)).toEqual([
    paragraphNumberingReference({ numId: 1, ilvl: 0 }),
    paragraphNumberingReference({ numId: 1, ilvl: 1 }),
  ]);
  const shared = session.document;
  expect(
    shared.package.numbering?.abstractNums.at(0)?.levels.at(0),
  ).toMatchObject({
    start: 0,
    lvlRestart: 0,
  });
  state = select(state, 1);
  state = accept(
    session,
    state,
    prepare({
      levels: [{ numFmt: "bullet", lvlText: "•" }],
      items: [{ ...second, ilvl: 0 }],
    }).unwrap(),
  );
  expect(paragraphs(session).map((p) => p.formatting?.numPr)).toEqual([
    paragraphNumberingReference({ numId: 1, ilvl: 0 }),
    paragraphNumberingReference({ numId: 2, ilvl: 0 }),
  ]);
  expect(session.document.package.numbering?.abstractNums.at(0)).toEqual(
    shared.package.numbering?.abstractNums.at(0),
  );
  state = accept(session, state, session.prepareUndo(state).unwrap());
  expect(session.document).toEqual(shared);
  accept(session, state, session.prepareUndo(state).unwrap());
  expect(session.document).toEqual(original);
});

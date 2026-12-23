import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, spyOn, test } from "bun:test";
import fc from "fast-check";
import { EditorState, Plugin, TextSelection } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";

import { paragraphNumberingReference } from "@stll/docx-core/model";
import {
  DOCUMENT_OP_TYPES,
  editorParagraphGroups,
  normalizeForOps,
  OP_STORIES,
  paragraphVisibleText,
  physicalOffsetAtVisibleOffset,
} from "@stll/docx-core/ops";
import * as documentOps from "@stll/docx-core/ops";

import { assertExactModel } from "../../../../test/exactModel";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { canonicalReviewBlocks } from "../../../../test/reviewProjection";
import {
  FIRST_ID,
  fixture,
  seedArbitrary,
} from "../../typecheck/ops/reviewGenerators.typecheck";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { visitParagraphRuns } from "../docx/paragraphTraversal";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import * as conversion from "../prosemirror/conversion/toProseDoc";
import { schema } from "../prosemirror/schema";
import { type DeepReadonly, readModel } from "../types/documentModel";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";

setDefaultTimeout(propertyTestTimeout(240_000));

test.each(["editing", "suggesting"] as const)(
  "a non-matching cell replacement range is refused in %s mode",
  (mode) => {
    const document = fromMarkdown("| A | B |\n|---|---|\n| C | D |");
    const table = document.package.document.content.at(0);
    if (table?.type !== "table")
      throw new TypeError("Expected the table fixture.");
    let paragraphId = 1;
    for (const row of table.rows)
      for (const cell of row.cells)
        for (const paragraph of cell.content)
          if (paragraph.type === "paragraph")
            paragraph.paraId = (paragraphId++).toString(16).padStart(8, "0");
    const session = createCanonicalSession(document).unwrap();
    session.setMode(
      mode === "editing"
        ? { type: "editing" }
        : { type: "suggesting", author: "Reviewer" },
    );
    let state = EditorState.create({ schema, doc: session.projection.doc });
    const positions = new Map<string, number>();
    state.doc.descendants((node, position) => {
      if (node.type.name === "tableCell")
        positions.set(node.textContent, position);
    });
    const selection = CellSelection.create(
      state.doc,
      positions.get("A") ?? -1,
      positions.get("D") ?? -1,
    );
    state = state.apply(state.tr.setSelection(selection));

    const prepared = session.prepareReplace(state, {
      from: selection.from + 1,
      to: selection.to,
      text: "replacement",
    });

    expect(prepared.isErr()).toBe(true);
    if (prepared.isErr()) expect(prepared.error.reason).toBe("refused");
  },
);
import { itemAt } from "../../../../test/itemAt";
import {
  CANONICAL_PROJECTION_META,
  type CanonicalCommit,
  type CanonicalSession,
  CanonicalSessionError,
  createCanonicalSession,
  deletionRange,
  isCanonicalJoinBoundary,
  isCanonicalProjectionTransaction,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import {
  assignDocumentParagraphPropertySourceContract,
  assignParagraphPropertySource,
  getDocumentParagraphPropertySourceContract,
  getParagraphPropertySource,
  getParagraphPropertySourceToken,
  paragraphPropertySourceBelongsToDocument,
} from "../docx/paragraphPropertySource";
import type {
  BlockContent,
  Document,
  Paragraph,
  Run,
  StyleDefinitions,
} from "../types/document";

const seed = (text = "ab😀cd"): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "12345678",
          textId: "87654321",
          preservedAttributes: [{ name: "rsidR", value: "00112233" }],
          content: [
            {
              type: "run",
              formatting: { bold: true },
              preservedAttributes: [{ name: "rsidR", value: "00445566" }],
              content: [{ type: "text", text }],
            },
          ],
        },
        { type: "paragraph", paraId: "23456789", content: [] },
      ],
    },
  },
});

const tableSeed = (): Document => ({
  package: {
    document: {
      content: [
        { type: "paragraph", paraId: "10000000", content: [] },
        {
          type: "table",
          rows: [
            {
              type: "tableRow",
              cells: [
                {
                  type: "tableCell",
                  content: [
                    {
                      type: "paragraph",
                      paraId: "20000000",
                      content: [
                        { type: "run", content: [{ type: "text", text: "A" }] },
                      ],
                    },
                  ],
                },
                {
                  type: "tableCell",
                  content: [
                    {
                      type: "paragraph",
                      paraId: "30000000",
                      content: [
                        { type: "run", content: [{ type: "text", text: "B" }] },
                      ],
                    },
                    {
                      type: "table",
                      rows: [
                        {
                          type: "tableRow",
                          cells: [
                            {
                              type: "tableCell",
                              content: [
                                {
                                  type: "paragraph",
                                  paraId: "35000000",
                                  content: [
                                    {
                                      type: "run",
                                      content: [
                                        { type: "text", text: "nested" },
                                      ],
                                    },
                                  ],
                                },
                              ],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
        {
          type: "paragraph",
          paraId: "40000000",
          content: [
            { type: "run", content: [{ type: "text", text: "after" }] },
          ],
        },
      ],
    },
  },
});

const stateFor = (session: CanonicalSession) =>
  EditorState.create({ schema, doc: session.projection.doc });

const accept = (state: EditorState, commit: CanonicalCommit) => {
  const nextState = state.apply(commit.transaction);
  expect(nextState.doc.eq(commit.projection.doc)).toBe(true);
  expect(commit.publish().isOk()).toBe(true);
  return nextState;
};

const cellParagraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});
const gridCell = (paraId: string, text: string) => ({
  type: "tableCell" as const,
  content: [cellParagraph(paraId, text)],
});

/** Rows that stop short of the grid: one ends early, one starts late. */
const omittedGridSeed = (): Document => ({
  package: {
    document: {
      content: [
        {
          type: "table",
          rows: [
            {
              type: "tableRow",
              formatting: { gridAfter: 1 },
              cells: [gridCell("21000000", "A")],
            },
            {
              type: "tableRow",
              formatting: { gridBefore: 1 },
              cells: [gridCell("22000000", "D")],
            },
            {
              type: "tableRow",
              cells: [gridCell("23000000", "E"), gridCell("24000000", "F")],
            },
          ],
        },
        cellParagraph("25000000", "after"),
      ],
    },
  },
});

const textEnd = (state: EditorState, text: string) => {
  let end: number | undefined;
  state.doc.descendants((node, position) => {
    if (end !== undefined) return false;
    if (node.isText && node.text === text) end = position + text.length;
    return true;
  });
  return end ?? panic(`No text ${text}`);
};

describe("canonical session", () => {
  test("rows that stop short of the grid open, their cells edit and save, and the filler takes no input", async () => {
    const session = createCanonicalSession(omittedGridSeed()).unwrap();
    let state = stateFor(session);
    const fillers = () => {
      const found: number[] = [];
      state.doc.descendants((node, position) => {
        if (node.attrs["_omittedGridSlot"] != null) found.push(position);
        return true;
      });
      return found;
    };
    expect(fillers()).toHaveLength(2);
    for (const text of ["A", "D", "F"]) {
      const at = textEnd(state, text);
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, at)),
      );
      state = accept(
        state,
        session.prepareReplace(state, { from: at, to: at, text: "x" }).unwrap(),
      );
    }
    // The filler's empty paragraph is no source paragraph: input there refuses.
    const before = session.document;
    for (const filler of fillers()) {
      const inside = filler + 2;
      expect(state.doc.resolve(inside).parent.type.name).toBe("paragraph");
      const caret = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, inside)),
      );
      expect(
        session
          .prepareReplace(caret, { from: inside, to: inside, text: "y" })
          .isErr(),
      ).toBe(true);
    }
    expect(session.document).toBe(before);
    const saved = await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      options: { mode: "full" },
    });
    const reopened = await parseDocx(saved.buffer, { preloadFonts: false });
    const table = reopened.package.document.content.find(
      (block) => block.type === "table",
    );
    if (table?.type !== "table") panic("The table did not survive the save.");
    expect(
      table.rows.map(({ formatting }) => formatting?.gridBefore ?? 0),
    ).toEqual([0, 1, 0]);
    expect(
      table.rows.map(({ formatting }) => formatting?.gridAfter ?? 0),
    ).toEqual([1, 0, 0]);
    expect(toProseDoc(reopened).textContent).toBe("AxDxEFxafter");
  });

  test("cell-edge joins never cross table containers", () => {
    const session = createCanonicalSession(tableSeed()).unwrap();
    const initial = session.document;
    for (const [blockId, direction, edge] of [
      ["20000000", "backward", 0],
      ["20000000", "forward", 1],
      ["30000000", "backward", 0],
      ["30000000", "forward", 1],
    ] as const) {
      const position = session.projection
        .positionAt({ story: OP_STORIES.MAIN, blockId, offset: edge })
        .unwrap();
      const base = stateFor(session);
      const state = base.apply(
        base.tr.setSelection(
          TextSelection.create(session.projection.doc, position),
        ),
      );
      const result = session.prepareJoin(state, direction);
      expect(result.isErr()).toBe(true);
      if (result.isErr()) expect(result.error.reason).toBe("noChange");
      expect(session.document).toBe(initial);
    }
  });

  test("cell typing, deletion, split and join stay aligned through save", async () => {
    const session = createCanonicalSession(tableSeed()).unwrap();
    let state = stateFor(session);
    const position = session.projection
      .positionAt({ story: OP_STORIES.MAIN, blockId: "20000000", offset: 1 })
      .unwrap();
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, position)),
    );
    state = accept(
      state,
      session
        .prepareReplace(state, { from: position, to: position, text: "X" })
        .unwrap(),
    );
    state = accept(
      state,
      session
        .prepareReplace(state, {
          from: state.selection.head - 1,
          to: state.selection.head,
          text: "",
          semantic: "deleteBackward",
        })
        .unwrap(),
    );
    state = accept(state, session.prepareSplit(state).unwrap());
    state = accept(
      state,
      session
        .prepareReplace(state, {
          from: state.selection.head,
          to: state.selection.head,
          text: "Y",
        })
        .unwrap(),
    );
    const second = session.projection.addressAt(state.selection.head).unwrap();
    const secondStart = session.projection
      .positionAt({ ...second, offset: 0 })
      .unwrap();
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, secondStart)),
    );
    state = accept(state, session.prepareJoin(state, "backward").unwrap());
    expect(state.doc.textContent).toBe(session.projection.doc.textContent);

    const saved = await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      options: { mode: "full" },
    });
    const reopened = await parseDocx(saved.buffer, { preloadFonts: false });
    expect(toProseDoc(reopened).textContent).toBe(state.doc.textContent);
  });

  test("every table paragraph address round-trips through its projected position", () => {
    assertProperty(
      fc.property(
        fc.array(fc.stringMatching(/^[a-z]{0,12}$/u), {
          minLength: 1,
          maxLength: 6,
        }),
        (texts) => {
          const document = tableSeed();
          const table = document.package.document.content.at(1);
          if (table?.type !== "table")
            return panic("Table fixture lost its table.");
          const cell = table.rows.at(0)?.cells.at(0);
          if (!cell) return panic("Table fixture lost its cell.");
          cell.content = texts.map((text, index) => ({
            type: "paragraph",
            paraId: `${index + 5}`.padStart(8, "0"),
            content: [{ type: "run", content: [{ type: "text", text }] }],
          }));
          const session = createCanonicalSession(document).unwrap();
          const paragraphs: Paragraph[] = [];
          const collect = (blocks: readonly BlockContent[]) => {
            for (const block of blocks) {
              if (block.type === "paragraph") paragraphs.push(block);
              if (block.type === "table")
                for (const row of block.rows)
                  for (const nestedCell of row.cells)
                    collect(nestedCell.content);
            }
          };
          collect(document.package.document.content);
          for (const paragraph of paragraphs) {
            if (paragraph.paraId === undefined) continue;
            for (
              let offset = 0;
              offset <= paragraphVisibleText(paragraph).length;
              offset++
            ) {
              const address = {
                story: OP_STORIES.MAIN,
                blockId: paragraph.paraId,
                offset,
              };
              const position = session.projection.positionAt(address).unwrap();
              expect(session.projection.addressAt(position).unwrap()).toEqual(
                address,
              );
            }
          }
        },
      ),
      {
        numRuns: 30,
        seed: 20261015,
        id: "table paragraph addresses round-trip",
      },
    );
  });

  test("keeps typing groups separate from structural edits and suggesting mode", () => {
    const session = createCanonicalSession(seed("AB")).unwrap();
    let state = stateFor(session);
    const initial = session.document;
    for (const [time, text] of [
      [1000, "X"],
      [1001, "Y"],
    ] as const) {
      state = accept(
        state,
        session
          .prepareReplace(state, {
            from: state.selection.head,
            to: state.selection.head,
            text,
            semantic: "typing",
            time,
          })
          .unwrap(),
      );
    }
    const typed = session.document;
    state = accept(state, session.prepareSplit(state).unwrap());
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toEqual(typed);
    session.setMode({ type: "suggesting", author: "Reviewer" });
    for (const [time, text] of [
      [1002, "Z"],
      [1003, "W"],
    ] as const) {
      session.setMode({ type: "suggesting", author: "Reviewer" });
      state = accept(
        state,
        session
          .prepareReplace(state, {
            from: state.selection.head,
            to: state.selection.head,
            text,
            semantic: "typing",
            time,
          })
          .unwrap(),
      );
    }
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toEqual(typed);
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toEqual(initial);
    expect(state.doc.eq(session.projection.doc)).toBe(true);
  });

  test("compound intents reuse their applied batch and restore exact history", () => {
    const session = createCanonicalSession(seed("plain")).unwrap();
    let state = stateFor(session);
    const original = session.document;
    const at = { story: OP_STORIES.MAIN, blockId: "12345678", offset: 1 };
    const apply = spyOn(documentOps, "applyDocumentOps");
    const prepared = session.prepareIntents(state, {
      intents: [
        { type: "replaceText", from: at, to: at, text: "X" },
        { type: "formatParagraph", at, patch: { alignment: "right" } },
      ],
    });
    const calls = apply.mock.calls.length;
    apply.mockRestore();
    // The typed text comes back applied from its compilation; only the
    // paragraph change is applied here, and staging applies nothing again.
    expect(calls).toBe(1);
    const commit = prepared.unwrap();
    expect(session.document).toBe(original);
    expect(commit.transaction.selection.head).toBe(3);
    state = accept(state, commit);
    const edited = session.document;
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(original);
    state = accept(state, session.prepareRedo(state).unwrap());
    expect(session.document).toStrictEqual(edited);
    expect(state.selection.head).toBe(3);
  });

  test("split identities advance on publication and never reuse retired identities", () => {
    const session = createCanonicalSession(seed("plain")).unwrap();
    let state = stateFor(session);
    const original = session.document;
    const first = session.prepareSplit(state).unwrap();
    const abandoned = session.prepareSplit(state).unwrap();
    expect(first.document).toStrictEqual(abandoned.document);
    expect(session.document).toBe(original);
    state = accept(state, first);
    const allocated = first.touched.inserted.at(0);
    expect(allocated).toBeDefined();
    expect(abandoned.publish().isErr()).toBe(true);
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(original);
    const next = session.prepareSplit(state).unwrap();
    expect(next.touched.inserted.at(0)).not.toBe(allocated);
  });

  test("benign inputs return noChange while malformed input remains refused", () => {
    const session = createCanonicalSession(seed("plain")).unwrap();
    const state = stateFor(session);
    const at = { story: OP_STORIES.MAIN, blockId: "12345678", offset: 0 };
    for (const result of [
      session.prepareReplace(state, { from: 1, to: 1, text: "" }),
      session.prepareIntents(state, { intents: [] }),
      session.prepareIntent(state, { type: "formatParagraph", at, patch: {} }),
      session.prepareJoin(state, "backward"),
    ]) {
      if (result.isOk()) panic("A benign no-op unexpectedly committed.");
      expect(result.error.reason).toBe("noChange");
    }
    const refused = session.prepareReplace(state, {
      from: 1,
      to: 1,
      text: "\u0000",
    });
    if (refused.isOk()) panic("Illegal XML input unexpectedly committed.");
    expect(refused.error.reason).toBe("refused");
    expect(session.version).toBe(0);
    expect(session.canUndo).toBe(false);
  });

  test("repeated mode synchronization retains semantic typing groups", () => {
    const session = createCanonicalSession(seed("plain")).unwrap();
    let state = stateFor(session);
    const original = session.document;
    for (const [index, text] of ["X", "Y"].entries()) {
      session.setMode({ type: "editing" });
      state = accept(
        state,
        session
          .prepareReplace(state, {
            from: state.selection.head,
            to: state.selection.head,
            text,
            semantic: "typing",
            time: 100 + index,
          })
          .unwrap(),
      );
    }
    expect(state.doc.textContent).toBe("XYplain");
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(original);
    expect(session.canUndo).toBe(false);
  });
  test("separator note types, rather than producer-specific ids, govern activation", () => {
    for (const kind of ["footnote", "endnote"] as const) {
      for (const id of [0, 1, 7]) {
        for (const noteType of [
          "separator",
          "continuationSeparator",
          "normal",
        ] as const) {
          const document = seed("Body");
          const content: Paragraph[] = [
            {
              type: "paragraph",
              paraId: "34567890",
              content: [
                {
                  type: "run",
                  content: [
                    {
                      type: "preservedXml",
                      xml: `<w:${noteType === "continuationSeparator" ? "continuationSeparator" : "separator"} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`,
                      text: "",
                    },
                  ],
                },
              ],
            },
          ];
          if (kind === "footnote")
            document.package.footnotes = [
              { type: "footnote", id, noteType, content },
            ];
          else
            document.package.endnotes = [
              { type: "endnote", id, noteType, content },
            ];
          // Clipboard support admits preserved inline XML in ordinary notes too.
          expect(createCanonicalSession(document).isOk()).toBe(true);
          content.push({
            type: "paragraph",
            paraId: "34567891",
            // An unstructured field character: refused in a story the session edits.
            content: [
              {
                type: "run",
                content: [{ type: "fieldChar", charType: "begin" }],
              },
            ],
          });
          expect(createCanonicalSession(document).isOk()).toBe(
            noteType !== "normal",
          );
        }
      }
    }
  });

  test("secondary typing projects only its changed story and never serves stale cached content", () => {
    const document = seed("Body");
    document.package.headers = new Map([
      [
        "rIdHeader1",
        {
          type: "header",
          hdrFtrType: "default",
          content: [
            {
              type: "paragraph",
              paraId: "34567890",
              content: [
                { type: "run", content: [{ type: "text", text: "Header" }] },
              ],
            },
          ],
        },
      ],
    ]);
    const session = createCanonicalSession(document).unwrap();
    const header = { kind: "header", rId: "rIdHeader1" } as const;
    const bodySpy = spyOn(conversion, "toProseDoc");
    const storySpy = spyOn(conversion, "headerFooterToProseDoc");
    try {
      const initialProjection = session.projectStory(header).unwrap();
      expect(session.projectStory(header).unwrap()).toBe(initialProjection);
      expect(storySpy).toHaveBeenCalledTimes(1);
      const initialState = EditorState.create({
        schema,
        doc: initialProjection.doc,
      });
      const body = session.projection;
      const edit = session
        .prepareReplace(initialState, {
          from: 1,
          to: 1,
          text: "X",
          story: header,
        })
        .unwrap();
      const state = accept(initialState, edit);
      expect(edit.bodyProjection).toBe(body);
      expect(session.projection).toBe(body);
      expect(bodySpy).not.toHaveBeenCalled();
      expect(storySpy).toHaveBeenCalledTimes(2);
      expect(session.projectStory(header).unwrap()).toBe(edit.projection);
      expect(session.projectStory(header).unwrap().doc.textContent).toBe(
        "XHeader",
      );
      expect(
        session
          .prepareReplace(initialState, {
            from: 1,
            to: 1,
            text: "stale",
            story: header,
          })
          .isErr(),
      ).toBe(true);
      expect(storySpy).toHaveBeenCalledTimes(2);
      const mainState = stateFor(session);
      accept(
        mainState,
        session
          .prepareReplace(mainState, { from: 1, to: 1, text: "Y" })
          .unwrap(),
      );
      expect(session.projectStory(header).unwrap()).toBe(edit.projection);
      expect(storySpy).toHaveBeenCalledTimes(2);
      accept(state, session.prepareUndo(state, header).unwrap());
      expect(session.projectStory(header).unwrap().doc.textContent).toBe(
        "XHeader",
      );
      const current = EditorState.create({
        schema,
        doc: session.projectStory(header).unwrap().doc,
      });
      accept(current, session.prepareUndo(current, header).unwrap());
      expect(session.projectStory(header).unwrap().doc.textContent).toBe(
        "Header",
      );
    } finally {
      bodySpy.mockRestore();
      storySpy.mockRestore();
    }
  });

  test("undo can remove the story containing the active editor", () => {
    const session = createCanonicalSession(seed("Body")).unwrap();
    const initial = structuredClone(session.document);
    const footer = { kind: "footer", rId: "rIdFooterFirst" } as const;
    const bodyState = stateFor(session);
    accept(
      bodyState,
      session
        .prepareOperations(bodyState, [
          {
            type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
            sectionIndex: 0,
            story: footer,
            referenceType: "first",
            content: [{ type: "paragraph", paraId: "34567890", content: [] }],
          },
        ])
        .unwrap(),
    );
    const footerState = EditorState.create({
      schema,
      doc: session.projectStory(footer).unwrap().doc,
    });
    const removed = session.prepareUndo(footerState, footer).unwrap();
    accept(footerState, removed);
    expect(session.document).toStrictEqual(initial);
    expect(session.projectStory(footer).isErr()).toBe(true);
    const restored = session.prepareRedo(stateFor(session)).unwrap();
    accept(stateFor(session), restored);
    expect(session.projectStory(footer).isOk()).toBe(true);
  });
  test("package-only canonical commits report changed save structure since the session opened", () => {
    const session = createCanonicalSession(seed("Body")).unwrap();
    let state = stateFor(session);
    const text = session
      .prepareReplace(state, { from: 1, to: 1, text: "Text" })
      .unwrap();
    state = accept(state, text);
    expect(session.captureSaveSnapshot().structure).toBe("stable");
    const properties = session
      .prepareOperations(state, [
        {
          type: DOCUMENT_OP_TYPES.SET_SECTION_PROPS,
          sectionIndex: 0,
          patch: { titlePg: true },
        },
      ])
      .unwrap();
    expect(properties.transaction.docChanged).toBe(false);
    state = accept(state, properties);
    expect(session.captureSaveSnapshot().structure).toBe("changed");
    // The save base is the opened package, so undo keeps the structural save.
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.captureSaveSnapshot().structure).toBe("changed");
  });
  test.each([
    [OP_STORIES.MAIN, "changed"],
    // The save writes a header part whole, so the body splice still holds.
    [{ kind: "header", rId: "rIdHeader1" }, "stable"],
  ] as const)(
    "block insertion in %o leaves the save structure %s and undoes exactly",
    (story, structure) => {
      const source = seed("Body");
      source.package.headers = new Map([
        [
          "rIdHeader1",
          {
            type: "header",
            hdrFtrType: "default",
            content: [{ type: "paragraph", paraId: "34567890", content: [] }],
          },
        ],
      ]);
      const session = createCanonicalSession(source).unwrap();
      const original = structuredClone(session.document);
      const state = stateFor(session);
      const commit = session
        .prepareOperations(state, [
          {
            type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
            story,
            at: {
              type: "after",
              blockId: story === OP_STORIES.MAIN ? "12345678" : "34567890",
            },
            blocks: [{ type: "paragraph", paraId: "45678901", content: [] }],
          },
        ])
        .unwrap();
      expect(session.captureSaveSnapshot().structure).toBe("stable");
      const inserted = accept(state, commit);
      expect(session.captureSaveSnapshot().structure).toBe(structure);
      accept(inserted, session.prepareUndo(inserted).unwrap());
      expect(session.document).toStrictEqual(original);
    },
  );
  test("story typing groups and pending composition share the body journal boundary", () => {
    const session = createCanonicalSession(seed("Body")).unwrap();
    let bodyState = stateFor(session);
    const header = { kind: "header", rId: "rIdHeader1" } as const;
    bodyState = accept(
      bodyState,
      session
        .prepareOperations(bodyState, [
          {
            type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
            sectionIndex: 0,
            story: header,
            referenceType: "default",
            content: [{ type: "paragraph", paraId: "34567890", content: [] }],
          },
        ])
        .unwrap(),
    );
    const created = session.document;
    let state = EditorState.create({
      schema,
      doc: session.projectStory(header).unwrap().doc,
    });

    for (const [time, text] of [
      [1000, "X"],
      [1001, "Y"],
    ] as const) {
      state = accept(
        state,
        session
          .prepareReplace(state, {
            from: state.selection.head,
            to: state.selection.head,
            story: header,

            text,
            semantic: "typing",
            time,
          })
          .unwrap(),
      );
    }
    const typed = session.document;
    session.beginComposition().unwrap();
    expect(() => session.document).toThrow(CanonicalSessionError);
    expect(
      session
        .prepareReplace(state, { from: 1, to: 1, text: "Z", story: header })
        .isErr(),
    ).toBe(true);
    expect(session.prepareUndo(state, header).isErr()).toBe(true);
    session.endComposition();
    state = accept(state, session.prepareUndo(state, header).unwrap());
    expect(session.document).toEqual(created);
    state = accept(state, session.prepareRedo(state, header).unwrap());
    expect(session.document).toEqual(typed);
    expect(state.doc.textContent).toBe("XY");
  });

  test("story creation and edits share exact canonical undo and redo", () => {
    const session = createCanonicalSession(seed("Body")).unwrap();
    const initial = structuredClone(session.document);
    let state = stateFor(session);
    const header = { kind: "header", rId: "rIdHeader1" } as const;
    state = accept(
      state,
      session
        .prepareOperations(state, [
          {
            type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
            sectionIndex: 0,
            story: header,
            referenceType: "default",
            content: [
              {
                type: "paragraph",
                paraId: "34567890",
                content: [
                  { type: "run", content: [{ type: "text", text: "Header" }] },
                ],
              },
            ],
          },
        ])
        .unwrap(),
    );
    const headerProjection = session.projectStory(header).unwrap();
    let headerState = EditorState.create({ schema, doc: headerProjection.doc });
    headerState = accept(
      headerState,
      session
        .prepareReplace(headerState, {
          from: 1,
          to: 7,
          text: "Edited",
          story: header,
        })
        .unwrap(),
    );
    expect(headerState.doc.textContent).toBe("Edited");
    expect(session.projection.doc.textContent).toBe("Body");
    state = stateFor(session);
    state = accept(
      state,
      session
        .prepareOperations(state, [
          {
            type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
            sectionIndex: 0,
            story: { kind: "footer", rId: "rIdFooter1" },
            referenceType: "first",
            content: [{ type: "paragraph", paraId: "45678901", content: [] }],
          },
        ])
        .unwrap(),
    );
    expect(
      session.document.package.document.finalSectionProperties?.titlePg,
    ).toBe(true);
    state = accept(
      state,
      session
        .prepareOperations(state, [
          {
            type: DOCUMENT_OP_TYPES.ADD_NOTE,
            at: { story: OP_STORIES.MAIN, blockId: "12345678", offset: 4 },
            note: {
              type: "footnote",
              id: 12,
              content: [
                {
                  type: "paragraph",
                  paraId: "56789012",
                  content: [
                    { type: "run", content: [{ type: "text", text: "Note" }] },
                  ],
                },
              ],
            },
          },
        ])
        .unwrap(),
    );
    const noteStory = { kind: "footnote", id: 12 } as const;
    const noteProjection = session.projectStory(noteStory).unwrap();
    let noteState = EditorState.create({ schema, doc: noteProjection.doc });
    const noteStart = noteProjection
      .positionAt({ story: noteStory, blockId: "56789012", offset: 0 })
      .unwrap();
    const noteEnd = noteProjection
      .positionAt({ story: noteStory, blockId: "56789012", offset: 4 })
      .unwrap();
    noteState = accept(
      noteState,
      session
        .prepareReplace(noteState, {
          from: noteStart,
          to: noteEnd,
          text: "Edited note",
          story: noteStory,
        })
        .unwrap(),
    );
    expect(noteState.doc.textContent).toBe("Edited note");
    const final = structuredClone(session.document);
    state = stateFor(session);
    for (let count = 0; count < 5; count++)
      state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(initial);
    for (let count = 0; count < 5; count++)
      state = accept(state, session.prepareRedo(state).unwrap());
    expect(session.document).toStrictEqual(final);
    expect(session.projection.doc.eq(state.doc)).toBe(true);
  });
  test("transparent wrappers inherit bookmark projection policy from their owner", () => {
    const wrap = [
      (content: Paragraph["content"]) =>
        ({
          type: "inlineWrapper",
          kind: "smartTag",
          element: "test",
          content,
        }) satisfies Paragraph["content"][number],
      (content: Paragraph["content"]) =>
        ({
          type: "inlineWrapper",
          kind: "customXml",
          element: "test",
          content,
        }) satisfies Paragraph["content"][number],
      (content: Paragraph["content"]) =>
        ({
          type: "inlineWrapper",
          kind: "bidi",
          control: "embedding",
          direction: "rtl",
          content,
        }) satisfies Paragraph["content"][number],
    ];
    for (const makeWrapper of wrap) {
      for (let depth = 1; depth <= 3; depth++) {
        for (const paired of [false, true]) {
          const markers = [
            { type: "bookmarkStart", id: 71, name: "Bookmark" },
            { type: "run", content: [{ type: "text", text: "X" }] },
            { type: "bookmarkEnd", id: paired ? 71 : 72 },
          ] satisfies Paragraph["content"];
          let wrapper = makeWrapper(markers);
          for (let level = 1; level < depth; level++)
            wrapper = makeWrapper([wrapper]);
          const cases = [
            { content: [wrapper], size: paired ? 3 : 1 },
            ...(paired
              ? ([
                  {
                    content: [
                      {
                        type: "insertion",
                        info: { id: 1, author: "Test" },
                        content: [wrapper],
                      },
                    ],
                    size: 3,
                  },
                  {
                    content: [
                      {
                        type: "hyperlink",
                        href: "https://example.test",
                        children: [wrapper],
                      },
                    ],
                    size: 3,
                  },
                ] satisfies { content: Paragraph["content"]; size: number }[])
              : []),
          ];
          for (const { content, size } of cases) {
            const source = seed("X");
            const paragraph = source.package.document.content.at(0);
            if (paragraph?.type !== "paragraph")
              panic("The projection fixture has no paragraph");
            paragraph.content = content;
            // Bind the address oracle to actual conversion: transparent
            // paragraph wrappers drop orphan boundaries and preserve pairs.
            const converted = toProseDoc(source);
            expect(converted.firstChild?.content.size).toBe(size);
            const session = createCanonicalSession(source).unwrap();
            expect(session.projection.doc.eq(converted)).toBe(true);
            expect(session.projection.doc.firstChild?.textContent).toBe("X");
            for (const offset of [0, 1]) {
              const position = session.projection
                .positionAt({
                  story: OP_STORIES.MAIN,
                  blockId: "12345678",
                  offset,
                })
                .unwrap();
              expect(
                session.projection.addressAt(position).unwrap().offset,
              ).toBe(offset);
            }
          }
        }
      }
    }
  });

  test.each(["footnote", "endnote"] as const)(
    "%s marker gaps map exactly and insertion after a marker preserves it through history",
    (kind) => {
      const source = seed("Body");
      const content = [
        {
          type: "paragraph",
          paraId: "34567890",
          content: [
            { type: "run", content: [{ type: "noteMarker", kind }] },
            { type: "run", content: [{ type: "text", text: "😀Note" }] },
          ],
        },
      ] satisfies Paragraph[];
      if (kind === "footnote")
        source.package.footnotes = [{ type: kind, id: 12, content }];
      else source.package.endnotes = [{ type: kind, id: 12, content }];
      const session = createCanonicalSession(source).unwrap();
      const initial = structuredClone(session.document);
      const story = { kind, id: 12 };
      const projection = session.projectStory(story).unwrap();
      for (const position of [1, 2, 4, 5, 6, 7, 8]) {
        const address = projection.addressAt(position).unwrap();
        expect(projection.positionAt(address).unwrap()).toBe(position);
      }
      expect(projection.addressAt(3).isErr()).toBe(true);
      const afterMarker = projection
        .positionAt({ story, blockId: "34567890", offset: 0 })
        .unwrap();
      expect(afterMarker).toBe(2);
      const deletingState = (position: number) =>
        EditorState.create({
          schema,
          doc: projection.doc,
          selection: TextSelection.create(projection.doc, position),
        });
      expect(deletionRange(deletingState(2), "forward").unwrap()).toEqual({
        from: 2,
        to: 4,
      });
      expect(deletionRange(deletingState(4), "backward").unwrap()).toEqual({
        from: 2,
        to: 4,
      });
      expect(deletionRange(deletingState(2), "backward").isErr()).toBe(true);
      expect(deletionRange(deletingState(1), "forward").isErr()).toBe(true);
      let state = EditorState.create({
        schema,
        doc: projection.doc,
        selection: TextSelection.create(projection.doc, afterMarker),
      });
      state = accept(
        state,
        session
          .prepareReplace(state, { from: 2, to: 2, text: "x", story })
          .unwrap(),
      );
      expect(state.selection.from).toBe(3);
      expect(state.doc.firstChild?.firstChild?.type.name).toBe("noteMarker");
      expect(state.doc.textContent).toBe("x😀Note");
      const edited = structuredClone(session.document);
      state = accept(state, session.prepareUndo(state, story).unwrap());
      expect(session.document).toStrictEqual(initial);
      state = accept(state, session.prepareRedo(state, story).unwrap());
      expect(session.document).toStrictEqual(edited);
      expect(state.selection.from).toBe(3);
    },
  );

  test.each(["editing", "suggesting"] as const)(
    "a footnote replacement covering only its automatic marker is noChange in %s mode",
    (mode) => {
      const source = seed("Body");
      source.package.footnotes = [
        {
          type: "footnote",
          id: 12,
          content: [
            {
              type: "paragraph",
              paraId: "34567890",
              content: [
                {
                  type: "run",
                  content: [{ type: "noteMarker", kind: "footnote" }],
                },
              ],
            },
          ],
        },
      ];
      const session = createCanonicalSession(source).unwrap();
      session.setMode(
        mode === "editing"
          ? { type: "editing" }
          : { type: "suggesting", author: "Reviewer" },
      );
      const story = { kind: "footnote", id: 12 } as const;
      const state = EditorState.create({
        schema,
        doc: session.projectStory(story).unwrap().doc,
      });
      const result = session.prepareReplace(state, {
        from: 1,
        to: 2,
        text: "",
        story,
      });
      expect(result.isErr()).toBe(true);
      if (result.isErr()) expect(result.error.reason).toBe("noChange");
      expect(session.version).toBe(0);
      expect(session.canUndo).toBe(false);
    },
  );

  test.each(["editing", "suggesting"] as const)(
    "typing over a footnote's automatic marker keeps the marker and inserts the text in %s mode",
    (mode) => {
      const source = seed("Body");
      source.package.footnotes = [
        {
          type: "footnote",
          id: 12,
          content: [
            {
              type: "paragraph",
              paraId: "34567890",
              content: [
                {
                  type: "run",
                  content: [{ type: "noteMarker", kind: "footnote" }],
                },
              ],
            },
          ],
        },
      ];
      const session = createCanonicalSession(source).unwrap();
      session.setMode(
        mode === "editing"
          ? { type: "editing" }
          : { type: "suggesting", author: "Reviewer" },
      );
      const story = { kind: "footnote", id: 12 } as const;
      const state = EditorState.create({
        schema,
        doc: session.projectStory(story).unwrap().doc,
      });
      accept(
        state,
        session
          .prepareReplace(state, { from: 1, to: 2, text: "hello", story })
          .unwrap(),
      );
      const note = JSON.stringify(session.document.package.footnotes?.at(0));
      expect(note).toContain('"noteMarker"');
      expect(note).toContain("hello");
      expect(session.canUndo).toBe(true);
    },
  );

  test("canonical input sequences keep the projection, inverse history and refusal atomic", async () => {
    await assertProperty(
      fc.asyncProperty(
        seedArbitrary,
        fc.array(seedArbitrary, { minLength: 18, maxLength: 24 }),
        async (generated, inputs) => {
          const parsed = await fixture({
            ...generated,
            container: "body",
            nesting: "plain",
          });
          const session = createCanonicalSession(
            normalizeForOps({
              ...parsed,
              package: {
                ...parsed.package,
                document: {
                  ...parsed.package.document,
                  sections: undefined,
                  content: parsed.package.document.content
                    .filter((block) => block.type === "paragraph")
                    .map((paragraph) =>
                      Object.assign({}, paragraph, {
                        content: [...generated.text].map(
                          (text, index) =>
                            ({
                              type: "run",
                              formatting:
                                index % 2 === 0
                                  ? { bold: true }
                                  : { italic: true },
                              content: [{ type: "text", text }],
                            }) satisfies Run,
                        ),
                      }),
                    ),
                },
              },
            }),
          ).unwrap();
          let state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          const initial = session.document;
          const journal: {
            before: Document;
            after: Document;
            preSelection: ReturnType<typeof state.selection.toJSON>;
            postSelection: ReturnType<typeof state.selection.toJSON>;
          }[] = [];
          const kinds = [
            "insert",
            "delete",
            "replace",
            "reject",
            "op-refusal",
            "projection-refusal",
            "plugin-filter",
            "plugin-append",
            "plugin-throw",
          ] as const;
          const exercised = new Set<(typeof kinds)[number]>();
          for (const [index, input] of inputs.entries()) {
            const kind = itemAt(kinds, index % kinds.length);
            exercised.add(kind);
            const paragraph =
              session.projection.paragraph(FIRST_ID) ??
              panic("Generated paragraph disappeared");
            const gaps = [paragraph.start];
            let offset = paragraph.start;
            for (const character of paragraph.text) {
              offset += character.length;
              gaps.push(offset);
            }
            const anchorIndex = input.offset % gaps.length;
            let headIndex = (input.offset + input.text.length) % gaps.length;
            if (headIndex === anchorIndex && gaps.length > 1)
              headIndex = (headIndex + 1) % gaps.length;
            const anchor = itemAt(gaps, anchorIndex);
            const head = kind === "insert" ? anchor : itemAt(gaps, headIndex);
            const from = Math.min(anchor, head);
            const to = Math.max(anchor, head);
            state = state.apply(
              state.tr.setSelection(
                TextSelection.create(
                  state.doc,
                  input.italic ? head : anchor,
                  input.italic ? anchor : head,
                ),
              ),
            );
            const before = readModel(session.document);
            const preSelection = state.selection.toJSON();
            const version = session.version;
            if (kind !== "insert" && kind !== "delete" && kind !== "replace") {
              const projection = session.projection;
              const history = { undo: session.canUndo, redo: session.canRedo };
              const validInput = { from, to, text: input.insertion };
              switch (kind) {
                case "reject": {
                  const invalidText =
                    input.offset % 2 === 0 ? `${input.insertion}\n` : "\ud800";
                  expect(
                    session
                      .prepareReplace(state, { from, to, text: invalidText })
                      .isErr(),
                  ).toBe(true);
                  break;
                }
                case "op-refusal": {
                  const apply = documentOps.applyDocumentOps;
                  const injected = spyOn(
                    documentOps,
                    "applyDocumentOps",
                  ).mockImplementation((document, ops) =>
                    apply(document, [
                      ...ops,
                      {
                        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                        from: {
                          story: OP_STORIES.MAIN,
                          blockId: FIRST_ID,
                          offset: Number.MAX_SAFE_INTEGER - 1,
                        },
                        to: {
                          story: OP_STORIES.MAIN,
                          blockId: FIRST_ID,
                          offset: Number.MAX_SAFE_INTEGER,
                        },
                      },
                    ]),
                  );
                  try {
                    const prepared = session.prepareReplace(state, validInput);
                    expect(injected).toHaveBeenCalledTimes(1);
                    expect(prepared.isErr()).toBe(true);
                  } finally {
                    injected.mockRestore();
                  }
                  break;
                }
                case "projection-refusal": {
                  const injected = spyOn(
                    conversion,
                    "toProseDoc",
                  ).mockReturnValue(
                    schema.node("doc", null, [
                      schema.node(
                        "paragraph",
                        { paraId: FIRST_ID },
                        schema.text("foreign"),
                      ),
                    ]),
                  );
                  try {
                    const prepared = session.prepareReplace(state, validInput);
                    expect(injected).toHaveBeenCalledTimes(1);
                    expect(prepared.isErr()).toBe(true);
                  } finally {
                    injected.mockRestore();
                  }
                  break;
                }
                case "plugin-filter":
                case "plugin-append":
                case "plugin-throw": {
                  const plugin = (() => {
                    switch (kind) {
                      case "plugin-filter":
                        return new Plugin({ filterTransaction: () => false });
                      case "plugin-append":
                        return new Plugin({
                          appendTransaction: (
                            _transactions,
                            _oldState,
                            nextState,
                          ) => nextState.tr.insertText(input.insertion, from),
                        });
                      case "plugin-throw":
                        return new Plugin({
                          filterTransaction: () => {
                            throw new TypeError(
                              "Generated plugin staging refusal",
                            );
                          },
                        });
                      default: {
                        const unreachable: never = kind;
                        return panic(`Unknown generated plugin ${unreachable}`);
                      }
                    }
                  })();
                  const stagedState = state.reconfigure({ plugins: [plugin] });
                  const commit = session
                    .prepareReplace(stagedState, validInput)
                    .unwrap();
                  expect(
                    publishCanonicalProjection({
                      state: stagedState,
                      commit,
                      session,
                    }).isErr(),
                  ).toBe(true);
                  expect(stagedState.doc).toBe(state.doc);
                  expect(stagedState.selection.toJSON()).toEqual(preSelection);
                  break;
                }
                default: {
                  const unreachable: never = kind;
                  panic(`Unknown generated refusal ${unreachable}`);
                }
              }
              expect(session.document).toBe(before);
              expect(session.projection).toBe(projection);
              expect(session.version).toBe(version);
              expect(state.selection.toJSON()).toEqual(preSelection);
              expect({ undo: session.canUndo, redo: session.canRedo }).toEqual(
                history,
              );
              continue;
            }
            const text = kind === "delete" ? "" : input.insertion;
            const commit = session
              .prepareReplace(state, { from, to, text })
              .unwrap();
            expect(session.document).toBe(before);
            expect(session.version).toBe(version);
            expect(commit.transaction.getMeta("addToHistory")).toBe(false);
            state = publishCanonicalProjection({
              state,
              commit,
              session,
            }).unwrap().state;
            expect(session.version).toBe(version + 1);
            expect(state.doc.eq(toProseDoc(readModel(session.document)))).toBe(
              true,
            );
            expect(state.doc.eq(session.projection.doc)).toBe(true);
            expect(state.selection.from).toBe(from + text.length);
            expect(state.selection.to).toBe(from + text.length);
            journal.push({
              before,
              after: readModel(session.document),
              preSelection,
              postSelection: state.selection.toJSON(),
            });
          }
          expect([...exercised].sort()).toEqual([...kinds].sort());
          for (const entry of journal.toReversed()) {
            const version = session.version;
            const commit = session.prepareUndo(state).unwrap();
            state = publishCanonicalProjection({
              state,
              commit,
              session,
            }).unwrap().state;
            expect(session.document).toStrictEqual(entry.before);
            expect(state.selection.toJSON()).toEqual(entry.preSelection);
            expect(session.version).toBe(version + 1);
            expect(state.doc.eq(toProseDoc(readModel(session.document)))).toBe(
              true,
            );
          }
          expect(session.document).toStrictEqual(initial);
          expect(session.canUndo).toBe(false);
          for (const entry of journal) {
            const version = session.version;
            const commit = session.prepareRedo(state).unwrap();
            state = publishCanonicalProjection({
              state,
              commit,
              session,
            }).unwrap().state;
            expect(session.document).toStrictEqual(entry.after);
            expect(state.selection.toJSON()).toEqual(entry.postSelection);
            expect(session.version).toBe(version + 1);
            expect(state.doc.eq(toProseDoc(readModel(session.document)))).toBe(
              true,
            );
          }
          expect(session.canRedo).toBe(false);
        },
      ),
      {
        numRuns: 40,
        id: "canonical input sequences keep the projection, inverse history and refusal atomic",
      },
    );
  });

  test("host seed and style mutations cannot change the authority or its inverses", () => {
    const document = seed();
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Seed paragraph unavailable");
    paragraph.formatting = { styleId: "HostStyle" };
    const authoredStyle = { italic: true };
    const hostStyles = {
      styles: [{ styleId: "HostStyle", type: "paragraph", rPr: authoredStyle }],
    } satisfies StyleDefinitions;
    const session = createCanonicalSession(document, hostStyles).unwrap();
    const initial = structuredClone(session.document);
    const initialProjection = session.projection.doc;
    const run = paragraph.content.at(0);
    if (run?.type !== "run") panic("Seed run unavailable");
    const leaf = run.content.at(0);
    if (leaf?.type !== "text") panic("Seed text unavailable");
    leaf.text = "host mutation";
    run.formatting = { bold: false };
    const hostStyle = hostStyles.styles.at(0);
    if (!hostStyle) panic("Host style unavailable");
    hostStyle.rPr.italic = false;
    expect(session.document).toStrictEqual(initial);
    expect(session.projection.doc).toBe(initialProjection);
    let state = stateFor(session);
    state = publishCanonicalProjection({
      state,
      session,
      commit: session
        .prepareReplace(state, { from: 1, to: 1, text: "X" })
        .unwrap(),
    }).unwrap().state;
    expect(
      state.doc.eq(
        toProseDoc(readModel(session.document), {
          styles: {
            styles: [
              {
                styleId: "HostStyle",
                type: "paragraph",
                rPr: { italic: true },
              },
            ],
          },
        }),
      ),
    ).toBe(true);
    state = publishCanonicalProjection({
      state,
      session,
      commit: session.prepareUndo(state).unwrap(),
    }).unwrap().state;
    expect(session.document).toStrictEqual(initial);
    expect(state.doc.eq(initialProjection)).toBe(true);
  });

  test("replacement stages immutable model/history and exact inverse restores IDs and selection", () => {
    const session = createCanonicalSession(seed()).unwrap();
    const original = session.document;
    let state = stateFor(session);
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 6, 2)),
    );
    const selected = state.selection.toJSON();
    const commit = session
      .prepareReplace(state, { from: 2, to: 6, text: "XY" })
      .unwrap();
    expect(session.document).toBe(original);
    expect(session.version).toBe(0);
    expect(session.canUndo).toBe(false);
    expect(commit.transaction.getMeta("addToHistory")).toBe(false);
    state = accept(state, commit);
    const edited = session.document;
    expect(state.doc.textContent).toBe("aXYd");
    expect(session.canUndo).toBe(true);
    expect(session.version).toBe(1);
    expect(state.selection.from).toBe(4);
    expect(commit.touched.modified).toEqual(["12345678"]);
    const unaffected = original.package.document.content.at(1);
    expect(edited.package.document.content.at(1)).toBe(unaffected);

    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(original);
    expect(state.selection.toJSON()).toEqual(selected);
    expect(session.canRedo).toBe(true);
    expect(session.version).toBe(2);
    state = accept(state, session.prepareRedo(state).unwrap());
    expect(session.document).toStrictEqual(edited);
    expect(state.doc.eq(session.projection.doc)).toBe(true);
    expect(state.selection.from).toBe(4);
    expect(session.version).toBe(3);
  });

  test("activation rejects absent/duplicate identities and unsupported leaves", () => {
    const unsupported: Document[] = [
      {
        package: {
          document: { content: [{ type: "paragraph", content: [] }] },
        },
      },
      {
        package: {
          document: {
            content: [
              { type: "paragraph", paraId: "12345678", content: [] },
              { type: "paragraph", paraId: "12345678", content: [] },
            ],
          },
        },
      },
      seed("bad\ud800"),
      seed("bad\u0000"),
    ];
    for (const document of unsupported)
      expect(createCanonicalSession(document).isErr()).toBe(true);
  });

  test("activation gives a header with no blocks the empty paragraph a caret goes in", () => {
    const session = createCanonicalSession({
      package: {
        ...seed().package,
        headers: new Map([
          ["rId1", { type: "header", hdrFtrType: "default", content: [] }],
        ]),
      },
    }).unwrap();
    expect(
      session.document.package.headers
        ?.get("rId1")
        ?.content.map(({ type }) => type),
    ).toEqual(["paragraph"]);
  });

  test("activation refuses a document before normalizing its list paragraphs", () => {
    const paragraph: Paragraph = {
      type: "paragraph",
      paraId: "34567890",
      formatting: { numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }) },
      content: [
        { type: "run", content: [{ type: "text", text: "Nested list" }] },
      ],
    };
    const document = seed("Body");
    // An unstructured field character has no canonical projection; refusing
    // it must leave the list paragraph before it unnormalized.
    document.package.document.content.push(
      {
        type: "blockCustomXml",
        openingXml: '<w:customXml w:element="clause">',
        closingXml: "</w:customXml>",
        content: [paragraph],
      },
      {
        type: "paragraph",
        paraId: "45678901",
        content: [
          { type: "run", content: [{ type: "fieldChar", charType: "begin" }] },
        ],
      },
    );
    const original = structuredClone(document);
    const result = createCanonicalSession(document);
    expect(result.isErr()).toBe(true);
    if (result.isErr()) {
      expect(result.error).toBeInstanceOf(CanonicalSessionError);
      expect(result.error.message).toBe(
        "Canonical editing cannot preserve unstructured field instructions; a structured field is required.",
      );
    }
    expect(document).toStrictEqual(original);
  });

  test("stored formatting authors the next insertion and undo restores the unformatted model", () => {
    const session = createCanonicalSession(seed("plain")).unwrap();
    let state = stateFor(session);
    const original = session.document;
    const italic =
      schema.marks["italic"]?.create() ?? panic("Italic mark is unavailable.");
    state = state.apply(state.tr.setStoredMarks([italic]));
    state = accept(
      state,
      session.prepareReplace(state, { from: 1, to: 1, text: "X" }).unwrap(),
    );
    const paragraph = session.document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph")
      return panic("Formatted input lost its paragraph.");
    const inserted = paragraph.content.at(0);
    expect(
      inserted?.type === "run" ? inserted.formatting?.italic : undefined,
    ).toBe(true);
    expect(state.doc.textContent).toBe("Xplain");
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(original);
    expect(state.selection.head).toBe(1);
  });

  test("stored mark changes preserve authored properties and explicitly clear removed marks", async () => {
    const assertStoredMarkTransition = ({
      sourceStyle,
      destinationStyle,
    }: {
      sourceStyle: string | undefined;
      destinationStyle: string | undefined;
    }) => {
      const document = seed("plain");
      const paragraph = document.package.document.content.at(0);
      if (paragraph?.type !== "paragraph")
        panic("The formatting fixture needs a paragraph.");
      const run = paragraph.content.at(0);
      if (run?.type !== "run") panic("The formatting fixture needs a run.");
      run.formatting = {
        ...(sourceStyle === undefined ? {} : { styleId: sourceStyle }),
        bold: true,
        boldCs: false,
        noProof: true,
        fontFamily: { ascii: "Folio Custom", cs: "Folio Script" },
        language: { val: "fr-FR", bidi: "ar-SA" },
      };
      for (const mode of [
        { type: "editing" },
        { type: "suggesting", author: "Author" },
      ] as const) {
        const session = createCanonicalSession(document).unwrap();
        session.setMode(mode);
        let state = stateFor(session);
        const original = session.document;
        const italic =
          schema.marks["italic"]?.create() ??
          panic("Italic mark is unavailable.");
        const bold = schema.marks["bold"] ?? panic("Bold mark is unavailable.");
        const characterStyle =
          schema.marks["characterStyle"] ??
          panic("Character style mark is unavailable.");
        const transaction = state.tr
          .addStoredMark(italic)
          .removeStoredMark(bold);
        if (destinationStyle === undefined)
          transaction.removeStoredMark(characterStyle);
        else
          transaction.addStoredMark(
            characterStyle.create({ styleId: destinationStyle }),
          );
        state = state.apply(transaction);
        state = accept(
          state,
          session.prepareReplace(state, { from: 1, to: 1, text: "X" }).unwrap(),
        );
        const authored = readModel(
          session.document,
        ).package.document.content.at(0);
        if (authored?.type !== "paragraph")
          panic("Stored-mark input lost its paragraph.");
        const authoredRuns = authored.content.flatMap((item) =>
          item.type === "insertion" ? item.content : [item],
        );
        const inserted = authoredRuns.find(
          (item) =>
            item.type === "run" &&
            item.content.some(
              (leaf) => leaf.type === "text" && leaf.text === "X",
            ),
        );
        if (inserted?.type !== "run")
          panic("Stored-mark input lost its authored run.");
        assertExactModel(inserted.formatting, {
          ...(destinationStyle === undefined
            ? {}
            : { styleId: destinationStyle }),
          boldCs: false,
          noProof: true,
          italic: true,
          fontFamily: { ascii: "Folio Custom", cs: "Folio Script" },
          language: { val: "fr-FR", bidi: "ar-SA" },
        });
        const edited = session.document;
        state = accept(state, session.prepareUndo(state).unwrap());
        assertExactModel(session.document, original);
        state = accept(state, session.prepareRedo(state).unwrap());
        assertExactModel(session.document, edited);
      }
    };
    assertStoredMarkTransition({
      sourceStyle: "SourceStyle",
      destinationStyle: "DestinationStyle",
    });
    await assertProperty(
      fc.property(
        fc.constantFrom(undefined, "SourceStyle", "DestinationStyle"),
        fc.array(
          fc.record({
            destinationStyle: fc.constantFrom(
              undefined,
              "SourceStyle",
              "DestinationStyle",
            ),
            target: fc.constantFrom("offset", "surrogate"),
            offset: fc.nat(500),
          }),
          { minLength: 8, maxLength: 12 },
        ),
        (sourceStyle, trace) => {
          const document = seed("p😀lain");
          const paragraph = document.package.document.content.at(0);
          if (paragraph?.type !== "paragraph")
            panic("Style trace needs a paragraph.");
          const run = paragraph.content.at(0);
          if (run?.type !== "run") panic("Style trace needs a run.");
          run.formatting = {
            ...(sourceStyle === undefined ? {} : { styleId: sourceStyle }),
            bold: true,
            boldCs: false,
            noProof: true,
            fontFamily: { ascii: "Folio Custom", cs: "Folio Script" },
            language: { val: "fr-FR", bidi: "ar-SA" },
          };
          for (const mode of [
            { type: "editing" },
            { type: "suggesting", author: "Author" },
          ] as const) {
            const session = createCanonicalSession(document).unwrap();
            session.setMode(mode);
            let state = stateFor(session);
            const snapshots = [session.document];
            let expectedRefusals = 0;
            const refusals = { refused: 0, noChange: 0 };
            for (const [index, input] of trace.entries()) {
              const pmParagraph = state.doc.firstChild;
              if (pmParagraph === null)
                panic("Style trace lost its projection paragraph.");
              const text = pmParagraph.textContent;
              const offset =
                input.target === "surrogate"
                  ? text.indexOf("😀") + 1
                  : input.offset % (text.length + 1);
              const legalGaps = new Set([0]);
              let physicalOffset = 0;
              for (const character of text) {
                physicalOffset += character.length;
                legalGaps.add(physicalOffset);
              }
              const position = 1 + offset;
              state = state.apply(
                state.tr.setSelection(
                  TextSelection.create(state.doc, position),
                ),
              );
              const italic =
                schema.marks["italic"] ?? panic("Italic mark is unavailable.");
              const bold =
                schema.marks["bold"] ?? panic("Bold mark is unavailable.");
              const characterStyle =
                schema.marks["characterStyle"] ??
                panic("Character style mark is unavailable.");
              const transaction = state.tr
                .addStoredMark(italic.create())
                .removeStoredMark(bold);
              if (input.destinationStyle === undefined)
                transaction.removeStoredMark(characterStyle);
              else
                transaction.addStoredMark(
                  characterStyle.create({ styleId: input.destinationStyle }),
                );
              state = state.apply(transaction);
              const before = session.document;
              const projection = session.projection;
              const version = session.version;
              const token = `X${index}X`;
              const prepared = session.prepareReplace(state, {
                from: position,
                to: position,
                text: token,
              });
              if (!legalGaps.has(offset)) {
                expectedRefusals += 1;
                if (prepared.isOk())
                  panic("A style trace accepted an interior surrogate cut.");
                refusals[prepared.error.reason] += 1;
                expect(prepared.error.reason).toBe("refused");
                assertExactModel(session.document, before);
                expect(session.projection).toBe(projection);
                expect(session.version).toBe(version);
                expect(session.canUndo).toBe(snapshots.length > 1);
              } else {
                if (prepared.isErr()) refusals[prepared.error.reason] += 1;
                state = accept(state, prepared.unwrap());
                const authored = readModel(
                  session.document,
                ).package.document.content.at(0);
                if (authored?.type !== "paragraph")
                  panic("Style trace lost its authored paragraph.");
                const insertedRuns: Run[] = [];
                visitParagraphRuns(authored, (candidate) => {
                  if (
                    candidate.content.some(
                      (leaf) =>
                        leaf.type === "text" && leaf.text.includes(token),
                    )
                  )
                    insertedRuns.push(candidate);
                });
                expect(insertedRuns).toHaveLength(1);
                const inserted = insertedRuns.at(0);
                if (inserted === undefined)
                  panic("Style trace lost its inserted text.");
                assertExactModel(inserted.formatting, {
                  ...(input.destinationStyle === undefined
                    ? {}
                    : { styleId: input.destinationStyle }),
                  boldCs: false,
                  noProof: true,
                  italic: true,
                  fontFamily: { ascii: "Folio Custom", cs: "Folio Script" },
                  language: { val: "fr-FR", bidi: "ar-SA" },
                });
                const after = session.document;
                state = accept(state, session.prepareUndo(state).unwrap());
                assertExactModel(session.document, before);
                state = accept(state, session.prepareRedo(state).unwrap());
                assertExactModel(session.document, after);
                snapshots.push(after);
              }
            }
            assertExactModel(refusals, {
              refused: expectedRefusals,
              noChange: 0,
            });
            for (let index = snapshots.length - 2; index >= 0; index -= 1) {
              state = accept(state, session.prepareUndo(state).unwrap());
              assertExactModel(session.document, snapshots.at(index));
            }
            for (const expected of snapshots.slice(1)) {
              state = accept(state, session.prepareRedo(state).unwrap());
              assertExactModel(session.document, expected);
            }
          }
        },
      ),
      {
        numRuns: 30,
        id: "stored mark changes preserve authored properties and explicitly clear removed marks",
      },
    );
  });

  test("rejection leaves canonical model, projection, version and journal unchanged", () => {
    const session = createCanonicalSession(seed()).unwrap();
    const state = stateFor(session);
    const original = session.document;
    const projection = session.projection;
    const attempts = [
      { from: 4, to: 4, text: "X" }, // Inside the emoji's UTF-16 pair.
      { from: 2, to: 3, text: "\n" },
      { from: 2, to: 3, text: "\ud800" },
      { from: 2, to: 3, text: "\u0000" },
      { from: 3, to: 2, text: "X" },
    ];
    for (const input of attempts)
      expect(session.prepareReplace(state, input).isErr()).toBe(true);
    const stale = state.apply(state.tr.insertText("outside", 1));
    expect(
      session.prepareReplace(stale, { from: 1, to: 1, text: "X" }).isErr(),
    ).toBe(true);
    expect(session.document).toBe(original);
    expect(session.projection).toBe(projection);
    expect(session.version).toBe(0);
    expect(session.canUndo).toBe(false);
    expect(session.canRedo).toBe(false);
  });

  test("authorization uses private identity, expires after publish and rejects another session", () => {
    const session = createCanonicalSession(seed()).unwrap();
    const other = createCanonicalSession(seed()).unwrap();
    const state = stateFor(session);
    const commit = session
      .prepareReplace(state, { from: 1, to: 1, text: "X" })
      .unwrap();
    const spoofed = state.tr
      .insertText("outside", 1)
      .setMeta(CANONICAL_PROJECTION_META, {
        type: "canonical",
        origin: "input",
        version: 1,
      });
    expect(isCanonicalProjectionTransaction(spoofed, session)).toBe(false);
    expect(isCanonicalProjectionTransaction(commit.transaction, other)).toBe(
      false,
    );
    expect(isCanonicalProjectionTransaction(commit.transaction, session)).toBe(
      true,
    );
    accept(state, commit);
    expect(isCanonicalProjectionTransaction(commit.transaction, session)).toBe(
      false,
    );
    expect(commit.publish().isErr()).toBe(true);
  });

  test("staged commits become stale and new input after undo invalidates redo", () => {
    const session = createCanonicalSession(seed()).unwrap();
    let state = stateFor(session);
    const first = session
      .prepareReplace(state, { from: 1, to: 1, text: "X" })
      .unwrap();
    const stale = session
      .prepareReplace(state, { from: 1, to: 1, text: "Y" })
      .unwrap();
    state = accept(state, first);
    expect(stale.publish().isErr()).toBe(true);
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.canRedo).toBe(true);
    state = accept(
      state,
      session.prepareReplace(state, { from: 1, to: 1, text: "Z" }).unwrap(),
    );
    expect(session.canRedo).toBe(false);
    expect(session.prepareRedo(state).isErr()).toBe(true);
    expect(state.doc.textContent).toBe("Zab😀cd");
  });

  test("plain address map round-trips every code-point gap including empty paragraphs", () => {
    const session = createCanonicalSession(seed()).unwrap();
    for (const position of [1, 2, 3, 5, 6, 7, 9]) {
      const address = session.projection.addressAt(position).unwrap();
      expect(session.projection.positionAt(address).unwrap()).toBe(position);
    }
    expect(session.projection.addressAt(4).isErr()).toBe(true);
  });

  test("mutating an authorized projection transaction invalidates it atomically", () => {
    const session = createCanonicalSession(seed()).unwrap();
    const original = session.document;
    const state = stateFor(session);
    const commit = session
      .prepareReplace(state, { from: 1, to: 1, text: "X" })
      .unwrap();
    expect(isCanonicalProjectionTransaction(commit.transaction, session)).toBe(
      true,
    );
    commit.transaction.insertText("outside", 1);
    expect(isCanonicalProjectionTransaction(commit.transaction, session)).toBe(
      false,
    );
    expect(commit.publish().isErr()).toBe(true);
    expect(session.document).toBe(original);
    expect(session.version).toBe(0);
    expect(session.canUndo).toBe(false);
  });

  test("replacement inherits the first replaced authored run even when it is removed", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "12345678",
              content: [
                {
                  type: "run",
                  formatting: { bold: true },
                  content: [{ type: "text", text: "ab" }],
                },
                {
                  type: "run",
                  formatting: { italic: true },
                  content: [{ type: "text", text: "cd" }],
                },
              ],
            },
          ],
        },
      },
    };
    const session = createCanonicalSession(document).unwrap();
    let state = stateFor(session);
    state = accept(
      state,
      session.prepareReplace(state, { from: 1, to: 3, text: "X" }).unwrap(),
    );
    expect(state.doc.textContent).toBe("Xcd");
    expect(
      state.doc
        .resolve(1)
        .nodeAfter?.marks.some((mark) => mark.type.name === "bold"),
    ).toBe(true);
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document.package.document.content).toEqual(
      document.package.document.content,
    );
  });

  test("normalization, text replacement, undo and redo preserve private paragraph-property provenance", () => {
    const document = seed();
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph")
      throw new TypeError("The fixture needs a paragraph.");
    const xml = "<w:pPr><w:keepNext/><w:contextualSpacing/></w:pPr>";
    assignParagraphPropertySource(paragraph, xml);
    assignDocumentParagraphPropertySourceContract(document, "a".repeat(64));
    paragraph.content.push({ type: "run", content: [] }); // Forces normalization to replace the paragraph.
    const contract = getDocumentParagraphPropertySourceContract(document);
    const token = getParagraphPropertySourceToken(paragraph);
    const session = createCanonicalSession(document).unwrap();
    let state = stateFor(session);
    const check = () => {
      const current = readModel(session.document).package.document.content.at(
        0,
      );
      if (current?.type !== "paragraph")
        throw new TypeError("The session lost its paragraph.");
      expect(getParagraphPropertySource(current)?.xml).toBe(xml);
      expect(getParagraphPropertySourceToken(current)).toBe(token);
      expect(
        getDocumentParagraphPropertySourceContract(readModel(session.document)),
      ).toBe(contract);
      expect(
        paragraphPropertySourceBelongsToDocument(
          current,
          readModel(session.document),
        ),
      ).toBe(true);
    };
    check();
    state = accept(
      state,
      session.prepareReplace(state, { from: 2, to: 3, text: "X" }).unwrap(),
    );
    check();
    state = accept(state, session.prepareUndo(state).unwrap());
    check();
    state = accept(state, session.prepareRedo(state).unwrap());
    check();
    expect(state.doc.eq(session.projection.doc)).toBe(true);
  });

  test("deletion consumes emoji and combining graphemes without joining paragraphs", () => {
    const session = createCanonicalSession(seed("A😀éB")).unwrap();
    let state = stateFor(session);
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 4)),
    );
    expect(deletionRange(state, "backward").unwrap()).toEqual({
      from: 2,
      to: 4,
    });
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 2)),
    );
    expect(deletionRange(state, "forward").unwrap()).toEqual({
      from: 2,
      to: 4,
    });
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 6)),
    );
    expect(deletionRange(state, "backward").unwrap()).toEqual({
      from: 4,
      to: 6,
    });
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 5)),
    );
    expect(deletionRange(state, "backward").isErr()).toBe(true);
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 1)),
    );
    expect(deletionRange(state, "backward").isErr()).toBe(true);
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 7)),
    );
    expect(deletionRange(state, "forward").isErr()).toBe(true);
  });
});

describe("canonical tracked input", () => {
  test("direction reversal deletes the adjacent visible character across retained deletion runs and bookmarks", async () => {
    const directions = ["backward", "forward"] as const;
    const ownerships = ["own", "existing", "other"] as const;
    const adjacentCharacters = ["\u00a0", "x"] as const;
    const bookmarkCases = [false, true] as const;
    type ReversalExample = [
      (typeof directions)[number],
      number,
      boolean,
      string,
      (typeof ownerships)[number],
    ];
    // Fast-check runs explicit examples before generated cases and prints the
    // complete tuple (direction, length, bookmarks, character, owner) on failure.
    const examples = directions.flatMap((direction) =>
      ownerships.flatMap((ownership) =>
        bookmarkCases.flatMap((bookmarks) =>
          adjacentCharacters.map(
            (adjacentText) =>
              [
                direction,
                4,
                bookmarks,
                adjacentText,
                ownership,
              ] satisfies ReversalExample,
          ),
        ),
      ),
    );
    await assertProperty(
      fc.property(
        fc.constantFrom(...directions),
        fc.integer({ min: 1, max: 8 }),
        fc.boolean(),
        fc.constantFrom(...adjacentCharacters),
        fc.constantFrom(...ownerships),
        (direction, deletedLength, bookmarks, adjacentText, ownership) => {
          const textRun = (text: string) =>
            ({
              type: "run",
              content: [{ type: "text", text }],
            }) satisfies Run;
          const adjacent =
            ownership === "existing"
              ? textRun(adjacentText)
              : ({
                  type: "insertion",
                  info: {
                    id: 41,
                    author: ownership === "own" ? "Reviewer" : "Other reviewer",
                    date: "2026-10-07T00:00:00Z",
                  },
                  content: [textRun(adjacentText)],
                } satisfies Paragraph["content"][number]);
          const originalText = "I".repeat(deletedLength);
          const original = [
            ...(bookmarks
              ? [{ type: "bookmarkStart" as const, id: 17, name: "retained" }]
              : []),
            { ...textRun(originalText), formatting: { bold: true } },
            ...(bookmarks ? [{ type: "bookmarkEnd" as const, id: 17 }] : []),
          ];
          const validDocument = {
            package: {
              document: {
                content: [
                  {
                    type: "paragraph",
                    paraId: "12345678",
                    content: [
                      textRun("L"),
                      ...(direction === "backward"
                        ? [adjacent, ...original]
                        : [...original, adjacent]),
                      textRun("R"),
                    ],
                  },
                ],
              },
            },
          } satisfies Document;
          const session = createCanonicalSession(validDocument).unwrap();
          session.setMode({ type: "suggesting", author: "Reviewer" });
          let state = stateFor(session);
          const positions: number[] = [];
          state.doc.descendants((node, position) => {
            if (node.isText && node.text === originalText)
              positions.push(position);
          });
          const from = itemAt(positions, 0);
          const to = from + deletedLength;
          state = accept(
            state,
            session
              .prepareReplace(state, {
                from,
                to,
                text: "",
                semantic:
                  direction === "backward" ? "deleteForward" : "deleteBackward",
              })
              .unwrap(),
          );
          state = state.apply(
            state.tr.setSelection(
              TextSelection.create(
                state.doc,
                direction === "backward" ? to : from,
              ),
            ),
          );
          const beforeReversal = session.document;
          const range = deletionRange(state, direction).unwrap();
          state = accept(
            state,
            session
              .prepareReplace(state, {
                ...range,
                text: "",
                semantic:
                  direction === "backward" ? "deleteBackward" : "deleteForward",
              })
              .unwrap(),
          );
          expect(
            editorParagraphGroups(
              readModel(session.document),
              OP_STORIES.MAIN,
            ).map(({ text }) => text),
          ).toEqual(["LR"]);
          const paragraph = session.document.package.document.content.at(0);
          if (paragraph?.type !== "paragraph")
            panic("Reversal lost its paragraph.");
          expect(
            paragraph.content.filter(
              (item) =>
                item.type === "bookmarkStart" || item.type === "bookmarkEnd",
            ),
          ).toEqual(
            bookmarks
              ? [
                  { type: "bookmarkStart", id: 17, name: "retained" },
                  { type: "bookmarkEnd", id: 17 },
                ]
              : [],
          );
          const revisionIds = new Set<number>();
          const collect = (
            items: readonly DeepReadonly<Paragraph["content"][number]>[],
          ): void => {
            for (const item of items) {
              if (item.type !== "insertion" && item.type !== "deletion")
                continue;
              revisionIds.add(item.info.id);
              collect(item.content);
            }
          };
          collect(paragraph.content);
          for (const resolution of ["accept", "reject"] as const) {
            const resolved = createCanonicalSession(session.document).unwrap();
            let resolvedState = stateFor(resolved);
            resolvedState = accept(
              resolvedState,
              resolved
                .prepareResolve(resolvedState, {
                  revisionIds: [...revisionIds],
                  resolution,
                })
                .unwrap(),
            );
            const rejectedText =
              direction === "backward"
                ? `L${ownership === "existing" ? adjacentText : ""}${originalText}R`
                : `L${originalText}${ownership === "existing" ? adjacentText : ""}R`;
            expect(
              editorParagraphGroups(
                readModel(resolved.document),
                OP_STORIES.MAIN,
              ).map(({ text }) => text),
            ).toEqual([resolution === "accept" ? "LR" : rejectedText]);
            expect(resolvedState.doc.eq(resolved.projection.doc)).toBe(true);
          }
          state = accept(state, session.prepareUndo(state).unwrap());
          expect(session.document).toStrictEqual(beforeReversal);
          expect(state.doc.eq(session.projection.doc)).toBe(true);
        },
      ),
      {
        seed: 197,
        numRuns: 60,
        examples,
        id: "direction reversal deletes the adjacent visible character across retained deletion runs and bookmarks",
      },
    );
  });

  test("generated replacements lower tracked batches and resolution shares exact inverse history", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.array(
          fc.record({
            index: fc.nat(50),
            count: fc.nat(4),
            text: fc.constantFrom("", "x", "😀", "é"),
          }),
          { minLength: 8, maxLength: 18 },
        ),
        async (trace) => {
          const direct = createCanonicalSession(seed("A😀B")).unwrap();
          const tracked = createCanonicalSession(seed("A😀B")).unwrap();
          tracked.setMode({ type: "suggesting", author: "Author" });
          let directState = stateFor(direct);
          let trackedState = stateFor(tracked);
          const snapshots = [tracked.document];
          for (const input of trace) {
            const paragraph = readModel(
              tracked.document,
            ).package.document.content.at(0);
            if (paragraph?.type !== "paragraph")
              panic("Trace lost its paragraph");
            const gaps = [0];
            let offset = 0;
            for (const character of paragraphVisibleText(paragraph)) {
              offset += character.length;
              gaps.push(offset);
            }
            const startIndex = input.index % gaps.length;
            const from = itemAt(gaps, startIndex);
            const to = itemAt(
              gaps,
              Math.min(startIndex + input.count, gaps.length - 1),
            );
            if (from === to && input.text === "") continue;
            directState = accept(
              directState,
              direct
                .prepareReplace(directState, {
                  from: from + 1,
                  to: to + 1,
                  text: input.text,
                })
                .unwrap(),
            );
            trackedState = accept(
              trackedState,
              tracked
                .prepareReplace(trackedState, {
                  from: physicalOffsetAtVisibleOffset(paragraph, from) + 1,
                  to: physicalOffsetAtVisibleOffset(paragraph, to) + 1,
                  text: input.text,
                })
                .unwrap(),
            );
            expect(
              trackedState.doc.eq(toProseDoc(readModel(tracked.document))),
            ).toBe(true);
            snapshots.push(tracked.document);
          }
          const suggested = tracked.document;
          const revisions = new Set<number>();
          const scan = (value: unknown): void => {
            if (Array.isArray(value)) {
              for (const item of value) scan(item);
              return;
            }
            if (typeof value !== "object" || value === null) return;
            if (
              "info" in value &&
              typeof value.info === "object" &&
              value.info !== null &&
              "id" in value.info &&
              typeof value.info.id === "number"
            )
              revisions.add(value.info.id);
            for (const child of Object.values(value)) scan(child);
          };
          scan(suggested.package.document.content);
          for (const resolution of ["accept", "reject"] as const) {
            const resolved = createCanonicalSession(suggested).unwrap();
            let state = stateFor(resolved);
            const before = {
              document: resolved.document,
              projection: resolved.projection,
              selection: resolved.selection,
              version: resolved.version,
              canUndo: resolved.canUndo,
              canRedo: resolved.canRedo,
            };
            const prepared = resolved.prepareResolve(state, {
              revisionIds: [...revisions],
              resolution,
            });
            if (revisions.size === 0) {
              expect(prepared.isErr()).toBe(true);
              if (prepared.isOk()) panic("Empty review unexpectedly committed");
              expect(prepared.error.reason).toBe("noChange");
              expect(resolved.document).toBe(before.document);
              expect(resolved.projection).toBe(before.projection);
              expect(resolved.selection).toEqual(before.selection);
              expect(resolved.version).toBe(before.version);
              expect(resolved.canUndo).toBe(before.canUndo);
              expect(resolved.canRedo).toBe(before.canRedo);
            } else state = accept(state, prepared.unwrap());
            const expected =
              resolution === "accept" ? direct.document : snapshots.at(0);
            if (expected === undefined)
              panic("The resolution oracle lost its baseline.");
            expect(
              canonicalReviewBlocks(
                readModel(resolved.document).package.document.content,
              ),
            ).toEqual(
              canonicalReviewBlocks(
                readModel(expected).package.document.content,
              ),
            );
            if (revisions.size > 0) {
              state = accept(state, resolved.prepareUndo(state).unwrap());
              expect(resolved.document).toStrictEqual(suggested);
              state = accept(state, resolved.prepareRedo(state).unwrap());
            }
            expect(state.doc.eq(resolved.projection.doc)).toBe(true);
          }
          for (let index = snapshots.length - 2; index >= 0; index -= 1) {
            trackedState = accept(
              trackedState,
              tracked.prepareUndo(trackedState).unwrap(),
            );
            expect(tracked.document).toStrictEqual(snapshots.at(index));
          }
          for (let index = 1; index < snapshots.length; index += 1) {
            trackedState = accept(
              trackedState,
              tracked.prepareRedo(trackedState).unwrap(),
            );
            expect(tracked.document).toStrictEqual(snapshots.at(index));
          }
        },
      ),
      {
        numRuns: 30,
        id: "generated replacements lower tracked batches and resolution shares exact inverse history",
      },
    );
  });

  test("deleted text is skipped by subsequent character input and structural batches undo exactly", () => {
    const session = createCanonicalSession(seed("abcd")).unwrap();
    session.setMode({ type: "suggesting", author: "Author" });
    let state = stateFor(session);
    const baseline = session.document;
    state = accept(
      state,
      session.prepareReplace(state, { from: 2, to: 3, text: "" }).unwrap(),
    );
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 2)),
    );
    const next = deletionRange(state, "forward").unwrap();
    expect(next).toEqual({ from: 3, to: 4 });
    state = accept(
      state,
      session.prepareReplace(state, { ...next, text: "" }).unwrap(),
    );
    const beforeSplit = session.document;
    state = accept(state, session.prepareSplit(state).unwrap());
    const split = session.document;
    state = accept(state, session.prepareJoin(state, "backward").unwrap());
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(split);
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(beforeSplit);
    state = accept(state, session.prepareUndo(state).unwrap());
    state = accept(state, session.prepareUndo(state).unwrap());
    expect(session.document).toStrictEqual(baseline);
  });

  test.each(["backward", "forward"] as const)(
    "a tracked join followed by %s deletion consumes the visible character across the removed mark",
    (direction) => {
      const document = seed("ab");
      const second = document.package.document.content.at(1);
      if (second?.type !== "paragraph")
        panic("The join fixture lost its second paragraph.");
      second.content = [
        { type: "run", content: [{ type: "text", text: "cd" }] },
      ];
      const session = createCanonicalSession(document).unwrap();
      const baseline = session.document;
      session.setMode({ type: "suggesting", author: "Author" });
      let state = stateFor(session);
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, 5)),
      );
      state = accept(state, session.prepareJoin(state, "backward").unwrap());
      const joined = session.document;
      const caret = direction === "backward" ? 5 : 3;
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, caret)),
      );
      const range = deletionRange(state, direction).unwrap();
      expect(range).toEqual(
        direction === "backward" ? { from: 2, to: 3 } : { from: 5, to: 6 },
      );
      state = accept(
        state,
        session.prepareReplace(state, { ...range, text: "" }).unwrap(),
      );
      expect(
        editorParagraphGroups(readModel(session.document), OP_STORIES.MAIN).map(
          ({ text }) => text,
        ),
      ).toEqual([direction === "backward" ? "acd" : "abd"]);
      const suggested = session.document;
      const revisionIds = suggested.package.document.content.flatMap(
        (block) => {
          if (block.type !== "paragraph") return [];
          return [
            ...(block.pPrMark === undefined ? [] : [block.pPrMark.info.id]),
            ...block.content.flatMap((item) =>
              item.type === "deletion" ? [item.info.id] : [],
            ),
          ];
        },
      );
      for (const resolution of ["accept", "reject"] as const) {
        const resolved = createCanonicalSession(suggested).unwrap();
        let resolvedState = stateFor(resolved);
        resolvedState = accept(
          resolvedState,
          resolved
            .prepareResolve(resolvedState, { revisionIds, resolution })
            .unwrap(),
        );
        if (resolution === "accept") {
          expect(
            editorParagraphGroups(
              readModel(resolved.document),
              OP_STORIES.MAIN,
            ).map(({ text }) => text),
          ).toEqual([direction === "backward" ? "acd" : "abd"]);
        } else {
          expect(resolved.document.package.document.content).toEqual(
            baseline.package.document.content,
          );
        }
        resolvedState = accept(
          resolvedState,
          resolved.prepareUndo(resolvedState).unwrap(),
        );
        expect(resolved.document).toStrictEqual(suggested);
      }
      state = accept(state, session.prepareUndo(state).unwrap());
      expect(session.document).toStrictEqual(joined);
      state = accept(state, session.prepareUndo(state).unwrap());
      expect(session.document).toStrictEqual(baseline);
    },
  );
});

test.each([
  {
    name: "backward",
    direction: "backward",
    from: 5,
    to: 6,
    caret: 5,
    inside: 7,
  },
  {
    name: "forward",
    direction: "forward",
    from: 2,
    to: 3,
    caret: 2,
    inside: 1,
  },
] as const)(
  "a caret beside tracked-deleted text at a paragraph's edge joins $name",
  ({ direction, from, to, caret, inside }) => {
    const document = seed("ab");
    const second = document.package.document.content.at(1);
    if (second?.type !== "paragraph")
      panic("The fixture lost its second paragraph.");
    second.content = [{ type: "run", content: [{ type: "text", text: "cd" }] }];
    const session = createCanonicalSession(document).unwrap();
    session.setMode({ type: "suggesting", author: "Author" });
    let state = accept(
      stateFor(session),
      session
        .prepareReplace(stateFor(session), { from, to, text: "" })
        .unwrap(),
    );
    const at = (position: number) =>
      state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, position)),
      );
    // Visible text remains between this caret and the edge.
    const refused = session.prepareJoin(at(inside), direction);
    expect(refused.isErr()).toBe(true);
    if (refused.isErr()) expect(refused.error.reason).toBe("refused");
    state = at(caret);
    expect(isCanonicalJoinBoundary(state, direction)).toBe(true);
    expect(session.prepareJoin(state, direction).isOk()).toBe(true);
  },
);

test.each([
  ["deletion", ["abcd"]],
  ["insertion", ["a", "b", "cd"]],
] as const)(
  "accepting a tracked paragraph %s changes the save structure and a selective save keeps the result",
  async (change, expected) => {
    const document = seed("ab");
    const second = document.package.document.content.at(1);
    if (second?.type !== "paragraph")
      panic("The fixture lost its second paragraph.");
    second.content = [{ type: "run", content: [{ type: "text", text: "cd" }] }];
    const suggesting = createCanonicalSession(document).unwrap();
    suggesting.setMode({ type: "suggesting", author: "Author" });
    let state = stateFor(suggesting);
    if (change === "deletion") {
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, 5)),
      );
      accept(state, suggesting.prepareJoin(state, "backward").unwrap());
    } else {
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, 2)),
      );
      accept(state, suggesting.prepareSplit(state).unwrap());
    }
    const loaded = await parseDocx(
      await createDocx(readModel(suggesting.document)),
      {
        preloadFonts: false,
      },
    );
    const session = createCanonicalSession(loaded).unwrap();
    const revisionIds = session.document.package.document.content.flatMap(
      (block) => {
        if (block.type !== "paragraph") return [];
        return [
          ...(block.pPrMark === undefined ? [] : [block.pPrMark.info.id]),
          ...block.content.flatMap((item) =>
            item.type === "deletion" || item.type === "insertion"
              ? [item.info.id]
              : [],
          ),
        ];
      },
    );
    expect(revisionIds.length).toBeGreaterThan(0);
    const resolvedState = stateFor(session);
    accept(
      resolvedState,
      session
        .prepareResolve(resolvedState, { revisionIds, resolution: "accept" })
        .unwrap(),
    );
    const paragraphs = (value: Document) =>
      editorParagraphGroups(value, OP_STORIES.MAIN).map(({ text }) => text);
    expect(paragraphs(readModel(session.document))).toEqual(expected);
    const snapshot = session.captureSaveSnapshot();
    expect(snapshot.structure).toBe("changed");
    for (const mode of Object.values(FOLIO_DOCX_SERIALIZATION_MODE)) {
      const saved = await serializeCanonicalSave({
        snapshot,
        featureFlags: { selectiveSave: true },
        options: { mode },
      });
      const reopened = await parseDocx(saved.buffer, { preloadFonts: false });
      expect(paragraphs(reopened)).toEqual(expected);
    }
  },
);

test("a header text edit keeps the splice path, which writes the header part whole", () => {
  const document = seed("ab");
  document.package.headers = new Map([
    [
      "rIdHeader1",
      {
        type: "header",
        hdrFtrType: "default",
        content: [
          {
            type: "paragraph",
            paraId: "4ABC0001",
            content: [
              { type: "run", content: [{ type: "text", text: "Header" }] },
            ],
          },
        ],
      },
    ],
  ]);
  document.package.document.finalSectionProperties = {
    ...document.package.document.finalSectionProperties,
    headerReferences: [{ type: "default", rId: "rIdHeader1" }],
  };
  const session = createCanonicalSession(document).unwrap();
  expect(session.captureSaveSnapshot().structure).toBe("stable");
  const state = stateFor(session);
  const edit = session
    .prepareOperations(state, [
      {
        type: documentOps.DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: {
          story: { kind: "header", rId: "rIdHeader1" },
          blockId: "4ABC0001",
          offset: 0,
        },
        text: "New ",
      },
    ])
    .unwrap();
  edit.publish().unwrap();
  expect(session.captureSaveSnapshot().structure).toBe("stable");
});

test.each([true, false])(
  "header and note tables use document alignment precedence (%s)",
  (override) => {
    const part = (
      paraId: string,
    ): Document["package"]["document"]["content"] => [
      {
        type: "table",
        formatting: { styleId: "Banner" },
        columnWidths: [4000],
        rows: [
          {
            type: "tableRow",
            cells: [
              {
                type: "tableCell",
                content: [{ type: "paragraph", paraId, content: [] }],
              },
            ],
          },
        ],
      },
    ];
    const source = seed("Body");
    source.package.styles = {
      styles: [
        {
          type: "paragraph",
          styleId: "Normal",
          default: true,
          pPr: { alignment: "left" },
        },
        { type: "table", styleId: "Banner", pPr: { alignment: "center" } },
      ],
    };
    source.package.settings = {
      defaultTabStop: 720,
      overrideTableStyleFontSizeAndJustification: override,
    };
    source.package.headers = new Map([
      [
        "rId1",
        {
          type: "header",
          hdrFtrType: "default",
          content: part("22222222"),
        },
      ],
    ]);
    source.package.footnotes = [
      {
        type: "footnote",
        id: 1,
        content: part("33333333"),
      },
    ];
    const session = createCanonicalSession(source).unwrap();
    for (const story of [
      { kind: "header", rId: "rId1" },
      { kind: "footnote", id: 1 },
    ] as const) {
      const { doc } = session.projectStory(story).unwrap();
      expect(doc.child(0).child(0).child(0).child(0).attrs["alignment"]).toBe(
        override ? "left" : "center",
      );
    }
  },
);

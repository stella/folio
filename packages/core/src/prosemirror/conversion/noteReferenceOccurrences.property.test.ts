import { panic, Result } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import { Fragment, type Node as PMNode, Slice } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import { inlineLeafSpans } from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import {
  createHarnessState,
  HARNESS_AUTHOR,
  HeadlessEditorView,
  parseShapeDocument,
  resolveAllChanges,
  saveHarnessState,
} from "../../__tests__/editorHarness";
import { createDocx } from "../../docx/rezip";
import type {
  Paragraph,
  ParagraphContent,
  Run,
  TextFormatting,
} from "../../types/document";
import { createEmptyDocument } from "../../utils/createDocument";
import { toggleBold } from "../commands/formatting";
import {
  assertNoteReferenceOccurrences,
  coalesceNoteReferenceOccurrences,
  NoteReferenceEditRefusal,
  noteReferenceTransactionIssue,
} from "../noteReferenceOccurrences";
import { singletonManager } from "../schema";
import { fromProseDoc } from "./fromProseDoc";
import { headerFooterToProseDoc, toProseDoc } from "./toProseDoc";

setDefaultTimeout(propertyTestTimeout(60_000));

const KINDS = ["footnote", "endnote"] as const;
const OWNERS = [
  "live",
  "ownInsertion",
  "otherDeletion",
  "ownDeletion",
] as const;
const FROM = 2;
const LABEL = "123";
type Kind = (typeof KINDS)[number];

const sourceDocument = async (
  kind: Kind,
  formatting: TextFormatting = { bold: true },
) => {
  const source = createEmptyDocument({ initialText: "LR" });
  source.package.document.content = [
    {
      type: "paragraph",
      paraId: "12345678",
      content: [
        { type: "run", content: [{ type: "text", text: "L" }] },
        ...Array.from({ length: 3 }, () => ({
          type: "run" as const,
          formatting,
          content: [
            {
              type:
                kind === "footnote"
                  ? ("footnoteRef" as const)
                  : ("endnoteRef" as const),
              id: 123,
            },
          ],
        })),
        { type: "run", content: [{ type: "text", text: "R" }] },
      ],
    },
  ];
  const content = createEmptyDocument({ initialText: "Note" }).package.document
    .content;
  if (kind === "footnote")
    source.package.footnotes = [{ type: "footnote", id: 123, content }];
  else source.package.endnotes = [{ type: "endnote", id: 123, content }];
  return parseShapeDocument(new Uint8Array(await createDocx(source)));
};

const tokens = (doc: PMNode) => {
  const result: unknown[] = [];
  doc.descendants((node) => {
    if (node.type.name === "paragraph") result.push({ type: "paragraph" });
    if (!node.isText) return;
    const ref = node.marks.find((mark) => mark.type.name === "footnoteRef");
    const revision = node.marks.find(
      (mark) => mark.type.name === "insertion" || mark.type.name === "deletion",
    );
    for (const text of node.text ?? "")
      result.push({
        text,
        ref: ref ? { id: ref.attrs["id"], kind: ref.attrs["noteType"] } : null,
        bold: node.marks.some((mark) => mark.type.name === "bold"),
        italic: node.marks.some((mark) => mark.type.name === "italic"),
        revision: revision
          ? {
              type: revision.type.name,
              author: revision.attrs["author"],
              date: revision.attrs["date"]
                ? new Date(revision.attrs["date"]).toISOString()
                : null,
              moveKind: revision.attrs["moveKind"],
            }
          : null,
      });
  });
  return result;
};

const occurrences = (doc: PMNode) => {
  const ids = new Set<string>();
  doc.descendants((node) => {
    const reference = node.marks.find(
      (mark) => mark.type.name === "footnoteRef",
    );
    if (reference) ids.add(reference.attrs["occurrenceId"]);
  });
  return ids;
};

test("imported note projections are deterministic and distinct across paragraphs and inline carriers", () => {
  assertProperty(
    fc.property(
      fc.array(
        fc.array(fc.integer({ min: 1, max: 123 }), {
          minLength: 1,
          maxLength: 6,
        }),
        {
          minLength: 2,
          maxLength: 5,
        },
      ),
      (paragraphIds) => {
        const source = createEmptyDocument();
        let expectedOccurrences = 0;
        source.package.document.content = paragraphIds.map(
          (ids, paragraphIndex) => {
            const content: ParagraphContent[] = [];
            for (const [index, id] of ids.entries()) {
              for (const kind of KINDS) {
                const run = {
                  type: "run",
                  content: [
                    {
                      type: kind === "footnote" ? "footnoteRef" : "endnoteRef",
                      id,
                    },
                  ],
                } satisfies Run;
                // Equal note IDs in different runs and carriers remain separate occurrences.
                content.push(run, {
                  type: "hyperlink",
                  href: "https://example.com/reference",
                  children: [run],
                });
                expectedOccurrences += 2;
              }
              if (index % 2 === 0)
                content.push({
                  type: "run",
                  content: [{ type: "text", text: " " }],
                });
            }
            return {
              type: "paragraph",
              paraId: (0x10000000 + paragraphIndex).toString(16),
              content,
            } satisfies Paragraph;
          },
        );
        const projection = toProseDoc(source);
        expect(projection.eq(toProseDoc(source))).toBe(true);
        expect(projection.eq(toProseDoc(structuredClone(source)))).toBe(true);
        expect(occurrences(projection).size).toBe(expectedOccurrences);
        assertNoteReferenceOccurrences(projection);
        const detached = headerFooterToProseDoc(
          source.package.document.content,
        );
        expect(
          detached.eq(
            headerFooterToProseDoc(
              structuredClone(source.package.document.content),
            ),
          ),
        ).toBe(true);
        expect(occurrences(detached).size).toBe(expectedOccurrences);
        assertNoteReferenceOccurrences(detached);
      },
    ),
    {
      numRuns: 30,
      id: "imported note projections are deterministic and distinct across paragraphs and inline carriers",
    },
  );
});

const assertRoundtrip = async (
  state: EditorState,
  base: Awaited<ReturnType<typeof sourceDocument>>,
) => {
  const saved = await saveHarnessState(state, base);
  const parsed = await parseShapeDocument(saved.bytes);
  const reopened = createHarnessState(parsed, "editing");
  expect(reopened.doc.textContent).toBe(state.doc.textContent);
  expect(tokens(reopened.doc)).toEqual(tokens(state.doc));
  expect(occurrences(reopened.doc).size).toBe(occurrences(state.doc).size);
  let sourceCount = 0;
  for (const block of parsed.package.document.content) {
    if (block.type !== "paragraph") continue;
    sourceCount += inlineLeafSpans(block.content).filter(
      ({ node }) => node.type === "footnoteRef" || node.type === "endnoteRef",
    ).length;
  }
  expect(sourceCount).toBe(occurrences(state.doc).size);
};

const withOwnership = (
  state: EditorState,
  owners: readonly (typeof OWNERS)[number][],
) => {
  const tr = state.tr;
  for (const [index, owner] of owners.entries()) {
    if (owner === "live") continue;
    tr.addMark(
      FROM + index * LABEL.length,
      FROM + (index + 1) * LABEL.length,
      state.schema.mark(owner === "ownInsertion" ? "insertion" : "deletion", {
        revisionId: 200 + index,
        author: owner === "otherDeletion" ? "Other" : HARNESS_AUTHOR,
        date: "2026-01-01T00:00:00Z",
      }),
    );
  }
  return state.apply(tr);
};

test("retracted adjacent note occurrences preserve multiplicity and ownership through save and reopen", async () => {
  const bases = {
    footnote: await sourceDocument("footnote"),
    endnote: await sourceDocument("endnote"),
  };
  const check = async (
    kind: Kind,
    direction: "forward" | "backward",
    owners: readonly (typeof OWNERS)[number][],
  ) => {
    let state = withOwnership(
      createHarnessState(bases[kind], "suggesting"),
      owners,
    );
    state = state.apply(
      state.tr.setSelection(
        TextSelection.create(
          state.doc,
          FROM + LABEL.length,
          FROM + 2 * LABEL.length,
        ),
      ),
    );
    const view = new HeadlessEditorView(state);
    expect(
      view.pressKey(direction === "forward" ? "Delete" : "Backspace"),
    ).toBe(true);
    const rejected = resolveAllChanges(view.state, "reject");
    if (owners.join(",") === "live,ownInsertion,live")
      expect(rejected.doc.textContent).toBe("L123123R");
    await assertRoundtrip(rejected, bases[kind]);
    await assertRoundtrip(resolveAllChanges(view.state, "accept"), bases[kind]);
  };
  // Retraction joins equal note IDs; the save/reopen oracle must retain both occurrences.
  // Ablating structural identities loses one label (L123123R becomes L123R).
  await check("footnote", "forward", ["live", "ownInsertion", "live"]);
  await assertProperty(
    fc.asyncProperty(
      fc.constantFrom(...KINDS),
      fc.constantFrom("forward", "backward"),
      fc.tuple(
        fc.constantFrom(...OWNERS),
        fc.constantFrom(...OWNERS),
        fc.constantFrom(...OWNERS),
      ),
      check,
    ),
    {
      numRuns: 20,
      id: "retracted adjacent note occurrences preserve multiplicity and ownership through save and reopen",
    },
  );
});

test("arbitrary digit splits preserve adjacent occurrences and whole-unit revision owners", async () => {
  const bases = {
    footnote: await sourceDocument("footnote"),
    endnote: await sourceDocument("endnote"),
  };
  await assertProperty(
    fc.asyncProperty(
      fc.constantFrom(...KINDS),
      fc.tuple(
        fc.integer({ min: 0, max: 3 }),
        fc.integer({ min: 0, max: 3 }),
        fc.integer({ min: 0, max: 3 }),
      ),
      fc.tuple(
        fc.constantFrom(...OWNERS),
        fc.constantFrom(...OWNERS),
        fc.constantFrom(...OWNERS),
      ),
      async (kind, splits, owners) => {
        const state = withOwnership(
          createHarnessState(bases[kind], "suggesting"),
          owners,
        );
        const paragraph = state.doc.child(0);
        const nodes: PMNode[] = [];
        let index = 0;
        paragraph.forEach((node) => {
          if (!node.marks.some((mark) => mark.type.name === "footnoteRef")) {
            nodes.push(node);
            return;
          }
          const split = splits[index++];
          if (split === undefined) return panic("Missing split shape.");
          let start = 0;
          for (let end = 1; end <= LABEL.length; end += 1) {
            if (end !== LABEL.length && (split & (1 << (end - 1))) === 0)
              continue;
            nodes.push(state.schema.text(LABEL.slice(start, end), node.marks));
            start = end;
          }
        });
        // Retain legal adjacent text leaves instead of PM's automatic equal-mark merge.
        const splitParagraph = paragraph.copy(
          new Fragment(nodes, paragraph.content.size),
        );
        const doc = state.doc.copy(Fragment.from(splitParagraph));
        const splitState = EditorState.create({ doc, plugins: state.plugins });
        await assertRoundtrip(splitState, bases[kind]);
        expect(
          fromProseDoc(doc, bases[kind], {
            stylesheetSource: { type: "package" },
          }).package.document.content,
        ).toEqual(
          fromProseDoc(state.doc, bases[kind], {
            stylesheetSource: { type: "package" },
          }).package.document.content,
        );
      },
    ),
    {
      numRuns: 30,
      id: "arbitrary digit splits preserve adjacent occurrences and whole-unit revision owners",
    },
  );
});

test("random public edits keep occurrences saveable or visibly refuse before commit", async () => {
  const base = await sourceDocument("footnote");
  const reference = createHarnessState(base, "editing").doc.nodeAt(FROM);
  if (!reference) return panic("Missing copy source occurrence.");
  const referenceSlice = new Slice(Fragment.from(reference), 0, 0);
  const editAction = fc.record({
    kind: fc.constantFrom(
      "bold",
      "delete",
      "type",
      "paste",
      "pasteReference",
      "split",
      "join",
      "undo",
      "redo",
    ),
    left: fc.nat(15),
    right: fc.nat(15),
  });
  await assertProperty(
    fc.asyncProperty(
      fc.constantFrom("editing", "suggesting"),
      fc.array(editAction, { minLength: 1, maxLength: 16 }),
      async (mode, actions) => {
        const view = new HeadlessEditorView(createHarnessState(base, mode));
        for (const action of actions) {
          const positions: number[] = [];
          view.state.doc.descendants((node, position) => {
            if (!node.isTextblock) return true;
            for (let offset = 0; offset <= node.content.size; offset += 1)
              positions.push(position + 1 + offset);
            return false;
          });
          const left = positions.at(action.left % positions.length);
          const right = positions.at(action.right % positions.length);
          if (left === undefined || right === undefined)
            return panic("Missing edit endpoint.");
          view.state = view.state.apply(
            view.state.tr.setSelection(
              TextSelection.create(
                view.state.doc,
                Math.min(left, right),
                Math.max(left, right),
              ),
            ),
          );
          const before = view.state;
          const transactionCount = view.transactions.length;
          const attempt = Result.try({
            try: () => {
              switch (action.kind) {
                case "bold":
                  return toggleBold(view.state, view.dispatch);
                case "delete":
                  return view.pressKey("Delete");
                case "type":
                  return view.typeText("x");
                case "paste":
                  return view.paste(
                    new Slice(Fragment.from(view.state.schema.text("x")), 0, 0),
                  );
                case "pasteReference":
                  return view.paste(referenceSlice);
                case "split":
                  return view.pressKey("Enter");
                case "join":
                  return view.pressKey("Backspace");
                case "undo":
                  return singletonManager.requireCommand("undo")()(
                    view.state,
                    view.dispatch,
                  );
                case "redo":
                  return singletonManager.requireCommand("redo")()(
                    view.state,
                    view.dispatch,
                  );
                default:
                  return panic(String(action.kind satisfies never));
              }
            },
            catch: (error) => error,
          });
          expect(attempt.isOk()).toBe(true);
          const transaction =
            view.transactions.length > transactionCount
              ? view.transactions.at(-1)
              : undefined;
          const refusal =
            transaction && noteReferenceTransactionIssue(transaction);
          if (refusal) {
            expect(refusal).toBeInstanceOf(NoteReferenceEditRefusal);
            expect(view.state).toBe(before);
          }
          await assertRoundtrip(view.state, base);
        }
      },
    ),
    {
      numRuns: 15,
      id: "random public edits keep occurrences saveable or visibly refuse before commit",
    },
  );
});

test("pasted note formatting survives empty splits without paragraph-mark defaults", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.constantFrom(...KINDS),
      fc.record({ bold: fc.boolean(), italic: fc.boolean() }),
      fc.integer({ min: 1, max: 3 }),
      async (kind, formatting, splits) => {
        for (const context of [
          "plain",
          "styled",
          "character-styled",
        ] as const) {
          const source = await sourceDocument(kind, formatting);
          const paragraph = source.package.document.content.at(0);
          if (paragraph?.type !== "paragraph")
            return panic("Missing reference paragraph.");
          paragraph.content.pop();
          if (context === "styled") {
            const styles = source.package.styles;
            if (!styles) return panic("Missing source styles.");
            styles.styles.push({
              styleId: "NotePaste",
              type: "paragraph",
              name: "Note paste",
              basedOn: "Normal",
              rPr: { bold: !formatting.bold, italic: !formatting.italic },
            });
            paragraph.formatting = {
              ...paragraph.formatting,
              styleId: "NotePaste",
            };
          }
          if (context === "character-styled") {
            const styles = source.package.styles;
            if (!styles) return panic("Missing source styles.");
            styles.styles.push({
              styleId: "NotePasteCharacter",
              type: "character",
              name: "Note paste character",
              rPr: { bold: !formatting.bold, italic: !formatting.italic },
            });
            for (const item of paragraph.content) {
              if (
                item.type !== "run" ||
                !item.content.some(
                  (content) =>
                    content.type === "footnoteRef" ||
                    content.type === "endnoteRef",
                )
              )
                continue;
              item.formatting = {
                ...item.formatting,
                styleId: "NotePasteCharacter",
              };
            }
          }
          const base = await parseShapeDocument(
            new Uint8Array(await createDocx(source)),
          );
          const view = new HeadlessEditorView(
            createHarnessState(base, "editing"),
          );
          const reference = view.state.doc.nodeAt(FROM);
          if (!reference?.isText)
            return panic("Missing copy source occurrence.");
          const slice = new Slice(Fragment.from(reference), 0, 0);
          for (let split = 0; split < splits; split += 1) {
            view.state = view.state.apply(
              view.state.tr.setSelection(
                TextSelection.create(
                  view.state.doc,
                  view.state.doc.content.size - 1,
                ),
              ),
            );
            expect(view.pressKey("Enter")).toBe(true);
            expect(view.state.selection.$from.parent.content.size).toBe(0);
            expect(
              view.state.selection.$from.parent.attrs["_originalFormatting"]
                ?.runProperties,
            ).toBeUndefined();
          }
          const before = occurrences(view.state.doc).size;
          view.paste(slice);
          expect(occurrences(view.state.doc).size).toBe(before + 1);
          await assertRoundtrip(view.state, base);
        }
      },
    ),
    {
      numRuns: 30,
      id: "pasted note formatting survives empty splits without paragraph-mark defaults",
    },
  );
});

test("unattributed or mixed-owner serializer inputs panic instead of guessing", async () => {
  const base = await sourceDocument("footnote");
  const state = createHarnessState(base, "editing");
  const mixed = state.tr.addMark(FROM, FROM + 1, state.schema.mark("bold"));
  // The source already has bold; use an actual conflicting partial change.
  mixed.addMark(FROM, FROM + 1, state.schema.mark("italic"));
  expect(state.apply(mixed)).toBe(state);
  expect(noteReferenceTransactionIssue(mixed)).toBeInstanceOf(
    NoteReferenceEditRefusal,
  );
  expect(() =>
    fromProseDoc(mixed.doc, undefined, {
      stylesheetSource: { type: "package" },
    }),
  ).toThrow();
  const mark = state.doc
    .nodeAt(FROM)
    ?.marks.find((candidate) => candidate.type.name === "footnoteRef");
  if (!mark) return panic("Missing parsed reference.");
  const unowned = state.tr.addMark(
    FROM,
    FROM + LABEL.length,
    mark.type.create({ ...mark.attrs, occurrenceId: "" }),
  );
  expect(state.apply(unowned)).toBe(state);
  expect(noteReferenceTransactionIssue(unowned)).toBeInstanceOf(
    NoteReferenceEditRefusal,
  );
  expect(() =>
    fromProseDoc(unowned.doc, undefined, {
      stylesheetSource: { type: "package" },
    }),
  ).toThrow();
});

test("DOM and clipboard preserve unit attribution while pasted occurrences get fresh identities", async () => {
  const base = await sourceDocument("footnote");
  const state = createHarnessState(base, "editing");
  const reference = state.doc
    .nodeAt(FROM)
    ?.marks.find((mark) => mark.type.name === "footnoteRef");
  if (!reference) return panic("Missing parsed reference.");
  const slice = new Slice(Fragment.from(state.doc.nodeAt(FROM)), 0, 0);
  const view = new HeadlessEditorView(
    state.apply(state.tr.setSelection(TextSelection.create(state.doc, FROM))),
  );
  view.paste(slice);
  const nextMark = view.state.doc
    .nodeAt(FROM)
    ?.marks.find((mark) => mark.type.name === "footnoteRef");
  expect(nextMark?.attrs["occurrenceId"]).not.toBe(
    reference.attrs["occurrenceId"],
  );
  expect(occurrences(view.state.doc).size).toBe(4);
  await assertRoundtrip(view.state, base);
});

test("saving reuses complete occurrence paragraphs while changed roots still validate uniqueness", async () => {
  const base = await sourceDocument("footnote");
  const state = createHarnessState(base, "editing");
  const paragraph = state.doc.child(0);
  expect(coalesceNoteReferenceOccurrences(paragraph)).toBe(paragraph);
  const plain = state.schema.node(
    "paragraph",
    null,
    state.schema.text("Plain"),
  );
  expect(coalesceNoteReferenceOccurrences(plain)).toBe(plain);
  assertNoteReferenceOccurrences(state.doc);
  assertNoteReferenceOccurrences(state.doc);
  // Both children are already validated, but the new root duplicates their occurrence identities.
  const emptyRoot = state.doc.copy(Fragment.from(plain));
  assertNoteReferenceOccurrences(emptyRoot);
  assertNoteReferenceOccurrences(emptyRoot);
  const duplicate = emptyRoot.copy(Fragment.fromArray([paragraph, paragraph]));
  expect(() => assertNoteReferenceOccurrences(duplicate)).toThrow(
    "Separate note references require distinct occurrence identities",
  );
  const partial = state.tr.addMark(FROM, FROM + 1, state.schema.mark("italic"));
  expect(() => assertNoteReferenceOccurrences(partial.doc)).toThrow(
    "different formatting or revision owners",
  );
  expect(state.doc.child(0)).toBe(paragraph);
});

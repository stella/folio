import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState, TextSelection } from "prosemirror-state";

import { headingOutlineLevel } from "@stll/docx-core/model";
import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
  storyParagraphs,
} from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { getCanonicalCommandIntents } from "../prosemirror/canonicalCommands";
import { schema, singletonManager } from "../prosemirror/schema";
import type { Document, Paragraph } from "../types/document";
import { readModel, type ReadonlyDocument } from "../types/documentModel";
import { prepareCanonicalCommands } from "./canonicalStructure";

setDefaultTimeout(propertyTestTimeout(120_000));
const fixture = (
  level: number,
  localized: boolean,
  width: number,
): Document => ({
  package: {
    styles: {
      styles: [
        {
          styleId: localized ? "Nadpis" : "Heading",
          type: "paragraph",
          name: `heading ${level + 1}`,
        },
        { styleId: "Entry", type: "paragraph", name: `toc ${level + 1}` },
        {
          styleId: "Title",
          type: "paragraph",
          name: "TOC Heading",
          pPr: { outlineLevel: { kind: "bodyText" } },
        },
      ],
    },
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "12345678",
          formatting: { styleId: localized ? "Nadpis" : "Heading" },
          content: [
            { type: "bookmarkStart", id: 7, name: "_TocExisting" },
            { type: "bookmarkStart", id: 8, name: "unrelated" },
            {
              type: "run",
              formatting: { bold: true },
              content: [{ type: "text", text: "Heading😀" }],
            },
            { type: "bookmarkEnd", id: 8 },
            { type: "bookmarkEnd", id: 7 },
          ],
        },
        {
          type: "paragraph",
          paraId: "23456789",
          content: [
            { type: "run", content: [{ type: "text", text: "Body😀text" }] },
          ],
          sectionProperties: {
            pageWidth: width,
            marginLeft: 1000,
            marginRight: 2000,
          },
        },
        {
          type: "paragraph",
          paraId: "3456789A",
          formatting: { outlineLevel: headingOutlineLevel(level) },
          content: [
            { type: "run", content: [{ type: "text", text: "Second" }] },
          ],
        },
      ],
    },
  },
});
const paragraphs = (document: Document): Paragraph[] =>
  document.package.document.content.map((item) =>
    item.type === "paragraph" ? item : panic("Unexpected TOC block"),
  );
const semantic = (document: Document) =>
  paragraphs(document).map((paragraph) => ({
    id: paragraph.paraId,
    style: paragraph.formatting?.styleId,
    tabs: paragraph.formatting?.tabs,
    content: paragraph.content.map((item) => {
      switch (item.type) {
        case "run":
          return { type: item.type, content: item.content };
        case "hyperlink":
          return {
            type: item.type,
            anchor: item.anchor,
            children: item.children.map((run) =>
              run.type === "run" ? run.content : run,
            ),
          };
        case "complexField":
          return {
            type: item.type,
            instruction: item.instruction,
            dirty: item.dirty,
            text: item.fieldResult
              .flatMap((run) => run.content)
              .filter((child) => child.type === "text")
              .map((child) => child.text)
              .join(""),
          };
        default:
          return item;
      }
    }),
  }));

test("generated TOC histories preserve anchors, canonical styles, fields, section widths and exact inverse", async () => {
  await assertProperty(
    fc.property(
      fc.integer({ min: 0, max: 8 }),
      fc.boolean(),
      fc.integer({ min: 6000, max: 20000 }),
      fc.constantFrom(0, 4, 10),
      fc.boolean(),
      async (level, localized, width, offset, reverse) => {
        const session = createCanonicalSession(
          fixture(level, localized, width),
        ).unwrap();
        let state = EditorState.create({ schema, doc: session.projection.doc });
        const start = session.projection
          .positionAt({ story: "main", blockId: "23456789", offset })
          .unwrap();
        const end = session.projection
          .positionAt({ story: "main", blockId: "23456789", offset: 10 })
          .unwrap();
        state = state.apply(
          state.tr.setSelection(
            TextSelection.create(
              state.doc,
              reverse ? end : start,
              reverse ? start : end,
            ),
          ),
        );
        const history = [];
        for (let iteration = 0; iteration < 2; iteration += 1) {
          const before = session.document;
          const beforeSelection = state.selection.toJSON();
          const {
            anchor: _beforeAnchor,
            head: _beforeHead,
            ...selectionMetadata
          } = session.projection.selectionAt(state).unwrap();
          const version = session.version;
          const command = singletonManager.requireCommand("generateTOC")({
            title: "Contents",
          });
          command(state);
          const intents =
            getCanonicalCommandIntents(command, state) ??
            panic("Missing TOC descriptor");
          expect(getCanonicalCommandIntents(command, state)).toEqual(intents);
          expect(session.document).toBe(before);
          expect(session.version).toBe(version);
          expect(state.selection.toJSON()).toEqual(beforeSelection);
          session.breakUndoGroup();
          const prepared = prepareCanonicalCommands(
            session,
            state,
            intents,
          ).unwrap();
          state = publishCanonicalProjection({
            session,
            state,
            commit: prepared,
          }).unwrap().state;
          expect(state.doc.eq(session.projection.doc)).toBe(true);
          const {
            anchor: _afterAnchor,
            head: _afterHead,
            ...mappedSelectionMetadata
          } = session.projection.selectionAt(state).unwrap();
          expect(mappedSelectionMetadata).toEqual(selectionMetadata);
          expect(state.selection.empty).toBe(offset === 10);
          expect(
            state.selection.$from.parent.textBetween(
              state.selection.$from.parentOffset,
              state.selection.$to.parentOffset,
            ),
          ).toBe("Body😀text".slice(offset));
          const all = paragraphs(readModel(session.document));
          const headings = all.filter(
            (paragraph) =>
              paragraph.paraId === "12345678" ||
              paragraph.paraId === "3456789A",
          );
          const names = headings.flatMap((paragraph) =>
            paragraph.content
              .filter((item) => item.type === "bookmarkStart")
              .map((item) => item.name),
          );
          expect(names).toContain("_TocExisting");
          expect(names).toContain("unrelated");
          expect(names.filter((name) => name.startsWith("_Toc"))).toHaveLength(
            2,
          );
          const entries = all.filter(
            (paragraph) => paragraph.formatting?.styleId === "Entry",
          );
          expect(entries).toHaveLength((iteration + 1) * 2);
          for (const entry of entries) {
            expect(entry.formatting?.tabs).toEqual([
              { position: width - 3000, alignment: "right", leader: "dot" },
            ]);
            const link = entry.content.find(
              (item) => item.type === "hyperlink",
            );
            const field = entry.content.find(
              (item) => item.type === "complexField",
            );
            expect(
              link?.type === "hyperlink" && names.includes(link.anchor ?? ""),
            ).toBe(true);
            expect(
              field?.type === "complexField" ? field.instruction : undefined,
            ).toBe(
              `PAGEREF ${link?.type === "hyperlink" ? link.anchor : ""} \\h`,
            );
            const address =
              session.projection.paragraph(entry.paraId ?? "") ??
              panic("Missing field address");
            expect(address.text.endsWith("\uFFFC\uFFFC")).toBe(true);
            const boundaries = [0];
            let boundary = 0;
            for (const character of address.text) {
              boundary += character.length;
              boundaries.push(boundary);
            }
            for (const index of boundaries) {
              const position = {
                story: "main",
                blockId: address.blockId,
                offset: index,
              } as const;
              expect(
                session.projection
                  .addressAt(session.projection.positionAt(position).unwrap())
                  .unwrap().offset,
              ).toBe(index);
            }
          }
          history.push({
            before,
            beforeSelection,
            after: session.document,
            afterSelection: state.selection.toJSON(),
          });
        }
        expect(
          semantic(
            await parseDocx(await createDocx(readModel(session.document))),
          ),
        ).toEqual(semantic(readModel(session.document)));
        for (const entry of history.toReversed()) {
          state = publishCanonicalProjection({
            session,
            state,
            commit: session.prepareUndo(state).unwrap(),
          }).unwrap().state;
          expect(session.document).toStrictEqual(entry.before);
          expect(state.selection.toJSON()).toEqual(entry.beforeSelection);
        }
        for (const entry of history) {
          state = publishCanonicalProjection({
            session,
            state,
            commit: session.prepareRedo(state).unwrap(),
          }).unwrap().state;
          expect(session.document).toStrictEqual(entry.after);
          expect(state.selection.toJSON()).toEqual(entry.afterSelection);
        }
      },
    ),
    {
      numRuns: 18,
      id: "generated TOC histories preserve anchors, canonical styles, fields, section widths and exact inverse",
    },
  );
});

/** Every revision id a document holds, wherever its record sits. */
const revisionIds = (value: unknown, out = new Set<number>()): Set<number> => {
  if (Array.isArray(value)) {
    for (const item of value) revisionIds(item, out);
    return out;
  }
  if (typeof value !== "object" || value === null) return out;
  for (const [key, field] of Object.entries(value)) {
    if (
      key === "info" &&
      typeof field === "object" &&
      field !== null &&
      "id" in field &&
      typeof field.id === "number"
    )
      out.add(field.id);
    revisionIds(field, out);
  }
  return out;
};

const resolvedAll = (document: Document, decision: RevisionDecision) => {
  const ids = [...revisionIds(document.package.document)];
  if (ids.length === 0) return document;
  return applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: ids,
    decision,
  }).unwrap().document;
};

/** Each block's text, as a reader sees it: links, fields' results and tabs. */
const blockTexts = (document: ReadonlyDocument): string[] => {
  const text = (items: readonly unknown[]): string =>
    items
      .map((item): string => {
        if (typeof item !== "object" || item === null || !("type" in item))
          return "";
        switch (item.type) {
          case "run":
            return "content" in item && Array.isArray(item.content)
              ? item.content
                  .map((part: { type: string; text?: string }) => {
                    if (part.type === "text") return part.text ?? "";
                    return part.type === "tab" ? "\t" : "";
                  })
                  .join("")
              : "";
          case "hyperlink":
            return "children" in item && Array.isArray(item.children)
              ? text(item.children)
              : "";
          case "insertion":
          case "deletion":
            return "content" in item && Array.isArray(item.content)
              ? text(item.content)
              : "";
          case "complexField":
            return "fieldResult" in item && Array.isArray(item.fieldResult)
              ? text(item.fieldResult)
              : "";
          default:
            return "";
        }
      })
      .join("");
  return document.package.document.content.map((block) =>
    block.type === "paragraph" ? text(block.content) : block.type,
  );
};

test("a suggested TOC records what it inserts and resolves to the direct edit or the original", async () => {
  await assertProperty(
    fc.property(
      fc.integer({ min: 0, max: 8 }),
      fc.boolean(),
      (level, localized) => {
        const generated = (suggesting: boolean) => {
          const session = createCanonicalSession(
            fixture(level, localized, 12240),
          ).unwrap();
          if (suggesting)
            session.setMode({ type: "suggesting", author: "Reviewer" });
          const state = EditorState.create({
            schema,
            doc: session.projection.doc,
          });
          const before = session.document;
          const command = singletonManager.requireCommand("generateTOC")({
            title: "Contents",
          });
          const prepared = prepareCanonicalCommands(
            session,
            state,
            getCanonicalCommandIntents(command, state) ?? [],
          ).unwrap();
          const after = publishCanonicalProjection({
            session,
            state,
            commit: prepared,
          }).unwrap().state;
          return { session, before, state: after };
        };
        const direct = generated(false);
        const tracked = generated(true);
        expect(revisionIds(tracked.session.document).size).toBeGreaterThan(0);
        expect(
          blockTexts(
            resolvedAll(
              readModel(tracked.session.document),
              REVISION_DECISIONS.ACCEPT,
            ),
          ),
        ).toEqual(blockTexts(direct.session.document));
        expect(
          blockTexts(
            resolvedAll(
              readModel(tracked.session.document),
              REVISION_DECISIONS.REJECT,
            ),
          ),
        ).toEqual(blockTexts(tracked.before));
        const suggested = tracked.session.document;
        const undone = publishCanonicalProjection({
          session: tracked.session,
          state: tracked.state,
          commit: tracked.session.prepareUndo(tracked.state).unwrap(),
        }).unwrap().state;
        expect(tracked.session.document).toStrictEqual(tracked.before);
        publishCanonicalProjection({
          session: tracked.session,
          state: undone,
          commit: tracked.session.prepareRedo(undone).unwrap(),
        }).unwrap();
        expect(tracked.session.document).toStrictEqual(suggested);
      },
    ),
    {
      numRuns: 18,
      id: "a suggested TOC records what it inserts and resolves to the direct edit or the original",
    },
  );
});

test("a document without headings has no TOC changes", () => {
  const source = fixture(0, true, 12240);
  source.package.document.content = paragraphs(source).filter(
    (paragraph) => paragraph.paraId === "23456789",
  );
  const session = createCanonicalSession(source).unwrap();
  const state = EditorState.create({ schema, doc: session.projection.doc });
  const command = singletonManager.requireCommand("generateTOC")({
    title: "Contents",
  });
  expect(command(state)).toBe(false);
  const prepared = prepareCanonicalCommands(
    session,
    state,
    getCanonicalCommandIntents(command, state) ?? [],
  );
  expect(prepared.isErr()).toBe(true);
  if (prepared.isErr()) expect(prepared.error.reason).toBe("noChange");
  expect(session.version).toBe(0);
});

test("PAGEREF cache length never changes atom address width", async () => {
  await assertProperty(
    fc.property(fc.constantFrom("", "1", "12345", "😀"), (cache) => {
      const source = fixture(0, true, 12240);
      source.package.document.content = [
        {
          type: "paragraph",
          paraId: "12345678",
          content: [
            { type: "run", content: [{ type: "text", text: "a" }] },
            {
              type: "complexField",
              fieldType: "PAGEREF",
              instruction: "PAGEREF anchor \\h",
              fieldCode: [],
              fieldResult: [
                { type: "run", content: [{ type: "text", text: cache }] },
              ],
            },
            { type: "run", content: [{ type: "text", text: "b" }] },
          ],
        },
      ];
      const session = createCanonicalSession(source).unwrap();
      expect(session.projection.paragraph("12345678")?.text).toBe("a\uFFFCb");
      for (const offset of [0, 1, 2, 3]) {
        const position = session.projection
          .positionAt({ story: "main", blockId: "12345678", offset })
          .unwrap();
        expect(position).toBe(offset + 1);
        expect(session.projection.addressAt(position).unwrap().offset).toBe(
          offset,
        );
      }
    }),
    {
      numRuns: 12,
      id: "PAGEREF cache length never changes atom address width",
    },
  );
});

test("TOC after undo never reuses retired paragraph identities", async () => {
  await assertProperty(
    fc.property(
      fc.boolean(),
      fc.integer({ min: 0, max: 8 }),
      (localized, level) => {
        const session = createCanonicalSession(
          fixture(level, localized, 12240),
        ).unwrap();
        let state = EditorState.create({ schema, doc: session.projection.doc });
        const at = session.projection
          .positionAt({ story: "main", blockId: "23456789", offset: 4 })
          .unwrap();
        state = state.apply(
          state.tr.setSelection(TextSelection.create(state.doc, at)),
        );
        const originalIds = new Set(
          paragraphs(readModel(session.document)).map(
            (paragraph) => paragraph.paraId,
          ),
        );
        const execute = (title: string) => {
          const command = singletonManager.requireCommand("generateTOC")({
            title,
          });
          const intents =
            getCanonicalCommandIntents(command, state) ??
            panic("Missing TOC descriptor");
          session.breakUndoGroup();
          state = publishCanonicalProjection({
            session,
            state,
            commit: prepareCanonicalCommands(session, state, intents).unwrap(),
          }).unwrap().state;
        };
        execute("Contents");
        const retired = new Set(
          paragraphs(readModel(session.document))
            .filter((paragraph) => !originalIds.has(paragraph.paraId))
            .map((paragraph) => paragraph.paraId),
        );
        state = publishCanonicalProjection({
          session,
          state,
          commit: session.prepareUndo(state).unwrap(),
        }).unwrap().state;
        execute("New contents");
        const fresh = paragraphs(readModel(session.document))
          .filter((paragraph) => !originalIds.has(paragraph.paraId))
          .map((paragraph) => paragraph.paraId);
        expect(fresh.some((id) => retired.has(id))).toBe(false);
        expect(session.canRedo).toBe(false);
      },
    ),
    {
      numRuns: 12,
      id: "TOC after undo never reuses retired paragraph identities",
    },
  );
});

test("a TOC takes its width from the section it is put in", () => {
  const model = fixture(0, false, 11_906);
  const { document: body } = model.package;
  const [first, second, third] = body.content;
  if (first === undefined || second === undefined || third === undefined)
    return panic("Missing TOC fixture blocks");
  // The first section ends inside a content control, the second in the body.
  body.content = [
    {
      type: "blockSdt",
      properties: { sdtType: "richText" },
      content: [first, second],
    },
    third,
  ];
  body.finalSectionProperties = {
    pageWidth: 16_838,
    marginLeft: 1440,
    marginRight: 1440,
  };
  for (const { blockId, position } of [
    { blockId: "12345678", position: 11_906 - 3000 },
    { blockId: "23456789", position: 11_906 - 3000 },
    { blockId: "3456789A", position: 16_838 - 2880 },
  ]) {
    const session = createCanonicalSession(structuredClone(model)).unwrap();
    let state = EditorState.create({ schema, doc: session.projection.doc });
    const at = session.projection
      .positionAt({ story: "main", blockId, offset: 0 })
      .unwrap();
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, at)),
    );
    const command = singletonManager.requireCommand("generateTOC")({
      title: "Contents",
    });
    command(state);
    const intents =
      getCanonicalCommandIntents(command, state) ??
      panic("Missing TOC descriptor");
    publishCanonicalProjection({
      session,
      state,
      commit: prepareCanonicalCommands(session, state, intents).unwrap(),
    }).unwrap();
    const tabs = storyParagraphs(readModel(session.document).package.document)
      .flatMap(({ paragraph }) => paragraph.formatting?.tabs ?? [])
      .map((tab) => tab.position);
    expect(tabs).toContain(position);
    expect(new Set(tabs).size).toBe(1);
  }
});

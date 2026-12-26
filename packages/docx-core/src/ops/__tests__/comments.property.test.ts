import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  GENERATED_PACKAGE_STORIES,
  generatedCaseFor,
  packageDocumentArbitrary,
} from "../../../../../test/generators/packageOperationArbitraries";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { setDocumentBodyComments } from "../../model/canonical";
import {
  type Comment,
  type Document,
  MAX_REVISION_ID,
  type Paragraph,
  PARAGRAPH_MARK_CHANGE_KINDS,
} from "../../model/document";
import { claimForeignNamespaces } from "../../model/foreignNamespaces";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyParagraphs } from "../blocks";
import {
  commentAnchorsIn,
  commentDocumentIssue,
  freshCommentId,
  orphanRootCommentIds,
  survivingComments,
  withoutCommentThreads,
} from "../comments";
import { contractViolation } from "../contract";
import { isCommentAnchor, leafSpans } from "../leaves";
import { paragraphLength } from "../offsets";
import { allocateCommentAnchorIds, planTrackedDeletion } from "../plan";
import {
  documentStories,
  type StoryAddress,
  storyBody,
  textBoxStoriesIn,
} from "../stories";
import {
  type CommentOp,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type OpStory,
  toOpEnvelope,
} from "../types";
import { opSeedArbitrary } from "./documentArbitraries";

setDefaultTimeout(propertyTestTimeout(30_000));
const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});
const seed = (presence: "absent" | "undefined" | "present"): Document => {
  const document: Document = {
    package: {
      document: {
        content: [
          paragraph("00000001", "alpha"),
          paragraph("00000002", "omega"),
          {
            type: "paragraph",
            paraId: "00000008",
            content: [
              {
                type: "run",
                content: [
                  {
                    type: "shape",
                    shape: {
                      type: "shape",
                      shapeType: "textBox",
                      size: { width: 2_000_000, height: 800_000 },
                      textBody: {
                        content: [
                          paragraph("00000009", "boxed"),
                          paragraph("0000000A", "boxed tail"),
                        ],
                      },
                    },
                  },
                ],
              },
            ],
          },
        ],
      },
      headers: new Map([
        [
          "rIdHeader",
          { type: "header", content: [paragraph("00000003", "header")] },
        ],
      ]),
      footnotes: [
        { type: "footnote", id: 1, content: [paragraph("00000004", "note")] },
      ],
    },
  };
  if (presence === "present")
    setDocumentBodyComments(document.package.document, []);
  if (presence === "undefined")
    Reflect.set(document.package.document, "comments", undefined);
  return document;
};
const comment = (id: number, paraId: string, text: string): Comment => {
  const value: Comment = {
    id,
    author: "Author",
    content: [paragraph(paraId, text)],
    preserved: {
      children: [{ index: 0, xml: '<opaque xmlns="urn:fixture"/>' }],
    },
  };
  Reflect.set(value, "done", undefined);
  Reflect.set(value, "initials", undefined);
  return value;
};
const anchorSequence = (document: Document) =>
  documentStories(document)
    .flatMap((story) =>
      [story as StoryAddress].concat(textBoxStoriesIn(document, story)),
    )
    .flatMap((story) =>
      storyParagraphs(storyBody(document, story)).flatMap(
        ({ paragraph: block }) =>
          leafSpans(block.content)
            .filter(({ node }) => isCommentAnchor(node))
            .map(({ node }) => node),
      ),
    );
const exact = (document: Document, op: DocumentOp) => {
  const applied = applyDocumentOp(document, op).unwrap();
  expect(contractViolation(applied.document)).toBeUndefined();
  expect(commentDocumentIssue(applied.document)).toBeUndefined();
  const wire: DocumentOp[] = JSON.parse(JSON.stringify(applied.inverse));
  const undone = applyDocumentOps(applied.document, wire).unwrap();
  expect(undone.document).toStrictEqual(document);
  const redone = applyDocumentOps(
    undone.document,
    JSON.parse(JSON.stringify(undone.inverse)),
  ).unwrap();
  expect(redone.document).toStrictEqual(applied.document);
  expect(
    applied.document.package.document.comments?.map(({ id }) => id),
  ).toEqual(redone.document.package.document.comments?.map(({ id }) => id));
  return applied.document;
};
const COMMANDS = {
  createComment: "author",
  updateCommentContent: "author",
  setCommentResolution: "author",
  deleteComment: "author",
  restoreCommentState: "inverse",
} as const satisfies Record<CommentOp["type"], "author" | "inverse">;

test("thread closure removes descendants in order without mutating definitions", () => {
  const comments = [
    comment(1, "00000001", "root"),
    { ...comment(2, "00000002", "reply"), parentId: 1 },
    { ...comment(3, "00000003", "nested reply"), parentId: 2 },
    comment(10, "00000010", "unrelated root"),
    { ...comment(11, "00000011", "unrelated reply"), parentId: 10 },
  ];
  const original = structuredClone(comments);

  const kept = withoutCommentThreads(comments, new Set([1]));

  expect(kept.map(({ id }) => id)).toEqual([10, 11]);
  expect(comments).toEqual(original);
  const keptIds = new Set(kept.map(({ id }) => id));
  expect(
    kept.every(
      ({ parentId }) => parentId === undefined || keptIds.has(parentId),
    ),
  ).toBe(true);
});

test("thread closure preserves every unrelated generated reply tree", async () => {
  await assertProperty(
    fc.property(
      fc.array(fc.nat({ max: 1_000 }), { maxLength: 16 }),
      (parentChoices) => {
        const comments = [
          comment(0, "00000000", "removed root"),
          comment(100, "00000100", "retained root"),
        ];
        for (const [index, parentChoice] of parentChoices.entries()) {
          const parent = comments.at(parentChoice % comments.length);
          if (!parent) throw new Error("Expected a comment parent");
          comments.push({
            ...comment(
              index + 1,
              (index + 1).toString(16).padStart(8, "0"),
              "reply",
            ),
            parentId: parent.id,
          });
        }
        const original = structuredClone(comments);
        const byId = new Map(comments.map((entry) => [entry.id, entry]));
        const rootIdOf = (commentId: number): number => {
          let current = byId.get(commentId);
          while (current?.parentId !== undefined) {
            current = byId.get(current.parentId);
          }
          if (!current) throw new Error("Expected a comment root");
          return current.id;
        };
        const expected = comments.filter(({ id }) => rootIdOf(id) !== 0);

        const kept = withoutCommentThreads(comments, new Set([0]));

        expect(kept).toEqual(expected);
        expect(comments).toEqual(original);
      },
    ),
    {
      numRuns: 40,
      id: "comment-thread-closure-preserves-unrelated-generated-reply-trees",
    },
  );
});

test("surviving comment roots preserve covered ranges, points and projected roots", () => {
  const comments: Comment[] = [
    { ...comment(1, "00000001", "covered root"), anchorKind: "range" },
    { ...comment(2, "00000002", "covered reply"), parentId: 1 },
    { ...comment(3, "00000003", "point root"), anchorKind: "point" },
    { ...comment(4, "00000004", "point reply"), parentId: 3 },
    { ...comment(5, "00000005", "empty root"), anchorKind: "range" },
    { ...comment(6, "00000006", "empty reply"), parentId: 5 },
  ];
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              { type: "commentRangeStart", id: 1 },
              { type: "run", content: [{ type: "text", text: "covered" }] },
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              { type: "commentReference", id: 3 },
              { type: "commentRangeStart", id: 5 },
              { type: "commentRangeEnd", id: 5 },
              { type: "commentReference", id: 5 },
            ],
          },
        ],
        comments,
      },
    },
  };

  expect(survivingComments(document).map(({ id }) => id)).toEqual([1, 2, 3, 4]);
  expect(survivingComments(document, new Set([5])).map(({ id }) => id)).toEqual(
    [1, 2, 3, 4, 5, 6],
  );
  expect(survivingComments(document, new Set([6])).map(({ id }) => id)).toEqual(
    [1, 2, 3, 4],
  );
});

test("generated comment histories preserve exact state, declaration order, opaque markup and owned anchors", async () => {
  const seen = new Set<string>();
  await assertProperty(
    fc.property(
      fc.constantFrom(
        "absent" as const,
        "undefined" as const,
        "present" as const,
      ),
      fc.constantFrom(
        "main" as const,
        "header" as const,
        "note" as const,
        "textBox" as const,
      ),
      fc.array(fc.constantFrom("resolve", "open", "edit"), {
        minLength: 1,
        maxLength: 8,
      }),
      (presence, storyKind, commands) => {
        const original = seed(presence);
        const targets = {
          main: { story: OP_STORIES.MAIN, blockId: "00000001" },
          header: {
            story: { kind: "header", rId: "rIdHeader" },
            blockId: "00000003",
          },
          note: { story: { kind: "footnote", id: 1 }, blockId: "00000004" },
          // A text box's paragraph, named through the story drawing it.
          textBox: { story: OP_STORIES.MAIN, blockId: "00000009" },
        } as const satisfies Record<
          typeof storyKind,
          { story: OpStory; blockId: string }
        >;
        const { story, blockId } = targets[storyKind];
        let document = exact(original, {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(100, "00000010", "root"),
          anchor: {
            kind: "range",
            from: { story, blockId, offset: 0 },
            to: { story, blockId, offset: 2 },
          },
        });
        seen.add("createComment");
        seen.add("restoreCommentState");
        document = exact(document, {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(101, "00000011", "reply"),
          anchor: { kind: "reply", parentId: 100 },
        });
        document = exact(document, {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(102, "00000012", "point"),
          anchor: { kind: "point", at: { story, blockId, offset: 2 } },
        });
        const pointAnchors = anchorSequence(document).filter(
          (node) => node.type === "commentReference" && node.id === 102,
        );
        for (const [index, command] of commands.entries()) {
          const op: DocumentOp =
            command === "edit"
              ? {
                  type: DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT,
                  id: 100,
                  content: [paragraph("00000010", `changed${index}`)],
                  patch: { initials: null, date: "2026-01-02T00:00:00Z" },
                }
              : {
                  type: DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
                  id: 100,
                  status: command === "open" ? "open" : "resolved",
                };
          document = exact(document, op);
          seen.add(op.type);
        }
        document = exact(document, {
          type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
          id: 101,
          scope: "reply",
        });
        seen.add("deleteComment");
        document = exact(document, {
          type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
          id: 100,
          scope: "thread",
        });
        expect(document.package.document.comments?.map(({ id }) => id)).toEqual(
          [102],
        );
        expect(anchorSequence(document)).toEqual(pointAnchors);
        expect(document.package.document.comments?.at(0)?.preserved).toEqual(
          comment(102, "00000012", "point").preserved,
        );
      },
    ),
    {
      seed: 20261004,
      numRuns: 50,
      id: "generated comment histories preserve exact state, declaration order, opaque markup and owned anchors",
    },
  );
  expect([...seen].toSorted()).toEqual(Object.keys(COMMANDS).toSorted());
});

test("revision association derives the legacy parent relation and anchors without wrapping markers", () => {
  const document = seed("absent");
  const first = document.package.document.content.at(0);
  if (first?.type !== "paragraph") throw new Error("Missing paragraph");
  first.content = [
    {
      type: "insertion",
      info: { id: 7, author: "Reviewer" },
      content: first.content,
    },
  ];
  const changed = exact(document, {
    type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
    comment: comment(100, "00000010", "review"),
    anchor: { kind: "revision", story: OP_STORIES.MAIN, revisionId: 7 },
  });
  expect(changed.package.document.comments?.at(0)?.parentId).toBe(7);
  expect(
    leafSpans(
      changed.package.document.content.at(0)?.type === "paragraph"
        ? (changed.package.document.content.at(0)?.content ?? [])
        : [],
    )
      .filter(({ node }) => isCommentAnchor(node))
      .every(({ ancestors }) =>
        ancestors.every(
          ({ type }) => type !== "insertion" && type !== "deletion",
        ),
      ),
  ).toBe(true);
  expect(freshCommentId(changed).unwrap()).toBe(101);
});

test("revision-associated comments on empty paragraph marks preserve undo and redo", () => {
  const document = seed("absent");
  const first = document.package.document.content.at(0);
  if (first?.type !== "paragraph") throw new Error("Missing paragraph");
  first.content = [];
  first.pPrMark = { kind: "ins", info: { id: 7, author: "Reviewer" } };
  const changed = exact(document, {
    type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
    comment: comment(100, "00000010", "review"),
    anchor: { kind: "revision", story: OP_STORIES.MAIN, revisionId: 7 },
  });
  expect(changed.package.document.comments?.at(0)?.parentId).toBe(7);
  expect(anchorSequence(changed)).toEqual([
    { type: "commentReference", id: 100 },
  ]);
});

test.each([...PARAGRAPH_MARK_CHANGE_KINDS, "properties" as const])(
  "generated paragraph revision comments preserve exact history for %s",
  async (revisionKind) => {
    await assertProperty(
      fc.property(
        fc.constantFrom(
          "main" as const,
          "header" as const,
          "note" as const,
          "textBox" as const,
        ),
        fc.constantFrom("", "text", "longer text"),
        (storyKind, text) => {
          const document = seed("absent");
          const stories = {
            main: OP_STORIES.MAIN,
            header: { kind: "header", rId: "rIdHeader" },
            note: { kind: "footnote", id: 1 },
            // A text box's paragraph, named through the story drawing it.
            textBox: OP_STORIES.MAIN,
          } as const satisfies Record<typeof storyKind, OpStory>;
          const story = stories[storyKind];
          const [box] = textBoxStoriesIn(document, OP_STORIES.MAIN);
          const first = storyParagraphs(
            storyBody(
              document,
              storyKind === "textBox" && box !== undefined ? box : story,
            ),
          ).at(0)?.paragraph;
          if (!first) throw new Error("Missing paragraph");
          first.content =
            text === "" ? [] : paragraph("00000001", text).content;
          const info = { id: 7, author: "Reviewer" };
          if (revisionKind === "properties") {
            first.propertyChanges = [{ type: "paragraphPropertyChange", info }];
          } else {
            first.pPrMark = { kind: revisionKind, info };
          }
          const changed = exact(document, {
            type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
            comment: comment(100, "00000010", "review"),
            anchor: { kind: "revision", story, revisionId: 7 },
          });
          expect(changed.package.document.comments?.at(0)?.parentId).toBe(7);
          expect(anchorSequence(changed)).toEqual(
            text === ""
              ? [{ type: "commentReference", id: 100 }]
              : [
                  { type: "commentRangeStart", id: 100 },
                  { type: "commentRangeEnd", id: 100 },
                  { type: "commentReference", id: 100 },
                ],
          );
        },
      ),
      {
        seed: 20261008,
        numRuns: 30,
        id: "generated paragraph revision comments preserve exact history for %s",
      },
    );
  },
);

test("comment inverses refuse changed owned text and preserve unrelated package identity", () => {
  const document = seed("absent");
  const op = {
    type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
    comment: comment(100, "00000010", "root"),
    anchor: {
      kind: "point",
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
    },
  } as const;
  const applied = applyDocumentOp(document, op).unwrap();
  expect(applied.document.package.headers).toBe(document.package.headers);
  const other = document.package.document.content.at(1);
  expect(applied.document.package.document.content.at(1)).toBe(other);
  const changed = applyDocumentOp(applied.document, {
    type: DOCUMENT_OP_TYPES.INSERT_TEXT,
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 2 },
    text: "x",
  }).unwrap();
  expect(applyDocumentOps(changed.document, applied.inverse).isErr()).toBe(
    true,
  );
  expect(toOpEnvelope(op).schema).toBe(DOCUMENT_OP_SCHEMA_VERSION);
});

test("every comment package-operation generator exercises its exact inverse in every story", async () => {
  const observed = new Set<string>();
  await assertProperty(
    fc.property(
      packageDocumentArbitrary,
      opSeedArbitrary,
      (document, inputSeed) => {
        for (const kind of Object.values(DOCUMENT_OP_TYPES)) {
          if (!Object.hasOwn(COMMANDS, kind)) continue;
          for (const story of GENERATED_PACKAGE_STORIES) {
            const generated = generatedCaseFor({
              document,
              seed: inputSeed,
              story,
              kind,
            });
            exact(generated.document, generated.op);
            observed.add(generated.op.type);
          }
        }
      },
    ),
    {
      seed: 20261005,
      numRuns: 8,
      id: "every comment package-operation generator exercises its exact inverse in every story",
    },
  );
  expect([...observed].toSorted()).toEqual(Object.keys(COMMANDS).toSorted());
});

test("generated text and revision histories retain live comment ownership and exact reversible state", async () => {
  await assertProperty(
    fc.property(
      fc.array(
        fc.constantFrom(
          "direct",
          "tracked",
          "delete",
          "accept",
          "reject",
          "split",
          "join",
        ),
        { minLength: 2, maxLength: 10 },
      ),
      (commands) => {
        let document = seed("present");
        document = exact(document, {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(100, "00000010", "thread"),
          anchor: {
            kind: "range",
            from: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
            to: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 5 },
          },
        });
        document = exact(document, {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(101, "00000011", "reply"),
          anchor: { kind: "reply", parentId: 100 },
        });
        const definitions = structuredClone(document.package.document.comments);
        let revisionId = 1000;
        let paragraphId = 0x1000;
        for (const command of commands) {
          const available = storyParagraphs(document.package.document);
          const first =
            command === "delete" || command === "split"
              ? available.find(
                  ({ paragraph: block }) => paragraphLength(block) > 0,
                )?.paragraph
              : available.at(0)?.paragraph;
          if (!first?.paraId) throw new Error("Missing first paragraph");
          const start = {
            story: OP_STORIES.MAIN,
            blockId: first.paraId,
            offset: 0,
            zeroWidthBefore: 0,
          };
          const stamp = {
            id: revisionId++,
            author: "Reviewer",
            date: "2026-01-01T00:00:00Z",
          };
          const firstFreshRevision = revisionId;
          const newIds = {
            revision: Array.from(
              { length: 16 },
              (_, index) => firstFreshRevision + index,
            ),
          };
          revisionId += 16;
          let op: DocumentOp;
          switch (command) {
            case "direct":
              op = {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: start,
                text: "x",
                newIds,
              };
              break;
            case "tracked":
              op = {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: start,
                text: "y",
                revision: stamp,
                newIds,
              };
              break;
            case "delete":
              op = {
                type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                from: start,
                to: { ...start, offset: 1 },
                revision: stamp,
                newIds,
              };
              break;
            case "accept":
            case "reject":
              op = {
                type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
                story: OP_STORIES.MAIN,
                revisionIds: Array.from(
                  { length: revisionId },
                  (_, index) => index,
                ),
                decision: command,
              };
              break;
            case "split":
              op = {
                type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
                at: { ...start, offset: 1 },
                newBlockId: (paragraphId++).toString(16).padStart(8, "0"),
                newHalf: "second",
                newIds,
              };
              break;
            case "join": {
              const next = storyParagraphs(document.package.document).at(
                1,
              )?.paragraph;
              if (!next?.paraId) continue;
              op = {
                type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
                story: OP_STORIES.MAIN,
                blockId: first.paraId,
                nextBlockId: next.paraId,
                survivor: "first",
                newIds,
              };
              break;
            }
            default: {
              const unreachable: never = command;
              throw new Error(String(unreachable));
            }
          }
          if (command === "delete") {
            const planned = planTrackedDeletion(document, {
              from: op.type === "deleteRange" ? op.from : start,
              to: { ...start, offset: 1 },
              revision: stamp,
              newIds,
            }).unwrap();
            const beforeAnchors = anchorSequence(document);
            const applied = applyDocumentOps(document, planned).unwrap();
            expect(anchorSequence(applied.document)).toStrictEqual(
              beforeAnchors,
            );
            expect(
              applyDocumentOps(
                applied.document,
                JSON.parse(JSON.stringify(applied.inverse)),
              ).unwrap().document,
            ).toStrictEqual(document);
            document = applied.document;
          } else {
            const result = applyDocumentOp(document, op);
            if (result.isErr()) continue;
            document = exact(document, op);
          }
          expect(document.package.document.comments).toStrictEqual(definitions);
          expect(commentDocumentIssue(document)).toBeUndefined();
        }
      },
    ),
    {
      seed: 20261006,
      numRuns: 40,
      id: "generated text and revision histories retain live comment ownership and exact reversible state",
    },
  );
});

test("generated interior source-shaped comment histories undo and redo the complete journal", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom(0, 1, 3, 4, 5, 6),
      fc.constantFrom("point" as const, "range" as const),
      fc.boolean(),
      (offset, kind, ownUndefined) => {
        const original = seed(ownUndefined ? "undefined" : "absent");
        original.package.relationships = new Map([
          [
            "rId8",
            {
              id: "rId8",
              type: "urn:opaque",
              target: "opaque.bin",
              targetMode: "Internal",
            },
          ],
        ]);
        const first = original.package.document.content.at(0);
        if (first?.type !== "paragraph")
          throw new Error("Missing source paragraph");
        first.content = [
          {
            type: "run",
            formatting: { bold: true, language: { val: "cs-CZ" } },
            preservedAttributes: [
              {
                namespace: "urn:source",
                name: "stamp",
                value: "authored",
                foreignNamespace: {
                  preferredPrefix: "src",
                  compatibility: "required",
                },
              },
            ],
            content: [{ type: "text", text: "A😀éB" }],
          },
        ];
        const claims = claimForeignNamespaces({ records: original.package });
        if (!claims) throw new Error("Missing source namespace");
        original.package.foreignNamespaces = claims;
        if (ownUndefined) Reflect.set(first, "formatting", undefined);
        const at = { story: OP_STORIES.MAIN, blockId: "00000001", offset };
        const root: CommentOp = {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(100, "00000010", "root"),
          anchor:
            kind === "point"
              ? { kind, at }
              : { kind, from: at, to: { ...at, offset: 6 } },
        };
        const ops: CommentOp[] = [
          root,
          {
            type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
            comment: comment(101, "00000011", "reply"),
            anchor: { kind: "reply", parentId: 100 },
          },
          {
            type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
            comment: comment(102, "00000012", "nested"),
            anchor: { kind: "reply", parentId: 101 },
          },
          {
            type: DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
            id: 100,
            status: "resolved",
          },
          { type: DOCUMENT_OP_TYPES.DELETE_COMMENT, id: 100, scope: "thread" },
        ];
        let current = original;
        const inverse: (readonly DocumentOp[])[] = [];
        for (const op of ops) {
          const next = applyDocumentOp(current, op).unwrap();
          inverse.unshift(next.inverse);
          current = next.document;
          expect(commentDocumentIssue(current)).toBeUndefined();
        }
        const final = current;
        const redo: (readonly DocumentOp[])[] = [];
        for (const step of inverse) {
          const next = applyDocumentOps(
            current,
            JSON.parse(JSON.stringify(step)),
          ).unwrap();
          redo.unshift(next.inverse);
          current = next.document;
        }
        expect(current).toStrictEqual(original);
        for (const step of redo)
          current = applyDocumentOps(
            current,
            JSON.parse(JSON.stringify(step)),
          ).unwrap().document;
        expect(current).toStrictEqual(final);
      },
    ),
    {
      seed: 20261007,
      numRuns: 60,
      id: "generated interior source-shaped comment histories undo and redo the complete journal",
    },
  );
});

test("generated comment inverses refuse changes to unowned run fields", async () => {
  await assertProperty(
    fc.property(fc.string(), fc.boolean(), (attribute, bold) => {
      const document = seed("absent");
      const created = applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
        comment: comment(100, "00000010", "root"),
        anchor: {
          kind: "point",
          at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 },
        },
      }).unwrap();
      const inverse = created.inverse.at(0);
      if (inverse?.type !== DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE)
        throw new Error("Missing inverse");
      const entry = inverse.state.anchors.at(0);
      if (!entry) throw new Error("Missing anchor paragraph");
      const mismatched = {
        ...inverse,
        state: {
          ...inverse.state,
          anchors: [
            {
              ...entry,
              content: entry.content.map((node) => {
                if (node.type !== "run") return node;
                const changed = structuredClone(node);
                changed.formatting = { bold };
                changed.preservedAttributes = [
                  {
                    namespace: "urn:example:ext",
                    foreignNamespace: {
                      preferredPrefix: "ext",
                      compatibility: "required",
                    },
                    name: "stamp",
                    value: attribute,
                  },
                ];
                return changed;
              }),
            },
          ],
        },
      };
      expect(applyDocumentOp(created.document, mismatched).isErr()).toBe(true);
      expect(created.document.package.document.content.at(1)).toBe(
        document.package.document.content.at(1),
      );
    }),
    {
      seed: 20261008,
      numRuns: 40,
      id: "generated comment inverses refuse changes to unowned run fields",
    },
  );
});

test("generated tracked and controlled comment anchors allocate exact package-owned cut pools", async () => {
  await assertProperty(
    fc.property(
      fc.integer({ min: 1, max: 4 }),
      fc.constantFrom("point" as const, "range" as const),
      fc.oneof(
        fc.integer({ min: 200, max: 300 }),
        fc.integer({ min: 500, max: 800 }),
      ),
      fc.integer({ min: 1, max: 3 }),
      fc.integer({ min: 0, max: 8 }),
      (depth, kind, revisionBase, offset, commentIdGap) => {
        const document = seed("absent");
        const first = document.package.document.content.at(0);
        if (first?.type !== "paragraph") throw new Error("Missing paragraph");
        for (let index = 0; index < depth; index++)
          first.content = [
            {
              type: "insertion",
              info: {
                id: revisionBase + index,
                author: "A",
                date: "2026-01-02T00:00:00Z",
              },
              content: first.content,
            },
          ];
        first.content = [
          {
            type: "inlineSdt",
            properties: { id: 400, sdtType: "richText", tag: "owned" },
            content: first.content,
          },
        ];
        const at = { story: OP_STORIES.MAIN, blockId: "00000001", offset };
        const rootId = freshCommentId(document).unwrap() + commentIdGap;
        const create: CommentOp = {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(rootId, "00000010", "root"),
          anchor:
            kind === "point"
              ? { kind, at }
              : { kind, from: at, to: { ...at, offset: offset + 1 } },
        };
        const newIds = allocateCommentAnchorIds(document, create).unwrap();
        expect(
          allocateCommentAnchorIds(document, create).unwrap(),
        ).toStrictEqual(newIds);
        expect(newIds.revision?.length).toBeGreaterThan(0);
        for (const id of newIds.revision ?? [])
          expect(id).toBeGreaterThan(rootId);
        let current = exact(document, { ...create, newIds });
        const replyId = freshCommentId(current).unwrap();
        const reply = {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(replyId, "00000011", "reply"),
          anchor: { kind: "reply", parentId: rootId },
        } as const;
        const replyIds = allocateCommentAnchorIds(current, reply).unwrap();
        for (const id of replyIds.revision ?? [])
          expect(id).toBeGreaterThan(replyId);
        current = exact(current, {
          ...reply,
          newIds: replyIds,
        });
        const cutRevisionId = newIds.revision?.at(0);
        if (cutRevisionId === undefined)
          throw new Error("Tracked anchor must allocate a cut revision");
        const revisionComment = {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: comment(
            freshCommentId(current).unwrap(),
            "00000012",
            "revision",
          ),
          anchor: {
            kind: "revision",
            story: OP_STORIES.MAIN,
            revisionId: cutRevisionId,
          },
        } as const;
        current = exact(current, {
          ...revisionComment,
          newIds: allocateCommentAnchorIds(current, revisionComment).unwrap(),
        });
        expect(commentDocumentIssue(current)).toBeUndefined();
        for (const id of newIds.revision ?? [])
          expect(id).toBeGreaterThan(revisionBase + depth - 1);
        for (const id of newIds.control ?? []) expect(id).toBeGreaterThan(400);
      },
    ),
    {
      seed: 20261009,
      numRuns: 24,
      id: "generated tracked and controlled comment anchors allocate exact package-owned cut pools",
    },
  );
});

test.each([
  ["point", 1],
  ["point", 2],
  ["range", 1],
  ["range", 2],
] as const)(
  "a reply below %s-anchored loaded replies %i deep takes the anchored ancestor's markers",
  (kind, depth) => {
    const at = { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 };
    const document = exact(seed("present"), {
      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
      comment: comment(100, "00000010", "root"),
      anchor:
        kind === "point"
          ? { kind, at }
          : { kind, from: at, to: { ...at, offset: 4 } },
    });
    // Loaded replies own no body markers; the package accepts them under an anchored root.
    let parentId = 100;
    for (let level = 1; level <= depth; level += 1) {
      const loaded: Comment = {
        ...comment(100 + level, `0000001${level}`, "loaded"),
        parentId,
      };
      document.package.document.comments = [
        ...(document.package.document.comments ?? []),
        loaded,
      ];
      parentId = loaded.id;
    }
    expect(commentDocumentIssue(document)).toBeUndefined();
    const ownsAnchor = (current: Document, id: number) =>
      anchorSequence(current).some((node) => "id" in node && node.id === id);
    expect(ownsAnchor(document, parentId)).toBe(false);
    const replyId = 100 + depth + 1;
    const replied = exact(document, {
      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
      comment: comment(replyId, "00000019", "child"),
      anchor: { kind: "reply", parentId },
    });
    const created = replied.package.document.comments?.find(
      ({ id }) => id === replyId,
    );
    expect(created?.parentId).toBe(parentId);
    expect(ownsAnchor(replied, replyId)).toBe(true);
  },
);

test("a loaded root comment without source anchors is accepted, preserved and read-only", () => {
  const document = seed("present");
  document.package.document.comments = [comment(200, "00000020", "orphan")];
  expect(orphanRootCommentIds(document)).toEqual(new Set([200]));
  expect(commentDocumentIssue(document)).toBeDefined();
  expect(commentDocumentIssue(document, "all")).toBeUndefined();
  for (const op of [
    {
      type: DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
      id: 200,
      status: "resolved",
    },
    { type: DOCUMENT_OP_TYPES.DELETE_COMMENT, id: 200, scope: "thread" },
    {
      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
      comment: comment(201, "00000021", "reply"),
      anchor: { kind: "reply", parentId: 200 },
    },
  ] satisfies CommentOp[]) {
    const result = applyDocumentOp(document, op);
    expect(result.isErr()).toBe(true);
    if (result.isErr())
      expect(result.error.message).toContain("preserved read-only");
  }
  const at = { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 };
  const created = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
    comment: comment(202, "00000022", "anchored"),
    anchor: { kind: "range", from: at, to: { ...at, offset: 3 } },
  }).unwrap();
  expect(
    created.document.package.document.comments?.map(({ id }) => id),
  ).toEqual([200, 202]);
  expect(
    commentDocumentIssue(created.document, orphanRootCommentIds(document)),
  ).toBeUndefined();
  const undone = applyDocumentOps(created.document, created.inverse).unwrap();
  expect(undone.document).toStrictEqual(document);
});

test("a comment whose range opens between blocks is read, removed, replied to and restored exactly", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          paragraph("00000001", "alpha"),
          { type: "commentRangeStart", id: 300 },
          {
            type: "paragraph",
            paraId: "00000002",
            content: [
              { type: "run", content: [{ type: "text", text: "omega" }] },
              { type: "commentRangeEnd", id: 300 },
              { type: "commentReference", id: 300 },
            ],
          },
        ],
      },
    },
  };
  setDocumentBodyComments(document.package.document, [
    comment(300, "00000030", "between"),
  ]);
  // The start between blocks pairs with the end inside the paragraph.
  expect(commentDocumentIssue(document, "all")).toBeUndefined();
  // Removing the thread takes its marker between blocks too, and the
  // inverse puts it back in its place.
  const removed = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
    id: 300,
    scope: "thread",
  }).unwrap();
  expect(
    removed.document.package.document.content.map(({ type }) => type),
  ).toEqual(["paragraph", "paragraph"]);
  expect(commentAnchorsIn(removed.document)).toEqual([]);
  expect(commentDocumentIssue(removed.document, "all")).toBeUndefined();
  expect(
    applyDocumentOps(removed.document, removed.inverse).unwrap().document,
  ).toStrictEqual(document);
  // A reply's start goes at the start of the text the boundary opens on.
  const replied = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
    comment: comment(301, "00000031", "reply"),
    anchor: { kind: "reply", parentId: 300 },
  }).unwrap();
  const repliedTo = replied.document.package.document.content.at(2);
  expect(
    repliedTo?.type === "paragraph"
      ? repliedTo.content.map((node) =>
          "id" in node ? `${node.type}:${String(node.id)}` : node.type,
        )
      : [],
  ).toEqual([
    "commentRangeStart:301",
    "run",
    "commentRangeEnd:300",
    "commentRangeEnd:301",
    "commentReference:300",
    "commentReference:301",
  ]);
  expect(commentDocumentIssue(replied.document, "all")).toBeUndefined();
  expect(
    applyDocumentOps(replied.document, replied.inverse).unwrap().document,
  ).toStrictEqual(document);
  // Content and resolution touch no anchor, so they still apply.
  expect(
    applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
      id: 300,
      status: "resolved",
    }).isOk(),
  ).toBe(true);
});

test("a fresh comment id wraps to the lowest free id once the highest is taken", async () => {
  expect(freshCommentId(seed("absent")).unwrap()).toBe(0);
  await assertProperty(
    fc.property(
      fc.uniqueArray(fc.integer({ min: 0, max: 40 }), { maxLength: 8 }),
      (low) => {
        const document = seed("absent");
        const ids = [...low, MAX_REVISION_ID];
        setDocumentBodyComments(
          document.package.document,
          ids.map((id, index) =>
            comment(id, (index + 0x100).toString(16).padStart(8, "0"), "taken"),
          ),
        );
        let lowestFree = 0;
        while (ids.includes(lowestFree)) lowestFree += 1;
        expect(freshCommentId(document).unwrap()).toBe(lowestFree);
      },
    ),
    { numRuns: 30, id: "fresh comment id wraps to the lowest free id" },
  );
});

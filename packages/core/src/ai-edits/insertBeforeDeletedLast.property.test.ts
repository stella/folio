/**
 * A block put beside a container's last paragraphs, once those are deleted as
 * tracked changes. The deletion takes the break before the
 * paragraph and leaves its mark, so accepting runs the words before it on:
 * a block put among them must not take those words.
 */

import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { storyParagraphs } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import { FolioDocxReviewer } from "./headless";

setDefaultTimeout(propertyTestTimeout(120_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const WORD_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NAMESPACES = `xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="${R}"`;

/** What a paragraph can be where it stands last, by its properties. */
const PROPERTIES = {
  plain: "",
  heading: '<w:pStyle w:val="Heading1"/>',
  listItem:
    '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720"/>',
  centered: '<w:jc w:val="center"/>',
} as const;
type Kind = keyof typeof PROPERTIES;

const CONTAINERS = ["body", "cell", "footnote", "header"] as const;
type Container = (typeof CONTAINERS)[number];

const ids = (index: number) => `1000000${index}`;
const SECTION = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
const paragraph = (
  id: string,
  text: string,
  kind: Kind = "plain",
  section = "",
) =>
  `<w:p w14:paraId="${id}"><w:pPr>${PROPERTIES[kind]}${section}</w:pPr>` +
  `${text === "" ? "" : `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;

type Shape = {
  container: Container;
  kinds: readonly Kind[];
  blank: boolean;
  /** Whether the body's last paragraph ends a section of its own. */
  section?: boolean;
};

/** `kinds` in order, the last one blank where `blank` says so. */
const textsOf = ({ kinds, blank }: Shape): string[] =>
  kinds.map((_, index) =>
    blank && index === kinds.length - 1 ? "" : `Clause ${index}.`,
  );

const documentOf = async (shape: Shape): Promise<ArrayBuffer> => {
  const { container, kinds } = shape;
  const texts = textsOf(shape);
  const blocks = kinds
    .map((kind, index) =>
      paragraph(
        ids(index),
        texts[index] ?? "",
        kind,
        shape.section === true &&
          container === "body" &&
          index === kinds.length - 1
          ? SECTION
          : "",
      ),
    )
    .join("");
  const inside = (name: Container, otherwise: string) =>
    container === name ? blocks : otherwise;
  const opening = `<w:p w14:paraId="20000001"><w:r><w:t>Opening.</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`;
  const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${blocks}</w:tc></w:tr></w:tbl>${paragraph("20000002", "Closing.")}`;
  const parts = {
    document: `<w:document ${NAMESPACES}><w:body>${opening}${container === "cell" ? cell : inside("body", "")}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
    footnotes: `<w:footnotes ${NAMESPACES}><w:footnote w:id="1">${inside("footnote", paragraph("20000003", "Note."))}</w:footnote></w:footnotes>`,
    header1: `<w:hdr ${NAMESPACES}>${inside("header", paragraph("20000004", "Header."))}</w:hdr>`,
    styles: `<w:styles ${NAMESPACES}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`,
    numbering: `<w:numbering ${NAMESPACES}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  } as const;
  const types = {
    document: "document.main",
    footnotes: "footnotes",
    header1: "header",
    styles: "styles",
    numbering: "numbering",
  } as const satisfies Record<keyof typeof parts, string>;
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${DECLARATION}<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${Object.entries(
      types,
    )
      .map(
        ([name, type]) =>
          `<Override PartName="/word/${name}.xml" ContentType="${WORD_TYPE}.${type}+xml"/>`,
      )
      .join("")}</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${DECLARATION}<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${DECLARATION}<Relationships xmlns="${PACKAGE}/relationships">${[
      ["footnotes", "footnotes"],
      ["header", "header1"],
      ["styles", "styles"],
      ["numbering", "numbering"],
    ]
      .map(
        ([type, target], index) =>
          `<Relationship Id="rId${index + 1}" Type="${R}/${type}" Target="${target}.xml"/>`,
      )
      .join("")}</Relationships>`,
  );
  for (const [name, xml] of Object.entries(parts))
    zip.set(`word/${name}.xml`, `${DECLARATION}${xml}`);
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

const storyOf = (container: Container) => {
  switch (container) {
    case "body":
    case "cell":
      return undefined;
    case "footnote":
      return { type: "footnote", noteId: 1 } as const;
    case "header":
      return { type: "header", relationshipId: "rId2" } as const;
    default:
      return container satisfies never;
  }
};

const snapshotOf = (reviewer: FolioDocxReviewer, container: Container) => {
  const story = storyOf(container);
  return story === undefined
    ? reviewer.snapshot()
    : (reviewer.snapshotStory(story) ?? panic("The story exists."));
};

const readTexts = (reviewer: FolioDocxReviewer, container: Container) =>
  snapshotOf(reviewer, container).blocks.map(({ text }) => text);

/** One call; the reason each operation was refused for, by id. */
const send = (
  reviewer: FolioDocxReviewer,
  container: Container,
  operations: FolioDocumentOperation[],
  mode: Mode = "tracked-changes",
) => {
  const story = storyOf(container);
  const batch = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode,
    operations,
  } as const;
  const options = {
    snapshot: snapshotOf(reviewer, container),
    undefinedReferences: "refuse",
  } as const;
  const { skipped, undoHandle } =
    story === undefined
      ? reviewer.applyDocumentOperations(batch, options)
      : reviewer.applyDocumentOperationsToStory({ ...options, story, batch });
  return {
    refused: new Map(skipped.map(({ id, reason }) => [id, reason])),
    undoHandle,
  };
};

const INSERTED = ["First new.", "Second new."] as const;

type Mode = "direct" | "tracked-changes";

type Case = {
  shape: Shape;
  /** How many of the paragraphs that end the container are deleted. */
  deleted: number;
  /** The paragraph the blocks are put beside, among the deleted ones. */
  anchor: number;
  side: "before" | "after";
  calls: "one each" | "together";
  mode: Mode;
};

const caseArbitrary: fc.Arbitrary<Case> = fc
  .record({
    container: fc.constantFrom(...CONTAINERS),
    kinds: fc.array(
      fc.constantFrom<Kind>(
        ...Object.keys(PROPERTIES).filter((kind): kind is Kind =>
          Object.hasOwn(PROPERTIES, kind),
        ),
      ),
      { minLength: 2, maxLength: 4 },
    ),
    alike: fc.boolean(),
    blank: fc.boolean(),
    deleted: fc.integer({ min: 1, max: 3 }),
    anchor: fc.nat({ max: 2 }),
    side: fc.constantFrom("before", "after"),
    calls: fc.constantFrom("one each", "together"),
    mode: fc.constantFrom<Mode>("direct", "tracked-changes"),
  })
  .map(
    ({
      container,
      kinds,
      alike,
      blank,
      deleted,
      anchor,
      side,
      calls,
      mode,
    }) => {
      const [first] = kinds;
      const count = Math.min(deleted, kinds.length - 1);
      return {
        shape: {
          container,
          kinds: alike && first !== undefined ? kinds.map(() => first) : kinds,
          blank,
        },
        deleted: count,
        anchor: anchor % count,
        side,
        calls,
        mode,
      };
    },
  );

test("blocks put beside deleted last paragraphs stay paragraphs of their own", async () => {
  await assertProperty(
    fc.asyncProperty(
      caseArbitrary,
      async ({ shape, deleted, anchor, side, calls, mode }) => {
        const { container, kinds } = shape;
        const reviewer = await FolioDocxReviewer.fromBuffer(
          await documentOf(shape),
          { author: "Reviewer" },
        );
        const original = readTexts(reviewer, container);
        const kept = kinds.length - deleted;
        const removed = kinds.slice(kept).map((_, index) => ids(kept + index));
        for (const blockId of removed)
          expect(
            send(reviewer, container, [
              { id: "delete", type: "deleteBlock", blockId },
            ]).refused.size,
          ).toBe(0);
        const deletedOnly = reviewer.fork();
        deletedOnly.acceptAll();
        const without = readTexts(deletedOnly, container);

        const blockId =
          removed[anchor] ?? panic("The anchor is a deleted paragraph.");
        const insertions = INSERTED.map((text): FolioDocumentOperation => ({
          id: text,
          type: side === "before" ? "insertBeforeBlock" : "insertAfterBlock",
          blockId,
          text,
        }));
        const refused = new Map<string, string>();
        const batches =
          calls === "together"
            ? [insertions]
            : insertions.map((insertion) => [insertion]);
        let firstPrecedesAnchor = false;
        for (const [index, operations] of batches.entries()) {
          for (const [id, reason] of send(reviewer, container, operations, mode)
            .refused)
            refused.set(id, reason);
          if (index > 0) continue;
          const { blocks } = snapshotOf(reviewer, container);
          firstPrecedesAnchor =
            blocks.findIndex(({ text }) => text === INSERTED[0]) <
            blocks.findIndex(({ id }) => id === blockId);
        }
        expect([...refused]).toEqual([]);

        const rejected = reviewer.fork();
        rejected.rejectAll();
        if (mode === "tracked-changes")
          expect(readTexts(rejected, container)).toEqual(original);
        else
          expect(
            readTexts(rejected, container).filter(
              (text) => !INSERTED.some((inserted) => inserted === text),
            ),
          ).toEqual(original);

        reviewer.acceptAll();
        // Sent alone, each goes right after its anchor, ahead of the earlier,
        // unless the earlier one had to go before the anchor.
        const landed =
          side === "after" && calls === "one each" && !firstPrecedesAnchor
            ? INSERTED.toReversed()
            : INSERTED;
        const at = without.indexOf(`Clause ${kept - 1}.`) + 1;
        expect(readTexts(reviewer, container)).toEqual(
          without.toSpliced(at, 0, ...landed),
        );
      },
    ),
    {
      id: "blocks put beside deleted last paragraphs stay paragraphs of their own",
      numRuns: 150,
    },
  );
});

/** Properties a caller asks a new paragraph for. */
const REQUESTED = {
  none: {},
  heading: { styleId: "Heading1" },
  centered: { alignment: "center" },
  spaced: { spacing: { spaceAfter: 240 } },
} as const;
type Requested = keyof typeof REQUESTED;

const EDITS = ["deletion", "first", "second"] as const;
type Edit = (typeof EDITS)[number];
type Decision = { edit: Edit; accepted: boolean };

const read = (reviewer: FolioDocxReviewer, container: Container) =>
  snapshotOf(reviewer, container).blocks.map((block) => {
    if (block.kind === "diagnostic") return panic("No block is a diagnostic.");
    const { text, styleId, statedNumbering, directAlignment, directSpacing } =
      block;
    return { text, styleId, statedNumbering, directAlignment, directSpacing };
  });

/** The property changes that belong to another change. */
const ownedPropertyChanges = (
  reviewer: FolioDocxReviewer,
  container: Container,
): Set<number> => {
  const { document, headers, footnotes } = reviewer.toDocument().package;
  const story = {
    body: document.content,
    cell: document.content,
    footnote: footnotes?.flatMap(({ content }) => content) ?? [],
    header: [...(headers?.values() ?? [])].flatMap(({ content }) => content),
  }[container];
  const owned = new Set<number>();
  for (const { paragraph: held } of storyParagraphs({ content: story }))
    for (const { info, resolvesWith } of held.propertyChanges ?? [])
      if (resolvesWith !== undefined) owned.add(info.id);
  return owned;
};

const reopen = async (reviewer: FolioDocxReviewer, author: string) =>
  FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), { author });

const decisionCase = fc.record({
  shape: fc.record({
    container: fc.constantFrom(...CONTAINERS),
    kinds: fc.array(
      fc.constantFrom<Kind>("plain", "heading", "listItem", "centered"),
      { minLength: 2, maxLength: 3 },
    ),
    blank: fc.constant(false),
    section: fc.boolean(),
  }),
  requested: fc.tuple(
    fc.constantFrom<Requested>("none", "heading", "centered", "spaced"),
    fc.constantFrom<Requested>("none", "heading", "centered", "spaced"),
  ),
  authors: fc.constantFrom("one", "each their own"),
  decisions: fc
    .shuffledSubarray([...EDITS], { minLength: 3, maxLength: 3 })
    .chain((order) =>
      fc.tuple(
        ...order.map((edit) =>
          fc.boolean().map((accepted): Decision => ({ edit, accepted })),
        ),
      ),
    ),
  reopens: fc.boolean(),
});

test("a deletion of the last paragraph and the insertions before it are decided in any order", async () => {
  await assertProperty(
    fc.asyncProperty(
      decisionCase,
      async ({ shape, requested, authors, decisions, reopens }) => {
        const { container, kinds } = shape;
        const authorOf = (edit: Edit) =>
          authors === "one" ? "Reviewer" : edit;
        let reviewer = await FolioDocxReviewer.fromBuffer(
          await documentOf(shape),
          { author: authorOf("deletion") },
        );
        const original = read(reviewer, container);
        const last = ids(kinds.length - 1);
        const editOf = new Map<number, Edit>();
        const operations: Record<Edit, FolioDocumentOperation> = {
          deletion: { id: "deletion", type: "deleteBlock", blockId: last },
          first: {
            id: "first",
            type: "insertBeforeBlock",
            blockId: last,
            text: INSERTED[0],
            ...REQUESTED[requested[0]],
          },
          second: {
            id: "second",
            type: "insertBeforeBlock",
            blockId: last,
            text: INSERTED[1],
            ...REQUESTED[requested[1]],
          },
        };
        // Asked for no properties, a new paragraph takes those the deleted one
        // shows, which its deletion made the last kept paragraph's.
        const lastAt = original.findIndex(
          ({ text }) => text === `Clause ${kinds.length - 1}.`,
        );
        const lent = original.at(lastAt - 1);
        const inserted = new Map<Edit, ReturnType<typeof read>[number]>();
        for (const edit of EDITS) {
          const unsaved = send(reviewer.fork(), container, [operations[edit]]);
          reviewer = await reopen(reviewer, authorOf(edit));
          const before = {
            document: reviewer.toDocument(),
            changes: reviewer.getChanges(),
          };
          const { refused, undoHandle } = send(reviewer, container, [
            operations[edit],
          ]);
          // Saved and reopened or not, the answer is the same.
          expect(refused).toEqual(unsaved.refused);
          expect(refused).toEqual(new Map());
          const probe = reviewer.fork();
          if (undoHandle === null) panic("An applied operation can be undone.");
          expect(reviewer.undoDocumentOperations(undoHandle).status).toBe(
            "undone",
          );
          expect({
            document: reviewer.toDocument(),
            changes: reviewer.getChanges(),
          }).toEqual(before);
          reviewer = probe;
          // A property change that belongs to the deletion is decided with it,
          // whichever call wrote it.
          const owned = ownedPropertyChanges(reviewer, container);
          for (const { id } of reviewer.getChanges())
            if (!editOf.has(id))
              editOf.set(id, owned.has(id) ? "deletion" : edit);
          const words = edit === "first" ? INSERTED[0] : INSERTED[1];
          if (edit !== "deletion")
            inserted.set(
              edit,
              read(reviewer, container).find(({ text }) => text === words) ??
                panic("The insertion landed."),
            );
        }
        for (const [edit, wanted] of [
          ["first", requested[0]],
          ["second", requested[1]],
        ] as const) {
          const block = inserted.get(edit);
          if (wanted === "none")
            expect({ ...block, text: "" }).toEqual({ ...lent, text: "" });
          if (wanted === "heading") expect(block?.styleId).toBe("Heading1");
          if (wanted === "centered")
            expect(block?.directAlignment).toBe("center");
        }

        for (const { edit, accepted } of decisions) {
          for (const change of reviewer.getChanges()) {
            const owner =
              editOf.get(change.id) ?? panic("A change belongs to an edit.");
            if (owner !== edit) continue;
            if (accepted) reviewer.acceptChange(change);
            else reviewer.rejectChange(change);
          }
          if (reopens) reviewer = await reopen(reviewer, "Reviewer");
        }
        reviewer = await reopen(reviewer, "Reviewer");
        expect(reviewer.getChanges()).toEqual([]);

        const kept = new Set(
          decisions.flatMap(({ edit, accepted }) => (accepted ? [edit] : [])),
        );
        const landed = EDITS.flatMap((edit) => {
          const block = kept.has(edit) ? inserted.get(edit) : undefined;
          return block === undefined ? [] : [block];
        });
        const expected = original.toSpliced(
          lastAt,
          kept.has("deletion") ? 1 : 0,
          ...landed,
        );
        const result = read(reviewer, container);
        // The deletion takes the break of the last block inserted before it:
        // with that block rejected, the deleted paragraph's mark stays, empty.
        const markAt = lastAt + landed.length;
        const leavesMark = kept.has("deletion") && !kept.has("second");
        expect(
          leavesMark && result.at(markAt)?.text === ""
            ? result.toSpliced(markAt, 1)
            : result,
        ).toEqual(expected);
      },
    ),
    {
      id: "a deletion of the last paragraph and the insertions before it are decided in any order",
      numRuns: 200,
    },
  );
});

// The deleted paragraph's mark holds a property change made after the
// deletion, which the kept words show. A block put between them would take it
// from the words, so it is refused, whatever its own properties and whoever
// made the change, before a save and after it.
test.each(["Second", "Editor"])(
  "a block is refused where the kept words show properties set after the deletion (by %s)",
  async (author) => {
    const editor = await FolioDocxReviewer.fromBuffer(
      await documentOf({
        container: "body",
        kinds: ["plain", "plain"],
        blank: false,
      }),
      { author: "Editor" },
    );
    const original = read(editor, "body");
    for (const operation of [
      { id: "deletion", type: "deleteBlock", blockId: ids(1) },
      {
        id: "restyle",
        type: "setBlockParagraphProperties",
        blockId: ids(1),
        properties: { alignment: "center" },
      },
    ] satisfies FolioDocumentOperation[])
      expect(send(editor, "body", [operation]).refused).toEqual(new Map());
    for (const reviewer of [editor.fork(), await reopen(editor, author)])
      for (const [mode, requested] of [
        ["direct", "none"],
        ["direct", "heading"],
        ["tracked-changes", "none"],
        ["tracked-changes", "centered"],
        ["tracked-changes", "heading"],
      ] as const) {
        const before = {
          document: reviewer.toDocument(),
          changes: reviewer.getChanges(),
        };
        expect(
          send(
            reviewer,
            "body",
            [
              {
                id: "insertion",
                type: "insertBeforeBlock",
                blockId: ids(1),
                text: "New.",
                ...REQUESTED[requested],
              },
            ],
            mode,
          ).refused,
        ).toEqual(new Map([["insertion", "pendingParagraphPropertyChange"]]));
        expect({
          document: reviewer.toDocument(),
          changes: reviewer.getChanges(),
        }).toEqual(before);
        const rejected = reviewer.fork();
        rejected.rejectAll();
        expect(read(rejected, "body")).toEqual(original);
      }
  },
);

// The block put first gives the deleted paragraph's mark its own properties.
// A tracked one still copies the kept words, as the first would. After a
// direct one nothing says which paragraph is new, so the second copies what
// stands there: the first, one call each and together alike.
test.each([
  ["tracked-changes", "one each"],
  ["tracked-changes", "together"],
  ["direct", "one each"],
  ["direct", "together"],
] as const)(
  "a second block copies what a call of its own does (%s, %s)",
  async (mode, calls) => {
    for (const kinds of [
      ["plain", "plain"],
      ["centered", "plain"],
      ["plain", "heading"],
    ] as const) {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await documentOf({ container: "body", kinds, blank: false }),
        { author: "Editor" },
      );
      const words = read(reviewer, "body").at(-2);
      send(reviewer, "body", [
        { id: "deletion", type: "deleteBlock", blockId: ids(1) },
      ]);
      const insertions: FolioDocumentOperation[] = [
        {
          id: "first",
          type: "insertBeforeBlock",
          blockId: ids(1),
          text: "First new.",
          styleId: "Heading1",
        },
        {
          id: "second",
          type: "insertBeforeBlock",
          blockId: ids(1),
          text: "Second new.",
        },
      ];
      for (const batch of calls === "together"
        ? [insertions]
        : insertions.map((insertion) => [insertion]))
        expect(send(reviewer, "body", batch, mode).refused).toEqual(new Map());
      reviewer.acceptAll();
      const result = read(reviewer, "body");
      expect(result.map(({ text }) => text)).toEqual([
        "Opening.[^1]",
        "Clause 0.",
        "First new.",
        "Second new.",
      ]);
      expect(result.at(2)?.styleId).toBe("Heading1");
      const copied = mode === "direct" ? result.at(2) : words;
      expect({ ...result.at(3), text: "" }).toEqual({ ...copied, text: "" });
    }
  },
);

test.each(CONTAINERS)(
  "deleting the deleted last paragraph again changes nothing (%s)",
  async (container) => {
    for (const inserts of [false, true])
      for (const author of ["Editor", "Second"]) {
        const editor = await FolioDocxReviewer.fromBuffer(
          await documentOf({
            container,
            kinds: ["plain", "heading"],
            blank: false,
          }),
          { author: "Editor" },
        );
        const deletion = (id: string): FolioDocumentOperation => ({
          id,
          type: "deleteBlock",
          blockId: ids(1),
        });
        expect(send(editor, container, [deletion("first")]).refused).toEqual(
          new Map(),
        );
        if (inserts)
          expect(
            send(editor, container, [
              {
                id: "insertion",
                type: "insertBeforeBlock",
                blockId: ids(1),
                text: "New.",
              },
            ]).refused,
          ).toEqual(new Map());
        const again = await reopen(editor, author);
        const before = again.toDocument().package;
        expect(send(again, container, [deletion("again")]).refused).toEqual(
          new Map([["again", "noopOperation"]]),
        );
        expect(again.toDocument().package).toEqual(before);
      }
  },
);

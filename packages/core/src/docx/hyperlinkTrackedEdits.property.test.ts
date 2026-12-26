/**
 * Edits at every offset of paragraphs whose links hold tracked changes.
 *
 * The model keeps every tracked record outside the links (a link's tracked
 * text is a tracked record holding a piece of the link), text typed inside
 * link text stays linked, a closed slice keeps its own links, and the text,
 * its links and its tracked state survive a full save and reopen.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type DocumentOpRefusalReason,
  INHERIT_RUN_PROPS,
  OP_STORIES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document, ParagraphContent } from "../types/document";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const NAMESPACES =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const STAMPED = 'w:author="A" w:date="2024-01-01T00:00:00Z"';
const run = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (id: number, text: string) =>
  `<w:ins w:id="${String(id)}" ${STAMPED}>${run(text)}</w:ins>`;
const del = (id: number, text: string) =>
  `<w:del w:id="${String(id)}" ${STAMPED}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const link = (inner: string) =>
  `<w:hyperlink w:anchor="target">${inner}</w:hyperlink>`;
const TRACKED_MARK = `<w:pPr><w:rPr><w:ins w:id="9" ${STAMPED}/></w:rPr></w:pPr>`;

/** Each paragraph's id and markup: links holding tracked changes, and one holding none. */
const PARAGRAPHS = {
  "10000001": `${run("Before ")}${link(`${run("link ")}${ins(1, "added")}`)}${run(" after.")}`,
  "10000002": `${run("Before ")}${link(`${run("link ")}${del(2, "removed")}`)}${run(" after.")}`,
  "10000003": `${TRACKED_MARK}${run("Before ")}${link(`${ins(3, "added ")}${del(4, "removed")}`)}${run(" after.")}`,
  "10000004": `${run("Before ")}${link(`${del(5, "old")}${ins(6, "new")}`)}${run(" after.")}`,
  "10000005": `${run("Before ")}${link(run("plain link"))}${run(" after.")}`,
} as const;
type BlockId = keyof typeof PARAGRAPHS;
const BLOCK_IDS = Object.keys(PARAGRAPHS).filter((id): id is BlockId =>
  Object.hasOwn(PARAGRAPHS, id),
);

const fixture = async (): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const body = BLOCK_IDS.map(
    (id) => `<w:p w14:paraId="${id}">${PARAGRAPHS[id]}</w:p>`,
  ).join("");
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body><w:bookmarkStart w:id="0" w:name="target"/><w:bookmarkEnd w:id="0"/>${body}<w:sectPr/></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

const TRACKED_STATES = {
  plain: "plain",
  inserted: "inserted",
  deleted: "deleted",
} as const;
type TrackedState = (typeof TRACKED_STATES)[keyof typeof TRACKED_STATES];

/** One unit of a paragraph's text: what it reads, whether a link holds it, and its tracked state. */
type Unit = { text: string; linked: boolean; state: TrackedState };

/** The paragraph's text units in logical order, the fixture's only leaves. */
const unitsOf = (
  items: readonly ParagraphContent[],
  linked = false,
  state: TrackedState = TRACKED_STATES.plain,
): Unit[] =>
  items.flatMap((item): Unit[] => {
    switch (item.type) {
      case "run":
        return item.content.flatMap((leaf) =>
          leaf.type === "text"
            ? [...leaf.text].map((text) => ({ text, linked, state }))
            : [],
        );
      case "hyperlink":
        return unitsOf(item.children, true, state);
      case "insertion":
        return unitsOf(
          item.content,
          linked,
          state === TRACKED_STATES.deleted ? state : TRACKED_STATES.inserted,
        );
      case "deletion":
        return unitsOf(item.content, linked, TRACKED_STATES.deleted);
      default:
        return [];
    }
  });

/** Whether a tracked record stands inside a link: the model has no such form. */
const trackedInsideLink = (
  items: readonly ParagraphContent[],
  insideLink = false,
): boolean =>
  items.some((item) => {
    switch (item.type) {
      case "hyperlink":
        return trackedInsideLink(item.children, true);
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        return insideLink || trackedInsideLink(item.content, insideLink);
      default:
        return false;
    }
  });

const paragraphContent = (
  document: Document,
  blockId: BlockId,
): ParagraphContent[] => {
  for (const block of document.package.document.content)
    if (block.type === "paragraph" && block.paraId === blockId)
      return block.content;
  throw new Error(`the document lost paragraph ${blockId}`);
};

/**
 * Whether a closed slice's text is linked where it lands: as the slice says,
 * whatever link runs across the point, as an editor paste keeps its own marks.
 */
const closedSliceLinked = ({
  sliceLinked,
}: {
  sliceLinked: boolean;
  insideLink: boolean;
}): boolean => sliceLinked;

const EDITS = {
  typeText: "typeText",
  pasteClosed: "pasteClosed",
  pasteIntoLink: "pasteIntoLink",
  deleteRange: "deleteRange",
} as const;
type Edit = (typeof EDITS)[keyof typeof EDITS];

const STAMP = { id: 50, author: "B", date: "2024-02-02T00:00:00Z" };
const NEW_IDS = { revision: [60, 61, 62, 63, 64, 65] };
const TYPED = "Z";
const PASTED = "P";
const pastedRun = {
  type: "run",
  content: [{ type: "text", text: PASTED }],
} satisfies ParagraphContent;

type Step = {
  blockId: BlockId;
  edit: Edit;
  from: number;
  to: number;
  tracked: boolean;
};

const opFor = ({ blockId, edit, from, to, tracked }: Step): DocumentOp => {
  const at = (offset: number) => ({
    story: OP_STORIES.MAIN,
    blockId,
    offset,
  });
  // Cutting a record that carries ids needs new ones, tracked or not.
  const stamped = tracked
    ? { revision: STAMP, newIds: NEW_IDS }
    : { newIds: NEW_IDS };
  switch (edit) {
    case EDITS.typeText:
      return {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: at(from),
        text: TYPED,
        runProps: INHERIT_RUN_PROPS,
        ...stamped,
      };
    case EDITS.pasteClosed:
      return {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at(from),
        slice: { content: [pastedRun], openStart: 0, openEnd: 0 },
        ...stamped,
      };
    case EDITS.pasteIntoLink:
      return {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at(from),
        slice: {
          content: [
            {
              type: "hyperlink",
              anchor: "target",
              href: "#target",
              children: [pastedRun],
            },
          ],
          openStart: 1,
          openEnd: 1,
        },
        ...stamped,
      };
    case EDITS.deleteRange:
      return {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at(from),
        to: at(to),
        ...stamped,
      };
    default: {
      const unhandled: never = edit;
      return unhandled;
    }
  }
};

const POINT_EDITS = [
  EDITS.typeText,
  EDITS.pasteClosed,
  EDITS.pasteIntoLink,
] as const;

/**
 * An edit of one fixture paragraph: a point edit at any gap of it, or a
 * deletion of a range holding at least one unit, tracked or direct.
 */
const stepArbitrary = (widths: ReadonlyMap<BlockId, number>) =>
  fc.constantFrom(...BLOCK_IDS).chain((blockId) => {
    const width = widths.get(blockId) ?? 0;
    const point = fc.integer({ min: 0, max: width }).chain((from) =>
      fc.record({
        blockId: fc.constant(blockId),
        edit: fc.constantFrom(...POINT_EDITS),
        from: fc.constant(from),
        to: fc.constant(from),
        tracked: fc.boolean(),
      }),
    );
    const range = fc.integer({ min: 0, max: width - 1 }).chain((from) =>
      fc.record({
        blockId: fc.constant(blockId),
        edit: fc.constant(EDITS.deleteRange),
        from: fc.constant(from),
        to: fc.integer({ min: from + 1, max: width }),
        tracked: fc.boolean(),
      }),
    );
    return fc.oneof(point, range);
  });

/**
 * Why `edit` is refused at a point, if it is; `insideUntrackedLink` says both
 * neighbours are link text no tracked record holds.
 */
const expectedRefusal = (
  edit: Edit,
  insideUntrackedLink: boolean,
): DocumentOpRefusalReason | undefined => {
  switch (edit) {
    // Typed text and a closed slice cut whatever they land in,
    // tracked-removed text too.
    case EDITS.typeText:
    case EDITS.pasteClosed:
    case EDITS.deleteRange:
      return undefined;
    // A slice opened into a link continues a link piece standing at the
    // paragraph's level; a piece under a tracked record is not one.
    case EDITS.pasteIntoLink:
      return insideUntrackedLink
        ? undefined
        : DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH;
    default: {
      const unhandled: never = edit;
      return unhandled;
    }
  }
};

/**
 * The tracked state of a unit a direct edit inserts: typed text joins the
 * run of the unit before it, else of the unit after it, skipping removed
 * text; a closed slice stands at the paragraph's level, and a slice opened
 * into a link continues untracked link text.
 */
const directInsertedState = (
  edit: Exclude<Edit, typeof EDITS.deleteRange>,
  left: Unit | undefined,
  right: Unit | undefined,
): TrackedState => {
  switch (edit) {
    case EDITS.typeText: {
      const host = [left, right].find(
        (unit) => unit !== undefined && unit.state !== TRACKED_STATES.deleted,
      );
      return host?.state ?? TRACKED_STATES.plain;
    }
    case EDITS.pasteClosed:
    case EDITS.pasteIntoLink:
      return TRACKED_STATES.plain;
    default: {
      const unhandled: never = edit;
      return unhandled;
    }
  }
};

/** The units a deletion should leave. */
const deletedUnits = (
  before: readonly Unit[],
  { from, to, tracked }: Step,
): Unit[] => {
  if (!tracked) return [...before.slice(0, from), ...before.slice(to)];
  return before.map((unit, index) =>
    index >= from && index < to
      ? { ...unit, state: TRACKED_STATES.deleted }
      : unit,
  );
};

describe("edits inside links that hold tracked changes", () => {
  test("keep tracked records outside links, link text linked, and survive save and reopen", async () => {
    const document = await fixture();
    const widths = new Map(
      BLOCK_IDS.map((id) => [
        id,
        unitsOf(paragraphContent(document, id)).length,
      ]),
    );
    for (const id of BLOCK_IDS)
      expect(trackedInsideLink(paragraphContent(document, id))).toBe(false);

    await assertProperty(
      fc.property(stepArbitrary(widths), async (step) => {
        const { blockId, edit, tracked } = step;
        const before = unitsOf(paragraphContent(document, blockId));
        const left = before[step.from - 1];
        const right = before[step.from];
        const insideLink = left?.linked === true && right?.linked === true;
        const insideDeletion =
          left?.state === TRACKED_STATES.deleted &&
          right?.state === TRACKED_STATES.deleted;
        const refusal = expectedRefusal(
          edit,
          insideLink &&
            left.state === TRACKED_STATES.plain &&
            right.state === TRACKED_STATES.plain,
        );

        const applied = applyDocumentOps(document, [opFor(step)]);
        if (applied.isErr()) {
          expect(refusal).toBe(applied.error.reason);
          return;
        }
        expect(refusal).toBeUndefined();

        const content = paragraphContent(applied.value.document, blockId);
        expect(trackedInsideLink(content)).toBe(false);
        const after = unitsOf(content);
        if (edit === EDITS.deleteRange)
          expect(after).toEqual(deletedUnits(before, step));
        else {
          const text = edit === EDITS.typeText ? TYPED : PASTED;
          const unit = after[step.from];
          expect(unit?.text).toBe(text);
          expect([
            ...after.slice(0, step.from),
            ...after.slice(step.from + 1),
          ]).toEqual(before);
          switch (edit) {
            case EDITS.typeText:
              // Inside tracked-removed text, typed text is the closed run a
              // paste of it would insert.
              if (insideDeletion)
                expect(unit?.linked).toBe(
                  closedSliceLinked({ sliceLinked: false, insideLink }),
                );
              else if (insideLink) expect(unit?.linked).toBe(true);
              if (left?.linked !== true && right?.linked !== true)
                expect(unit?.linked).toBe(false);
              break;
            case EDITS.pasteClosed:
              expect(unit?.linked).toBe(
                closedSliceLinked({ sliceLinked: false, insideLink }),
              );
              break;
            case EDITS.pasteIntoLink:
              expect(unit?.linked).toBe(true);
              break;
            default: {
              const unhandled: never = edit;
              return unhandled;
            }
          }
          expect(unit?.state).toBe(
            tracked
              ? TRACKED_STATES.inserted
              : directInsertedState(edit, left, right),
          );
        }

        const saved = await repackDocx(applied.value.document, {
          updateModifiedDate: false,
        });
        const reopened = await parseDocx(saved, { preloadFonts: false });
        const reread = paragraphContent(reopened, blockId);
        expect(trackedInsideLink(reread)).toBe(false);
        expect(unitsOf(reread)).toEqual(after);
      }),
      {
        id: "an edit inside a link holding tracked changes keeps the canonical form and its text",
        numRuns: 300,
        examples: [
          [
            {
              blockId: "10000003",
              edit: EDITS.pasteClosed,
              from: 9,
              to: 9,
              tracked: true,
            },
          ],
          [
            {
              blockId: "10000003",
              edit: EDITS.typeText,
              from: 9,
              to: 9,
              tracked: true,
            },
          ],
          [
            {
              blockId: "10000001",
              edit: EDITS.deleteRange,
              from: 5,
              to: 9,
              tracked: true,
            },
          ],
          [
            {
              blockId: "10000004",
              edit: EDITS.pasteIntoLink,
              from: 9,
              to: 9,
              tracked: false,
            },
          ],
          // Inside tracked-removed text, typed and pasted.
          [
            {
              blockId: "10000002",
              edit: EDITS.typeText,
              from: 15,
              to: 15,
              tracked: false,
            },
          ],
          [
            {
              blockId: "10000002",
              edit: EDITS.pasteClosed,
              from: 15,
              to: 15,
              tracked: true,
            },
          ],
          // Inside another author's insertion, typed directly.
          [
            {
              blockId: "10000001",
              edit: EDITS.typeText,
              from: 14,
              to: 14,
              tracked: false,
            },
          ],
        ],
      },
    );
  });
});

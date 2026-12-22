/**
 * The batch contract as single calls. Every operation of a listed sequence is
 * bound against the snapshot the sequence was read at, restated against the
 * document the operations before it left, and sent alone. What the sequence
 * does as one batch is what this replay does.
 *
 * The replay knows each earlier call only through what a caller sees: its
 * result, its receipt's `paragraphIdentity`, and the document read back.
 * It follows every snapshot character to where it stands now, so an offset
 * follows its words through a join; it follows every snapshot paragraph to
 * the id it has now, or knows it gone. An insertion beside a joined paragraph
 * goes beside the paragraph that holds its words; one beside a deleted
 * paragraph lands in the hole it left. It imports nothing from either engine
 * (`folio-replay-oracle` lint rule).
 *
 * It models main-story paragraphs: the operation types in `ADDRESS_KINDS`,
 * outside tables. Anything else panics instead of guessing.
 */
import { panic } from "better-result";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioAIBlock,
  type FolioAIEditSnapshot,
  type FolioDocumentOperation,
  type FolioDocumentOperationBatchInput,
  type FolioDocumentOperationMode,
  type FolioDocumentOperationResult,
} from "@stll/folio-core/server";

// Paragraph ids are hexadecimal. Keep this comparison independent of the engine.
const idKey = (id: string) => id.toUpperCase();

/** What a replay sends to: a reviewer, or any session that reads and applies like one. */
export type ReplayTarget = {
  getContent(): readonly FolioAIBlock[];
  snapshot(): FolioAIEditSnapshot;
  applyDocumentOperations(
    batch: FolioDocumentOperationBatchInput,
    options: { snapshot: FolioAIEditSnapshot; undefinedReferences: "refuse" },
  ): FolioDocumentOperationResult;
};

/** How an operation names where it acts: a paragraph, a point in one, or the gap beside one. */
const ADDRESS_KINDS = {
  replaceBlock: "block",
  deleteBlock: "block",
  mergeBlockWithNext: "block",
  setBlockParagraphProperties: "block",
  commentOnBlock: "block",
  splitBlock: "offset",
  insertBeforeBlock: "gap",
  insertAfterBlock: "gap",
} as const satisfies Partial<
  Record<FolioDocumentOperation["type"], "block" | "offset" | "gap">
>;

type ModeledOperation = Extract<
  FolioDocumentOperation,
  { type: keyof typeof ADDRESS_KINDS }
>;

const isModeled = (
  operation: FolioDocumentOperation,
): operation is ModeledOperation =>
  Object.hasOwn(ADDRESS_KINDS, operation.type);

type ParagraphIdentity = NonNullable<
  FolioDocumentOperationResult["applied"][number]["paragraphIdentity"]
>;

/** One listed operation as its single call left it. */
export type ReplayOutcome =
  | { id: string; status: "applied"; paragraphIdentity?: ParagraphIdentity }
  | { id: string; status: "skipped"; reason: string };

/**
 * Why the replay skips an operation without sending it: what it names is
 * gone, so a single call naming it would find no block.
 */
export const GONE_REASON = "missingBlock";

/** A character: where it stood in the snapshot (null when written since), and whether a pending deletion hides it. */
type Character = {
  origin: { key: string; offset: number } | null;
  deleted: boolean;
};

/**
 * A paragraph as the replay follows it. `key` is the paragraph: its snapshot
 * id, or the id it was given when a call put it in. `id` is what it is called
 * now, which a deletion of the paragraph after it can change.
 */
type Paragraph = { key: string; id: string; characters: Character[] };

/**
 * What became of a paragraph that is gone. A deleted one leaves a hole: the
 * paragraphs right before and after it when it went. A joined one lives on
 * in the paragraph that holds its words, as its receipt says.
 */
type Gone =
  | { type: "deleted"; before: string | undefined; after: string | undefined }
  | { type: "joined"; into: string };

type Gap = { side: "before" | "after"; id: string };

const visibleLength = ({ characters }: Paragraph): number =>
  characters.filter(({ deleted }) => !deleted).length;

const written = (count: number): Character[] =>
  Array.from({ length: count }, () => ({ origin: null, deleted: false }));

/** The model of the document a replay restates against. */
class ReplayModel {
  private paragraphs: Paragraph[];
  private readonly gone = new Map<string, Gone>();
  /**
   * By paragraph key: the paragraphs the sequence put right after it, an
   * insertion after it or the second half of a split of it, in the order
   * they were put in.
   */
  private readonly putAfter = new Map<string, string[]>();
  private readonly snapshotText: ReadonlyMap<string, string>;

  constructor(blocks: readonly FolioAIBlock[]) {
    this.snapshotText = new Map(blocks.map(({ id, text }) => [id, text]));
    this.paragraphs = blocks.map((block) => ({
      key: block.id,
      id: block.id,
      characters: Array.from(block.text, (_, offset) => ({
        origin: { key: block.id, offset },
        deleted: false,
      })),
    }));
  }

  private byKey(key: string): Paragraph | undefined {
    return this.paragraphs.find((paragraph) => paragraph.key === key);
  }

  private byId(id: string): Paragraph {
    return (
      this.paragraphs.find((paragraph) => idKey(paragraph.id) === idKey(id)) ??
      panic("The replay lost a paragraph a receipt names", { id })
    );
  }

  /** The id a snapshot paragraph has now, or undefined when it is gone. */
  idOf(snapshotId: string): string | undefined {
    return this.byKey(snapshotId)?.id;
  }

  /** Where a snapshot offset stands now: a paragraph id and an offset in its visible text. */
  pointOf(
    snapshotId: string,
    offset: number,
  ): { id: string; offset: number } | undefined {
    const length = this.snapshotText.get(snapshotId)?.length ?? 0;
    // The end of a paragraph is the point after its last character.
    const [lookup, past] = offset < length ? [offset, 0] : [length - 1, 1];
    if (lookup < 0) {
      const id = this.idOf(snapshotId);
      return id === undefined ? undefined : { id, offset: 0 };
    }
    for (const paragraph of this.paragraphs) {
      const at = paragraph.characters.findIndex(
        ({ origin }) => origin?.key === snapshotId && origin.offset === lookup,
      );
      if (at < 0) continue;
      const before = paragraph.characters
        .slice(0, at + past)
        .filter(({ deleted }) => !deleted).length;
      return { id: paragraph.id, offset: before };
    }
    return undefined;
  }

  /** The gap an insertion beside `snapshotId` restates to (contract 3.3). */
  gapOf(snapshotId: string, side: Gap["side"]): Gap {
    if (side === "before") return this.before(snapshotId);
    const put = this.putAfter.get(snapshotId) ?? [];
    // The last of them in the document; where none stands, the last put in.
    const standing = this.paragraphs.filter(({ key }) => put.includes(key));
    return this.after(standing.at(-1)?.key ?? put.at(-1) ?? snapshotId);
  }

  private recordPut(key: string, put: readonly string[]): void {
    this.putAfter.set(key, [...(this.putAfter.get(key) ?? []), ...put]);
  }

  private goneOf(key: string): Gone {
    return this.gone.get(key) ?? panic("A paragraph went untracked", { key });
  }

  private after(key: string): Gap {
    const paragraph = this.byKey(key);
    if (paragraph !== undefined) return { side: "after", id: paragraph.id };
    const gone = this.goneOf(key);
    if (gone.type === "joined") return this.after(gone.into);
    if (gone.before !== undefined) return this.after(gone.before);
    const first =
      this.paragraphs.at(0) ?? panic("The container holds no paragraph");
    return { side: "before", id: first.id };
  }

  private before(key: string): Gap {
    const paragraph = this.byKey(key);
    if (paragraph !== undefined) return { side: "before", id: paragraph.id };
    const gone = this.goneOf(key);
    if (gone.type === "joined") return this.before(gone.into);
    if (gone.after !== undefined) return this.before(gone.after);
    const last =
      this.paragraphs.at(-1) ?? panic("The container holds no paragraph");
    return { side: "after", id: last.id };
  }

  /** `paragraph` deleted: it leaves a hole. */
  private remove(paragraph: Paragraph): void {
    const at = this.paragraphs.indexOf(paragraph);
    this.gone.set(paragraph.key, {
      type: "deleted",
      before: this.paragraphs[at - 1]?.key,
      after: this.paragraphs[at + 1]?.key,
    });
    this.paragraphs.splice(at, 1);
  }

  /** `retired` joined into `survivor`, which holds its words now. */
  private join(retired: Paragraph, survivor: Paragraph): void {
    this.gone.set(retired.key, { type: "joined", into: survivor.key });
    this.paragraphs.splice(this.paragraphs.indexOf(retired), 1);
  }

  /** Follow what one applied call did, read from its receipt and the document after it. */
  record({
    operation,
    sent,
    mode,
    identity,
    blockIds,
    after,
  }: {
    operation: ModeledOperation;
    sent: ModeledOperation;
    mode: FolioDocumentOperationMode;
    identity: ParagraphIdentity | undefined;
    blockIds: readonly string[] | undefined;
    after: readonly FolioAIBlock[];
  }): void {
    const known = new Set(this.paragraphs.map(({ id }) => idKey(id)));
    const textOf = (id: string): string =>
      after.find((block) => idKey(block.id) === idKey(id))?.text ??
      panic("The document lost a paragraph the replay expects", { id });
    const put = after
      .filter(({ id }) => !known.has(idKey(id)))
      .map(({ id }) => id);
    // The receipt names every paragraph the call put in, and no other.
    const expected = put.map(idKey);
    if (
      blockIds === undefined
        ? put.length !== 0
        : blockIds.length === 0 ||
          blockIds.length !== put.length ||
          blockIds.some((id, index) => idKey(id) !== expected[index])
    )
      return panic(
        "A receipt's blockIds differ from the paragraphs its call put in",
        {
          put,
          blockIds,
        },
      );
    switch (sent.type) {
      case "mergeBlockWithNext": {
        const first = this.byId(sent.blockId);
        const second =
          this.paragraphs[this.paragraphs.indexOf(first) + 1] ??
          panic("A merge applied with no paragraph after it", {
            id: sent.blockId,
          });
        if (identity === undefined) {
          // Tracked: both paragraphs stay; the separator is written into the first.
          first.characters.push(
            ...written(textOf(first.id).length - visibleLength(first)),
          );
          break;
        }
        if (identity.type !== "joined")
          return panic("A merge reported no join", { identity });
        const survivor = this.byId(identity.blockId);
        const retired = this.byId(identity.retiredBlockId);
        const separator =
          textOf(survivor.id).length -
          visibleLength(first) -
          visibleLength(second);
        survivor.characters = [
          ...first.characters,
          ...written(separator),
          ...second.characters,
        ];
        this.join(retired, survivor);
        break;
      }
      case "deleteBlock": {
        const deleted = this.byId(sent.blockId);
        const remains = after.some(({ id }) => idKey(id) === idKey(deleted.id));
        const keep = () => {
          if (!remains) this.remove(deleted);
          else if (mode === "direct") deleted.characters = [];
          else
            for (const character of deleted.characters)
              character.deleted = true;
        };
        switch (identity?.type) {
          case "deletedFinalHoldsPrevious": {
            const previous = this.byId(identity.retiredBlockId);
            this.remove(deleted);
            previous.id = identity.blockId;
            break;
          }
          case "joined": {
            if (idKey(identity.retiredBlockId) === idKey(deleted.id)) {
              this.remove(deleted);
              break;
            }
            // A tracked deletion took the mark of the same author's pending
            // inserted paragraph, which joins the paragraph after it at once.
            const retired = this.byId(identity.retiredBlockId);
            const survivor = this.byId(identity.blockId);
            if (
              this.paragraphs.indexOf(survivor) !==
              this.paragraphs.indexOf(retired) + 1
            )
              return panic("A join retired no paragraph before its survivor", {
                identity,
              });
            survivor.characters = [
              ...retired.characters,
              ...survivor.characters,
            ];
            this.join(retired, survivor);
            keep();
            break;
          }
          case "retained":
          case undefined:
            keep();
            break;
          default:
            identity satisfies never;
        }
        break;
      }
      case "splitBlock": {
        const split = this.byId(sent.blockId);
        const [id] = put;
        if (id === undefined || put.length !== 1)
          return panic("A split put in other than one paragraph", { put });
        let seen = 0;
        const at = split.characters.findIndex(({ deleted }) => {
          if (deleted) return false;
          seen += 1;
          return seen > sent.offset;
        });
        const cut = at < 0 ? split.characters.length : at;
        const second = {
          key: id,
          id,
          characters: split.characters.slice(cut),
        };
        split.characters = split.characters.slice(0, cut);
        this.paragraphs.splice(this.paragraphs.indexOf(split) + 1, 0, second);
        this.recordPut(split.key, put);
        break;
      }
      case "insertBeforeBlock":
      case "insertAfterBlock": {
        const anchor = this.byId(sent.blockId);
        const added = put.map((id) => ({
          key: id,
          id,
          characters: written(textOf(id).length),
        }));
        const at =
          this.paragraphs.indexOf(anchor) +
          (sent.type === "insertAfterBlock" ? 1 : 0);
        this.paragraphs.splice(at, 0, ...added);
        if (operation.type === "insertAfterBlock")
          this.recordPut(operation.blockId, put);
        break;
      }
      case "replaceBlock": {
        const replaced = this.byId(sent.blockId);
        const kept =
          mode === "direct"
            ? []
            : replaced.characters.map(({ origin }) => ({
                origin,
                deleted: true,
              }));
        replaced.characters = [...kept, ...written(textOf(replaced.id).length)];
        break;
      }
      case "setBlockParagraphProperties":
      case "commentOnBlock":
        break;
      default:
        sent satisfies never;
    }
    this.agreeWith(after);
  }

  /**
   * The model must read as the document does: the same paragraphs, and each
   * snapshot character where the model says it is. A mismatch is a case the
   * model does not cover, never one to paper over.
   */
  private agreeWith(after: readonly FolioAIBlock[]): void {
    const order = after.map(({ id }) => idKey(id));
    const ids = this.paragraphs.map(({ id }) => idKey(id));
    if (order.length !== ids.length || ids.some((id) => !order.includes(id)))
      panic("The replay's paragraphs differ from the document's", {
        order,
        ids,
      });
    this.paragraphs.sort(
      (left, right) =>
        order.indexOf(idKey(left.id)) - order.indexOf(idKey(right.id)),
    );
    for (const block of after) {
      const paragraph = this.byId(block.id);
      const visible = paragraph.characters.filter(({ deleted }) => !deleted);
      const misread =
        visible.length !== block.text.length ||
        visible.some(
          ({ origin }, offset) =>
            origin !== null &&
            this.snapshotText.get(origin.key)?.[origin.offset] !==
              block.text[offset],
        );
      if (misread)
        panic("The replay's words differ from the document's", {
          id: block.id,
          text: block.text,
        });
    }
  }
}

const mainParagraphs = (target: ReplayTarget): FolioAIBlock[] => {
  const blocks = target.getContent();
  const unmodeled = blocks.find(
    (block) => block.kind === "diagnostic" || block.table !== undefined,
  );
  if (unmodeled !== undefined)
    panic("The replay models paragraphs outside tables only", {
      id: unmodeled.id,
    });
  return [...blocks];
};

/** `operation` restated against the model, or null where what it names is gone. */
const restate = (
  model: ReplayModel,
  operation: ModeledOperation,
): ModeledOperation | null => {
  switch (operation.type) {
    case "replaceBlock":
    case "deleteBlock":
    case "mergeBlockWithNext":
    case "setBlockParagraphProperties":
    case "commentOnBlock": {
      const blockId = model.idOf(operation.blockId);
      return blockId === undefined ? null : { ...operation, blockId };
    }
    case "splitBlock": {
      const point = model.pointOf(operation.blockId, operation.offset);
      return point === undefined
        ? null
        : { ...operation, blockId: point.id, offset: point.offset };
    }
    case "insertBeforeBlock":
    case "insertAfterBlock": {
      const gap = model.gapOf(
        operation.blockId,
        operation.type === "insertAfterBlock" ? "after" : "before",
      );
      return gap.side === "after"
        ? { ...operation, type: "insertAfterBlock", blockId: gap.id }
        : { ...operation, type: "insertBeforeBlock", blockId: gap.id };
    }
    default:
      operation satisfies never;
      return panic("Unknown modeled operation");
  }
};

type ReplayOptions<Reading> = {
  target: ReplayTarget;
  operations: readonly FolioDocumentOperation[];
  mode: FolioDocumentOperationMode;
  /** What to read of the document after each listed operation. */
  read: (target: ReplayTarget) => Reading;
};

/** Each listed operation's outcome, and the document read after each. */
export type ListedReplay<Reading> = {
  outcomes: ReplayOutcome[];
  readings: Reading[];
};

/**
 * `operations`, read at `target`'s document, sent to it one at a time in
 * listed order, each restated against what the ones before it left.
 */
export const replayInListedOrder = <Reading>({
  target,
  operations,
  mode,
  read,
}: ReplayOptions<Reading>): ListedReplay<Reading> => {
  const model = new ReplayModel(mainParagraphs(target));
  const outcomes: ReplayOutcome[] = [];
  const readings: Reading[] = [];
  for (const operation of operations) {
    if (!isModeled(operation))
      return panic("The replay does not model this operation", {
        type: operation.type,
      });
    if (operation.precondition !== undefined)
      return panic("The replay models no preconditions", { id: operation.id });
    const sent = restate(model, operation);
    if (sent === null)
      outcomes.push({
        id: operation.id,
        status: "skipped",
        reason: GONE_REASON,
      });
    else {
      const result = target.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [sent],
        },
        { snapshot: target.snapshot(), undefinedReferences: "refuse" },
      );
      const applied = result.applied.at(0);
      const skipped = result.skipped.at(0);
      if (applied !== undefined) {
        model.record({
          operation,
          sent,
          mode,
          identity: applied.paragraphIdentity,
          blockIds: applied.blockIds,
          after: mainParagraphs(target),
        });
        outcomes.push(
          applied.paragraphIdentity === undefined
            ? { id: operation.id, status: "applied" }
            : {
                id: operation.id,
                status: "applied",
                paragraphIdentity: applied.paragraphIdentity,
              },
        );
      } else if (skipped !== undefined)
        outcomes.push({
          id: operation.id,
          status: "skipped",
          reason: skipped.reason,
        });
      else panic("A single call neither applied nor skipped its operation");
    }
    readings.push(read(target));
  }
  return { outcomes, readings };
};

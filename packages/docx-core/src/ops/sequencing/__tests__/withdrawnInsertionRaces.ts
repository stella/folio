import type {
  Document,
  Paragraph,
  ParagraphContent,
  Run,
} from "../../../model/document";
import { storyParagraphs } from "../../blocks";
import {
  compileEditorIntent,
  createEditorIntentIdAllocator,
  type EditorIntent,
} from "../../editorIntent";
import { equalForStaleness } from "../../equality";
import { formatParaId, type IdLease } from "../../idLease";
import { childNodes, type InlineNode } from "../../leaves";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../../types";
import { applyBatch } from "../applyBatch";
import { createClient } from "../client";
import { createSequencer } from "../sequencer";
import { canonicalBase } from "./canonicalEdits";

/*
 * One person deletes a pending insertion that cut a container in two, or a
 * piece of that container, while another edits beside it, in it, or decides
 * it. Both edits start from the same document and reach the room in either
 * order; a third person only watches.
 */

const { MAIN } = OP_STORIES;
const BLOCK = formatParaId(0x1000_0001);
const FIRST_PIECE = "ab";
const PASTED = "xy";
const LAST_PIECE = "cd";
const NEXT = "ef";
/** What the other person types or pastes. */
export const TYPED = "Q";

export const CONTAINERS = ["control", "link", "bidi", "linkInControl"] as const;
export type Container = (typeof CONTAINERS)[number];

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const contained = (
  container: Container,
  id: number,
  content: ParagraphContent[],
): ParagraphContent => {
  const link = (): ParagraphContent => ({
    type: "hyperlink",
    anchor: "target",
    children: content.filter((node) => node.type === "run"),
  });
  const control = (held: ParagraphContent[]): ParagraphContent => ({
    type: "inlineSdt",
    properties: { sdtType: "richText", id, tag: "clause" },
    content: held.filter(
      (node) => node.type === "run" || node.type === "hyperlink",
    ),
  });
  switch (container) {
    case "control":
      return control(content);
    case "link":
      return link();
    case "bidi":
      return {
        type: "inlineWrapper",
        kind: "bidi",
        control: "embedding",
        direction: "ltr",
        content,
      };
    case "linkInControl":
      return control([link()]);
    default: {
      const exhaustive: never = container;
      return exhaustive;
    }
  }
};

const at = (offset: number) => ({ story: MAIN, blockId: BLOCK, offset });

const paragraphOf = (document: Document): Paragraph => {
  const found = storyParagraphs(document.package.document).find(
    ({ paragraph }) => paragraph.paraId === BLOCK,
  )?.paragraph;
  if (found === undefined) throw new Error("The paragraph is in the document.");
  return found;
};

type By = { author: string; tracked: boolean; second: number };

const compiled = (
  document: Document,
  intent: EditorIntent,
  { author, tracked, second }: By,
  lease?: IdLease,
): readonly DocumentOp[] => {
  const ids = createEditorIntentIdAllocator()(document, intent, lease).unwrap();
  return compileEditorIntent(document, {
    intent,
    mode: tracked
      ? {
          type: "suggesting",
          revision: {
            id: ids.revisionId,
            author,
            date: `2026-01-01T00:00:0${second}Z`,
          },
          newIds: ids.newIds,
        }
      : { type: "editing", newIds: ids.newIds },
  }).unwrap().ops;
};

const pasteOf = (offset: number, pasted: ParagraphContent): EditorIntent => ({
  type: "replaceFragment",
  from: at(offset),
  to: at(offset),
  paragraphs: [{ type: "paragraph", paraId: BLOCK, content: [pasted] }],
  openStart: 1,
  openEnd: 1,
});

const replaceOf = (from: number, to: number, text: string): EditorIntent => ({
  type: "replaceText",
  from: at(from),
  to: at(to),
  text,
});

/** Two alike containers side by side, the first cut by a pending paste. */
const baseOf = (container: Container): Document => {
  const source = canonicalBase();
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: BLOCK,
    content: [
      contained(container, 1, [run(FIRST_PIECE + LAST_PIECE)]),
      contained(container, 2, [run(NEXT)]),
    ],
  };
  const document: Document = {
    ...source,
    package: {
      ...source.package,
      document: {
        ...source.package.document,
        content: source.package.document.content.map((block) =>
          block.type === "paragraph" && block.paraId === BLOCK
            ? paragraph
            : block,
        ),
      },
    },
  };
  return applyBatch(
    document,
    compiled(document, pasteOf(FIRST_PIECE.length, run(PASTED)), {
      author: "deleting",
      tracked: true,
      second: 0,
    }),
  ).unwrap().document;
};

const decision = (
  document: Document,
  decided: RevisionDecision,
): readonly DocumentOp[] => {
  const ids = new Set<number>();
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (node.type === "insertion" || node.type === "deletion")
        ids.add(node.info.id);
      visit(childNodes(node) ?? []);
    }
  };
  visit(paragraphOf(document).content);
  return [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: MAIN,
      revisionIds: [...ids],
      decision: decided,
    },
  ];
};

type Edit = {
  name: string;
  /** Whether it puts `TYPED` into the document. */
  types: boolean;
  ops: (document: Document, lease: IdLease) => readonly DocumentOp[];
};

const TEXT_WIDTH =
  FIRST_PIECE.length + PASTED.length + LAST_PIECE.length + NEXT.length;

/** `[from, to]` of each deletion: the insertion, part of it, past it, a piece. */
const DELETED: readonly (readonly [number, number])[] = [
  [2, 4],
  [2, 3],
  [3, 4],
  [1, 4],
  [2, 5],
  [1, 5],
  [0, 4],
  [2, 6],
  [0, 2],
  [4, 6],
];

const deletionsBy = (author: string): Edit[] =>
  DELETED.flatMap(([from, to]) =>
    [true, false].map((tracked) => ({
      name: `${tracked ? "strike" : "delete"} ${from}-${to}`,
      types: false,
      ops: (document: Document, lease: IdLease) =>
        compiled(
          document,
          replaceOf(from, to, ""),
          { author, tracked, second: 1 },
          lease,
        ),
    })),
  );

const DELETIONS = deletionsBy("deleting");

/** A link goes into a control, and into no other link. */
const PASTES: readonly { name: string; content: ParagraphContent }[] = [
  { name: "text", content: run(TYPED) },
  {
    name: "a link",
    content: { type: "hyperlink", anchor: "other", children: [run(TYPED)] },
  },
];

const OFFSETS = Array.from({ length: TEXT_WIDTH + 1 }, (_, offset) => offset);

const OTHER_EDITS: readonly Edit[] = [
  ...OFFSETS.flatMap((offset) =>
    [true, false].map((tracked) => ({
      name: `${tracked ? "suggest" : "type"} at ${offset}`,
      types: true,
      ops: (document: Document, lease: IdLease) =>
        compiled(
          document,
          replaceOf(offset, offset, TYPED),
          { author: "other", tracked, second: 2 },
          lease,
        ),
    })),
  ),
  ...OFFSETS.flatMap((offset) =>
    PASTES.flatMap(({ name, content }) =>
      [true, false].map((tracked) => ({
        name: `paste ${name} ${tracked ? "suggested" : "directly"} at ${offset}`,
        types: true,
        ops: (document: Document, lease: IdLease) =>
          compiled(
            document,
            pasteOf(offset, content),
            { author: "other", tracked, second: 2 },
            lease,
          ),
      })),
    ),
  ),
  ...deletionsBy("other"),
  ...Object.values(REVISION_DECISIONS).map((decided) => ({
    name: `${decided} the insertion`,
    types: false,
    ops: (document: Document) => decision(document, decided),
  })),
];

/** A document's records and text, one paragraph a line, without ids. */
const shown = (document: Document): string => {
  const names = new Map<unknown, number>();
  const node = (item: InlineNode): string => {
    if (item.type === "run")
      return item.content
        .map((leaf) => (leaf.type === "text" ? leaf.text : `<${leaf.type}>`))
        .join("");
    const inner = (childNodes(item) ?? []).map(node).join("");
    if (item.type === "insertion") return `+(${inner})`;
    if (item.type === "deletion") return `-(${inner})`;
    if (item.type !== "inlineSdt") return `[${inner}]`;
    const { id } = item.properties;
    if (id === 1 || id === 2) return `${id}[${inner}]`;
    if (!names.has(id)) names.set(id, names.size);
    return `new[${inner}]`;
  };
  return storyParagraphs(document.package.document)
    .filter(({ paragraph }) => paragraph.paraId === BLOCK)
    .map(({ paragraph }) => paragraph.content.map(node).join(" "))
    .join("\n");
};

const decidedAll = (document: Document, decided: RevisionDecision): string => {
  const applied = applyBatch(document, decision(document, decided));
  return applied.isErr()
    ? `refused: ${applied.error.message}`
    : shown(applied.value.document);
};

export type RaceOutcome = {
  container: Container;
  deletion: string;
  other: string;
  first: "deletion" | "other";
  /** The peers whose document differs from the room's. */
  apart: readonly string[];
  /** Edits the room did not take. */
  dropped: readonly string[];
  types: boolean;
  shown: string;
  accepted: string;
  rejected: string;
};

const race = (
  base: Document,
  {
    deletion,
    other,
    first,
  }: { deletion: Edit; other: Edit; first: RaceOutcome["first"] },
): Omit<RaceOutcome, "container"> | undefined => {
  const sequencer = createSequencer(base);
  const peers = {
    deletion: createClient(base),
    other: createClient(base),
    watching: createClient(base),
  };
  const enqueue = (name: "deletion" | "other", edit: Edit): boolean => {
    const lease = sequencer.grantIdLease(`actor-${name}`).unwrap();
    const ops = edit.ops(base, lease);
    if (ops.length === 0) return false;
    peers[name]
      .enqueue({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: name,
        actor: `actor-${name}`,
        baseRev: 0,
        ops,
      })
      .unwrap();
    return true;
  };
  if (!enqueue("deletion", deletion) || !enqueue("other", other))
    return undefined;
  const order =
    first === "deletion"
      ? (["deletion", "other"] as const)
      : (["other", "deletion"] as const);
  // Both are on their way before either answer: the room rebases the second.
  const answers = order
    .map((name) => ({ name, batch: peers[name].nextSubmission() }))
    .map(({ name, batch }) => {
      if (batch === undefined) throw new Error("Every peer submits its edit.");
      return { name, result: sequencer.submit(batch) };
    });
  for (const peer of Object.values(peers))
    for (const batch of sequencer.broadcasts)
      peer.receiveBroadcast(batch).unwrap();
  for (const { name, result } of answers)
    if (result.type === "ack") peers[name].receiveAck(result);
    else peers[name].receiveReject(result);
  const { document } = sequencer;
  return {
    deletion: deletion.name,
    other: other.name,
    first,
    apart: Object.entries(peers).flatMap(([name, peer]) =>
      peer.pending.length === 0 && equalForStaleness(peer.document, document)
        ? []
        : [name],
    ),
    dropped: answers.flatMap(({ name, result }) =>
      result.type === "ack" ? [] : [name],
    ),
    types: other.types,
    shown: shown(document),
    accepted: decidedAll(document, REVISION_DECISIONS.ACCEPT),
    rejected: decidedAll(document, REVISION_DECISIONS.REJECT),
  };
};

/**
 * Every pair of edits on `container`, in both orders; with `every`, only one
 * race in that many, started elsewhere for each container.
 */
export const eachRace = (
  container: Container,
  report: (outcome: RaceOutcome) => void,
  every = 1,
): void => {
  const base = baseOf(container);
  let index = CONTAINERS.indexOf(container);
  for (const deletion of DELETIONS)
    for (const other of OTHER_EDITS)
      for (const first of ["deletion", "other"] as const) {
        index += 1;
        if (index % every !== 0) continue;
        const outcome = race(base, { deletion, other, first });
        if (outcome !== undefined) report({ container, ...outcome });
      }
};

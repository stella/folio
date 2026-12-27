import { isDeepStrictEqual } from "node:util";

import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyParagraphs } from "../blocks";
import { normalizeForOps } from "../contract";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type EditorIntent,
} from "../editorIntent";
import type { DocumentEdit } from "../edits";
import { childNodes, type InlineNode, leafSpans } from "../leaves";
import { isRemovedRevisionNode, stampedRevisionIds } from "../review";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
  type RevisionStamp,
} from "../types";

/**
 * Every sequence of a few editor actions on two neighbouring controls that
 * differ only in their id, decided in every way, each result compared with
 * what it must be: a rejection gives the source back, an acceptance gives the
 * same edits made without tracking, every order gives one result, and undo
 * gives exactly what was there.
 */

const BLOCK_ID = "00000001";
const WIDTH = 4;
const SOURCE_IDS: ReadonlySet<string> = new Set(["1", "2"]);

const control = (id: number, text: string): ParagraphContent => ({
  type: "inlineSdt",
  properties: { sdtType: "richText", id, tag: "clause" },
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const SOURCE: Document = normalizeForOps({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: BLOCK_ID,
          content: [control(1, "ab"), control(2, "cd")],
        },
      ],
    },
  },
});

type Action =
  | { type: "type"; at: number; inside?: "start" | "end" }
  | { type: "paste"; at: number }
  | { type: "delete"; from: number; to: number };

const OFFSETS = Array.from({ length: WIDTH + 1 }, (_, offset) => offset);
const ACTIONS: readonly Action[] = [
  ...OFFSETS.flatMap((at): Action[] => [
    { type: "type", at },
    { type: "type", at, inside: "end" },
    { type: "paste", at },
  ]),
  ...OFFSETS.flatMap((from) =>
    OFFSETS.flatMap((to): Action[] =>
      from < to ? [{ type: "delete", from, to }] : [],
    ),
  ),
];

const nameOf = (action: Action): string => {
  switch (action.type) {
    case "type":
      return `type ${action.at}${action.inside === undefined ? "" : " inside"}`;
    case "paste":
      return `paste ${action.at}`;
    case "delete":
      return `delete ${action.from}-${action.to}`;
    default: {
      const exhaustive: never = action;
      return exhaustive;
    }
  }
};

const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: BLOCK_ID,
  offset,
});

const intentOf = (action: Action): EditorIntent => {
  switch (action.type) {
    case "type":
      return {
        type: "replaceText",
        from: at(action.at),
        to: at(action.at),
        text: "x",
        ...(action.inside === undefined
          ? {}
          : { inside: { [action.inside]: true } }),
      };
    case "paste":
      return {
        type: "replaceFragment",
        from: at(action.at),
        to: at(action.at),
        paragraphs: [
          {
            type: "paragraph",
            paraId: BLOCK_ID,
            content: [{ type: "run", content: [{ type: "text", text: "y" }] }],
          },
        ],
        openStart: 1,
        openEnd: 1,
      };
    case "delete":
      return {
        type: "replaceText",
        from: at(action.from),
        to: at(action.to),
        text: "",
      };
    default: {
      const exhaustive: never = action;
      return exhaustive;
    }
  }
};

const paragraphsOf = (document: Document) =>
  storyParagraphs(document.package.document).map(({ paragraph }) => paragraph);

const contentOf = (document: Document) =>
  paragraphsOf(document).flatMap(({ content }) => content);

/** A stretch of text and the control around it, if one is. */
type Stretch = { id: string | undefined; text: string };

const textIn = (nodes: readonly InlineNode[]): string =>
  nodes
    .map((node) =>
      node.type === "text" ? node.text : textIn(childNodes(node) ?? []),
    )
    .join("");

/** The document's text by control; an id the source did not hold is "new". */
const stretchesOf = (document: Document): Stretch[] => {
  const out: Stretch[] = [];
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (node.type === "inlineSdt") {
        const id = String(node.properties.id);
        out.push({
          id: SOURCE_IDS.has(id) ? id : "new",
          text: textIn(node.content),
        });
        continue;
      }
      if (node.type !== "text") {
        visit(childNodes(node) ?? []);
        continue;
      }
      const last = out.at(-1);
      if (last !== undefined && last.id === undefined) last.text += node.text;
      else out.push({ id: undefined, text: node.text });
    }
  };
  visit(contentOf(document));
  return out;
};

/** The source control a stretch holds letters of. */
const originOf = ({ id, text }: Stretch): string | undefined => {
  if (id === undefined) return undefined;
  if (/[ab]/u.test(text)) return "1";
  return /[cd]/u.test(text) ? "2" : undefined;
};

/**
 * A direct edit records no cut, so content put into a control and deleted
 * again leaves the control in two. The control whole, under its own id, is as
 * right.
 */
const healed = (stretches: readonly Stretch[]): Stretch[] => {
  const out: Stretch[] = [];
  for (const stretch of stretches) {
    const origin = originOf(stretch);
    const last = out.at(-1);
    if (origin !== undefined && last !== undefined && originOf(last) === origin)
      last.text += stretch.text;
    else
      out.push({
        ...stretch,
        id:
          origin === undefined || out.some(({ id }) => id === origin)
            ? stretch.id
            : origin,
      });
  }
  return out;
};

export type SequenceCause =
  | "refused"
  | "other text"
  | "text in or out of a control"
  | "one control in pieces"
  | "two controls joined"
  | "other id"
  | "orders differ"
  | "not undone";

const bordersOf = (stretches: readonly Stretch[]): Set<number> => {
  let offset = 0;
  return new Set(
    stretches.slice(0, -1).map(({ text }) => (offset += text.length)),
  );
};

const causeOf = (
  right: readonly Stretch[],
  found: readonly Stretch[],
): SequenceCause | undefined => {
  if (isDeepStrictEqual(right, found)) return undefined;
  const written = (stretches: readonly Stretch[]): string =>
    stretches.map(({ text }) => text).join("");
  if (written(right) !== written(found)) return "other text";
  const held = (stretches: readonly Stretch[]): string =>
    stretches
      .map(({ id, text }) => (id === undefined ? "." : "c").repeat(text.length))
      .join("");
  if (held(right) !== held(found)) return "text in or out of a control";
  const expected = bordersOf(right);
  const present = bordersOf(found);
  if ([...present].some((border) => !expected.has(border)))
    return "one control in pieces";
  if ([...expected].some((border) => !present.has(border)))
    return "two controls joined";
  return "other id";
};

type Tracked = {
  document: Document;
  revision: RevisionStamp;
  inverse: readonly DocumentOp[];
};

const suggest = (
  document: Document,
  action: Action,
  index: number,
): Tracked | undefined => {
  const intent = intentOf(action);
  const ids = allocateEditorIntentIds(document, intent);
  if (ids.isErr()) return undefined;
  const revision: RevisionStamp = {
    id: ids.value.revisionId,
    author: "Reviewer",
    date: `2026-01-01T00:00:0${index}Z`,
  };
  const compiled = compileEditorIntent(document, {
    intent,
    mode: { type: "suggesting", revision, newIds: ids.value.newIds },
  });
  if (compiled.isErr()) return undefined;
  const applied = applyDocumentOps(document, compiled.value.ops);
  return applied.isErr() ? undefined : { ...applied.value, revision };
};

/** Ids no edit of the sequence frees, so a new control is known by its id. */
const directIds = (index: number): number[] =>
  Array.from({ length: 16 }, (_, offset) => 1000 + index * 16 + offset);

const edit = (
  document: Document,
  action: Action,
  index: number,
): Document | undefined => {
  if (action.type === "delete" && action.from === action.to) return document;
  const compiled = compileEditorIntent(document, {
    intent: intentOf(action),
    mode: {
      type: "editing",
      newIds: { revision: directIds(index), control: directIds(index) },
    },
  });
  if (compiled.isErr()) return undefined;
  const applied = applyDocumentOps(document, compiled.value.ops);
  return applied.isErr() ? undefined : applied.value.document;
};

/**
 * The action as the untracked document reads it. Struck text keeps its place
 * in the tracked one, so offsets there count it and here do not. A caret that
 * touches struck text stands on either side of a border the text hid, so every
 * side is right.
 */
const directly = (tracked: Document, action: Action): Action[] => {
  const texts = leafSpans(contentOf(tracked)).flatMap(
    ({ node, ancestors, before, after }) =>
      node.type === "text"
        ? [
            {
              from: before.offset,
              to: after.offset,
              struck: ancestors.some(isRemovedRevisionNode),
            },
          ]
        : [],
  );
  const mapped = (offset: number): number =>
    offset -
    texts
      .filter(({ struck }) => struck)
      .reduce(
        (sum, { from, to }) => sum + Math.max(0, Math.min(to, offset) - from),
        0,
      );
  if (action.type === "delete")
    return [
      { type: "delete", from: mapped(action.from), to: mapped(action.to) },
    ];
  const place = mapped(action.at);
  if (action.type === "paste") return [{ type: "paste", at: place }];
  const touches = texts.some(
    ({ from, to, struck }) => struck && from <= action.at && action.at <= to,
  );
  return touches
    ? [
        { type: "type", at: place },
        { type: "type", at: place, inside: "start" },
        { type: "type", at: place, inside: "end" },
      ]
    : [{ ...action, at: place }];
};

const decided = (
  document: Document,
  stamps: readonly RevisionStamp[],
  decision: RevisionDecision,
): DocumentEdit | undefined => {
  const paragraphs = paragraphsOf(document);
  const revisionIds = [
    ...new Set(
      stamps.flatMap((stamp) =>
        stampedRevisionIds(paragraphs, stamp, new Set()),
      ),
    ),
  ];
  if (revisionIds.length === 0) return undefined;
  return applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision,
  }).unwrap();
};

const { ACCEPT, REJECT } = REVISION_DECISIONS;

export type SequenceFault = {
  sequence: string;
  check: string;
  cause: SequenceCause;
  right: string;
  found: string;
};

const shown = (stretches: readonly Stretch[]): string =>
  stretches
    .map(({ id, text }) => (id === undefined ? text : `${id}[${text}]`))
    .join(" ");

type CheckedSequence = {
  names: readonly string[];
  directs: readonly Document[];
  edits: readonly Tracked[];
  report: (fault: SequenceFault) => void;
  asRecorded: (tracked: Document) => Document;
};

const checkSequence = ({
  names,
  directs,
  edits,
  report,
  asRecorded,
}: CheckedSequence): void => {
  const sequence = names.join(", ");
  const edited = edits.at(-1)?.document ?? SOURCE;
  const tracked = asRecorded(edited);
  const stamps = edits.map(({ revision }) => revision);
  const inTurn = (
    order: readonly RevisionStamp[],
    decisionOf: (stamp: RevisionStamp) => RevisionDecision,
  ): Document => {
    let result = tracked;
    for (const stamp of order)
      result = decided(result, [stamp], decisionOf(stamp))?.document ?? result;
    return result;
  };
  const compare = (
    check: string,
    rights: readonly Document[],
    result: Document,
  ): void => {
    const found = stretchesOf(result);
    const wanted = rights
      .map(stretchesOf)
      .flatMap((right) => [right, healed(right)]);
    const causes = wanted.map((right) => causeOf(right, found));
    const [cause] = causes;
    if (cause === undefined || causes.includes(undefined)) return;
    report({
      sequence,
      check,
      cause,
      right: shown(wanted.at(0) ?? []),
      found: shown(found),
    });
  };
  for (const decision of [REJECT, ACCEPT]) {
    const rights = decision === REJECT ? [SOURCE] : directs;
    const atOnce = decided(tracked, stamps, decision);
    compare(`${decision} at once`, rights, atOnce?.document ?? tracked);
    compare(
      `${decision} in order`,
      rights,
      inTurn(stamps, () => decision),
    );
    compare(
      `${decision} in reverse`,
      rights,
      inTurn(stamps.toReversed(), () => decision),
    );
    if (atOnce === undefined) continue;
    const undone = applyDocumentOps(atOnce.document, atOnce.inverse).unwrap();
    if (!isDeepStrictEqual(undone.document, tracked))
      report({
        sequence,
        check: `undo ${decision}`,
        cause: "not undone",
        right: "",
        found: "",
      });
  }
  for (let mask = 1; mask < 2 ** stamps.length - 1; mask += 1) {
    const decisionOf = (stamp: RevisionStamp): RevisionDecision =>
      (mask >> stamps.indexOf(stamp)) & 1 ? ACCEPT : REJECT;
    const first = stretchesOf(inTurn(stamps, decisionOf));
    const last = stretchesOf(inTurn(stamps.toReversed(), decisionOf));
    if (!isDeepStrictEqual(first, last))
      report({
        sequence,
        check: "mixed",
        cause: "orders differ",
        right: shown(first),
        found: shown(last),
      });
  }
  let restored = edited;
  for (const { inverse } of edits.toReversed())
    restored = applyDocumentOps(restored, inverse).unwrap().document;
  if (!isDeepStrictEqual(restored, SOURCE))
    report({
      sequence,
      check: "undo edits",
      cause: "not undone",
      right: "",
      found: "",
    });
};

/**
 * Check every sequence of `length` actions; the number checked. The decisions
 * start from what `asRecorded` makes of the suggested edits, so that a test
 * can hand them records that are wrong.
 */
export const checkSequences = (
  length: number,
  report: (fault: SequenceFault) => void,
  asRecorded: (tracked: Document) => Document = (tracked) => tracked,
): number => {
  let checked = 0;
  const walk = (
    names: readonly string[],
    directs: readonly Document[],
    edits: readonly Tracked[],
  ): void => {
    if (names.length === length) {
      checked += 1;
      checkSequence({ names, directs, edits, report, asRecorded });
      return;
    }
    const document = edits.at(-1)?.document ?? SOURCE;
    for (const action of ACTIONS) {
      const next = suggest(document, action, edits.length);
      const taken = [...names, nameOf(action)];
      if (next === undefined) {
        report({
          sequence: taken.join(", "),
          check: "edit",
          cause: "refused",
          right: "",
          found: "",
        });
        continue;
      }
      walk(
        taken,
        directs.flatMap((direct) =>
          directly(document, action).flatMap((read) => {
            const applied = edit(direct, read, edits.length);
            // Without it, accepting this sequence would be held to nothing.
            if (applied === undefined)
              report({
                sequence: taken.join(", "),
                check: "direct edit",
                cause: "refused",
                right: "",
                found: "",
              });
            return applied ?? [];
          }),
        ),
        [...edits, next],
      );
    }
  };
  walk([], [SOURCE], []);
  return checked;
};

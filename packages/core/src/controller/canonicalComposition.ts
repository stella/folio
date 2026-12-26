import { Result } from "better-result";
import {
  DOMParser as ProseMirrorDOMParser,
  DOMSerializer,
  Fragment,
  type Mark,
  type Node as PMNode,
  type ResolvedPos,
} from "prosemirror-model";
import {
  EditorState,
  type Plugin,
  type Selection,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { splitsSurrogatePair } from "../ai-edits/character-boundaries";
import { CanonicalSessionError } from "../canonical/canonicalSession";
import { placeAcross } from "../internal/placeRange";
import {
  hostMessagesOf,
  repeatHostMessages,
} from "../internal/viewStatePlugins";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import {
  CANONICAL_COMPOSITION_FLUSH_DELAY_MS,
  setCanonicalInputTimer,
} from "./canonicalInputTimer";

/**
 * A composition the browser's own input did not reduce to one text
 * replacement, and whose text no event named. The commit reads what native
 * input changed from the view; where it changed an atom (an image, a field, a
 * note reference) or more than one textblock, or a plugin rewrote more than
 * text, the DOM states no edit the session can tell from noise. The document
 * is restored and the user types the text again.
 */
const UNSUPPORTED_COMPOSITION: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.invalidRequest,
};

const UNSUPPORTED_REFUSAL = {
  message:
    "Composition changed unsupported content; the canonical document was restored.",
  ground: UNSUPPORTED_COMPOSITION,
};

type CompositionOptions = {
  begin: () => boolean;
  /** The composition is over; the session takes edits again. */
  end: () => void;
  /**
   * The composed text is committed, or dropped. Edits held back meanwhile may
   * move positions only from here on.
   */
  settled?: () => void;
  replace: (input: {
    from: number;
    to: number;
    text: string;
    semantic: "composition";
    compositionPhase?: "correction";
  }) => void;
  refuse: (reason: string, ground: CanonicalRefusalGround) => void;
  /**
   * The view shows provisional composition text, or the baseline again, that
   * no commit published: it needs a layout pass but changes no document.
   */
  shown?: () => void;
};

type CompositionCompletionEvidence = "provisional" | "explicitFinal";
type CompositionPhase =
  | { type: "active"; completion: CompositionCompletionEvidence }
  | {
      type: "ended";
      data: string | null;
      completion: CompositionCompletionEvidence;
    };

type CompositionState =
  | { type: "committed" }
  | {
      type: "provisional";
      baseline: EditorState;
      view: EditorView;
      phase: CompositionPhase;
    }
  | {
      type: "refused";
      baseline: EditorState;
      view: EditorView;
      phase: CompositionPhase;
      /** Reported only if the composed text turns out to be lost. */
      refusal: { message: string; ground: CanonicalRefusalGround };
    };

type CompositionFinish =
  | { type: "idle" | "cancelled" | "refused" }
  | { type: "committed"; text: string | null };

/** The host changed what the view shows; the document is the one it was. */
export type HostChange = {
  before: EditorState;
  after: EditorState;
  /** What it told the plugins it has, or the plugins it has from now on. */
  change:
    | { type: "message"; transaction: Transaction }
    | { type: "plugins"; plugins: readonly Plugin[] };
};

type CompletedReceipt = {
  view: EditorView;
  state: EditorState;
  from: number;
  to: number;
  text: string;
  marks: EditorState["storedMarks"];
};

type CompletedComposition =
  | { type: "idle" }
  | { type: "completed"; receipt: CompletedReceipt }
  | { type: "authorized"; receipt: CompletedReceipt; text: string };

const REVIEW_MARK_NAMES: ReadonlySet<string> = new Set([
  "insertion",
  "deletion",
]);
const readBackCache = new WeakMap<Mark, Mark | null>();
/**
 * The mark a DOM read rebuilds from the mark's own rendering: `null` when no
 * rule reads it back, `undefined` with no document to render into. A read
 * keeps only what the rendering carries, so this is all a reread can say.
 */
const readBack = (mark: Mark): Mark | null | undefined => {
  const cached = readBackCache.get(mark);
  if (cached !== undefined) return cached;
  if (typeof document === "undefined") return undefined;
  const { schema } = mark.type;
  const container = document.createElement("div");
  container.append(
    DOMSerializer.fromSchema(schema).serializeFragment(
      Fragment.from(schema.text("x", [mark])),
      { document },
    ),
  );
  const texts: PMNode[] = [];
  ProseMirrorDOMParser.fromSchema(schema)
    .parseSlice(container)
    .content.descendants((node) => {
      if (node.isText) texts.push(node);
      return texts.length === 0;
    });
  const read = mark.type.isInSet(texts.at(0)?.marks ?? []) ?? null;
  readBackCache.set(mark, read);
  return read;
};

/** The depth of the innermost textblock holding `position`, if one does. */
const textblockDepth = (position: ResolvedPos): number | undefined => {
  for (let depth = position.depth; depth >= 0; depth -= 1)
    if (position.node(depth).isTextblock) return depth;
  return undefined;
};

/** The child of `fragment` that `position` falls in, with its offset. */
const childAround = (
  fragment: Fragment,
  position: number,
): { node: PMNode; offset: number } | undefined => {
  let found: { node: PMNode; offset: number } | undefined;
  fragment.forEach((node, offset) => {
    if (found === undefined && position < offset + node.nodeSize)
      found = { node, offset };
  });
  return found;
};

/**
 * One character for each position of `fragment`: a text node's own, the
 * object replacement character for an inline atom, and a private-use
 * character for each edge of an inline node holding content.
 */
const positionText = (fragment: Fragment): string => {
  let text = "";
  fragment.forEach((node) => {
    if (node.isText) text += node.text ?? "";
    else if (node.isLeaf) text += "\uFFFC".repeat(node.nodeSize);
    else text += `\uE000${positionText(node.content)}\uE001`;
  });
  return text;
};

type NativeReplacementComparisonOptions = {
  baseline: EditorState;
  proposed: EditorState;
  from: number;
  to: number;
  text: string;
};
/**
 * Whether a native proposal is one plain replacement. The commit is a text
 * replacement over the captured model, so this only has to tell DOM noise from a
 * real change. Reading the DOM back can lose a mark no rule reads back or, through
 * `insertText`, a non-inclusive one. It rebuilds any mark from what its rendering
 * carries, a review mark from fewer attributes, and composed text sits in the DOM
 * wrapper of the tracked run beside it. Gaining any other mark, losing or changing
 * one the rendering carries, or another revision is a real change.
 * So is a selected paragraph boundary that does not disappear exactly.
 */
const matchesNativeReplacement = ({
  baseline,
  proposed,
  from,
  to,
  text,
}: NativeReplacementComparisonOptions) => {
  const expected = baseline.tr.insertText(text, from, to);
  if (expected.doc.eq(proposed.doc)) return true;
  const $from = baseline.doc.resolve(from);
  const $to = baseline.doc.resolve(to);
  if (expected.doc.content.size !== proposed.doc.content.size) return false;
  const position = expected.doc.resolve(from);
  const paragraph = position.parent;
  const start = position.start();
  const native = proposed.doc.nodeAt(start - 1);
  if (native === null || native.type !== paragraph.type) return false;
  // Across paragraphs the browser keeps the last one's element, and the commit
  // keeps the first one's identity.
  if (!$from.sameParent($to) && native.sameMarkup($to.parent))
    expected.setNodeMarkup(start - 1, undefined, native.attrs, native.marks);
  const composedFrom = from;
  const composedTo = from + text.length;
  const types = Object.values(baseline.schema.marks);
  const beside = [$from.nodeBefore, $to.nodeAfter];
  const corrections: (() => void)[] = [];
  let index = 0;
  let offset = 0;
  native.forEach((node, nodeOffset) => {
    const end = nodeOffset + node.nodeSize;
    let cursor = nodeOffset;
    while (cursor < end && index < paragraph.childCount) {
      const authored = paragraph.child(index);
      const authoredEnd = offset + authored.nodeSize;
      const overlapEnd = Math.min(end, authoredEnd);
      if (node.isText && authored.isText) {
        const rangeFrom = start + cursor;
        const rangeTo = start + overlapEnd;
        for (const type of types) {
          const held = type.isInSet(authored.marks);
          const read = type.isInSet(node.marks);
          if (held && !read) {
            const rebuilt = readBack(held);
            if (
              type.spec.inclusive === false ||
              rebuilt === null ||
              (rebuilt === undefined && (type.spec.parseDOM ?? []).length === 0)
            )
              corrections.push(() =>
                expected.removeMark(rangeFrom, rangeTo, type),
              );
            continue;
          }
          // A reread rebuilds a mark from what its rendering carries, so
          // attributes the rendering cannot hold come back as defaults.
          if (
            held &&
            read &&
            !held.eq(read) &&
            !REVIEW_MARK_NAMES.has(type.name)
          ) {
            if (readBack(held)?.eq(read))
              corrections.push(() =>
                expected.addMark(rangeFrom, rangeTo, read),
              );
            continue;
          }
          if (!read || !REVIEW_MARK_NAMES.has(type.name)) continue;
          const sameRevision =
            held?.attrs["revisionId"] === read.attrs["revisionId"];
          const inWrapperBeside =
            rangeFrom >= composedFrom &&
            rangeTo <= composedTo &&
            beside.some((neighbour) => type.isInSet(neighbour?.marks ?? []));
          if (held ? sameRevision : inWrapperBeside)
            corrections.push(() => expected.addMark(rangeFrom, rangeTo, read));
        }
      }
      cursor = overlapEnd;
      if (cursor === authoredEnd) {
        offset = authoredEnd;
        index += 1;
      }
    }
  });
  for (const correction of corrections) correction();
  return expected.doc.eq(proposed.doc);
};

/** Native IME owns the provisional view; the captured canonical projection stays unchanged. */
export const createCanonicalComposition = (
  options: CompositionOptions,
): {
  readonly status: CompositionState["type"];
  readonly active: boolean;
  replacesProposal: (
    view: EditorView,
    range: Pick<Selection, "from" | "to">,
  ) => boolean;
  matchesCancellationRange: (
    view: EditorView,
    range: Pick<Selection, "from" | "to">,
  ) => boolean;
  start: (view: EditorView) => void;
  ended: (view: EditorView, data: string | null) => void;
  forgetCompleted: () => void;
  readonly pendingFinal: boolean;
  authorizeLateFinal: (view: EditorView, text: string | null) => boolean;
  authorizeNative: (
    view: EditorView,
    completion: CompositionCompletionEvidence,
    finalText?: string | null,
  ) => void;
  updated: (text: string) => void;
  flushed: (view: EditorView) => void;
  hostChanged: (change: HostChange) => void;
  settle: (view: EditorView) => void;
  recover: (view: EditorView, unplaced?: string | null) => CompositionFinish;
  cancel: (view: EditorView) => CompositionFinish;
  reset: () => void;
  accept: (view: EditorView, transaction: Transaction) => boolean;
} => {
  let state: CompositionState = { type: "committed" };
  let authorizedNativeState: EditorState | null = null;
  let completed: CompletedComposition = { type: "idle" };
  let timer: ReturnType<typeof setTimeout> | undefined;
  /**
   * What the host told the view since the composition began, each with the
   * document its positions name. The state a composition started from holds
   * none of it: that one says where the composed text goes.
   */
  let hostMessages: {
    messages: ReturnType<typeof hostMessagesOf>;
    doc: PMNode;
  }[] = [];
  /** A host can answer the commit with a message, which comes after the others. */
  let isConcluding = false;
  /** The browser began again mid-composition; its proposals no longer say where. */
  let restarted = false;
  /** The whole composed text the browser last announced. */
  let lastUpdate: string | null = null;
  let acceptedUpdate = false;
  let explicitFinal: string | null = null;
  const clearTimer = () => {
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
  };
  const show = (view: EditorView, shown: EditorState) => {
    view.updateState(shown);
    options.shown?.();
  };
  /** A state of the composition with what the host has shown since its start. */
  const withHostMessages = (
    baseline: EditorState,
    held: EditorState,
  ): EditorState => {
    const { from, to } = baseline.selection;
    const composedSize = (doc: PMNode) =>
      doc.content.size - baseline.doc.content.size + to - from;
    let next = held;
    for (const { messages, doc } of hostMessages)
      next = repeatHostMessages({
        state: next,
        messages,
        place: placeAcross({
          start: from,
          named: composedSize(doc),
          held: composedSize(held.doc),
          // Both hold the text from before it, or both hold composed text.
          relation:
            doc.eq(baseline.doc) === held.doc.eq(baseline.doc)
              ? "same"
              : "other",
        }),
      });
    return next;
  };
  /** The view holds another state of the same document and selection rules. */
  const followView = (before: EditorState, after: EditorState) => {
    if (authorizedNativeState === before) authorizedNativeState = after;
    if (completed.type !== "idle" && completed.receipt.state === before)
      completed = {
        ...completed,
        receipt: { ...completed.receipt, state: after },
      };
  };
  /** Back to where the composition started, as the host shows it now. */
  const showStart = (view: EditorView, baseline: EditorState) =>
    show(view, withHostMessages(baseline, baseline));
  const selectedText = (
    baseline: EditorState,
    proposed: Pick<EditorState, "doc">,
  ) => {
    const { from, to } = baseline.selection;
    const size =
      proposed.doc.content.size - baseline.doc.content.size + to - from;
    if (size < 0 || from + size > proposed.doc.content.size) return null;
    const text = proposed.doc.textBetween(from, from + size, "", "");
    return text.length === size ? text : null;
  };
  const selectedReplacement = (
    baseline: EditorState,
    proposed: EditorState,
  ) => {
    const { from, to } = baseline.selection;
    const text = selectedText(baseline, proposed);
    if (
      text === null ||
      !matchesNativeReplacement({ baseline, proposed, from, to, text })
    )
      return null;
    return { from, to, text, semantic: "composition" as const };
  };
  const replacement = (baseline: EditorState, proposed: EditorState) => {
    const { $from, $to } = baseline.selection;
    // The textblock each end lies in, through any inline container.
    const fromDepth = textblockDepth($from);
    const toDepth = textblockDepth($to);
    if (fromDepth === undefined || toDepth === undefined) return null;
    // Native updates may omit source identity across the whole text carrier,
    // including its untouched suffix. The captured model owns the committed identities.
    const selected = selectedReplacement(baseline, proposed);
    if (selected) {
      if (
        $from.sameParent($to) &&
        selected.text ===
          baseline.doc.textBetween(selected.from, selected.to, "", "")
      ) {
        return {
          from: selected.from,
          to: selected.from,
          text: "",
          semantic: "composition" as const,
        };
      }
      return selected;
    }
    // A selected paragraph boundary can disappear only through its exact replacement.
    const paragraphStart = $from.start(fromDepth);
    if (paragraphStart !== $to.start(toDepth)) return null;
    const textblock = $from.node(fromDepth);
    const proposedParagraph = proposed.doc.nodeAt(paragraphStart - 1);
    if (!proposedParagraph || proposedParagraph.type !== textblock.type)
      return null;
    const changedFrom = textblock.content.findDiffStart(
      proposedParagraph.content,
    );
    if (changedFrom === null) {
      if (!baseline.doc.eq(proposed.doc)) return null;
      return {
        from: baseline.selection.from,
        to: baseline.selection.from,
        text: "",
        semantic: "composition" as const,
      };
    }
    const changedEnd = textblock.content.findDiffEnd(proposedParagraph.content);
    if (changedEnd === null) return null;
    let from = changedFrom;
    let oldEnd = changedEnd.a;
    let newEnd = changedEnd.b;
    const overlap = from - Math.min(oldEnd, newEnd);
    if (overlap > 0) {
      oldEnd += overlap;
      newEnd += overlap;
    }
    // A change inside an inline container both states hold the same, such as
    // a content control, is a replacement in that container's content: the
    // commit addresses text there, as typing does.
    let start = paragraphStart;
    let previous = textblock.content;
    let next = proposedParagraph.content;
    for (;;) {
      const held = childAround(previous, from);
      const read = childAround(next, from);
      if (
        held === undefined ||
        read === undefined ||
        held.node.isText ||
        held.node.isLeaf ||
        held.offset !== read.offset ||
        !held.node.sameMarkup(read.node) ||
        from <= held.offset ||
        oldEnd >= held.offset + held.node.nodeSize ||
        newEnd >= read.offset + read.node.nodeSize
      )
        break;
      const inner = held.offset + 1;
      start += inner;
      from -= inner;
      oldEnd -= inner;
      newEnd -= inner;
      previous = held.node.content;
      next = read.node.content;
    }
    // One character per position keeps text offsets aligned with PM
    // positions: untouched inline atoms and the edges of inline containers
    // remain part of the exact reconstruction below.
    const before = positionText(previous);
    const after = positionText(next);
    // Node diffs also report mark-only changes (a native rewrite can drop run
    // identity). Narrow to the text change; reconstruction still checks every
    // semantic mark instead of committing a same-text replacement.
    while (from < oldEnd && from < newEnd && before[from] === after[from])
      from++;
    while (
      oldEnd > from &&
      newEnd > from &&
      before[oldEnd - 1] === after[newEnd - 1]
    ) {
      oldEnd--;
      newEnd--;
    }
    while (
      splitsSurrogatePair(before, from) ||
      splitsSurrogatePair(after, from)
    )
      from--;
    while (
      splitsSurrogatePair(before, oldEnd) ||
      splitsSurrogatePair(after, newEnd)
    ) {
      oldEnd++;
      newEnd++;
    }
    const removed = previous.cut(from, oldEnd);
    const inserted = next.cut(from, newEnd);
    const text = inserted.textBetween(0, inserted.size, "", "");
    if (
      removed.textBetween(0, removed.size, "", "").length !== removed.size ||
      text.length !== inserted.size
    )
      return null;
    if (
      !matchesNativeReplacement({
        baseline,
        proposed,
        from: start + from,
        to: start + oldEnd,
        text,
      })
    )
      return null;
    return {
      from: start + from,
      to: start + oldEnd,
      text,
      semantic: "composition" as const,
    };
  };
  /**
   * The browser can lose its composition range when the projection redraws a
   * neighbouring node, and then starts again from a position it computes itself.
   * Its final text still names what was composed, and the captured selection says
   * where. An end event names at least what its composition changed, so a proposal
   * at the caret that holds more than the end's text is such a restart even when
   * the restart event went unseen.
   */
  const finalInput = (
    pending: Extract<CompositionState, { type: "provisional" }>,
    native: NonNullable<ReturnType<typeof replacement>>,
  ) => {
    const { phase, baseline } = pending;
    const { from, to, empty } = baseline.selection;
    if (explicitFinal !== null)
      return {
        from,
        to,
        text: explicitFinal,
        semantic: "composition" as const,
      };
    const final =
      (phase.type === "ended" ? phase.data : null) ??
      (restarted ? lastUpdate : null);
    if (!final || native.text === final) return native;
    const atCaret =
      empty &&
      native.from <= from &&
      native.to >= from &&
      native.text.includes(final);
    if (!restarted && !atCaret) return native;
    return { from, to, text: final, semantic: "composition" as const };
  };
  /**
   * What was composed, from the events alone. When the browser took apart the
   * paragraph it was composing in, its DOM no longer states the edit, but the
   * events still name the text and the captured selection its place.
   */
  const namedInput = ({
    phase,
    baseline,
  }: Extract<CompositionState, { type: "provisional" | "refused" }>) => {
    const text =
      explicitFinal ??
      (phase.type === "ended" ? phase.data : null) ??
      lastUpdate;
    if (text === null) return null;
    const { from, to } = baseline.selection;
    return { from, to, text, semantic: "composition" as const };
  };
  const applyNative = (view: EditorView, transaction: Transaction) =>
    Result.try({
      try: () => view.state.applyTransaction(transaction),
      catch: (cause) =>
        new CanonicalSessionError({
          ground: { condition: CANONICAL_CONDITION.internal },
          reason: "refused",
          message: `Composition projection failed: ${String(cause)}`,
        }),
    });
  const conclude = (
    view: EditorView,
    commit: boolean,
    pending: Extract<CompositionState, { type: "provisional" | "refused" }>,
  ): CompositionFinish => {
    const native =
      commit && pending.type === "provisional"
        ? replacement(pending.baseline, view.state)
        : null;
    const input =
      native && pending.type === "provisional"
        ? finalInput(pending, native)
        : namedInput(pending);
    // A final beforeinput carries the whole selected replacement, even when
    // the native observer produced a smaller diff with a shared prefix/suffix.
    // Acceptance is validated by replacement(); payload identity depends on text,
    // including when the accepted minimal diff retains non-inclusive metadata.
    const committedText =
      input && input !== native
        ? input.text
        : selectedText(pending.baseline, view.state);
    const proposed = view.state;
    const from = pending.baseline.selection.from;
    completed = { type: "idle" };
    state = { type: "committed" };
    if (!view.isDestroyed) {
      // Recovery may finish without a native end event (for example a refused
      // final beforeinput). Let PM end its own lifecycle before restoring DOM,
      // and tell whoever waits for the end, also when PM has ended it unseen.
      if (view.composing || pending.phase.type === "active")
        view.dom.dispatchEvent(new Event("compositionend", { bubbles: true }));
      view.updateState(pending.baseline);
    }
    options.end();
    if (
      !commit ||
      view.isDestroyed ||
      (pending.phase.type === "ended" &&
        pending.phase.data === "" &&
        pending.phase.completion === "provisional")
    )
      return { type: "cancelled" };
    if (!input) {
      const { message, ground } =
        pending.type === "refused" ? pending.refusal : UNSUPPORTED_REFUSAL;
      options.refuse(message, ground);
      return { type: "refused" };
    }
    // Nothing was left in the composition whose DOM was taken apart.
    if (!native && input.text === "") return { type: "cancelled" };
    // Composing the selected text again is no edit. The size tells text from a
    // selection that also holds an object or a paragraph boundary.
    const unchanged =
      input.to - input.from === input.text.length &&
      pending.baseline.doc.textBetween(input.from, input.to, "", "") ===
        input.text;
    if (!unchanged) options.replace(input);
    if (
      committedText !== null &&
      !view.isDestroyed &&
      view.state.doc.textContent === proposed.doc.textContent &&
      from + committedText.length <= view.state.doc.content.size &&
      view.state.doc.textBetween(from, from + committedText.length, "", "") ===
        committedText
    ) {
      completed = {
        type: "completed",
        receipt: {
          view,
          state: view.state,
          from,
          to: from + committedText.length,
          text: committedText,
          marks:
            pending.baseline.storedMarks ??
            pending.baseline.selection.$from.marksAcross(
              pending.baseline.selection.$to,
            ),
        },
      };
    }
    return { type: "committed", text: committedText };
  };
  const finish = (view: EditorView, commit: boolean): CompositionFinish => {
    clearTimer();
    authorizedNativeState = null;
    if (state.type === "committed") return { type: "idle" };
    const { baseline } = state;
    isConcluding = true;
    let result: CompositionFinish;
    try {
      result = conclude(view, commit, state);
    } finally {
      isConcluding = false;
    }
    if (hostMessages.length > 0 && !view.isDestroyed) {
      const held = view.state;
      show(view, withHostMessages(baseline, held));
      followView(held, view.state);
    }
    hostMessages = [];
    options.settled?.();
    return result;
  };
  /**
   * Finish a composition the browser has ended: it waits only for its last
   * input, and that came before whatever the person does next.
   */
  const settle = (view: EditorView) => {
    if (state.type !== "committed" && state.phase.type === "ended")
      finish(view, true);
  };
  const schedule = (view: EditorView) => {
    clearTimer();
    // Allow the native final input and PM's delayed composition flush to settle.
    timer = setCanonicalInputTimer(
      () => finish(view, true),
      CANONICAL_COMPOSITION_FLUSH_DELAY_MS,
    );
  };
  /** Whether a range is the text the composition shows, whole. */
  const replacesProposal = (
    view: EditorView,
    range: Pick<Selection, "from" | "to">,
  ) => {
    if (state.type === "committed" || state.view !== view) return false;
    // Its text is no longer on show, so a range over any text stands for it.
    if (state.type === "refused") return range.from !== range.to;
    const text = selectedText(state.baseline, view.state);
    const { from } = state.baseline.selection;
    return (
      text !== null && range.from === from && range.to === from + text.length
    );
  };
  return {
    // Keep declaration emission tied to the authored union, not inferred member order.
    get status(): CompositionState["type"] {
      return state.type;
    },
    get active() {
      return state.type !== "committed";
    },
    replacesProposal,
    matchesCancellationRange: (
      view: EditorView,
      range: Pick<Selection, "from" | "to">,
    ) => {
      if (state.type === "committed" || state.view !== view) return false;
      // A refused composition already restored the document, so the browser
      // removing its proposal must not land on the restored selection.
      if (state.type === "refused") return true;
      if (range.from === range.to || !replacesProposal(view, range))
        return false;
      // A one-character Backspace can target the whole proposal too. Native
      // cancellation selects that proposal; ordinary deletion leaves a caret.
      const selection = view.dom.ownerDocument.getSelection();
      if (!selection || selection.rangeCount !== 1) return false;
      const selected = selection.getRangeAt(0);
      if (
        !view.dom.contains(selected.startContainer) ||
        !view.dom.contains(selected.endContainer)
      )
        return false;
      return (
        view.posAtDOM(selected.startContainer, selected.startOffset) ===
          range.from &&
        view.posAtDOM(selected.endContainer, selected.endOffset) === range.to
      );
    },
    start: (view: EditorView) => {
      if (
        state.type === "provisional" &&
        state.phase.type === "active" &&
        acceptedUpdate
      )
        restarted = true;
      // The next composition can start before the last one's flush is due, as
      // when each syllable is a composition of its own.
      settle(view);
      if (state.type !== "committed") return;
      if (!options.begin()) return;
      restarted = false;
      lastUpdate = null;
      acceptedUpdate = false;
      explicitFinal = null;
      // A browser removes a selection as soon as a composition starts over it,
      // before its first update. replacement() still validates the result.
      if (!view.state.selection.empty) authorizedNativeState = view.state;
      state = {
        type: "provisional",
        baseline: view.state,
        view,
        phase: { type: "active", completion: "provisional" },
      };
    },
    ended: (view: EditorView, data: string | null) => {
      if (state.type === "committed") return;
      switch (state.type) {
        case "provisional":
          state = {
            type: "provisional",
            baseline: state.baseline,
            view: state.view,
            phase: { type: "ended", data, completion: state.phase.completion },
          };
          break;
        case "refused":
          state = {
            type: "refused",
            baseline: state.baseline,
            view: state.view,
            phase: { type: "ended", data, completion: state.phase.completion },
            refusal: state.refusal,
          };
          break;
        default:
          state satisfies never;
      }
      schedule(view);
    },
    forgetCompleted: () => {
      completed = { type: "idle" };
    },
    get pendingFinal() {
      return completed.type === "authorized";
    },
    authorizeLateFinal: (view: EditorView, text: string | null) => {
      if (completed.type === "idle") return false;
      const { receipt } = completed;
      if (
        view.isDestroyed ||
        receipt.view !== view ||
        receipt.state !== view.state ||
        text === null
      ) {
        completed = { type: "idle" };
        return false;
      }
      completed = { type: "authorized", receipt, text };
      return true;
    },
    authorizeNative: (
      view: EditorView,
      completion: CompositionCompletionEvidence,
      finalText?: string | null,
    ) => {
      if (completion === "explicitFinal" && typeof finalText === "string")
        explicitFinal = finalText;
      authorizedNativeState = view.state;
      if (state.type !== "committed" && completion === "explicitFinal") {
        state.phase =
          state.phase.type === "active"
            ? { type: "active", completion }
            : { type: "ended", data: state.phase.data, completion };
      }
    },
    /** The whole text the browser is about to show for the composition. */
    updated: (text: string) => {
      if (state.type !== "committed") lastUpdate = text;
    },
    flushed: (view: EditorView) => {
      const authorized = authorizedNativeState;
      // A classified late final remains bound to its state until the observer
      // consumes it or the next gesture invalidates it, including delayed flushes.
      queueMicrotask(() => {
        if (authorizedNativeState === authorized) authorizedNativeState = null;
      });
      if (state.type !== "committed" && state.phase.type === "ended")
        schedule(view);
    },
    settle,
    hostChanged: ({ before, after, change }: HostChange) => {
      switch (change.type) {
        case "message": {
          // A caret or typing marks of its own end what the last composition
          // can correct; what is only shown does not.
          const { selectionSet, storedMarksSet } = change.transaction;
          if (!selectionSet && !storedMarksSet) followView(before, after);
          const messages = hostMessagesOf(before, change.transaction);
          if (
            messages.length > 0 &&
            (state.type !== "committed" || isConcluding)
          )
            hostMessages.push({ messages, doc: before.doc });
          break;
        }
        case "plugins":
          followView(before, after);
          if (state.type !== "committed")
            state = {
              ...state,
              baseline: state.baseline.reconfigure({
                plugins: change.plugins,
              }),
            };
          break;
        default:
          change satisfies never;
      }
    },
    /** An input that names no target says what was composed if nothing else did. */
    recover: (view: EditorView, unplaced: string | null = null) => {
      lastUpdate ??= unplaced;
      return finish(view, true);
    },
    cancel: (view: EditorView) => finish(view, false),
    reset: () => {
      completed = { type: "idle" };
      if (state.type !== "committed") finish(state.view, false);
      else {
        clearTimer();
        authorizedNativeState = null;
      }
    },
    accept: (view: EditorView, transaction: Transaction) => {
      if (state.type === "committed") {
        const final = completed;
        if (final.type !== "authorized" || final.receipt.view !== view)
          return false;
        completed = { type: "idle" };
        if (view.isDestroyed || final.receipt.state !== view.state)
          return false;
        const applied = applyNative(view, transaction);
        const baseline = EditorState.create({
          schema: final.receipt.state.schema,
          doc: final.receipt.state.doc,
          selection: TextSelection.create(
            final.receipt.state.doc,
            final.receipt.from,
            final.receipt.to,
          ),
          storedMarks: final.receipt.marks,
        });
        const input = applied.isOk()
          ? replacement(baseline, applied.value.state)
          : null;
        // A final can arrive as the full replacement or its minimal native diff.
        // The captured range and full payload must match in either form.
        if (
          applied.isErr() ||
          !input ||
          input.from < final.receipt.from ||
          input.to > final.receipt.to ||
          selectedText(baseline, applied.value.state) !== final.text
        ) {
          view.updateState(final.receipt.state);
          options.refuse(
            applied.isErr()
              ? applied.error.message
              : "Final composition changed unsupported content; the canonical document was restored.",
            applied.isErr() ? applied.error.ground : UNSUPPORTED_COMPOSITION,
          );
          return true;
        }
        if (final.receipt.text !== final.text)
          options.replace({
            from: final.receipt.from,
            to: final.receipt.to,
            text: final.text,
            semantic: "composition",
            compositionPhase: "correction",
          });
        if (!view.isDestroyed) view.updateState(view.state);
        if (
          !view.isDestroyed &&
          view.state.doc.textContent === applied.value.state.doc.textContent &&
          final.receipt.from + final.text.length <=
            view.state.doc.content.size &&
          view.state.doc.textBetween(
            final.receipt.from,
            final.receipt.from + final.text.length,
            "",
            "",
          ) === final.text
        ) {
          completed = {
            type: "completed",
            receipt: {
              view,
              state: view.state,
              from: final.receipt.from,
              to: final.receipt.from + final.text.length,
              text: final.text,
              marks: final.receipt.marks,
            },
          };
        }
        return true;
      }
      if (state.type === "refused") {
        showStart(view, state.baseline);
        return true;
      }
      if (restarted) {
        showStart(view, state.baseline);
        return true;
      }
      if (
        typeof transaction.getMeta("composition") !== "number" &&
        authorizedNativeState !== view.state
      ) {
        options.refuse("Other edits must wait until composition finishes.", {
          condition: CANONICAL_CONDITION.composing,
        });
        return true;
      }
      authorizedNativeState = null;
      const applied = applyNative(view, transaction);
      if (applied.isErr()) {
        showStart(view, state.baseline);
        state = {
          type: "refused",
          baseline: state.baseline,
          view: state.view,
          phase: state.phase,
          refusal: {
            message: applied.error.message,
            ground: applied.error.ground,
          },
        };
        return true;
      }
      // Validate the entire proposal against one plain replacement, including plugin output.
      if (!replacement(state.baseline, applied.value.state)) {
        showStart(view, state.baseline);
        state = {
          type: "refused",
          baseline: state.baseline,
          view: state.view,
          phase: state.phase,
          refusal: UNSUPPORTED_REFUSAL,
        };
        return true;
      }
      acceptedUpdate = true;
      show(view, applied.value.state);
      return true;
    },
  };
};

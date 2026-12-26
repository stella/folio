import type { EditorState, Transaction } from "prosemirror-state";
import { Selection, TextSelection } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import { ReplaceStep } from "prosemirror-transform";
import type { EditorView } from "prosemirror-view";

import {
  deletionRange,
  isCanonicalJoinBoundary,
  measuredDeletionRange,
} from "../canonical/canonicalSession";
import { executeEditorCommand } from "../prosemirror/executeEditorCommand";
import {
  goToNextCell,
  goToPrevCell,
  isInTable,
} from "../prosemirror/extensions/nodes/TableExtension";
import { textCaretOf } from "../prosemirror/nativeSelection";
import { tabKeyAction } from "../prosemirror/paragraphIndentStep";
import {
  getEditorInputTargetRange,
  handleEditorBeforeInput,
} from "../prosemirror/textInput";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import { createCanonicalComposition } from "./canonicalComposition";

const INVALID_REQUEST: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.invalidRequest,
};
const COMPOSING: CanonicalRefusalGround = {
  condition: CANONICAL_CONDITION.composing,
};
/**
 * A boundary built without a structure or cut handler. Every editor folio
 * builds, the body and each header, footer and note, gives it both; one built
 * without them takes no such edit.
 */
const NO_HANDLER: CanonicalRefusalGround = INVALID_REQUEST;

/** Deletions whose extent the browser measures: by word or by line. */
export const WORD_AND_LINE_DELETIONS: ReadonlySet<string> = new Set([
  "deleteWordBackward",
  "deleteWordForward",
  "deleteSoftLineBackward",
  "deleteSoftLineForward",
  "deleteHardLineBackward",
  "deleteHardLineForward",
  "deleteEntireSoftLine",
]);

/** The document range a beforeinput event's first target range covers. */
const browserTargetRange = (
  view: EditorView,
  event: InputEvent,
): { from: number; to: number } | undefined => {
  const [target] = event.getTargetRanges();
  if (target === undefined) return undefined;
  try {
    const start = view.posAtDOM(target.startContainer, target.startOffset);
    const end = view.posAtDOM(target.endContainer, target.endOffset);
    return { from: Math.min(start, end), to: Math.max(start, end) };
  } catch {
    return undefined;
  }
};

/** Meta ProseMirror itself sets on native input and appended transactions. */
const NATIVE_META_KEYS: ReadonlySet<string> = new Set([
  "addToHistory",
  "appendedTransaction",
  "composition",
  "paste",
  "pointer",
  "uiEvent",
]);

/** The meta keys a plugin or a host set on a transaction. */
const transactionMetaKeys = (transaction: Transaction): string[] => {
  const meta: unknown = Reflect.get(transaction, "meta");
  return typeof meta === "object" && meta !== null
    ? Object.keys(meta).filter((key) => !NATIVE_META_KEYS.has(key))
    : [];
};

/**
 * Why a document change the session cannot read as an intent is refused. A
 * change a plugin or a host made names the transaction's meta keys, so its
 * source can express the edit as document operations instead.
 */
export const unclassifiedMutationMessage = (
  transactions: readonly Transaction[],
  unnamed = "Unclassified native text is unavailable in this session.",
): string => {
  const keys = [
    ...new Set(
      transactions
        .filter(({ docChanged }) => docChanged)
        .flatMap(transactionMetaKeys),
    ),
  ];
  return keys.length === 0
    ? unnamed
    : `A transaction with meta ${keys.join(", ")} changed the document outside the session's operations; express the edit as document operations.`;
};

/**
 * The ground of such a refusal: a transaction a plugin or a host named changed
 * the document outside document operations; native text no classifier reads
 * is not an input the session takes.
 */
const unclassifiedMutationGround = (
  transactions: readonly Transaction[],
): CanonicalRefusalGround =>
  transactions.some(
    (transaction) =>
      transaction.docChanged && transactionMetaKeys(transaction).length > 0,
  )
    ? { condition: CANONICAL_CONDITION.hostTransaction }
    : INVALID_REQUEST;

export const CANONICAL_COMPOSITION_INPUT_TYPES = [
  "insertCompositionText",
  "insertFromComposition",
  "deleteCompositionText",
  "deleteByComposition",
] as const;

type ReplaceTextInput = {
  from: number;
  to: number;
  text: string;
} & (
  | { semantic: "composition"; compositionPhase?: "correction" }
  | {
      semantic?: "typing" | "deleteBackward" | "deleteForward";
      compositionPhase?: never;
    }
);

/** A paragraph structure edit a key asks for. */
export type CanonicalStructureInput =
  | "split"
  | "joinBackward"
  | "joinForward"
  | "lineBreak"
  | "pageBreak"
  | "tab"
  | "indent"
  | "outdent"
  | "indentParagraphs"
  | "outdentParagraphs"
  | "addRowBelow"
  | "deleteTable";

type CanonicalInputOptions = {
  replace: (input: ReplaceTextInput) => void;
  structure?: (type: CanonicalStructureInput) => void;
  command?: (name: "toggleBold" | "toggleItalic" | "toggleUnderline") => void;
  breakUndoGroup?: () => void;
  beginComposition?: () => boolean;
  endComposition?: () => void;
  /** The composed text is committed or dropped; held edits may follow. */
  settleComposition?: () => void;
  /** A composition's provisional text changed what the view shows. */
  compositionShown?: () => void;
  pastePlainText?: (view: EditorView) => void;
  cut?: (view: EditorView, event: ClipboardEvent) => boolean;
  undo: () => boolean;
  redo: () => boolean;
  updateFields?: () => void;
  refuse: (reason: string, ground: CanonicalRefusalGround) => void;
};

type NativeProposal =
  | { type: "idle" }
  | { type: "refused" }
  | { type: "replacement"; state: EditorState; input: ReplaceTextInput };

/** Native changes require a preceding, classified input event at the same state. */
/**
 * ProseMirror treats the end of one text node and the start of the next run as
 * one position, so it leaves whichever the browser holds. Chromium's IME can
 * resolve that caret against the start of the document, even when it reports the
 * right node, until the selection is set again. A composition starts where the
 * model's caret is: in the text before it, or at a paragraph's start in the first.
 */
const placeCompositionCaret = (view: EditorView): void => {
  const native = view.dom.ownerDocument.getSelection();
  const caret = textCaretOf(view);
  if (!native?.isCollapsed || caret === null) return;
  native.removeAllRanges();
  native.collapse(caret.node, caret.offset);
};

export const createCanonicalInputBoundary = (
  options: CanonicalInputOptions,
): {
  reset: () => void;
  readonly isComposing: boolean;
  acceptComposition: (view: EditorView, transaction: Transaction) => boolean;
  handleTextInput: (
    view: EditorView,
    from: number,
    to: number,
    text: string,
  ) => boolean;
  handleKeyDown: (view: EditorView, event: KeyboardEvent) => boolean;
  handleKeyPress: (view: EditorView, event: KeyboardEvent) => boolean;
  handleDOMEvents: {
    keydown: (view: EditorView, event: KeyboardEvent) => boolean;
    compositionstart: (view: EditorView) => boolean;
    compositionend: (view: EditorView, event: Event) => boolean;
    mousedown: (view: EditorView) => boolean;
    blur: (view: EditorView) => boolean;
    beforeinput: (view: EditorView, event: InputEvent) => boolean;
    // A native DOM proposal is valid only until this event's observer flush.
    input: (view: EditorView) => boolean;
    paste: (_view: EditorView, event: Event) => boolean;
    cut: (view: EditorView, event: ClipboardEvent) => boolean;
    drop: (_view: EditorView, event: Event) => boolean;
  };
  /** Returns a classified intent only; the proposed PM document is never authoritative. */
  takeNativeProposal: (
    state: EditorState,
    transaction: Transaction,
  ) => ReplaceTextInput | null;
  refuseNativeMutation: (view: EditorView, transaction?: Transaction) => void;
  commitNativeProposal: (view: EditorView, transaction: Transaction) => boolean;
} => {
  const composingBeforeInput = new WeakSet<Event>();
  let stopObservingInput: (() => void) | undefined;
  let nativeKeyView: EditorView | undefined;
  const composition = createCanonicalComposition({
    begin: () => options.beginComposition?.() ?? true,
    end: () => {
      stopObservingInput?.();
      stopObservingInput = undefined;
      nativeKeyView = undefined;
      options.endComposition?.();
    },
    settled: () => options.settleComposition?.(),
    replace: options.replace,
    refuse: options.refuse,
    shown: () => options.compositionShown?.(),
  });
  let proposal: NativeProposal = { type: "idle" };
  let authorizedInput: { view: EditorView; state: EditorState } | null = null;
  let groupClosed = false;
  const beginGesture = (lifecycle: "new" | "compositionFinal" = "new") => {
    if (lifecycle === "new") composition.forgetCompleted();
    proposal = { type: "idle" };
    authorizedInput = null;
    groupClosed = false;
  };
  const closeGroup = () => {
    if (groupClosed) return;
    groupClosed = true;
    options.breakUndoGroup?.();
  };
  const repaint = (view: EditorView) => {
    queueMicrotask(() => {
      if (!view.isDestroyed) view.updateState(view.state);
    });
  };
  const refuseEvent = (
    event: Event,
    reason: string,
    ground: CanonicalRefusalGround,
  ) => {
    event.preventDefault();
    closeGroup();
    if (!composition.active && proposal.type !== "refused")
      options.refuse(reason, ground);
    if (!composition.active) proposal = { type: "refused" };
    return true;
  };

  /** A clipboard gesture made while a composition is in progress. */
  const refuseClipboardGesture = (event: Event, reason: string) => {
    event.preventDefault();
    closeGroup();
    options.refuse(reason, COMPOSING);
    return true;
  };

  const refuseNativeMutation = (
    view: EditorView,
    transaction?: Transaction,
  ): void => {
    const transactions = transaction ? [transaction] : [];
    const ground = unclassifiedMutationGround(transactions);
    // Native input repeats within one gesture, and is reported once per
    // gesture; a transaction a plugin or a host named is reported each time.
    if (ground.condition === CANONICAL_CONDITION.hostTransaction)
      options.refuse(unclassifiedMutationMessage(transactions), ground);
    else if (!composition.active && proposal.type !== "refused") {
      options.refuse(unclassifiedMutationMessage(transactions), ground);
      proposal = { type: "refused" };
    }
    repaint(view);
  };

  const takeNativeProposal = (
    state: EditorState,
    transaction: Transaction,
  ): ReplaceTextInput | null => {
    const pending = proposal;
    if (pending.type !== "replacement") return null;
    proposal = { type: "idle" };
    if (pending.state !== state || transaction.steps.length !== 1) return null;
    const step = transaction.steps.at(0);
    if (
      !(step instanceof ReplaceStep) ||
      ("structure" in step && step.structure === true) ||
      step.from !== pending.input.from ||
      step.to !== pending.input.to
    )
      return null;
    if (step.slice.openStart !== 0 || step.slice.openEnd !== 0) return null;
    let text = "";
    let plain = true;
    step.slice.content.forEach((node) => {
      if (!node.isText) plain = false;
      text += node.text ?? "";
    });
    if (!plain || text !== pending.input.text) return null;
    // Marks, attrs and unrelated nodes cannot hitch a ride on classified input.
    const expected = state.tr.insertText(text, step.from, step.to);
    return expected.doc.eq(transaction.doc) ? pending.input : null;
  };

  return {
    reset: (): void => {
      proposal = { type: "idle" };
      authorizedInput = null;
      composition.reset();
    },
    get isComposing(): boolean {
      return composition.active;
    },
    acceptComposition: composition.accept,
    handleTextInput: (
      view: EditorView,
      from: number,
      to: number,
      text: string,
    ): boolean => {
      if (composition.active || composition.pendingFinal) return false;
      const pending = proposal;
      if (
        authorizedInput?.view === view &&
        authorizedInput.state === view.state
      ) {
        options.replace({ from, to, text, semantic: "typing" });
        return true;
      }
      if (
        pending.type === "replacement" &&
        pending.state === view.state &&
        pending.input.from === from &&
        pending.input.to === to &&
        pending.input.text === text
      ) {
        proposal = { type: "idle" };
        options.replace(pending.input);
        return true;
      }
      refuseNativeMutation(view);
      return true;
    },
    /**
     * ProseMirror types a key over a selection that is not text inside one
     * paragraph (one across paragraphs, a whole document, cells, a node) itself
     * from keypress, cancelling it, so no beforeinput ever classifies that
     * text. It is the same typing a beforeinput carries, at the same selection.
     */
    handleKeyPress: (view: EditorView, event: KeyboardEvent): boolean => {
      if (composition.active || composition.pendingFinal) return false;
      const { selection } = view.state;
      if (
        selection instanceof TextSelection &&
        selection.$from.sameParent(selection.$to)
      )
        return false;
      const text = String.fromCharCode(event.charCode);
      if (/[\r\n]/u.test(text)) return false;
      options.replace({
        from: selection.from,
        to: selection.to,
        text,
        semantic: "typing",
      });
      return true;
    },
    handleKeyDown: (view: EditorView, event: KeyboardEvent): boolean => {
      if (event.isComposing || event.keyCode === 229) return false;
      beginGesture();
      if (composition.active) {
        if (event.key === "Escape") {
          event.preventDefault();
          composition.cancel(view);
          return true;
        }
        if (event.metaKey || event.ctrlKey) {
          event.preventDefault();
          return true;
        }
        return false;
      }
      const modifier = event.metaKey || event.ctrlKey;
      if (
        modifier ||
        event.altKey ||
        /^(?:Arrow|Home$|End$|Page|Escape$|Tab$)/u.test(event.key)
      )
        closeGroup();
      if (modifier && event.key.toLowerCase() === "z") {
        event.preventDefault();
        if (event.shiftKey) options.redo();
        else options.undo();
        return true;
      }
      if (modifier && event.key.toLowerCase() === "y") {
        event.preventDefault();
        options.redo();
        return true;
      }
      if (
        !modifier &&
        !event.altKey &&
        !event.shiftKey &&
        event.key === "F9" &&
        options.updateFields !== undefined
      ) {
        event.preventDefault();
        closeGroup();
        options.updateFields();
        return true;
      }
      const toStart =
        (modifier && event.key === "Home") ||
        (event.metaKey && event.key === "ArrowUp");
      const toEnd =
        (modifier && event.key === "End") ||
        (event.metaKey && event.key === "ArrowDown");
      if (!event.altKey && (toStart || toEnd)) {
        event.preventDefault();
        const { doc, selection } = view.state;
        const edge = toStart ? Selection.atStart(doc) : Selection.atEnd(doc);
        const next = event.shiftKey
          ? TextSelection.between(
              selection.$anchor,
              edge.$head,
              toStart ? -1 : 1,
            )
          : edge;
        view.dispatch(view.state.tr.setSelection(next).scrollIntoView());
        return true;
      }
      if (modifier && event.key.toLowerCase() === "a") {
        event.preventDefault();
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(
              view.state.doc,
              Selection.atStart(view.state.doc).from,
              Selection.atEnd(view.state.doc).to,
            ),
          ),
        );
        return true;
      }
      if (
        modifier &&
        (event.key.toLowerCase() === "b" ||
          event.key.toLowerCase() === "i" ||
          event.key.toLowerCase() === "u") &&
        options.command !== undefined
      ) {
        event.preventDefault();
        switch (event.key.toLowerCase()) {
          case "b":
            options.command("toggleBold");
            break;
          case "i":
            options.command("toggleItalic");
            break;
          case "u":
            options.command("toggleUnderline");
            break;
        }
        return true;
      }
      if (
        modifier &&
        event.altKey &&
        event.key.toLowerCase() === "v" &&
        options.pastePlainText
      ) {
        event.preventDefault();
        closeGroup();
        options.pastePlainText(view);
        return true;
      }
      if (event.key === "Enter") {
        if (view.composing)
          return refuseEvent(
            event,
            "Paragraph structure edits are unavailable during composition.",
            COMPOSING,
          );
        event.preventDefault();
        closeGroup();
        if (options.structure === undefined)
          return refuseEvent(
            event,
            "Paragraph structure edits are unavailable in this session.",
            NO_HANDLER,
          );
        if (modifier) options.structure("pageBreak");
        else options.structure(event.shiftKey ? "lineBreak" : "split");
        return true;
      }
      if (
        event.key === "Tab" &&
        !modifier &&
        !event.altKey &&
        options.structure !== undefined
      ) {
        event.preventDefault();
        if (isInTable(view.state)) {
          const move = event.shiftKey ? goToPrevCell() : goToNextCell();
          // Canonical row insertion already places the caret in the new row.
          if (!executeEditorCommand(view, move) && !event.shiftKey)
            options.structure("addRowBelow");
          return true;
        }
        // The keymap reads the same rule, so the two paths agree.
        const action = tabKeyAction(
          view.state,
          event.shiftKey ? "decrease" : "increase",
        );
        if (action.kind === "list")
          options.structure(event.shiftKey ? "outdent" : "indent");
        else if (action.kind === "indent")
          options.structure(
            event.shiftKey ? "outdentParagraphs" : "indentParagraphs",
          );
        else if (!event.shiftKey) options.structure("tab");
        return true;
      }
      if (event.key !== "Backspace" && event.key !== "Delete") return false;
      if (view.composing || composition.active) {
        event.preventDefault();
        closeGroup();
        if (!composition.active)
          options.refuse(
            "Only plain character deletion is available in this session.",
            COMPOSING,
          );
        return true;
      }
      const selection = view.state.selection;
      event.preventDefault();
      // Every cell of a table selected: the key deletes the table, as the
      // editor's own table keymap does.
      if (
        selection instanceof CellSelection &&
        selection.isRowSelection() &&
        selection.isColSelection() &&
        options.structure !== undefined
      ) {
        closeGroup();
        options.structure("deleteTable");
        return true;
      }
      if (
        selection.empty &&
        options.structure !== undefined &&
        isCanonicalJoinBoundary(
          view.state,
          event.key === "Backspace" ? "backward" : "forward",
        )
      ) {
        closeGroup();
        options.structure(
          event.key === "Backspace" ? "joinBackward" : "joinForward",
        );
        return true;
      }
      const range = deletionRange(
        view.state,
        event.key === "Backspace" ? "backward" : "forward",
      );
      if (range.isErr()) {
        closeGroup();
        options.refuse(range.error.message, range.error.ground);
      } else
        options.replace({
          ...range.value,
          text: "",
          semantic:
            event.key === "Backspace" ? "deleteBackward" : "deleteForward",
        });
      return true;
    },
    handleDOMEvents: {
      keydown: (view: EditorView, event: KeyboardEvent): boolean => {
        // Whatever key it is, a composition the browser has ended is done.
        composition.settle(view);
        // Mark native IME keys handled without preventing their browser default;
        // they must not fall through to PM or extension keyboard shortcuts.
        if (event.isComposing || event.keyCode === 229) {
          // Key code 229 can be the only native IME signal once PM has already
          // cleared its flag on a key whose isComposing is false.
          if (composition.active) nativeKeyView = view;
          return true;
        }
        nativeKeyView = undefined;
        if (composition.active) {
          if (event.key !== "Escape") return false;
          event.preventDefault();
          composition.cancel(view);
          return true;
        }
        // A word or line deletion from a caret inside text is the browser's
        // to measure: its beforeinput names the range, which the session
        // deletes. It is taken here, before ProseMirror's own key handling,
        // which would delete an inline node beside the caret natively. Over
        // a selection, or at a paragraph edge, the modified key deletes or
        // joins as the plain key does.
        if (
          (event.key === "Backspace" || event.key === "Delete") &&
          (event.ctrlKey || event.metaKey || event.altKey) &&
          !view.composing &&
          view.state.selection.empty &&
          !isCanonicalJoinBoundary(
            view.state,
            event.key === "Backspace" ? "backward" : "forward",
          )
        ) {
          beginGesture();
          closeGroup();
          return true;
        }
        return false;
      },
      compositionstart: (view: EditorView) => {
        beginGesture();
        composition.start(view);
        // ProseMirror can clear its composing flag before forwarding the
        // native final input. Read the flag before its bubble listener runs.
        if (composition.active && stopObservingInput === undefined) {
          const remember = (event: Event) => {
            if (view.composing || nativeKeyView === view)
              composingBeforeInput.add(event);
          };
          const { dom } = view;
          dom.addEventListener("beforeinput", remember, true);
          stopObservingInput = () =>
            dom.removeEventListener("beforeinput", remember, true);
        }
        placeCompositionCaret(view);
        return false;
      },
      compositionend: (view: EditorView, event: Event) => {
        nativeKeyView = undefined;
        composition.ended(
          view,
          event instanceof CompositionEvent && typeof event.data === "string"
            ? event.data
            : null,
        );
        return false;
      },
      mousedown: (view: EditorView) => {
        composition.recover(view);
        beginGesture();
        closeGroup();
        return false;
      },
      blur: (view: EditorView) => {
        composition.recover(view);
        beginGesture();
        closeGroup();
        repaint(view);
        return false;
      },
      beforeinput: (view: EditorView, event: InputEvent): boolean => {
        beginGesture(
          event.inputType === "insertFromComposition"
            ? "compositionFinal"
            : "new",
        );
        if (
          event.isComposing ||
          CANONICAL_COMPOSITION_INPUT_TYPES.some(
            (inputType) => inputType === event.inputType,
          )
        ) {
          if (composition.active) {
            if (
              event.data !== null &&
              (event.inputType === "insertCompositionText" ||
                event.inputType === "insertFromComposition")
            )
              composition.updated(event.data);
            composition.authorizeNative(
              view,
              event.inputType === "insertFromComposition"
                ? "explicitFinal"
                : "provisional",
            );
            return false;
          }
          if (
            event.inputType === "insertFromComposition" &&
            composition.authorizeLateFinal(view, event.data)
          )
            return false;
          return refuseEvent(
            event,
            "Composition has no captured canonical baseline.",
            { condition: CANONICAL_CONDITION.internal },
          );
        }
        // A new, non-composition event recovers an IME missing compositionend.
        if (composition.active) {
          const nativeStillComposing =
            composingBeforeInput.delete(event) || view.composing;
          // Chromium cancellation targets and selects the whole native proposal.
          // A normal character deletion with missing compositionend must instead
          // recover the proposal and apply the new deletion. Word, line and cut
          // events are separate gestures, not this native character cancellation.
          if (
            nativeStillComposing &&
            (event.inputType === "deleteContentBackward" ||
              event.inputType === "deleteContentForward")
          ) {
            const range = getEditorInputTargetRange(view, event);
            if (range && composition.matchesCancellationRange(view, range)) {
              event.preventDefault();
              composition.cancel(view);
              closeGroup();
              return true;
            }
          }
          // A plain input after native compositionend belongs to typing,
          // even when its text equals the preceding composition payload.
          // Before it, one that names its target is the final only where it
          // replaces the composed text: at a caret it is the next letter.
          const target = getEditorInputTargetRange(view, event);
          const nativeFinal =
            nativeStillComposing &&
            (event.inputType === "insertText" ||
              event.inputType === "insertReplacementText") &&
            (target === null || composition.replacesProposal(view, target));
          // Without a target, it says what was composed only where no update has.
          if (
            nativeFinal &&
            target === null &&
            event.data !== null &&
            !composition.named
          )
            composition.updated(event.data);
          if (nativeFinal)
            composition.authorizeNative(
              view,
              "explicitFinal",
              target === null ? null : event.data,
            );
          const recovered = composition.recover(view);
          composition.forgetCompleted();
          proposal = { type: "idle" };
          // Missing-end recovery terminates the captured gesture once. Only
          // its still-native final may be consumed; subsequent typing is separate.
          if (
            nativeFinal &&
            (recovered.type === "refused" ||
              (recovered.type === "cancelled" && event.data === "") ||
              (recovered.type === "committed" &&
                recovered.text !== null &&
                recovered.text === event.data))
          ) {
            event.preventDefault();
            return true;
          }
        }
        if (
          event.inputType === "insertText" ||
          event.inputType === "insertReplacementText"
        ) {
          if (event.cancelable) {
            if (
              view.composing &&
              event.inputType === "insertText" &&
              event.data !== null
            ) {
              event.preventDefault();
              proposal = { type: "idle" };
              options.replace({
                from: view.state.selection.from,
                to: view.state.selection.to,
                text: event.data,
                semantic: "typing",
              });
              return true;
            }
            proposal = { type: "idle" };
            authorizedInput = { view, state: view.state };
            try {
              if (handleEditorBeforeInput(view, event)) return true;
              return refuseEvent(
                event,
                "This native replacement cannot be addressed safely.",
                INVALID_REQUEST,
              );
            } finally {
              authorizedInput = null;
            }
          }
          if (event.inputType !== "insertText" || event.data === null) {
            return refuseEvent(
              event,
              "This native replacement cannot be addressed safely.",
              INVALID_REQUEST,
            );
          }
          proposal = {
            type: "replacement",
            state: view.state,
            input: {
              from: view.state.selection.from,
              to: view.state.selection.to,
              text: event.data,
              semantic: "typing",
            },
          };
          return false;
        }
        if (
          (event.inputType === "insertParagraph" ||
            event.inputType === "insertLineBreak") &&
          event.cancelable &&
          options.structure !== undefined
        ) {
          event.preventDefault();
          closeGroup();
          options.structure(
            event.inputType === "insertParagraph" ? "split" : "lineBreak",
          );
          return true;
        }
        if (
          event.inputType === "deleteContentBackward" ||
          event.inputType === "deleteContentForward"
        ) {
          const selection = view.state.selection;
          const backward = event.inputType === "deleteContentBackward";
          if (
            event.cancelable &&
            selection.empty &&
            options.structure !== undefined &&
            isCanonicalJoinBoundary(
              view.state,
              backward ? "backward" : "forward",
            )
          ) {
            event.preventDefault();
            closeGroup();
            options.structure(backward ? "joinBackward" : "joinForward");
            return true;
          }
          const range = deletionRange(
            view.state,
            event.inputType === "deleteContentBackward"
              ? "backward"
              : "forward",
          );
          if (range.isErr())
            return refuseEvent(event, range.error.message, range.error.ground);
          const input = {
            ...range.value,
            text: "",
            semantic:
              event.inputType === "deleteContentBackward"
                ? ("deleteBackward" as const)
                : ("deleteForward" as const),
          };
          if (event.cancelable) {
            event.preventDefault();
            options.replace(input);
            return true;
          }
          proposal = { type: "replacement", state: view.state, input };
          return false;
        }
        if (WORD_AND_LINE_DELETIONS.has(event.inputType)) {
          const measured = browserTargetRange(view, event);
          if (measured === undefined)
            return refuseEvent(
              event,
              "The browser named no range for this deletion.",
              INVALID_REQUEST,
            );
          const range = measuredDeletionRange({
            state: view.state,
            measured,
            direction: event.inputType.endsWith("Backward")
              ? "backward"
              : "forward",
          });
          if (range.isErr())
            return refuseEvent(event, range.error.message, range.error.ground);
          closeGroup();
          if (range.value === null) {
            event.preventDefault();
            return true;
          }
          const input = {
            ...range.value,
            text: "",
            semantic: event.inputType.endsWith("Backward")
              ? ("deleteBackward" as const)
              : ("deleteForward" as const),
          };
          if (event.cancelable) {
            event.preventDefault();
            options.replace(input);
            return true;
          }
          proposal = { type: "replacement", state: view.state, input };
          return false;
        }
        if (
          event.inputType === "historyUndo" ||
          event.inputType === "historyRedo"
        ) {
          event.preventDefault();
          if (event.inputType === "historyUndo") options.undo();
          else options.redo();
          return true;
        }
        return refuseEvent(
          event,
          `Input ${event.inputType} is unavailable in this session.`,
          INVALID_REQUEST,
        );
      },
      // A native DOM proposal is valid only until this event's observer flush.
      input: (view: EditorView): boolean => {
        if (composition.active || composition.pendingFinal) {
          composition.flushed(view);
          return false;
        }
        const pending = proposal;
        queueMicrotask(() => {
          if (view.isDestroyed) return;
          view.updateState(view.state);
          if (proposal === pending && !composition.active)
            proposal = { type: "idle" };
        });
        return false;
      },
      paste: (_view: EditorView, event: Event): boolean => {
        beginGesture();
        closeGroup();
        if (composition.active)
          return refuseClipboardGesture(
            event,
            "Composition must finish before pasting.",
          );
        return false;
      },
      cut: (view: EditorView, event: ClipboardEvent): boolean => {
        beginGesture();
        if (composition.active)
          return refuseClipboardGesture(
            event,
            "Composition must finish before cutting.",
          );
        if (options.cut !== undefined) {
          closeGroup();
          return options.cut(view, event);
        }
        return refuseEvent(
          event,
          "The canonical clipboard owner is unavailable.",
          NO_HANDLER,
        );
      },
      drop: (_view: EditorView, event: Event): boolean => {
        beginGesture();
        closeGroup();
        if (composition.active)
          return refuseClipboardGesture(
            event,
            "Composition must finish before dropping.",
          );
        return false;
      },
    },
    /** Returns a classified intent only; the proposed PM document is never authoritative. */
    takeNativeProposal,
    refuseNativeMutation,
    commitNativeProposal: (
      view: EditorView,
      transaction: Transaction,
    ): boolean => {
      const input = takeNativeProposal(view.state, transaction);
      if (!input) return false;
      options.replace(input);
      return true;
    },
  };
};

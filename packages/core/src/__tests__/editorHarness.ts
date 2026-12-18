/**
 * A headless editor for tests that drive the editor the way a user does —
 * commands, keys, typed text, paste — and then check what the document model
 * says about the result.
 *
 * The state is assembled the way the editor assembles it: the full extension
 * set's plugins (history, keymaps, input rules, paraId allocation…), the
 * document styles and numbering plugins, and the suggestion-mode plugin in
 * front of them. {@link HeadlessEditorView} implements the part of
 * `EditorView` the plugins' props reach for (`state`, `dispatch`, `someProp`,
 * `endOfTextblock`), so a key press runs the same `handleKeyDown` chain and
 * typed text the same `handleTextInput` chain as in a browser.
 */

import { Fragment, type Node as PMNode, Slice } from "prosemirror-model";
import {
  AllSelection,
  EditorState as PMEditorState,
  NodeSelection,
  TextSelection,
} from "prosemirror-state";
import type {
  Command,
  EditorState,
  Plugin,
  Transaction,
} from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import { dropPoint } from "prosemirror-transform";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createFolioAIEditSnapshotWithStyleResolver } from "../ai-edits/snapshot";
import { assertValidFolioDocumentModel } from "../docx/modelValidation";
import { parseDocx } from "../docx/parser";
import { repackDocx } from "../docx/rezip";
import { docxToMarkdown } from "../docx/server/docxToMarkdown";
import { toMarkdown } from "../markdown";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { ExtensionManager } from "../prosemirror/extensions/ExtensionManager";
import { ensureBaseDirectionInState } from "../prosemirror/extensions/features/AutoBidiDetectionExtension";
import { ensureParaIdsInDoc } from "../prosemirror/paraIds";
import {
  createDocumentNumberingPlugin,
  getDocumentNumbering,
} from "../prosemirror/plugins/documentNumbering";
import {
  createDocumentStylesPlugin,
  getDocumentStyleResolver,
} from "../prosemirror/plugins/documentStyles";
import { singletonManager } from "../prosemirror/schema";
import { dispatchEditorTextInput } from "../prosemirror/textInput";
import type { Document } from "../types/document";
import {
  createReferenceEditorKit,
  createReferenceEditorRuntime,
} from "./createReferenceEditorKit";
import { deepFreeze } from "./deepFreeze";
import {
  acceptAllChanges,
  rejectAllChanges,
} from "./reference-editor/comments";
import { repackWithEditorSectionRemovals } from "./reference-editor/ParagraphChangeTrackerExtension";
import { createSuggestionModePlugin } from "./reference-editor/suggestionMode";

export type EditorMode = "editing" | "suggesting";

export const EDITOR_MODES: readonly EditorMode[] = ["editing", "suggesting"];

export const HARNESS_AUTHOR = "Conformance";

// ============================================================================
// HEADLESS VIEW
// ============================================================================

type PropHandler = (...args: never[]) => unknown;

const isMacPlatform =
  typeof navigator !== "undefined" &&
  /Mac|iP(hone|[oa]d)/u.test(navigator.platform);

/** The `KeyboardEvent` fields `prosemirror-keymap` reads, for a binding like `Mod-Shift-z`. */
export const keyboardEventFor = (binding: string) => {
  const parts = binding.split(/-(?!$)/u);
  const key = parts.at(-1) ?? binding;
  const modifiers = new Set(parts.slice(0, -1));
  const mod = modifiers.has("Mod");
  return {
    key,
    code: key,
    keyCode: 0,
    shiftKey: modifiers.has("Shift"),
    altKey: modifiers.has("Alt"),
    ctrlKey: modifiers.has("Ctrl") || (mod && !isMacPlatform),
    metaKey: modifiers.has("Meta") || (mod && isMacPlatform),
    isComposing: false,
    defaultPrevented: false,
    preventDefault() {
      this.defaultPrevented = true;
    },
  };
};

export class HeadlessEditorView {
  readonly authority = "prosemirror";
  state: EditorState;
  readonly transactions: Transaction[] = [];
  readonly composing = false;
  readonly editable = true;
  /** What is being dragged out of the view, as `EditorView` holds it. */
  dragging: { slice: Slice; move: boolean } | null = null;

  constructor(state: EditorState) {
    this.state = state;
  }

  dispatch = (tr: Transaction): void => {
    this.transactions.push(tr);
    this.state = this.state.apply(tr);
  };

  execute = (command: Command): boolean =>
    command(this.state, this.dispatch, this as never);

  /** `EditorView.someProp` over the state's plugins, in plugin order. */
  someProp(propName: string, f?: (handler: PropHandler) => unknown): unknown {
    for (const plugin of this.state.plugins as readonly Plugin[]) {
      const prop = (plugin.props as Record<string, unknown>)[propName];
      if (prop === undefined || prop === null) {
        continue;
      }
      const value = f ? f(prop as PropHandler) : prop;
      if (value) {
        return value;
      }
    }
    return undefined;
  }

  /** Model-only approximation of the view's line-aware check. */
  endOfTextblock(direction: string, state: EditorState = this.state): boolean {
    const { $head } = state.selection;
    if (!$head.parent.isTextblock) {
      return false;
    }
    const backward =
      direction === "backward" || direction === "left" || direction === "up";
    return backward
      ? $head.parentOffset === 0
      : $head.parentOffset === $head.parent.content.size;
  }

  /** Run the `handleKeyDown` chain; returns whether a handler claimed the key. */
  pressKey(binding: string): boolean {
    const event = keyboardEventFor(binding);
    const handled = Boolean(
      this.someProp("handleKeyDown", (handler) =>
        (handler as unknown as (view: unknown, event: unknown) => boolean)(
          this,
          event,
        ),
      ),
    );
    if (handled) {
      return true;
    }
    // What the browser does with a key no handler claimed, for the keys that
    // edit text natively.
    const { selection } = this.state;
    if (event.key === "Backspace" || event.key === "Delete") {
      if (!selection.empty) {
        this.dispatch(this.state.tr.deleteSelection());
        return true;
      }
      const { $head } = selection;
      const backward = event.key === "Backspace";
      const from = backward ? $head.pos - 1 : $head.pos;
      // The browser removes whatever is next, an inline anchor's element too.
      if (from >= $head.start() && from < $head.end()) {
        this.dispatch(this.state.tr.delete(from, from + 1));
        return true;
      }
    }
    return false;
  }

  /** Type text one character at a time through the text-input funnel. */
  typeText(text: string): void {
    for (const character of text) {
      dispatchEditorTextInput(this as never, character);
    }
  }

  private transformPasted(slice: Slice, plain: boolean): Slice {
    let transformed = slice;
    for (const plugin of this.state.plugins as readonly Plugin[]) {
      const transform = plugin.props.transformPasted;
      if (transform) {
        transformed = transform.call(plugin, transformed, this as never, plain);
      }
    }
    return transformed;
  }

  /** Paste a slice through `transformPasted` and `handlePaste`, like a clipboard paste. */
  paste(slice: Slice, { plain = false }: { plain?: boolean } = {}): void {
    const transformed = this.transformPasted(slice, plain);
    const event = { clipboardData: null, preventDefault() {} };
    const handled = this.someProp("handlePaste", (handler) =>
      (
        handler as unknown as (
          view: unknown,
          event: unknown,
          slice: Slice,
        ) => boolean
      )(this, event, transformed),
    );
    if (!handled) {
      this.dispatch(
        this.state.tr
          .replaceSelection(transformed)
          .scrollIntoView()
          .setMeta("paste", true)
          .setMeta("uiEvent", "paste"),
      );
    }
  }

  /** Paste plain text, which the view reads in the marks at the caret. */
  pasteText(text: string): void {
    const { schema, selection } = this.state;
    const marked = schema.text(text, selection.$from.marks());
    this.paste(new Slice(Fragment.from(marked), 0, 0), { plain: true });
  }

  /** Drag the selection and drop it at `pos`, as the view's own drop does. */
  drag(pos: number, { move }: { move: boolean }): void {
    const dragged = this.state.selection.content();
    this.dragging = { slice: dragged, move };
    try {
      const slice = this.transformPasted(dragged, false);
      const event = { clientX: 0, clientY: 0, preventDefault() {} };
      const view = Object.assign(Object.create(this), {
        posAtCoords: () => ({ pos, inside: -1 }),
      });
      const handled = this.someProp("handleDrop", (handler) =>
        (handler as unknown as (...args: unknown[]) => boolean)(
          view,
          event,
          slice,
          move,
        ),
      );
      if (handled) return;
      const { tr } = this.state;
      const at = dropPoint(this.state.doc, pos, slice) ?? pos;
      if (move) tr.deleteSelection();
      const target = tr.mapping.map(at);
      tr.replaceRange(target, target, slice);
      this.dispatch(tr.setMeta("uiEvent", "drop"));
    } finally {
      this.dragging = null;
    }
  }
}

// ============================================================================
// SESSIONS
// ============================================================================

let sharedManager: ExtensionManager | null = null;

/** One extension manager for every harness state, built like the editor's. */
export const harnessManager = (): ExtensionManager => {
  if (!sharedManager) {
    // The singleton schema must exist before a second manager is built from
    // the starter kit (the kit's extensions read it back at runtime).
    void singletonManager;
    // The harness reports an invalid document itself, after the operation, so
    // it builds its runtime without the per-transaction invariant plugin the
    // test preload installs everywhere else.
    const invariants = globalThis.__folioTransactionInvariants;
    globalThis.__folioTransactionInvariants = undefined;
    try {
      sharedManager = new ExtensionManager(createReferenceEditorKit());
      sharedManager.buildSchema();
      sharedManager.initializeRuntime();
    } finally {
      globalThis.__folioTransactionInvariants = invariants;
    }
  }
  return sharedManager;
};

export const parseShapeDocument = (bytes: Uint8Array): Promise<Document> =>
  parseDocx(bytes.slice().buffer, {
    preloadFonts: false,
    detectVariables: false,
  });

/**
 * Which extension runtime a harness state runs. `harness` (the default) is a
 * runtime of its own, built on a schema instance other than the one the
 * document is parsed into, as a header, footer or note editor is: an
 * extension that builds nodes from types it captured at setup, rather than
 * from the document's schema, fails there. `document` is the runtime built on
 * the document's own schema.
 */
export type HarnessRuntime = "harness" | "document";

const TRANSACTION_INVARIANTS_KEY = /^transactionInvariants\$/u;

let documentRuntimePlugins: readonly Plugin[] | undefined;
const referenceDocumentRuntimePlugins = (): readonly Plugin[] =>
  (documentRuntimePlugins ??= createReferenceEditorRuntime(
    singletonManager.getSchema(),
  ).plugins.filter(
    (plugin) => !TRANSACTION_INVARIANTS_KEY.test(pluginKeyName(plugin)),
  ));

const runtimePlugins = (runtime: HarnessRuntime): readonly Plugin[] =>
  runtime === "harness"
    ? harnessManager().getPlugins()
    : // The harness reports an invalid document itself (see harnessManager).
      referenceDocumentRuntimePlugins();

const pluginKeyName = (plugin: Plugin): string =>
  (plugin as unknown as { key?: unknown }).key?.toString() ?? "";

/** The extension runtime whose plugins `state` holds. */
export const harnessRuntimeManager = (state: EditorState): ExtensionManager => {
  const first = documentRuntimePlugins?.at(0);
  return first !== undefined && state.plugins.includes(first)
    ? singletonManager
    : harnessManager();
};

/**
 * The plugins a mounted editor holds for `document`: the editor's hidden-state
 * assembly (controller/hiddenEditorManager), which tests outside the controller
 * may not import. Host plugins first, then the extension runtime, then the
 * document's styles and numbering.
 */
export const createHarnessPlugins = (
  document: Document,
  mode: EditorMode,
  extraPlugins: readonly Plugin[] = [],
  runtime: HarnessRuntime = "harness",
): Plugin[] => [
  // First, as the editor places it: plugins read numbering while they apply.
  createDocumentNumberingPlugin(document.package.numbering),
  ...extraPlugins,
  createSuggestionModePlugin(mode === "suggesting", HARNESS_AUTHOR),
  ...runtimePlugins(runtime),
  createDocumentStylesPlugin(document.package.styles),
];

/** The document a mounted editor would open for `document`. */
export const createHarnessDoc = (document: Document): PMNode =>
  ensureParaIdsInDoc(toProseDoc(document));

/** The editor state a mounted editor would hold for `document`. */
export const createHarnessState = (
  document: Document,
  mode: EditorMode,
  extraPlugins: readonly Plugin[] = [],
  runtime: HarnessRuntime = "harness",
): EditorState =>
  ensureBaseDirectionInState(
    PMEditorState.create({
      doc: createHarnessDoc(document),
      plugins: createHarnessPlugins(document, mode, extraPlugins, runtime),
    }),
  );

// ============================================================================
// POSITIONS
// ============================================================================

export type TextblockMatch = { node: PMNode; pos: number };

/** The first textblock whose text contains `text`. */
export const findTextblock = (
  doc: PMNode,
  text: string,
): TextblockMatch | null => {
  let found: TextblockMatch | null = null;
  doc.descendants((node, pos) => {
    if (found) {
      return false;
    }
    if (node.isTextblock && node.textContent.includes(text)) {
      found = { node, pos };
      return false;
    }
    return true;
  });
  return found;
};

/** Every textblock in document order. */
export const textblocks = (doc: PMNode): TextblockMatch[] => {
  const found: TextblockMatch[] = [];
  doc.descendants((node, pos) => {
    if (node.isTextblock) {
      found.push({ node, pos });
      return false;
    }
    return true;
  });
  return found;
};

export const SELECTION_PLACEMENTS = [
  "caret-start",
  "caret-middle",
  "caret-end",
  "word",
  "paragraph",
  "cross-paragraph",
  "node",
  "document",
] as const;
export type SelectionPlacement = (typeof SELECTION_PLACEMENTS)[number];

/** Placements available without an inline atom in the focused textblock. */
export const TEXTBLOCK_SELECTION_PLACEMENTS = SELECTION_PLACEMENTS.filter(
  (placement) => placement !== "node",
);

/**
 * Place the selection relative to the textblock holding `focus`. Returns null
 * when the placement has no meaning here (no following paragraph to cross into).
 */
export const placeSelection = (
  state: EditorState,
  focus: string,
  placement: SelectionPlacement,
): EditorState | null => {
  const target = findTextblock(state.doc, focus);
  if (!target) {
    throw new Error(`No textblock holds "${focus}"`);
  }
  const start = target.pos + 1;
  const end = target.pos + 1 + target.node.content.size;
  const middle = start + Math.floor(target.node.content.size / 2);
  const create = (anchor: number, head: number) =>
    state.apply(
      state.tr.setSelection(
        TextSelection.between(
          state.doc.resolve(anchor),
          state.doc.resolve(head),
        ),
      ),
    );
  switch (placement) {
    case "node": {
      let position: number | undefined;
      target.node.descendants((node, offset) => {
        if (position !== undefined) return false;
        if (node.isAtom && NodeSelection.isSelectable(node))
          position = start + offset;
        return !node.isAtom;
      });
      return position === undefined
        ? null
        : state.apply(
            state.tr.setSelection(NodeSelection.create(state.doc, position)),
          );
    }
    case "caret-start": {
      return create(start, start);
    }
    case "caret-middle": {
      return create(middle, middle);
    }
    case "caret-end": {
      return create(end, end);
    }
    case "word": {
      const text = target.node.textContent;
      const wordEnd = text.search(/\s/u);
      const length = wordEnd <= 0 ? Math.min(3, text.length) : wordEnd;
      return length === 0 ? null : create(start, start + length);
    }
    case "paragraph": {
      return end > start ? create(start, end) : null;
    }
    case "cross-paragraph": {
      const blocks = textblocks(state.doc);
      const index = blocks.findIndex((block) => block.pos === target.pos);
      const next = blocks[index + 1];
      if (!next) {
        return null;
      }
      const nextMiddle = next.pos + 1 + Math.floor(next.node.content.size / 2);
      const cellAt = (pos: number): number | null => {
        const resolved = state.doc.resolve(pos);
        for (let depth = resolved.depth; depth > 0; depth--) {
          if (resolved.node(depth).type.spec["tableRole"] === "cell") {
            return resolved.before(depth);
          }
        }
        return null;
      };
      const firstCell = cellAt(middle);
      const nextCell = cellAt(nextMiddle);
      if (firstCell !== null && nextCell !== null && firstCell !== nextCell) {
        return state.apply(
          state.tr.setSelection(
            CellSelection.create(state.doc, firstCell, nextCell),
          ),
        );
      }
      return create(middle, nextMiddle);
    }
    case "document": {
      return state.apply(state.tr.setSelection(new AllSelection(state.doc)));
    }
    default: {
      const unhandled: never = placement;
      throw new Error(`Unhandled placement ${String(unhandled)}`);
    }
  }
};

// ============================================================================
// OBSERVATIONS
// ============================================================================

/** What a reader of the document sees: one entry per content block. */
export type ContentSummary = readonly Record<string, unknown>[];

export const summarizeState = (state: EditorState): ContentSummary =>
  createFolioAIEditSnapshotWithStyleResolver(
    state.doc,
    getDocumentStyleResolver(state),
    getDocumentNumbering(state),
  ).blocks.map(stripBlockIdentity);

export const summarizeReviewer = (
  reviewer: FolioDocxReviewer,
): ContentSummary => reviewer.getContent().map(stripBlockIdentity);

export const stripBlockIdentity = (block: object): Record<string, unknown> => {
  const {
    id: _id,
    idStability: _stability,
    containerPath,
    ...rest
  } = block as Record<string, unknown>;
  return containerPath === undefined
    ? rest
    : {
        ...rest,
        containerPath: (
          containerPath as readonly Record<string, unknown>[]
        ).map(({ id: _containerId, ...entry }) => entry),
      };
};

export type SavedDocument = {
  model: Document;
  bytes: Uint8Array;
};

/** Convert the editor state to the model, validate it, and repack it. */
export const saveHarnessState = async (
  state: EditorState,
  base: Document,
): Promise<SavedDocument> => {
  const model = fromProseDoc(state.doc, base, {
    stylesheetSource: { type: "package" },
  });
  assertValidFolioDocumentModel(
    model,
    "Editor state converts to an invalid DOCX model",
  );
  // As the editors save: with the section removals the edit made on purpose.
  const bytes = new Uint8Array(
    await repackWithEditorSectionRemovals({
      state,
      document: model,
      repack: () => repackDocx(model, { updateModifiedDate: false }),
    }),
  );
  return { model, bytes };
};

const EFFECTIVE_PARAGRAPH_ATTRS = [
  "styleId",
  "alignment",
  "indentLeft",
  "indentRight",
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "lineSpacingRule",
] as const;

/**
 * What the editor paints for each paragraph: its effective (cascaded)
 * properties, as the editor state holds them. The reader snapshot reports
 * direct formatting only, so an edit that paints but does not save, or saves
 * as something else, shows up here.
 */
export const summarizeEffectiveParagraphs = (
  state: EditorState,
): ContentSummary =>
  textblocks(state.doc).map(({ node }) => {
    const entry: Record<string, unknown> = {
      text: node.textContent.slice(0, 40),
    };
    for (const key of EFFECTIVE_PARAGRAPH_ATTRS) {
      const value: unknown = node.attrs[key];
      if (value !== null && value !== undefined) {
        entry[key] = value;
      }
    }
    const firstLine: unknown = node.attrs["indentFirstLine"];
    if (typeof firstLine === "number") {
      entry["indentFirstLine"] =
        node.attrs["hangingIndent"] === true ? -Math.abs(firstLine) : firstLine;
    }
    const numPr = node.attrs["numPr"] as
      { numId?: number; ilvl?: number } | null | undefined;
    if (numPr?.numId !== undefined) {
      entry["numbering"] = `${numPr.numId}:${numPr.ilvl ?? 0}`;
    }
    return entry;
  });

export type Readback = {
  summary: ContentSummary;
  effective: ContentSummary;
  markdown: string;
};

/**
 * The readbacks of the latest saves, by their bytes. A case saves the same
 * bytes several times over (a rejected suggestion saves what was there
 * before it, an accepted one what editing mode made), and reading them back
 * is most of what a case costs. Every suite in the process shares it, so it
 * keeps only the latest few, and each readback is frozen: a caller that
 * writes to one would change what every later read of those bytes sees.
 */
const READBACK_MEMO_SIZE = 32;
const readBacks = new Map<bigint, { bytes: Uint8Array; readback: Readback }>();

const sameBytes = (left: Uint8Array, right: Uint8Array): boolean =>
  left.length === right.length &&
  left.every((byte, index) => byte === right[index]);

/**
 * Read saved bytes back the way a host would: reviewer blocks, Markdown, and
 * what an editor reopening them paints.
 */
export const readBack = async (bytes: Uint8Array): Promise<Readback> => {
  const key = BigInt(Bun.hash(bytes));
  const memo = readBacks.get(key);
  if (memo !== undefined && sameBytes(memo.bytes, bytes)) return memo.readback;
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
  const reopened = createHarnessState(
    await parseShapeDocument(bytes),
    "editing",
  );
  const readback = deepFreeze({
    summary: summarizeReviewer(reviewer),
    effective: summarizeEffectiveParagraphs(reopened),
    markdown: await docxToMarkdown(bytes.slice().buffer),
  });
  readBacks.delete(key);
  readBacks.set(key, { bytes: bytes.slice(), readback });
  for (const oldest of readBacks.keys()) {
    if (readBacks.size <= READBACK_MEMO_SIZE) break;
    readBacks.delete(oldest);
  }
  return readback;
};

export const modelMarkdown = (model: Document): string => toMarkdown(model);

/** Resolve every tracked change through the editor's accept-all / reject-all command. */
export const resolveAllChanges = (
  state: EditorState,
  mode: "accept" | "reject",
): EditorState => {
  let resolved = state;
  (mode === "accept" ? acceptAllChanges() : rejectAllChanges())(state, (tr) => {
    resolved = resolved.apply(tr);
  });
  return resolved;
};

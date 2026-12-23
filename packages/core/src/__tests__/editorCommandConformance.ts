/**
 * The editor-command conformance matrix: every command, key binding, typed
 * marker and paste the editor offers, applied to every document shape in both
 * editing and suggesting mode, and then checked against what a host does next
 * — save, reopen, undo, and resolve tracked changes.
 *
 * A case passes when
 * (a) the edited state converts to a document model that validates,
 * (b) `repackDocx` writes it,
 * (c) reading the saved bytes back yields the blocks (kinds, labels, text,
 *     formatting) and the Markdown the edited state showed,
 * (d) undo returns the original document and redo the edited one, and
 * (e) in suggesting mode the operation either applies as it does in editing
 *     mode or is refused in editing mode too; rejecting every change returns
 *     what rejecting them in the original returned, and accepting every change
 *     yields what accepting them after the editing-mode run yields.
 *
 * Refusals are allowed — a table command outside a table does nothing — but a
 * refusal that only happens in suggesting mode is a silent no-op, and is
 * reported. Known gaps are recorded in `editorCommandConformance.known.ts`.
 */

import { panic } from "better-result";
import { isDeepStrictEqual } from "node:util";
import { redo, undo } from "prosemirror-history";
import { Fragment, Slice } from "prosemirror-model";
import type { Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";
import { EditorState as PMEditorState, TextSelection } from "prosemirror-state";
import { CellSelection, TableMap } from "prosemirror-tables";

import { canonicalRefusalCaseId } from "../../../../test/canonical-conformance-refusals";
import {
  type HarnessRefusal,
  harnessRefusalProblems,
  type HarnessRefusalRow,
} from "../../../../test/canonical-refusal-rows";
import {
  type CanonicalEditorHarness,
  createCanonicalHarnessCase,
  resolveCanonicalHarnessDocument,
  resolveReopenedCanonicalHarnessDocument,
  saveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import { assertExactModel } from "../../../../test/exactModel";
import { listedChangeCoverageProblem } from "../../../../test/listedChangeCoverage";
import { assertValidFolioDocumentModel } from "../docx/modelValidation";
import { createNote } from "../docx/noteReferenceMark";
import { getCachedNumberingMap } from "../docx/numberingParser";
import { clearFormatting } from "../prosemirror/commands/formatting";
import { insertPageBreak } from "../prosemirror/commands/pageBreak";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { ResolvedStyleAttrs } from "../prosemirror/extensions/core/ParagraphExtension";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import type { BlockContent, Comment, Document } from "../types/document";
import type { DocumentShape } from "./documentShapes";
import {
  createHarnessState,
  EDITOR_MODES,
  harnessRuntimeManager,
  HeadlessEditorView,
  modelMarkdown,
  parseShapeDocument,
  placeSelection,
  readBack,
  resolveAllChanges,
  saveHarnessState,
  summarizeEffectiveParagraphs,
  summarizeState,
  textblocks,
} from "./editorHarness";
import type {
  ContentSummary,
  EditorMode,
  SelectionPlacement,
} from "./editorHarness";
import {
  acceptAllChanges,
  acceptChange,
  addCommentMark,
  rejectAllChanges,
  rejectChange,
} from "./reference-editor/comments";
import { deleteSelectionAsSuggestion } from "./reference-editor/suggestionMode";

// ============================================================================
// OPERATIONS
// ============================================================================

export type OperationContext = {
  view: HeadlessEditorView | CanonicalEditorHarness;
  /** The model the host saves against. Host operations may add records to it. */
  base: Document;
  /** Text of the shape's focus paragraph. */
  focus: string;
};

export type ConformanceOperation = {
  /** Stable identifier, e.g. `command:toggleBold` or `key:Enter`. */
  id: string;
  /** Placements the default tier tries; the full tier tries every placement. */
  placements: readonly SelectionPlacement[];
  /**
   * How suggesting mode records the operation. `direct` operations are not
   * revisions in OOXML either (a comment, resolving a change), so rejecting
   * every change is not expected to undo them.
   */
  suggesting?: "tracked" | "direct";
  /**
   * Run the operation. Returns the command's verdict when it has one: `false`
   * is a refusal. Anything else is judged by whether the document changed.
   */
  run: (context: OperationContext) => boolean | undefined;
};

const commandManager = (view: OperationContext["view"]) =>
  view.authority === "canonical"
    ? view.commandManager
    : harnessRuntimeManager(view.state);

const CARET: readonly SelectionPlacement[] = ["caret-middle"];
const RANGE: readonly SelectionPlacement[] = ["word"];
const RUN_FORMATTING: readonly SelectionPlacement[] = [
  "caret-middle",
  "word",
  "cross-paragraph",
];

// Toggling a text mark over selected text must change the document. This
// applicability contract reads the input, never a command/planner verdict.
export const CANONICAL_TEXT_TOGGLE_OPERATIONS = [
  "command:toggleBold",
  "command:toggleItalic",
  "command:toggleUnderline",
  "command:toggleStrike",
  "command:toggleSuperscript",
  "command:toggleSubscript",
] as const;

const expectsCanonicalDocumentChange = (
  operation: ConformanceOperation,
  before: EditorState,
) => {
  if (!CANONICAL_TEXT_TOGGLE_OPERATIONS.some((id) => id === operation.id))
    return false;
  if (!(before.selection instanceof TextSelection)) return false;
  const { from, to, empty } = before.selection;
  if (empty) return false;
  let selectedText = false;
  before.doc.nodesBetween(from, to, (node) => {
    if (node.isText && node.textContent.length > 0) selectedText = true;
  });
  return selectedText;
};

const registryCommand = (
  name: string,
  args: readonly unknown[] = [],
  {
    variant,
    placements = CARET,
  }: { variant?: string; placements?: readonly SelectionPlacement[] } = {},
): ConformanceOperation => ({
  id: variant === undefined ? `command:${name}` : `command:${name}(${variant})`,
  placements,
  run: ({ view }) =>
    view.execute(commandManager(view).requireCommand(name)(...args)),
});

/**
 * Insert a note reference the way a host does: the note itself goes into the
 * package the document saves against, and the command marks its reference.
 */
const insertNoteLikeHost = (
  kind: "footnote" | "endnote",
): ConformanceOperation => {
  const name = kind === "footnote" ? "insertFootnote" : "insertEndnote";
  return {
    id: `command:${name}`,
    placements: ["caret-middle", "word"],
    run: ({ view, base }) => {
      const footnotes = base.package.footnotes ?? [];
      const endnotes = base.package.endnotes ?? [];
      const existing = kind === "footnote" ? footnotes : endnotes;
      const id = Math.max(0, ...existing.map((note) => note.id)) + 1;
      const content: BlockContent[] = [
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "A note." }] },
          ],
        },
      ];
      const applied = view.execute(
        commandManager(view).requireCommand(name)(id, content),
      );
      if (applied && view.authority !== "canonical") {
        if (kind === "footnote") {
          base.package.footnotes = [
            ...footnotes,
            createNote("footnote", id, content),
          ];
        } else {
          base.package.endnotes = [
            ...endnotes,
            createNote("endnote", id, content),
          ];
        }
      }
      return applied;
    },
  };
};

/** Apply a paragraph style the way the toolbar does: with the resolved style attrs. */
const applyStyleLikeHost = (styleId: string): ConformanceOperation => ({
  id: `command:applyStyle(${styleId})`,
  placements: CARET,
  run: ({ view, base }) => {
    const applyStyle = commandManager(view).requireCommand("applyStyle");
    const styles = base.package.styles;
    if (!styles) {
      return view.execute(applyStyle(styleId));
    }
    const resolver = createStyleResolver(styles);
    const resolved = resolver.resolveParagraphStyle(styleId);
    const attrs: ResolvedStyleAttrs = {
      numbering: base.package.numbering
        ? getCachedNumberingMap(base.package.numbering)
        : null,
    };
    if (resolved.paragraphFormatting) {
      attrs.paragraphFormatting = resolved.paragraphFormatting;
    }
    if (resolved.runFormatting) {
      attrs.runFormatting = resolved.runFormatting;
    }
    const styleName = resolver.getStyle(styleId)?.name;
    if (styleName) {
      attrs.styleName = styleName;
    }
    return view.execute(applyStyle(styleId, attrs));
  },
});

const BORDER = { style: "single", size: 8, color: { rgb: "FF0000" } } as const;

/**
 * Every registry command, with the arguments the matrix calls it with, or the
 * reason it is not driven directly. A command registered without an entry
 * here fails the coverage check, so a new command joins the matrix or states
 * why it cannot.
 */
export const REGISTRY_COMMAND_OPERATIONS: Readonly<
  Record<string, readonly ConformanceOperation[] | { excluded: string }>
> = {
  // Marks
  toggleBold: [registryCommand("toggleBold", [], { placements: RANGE })],
  toggleItalic: [registryCommand("toggleItalic", [], { placements: RANGE })],
  toggleUnderline: [
    registryCommand("toggleUnderline", [], { placements: RANGE }),
  ],
  toggleStrike: [
    registryCommand("toggleStrike", [], { placements: RUN_FORMATTING }),
  ],
  toggleSuperscript: [
    registryCommand("toggleSuperscript", [], { placements: RUN_FORMATTING }),
  ],
  toggleSubscript: [
    registryCommand("toggleSubscript", [], { placements: RUN_FORMATTING }),
  ],
  setTextColor: [
    registryCommand("setTextColor", [{ rgb: "C00000" }], {
      placements: RUN_FORMATTING,
    }),
  ],
  clearTextColor: [
    registryCommand("clearTextColor", [], { placements: RANGE }),
  ],
  setHighlight: [
    registryCommand("setHighlight", ["yellow"], { placements: RUN_FORMATTING }),
  ],
  clearHighlight: [
    registryCommand("clearHighlight", [], { placements: RUN_FORMATTING }),
  ],
  setFontSize: [registryCommand("setFontSize", [28], { placements: RANGE })],
  clearFontSize: [registryCommand("clearFontSize", [], { placements: RANGE })],
  setFontFamily: [
    registryCommand("setFontFamily", ["Arial"], { placements: RUN_FORMATTING }),
  ],
  clearFontFamily: [
    registryCommand("clearFontFamily", [], { placements: RUN_FORMATTING }),
  ],
  setUnderlineStyle: [
    registryCommand("setUnderlineStyle", ["double"], {
      placements: RUN_FORMATTING,
    }),
  ],
  setHyperlink: [
    registryCommand("setHyperlink", ["https://example.org/"], {
      placements: RANGE,
    }),
  ],
  removeHyperlink: [
    registryCommand("removeHyperlink", [], { placements: RANGE }),
  ],
  insertHyperlink: [
    registryCommand("insertHyperlink", ["a link", "https://example.org/"]),
  ],
  insertFootnote: [insertNoteLikeHost("footnote")],
  insertEndnote: [insertNoteLikeHost("endnote")],
  deleteNoteRef: [
    registryCommand("deleteNoteRef", [], { placements: ["paragraph"] }),
  ],

  // Paragraph
  setAlignment: [
    registryCommand("setAlignment", ["center"], { variant: "center" }),
  ],
  alignLeft: [registryCommand("alignLeft")],
  alignCenter: [registryCommand("alignCenter")],
  alignRight: [registryCommand("alignRight")],
  alignJustify: [registryCommand("alignJustify")],
  setLineSpacing: [
    registryCommand("setLineSpacing", [360, "auto"], { variant: "360" }),
  ],
  singleSpacing: [registryCommand("singleSpacing")],
  oneAndHalfSpacing: [registryCommand("oneAndHalfSpacing")],
  doubleSpacing: [registryCommand("doubleSpacing")],
  setSpaceBefore: [
    registryCommand("setSpaceBefore", [240], { variant: "240" }),
  ],
  setSpaceAfter: [registryCommand("setSpaceAfter", [240], { variant: "240" })],
  increaseIndent: [registryCommand("increaseIndent")],
  decreaseIndent: [registryCommand("decreaseIndent")],
  setIndentLeft: [registryCommand("setIndentLeft", [720], { variant: "720" })],
  setIndentRight: [
    registryCommand("setIndentRight", [720], { variant: "720" }),
  ],
  setIndentFirstLine: [
    registryCommand("setIndentFirstLine", [360], { variant: "360" }),
    registryCommand("setIndentFirstLine", [360, true], { variant: "hanging" }),
  ],
  applyStyle: [applyStyleLikeHost("Heading1"), applyStyleLikeHost("Heading2")],
  clearStyle: [registryCommand("clearStyle")],
  insertSectionBreak: [
    registryCommand("insertSectionBreak", ["nextPage"], {
      variant: "nextPage",
    }),
    registryCommand("insertSectionBreak", ["continuous"], {
      variant: "continuous",
    }),
  ],
  removeSectionBreak: [registryCommand("removeSectionBreak")],
  generateTOC: [registryCommand("generateTOC", [{ title: "Contents" }])],
  toggleBidi: [registryCommand("toggleBidi")],
  setRtl: [registryCommand("setRtl")],
  setLtr: [registryCommand("setLtr")],
  setTabs: [
    registryCommand("setTabs", [[{ position: 2880, alignment: "right" }]]),
  ],
  addTabStop: [registryCommand("addTabStop", [1440, "left", "dot"])],
  removeTabStop: [registryCommand("removeTabStop", [1440])],

  // Lists
  toggleBulletList: [registryCommand("toggleBulletList")],
  toggleNumberedList: [registryCommand("toggleNumberedList")],
  increaseListLevel: [registryCommand("increaseListLevel")],
  decreaseListLevel: [registryCommand("decreaseListLevel")],
  removeList: [registryCommand("removeList")],
  restartNumbering: [registryCommand("restartNumbering")],
  continueNumbering: [registryCommand("continueNumbering")],
  setNumberingValue: [
    registryCommand("setNumberingValue", [3], { variant: "3" }),
  ],

  // Tables
  insertTable: [registryCommand("insertTable", [2, 3])],
  addRowAbove: [registryCommand("addRowAbove")],
  addRowBelow: [registryCommand("addRowBelow")],
  // Across cells the selection reaches merged and nested-table rows.
  deleteRow: [
    registryCommand("deleteRow", [], {
      placements: ["caret-middle", "cross-paragraph"],
    }),
  ],
  addColumnLeft: [registryCommand("addColumnLeft")],
  addColumnRight: [registryCommand("addColumnRight")],
  deleteColumn: [
    registryCommand("deleteColumn", [], {
      placements: ["caret-middle", "cross-paragraph"],
    }),
  ],
  // Over the whole document the selection is in no table.
  deleteTable: [
    registryCommand("deleteTable", [], {
      placements: ["caret-middle", "document"],
    }),
  ],
  selectTable: [registryCommand("selectTable")],
  selectRow: [registryCommand("selectRow")],
  selectColumn: [registryCommand("selectColumn")],
  mergeCells: [
    registryCommand("mergeCells", [], { placements: ["cross-paragraph"] }),
  ],
  splitCell: [registryCommand("splitCell")],
  setCellBorder: [registryCommand("setCellBorder", ["all", BORDER])],
  setTableBorderPreset: [registryCommand("setTableBorderPreset", ["none"])],
  setTableBorders: [registryCommand("setTableBorders", ["outside", BORDER])],
  removeTableBorders: [registryCommand("removeTableBorders")],
  setAllTableBorders: [registryCommand("setAllTableBorders", [BORDER])],
  setOutsideTableBorders: [registryCommand("setOutsideTableBorders", [BORDER])],
  setInsideTableBorders: [registryCommand("setInsideTableBorders", [BORDER])],
  setCellVerticalAlign: [registryCommand("setCellVerticalAlign", ["center"])],
  setCellMargins: [
    registryCommand("setCellMargins", [{ top: 120, left: 240 }]),
  ],
  setCellTextDirection: [registryCommand("setCellTextDirection", ["btLr"])],
  toggleNoWrap: [registryCommand("toggleNoWrap")],
  setRowHeight: [registryCommand("setRowHeight", [600, "atLeast"])],
  toggleHeaderRow: [registryCommand("toggleHeaderRow")],
  distributeColumns: [registryCommand("distributeColumns")],
  autoFitContents: [registryCommand("autoFitContents")],
  setTableProperties: [
    registryCommand("setTableProperties", [
      { width: 5000, widthType: "pct", justification: "center" },
    ]),
  ],
  applyTableStyle: [
    registryCommand("applyTableStyle", [{ styleId: "TableGrid" }]),
  ],
  clearTableCellBordersAndFills: [
    registryCommand("clearTableCellBordersAndFills"),
  ],
  setCellFillColor: [registryCommand("setCellFillColor", ["FFFF00"])],
  setTableBorderColor: [registryCommand("setTableBorderColor", ["00B050"])],
  setTableBorderWidth: [registryCommand("setTableBorderWidth", [12])],

  // Not driven directly
  undo: { excluded: "Exercised by every case's undo check (d)." },
  redo: { excluded: "Exercised by every case's redo check (d)." },
};

/** Two plain paragraphs, open at both ends, as a clipboard delivers them. */
export const PASTED_PARAGRAPHS = (schemaDoc: PMNode) => {
  const { schema } = schemaDoc.type;
  return new Slice(
    Fragment.from([
      schema.node("paragraph", null, schema.text("Pasted first")),
      schema.node("paragraph", null, schema.text("Pasted second")),
    ]),
    1,
    1,
  );
};

export const PASTED_TABLE = (schemaDoc: PMNode) => {
  const { schema } = schemaDoc.type;
  const cell = (text: string) =>
    schema.node("tableCell", null, [
      schema.node("paragraph", null, schema.text(text)),
    ]);
  const row = (left: string, right: string) =>
    schema.node("tableRow", null, [cell(left), cell(right)]);
  return new Slice(
    Fragment.from(
      schema.node("table", null, [
        row("First cell", "Second cell"),
        row("Third cell", "Fourth cell"),
      ]),
    ),
    0,
    0,
  );
};

export const PASTED_LIST = (schemaDoc: PMNode) => {
  const { schema } = schemaDoc.type;
  const item = (text: string, level: number) =>
    schema.node(
      "paragraph",
      { _pastedHtmlList: { group: 1, kind: "bullet", level } },
      schema.text(text),
    );
  return new Slice(
    Fragment.from([
      item("First bullet", 0),
      item("Second bullet", 0),
      item("Nested bullet", 1),
    ]),
    1,
    1,
  );
};

const keyOperation = (
  binding: string,
  placements: readonly SelectionPlacement[] = CARET,
): ConformanceOperation => ({
  id: `key:${binding}`,
  placements,
  run: ({ view }) => view.pressKey(binding),
});

/**
 * Every key binding the extension keymaps register, driven through the full
 * `handleKeyDown` chain, or the reason it is not. A binding registered without
 * an entry here fails the coverage check.
 */
export const KEY_BINDING_OPERATIONS: Readonly<
  Record<
    string,
    readonly ConformanceOperation[] | { excluded: string; macOSOnly?: true }
  >
> = {
  Enter: [keyOperation("Enter", ["caret-middle", "caret-end", "paragraph"])],
  "Shift-Enter": [keyOperation("Shift-Enter")],
  "Mod-Enter": [keyOperation("Mod-Enter")],
  Backspace: [
    keyOperation("Backspace", ["caret-start", "caret-middle", "word"]),
  ],
  Delete: [keyOperation("Delete", ["caret-end", "cross-paragraph"])],
  "Mod-Backspace": [keyOperation("Mod-Backspace", ["caret-start"])],
  "Mod-Delete": [keyOperation("Mod-Delete", ["caret-end"])],
  "Shift-Backspace": [keyOperation("Shift-Backspace", ["caret-start"])],
  Tab: [keyOperation("Tab", ["caret-start", "caret-middle"])],
  "Shift-Tab": [keyOperation("Shift-Tab", ["caret-start"])],
  "Mod-b": [keyOperation("Mod-b", RANGE)],
  "Mod-i": [keyOperation("Mod-i", RANGE)],
  "Mod-u": [keyOperation("Mod-u", RANGE)],
  "Mod-z": { excluded: "Undo; exercised by every case's undo check (d)." },
  "Mod-y": { excluded: "Redo; exercised by every case's redo check (d)." },
  "Mod-Shift-z": {
    excluded: "Redo; exercised by every case's redo check (d).",
  },
  "Mod-Alt-v": {
    excluded:
      "Paste without formatting reads the system clipboard; paste is driven by the paste operations.",
  },
  "Mod-a": {
    excluded:
      "Select all; moves the selection only (the `document` placement).",
  },
  Escape: { excluded: "Selects the parent node; moves the selection only." },
  "Ctrl-a": {
    excluded: "macOS line-start motion; moves the selection only.",
    macOSOnly: true,
  },
  "Ctrl-e": {
    excluded: "macOS line-end motion; moves the selection only.",
    macOSOnly: true,
  },
  "Ctrl-h": {
    excluded: "macOS alias of Backspace, which is driven.",
    macOSOnly: true,
  },
  "Ctrl-d": {
    excluded: "macOS alias of Delete, which is driven.",
    macOSOnly: true,
  },
  "Alt-Backspace": {
    excluded: "macOS alias of Mod-Backspace, which is driven.",
    macOSOnly: true,
  },
  "Ctrl-Alt-Backspace": {
    excluded: "macOS alias of Mod-Delete, which is driven.",
    macOSOnly: true,
  },
  "Alt-Delete": {
    excluded: "macOS alias of Mod-Delete, which is driven.",
    macOSOnly: true,
  },
  "Alt-d": {
    excluded: "macOS alias of Mod-Delete, which is driven.",
    macOSOnly: true,
  },
};

const typing = (text: string, label: string): ConformanceOperation => ({
  id: `type:${label}`,
  placements: ["caret-start"],
  run: ({ view }) => {
    view.typeText(text);
    return undefined;
  },
});

const nextCommentId = (base: Document, doc: PMNode): number => {
  let highest = -1;
  for (const comment of base.package.document.comments ?? []) {
    highest = Math.max(highest, comment.id);
  }
  doc.descendants((node) => {
    for (const mark of node.marks) {
      const id: unknown = mark.attrs["commentId"];
      if (typeof id === "number") {
        highest = Math.max(highest, id);
      }
    }
    return true;
  });
  return highest + 1;
};

/**
 * Operations that are not registry commands: typed text and the list
 * autoformat markers, paste, and the host-level flows (comments, accept and
 * reject, page break, clear formatting).
 */
export const EXTRA_OPERATIONS: readonly ConformanceOperation[] = [
  typing("xyz", "text"),
  { ...typing("xyz", "text"), id: "type:text(mid)", placements: CARET },
  typing("- ", "bullet-marker"),
  typing("* ", "star-marker"),
  typing("1. ", "number-marker"),
  {
    id: "paste:plain",
    placements: ["caret-middle", "word"],
    run: ({ view }) => {
      view.paste(
        new Slice(Fragment.from(view.state.schema.text("Inline paste")), 0, 0),
      );
      return undefined;
    },
  },
  {
    id: "paste:paragraphs",
    placements: ["caret-middle", "word"],
    run: ({ view }) => {
      view.paste(PASTED_PARAGRAPHS(view.state.doc));
      return undefined;
    },
  },
  {
    id: "paste:table",
    placements: ["caret-middle"],
    run: ({ view }) => {
      view.paste(PASTED_TABLE(view.state.doc));
      return undefined;
    },
  },
  {
    id: "paste:list",
    placements: ["caret-middle"],
    run: ({ view }) => {
      view.paste(PASTED_LIST(view.state.doc));
      return undefined;
    },
  },
  {
    // Copy the focus paragraph and the one after it, paste them back: an
    // internal copy carries every paragraph attribute, numbering included.
    id: "paste:copied-blocks",
    placements: ["caret-end"],
    run: ({ view, focus }) => {
      const blocks = textblocks(view.state.doc);
      const index = blocks.findIndex(({ node }) =>
        node.textContent.includes(focus),
      );
      const first = blocks[index];
      const second = blocks[index + 1];
      if (!first || !second) {
        return false;
      }
      view.paste(
        view.state.doc.slice(
          first.pos + 1,
          second.pos + 1 + second.node.content.size,
        ),
      );
      return undefined;
    },
  },
  {
    id: "host:cut",
    placements: ["word", "paragraph", "cross-paragraph", "document"],
    run: ({ view }) => {
      if (view.state.selection.empty) {
        return false;
      }
      if (view.authority === "canonical") return view.cut();
      if (!deleteSelectionAsSuggestion(view.state, view.dispatch)) {
        view.dispatch(view.state.tr.deleteSelection());
      }
      return true;
    },
  },
  {
    id: "host:addComment",
    suggesting: "direct",
    placements: RANGE,
    run: ({ view, base }) => {
      if (view.authority === "canonical") return view.addComment("A note.");
      const id = nextCommentId(base, view.state.doc);
      const applied = view.execute(addCommentMark(id));
      if (applied) {
        const comment: Comment = {
          id,
          author: "Conformance",
          date: "2026-01-01T00:00:00Z",
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "A note." }] },
              ],
            },
          ],
        };
        base.package.document.comments = [
          ...(base.package.document.comments ?? []),
          comment,
        ];
      }
      return applied;
    },
  },
  {
    id: "host:acceptChange",
    suggesting: "direct",
    placements: ["paragraph"],
    run: ({ view }) =>
      view.authority === "canonical"
        ? view.resolveSelection("accept")
        : view.execute(
            acceptChange(view.state.selection.from, view.state.selection.to),
          ),
  },
  {
    id: "host:rejectChange",
    suggesting: "direct",
    placements: ["paragraph"],
    run: ({ view }) =>
      view.authority === "canonical"
        ? view.resolveSelection("reject")
        : view.execute(
            rejectChange(view.state.selection.from, view.state.selection.to),
          ),
  },
  {
    id: "host:acceptAllChanges",
    suggesting: "direct",
    placements: CARET,
    run: ({ view }) =>
      view.authority === "canonical"
        ? view.resolve("accept")
        : view.execute(acceptAllChanges()),
  },
  {
    id: "host:rejectAllChanges",
    suggesting: "direct",
    placements: CARET,
    run: ({ view }) =>
      view.authority === "canonical"
        ? view.resolve("reject")
        : view.execute(rejectAllChanges()),
  },
  {
    id: "host:insertPageBreak",
    placements: CARET,
    run: ({ view }) => view.execute(insertPageBreak),
  },
  {
    id: "host:clearFormatting",
    placements: ["paragraph"],
    run: ({ view }) => view.execute(clearFormatting),
  },
];

export const CONFORMANCE_OPERATIONS: readonly ConformanceOperation[] = [
  ...Object.values(REGISTRY_COMMAND_OPERATIONS).flatMap((entry) =>
    Array.isArray(entry) ? entry : [],
  ),
  ...Object.values(KEY_BINDING_OPERATIONS).flatMap((entry) =>
    Array.isArray(entry) ? entry : [],
  ),
  ...EXTRA_OPERATIONS,
];

// ============================================================================
// CASES
// ============================================================================

export type ViolationKind =
  | "threw"
  | "invalid-model"
  | "table-grid"
  | "readback-blocks"
  | "readback-painted"
  | "readback-markdown"
  | "undo"
  | "redo"
  | "silent-refusal"
  | "reject-mismatch"
  | "accept-mismatch"
  /** Resolving the listed changes left a revision a host cannot reach. */
  | "resolve-pending"
  /** The change list a host reads misses a revision the model holds. */
  | "unlisted-revision";

export type Violation = {
  kind: ViolationKind;
  mode: EditorMode;
  detail: string;
};

type LoadedShape = {
  base: Document;
};

const loadedShapes = new Map<string, Promise<LoadedShape>>();

export const loadShape = (shape: DocumentShape): Promise<LoadedShape> => {
  let pending = loadedShapes.get(shape.id);
  if (!pending) {
    pending = (async () => {
      const base = await parseShapeDocument(await shape.build());
      return { base };
    })();
    loadedShapes.set(shape.id, pending);
  }
  return pending;
};

/** A base the host may add records to without touching the shared parse. */
const caseBase = (base: Document): Document => ({
  ...base,
  package: {
    ...base.package,
    document: {
      ...base.package.document,
      ...(base.package.document.comments
        ? { comments: [...base.package.document.comments] }
        : {}),
    },
  },
});

export type HarnessAuthority = "canonical" | "prosemirror";

type ModeRun = {
  authority: HarnessAuthority;
  beforeModel: Document;
  historyViolations: Violation[];
  refusals: readonly HarnessRefusal[];
  mode: EditorMode;
  before: EditorState;
  after: EditorState;
  base: Document;
  status: "refused" | "unchanged" | "changed" | "threw";
  error?: unknown;
};

type RefusalCaseObservation =
  "executed" | "activationRefused" | "selectionUnavailable";
type CanonicalCaseContract = {
  authority: "canonical";
  refusalCases: ReadonlyMap<string, readonly HarnessRefusalRow[]>;
  observeRefusalCase?: (
    id: string,
    observation: RefusalCaseObservation,
  ) => void;
};
type CaseAuthority = CanonicalCaseContract | { authority: "prosemirror" };
type RunModeOptions = {
  loaded: LoadedShape;
  shape: DocumentShape;
  operation: ConformanceOperation;
  placement: SelectionPlacement;
  mode: EditorMode;
} & CaseAuthority;
const runMode = (options: RunModeOptions): ModeRun | null => {
  if (options.authority === "canonical") return runCanonicalMode(options);
  const { loaded, shape, operation, placement, mode, authority } = options;
  const before = placeSelection(
    createHarnessState(loaded.base, mode),
    shape.focus,
    placement,
  );
  if (!before) {
    return null;
  }
  const base = caseBase(loaded.base);
  const view = new HeadlessEditorView(before);
  let verdict: boolean | undefined;
  try {
    verdict = operation.run({ view, base, focus: shape.focus });
  } catch (error) {
    return {
      authority,
      beforeModel: loaded.base,
      historyViolations: [],
      refusals: [],
      mode,
      before,
      after: view.state,
      base,
      status: "threw",
      error,
    };
  }
  if (!view.state.doc.eq(before.doc)) {
    return {
      authority,
      beforeModel: loaded.base,
      historyViolations: [],
      refusals: [],
      mode,
      before,
      after: view.state,
      base,
      status: "changed",
    };
  }
  return {
    authority,
    beforeModel: loaded.base,
    historyViolations: [],
    refusals: [],
    mode,
    before,
    after: view.state,
    base,
    status: verdict === false ? "refused" : "unchanged",
  };
};

type RunCanonicalModeOptions = {
  loaded: LoadedShape;
  shape: DocumentShape;
  operation: ConformanceOperation;
  placement: SelectionPlacement;
  mode: EditorMode;
  refusalCases: ReadonlyMap<string, readonly HarnessRefusalRow[]>;
  observeRefusalCase?: (
    id: string,
    observation: RefusalCaseObservation,
  ) => void;
};
const runCanonicalMode = ({
  loaded,
  shape,
  operation,
  placement,
  mode,
  refusalCases,
  observeRefusalCase,
}: RunCanonicalModeOptions): ModeRun | null => {
  const refusalId = canonicalRefusalCaseId({
    shape: shape.id,
    operation: operation.id,
    placement,
    mode,
  });
  const expectedRows =
    refusalCases.get(refusalId) ??
    panic(`Undeclared canonical refusal case: ${refusalId}`);
  const created = createCanonicalHarnessCase(caseBase(loaded.base), mode);
  if (created.type === "activationRefused") {
    if (
      !expectedRows.some(
        ({ gap, message }) =>
          gap === created.refusal.gap && message === created.refusal.message,
      )
    )
      panic(`Undeclared activation refusal: ${refusalId}`);
    observeRefusalCase?.(refusalId, "activationRefused");
    const state = PMEditorState.create({ doc: toProseDoc(loaded.base) });
    return {
      authority: "canonical",
      beforeModel: loaded.base,
      historyViolations: [],
      refusals: [created.refusal],
      mode,
      before: state,
      after: state,
      base: loaded.base,
      status: "refused",
    };
  }
  const driver = created.driver;
  try {
    const placed = placeSelection(driver.state, shape.focus, placement);
    if (!placed) {
      observeRefusalCase?.(refusalId, "selectionUnavailable");
      return null;
    }
    driver.dispatch(driver.state.tr.setSelection(placed.selection));
    driver.expectRefusals(expectedRows);
    const before = driver.state;
    const beforeModel = driver.snapshot();
    const historyViolations: Violation[] = [];
    const expectedChange = expectsCanonicalDocumentChange(operation, before);
    let verdict: boolean | undefined;
    try {
      observeRefusalCase?.(refusalId, "executed");
      verdict = operation.run({
        view: driver,
        base: caseBase(beforeModel),
        focus: shape.focus,
      });
    } catch (error) {
      return {
        authority: "canonical",
        beforeModel,
        historyViolations,
        refusals: driver.refusals,
        mode,
        before,
        after: driver.state,
        base: driver.snapshot(),
        status: "threw",
        error,
      };
    }
    const after = driver.state;
    const base = driver.snapshot();
    const changed =
      !after.doc.eq(before.doc) || !isDeepStrictEqual(base, beforeModel);
    if (
      expectedChange &&
      !changed &&
      !driver.refusals.some(({ expectation }) => expectation === "declared")
    )
      historyViolations.push({
        kind: "silent-refusal",
        mode,
        detail:
          "A text mark toggle over selected text changed nothing without a declared refusal.",
      });
    const refusalProblems = harnessRefusalProblems({
      rows: driver.refusalRows,
      refusals: driver.refusals,
    });
    if (refusalProblems.length > 0)
      historyViolations.push({
        kind: "silent-refusal",
        mode,
        detail: refusalProblems.join("; "),
      });
    if (!changed && driver.refusals.length > 0) {
      assertExactModel(base, beforeModel);
      if (!after.selection.eq(before.selection) || driver.history.canUndo())
        historyViolations.push({
          kind: "undo",
          mode,
          detail: "A refused canonical operation changed selection or journal.",
        });
    }
    if (changed) {
      try {
        for (let step = 0; step < 50 && driver.history.canUndo(); step++) {
          if (!driver.history.undo())
            panic("Canonical conformance history refused an available entry.");
        }
        assertExactModel(driver.snapshot(), beforeModel);
        if (
          !driver.state.doc.eq(before.doc) ||
          !driver.state.selection.eq(before.selection)
        )
          historyViolations.push({
            kind: "undo",
            mode,
            detail: "Canonical undo lost the authored projection or selection.",
          });
        for (let step = 0; step < 50 && driver.history.canRedo(); step++) {
          if (!driver.history.redo())
            panic("Canonical conformance history refused an available entry.");
        }
        assertExactModel(driver.snapshot(), base);
        if (
          !driver.state.doc.eq(after.doc) ||
          !driver.state.selection.eq(after.selection)
        )
          historyViolations.push({
            kind: "redo",
            mode,
            detail: "Canonical redo lost the authored projection or selection.",
          });
      } catch (error) {
        historyViolations.push({
          kind: "undo",
          mode,
          detail: errorText(error),
        });
      }
    }
    let status: ModeRun["status"] = "unchanged";
    if (changed) status = "changed";
    else if (verdict === false || driver.refusals.length > 0)
      status = "refused";
    return {
      authority: "canonical",
      beforeModel,
      historyViolations,
      refusals: driver.refusals,
      mode,
      before,
      after,
      base,
      status,
    };
  } finally {
    driver.dispose();
  }
};

const errorText = (error: unknown): string =>
  error instanceof Error ? `${error.name}: ${error.message}` : String(error);

const firstDifference = (left: string, right: string): string => {
  let index = 0;
  while (index < left.length && left[index] === right[index]) {
    index += 1;
  }
  const from = Math.max(0, index - 60);
  return `…${left.slice(from, index + 80)}… ≠ …${right.slice(from, index + 80)}…`;
};

const blockLabel = (block: Record<string, unknown> | undefined): string =>
  JSON.stringify(String(block?.["text"] ?? "").slice(0, 32));

/** The first block that differs, and the fields it differs in. */
const compareSummaries = (
  expected: ContentSummary,
  actual: ContentSummary,
): string | null => {
  if (JSON.stringify(expected) === JSON.stringify(actual)) {
    return null;
  }
  const count = Math.max(expected.length, actual.length);
  for (let index = 0; index < count; index += 1) {
    const left = expected[index];
    const right = actual[index];
    if (JSON.stringify(left) === JSON.stringify(right)) {
      continue;
    }
    if (!left || !right) {
      return `block count ${expected.length} ≠ ${actual.length} (first unmatched ${blockLabel(left ?? right)})`;
    }
    const fields = [...new Set([...Object.keys(left), ...Object.keys(right)])]
      .filter(
        (field) => JSON.stringify(left[field]) !== JSON.stringify(right[field]),
      )
      .map(
        (field) =>
          `${field}: ${JSON.stringify(left[field]) ?? "∅"} ≠ ${JSON.stringify(right[field]) ?? "∅"}`,
      );
    return `block ${index} ${blockLabel(left)}: ${fields.join("; ")}`;
  }
  return null;
};

/**
 * Markdown with the values a save legitimately renumbers taken out: revision
 * ids (normalized package-wide on save), revision dates, and the paragraph id
 * an image's virtual path is named after.
 */
const normalizeMarkdown = (markdown: string): string =>
  markdown
    .replaceAll(/ id="\d+"/gu, ' id="#"')
    .replaceAll(/ date="[^"]*"/gu, ' date="#"')
    .replaceAll(/\.\/images\/[0-9A-F]{8}-img/gu, "./images/#-img")
    .replaceAll(/#_Toc\d+/gu, "#_Toc#")
    // One revision the save wrote as several wrappers (around a hyperlink, say).
    .replaceAll(/<\/(ins|del)><\1 author="[^"]*" date="#" id="#">/gu, "");

const compareText = (expected: string, actual: string): string | null => {
  const left = normalizeMarkdown(expected);
  const right = normalizeMarkdown(actual);
  return left === right
    ? null
    : firstDifference(JSON.stringify(left), JSON.stringify(right));
};

/** Where two documents first differ, named by node type and the attributes or marks that differ. */
const describeDocDifference = (expected: PMNode, actual: PMNode): string => {
  const position = expected.content.findDiffStart(actual.content);
  if (position === null) {
    return "document attributes differ";
  }
  const left = expected.resolve(Math.min(position, expected.content.size));
  const right = actual.resolve(Math.min(position, actual.content.size));
  const leftNode = left.nodeAfter ?? left.parent;
  const rightNode = right.nodeAfter ?? right.parent;
  if (leftNode.type !== rightNode.type) {
    return `at ${position}: ${leftNode.type.name} ≠ ${rightNode.type.name}`;
  }
  const attrs = [
    ...new Set([
      ...Object.keys(leftNode.attrs),
      ...Object.keys(rightNode.attrs),
    ]),
  ]
    .filter(
      (key) =>
        JSON.stringify(leftNode.attrs[key]) !==
        JSON.stringify(rightNode.attrs[key]),
    )
    .map(
      (key) =>
        `${key}: ${JSON.stringify(leftNode.attrs[key])?.slice(0, 120)} ≠ ${JSON.stringify(rightNode.attrs[key])?.slice(0, 120)}`,
    );
  const marks = (node: PMNode) =>
    node.marks.map((mark) => mark.type.name).join(",");
  const markDifference =
    marks(leftNode) === marks(rightNode)
      ? []
      : [`marks: ${marks(leftNode)} ≠ ${marks(rightNode)}`];
  const text =
    leftNode.textContent === rightNode.textContent
      ? []
      : [
          `text: ${JSON.stringify(leftNode.textContent.slice(0, 40))} ≠ ${JSON.stringify(rightNode.textContent.slice(0, 40))}`,
        ];
  return `at ${position} (${leftNode.type.name}): ${[...attrs, ...markDifference, ...text].join("; ") || "content differs"}`;
};

/** One step of `command` (undo or redo), or null when it has nothing to do. */
const historyStep = (
  state: EditorState,
  command: typeof undo,
): EditorState | null => {
  let next: EditorState | null = null;
  command(state, (tr) => {
    next = state.apply(tr);
  });
  return next;
};

/** Apply `command` (undo or redo) until it has nothing left to do. */
const exhaustHistory = (
  state: EditorState,
  command: typeof undo,
): EditorState => {
  let current = state;
  for (let step = 0; step < 50; step += 1) {
    const next = historyStep(current, command);
    if (!next) {
      break;
    }
    current = next;
  }
  return current;
};

type Observation = { summary: ContentSummary; markdown: string };

type ResolvedSnapshotOptions = {
  run: ModeRun;
  phase: "before" | "after";
  decision: "accept" | "reject";
  /** Resolve the saved file reopened, rather than the session's own model. */
  reopen?: boolean;
  /** Where a resolution that strands a revision is recorded. */
  violations: Violation[];
};
/**
 * The run resolved the way a host resolves it: by the ids its change list
 * shows. A canonical resolution that leaves a revision pending which
 * resolving every id would resolve is a violation of its own.
 */
const resolvedSnapshot = async ({
  run,
  phase,
  decision,
  reopen = false,
  violations,
}: ResolvedSnapshotOptions) => {
  const state = phase === "before" ? run.before : run.after;
  const model = phase === "before" ? run.beforeModel : run.base;
  if (run.authority === "prosemirror")
    return [
      resolveAllChanges(state, decision),
      run.base,
      run.authority,
    ] as const;
  const resolved = reopen
    ? await resolveReopenedCanonicalHarnessDocument(model, decision)
    : resolveCanonicalHarnessDocument(model, decision);
  if (resolved.stranded.length > 0)
    violations.push({
      kind: "resolve-pending",
      mode: run.mode,
      detail: `${reopen ? "after reopen: " : ""}${decision} ${phase}: the listed changes ${JSON.stringify(resolved.listed)} left revisions ${JSON.stringify(resolved.stranded)} pending`,
    });
  return [resolved.state, resolved.model, run.authority] as const;
};

const observe = (
  state: EditorState,
  base: Document,
  authority: HarnessAuthority = "prosemirror",
): Observation => ({
  summary: summarizeState(state),
  markdown: modelMarkdown(
    authority === "canonical"
      ? base
      : fromProseDoc(state.doc, base, {
          stylesheetSource: { type: "package" },
        }),
  ),
});

const saveRunState = (
  state: EditorState,
  base: Document,
  authority: HarnessAuthority,
) => {
  if (authority === "prosemirror") return saveHarnessState(state, base);
  assertValidFolioDocumentModel(
    base,
    "Canonical conformance snapshot is invalid",
  );
  return saveCanonicalHarnessDocument(base);
};

const observeReopened = async (
  state: EditorState,
  base: Document,
  authority: HarnessAuthority = "prosemirror",
): Promise<Observation> => {
  const { bytes } = await saveRunState(state, base, authority);
  const reopened = await readBack(bytes);
  return { summary: reopened.summary, markdown: reopened.markdown };
};

const compareObservations = (
  expected: Observation,
  actual: Observation,
): string | null =>
  compareSummaries(expected.summary, actual.summary) ??
  compareText(expected.markdown, actual.markdown);

/**
 * Every table whose cells no longer tile its grid: a merge left longer than
 * the table, or a row the table fixer had to pad. Such a table saves as
 * `w:vMerge` runs and grid columns its source never had.
 */
const tableGridIssues = (doc: PMNode): string[] => {
  const issues: string[] = [];
  doc.descendants((node, pos) => {
    if (node.type.spec["tableRole"] !== "table") {
      return true;
    }
    const map = TableMap.get(node);
    const columnWidths: unknown = node.attrs["columnWidths"];
    if (map.problems && map.problems.length > 0) {
      issues.push(`table at ${pos}: ${JSON.stringify(map.problems)}`);
    } else if (
      Array.isArray(columnWidths) &&
      columnWidths.length !== map.width
    ) {
      issues.push(
        `table at ${pos}: ${map.width} cell columns over a ${columnWidths.length}-column grid`,
      );
    }
    return true;
  });
  return issues;
};

/** Checks (a)–(d) for one mode's changed state. */
const checkChangedState = async (
  run: ModeRun,
  violations: Violation[],
): Promise<void> => {
  const { mode, after, before, base } = run;
  const gridIssues = tableGridIssues(after.doc);
  if (gridIssues.length > 0 && tableGridIssues(before.doc).length === 0) {
    violations.push({
      kind: "table-grid",
      mode,
      detail: gridIssues.join("; "),
    });
  }
  if (run.authority === "canonical") {
    const unlisted = listedChangeCoverageProblem(base, after.doc);
    if (unlisted)
      violations.push({ kind: "unlisted-revision", mode, detail: unlisted });
  }
  let saved: Awaited<ReturnType<typeof saveHarnessState>> | null = null;
  try {
    saved = await saveRunState(after, base, run.authority);
  } catch (error) {
    violations.push({ kind: "invalid-model", mode, detail: errorText(error) });
  }
  if (saved) {
    try {
      const back = await readBack(saved.bytes);
      const blocks = compareSummaries(summarizeState(after), back.summary);
      if (blocks) {
        violations.push({ kind: "readback-blocks", mode, detail: blocks });
      }
      const painted = compareSummaries(
        summarizeEffectiveParagraphs(after),
        back.effective,
      );
      if (painted) {
        violations.push({ kind: "readback-painted", mode, detail: painted });
      }
      const markdown = compareText(modelMarkdown(saved.model), back.markdown);
      if (markdown) {
        violations.push({ kind: "readback-markdown", mode, detail: markdown });
      }
    } catch (error) {
      violations.push({
        kind: "readback-blocks",
        mode,
        detail: `reopen threw ${errorText(error)}`,
      });
    }
  }

  if (run.authority === "canonical") return;
  try {
    const undone = exhaustHistory(after, undo);
    if (!undone.doc.eq(before.doc)) {
      violations.push({
        kind: "undo",
        mode,
        detail:
          compareSummaries(summarizeState(before), summarizeState(undone)) ??
          describeDocDifference(before.doc, undone.doc),
      });
    } else {
      const redone = exhaustHistory(undone, redo);
      if (!redone.doc.eq(after.doc)) {
        violations.push({
          kind: "redo",
          mode,
          detail:
            compareSummaries(summarizeState(after), summarizeState(redone)) ??
            describeDocDifference(after.doc, redone.doc),
        });
      }
    }
  } catch (error) {
    violations.push({
      kind: "undo",
      mode,
      detail: `undo threw ${errorText(error)}`,
    });
  }
};

export type CaseResult = {
  /** Outcome per mode; absent when the placement has no meaning in this shape. */
  runs: Partial<Record<EditorMode, ModeRun["status"]>>;
  violations: Violation[];
  cellSelection: boolean;
  authority: HarnessAuthority;
  refusals: readonly HarnessRefusal[];
};

type ConformanceCaseOptions = {
  shape: DocumentShape;
  operation: ConformanceOperation;
  placement: SelectionPlacement;
};

/** The standing lane always drives the canonical owner. */
export const runConformanceCase = (
  options: ConformanceCaseOptions & Omit<CanonicalCaseContract, "authority">,
) => runCaseWithAuthority({ ...options, authority: "canonical" });

/** Explicit replay for legacy plugin regressions and pinned known failures. */
export const runLegacyConformanceCase = (options: ConformanceCaseOptions) =>
  runCaseWithAuthority({ ...options, authority: "prosemirror" });

type RunCaseWithAuthorityOptions = ConformanceCaseOptions & CaseAuthority;
const runCaseWithAuthority = async (
  options: RunCaseWithAuthorityOptions,
): Promise<CaseResult | null> => {
  const { shape, operation, authority } = options;
  const loaded = await loadShape(shape);
  const runs: Partial<Record<EditorMode, ModeRun>> = {};
  for (const mode of EDITOR_MODES) {
    const run = runMode({ ...options, loaded, mode });
    if (!run) continue;
    runs[mode] = run;
  }
  const violations: Violation[] = Object.values(runs).flatMap(
    (run) => run.historyViolations,
  );
  const editing = runs.editing;
  const suggesting = runs.suggesting;
  if (!editing || !suggesting) {
    return null;
  }
  const cellSelection = editing.before.selection instanceof CellSelection;

  for (const run of [editing, suggesting]) {
    if (run.status === "threw") {
      violations.push({
        kind: "threw",
        mode: run.mode,
        detail: errorText(run.error),
      });
    } else if (run.status === "changed") {
      // oxlint-disable-next-line no-await-in-loop -- modes are checked one after the other
      await checkChangedState(run, violations);
    }
  }

  // A refusal is `false`; an operation that reports nothing (typing, paste, a
  // claimed key) and leaves the document as it was is refusing just as silently.
  if (
    editing.status === "changed" &&
    (suggesting.status === "refused" || suggesting.status === "unchanged") &&
    !suggesting.refusals.some(({ expectation }) => expectation === "declared")
  ) {
    violations.push({
      kind: "silent-refusal",
      mode: "suggesting",
      detail: `applies in editing mode but ${suggesting.status === "refused" ? "is refused" : "changes nothing"} in suggesting mode, without a reason`,
    });
  }

  if (suggesting.status === "changed") {
    try {
      const rejectedOriginal = observe(
        ...(await resolvedSnapshot({
          run: suggesting,
          phase: "before",
          decision: "reject",
          violations,
        })),
      );
      const rejected = observe(
        ...(await resolvedSnapshot({
          run: suggesting,
          phase: "after",
          decision: "reject",
          violations,
        })),
      );
      const rejectDifference = compareObservations(rejectedOriginal, rejected);
      if (rejectDifference && operation.suggesting !== "direct") {
        violations.push({
          kind: "reject-mismatch",
          mode: "suggesting",
          detail: rejectDifference,
        });
      }
      if (editing.status === "changed") {
        const acceptedEditing = observe(
          ...(await resolvedSnapshot({
            run: editing,
            phase: "after",
            decision: "accept",
            violations,
          })),
        );
        const accepted = observe(
          ...(await resolvedSnapshot({
            run: suggesting,
            phase: "after",
            decision: "accept",
            violations,
          })),
        );
        const acceptDifference = compareObservations(acceptedEditing, accepted);
        if (acceptDifference) {
          violations.push({
            kind: "accept-mismatch",
            mode: "suggesting",
            detail: acceptDifference,
          });
        }
      }
      if (operation.suggesting !== "direct") {
        const reopenedOriginal = await observeReopened(
          ...(await resolvedSnapshot({
            run: suggesting,
            phase: "before",
            decision: "reject",
            reopen: true,
            violations,
          })),
        );
        const reopenedRejected = await observeReopened(
          ...(await resolvedSnapshot({
            run: suggesting,
            phase: "after",
            decision: "reject",
            reopen: true,
            violations,
          })),
        );
        const reopenedRejectDifference = compareObservations(
          reopenedOriginal,
          reopenedRejected,
        );
        if (reopenedRejectDifference && !rejectDifference) {
          violations.push({
            kind: "reject-mismatch",
            mode: "suggesting",
            detail: `after reopen: ${reopenedRejectDifference}`,
          });
        }
        if (editing.status === "changed") {
          const reopenedEditing = await observeReopened(
            ...(await resolvedSnapshot({
              run: editing,
              phase: "after",
              decision: "accept",
              reopen: true,
              violations,
            })),
          );
          const reopenedAccepted = await observeReopened(
            ...(await resolvedSnapshot({
              run: suggesting,
              phase: "after",
              decision: "accept",
              reopen: true,
              violations,
            })),
          );
          const reopenedAcceptDifference = compareObservations(
            reopenedEditing,
            reopenedAccepted,
          );
          if (reopenedAcceptDifference) {
            violations.push({
              kind: "accept-mismatch",
              mode: "suggesting",
              detail: `after reopen: ${reopenedAcceptDifference}`,
            });
          }
        }
      }
    } catch (error) {
      violations.push({
        kind: "reject-mismatch",
        mode: "suggesting",
        detail: `resolving changes threw ${errorText(error)}`,
      });
    }
  }

  return {
    runs: { editing: editing.status, suggesting: suggesting.status },
    violations,
    cellSelection,
    authority,
    refusals: [editing, suggesting].flatMap((run) => run.refusals),
  };
};

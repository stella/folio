import type { Node as PMNode } from "prosemirror-model";
import type { Command, EditorState } from "prosemirror-state";

import type {
  FormattingPatch,
  ParagraphPropsPatch,
  RunPropsPatch,
  TableBlockIntentOperation,
  TableIntentOperation,
  TableRowIntentOperation,
} from "@stll/docx-core/ops";

import type { SetContentControlValueInput } from "../content-controls";
import type {
  BlockContent,
  ColorValue,
  EmphasisMark,
  Image,
  ListLevel,
  PreservedMarkup,
  ShadingProperties,
  TextEffect,
  UnderlineStyle,
} from "../types/document";
import type {
  TableCellFormatting,
  TableFormatting,
  TableRowFormatting,
} from "../types/formatting";
import { canonicalSelectionRanges } from "./canonicalSelectionRange";
import type { TableStyleCommand } from "./extensions/types";

/** One table, row or cell, addressed by a position inside its first paragraph. */
export type CanonicalTableFormatTarget =
  | { scope: "table"; at: number; patch: FormattingPatch<TableFormatting> }
  | { scope: "row"; at: number; patch: FormattingPatch<TableRowFormatting> }
  | { scope: "cell"; at: number; patch: FormattingPatch<TableCellFormatting> };

type WithoutTableTarget<Operation> = Operation extends unknown
  ? Omit<Operation, "story" | "blockId">
  : never;

/**
 * A change to a table's columns, cells or grid. The session addresses the
 * table through a paragraph of its own; the engine derives fresh ids.
 */
export type CanonicalTableEdit = WithoutTableTarget<
  Exclude<
    TableIntentOperation,
    { type: "setCellProps" | "setRowProps" | "setTableProps" }
  >
>;

/** Levels are ordered from zero. The host chooses each paragraph's level. */
export type ListPreset = {
  levels: readonly Pick<
    ListLevel,
    | "numFmt"
    | "lvlText"
    | "start"
    | "suffix"
    | "lvlJc"
    | "pPr"
    | "rPr"
    | "lvlRestart"
    | "isLgl"
  >[];
  items: readonly { paraId: string; ilvl: number }[];
};

/** Command meaning before canonical positions are resolved by the session. */
export type CanonicalCommandIntent =
  /** The command changes the selection alone and runs as it is. */
  | { type: "selection" }
  | { type: "clearTableCellBordersAndFills"; at: number | undefined }
  | {
      type: "formatTable";
      preset?: TableStyleCommand;
      targets: readonly CanonicalTableFormatTarget[];
    }
  | { type: "editTable"; at: number; edit: CanonicalTableEdit }
  | {
      type: "editTableBlock";
      at: number;
      edit: WithoutTableTarget<TableBlockIntentOperation>;
    }
  | {
      type: "editTableRow";
      at: number;
      edit: WithoutTableTarget<TableRowIntentOperation>;
    }
  | { type: "generateTOC"; at: number; title: string }
  | {
      type: "setHyperlink";
      from: number;
      to: number;
      href: string;
      tooltip?: string;
    }
  | {
      type: "removeHyperlink";
      from: number;
      to: number;
      hyperlinkStyleId?: string;
    }
  | {
      type: "insertHyperlink";
      from: number;
      to: number;
      text: string;
      href: string;
      tooltip?: string;
    }
  | { type: "formatRun"; from: number; to: number; patch: RunPropsPatch }
  | { type: "formatParagraph"; at: number; patch: ParagraphPropsPatch }
  | { type: "setListPreset"; preset: ListPreset }
  | { type: "toggleList"; kind: "bullet" | "decimal" }
  | {
      type: "changeListLevel";
      direction: "increase" | "decrease";
      /** The paragraphs to change, by position; the selection's when absent. */
      paragraphs?: readonly number[];
    }
  | { type: "removeList" }
  | { type: "restartNumbering"; start?: number }
  | { type: "continueNumbering" }
  | {
      type: "setSectionBreak";
      breakType:
        "nextPage" | "nextColumn" | "continuous" | "evenPage" | "oddPage";
    }
  | { type: "removeSectionBreak" }
  | {
      type: "insertNote";
      at: number;
      kind: "footnote" | "endnote";
      id: number;
      content: BlockContent[];
    }
  | {
      type: "deleteNote";
      from: number;
      kind: "footnote" | "endnote";
      id: number;
    }
  | {
      type: "insertBreak";
      from: number;
      to: number;
      breakType: "page" | "textWrapping";
    }
  | {
      /** A typed control's value: the block control whose open token is at `at`. */
      type: "setContentControlValue";
      at: number;
      input: SetContentControlValueInput;
    }
  | {
      /** A drawing's image: the drawing whose node is at `at`. */
      type: "setDrawing";
      at: number;
      image: Image;
    }
  | { type: "replaceText"; from: number; to: number; text: string };

type CanonicalCommandDescriptor = (
  state: EditorState,
) => readonly CanonicalCommandIntent[] | undefined;
const descriptors = new WeakMap<Command, CanonicalCommandDescriptor>();

/** Registration leaves execution and side-effect-free command probes unchanged. */
export const withCanonicalCommand = (
  command: Command,
  descriptor: CanonicalCommandDescriptor,
): Command => {
  descriptors.set(command, descriptor);
  return command;
};

/** A history command's direction through a canonical session's journal. */
export type CanonicalHistoryDirection = "undo" | "redo";
const historyCommands = new WeakMap<Command, CanonicalHistoryDirection>();

/**
 * Register an undo or redo command: on a canonical session it steps the
 * session's own journal, as the undo keys do, instead of running on the view.
 * Registration leaves execution on a default session unchanged.
 */
export const withCanonicalHistory = (
  command: Command,
  direction: CanonicalHistoryDirection,
): Command => {
  historyCommands.set(command, direction);
  return command;
};

export const getCanonicalHistoryDirection = (
  command: Command,
): CanonicalHistoryDirection | undefined => historyCommands.get(command);

export const getCanonicalCommandIntents = (
  command: Command,
  state: EditorState,
): readonly CanonicalCommandIntent[] | undefined =>
  descriptors.get(command)?.(state);

export const canonicalRunFormatting = (
  state: EditorState,
  patch: RunPropsPatch,
): {
  type: "formatRun";
  from: number;
  to: number;
  patch: FormattingPatch<{
    bold?: boolean | undefined;
    boldCs?: boolean | undefined;
    italic?: boolean | undefined;
    italicCs?: boolean | undefined;
    underline?:
      | {
          style: UnderlineStyle;
          color?: ColorValue;
        }
      | undefined;
    strike?: boolean | undefined;
    doubleStrike?: boolean | undefined;
    vertAlign?: "baseline" | "superscript" | "subscript" | undefined;
    smallCaps?: boolean | undefined;
    allCaps?: boolean | undefined;
    hidden?: boolean | undefined;
    noProof?: boolean | undefined;
    color?: ColorValue | undefined;
    highlight?:
      | "black"
      | "blue"
      | "cyan"
      | "darkBlue"
      | "darkCyan"
      | "darkGray"
      | "darkGreen"
      | "darkMagenta"
      | "darkRed"
      | "darkYellow"
      | "green"
      | "lightGray"
      | "magenta"
      | "none"
      | "red"
      | "white"
      | "yellow"
      | undefined;
    shading?: ShadingProperties | undefined;
    fontSize?: number | undefined;
    fontSizeCs?: number | undefined;
    fontFamily?:
      | {
          ascii?: string;
          hAnsi?: string;
          eastAsia?: string;
          cs?: string;
          hint?: "default" | "eastAsia" | "cs";
          asciiTheme?:
            | "majorAscii"
            | "majorHAnsi"
            | "majorEastAsia"
            | "majorBidi"
            | "minorAscii"
            | "minorHAnsi"
            | "minorEastAsia"
            | "minorBidi";
          hAnsiTheme?: string;
          eastAsiaTheme?: string;
          csTheme?: string;
        }
      | undefined;
    language?:
      | {
          val?: string;
          eastAsia?: string;
          bidi?: string;
        }
      | undefined;
    spacing?: number | undefined;
    position?: number | undefined;
    scale?: number | undefined;
    kerning?: number | undefined;
    effect?: TextEffect | undefined;
    emphasisMark?: EmphasisMark | undefined;
    emboss?: boolean | undefined;
    imprint?: boolean | undefined;
    outline?: boolean | undefined;
    shadow?: boolean | undefined;
    rtl?: boolean | undefined;
    cs?: boolean | undefined;
    styleId?: string | undefined;
    preserved?: PreservedMarkup | undefined;
  }>;
}[] =>
  canonicalSelectionRanges(state).map(({ from, to }) => ({
    type: "formatRun" as const,
    from,
    to,
    patch,
  }));

const canonicalParagraphFormatting = (
  state: EditorState,
  patch: ParagraphPropsPatch | ((paragraph: PMNode) => ParagraphPropsPatch),
) => {
  const intents: CanonicalCommandIntent[] = [];
  state.doc.nodesBetween(
    state.selection.from,
    state.selection.to,
    (node, position) => {
      if (node.type.name !== "paragraph") return;
      intents.push({
        type: "formatParagraph",
        at: position + 1,
        patch: typeof patch === "function" ? patch(node) : patch,
      });
    },
  );
  return intents;
};

export const withCanonicalParagraphFormatting = (
  command: Command,
  patch: ParagraphPropsPatch | ((paragraph: PMNode) => ParagraphPropsPatch),
): Command =>
  withCanonicalCommand(command, (state) =>
    canonicalParagraphFormatting(state, patch),
  );

/** Commands that read the selection start apply that same patch across selected paragraphs. */
export const withCanonicalStartParagraphFormatting = (
  command: Command,
  patch: (paragraph: PMNode) => ParagraphPropsPatch,
): Command =>
  withCanonicalCommand(command, (state) => {
    const paragraph = state.selection.$from.parent;
    if (paragraph.type.name !== "paragraph") return [];
    return canonicalParagraphFormatting(state, patch(paragraph));
  });

/** Only the canonical owner can allocate a definition and update its references together. */
export const applyListPreset = (preset: ListPreset): Command =>
  withCanonicalCommand(
    () => false,
    () => [{ type: "setListPreset", preset }],
  );

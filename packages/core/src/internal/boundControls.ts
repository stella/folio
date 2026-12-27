import {
  visitDocxContentSlots,
  visitInlineContentSlots,
  visitInlineContentSlotsInContent,
  visitSlotTextBoxes,
  withInlineContentRewritten,
} from "../docx/paragraphTraversal";
import { preservedSdtChild } from "../docx/sdtProperties";
/**
 * The bound content controls of a document, as a session reads them.
 * `boundControlSave.ts` writes their values, and only a save loads it.
 *
 * The stories read here are those opening fills from the stores: the body,
 * the headers, the footers and the notes, with their text boxes.
 */
import type {
  BlockContent,
  Document,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  Run,
  RunContent,
  SdtProperties,
  Table,
  TableCell,
  TableRow,
} from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import type {
  BoundControlJudgment,
  BoundControlRecord,
} from "./boundControlChanges";

export const DATA_BINDING = "dataBinding";

export type BoundControl = {
  /**
   * What tells the control from every other one of its document: its `w:id`,
   * or for a control without one its place, see {@link signature}.
   */
  key: string;
  /** Whether the key is its `w:id`. */
  hasId: boolean;
  /**
   * What the control states that an edit does not change. The key of one
   * without a `w:id` adds the paragraph it starts in and its place among the
   * controls there that state the same.
   */
  signature: string;
  /** The model records whose change is a change of the control. */
  records: readonly object[];
  /** Each copy of its properties the model holds. */
  properties: readonly [SdtProperties, ...SdtProperties[]];
  /** The `w:dataBinding` element as the control keeps it. */
  binding: string;
  content:
    | { type: "inline"; items: InlineSdt["content"] }
    | { type: "block"; blocks: BlockContent[] };
  /** The paragraphs a change to its text rewrites. */
  paragraphs: readonly Paragraph[];
  /**
   * Whether a save writes its value: a plain text control, not around a table
   * row or several cells.
   */
  access: "written" | "unsupported";
  /**
   * The pending tracked change around the whole control, if any: of the text it
   * is in, or of a table row or cell. With changes shown as made, one in a
   * deletion is gone.
   */
  suggestion?: ControlSuggestion;
};

type ControlSuggestion = "insertion" | "deletion";

type StructuralChange = NonNullable<(TableRow | TableCell)["structuralChange"]>;

/**
 * What each tracked change makes of what it holds. A merge of cells
 * (`w:cellMerge`) neither adds nor removes their content.
 */
const SUGGESTIONS: Partial<
  Record<ParagraphContent["type"] | StructuralChange["type"], ControlSuggestion>
> = {
  insertion: "insertion",
  moveTo: "insertion",
  tableRowInsertion: "insertion",
  tableCellInsertion: "insertion",
  deletion: "deletion",
  moveFrom: "deletion",
  tableRowDeletion: "deletion",
  tableCellDeletion: "deletion",
};

/** What each tracked change makes of the paragraph break it marks. */
const BREAK_SUGGESTIONS = {
  ins: "insertion",
  moveTo: "insertion",
  del: "deletion",
  moveFrom: "deletion",
} as const satisfies Record<
  NonNullable<Paragraph["pPrMark"]>["kind"],
  ControlSuggestion
>;

/** The change around something, given those around it: a deletion wins. */
const suggestionOf = (
  around: ControlSuggestion | undefined,
  type: keyof typeof SUGGESTIONS | undefined,
): ControlSuggestion | undefined =>
  around === "deletion" ? around : ((type && SUGGESTIONS[type]) ?? around);

type FoundControl = Pick<
  BoundControl,
  "properties" | "records" | "content" | "suggestion"
> & { type: "inline" | "block" | "cell" | "row" };

/** A control of a kind that repeats what it holds binds to no one value. */
const REPEATING_KINDS = ["repeatingSection", "repeatingSectionItem"];

type TableControl = {
  type: "cell" | "row";
  properties: [SdtProperties, ...SdtProperties[]];
  records: object[];
  content: { type: "block"; blocks: BlockContent[] };
};

/**
 * The bound controls around a table's rows or a row's cells. Neighbours that
 * state the same control are inside one, as the serializer writes them.
 */
const controlsAround = <Item extends TableRow | TableCell>(
  type: TableControl["type"],
  items: readonly Item[],
  blocksOf: (item: Item) => BlockContent[],
): TableControl[] => {
  const controls: TableControl[] = [];
  let open = new Map<string, TableControl>();
  for (const item of items) {
    const around = new Map<string, TableControl>();
    for (const properties of item.contentControls ?? []) {
      if (preservedSdtChild(properties.preserved, DATA_BINDING) === undefined)
        continue;
      const name = canonicalJson(properties);
      let control = open.get(name);
      if (control === undefined) {
        control = {
          type,
          properties: [properties],
          records: [],
          content: { type: "block", blocks: [] },
        };
        controls.push(control);
      }
      control.records.push(item);
      for (const block of blocksOf(item)) control.content.blocks.push(block);
      for (const carrier of item.carrierStack ?? [])
        if (
          carrier.type === "sdt" &&
          canonicalJson(carrier.properties) === name
        )
          control.properties.push(carrier.properties);
      around.set(name, control);
    }
    open = around;
  }
  return controls;
};

const tableControls = ({ rows }: Table): TableControl[] => [
  ...controlsAround("row", rows, ({ cells }) =>
    cells.flatMap(({ content }) => content),
  ),
  ...rows.flatMap(({ cells }) =>
    controlsAround("cell", cells, ({ content }) => content),
  ),
];

/** Bound controls of blocks and the text boxes in them, in document order. */
export const boundControlsIn = (blocks: BlockContent[]): BoundControl[] => {
  const controls: BoundControl[] = [];
  const places = new Map<string, number>();
  /** The change around each list of blocks that stands in one. */
  const suggested = new Map<object, ControlSuggestion>();
  const suggest = (held: object, suggestion: ControlSuggestion | undefined) => {
    if (suggestion !== undefined) suggested.set(held, suggestion);
  };
  const add = (
    { type, ...found }: FoundControl,
    paragraphs: readonly Paragraph[],
  ) => {
    const [{ id, tag, sdtType, preserved }] = found.properties;
    const binding = preservedSdtChild(preserved, DATA_BINDING);
    if (
      binding === undefined ||
      REPEATING_KINDS.some(
        (kind) => preservedSdtChild(preserved, kind) !== undefined,
      )
    )
      return;
    const signature = canonicalJson([type, tag, binding]);
    const control = {
      ...found,
      signature,
      hasId: id !== undefined,
      binding,
      paragraphs,
      access:
        sdtType === "plainText" && type !== "row" && found.records.length === 1
          ? ("written" as const)
          : ("unsupported" as const),
    };
    if (id !== undefined) {
      controls.push({ ...control, key: String(id) });
      return;
    }
    const host = `${signature} ${found.suggestion === "deletion" ? "deleted " : ""}${paragraphs.at(0)?.paraId?.toUpperCase() ?? ""}`;
    const place = places.get(host) ?? 0;
    places.set(host, place + 1);
    controls.push({ ...control, key: `${host} ${String(place)}` });
  };
  visitDocxContentSlots({ documentBody: { content: blocks } }, (slot) => {
    if (slot.type !== "block") return;
    const { item } = slot;
    const around = suggested.get(slot.content);
    if (item.type === "paragraph") {
      visitInlineContentSlots(item, (inline) => {
        const { item: held } = inline;
        const suggestion = suggestionOf(
          suggested.get(inline.content) ?? around,
          held.type,
        );
        withInlineContentRewritten(held, (content) => {
          suggest(content, suggestion);
          return content;
        });
        visitSlotTextBoxes(inline, (boxed) => {
          suggest(boxed, suggestion);
        });
        if (held.type !== "inlineSdt") return;
        add(
          {
            type: "inline",
            properties: [held.properties],
            records: [held],
            content: { type: "inline", items: held.content },
            ...(suggestion && { suggestion }),
          },
          [item],
        );
      });
    } else if (item.type === "blockSdt" || item.type === "blockCustomXml") {
      suggest(item.content, around);
      if (item.type === "blockSdt")
        add(
          {
            type: "block",
            properties: [item.properties],
            records: [item],
            content: { type: "block", blocks: item.content },
            ...(around && { suggestion: around }),
          },
          paragraphsOf(item.content),
        );
    } else if (item.type === "table") {
      for (const row of item.rows) {
        const ofRow = suggestionOf(around, row.structuralChange?.type);
        suggest(row, ofRow);
        for (const cell of row.cells) {
          const ofCell = suggestionOf(ofRow, cell.structuralChange?.type);
          suggest(cell, ofCell);
          suggest(cell.content, ofCell);
        }
      }
      for (const control of tableControls(item)) {
        const [suggestion, ...others] = new Set(
          control.records.map((record) => suggested.get(record)),
        );
        add(
          {
            ...control,
            ...(suggestion && others.length === 0 && { suggestion }),
          },
          paragraphsOf(control.content.blocks),
        );
      }
    }
  });
  return controls;
};

/** Whether the control is there with every tracked change shown as made. */
export const isShown = ({ suggestion }: BoundControl): boolean =>
  suggestion !== "deletion";

/** The block lists of the stories opening fills. */
export const boundControlStories = ({
  package: { document, headers, footers, footnotes, endnotes },
}: Document): BlockContent[][] =>
  [
    document,
    ...(headers?.values() ?? []),
    ...(footers?.values() ?? []),
    ...(footnotes ?? []),
    ...(endnotes ?? []),
  ].map(({ content }) => content);

export const paragraphsOf = (blocks: readonly BlockContent[]): Paragraph[] =>
  blocks.flatMap((block): Paragraph[] => {
    switch (block.type) {
      case "paragraph":
        return [block];
      case "table":
        return block.rows.flatMap(({ cells }) =>
          cells.flatMap(({ content }) => paragraphsOf(content)),
        );
      case "blockSdt":
      case "blockCustomXml":
        return paragraphsOf(block.content);
      default:
        return [];
    }
  });

/** The runs a reader sees with every tracked change shown as made. */
const shownRuns = (content: readonly ParagraphContent[]): Run[] =>
  content.flatMap((item): Run[] => {
    switch (item.type) {
      case "run":
        return [item];
      case "hyperlink":
        return shownRuns(item.children);
      case "complexField":
        return item.fieldResult;
      case "insertion":
      case "moveTo":
      case "simpleField":
      case "inlineSdt":
      case "inlineWrapper":
        return shownRuns(item.content);
      default:
        return [];
    }
  });

/** The runs that stand with every tracked change rejected. */
const settledRuns = (content: readonly ParagraphContent[]): Run[] =>
  content.flatMap((item): Run[] => {
    switch (item.type) {
      case "insertion":
      case "moveTo":
        return [];
      case "deletion":
      case "moveFrom":
      case "hyperlink":
      case "simpleField":
      case "inlineSdt":
      case "inlineWrapper":
        return settledRuns(
          item.type === "hyperlink" ? item.children : item.content,
        );
      default:
        return shownRuns([item]);
    }
  });

/** The character a plain value holds for an item of a run that is not text. */
const CHARACTERS: Partial<Record<RunContent["type"], string>> = {
  tab: "\t",
  break: "\n",
  noBreakHyphen: "\u2011",
  softHyphen: "\u00AD",
};

/** What a plain value holds for one item of a run, if anything. */
export const characterOf = (item: RunContent): string | undefined =>
  item.type === "text" ? item.text : CHARACTERS[item.type];

/** The content of each paragraph of a control, or of its part of one. */
export const linesOf = ({
  content,
}: Pick<BoundControl, "content">): ParagraphContent[][] =>
  content.type === "inline"
    ? [content.items]
    : paragraphsOf(content.blocks).map((paragraph) => paragraph.content);

export const shownRunsOf = (control: Pick<BoundControl, "content">): Run[][] =>
  linesOf(control).map(shownRuns);

/** What is suggested of a break: one can be added and then taken out again. */
const suggestionsOfBreak = ({
  kind,
  deletion,
}: NonNullable<Paragraph["pPrMark"]>): ControlSuggestion[] => [
  BREAK_SUGGESTIONS[kind],
  ...(deletion === undefined ? [] : (["deletion"] as const)),
];

/**
 * What tracked changes make of the break after each paragraph of a control.
 * The last break of a list of blocks joins nothing in it, so it has none.
 */
const suggestedBreaksIn = (
  blocks: readonly BlockContent[],
): ControlSuggestion[][] =>
  blocks.flatMap((block, index): ControlSuggestion[][] => {
    switch (block.type) {
      case "paragraph":
        return [
          block.pPrMark !== undefined && blocks[index + 1]?.type === "paragraph"
            ? suggestionsOfBreak(block.pPrMark)
            : [],
        ];
      case "table":
        return block.rows.flatMap(({ cells }) =>
          cells.flatMap(({ content }) => suggestedBreaksIn(content)),
        );
      case "blockSdt":
      case "blockCustomXml":
        return suggestedBreaksIn(block.content);
      default:
        return [];
    }
  });

const suggestedBreaksOf = ({
  content,
}: Pick<BoundControl, "content">): ControlSuggestion[][] =>
  content.type === "inline" ? [] : suggestedBreaksIn(content.blocks);

/** The text of `lines`, without the breaks that `gone` changes suggest. */
const textOfLines = (
  control: Pick<BoundControl, "content">,
  lines: readonly (readonly Run[])[],
  gone: ControlSuggestion,
): string => {
  const breaks = suggestedBreaksOf(control);
  return lines
    .map((runs, index) => {
      const text = runs
        .flatMap(({ content }) => content.map((item) => characterOf(item)))
        .join("");
      return index === lines.length - 1 || breaks[index]?.includes(gone)
        ? text
        : `${text}\n`;
    })
    .join("");
};

/** What a control shows, tracked changes shown as made and a prompt included. */
export const shownTextOf = (control: Pick<BoundControl, "content">): string =>
  textOfLines(control, shownRunsOf(control), "deletion");

/** What a control holds while no one has judged its tracked changes. */
const settledTextOf = (control: Pick<BoundControl, "content">): string =>
  textOfLines(control, linesOf(control).map(settledRuns), "insertion");

/**
 * Whether a control still shows a prompt (`w:showingPlcHdr`). An edit leaves
 * the mark where it was, so it counts only beside the control's own `prompt`.
 */
export const showsPrompt = (
  control: Pick<BoundControl, "content" | "properties">,
  prompt: string | undefined,
): boolean =>
  control.properties[0].showingPlaceholder === true &&
  shownTextOf(control) === prompt;

/** Whether a control holds its prompt while no one has judged its changes. */
export const statesNothing = (
  control: Pick<BoundControl, "content" | "properties">,
  prompt: string | undefined,
): boolean =>
  control.properties[0].showingPlaceholder === true &&
  settledTextOf(control) === prompt;

/**
 * The value a control states: its text with every tracked change rejected. A
 * suggestion is no edit of a value other controls share until it is accepted.
 * A prompt is not a value.
 */
export const boundControlText = (
  control: Pick<BoundControl, "content" | "properties">,
  prompt: string | undefined,
): string => (statesNothing(control, prompt) ? "" : settledTextOf(control));

/** The value a control states, or the one a suggested one stands in for. */
export const statedTextOf = (
  control: Pick<BoundControl, "content" | "properties">,
  { prompt, standing }: BoundControlRecord,
): string => standing ?? boundControlText(control, prompt);

/**
 * Whether `text` and pieces cut from a control, in their order, are `whole`
 * again: cutting a control and joining it changes no value.
 */
export const isWholeWith = (
  text: string,
  pieces: readonly string[],
  whole: string,
): boolean => {
  let joined = text;
  for (const piece of pieces)
    if (whole.startsWith(joined + piece)) joined += piece;
  return joined !== text && joined === whole;
};

/** The record of a control as it came. */
export const recordOfUntouched = (
  control: Pick<BoundControl, "content" | "properties">,
): BoundControlRecord => {
  const prompt =
    control.properties[0].showingPlaceholder === true
      ? settledTextOf(control)
      : undefined;
  return {
    base: boundControlText(control, prompt),
    at: 0,
    prompt,
    isTouched: false,
    ...(holdsSuggestedText(control) && { suggested: shownTextOf(control) }),
  };
};

/** Whether opening fills the control from its store when the two disagree. */
const isFilledOnOpen = ({
  content,
}: Pick<BoundControl, "content">): boolean => {
  const [block, ...others] = content.type === "block" ? content.blocks : [];
  const own = content.type === "inline" ? content.items : [];
  const items =
    others.length === 0 && block?.type === "paragraph" ? block.content : own;
  return (
    items.length > 0 &&
    items.every(
      (item) =>
        item.type === "run" &&
        item.content.every(({ type }) => type === "text"),
    )
  );
};

/**
 * Whether what is left of a control that came with suggestions states its
 * value although its text is the one it came with, given what the store holds.
 * It does once every suggestion is judged, where the store came with the
 * suggested text or the next open would fill the control with another one.
 */
export const judgmentOf = (
  control: BoundControl,
  { added, suggested }: BoundControlRecord,
): BoundControlJudgment | undefined =>
  suggested === undefined ||
  added !== undefined ||
  control.suggestion !== undefined ||
  holdsSuggestedText(control)
    ? undefined
    : { suggested, isFilledOnOpen: isFilledOnOpen(control) };

/** Whether a control holds tracked text or a break no one has judged. */
export const holdsSuggestedText = (
  control: Pick<BoundControl, "content">,
): boolean => {
  let isFound = suggestedBreaksOf(control).some(({ length }) => length > 0);
  visitInlineContentSlotsInContent(linesOf(control).flat(), ({ item }) => {
    if (
      (item.type === "insertion" ||
        item.type === "deletion" ||
        item.type === "moveFrom" ||
        item.type === "moveTo") &&
      !item.content.every(isEmptyRun)
    )
      isFound = true;
  });
  return isFound;
};

/** Whether an item is a run of no text, which no one sees. */
const isEmptyRun = (item: ParagraphContent): boolean =>
  item.type === "run" &&
  item.content.every((child) => child.type === "text" && child.text === "");

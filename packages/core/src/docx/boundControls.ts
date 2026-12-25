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
import {
  visitDocxContentSlots,
  visitInlineContentSlots,
  visitInlineContentSlotsInContent,
} from "./paragraphTraversal";
import { preservedSdtChild } from "./sdtProperties";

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
   * The pending tracked change around the whole control, if any. With changes
   * shown as made, one in a deletion is gone.
   */
  suggestion?: ControlSuggestion;
};

type ControlSuggestion = "insertion" | "deletion";

const SUGGESTIONS: Partial<
  Record<ParagraphContent["type"], ControlSuggestion>
> = {
  insertion: "insertion",
  moveTo: "insertion",
  deletion: "deletion",
  moveFrom: "deletion",
};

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
      control.content.blocks.push(...blocksOf(item));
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
    if (item.type === "paragraph") {
      const suggested = new Map<ParagraphContent, ControlSuggestion>();
      visitInlineContentSlots(item, ({ item: inline }) => {
        const around = SUGGESTIONS[inline.type];
        if (around !== undefined && "content" in inline)
          visitInlineContentSlotsInContent([inline], (held) => {
            if (suggested.get(held.item) !== "deletion")
              suggested.set(held.item, around);
          });
        if (inline.type !== "inlineSdt") return;
        const suggestion = suggested.get(inline);
        add(
          {
            type: "inline",
            properties: [inline.properties],
            records: [inline],
            content: { type: "inline", items: inline.content },
            ...(suggestion === undefined ? {} : { suggestion }),
          },
          [item],
        );
      });
    } else if (item.type === "blockSdt")
      add(
        {
          type: "block",
          properties: [item.properties],
          records: [item],
          content: { type: "block", blocks: item.content },
        },
        paragraphsOf(item.content),
      );
    else if (item.type === "table")
      for (const control of tableControls(item))
        add(control, paragraphsOf(control.content.blocks));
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

/** What a control shows, a prompt included. */
export const shownTextOf = (control: Pick<BoundControl, "content">): string =>
  shownRunsOf(control)
    .map((runs) =>
      runs
        .flatMap(({ content }) => content.map((item) => characterOf(item)))
        .join(""),
    )
    .join("\n");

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

/**
 * The value a control states: its text with tracked changes shown as made, as
 * a reader sees it. A prompt is not a value.
 */
export const boundControlText = (
  control: Pick<BoundControl, "content" | "properties">,
  prompt: string | undefined,
): string => (showsPrompt(control, prompt) ? "" : shownTextOf(control));

/** What a session's edits mean for its bound controls. */
export type BoundControlChanges = {
  /** The document as opened, to tell a changed control. */
  opened: Document;
  /** The prompt each control marked as showing one came with, by first key. */
  prompts: ReadonlyMap<string, string>;
  /**
   * The key a control had when the session first saw it, by its key now:
   * a move can give it another key.
   */
  firstKeys: ReadonlyMap<string, string>;
  /** When each control last changed: of two controls on one node, the later wins. */
  changedAt: ReadonlyMap<string, number>;
  /** The text a control added since came with, unless it states a new value. */
  addedTexts: ReadonlyMap<string, string>;
  /** The bindings of every control that ever changed, undone changes included. */
  changedBindings: readonly string[];
  /** Values edited controls held when an edit removed them. */
  removed: readonly (Pick<BoundControl, "binding" | "access"> & {
    text: string;
    at: number;
  })[];
  /**
   * Controls an edit cut from another, holding text of their own. One node
   * holds one value, so the save writes these as controls without a binding.
   */
  cut: ReadonlySet<string>;
  /**
   * The content each control pasted beside others on its node came with. While
   * it holds that, it states nothing of its own and shows their value.
   */
  pasted: ReadonlyMap<string, string>;
};

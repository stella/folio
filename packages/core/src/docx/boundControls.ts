/**
 * The bound plain text controls of a document, as a session reads them.
 * `boundControlSave.ts` writes their values, and only a save loads it.
 *
 * The stories read here are those opening fills from the stores: the body,
 * the headers and the footers, with their text boxes.
 */
import type {
  BlockContent,
  BlockSdt,
  Document,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  Run,
  RunContent,
} from "../types/document";
import {
  visitDocxContentSlots,
  visitInlineContentSlots,
} from "./paragraphTraversal";
import { preservedSdtChild } from "./sdtProperties";

export const DATA_BINDING = "dataBinding";

export type BoundControl = {
  id: number;
  control: BlockSdt | InlineSdt;
  /** The `w:dataBinding` element as the control keeps it. */
  binding: string;
  /** The paragraphs a change to its text rewrites. */
  paragraphs: readonly Paragraph[];
};

/** Bound controls of blocks and the text boxes in them, in document order. */
export const boundControlsIn = (blocks: BlockContent[]): BoundControl[] => {
  const controls: BoundControl[] = [];
  const add = (control: BlockSdt | InlineSdt, paragraphs: Paragraph[]) => {
    const { id, sdtType, preserved } = control.properties;
    const binding =
      sdtType === "plainText"
        ? preservedSdtChild(preserved, DATA_BINDING)
        : undefined;
    if (id !== undefined && binding !== undefined)
      controls.push({ id, control, binding, paragraphs });
  };
  visitDocxContentSlots({ documentBody: { content: blocks } }, (slot) => {
    if (slot.type !== "block") return;
    const { item } = slot;
    if (item.type === "paragraph")
      visitInlineContentSlots(item, ({ item: inline }) => {
        if (inline.type === "inlineSdt") add(inline, [item]);
      });
    else if (item.type === "blockSdt") add(item, paragraphsOf(item.content));
  });
  return controls;
};

/** The block lists of the stories opening fills. */
export const boundControlStories = ({
  package: { document, headers, footers },
}: Document): BlockContent[][] => [
  document.content,
  ...[...(headers?.values() ?? []), ...(footers?.values() ?? [])].map(
    ({ content }) => content,
  ),
];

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

export const shownRunsOf = (control: BlockSdt | InlineSdt): Run[][] =>
  control.type === "inlineSdt"
    ? [shownRuns(control.content)]
    : paragraphsOf(control.content).map(({ content }) => shownRuns(content));

/**
 * The value a control states: its text with tracked changes shown as made, as
 * a reader sees it. A placeholder is not a value.
 */
export const boundControlText = (control: BlockSdt | InlineSdt): string =>
  control.properties.showingPlaceholder === true
    ? ""
    : shownRunsOf(control)
        .map((runs) =>
          runs
            .flatMap(({ content }) => content.map((item) => characterOf(item)))
            .join(""),
        )
        .join("\n");

/** What a session's edits mean for its bound controls. */
export type BoundControlChanges = {
  /** The document as opened, to tell a changed control. */
  opened: Document;
  /** When each control last changed: of two controls on one node, the later wins. */
  changedAt: ReadonlyMap<number, number>;
  /** The bindings of every control that ever changed, undone changes included. */
  changedBindings: readonly string[];
  /**
   * Controls an edit cut from another, holding text of their own. One node
   * holds one value, so the save writes these as controls without a binding.
   */
  cut: ReadonlySet<number>;
};

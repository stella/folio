import { panic, Result } from "better-result";
import type { EditorState } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";

import {
  headingOutlineLevel,
  isNumberingLevel,
  NO_PARAGRAPH_NUMBERING,
  paragraphNumberingReference,
  resolveParagraphNumbering,
  sectionBreaks,
  updateSectionBreaks,
} from "@stll/docx-core/model";
import {
  type CellPatch,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type EditorIntent,
  editorParagraphGroupAt,
  editorPositionAtPhysicalPosition,
  idKey,
  OP_STORIES,
  type OpStory,
  physicalPositionAtEditorOffset,
  type SectionPropertiesState,
  sectionReferenceCarry,
  tableCellBorderAndFillTargets,
} from "@stll/docx-core/ops";

import {
  type CanonicalCommit,
  type CanonicalProjection,
  type CanonicalSession,
  CanonicalSessionError,
} from "../canonical/canonicalSession";
import {
  BUILT_IN_STYLE_NAME,
  createBuiltInStyleIndex,
} from "../docx/builtInStyles";
import { createNote } from "../docx/noteReferenceMark";
import {
  getCachedNumberingMap,
  numberingLevelUsesBulletMarker,
} from "../docx/numberingParser";
import { cloneParagraphWithoutPropertySource } from "../docx/paragraphPropertySource";
import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitDocxParagraphs,
} from "../docx/paragraphTraversal";
import type { CanonicalCommandIntent } from "../prosemirror/canonicalCommands";
import { canonicalCellSelectionRanges } from "../prosemirror/canonicalSelectionRange";
import { listRequestsForMarker } from "../prosemirror/listAutoformatMarkers";
import {
  type ListRequest,
  normalizeDirectIndentationForNewListItem,
  unusedListInstanceFor,
} from "../prosemirror/listNumbering";
import {
  effectiveParagraphNumbering,
  paragraphNumberingSourcesFromBoundary,
} from "../prosemirror/numberingAttr";
import { paragraphIndentationFromFormatting } from "../prosemirror/paragraphIndentation";
import {
  tabIndentIntents,
  tabKeyAction,
} from "../prosemirror/paragraphIndentStep";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import { TABLE_GRID_ID } from "../prosemirror/styles/tableStylePresets";
import {
  CANONICAL_CONDITION,
  CANONICAL_RULE,
  type CanonicalCondition,
} from "../types/canonicalCapabilities";
import type {
  BlockContent,
  Document,
  DocumentBody,
  ListLevel,
  Paragraph,
  PropertyChangeInfo,
  SectionProperties,
} from "../types/document";
import { readModel } from "../types/documentModel";
import { maxOf } from "../utils/extremes";
import { collectHeadings } from "../utils/headingCollector";
import { itemBefore } from "../utils/listItems";
import { prepareContentControlValue } from "./canonicalContentControlValue";
import { prepareDrawing } from "./canonicalDrawing";
import type { CanonicalStructureInput } from "./canonicalInput";
import { tableStylePlan } from "./canonicalTableStyles";
import {
  suggestSectionBreak,
  suggestSectionBreakRemoval,
} from "./suggestedSectionBreak";

const DEFAULT_TOC_PAGE_WIDTH_TWIPS = 12240;
const DEFAULT_TOC_MARGIN_TWIPS = 1440;

/** Whether a paragraph is the one named, or draws it in a text box. */
const holdsParagraph = (paragraph: Paragraph, blockId: string): boolean => {
  const key = idKey(blockId);
  let isHeld = false;
  visitBlockTreeRecords([paragraph], (record) => {
    isHeld ||=
      record.type === "paragraph" &&
      record.paraId !== undefined &&
      idKey(record.paraId) === key;
    return isHeld ? BLOCK_TREE_DESCENT.prune : BLOCK_TREE_DESCENT.descend;
  });
  return isHeld;
};

/**
 * The page setup of the section a paragraph stands in: that of the first break
 * at or after it. The body's own covers what follows the last break, and the
 * other stories, which stand in no section of their own.
 */
const sectionPropertiesAt = (
  body: DocumentBody,
  { story, blockId }: { story: OpStory; blockId: string },
): SectionProperties | undefined => {
  if (story !== OP_STORIES.MAIN) return body.finalSectionProperties;
  const breaks = new Map(
    sectionBreaks(body.content).map(({ paragraph, properties }) => [
      paragraph,
      properties,
    ]),
  );
  let isReached = false;
  let found: SectionProperties | undefined;
  visitBlockTreeRecords(body.content, (record) => {
    if (found !== undefined) return BLOCK_TREE_DESCENT.prune;
    if (record.type !== "paragraph") return BLOCK_TREE_DESCENT.descend;
    isReached ||= holdsParagraph(record, blockId);
    if (isReached) found = breaks.get(record);
    return BLOCK_TREE_DESCENT.prune;
  });
  return found ?? body.finalSectionProperties;
};

/** The section endpoint a paragraph holds now, distinguishing an explicit `undefined` from an absent key. */
const currentSectionEndpoint = (paragraph: Paragraph) => {
  const current = paragraph.sectionProperties;
  if (current !== undefined)
    return { type: "present", value: current } as const;
  if (Object.hasOwn(paragraph, "sectionProperties"))
    return { type: "undefined" } as const;
  return { type: "omitted" } as const;
};

const refuse = (message: string, condition: CanonicalCondition) =>
  Result.err(
    new CanonicalSessionError({
      ground: { condition },
      message,
      reason: "refused",
    }),
  );

/** OOXML has no revision record for the change a suggestion would track. */
const refuseUntracked = (message: string) =>
  Result.err(
    new CanonicalSessionError({
      ground: { rule: CANONICAL_RULE.revisionContentShape },
      message,
      reason: "refused",
    }),
  );

/** The request asks for nothing to change; hosts report no refusal for it. */
const noChange = (message: string) =>
  Result.err(
    new CanonicalSessionError({
      ground: { condition: CANONICAL_CONDITION.invalidRequest },
      message,
      reason: "noChange",
    }),
  );

const selectedParagraphs = (
  projection: CanonicalProjection,
  state: EditorState,
  topLevelOnly = false,
) => {
  const ids = new Set<string>();
  const paragraphs: Paragraph[] = [];
  state.doc.nodesBetween(
    state.selection.from,
    state.selection.to,
    (node, position) => {
      if (
        node.type.name !== "paragraph" ||
        typeof node.attrs["paraId"] !== "string"
      )
        return;
      if (topLevelOnly && state.doc.resolve(position).depth !== 0) return;
      const id = node.attrs["paraId"];
      if (ids.has(id)) return;
      ids.add(id);
      const paragraph = projection.paragraph(id)?.source;
      if (paragraph !== undefined) paragraphs.push(paragraph);
    },
  );
  return paragraphs;
};

const validPresetCounter = (
  value: number | undefined,
  maximum = Number.MAX_SAFE_INTEGER,
) =>
  value === undefined ||
  (Number.isSafeInteger(value) && value >= 0 && value <= maximum);

const effectiveNumbering = (paragraph: Paragraph | undefined) =>
  effectiveParagraphNumbering(
    paragraphNumberingSourcesFromBoundary({
      numPr: paragraph?.formatting?.numPr,
      numPrFromStyle: paragraph?.formatting?.numPrFromStyle,
    }),
  );

/**
 * The numbering that takes a paragraph out of its list. A paragraph whose
 * style chain numbers it states the cancellation (`w:numId="0"`), since only
 * that overrides the style; any other paragraph loses its own numbering, so it
 * keeps no override it never had.
 */
const numberingRemoval = (session: CanonicalSession) => {
  const styles = createStyleResolver(
    readModel(session.document).package.styles,
  );
  return (
    paragraph: Paragraph,
    replacementStyleId?: string | null,
  ): typeof NO_PARAGRAPH_NUMBERING | null => {
    const resolvedStyleId =
      replacementStyleId === undefined
        ? paragraph.formatting?.styleId
        : (replacementStyleId ?? undefined);
    return resolveParagraphNumbering(
      styles.resolveParagraphStyle(resolvedStyleId).paragraphFormatting?.numPr,
    ).kind === "reference"
      ? NO_PARAGRAPH_NUMBERING
      : null;
  };
};

/** Whether a paragraph is in a list, by numbering of its own or its style's. */
export const isCanonicalListParagraph = (
  paragraph: Paragraph | undefined,
): boolean => effectiveNumbering(paragraph).kind === "reference";

type ParagraphPosition = {
  container: readonly BlockContent[];
  index: number;
  paragraph: Paragraph;
};

/** Each selected paragraph with the block container that owns it. A list may run through several containers, such as table cells, as the editor applies it. */
const paragraphPositions = (
  projection: CanonicalProjection,
  paragraphs: readonly Paragraph[],
): Result<readonly ParagraphPosition[], CanonicalSessionError> => {
  if (paragraphs.length === 0)
    return noChange("List changes require a paragraph selection.");
  const positions: ParagraphPosition[] = [];
  for (const paragraph of paragraphs) {
    const address = projection.paragraph(paragraph.paraId ?? "");
    if (address === undefined)
      return refuse(
        "A selected paragraph has no canonical address.",
        CANONICAL_CONDITION.stale,
      );
    const index = address.container.findIndex((item) => item === paragraph);
    if (index < 0)
      return refuse(
        "A selected paragraph is missing from its block container.",
        CANONICAL_CONDITION.stale,
      );
    positions.push({ container: address.container, index, paragraph });
  }
  return Result.ok(positions);
};

/** Content a paragraph keeps no trace of once its pending changes are accepted. */
const GONE_ON_ACCEPT: ReadonlySet<string> = new Set([
  "deletion",
  "moveFrom",
  "bookmarkStart",
  "bookmarkEnd",
  "commentRangeStart",
  "commentRangeEnd",
  "moveFromRangeStart",
  "moveFromRangeEnd",
  "moveToRangeStart",
  "moveToRangeEnd",
]);

/** A paragraph accepting removes: its mark and every character are going. */
const goesOnAccept = (paragraph: Paragraph): boolean =>
  (paragraph.pPrMark?.kind === "del" ||
    paragraph.pPrMark?.kind === "moveFrom") &&
  paragraph.content.every(({ type }) => GONE_ON_ACCEPT.has(type));

/**
 * Every list instance a paragraph of the main story refers to once its pending
 * changes are accepted: directly, through its style, or in a pending property
 * change. A paragraph on its way out refers to nothing, so typing a list
 * marker over a struck list takes the instance editing would.
 */
const referencedNumIds = (document: Document): Set<number> => {
  const referenced = new Set<number>();
  visitDocxParagraphs(
    { documentBody: document.package.document },
    (paragraph) => {
      if (goesOnAccept(paragraph)) return;
      for (const numPr of [
        paragraph.formatting?.numPr,
        paragraph.formatting?.numPrFromStyle,
      ])
        if (numPr?.kind === "reference") referenced.add(numPr.numId);
      for (const change of paragraph.propertyChanges ?? [])
        if (change.previousFormatting?.numPr?.kind === "reference")
          referenced.add(change.previousFormatting.numPr.numId);
    },
  );
  return referenced;
};

const isEmptyPlainSeparator = (block: BlockContent | undefined): boolean => {
  if (block?.type !== "paragraph" || goesOnAccept(block)) return false;
  if (isCanonicalListParagraph(block)) return false;
  return block.content.every(
    (node) =>
      node.type === "run" &&
      node.content.every(
        (leaf) => leaf.type === "text" && leaf.text.trim().length === 0,
      ),
  );
};

const neighborAcrossSeparators = (
  container: readonly BlockContent[],
  startIndex: number,
  step: -1 | 1,
): BlockContent | undefined => {
  let index = startIndex + step;
  while (index >= 0 && index < container.length) {
    const candidate = container.at(index);
    if (!isEmptyPlainSeparator(candidate)) return candidate;
    index += step;
  }
  return undefined;
};

const isListParagraphStyleId = (
  document: Document,
  styleId: string | undefined,
): boolean => {
  if (styleId === undefined) return false;
  if (styleId.toLowerCase() === "listparagraph") return true;
  const style = document.package.styles?.styles.find(
    (entry) => entry.styleId === styleId,
  );
  return style?.name?.toLowerCase() === "list paragraph";
};

function newListTarget(document: Document, levels: ListLevel[]) {
  const definitions = document.package.numbering;
  const numId = maxOf(definitions?.nums.map((num) => num.numId) ?? [], 0) + 1;
  const abstractNumId =
    maxOf(definitions?.abstractNums.map((num) => num.abstractNumId) ?? [], -1) +
    1;
  return {
    type: "new",
    num: { numId, abstractNumId },
    abstractNum: { abstractNumId, multiLevelType: "multilevel", levels },
  } as const;
}

const numberingIntent = (
  session: CanonicalSession,
  positions: readonly ParagraphPosition[],
  request: ListRequest,
  story: OpStory = OP_STORIES.MAIN,
): EditorIntent => {
  const definitions = readModel(session.document).package.numbering;
  const map =
    definitions === undefined ? undefined : getCachedNumberingMap(definitions);
  const container = positions.at(0)?.container ?? [];
  const first = positions.at(0)?.index ?? 0;
  const last = positions.at(-1)?.index ?? first;
  const acrossSeparators =
    request.format === undefined && request.start === undefined;
  const neighbors = acrossSeparators
    ? [
        itemBefore(container, first),
        container.at(last + 1),
        neighborAcrossSeparators(container, first, -1),
        neighborAcrossSeparators(container, last, 1),
      ]
    : [itemBefore(container, first), container.at(last + 1)];
  const neighbor = neighbors.find((item) => {
    // A paragraph on its way out is no neighbour once the change is accepted.
    if (
      item?.type !== "paragraph" ||
      goesOnAccept(item) ||
      item.formatting?.numPr?.kind !== "reference" ||
      item.formatting.numPrFromStyle !== undefined
    )
      return false;
    const level = map?.getLevel(
      item.formatting.numPr.numId,
      item.formatting.numPr.ilvl ?? 0,
    );
    if (
      level == null ||
      numberingLevelUsesBulletMarker(level) !== (request.kind === "bullet")
    )
      return false;
    return (
      request.format === undefined ||
      (level.numFmt === request.format.numFmt &&
        level.lvlText === request.format.lvlText)
    );
  });
  let ilvl = 0;
  let target: Extract<EditorIntent, { type: "setList" }>["target"];
  const unused =
    map === undefined
      ? undefined
      : unusedListInstanceFor(
          map,
          referencedNumIds(readModel(session.document)),
          request,
        );
  if (
    neighbor?.type === "paragraph" &&
    neighbor.formatting?.numPr?.kind === "reference"
  ) {
    const numId = neighbor.formatting.numPr.numId;
    ilvl = neighbor.formatting.numPr.ilvl ?? 0;
    target = { type: "existing", numId };
  } else if (unused !== undefined) {
    target = { type: "existing", numId: unused };
  } else {
    const levels = Array.from({ length: 9 }, (_, level): ListLevel => ({
      ilvl: level,
      start: level === 0 ? (request.start ?? 1) : 1,
      numFmt:
        request.kind === "bullet"
          ? "bullet"
          : (request.format?.numFmt ?? "decimal"),
      lvlText:
        request.kind === "bullet"
          ? "•"
          : (request.format?.lvlText ?? "%1.").replaceAll(
              "%1",
              `%${level + 1}`,
            ),
      suffix: "tab",
      pPr: {
        indentLeft: (level + 1) * 720,
        indentFirstLine: 360,
        hangingIndent: true,
      },
    }));
    target = newListTarget(readModel(session.document), levels);
  }
  return {
    type: "setList",
    target,
    items: positions.map(({ paragraph }) => ({
      at: {
        story,
        blockId: paragraph.paraId ?? "",
        offset: 0,
      },
      ilvl,
    })),
  };
};

type SectionBreakEditOptions = {
  current: SectionProperties | undefined;
  command: Extract<
    CanonicalCommandIntent,
    { type: "setSectionBreak" | "removeSectionBreak" }
  >;
  /** The record the change carries as a suggestion; absent for a direct edit. */
  revision: PropertyChangeInfo | undefined;
};

/** What a section command leaves on a paragraph, or why no suggestion holds it. */
const sectionBreakEdit = ({
  current,
  command,
  revision,
}: SectionBreakEditOptions): Result<SectionPropertiesState, string> => {
  if (command.type === "removeSectionBreak")
    return revision === undefined
      ? Result.ok({ type: "omitted" })
      : suggestSectionBreakRemoval({ current, author: revision.author });
  const { breakType } = command;
  return revision === undefined
    ? Result.ok({
        type: "present",
        value: { ...current, sectionStart: breakType },
      })
    : suggestSectionBreak({ current, breakType, revision });
};

type TextReplacementCommand = Extract<
  CanonicalCommandIntent,
  { type: "replaceText" }
>;

/**
 * Note and contents commands over selected cells, placed as over the text
 * they hold: a note reference follows the selected text, at the end of the
 * last selected cell's text; a table of contents goes where the selection
 * starts, at the start of the first selected cell's text. A note reference is
 * deleted only from a selected cell, not from a cell the range passes over.
 */
const placeInSelectedCells = (
  state: EditorState,
  commands: readonly CanonicalCommandIntent[],
): readonly CanonicalCommandIntent[] | null => {
  const { selection } = state;
  if (!(selection instanceof CellSelection)) return commands;
  const ranges = canonicalCellSelectionRanges(selection);
  const first = ranges.at(0);
  const last = ranges.at(-1);
  // Cells holding no text (only preserved blocks) give a note or a table of
  // contents nowhere to go; other commands pass through.
  if (
    (first === undefined || last === undefined) &&
    commands.some(({ type }) => type === "insertNote" || type === "generateTOC")
  )
    return null;
  return commands.flatMap((command): CanonicalCommandIntent[] => {
    switch (command.type) {
      case "insertNote":
        return last === undefined ? [] : [{ ...command, at: last.to }];
      case "generateTOC":
        return first === undefined ? [] : [{ ...command, at: first.from }];
      case "deleteNote":
        return ranges.some(
          ({ from, to }) => from <= command.from && command.from <= to,
        )
          ? [command]
          : [];
      default:
        return [command];
    }
  });
};

/**
 * Toolbar meanings enter the same operation journal as native input, in the
 * story whose editor holds `state`: the body, or a header, footer or note.
 */
export const prepareCanonicalCommands = (
  session: CanonicalSession,
  state: EditorState,
  requested: readonly CanonicalCommandIntent[],
  story: OpStory = OP_STORIES.MAIN,
): Result<CanonicalCommit, CanonicalSessionError> => {
  // Section breaks, notes and a table of contents of headings belong to the
  // main story: a section ends only there, a note holds no note, and the
  // headings a contents lists are the body's.
  if (
    story !== OP_STORIES.MAIN &&
    requested.some(
      ({ type }) =>
        type === "setSectionBreak" ||
        type === "removeSectionBreak" ||
        type === "insertNote" ||
        type === "deleteNote" ||
        type === "generateTOC",
    )
  )
    return refuse(
      "Section breaks, notes and tables of contents go in the main story.",
      CANONICAL_CONDITION.invalidRequest,
    );
  const projected = session.projectStory(story);
  if (projected.isErr()) return projected;
  const projection = projected.value;
  const commands = placeInSelectedCells(state, requested);
  if (commands === null)
    return refuse(
      "The selected cells hold no text for a note or a table of contents.",
      CANONICAL_CONDITION.invalidRequest,
    );
  // A text replacement is the session's own text input; several ranges,
  // the last first, are one replacement.
  const replacements = commands.filter(
    (command): command is TextReplacementCommand =>
      command.type === "replaceText",
  );
  if (replacements.length > 0) {
    if (replacements.length !== commands.length)
      return refuse(
        "A text replacement must be prepared on its own.",
        CANONICAL_CONDITION.invalidRequest,
      );
    const [only] = replacements;
    if (only !== undefined && replacements.length === 1)
      return session.prepareReplace(state, {
        from: only.from,
        to: only.to,
        text: only.text,
        story,
      });
    const intents: EditorIntent[] = [];
    for (const replacement of replacements) {
      // The replaced text's own edges, as a selection typed over names them.
      const edges = projection.rangeEdgesAt(replacement.from, replacement.to);
      const from = projection.inputAddressAt(replacement.from, edges.start);
      if (from.isErr()) return from;
      const to = projection.inputAddressAt(replacement.to, edges.end);
      if (to.isErr()) return to;
      intents.push({
        type: "replaceText",
        from: from.value,
        to: to.value,
        text: replacement.text,
      });
    }
    return session.prepareIntents(state, { intents });
  }
  const intents: EditorIntent[] = [];
  const tableStyles = tableStylePlan(readModel(session.document));
  const valueCommands = commands.filter(
    (
      command,
    ): command is Extract<
      CanonicalCommandIntent,
      { type: "setContentControlValue" }
    > => command.type === "setContentControlValue",
  );
  if (valueCommands.length > 0) {
    const [valueCommand] = valueCommands;
    if (valueCommand === undefined || commands.length !== 1)
      return refuse(
        "A content control's value must be set on its own.",
        CANONICAL_CONDITION.invalidRequest,
      );
    return prepareContentControlValue({
      session,
      state,
      projection,
      command: valueCommand,
    });
  }
  const drawingCommands = commands.filter(
    (
      command,
    ): command is Extract<CanonicalCommandIntent, { type: "setDrawing" }> =>
      command.type === "setDrawing",
  );
  if (drawingCommands.length > 0) {
    const [drawingCommand] = drawingCommands;
    if (drawingCommand === undefined || commands.length !== 1)
      return refuse(
        "A drawing's image must be set on its own.",
        CANONICAL_CONDITION.invalidRequest,
      );
    return prepareDrawing({
      session,
      projection,
      state,
      command: drawingCommand,
    });
  }
  const sectionCommands = commands.filter(
    (command) =>
      command.type === "setSectionBreak" ||
      command.type === "removeSectionBreak",
  );
  if (sectionCommands.length > 0) {
    if (
      sectionCommands.length !== commands.length ||
      sectionCommands.length !== 1
    )
      return refuse(
        "A section change must be prepared on its own.",
        CANONICAL_CONDITION.invalidRequest,
      );
    const paragraphs = selectedParagraphs(projection, state, true);
    if (paragraphs.length === 0)
      return refuse(
        "Section breaks require a top-level document paragraph.",
        CANONICAL_CONDITION.invalidRequest,
      );
    const command =
      sectionCommands.at(0) ?? panic("A section command was counted.");
    const blockIds = paragraphs.map(
      ({ paraId }) =>
        paraId ?? panic("A projected paragraph needs an identity."),
    );
    const revisions = session.suggestionRevisions(blockIds);
    if (revisions.isErr()) return revisions;
    const endpoints: DocumentOp[] = [];
    for (const [index, paragraph] of paragraphs.entries()) {
      const properties = sectionBreakEdit({
        current: paragraph.sectionProperties,
        command,
        revision: revisions.value?.[index],
      });
      if (properties.isErr()) return refuseUntracked(properties.error);
      endpoints.push({
        type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
        endpoint: {
          type: "paragraph",
          blockId: blockIds[index] ?? panic("Every paragraph was identified."),
        },
        expected: currentSectionEndpoint(paragraph),
        properties: properties.value,
      });
    }
    if (command.type !== "removeSectionBreak")
      return session.prepareOperations(state, endpoints);
    // The sections after the removed breaks keep the headers and footers
    // they showed.
    const body = readModel(session.document).package.document;
    const removed = new Set(
      paragraphs.flatMap(({ paraId }) =>
        paraId === undefined ? [] : [idKey(paraId)],
      ),
    );
    return session.prepareOperations(state, [
      ...endpoints,
      ...sectionReferenceCarry({
        before: body,
        after: {
          ...body,
          content: updateSectionBreaks(body.content, ({ paragraph }) => {
            if (
              paragraph.paraId === undefined ||
              !removed.has(idKey(paragraph.paraId))
            )
              return paragraph;
            const { sectionProperties: _removed, ...unsectioned } = paragraph;
            return unsectioned;
          }),
        },
      }),
    ]);
  }
  const paragraphs = selectedParagraphs(projection, state);
  const noteCommands = commands.filter(
    (command) => command.type === "insertNote" || command.type === "deleteNote",
  );
  if (noteCommands.length > 0) {
    if (noteCommands.length !== commands.length)
      return refuse(
        "Note changes must be prepared on their own.",
        CANONICAL_CONDITION.invalidRequest,
      );
    const ops: DocumentOp[] = [];
    const ordered = noteCommands.toReversed();
    // One allocation for the whole batch keeps the inserted notes' identities disjoint.
    const blockIdGroups = session.freshBlockIds(
      ordered.map((command) =>
        command.type === "insertNote" ? command.content.length : 0,
      ),
    );
    if (blockIdGroups.isErr()) return blockIdGroups;
    for (const [commandIndex, command] of ordered.entries()) {
      if (command.type === "deleteNote") {
        const at = projection.addressAt(command.from);
        if (at.isErr()) return at;
        ops.push({
          type: DOCUMENT_OP_TYPES.REMOVE_NOTE,
          at: at.value,
          story: { kind: command.kind, id: command.id },
        } as const);
        continue;
      }
      const at = projection.addressAt(command.at);
      if (at.isErr()) return at;
      if (command.content.some((block) => block.type !== "paragraph"))
        return refuse(
          "Canonical note insertion requires paragraph content.",
          CANONICAL_CONDITION.invalidRequest,
        );
      const blockIds =
        blockIdGroups.value[commandIndex] ??
        panic("A fresh identity group was reserved per note.");
      // Inserted note content is new text, so every paragraph takes a fresh identity.
      const content = command.content.map((block, index) => {
        if (block.type !== "paragraph")
          panic("Canonical note content was already validated.");
        return cloneParagraphWithoutPropertySource(block, {
          paraId:
            blockIds[index] ??
            panic("A fresh identity was reserved per paragraph."),
        });
      });
      ops.push({
        type: DOCUMENT_OP_TYPES.ADD_NOTE,
        at: at.value,
        note:
          command.kind === "footnote"
            ? createNote("footnote", command.id, content)
            : createNote("endnote", command.id, content),
      });
    }
    return session.prepareOperations(state, ops);
  }
  for (const command of commands) {
    switch (command.type) {
      case "generateTOC": {
        const at = projection.addressAt(command.at);
        if (at.isErr()) return at;
        const definitions = readModel(session.document).package.styles;
        const styles = createBuiltInStyleIndex(
          definitions?.styles ?? [],
          definitions?.docDefaults,
        );
        const headings = [];
        for (const heading of collectHeadings(projection.doc, styles)) {
          const address = projection.addressAt(heading.pmPos + 1);
          if (address.isErr()) return address;
          const outline = headingOutlineLevel(heading.level);
          if (outline?.kind !== "heading")
            return refuse(
              "A TOC heading has an invalid outline level.",
              CANONICAL_CONDITION.invalidRequest,
            );
          const styleId = styles.styleIdForTableOfContentsLevel(
            outline.level + 1,
          );
          headings.push({
            blockId: address.value.blockId,
            text: heading.text,
            level: outline.level,
            ...(styleId === undefined ? {} : { styleId }),
          });
        }
        if (headings.length === 0) break;
        const titleStyleId = styles.styleIdForBuiltInName(
          BUILT_IN_STYLE_NAME.tocHeading,
        );
        const properties = sectionPropertiesAt(
          readModel(session.document).package.document,
          at.value,
        );
        intents.push({
          type: "generateTOC",
          at: at.value,
          title: command.title,
          headings,
          tabPosition:
            (properties?.pageWidth ?? DEFAULT_TOC_PAGE_WIDTH_TWIPS) -
            (properties?.marginLeft ?? DEFAULT_TOC_MARGIN_TWIPS) -
            (properties?.marginRight ?? DEFAULT_TOC_MARGIN_TWIPS),
          ...(titleStyleId === undefined ? {} : { titleStyleId }),
        });
        break;
      }
      case "setHyperlink":
      case "removeHyperlink":
      case "insertHyperlink": {
        const from = projection.addressAt(command.from);
        if (from.isErr()) return from;
        const to = projection.addressAt(command.to);
        if (to.isErr()) return to;
        intents.push({ ...command, from: from.value, to: to.value });
        break;
      }
      case "clearTableCellBordersAndFills": {
        if (command.at === undefined)
          return refuse(
            "The table has no addressable paragraph.",
            CANONICAL_CONDITION.invalidRequest,
          );
        const at = projection.addressAt(command.at);
        if (at.isErr()) return at;
        const targets = tableCellBorderAndFillTargets(
          readModel(session.document),
          {
            story: at.value.story,
            blockId: at.value.blockId,
          },
        );
        if (targets.isErr())
          return refuse(
            targets.error.message,
            CANONICAL_CONDITION.invalidRequest,
          );
        const [first, ...rest] = targets.value;
        if (first === undefined) break;
        const clear = (blockId: string): CellPatch => ({
          blockId,
          patch: { borders: null, shading: null },
        });
        intents.push({
          type: "table",
          operation: {
            type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
            story: at.value.story,
            cells: [clear(first), ...rest.map(clear)],
          },
        });
        break;
      }
      case "formatTable": {
        let group:
          { table: number; cells: [CellPatch, ...CellPatch[]] } | undefined;
        for (const target of command.targets) {
          const at = projection.addressAt(target.at);
          if (at.isErr()) return at;
          const address = { story: at.value.story, blockId: at.value.blockId };
          if (target.scope !== "cell") group = undefined;
          switch (target.scope) {
            case "table": {
              let patch = target.patch;
              if (command.preset) {
                const styleId = tableStyles.ensure(command.preset);
                if (styleId === undefined)
                  return refuse(
                    "Unsupported table style region or color.",
                    CANONICAL_CONDITION.invalidRequest,
                  );
                patch = { ...patch, styleId };
              }
              intents.push({
                type: "table",
                operation: {
                  type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
                  ...address,
                  patch,
                },
              });
              break;
            }
            case "row":
              intents.push({
                type: "table",
                operation: {
                  type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
                  ...address,
                  patch: target.patch,
                },
              });
              break;
            case "cell": {
              const pos = state.doc.resolve(target.at);
              let depth = pos.depth;
              while (depth > 0 && pos.node(depth).type.name !== "table")
                depth--;
              if (!depth)
                return refuse(
                  "Expected a table cell.",
                  CANONICAL_CONDITION.invalidRequest,
                );
              const table = pos.before(depth);
              const cell = { blockId: address.blockId, patch: target.patch };
              if (group?.table === table) {
                group.cells.push(cell);
                break;
              }
              group = { table, cells: [cell] };
              intents.push({
                type: "table",
                operation: {
                  type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
                  story: address.story,
                  cells: group.cells,
                },
              });
              break;
            }
            default: {
              const unreachable: never = target;
              return unreachable;
            }
          }
        }
        break;
      }
      case "editTableBlock": {
        const at = projection.addressAt(command.at);
        if (at.isErr()) return at;
        let edit = command.edit;
        if (
          edit.type === DOCUMENT_OP_TYPES.INSERT_TABLE &&
          edit.table.formatting?.styleId === TABLE_GRID_ID
        ) {
          const styleId = tableStyles.ensure({ styleId: TABLE_GRID_ID });
          if (!styleId)
            return refuse(
              "TableGrid is unavailable.",
              CANONICAL_CONDITION.invalidRequest,
            );
          edit = {
            ...edit,
            table: {
              ...edit.table,
              formatting: { ...edit.table.formatting, styleId },
            },
          };
        }
        intents.push({
          type: "tableBlock",
          operation: {
            ...edit,
            story: at.value.story,
            blockId: at.value.blockId,
          },
        });
        break;
      }
      case "editTableRow": {
        const at = projection.addressAt(command.at);
        if (at.isErr()) return at;
        intents.push({
          type: "tableRow",
          operation: {
            ...command.edit,
            story: at.value.story,
            blockId: at.value.blockId,
          },
        });
        break;
      }
      case "editTable": {
        const at = projection.addressAt(command.at);
        if (at.isErr()) return at;
        intents.push({
          type: "table",
          operation: {
            ...command.edit,
            story: at.value.story,
            blockId: at.value.blockId,
          },
        });
        break;
      }
      case "selection":
        // Run by the editor as it is; it changes no content.
        break;
      case "insertBreak": {
        const from = projection.addressAt(command.from);
        if (from.isErr()) return from;
        const to = projection.addressAt(command.to);
        if (to.isErr()) return to;
        intents.push({
          type: "insertAtom",
          from: from.value,
          to: to.value,
          atom: { type: "break", breakType: command.breakType },
        });
        break;
      }
      case "setSectionBreak":
      case "removeSectionBreak":
        return panic("Section commands are prepared before editor intents.");
      case "insertNote":
      case "deleteNote":
        return panic("Note commands are prepared before editor intents.");
      case "setContentControlValue":
        return panic("Control values are prepared before editor intents.");
      case "setDrawing":
        return panic("Drawing images are prepared before editor intents.");
      case "replaceText":
        return panic("Text replacements are prepared before editor intents.");
      case "formatRun": {
        const from = projection.addressAt(command.from);
        if (from.isErr()) return from;
        const to = projection.addressAt(command.to);
        if (to.isErr()) return to;
        intents.push({
          type: "formatRun",
          from: from.value,
          to: to.value,
          patch: command.patch,
        });
        break;
      }
      case "formatParagraph": {
        const at = projection.addressAt(command.at);
        if (at.isErr()) return at;
        intents.push({
          type: "formatParagraph",
          at: at.value,
          patch: command.patch,
        });
        break;
      }
      case "setListPreset": {
        const { levels, items } = command.preset;
        if (
          commands.length !== 1 ||
          !items.length ||
          !isNumberingLevel(levels.length - 1)
        ) {
          return refuse(
            "Apply one list preset with one to nine levels to at least one paragraph.",
            CANONICAL_CONDITION.invalidRequest,
          );
        }
        const definition: ListLevel[] = [];
        for (let ilvl = 0; ilvl < levels.length; ilvl++) {
          const level = levels.at(ilvl);
          if (
            !level ||
            !validPresetCounter(level.start) ||
            !validPresetCounter(level.lvlRestart, ilvl)
          ) {
            return refuse(
              "A list level needs valid start and restart values.",
              CANONICAL_CONDITION.invalidRequest,
            );
          }
          definition.push({ ...structuredClone(level), ilvl });
        }
        const seen = new Set<string>();
        const targets = [];
        for (const { paraId, ilvl } of items) {
          const key = idKey(paraId);
          if (seen.has(key) || !isNumberingLevel(ilvl) || !levels[ilvl])
            return refuse(
              "A list preset needs distinct paragraphs and defined levels.",
              CANONICAL_CONDITION.invalidRequest,
            );
          seen.add(key);
          const blockId = projection.paragraph(paraId)?.source.paraId;
          if (!blockId)
            return refuse(
              "A list paragraph is no longer available.",
              CANONICAL_CONDITION.stale,
            );
          targets.push({ at: { story, blockId, offset: 0 }, ilvl });
        }
        // Never mutate an existing definition: unselected paragraphs may still share it.
        intents.push({
          type: "setList",
          target: newListTarget(readModel(session.document), definition),
          items: targets,
        });
        break;
      }
      case "toggleList": {
        const positions = paragraphPositions(projection, paragraphs);
        if (positions.isErr()) return positions;
        const definitions = readModel(session.document).package.numbering;
        const map =
          definitions === undefined
            ? undefined
            : getCachedNumberingMap(definitions);
        const already =
          paragraphs.length > 0 &&
          paragraphs.every((paragraph) => {
            const numPr = effectiveNumbering(paragraph);
            return (
              numPr?.kind === "reference" &&
              numberingLevelUsesBulletMarker(
                map?.getLevel(numPr.numId, numPr.ilvl ?? 0),
              ) ===
                (command.kind === "bullet")
            );
          });
        if (!already) {
          const setList = numberingIntent(
            session,
            positions.value,
            { kind: command.kind === "bullet" ? "bullet" : "numbered" },
            story,
          );
          intents.push(setList);
          if (setList.type === "setList") {
            const targetIlvl = setList.items.at(0)?.ilvl ?? 0;
            const targetLevelPPr =
              setList.target.type === "new"
                ? setList.target.abstractNum?.levels.find(
                    ({ ilvl }) => ilvl === targetIlvl,
                  )?.pPr
                : map?.getLevel(setList.target.numId, targetIlvl)?.pPr;
            for (const { paragraph } of positions.value) {
              if (isCanonicalListParagraph(paragraph)) continue;
              const direct = paragraphIndentationFromFormatting(
                paragraph.formatting,
              );
              if (direct === undefined) continue;
              const normalized = normalizeDirectIndentationForNewListItem(
                direct,
                targetLevelPPr,
              );
              const indentPatch: Record<string, null> = {};
              if (
                direct.indentLeft !== undefined &&
                normalized?.indentLeft === undefined
              ) {
                indentPatch["indentLeft"] = null;
              }
              if (
                direct.indentFirstLine !== undefined &&
                normalized?.indentFirstLine === undefined
              ) {
                indentPatch["indentFirstLine"] = null;
              }
              if (
                direct.hangingIndent !== undefined &&
                normalized?.hangingIndent === undefined
              ) {
                indentPatch["hangingIndent"] = null;
              }
              if (Object.keys(indentPatch).length > 0) {
                intents.push({
                  type: "formatParagraph",
                  at: {
                    story,
                    blockId: paragraph.paraId ?? "",
                    offset: 0,
                  },
                  patch: indentPatch,
                });
              }
            }
          }
          break;
        }
        const removed = numberingRemoval(session);
        const docModel = readModel(session.document);
        for (const paragraph of paragraphs) {
          const clearingListStyle = isListParagraphStyleId(
            docModel,
            paragraph.formatting?.styleId,
          );
          intents.push({
            type: "formatParagraph",
            at: {
              story,
              blockId: paragraph.paraId ?? "",
              offset: 0,
            },
            patch: {
              numPr: removed(paragraph, clearingListStyle ? null : undefined),
              ...(clearingListStyle ? { styleId: null } : {}),
            },
          });
        }
        break;
      }
      case "removeList": {
        const positions = paragraphPositions(projection, paragraphs);
        if (positions.isErr()) return positions;
        const removed = numberingRemoval(session);
        const docModel = readModel(session.document);
        for (const paragraph of paragraphs) {
          const clearingListStyle = isListParagraphStyleId(
            docModel,
            paragraph.formatting?.styleId,
          );
          intents.push({
            type: "formatParagraph",
            at: {
              story,
              blockId: paragraph.paraId ?? "",
              offset: 0,
            },
            patch: {
              numPr: removed(paragraph, clearingListStyle ? null : undefined),
              ...(clearingListStyle ? { styleId: null } : {}),
            },
          });
        }
        break;
      }
      case "changeListLevel": {
        const named = command.paragraphs?.map(
          (position) => state.doc.nodeAt(position)?.attrs["paraId"],
        );
        const targets =
          named === undefined
            ? paragraphs
            : paragraphs.filter(({ paraId }) => named.includes(paraId));
        const positions = paragraphPositions(projection, targets);
        if (positions.isErr()) return positions;
        const removed = numberingRemoval(session);
        const before = intents.length;
        let deepest = false;
        for (const paragraph of targets) {
          const numPr = effectiveNumbering(paragraph);
          if (numPr?.kind !== "reference") continue;
          const at = {
            story,
            blockId: paragraph.paraId ?? "",
            offset: 0,
          } as const;
          const level =
            (numPr.ilvl ?? 0) + (command.direction === "increase" ? 1 : -1);
          // A paragraph at the deepest level stays; the others still move.
          if (level > 8) {
            deepest = true;
            continue;
          }
          intents.push({
            type: "formatParagraph",
            at,
            patch: {
              numPr: (() => {
                if (level < 0) return removed(paragraph);
                if (
                  paragraph.formatting?.numPr?.kind !== "reference" &&
                  paragraph.formatting?.numPrFromStyle?.kind === "reference"
                )
                  return { kind: "levelOnly", ilvl: level } as const;
                return paragraphNumberingReference({
                  numId: numPr.numId,
                  ilvl: level,
                });
              })(),
            },
          });
        }
        if (deepest && intents.length === before)
          return noChange("The list is already at its deepest level.");
        break;
      }
      case "restartNumbering":
      case "continueNumbering": {
        const positions = paragraphPositions(projection, paragraphs);
        if (positions.isErr()) return positions;
        const source = paragraphs.at(0);
        const numPr = effectiveNumbering(source);
        const definitions = readModel(session.document).package.numbering;
        if (
          source === undefined ||
          numPr?.kind !== "reference" ||
          definitions === undefined
        )
          return noChange("Numbering changes require a list paragraph.");
        const { container, index } =
          positions.value.at(0) ?? panic("Missing paragraph position");
        const affected = container
          .slice(index)
          .filter((item): item is Paragraph => {
            if (item.type !== "paragraph") return false;
            const effective = effectiveNumbering(item);
            return (
              effective?.kind === "reference" && effective.numId === numPr.numId
            );
          });
        let targetId: number;
        let target: Extract<EditorIntent, { type: "setList" }>["target"];
        if (command.type === "continueNumbering") {
          const map = getCachedNumberingMap(definitions);
          const bullet = numberingLevelUsesBulletMarker(
            map.getLevel(numPr.numId, numPr.ilvl ?? 0),
          );
          const earlier = container.slice(0, index).findLast((item) => {
            if (item.type !== "paragraph") return false;
            const effective = effectiveNumbering(item);
            return (
              effective?.kind === "reference" &&
              effective.numId !== numPr.numId &&
              numberingLevelUsesBulletMarker(
                map.getLevel(effective.numId, effective.ilvl ?? 0),
              ) === bullet
            );
          });
          const earlierNumbering =
            earlier?.type === "paragraph"
              ? effectiveNumbering(earlier)
              : undefined;
          if (earlierNumbering?.kind !== "reference")
            return noChange("There is no preceding compatible list.");
          targetId = earlierNumbering.numId;
          target = { type: "existing", numId: targetId };
        } else {
          const start = command.start ?? 1;
          if (!Number.isSafeInteger(start) || start < 0)
            return refuse(
              "The numbering start must be a non-negative integer.",
              CANONICAL_CONDITION.invalidRequest,
            );
          const original = definitions.nums.find(
            (num) => num.numId === numPr.numId,
          );
          if (original === undefined)
            return refuse(
              "The numbering instance does not exist.",
              CANONICAL_CONDITION.invalidRequest,
            );
          targetId =
            maxOf(
              definitions.nums.map((num) => num.numId),
              0,
            ) + 1;
          const level = numPr.ilvl ?? 0;
          target = {
            type: "new",
            num: {
              ...original,
              numId: targetId,
              levelOverrides: [
                ...(original.levelOverrides ?? []).filter(
                  ({ ilvl }) => ilvl !== level,
                ),
                {
                  ...original.levelOverrides?.find(
                    ({ ilvl }) => ilvl === level,
                  ),
                  ilvl: level,
                  startOverride: start,
                },
              ],
            },
          };
        }
        intents.push({
          type: "setList",
          target,
          items: affected.map((paragraph) => {
            const effective = effectiveNumbering(paragraph);
            return {
              at: {
                story,
                blockId: paragraph.paraId ?? "",
                offset: 0,
              },
              ilvl: effective?.kind === "reference" ? (effective.ilvl ?? 0) : 0,
            };
          }),
        });
        break;
      }
      default: {
        const unreachable: never = command;
        return unreachable;
      }
    }
  }
  return session.prepareIntents(state, {
    intents,
    resourceOps: tableStyles.resources(),
  });
};

/**
 * The structure edit a key asks for at the selection of the editor showing
 * `story`, the body or a header, footer or note, as one commit: Enter splits
 * the paragraph (or takes an empty list paragraph out of its list),
 * Backspace and Delete at a paragraph's edge join it with its neighbour
 * (Backspace first takes the paragraph out of its list or clears its
 * indent), Tab and Shift+Tab change a list paragraph's level or step the
 * left indent of several selected paragraphs (or the first line of one at
 * its start), and Tab, a line break and a page break go in as atoms. Over selected cells, each is
 * cleared and the edit happens in the first. A table's deletion is the
 * caller's: it runs the table command.
 */
export const prepareCanonicalStructure = (
  session: CanonicalSession,
  state: EditorState,
  story: OpStory,
  type: Exclude<CanonicalStructureInput, "deleteTable" | "addRowBelow">,
): Result<CanonicalCommit, CanonicalSessionError> => {
  // A page break ends a page of the main story: Word puts none in a header,
  // footer or note, whose text belongs to every page or to one note.
  if (type === "pageBreak" && story !== OP_STORIES.MAIN)
    return Result.err(
      new CanonicalSessionError({
        ground: { condition: CANONICAL_CONDITION.invalidRequest },
        message: "A page break goes in the main story.",
        reason: "refused",
      }),
    );
  if (
    state.selection instanceof CellSelection &&
    (type === "split" ||
      type === "tab" ||
      type === "lineBreak" ||
      type === "pageBreak")
  )
    return session.prepareCellSelectionStructure(
      state,
      (at) =>
        type === "split"
          ? {
              // A paragraph break: two empty paragraphs whose open ends
              // join the halves of the first cell's paragraph.
              type: "replaceFragment",
              from: at,
              to: at,
              paragraphs: [
                { type: "paragraph", content: [] },
                { type: "paragraph", content: [] },
              ],
              openStart: 1,
              openEnd: 1,
            }
          : {
              type: "insertAtom",
              from: at,
              to: at,
              atom:
                type === "tab"
                  ? { type: "tab" }
                  : {
                      type: "break",
                      breakType: type === "pageBreak" ? "page" : "textWrapping",
                    },
            },
      { story },
    );
  const projected = session.projectStory(story);
  if (projected.isErr()) return projected;
  const projection = projected.value;
  const selection = projection.selectionAt(state);
  if (selection.isErr()) return selection;
  const paragraph = projection.paragraph(selection.value.head.blockId)?.source;
  switch (type) {
    case "split":
      return isCanonicalListParagraph(paragraph) &&
        state.selection.$from.parent.content.size === 0
        ? prepareCanonicalCommands(
            session,
            state,
            [{ type: "removeList" }],
            story,
          )
        : session.prepareSplit(state, story);
    case "joinBackward":
      // A paragraph its style numbers leaves the list as one of its own.
      if (isCanonicalListParagraph(paragraph))
        return prepareCanonicalCommands(
          session,
          state,
          [{ type: "removeList" }],
          story,
        );
      if (
        (paragraph?.formatting?.indentLeft ?? 0) > 0 ||
        (paragraph?.formatting?.indentFirstLine ?? 0) > 0
      )
        return session.prepareIntent(state, {
          type: "formatParagraph",
          at: selection.value.head,
          patch: {
            indentLeft: null,
            indentFirstLine: null,
            hangingIndent: null,
          },
        });
      return session.prepareJoin(state, "backward", story);
    case "joinForward":
      return session.prepareJoin(state, "forward", story);
    case "indent":
    case "outdent": {
      const direction = type === "indent" ? "increase" : "decrease";
      // Tab changes the level of the list paragraphs it covers, as the keymap
      // does; a paragraph the selection only reaches at its start stays.
      const action = tabKeyAction(state, direction);
      return prepareCanonicalCommands(
        session,
        state,
        [
          {
            type: "changeListLevel",
            direction,
            ...(action.kind === "list" ? { paragraphs: action.positions } : {}),
          },
        ],
        story,
      );
    }
    case "indentParagraphs":
    case "outdentParagraphs": {
      const intents = tabIndentIntents(
        state,
        type === "indentParagraphs" ? "increase" : "decrease",
      );
      return intents === undefined
        ? noChange(
            "Indenting by Tab requires a selection over paragraphs or a paragraph start.",
          )
        : prepareCanonicalCommands(session, state, intents, story);
    }
    case "tab":
    case "lineBreak":
    case "pageBreak": {
      const from = projection.addressAt(state.selection.from);
      if (from.isErr()) return from;
      const to = projection.addressAt(state.selection.to);
      if (to.isErr()) return to;
      return session.prepareIntent(state, {
        type: "insertAtom",
        from: from.value,
        to: to.value,
        atom:
          type === "tab"
            ? { type: "tab" }
            : {
                type: "break",
                breakType: type === "pageBreak" ? "page" : "textWrapping",
              },
      });
    }
    default: {
      const unreachable: never = type;
      return unreachable;
    }
  }
};

type CanonicalAutoformatTrigger = { from: number; to: number; text: string };

/**
 * The rule that `typed`, already committed as typed, completes at the caret of
 * `state`: the marker's removal and the paragraph change as one atomic edit.
 *
 * The typed text is its own history step before the rule, so undoing the rule
 * (or Backspace straight after it) gives back exactly what was typed, the
 * trigger space included.
 */
export const prepareCanonicalAutoformat = (
  session: CanonicalSession,
  state: EditorState,
  typed: CanonicalAutoformatTrigger,
): Result<CanonicalCommit, CanonicalSessionError> | undefined => {
  if (typed.text !== " " || typed.from !== typed.to) return undefined;
  if (!state.selection.empty) return undefined;
  const at = session.projection.addressAt(state.selection.head);
  if (at.isErr()) return undefined;
  const document = readModel(session.document);
  const logical = editorPositionAtPhysicalPosition(document, at.value);
  const address = session.projection.paragraph(logical.blockId);
  if (
    address === undefined ||
    effectiveNumbering(address.source)?.kind === "reference"
  )
    return undefined;
  const candidate = editorParagraphGroupAt(
    document,
    logical.story,
    logical.blockId,
  );
  const group =
    candidate !== undefined && candidate.blockId === logical.blockId
      ? candidate
      : undefined;
  if (group === undefined) panic("Autoformat lost its logical paragraph");
  const source = address.source;
  const prefix = group.text.slice(0, logical.offset);
  const requests = listRequestsForMarker(prefix);
  const heading = /^(?<hashes>#{1,6}) $/u.exec(prefix)?.groups?.["hashes"];
  if (requests === null && heading === undefined) return undefined;
  const start = physicalPositionAtEditorOffset(document, {
    ...logical,
    offset: 0,
  });
  const request = requests?.at(0);
  const styleId = `Heading${heading?.length ?? 1}`;
  if (request === undefined && !session.hasStyle(styleId)) return undefined;
  let paragraphIntent: EditorIntent;
  if (request === undefined) {
    paragraphIntent = {
      type: "formatParagraph",
      at: start,
      patch: { styleId },
    };
  } else {
    const positions = paragraphPositions(session.projection, [source]);
    if (positions.isErr()) return undefined;
    paragraphIntent = numberingIntent(session, positions.value, request);
  }
  return session.prepareIntents(state, {
    intents: [
      { type: "replaceText", from: start, to: at.value, text: "" },
      paragraphIntent,
    ],
  });
};

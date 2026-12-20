/**
 * Endnote areas (ECMA-376 §17.11).
 *
 * Endnotes are not reserved per page the way footnotes are. `w:pos` puts them
 * after the last body block of the document (`docEnd`, the default) or of each
 * section (`sectEnd`), where they paginate as body content does: they are
 * spliced into the body's block list and the same measure and paginate path
 * places them. Each area opens with the `w:separator` endnote story, and every
 * page it continues onto opens with the `w:continuationSeparator` story, as
 * the endnotes part holds them (§17.11.23): their paragraphs take their
 * spacing from the cascade like any other. A part without one of them opens
 * with the story a package is written with: one paragraph, no space after,
 * single line spacing, holding the separator mark.
 *
 * A note's blocks carry positions in the note's own document, so they are
 * stripped of them before joining the body flow: a click, a caret or a
 * selection in the body must never resolve into a note. The painted note is
 * addressed by its story instead, which is what the note editor opens.
 */

import { panic } from "better-result";

import { formatOoxmlCounter } from "../../docx/ooxmlCounterFormatter";
import { calculateColumnWidths } from "../../layout-engine/paginator";
import {
  type ResolvedFlowBlock,
  resolveEffectiveParagraphSpacingTree,
} from "../../layout-engine/paragraphSpacing";
import {
  type FlowBlock,
  type Measure,
  type NoteAreaLayout,
  type NoteSeparatorKind,
  type ParagraphBlock,
  type ParagraphMeasure,
  stripFlowBlockPmAnchors,
} from "../../layout-engine/types";
import {
  getMargins,
  getPageSize,
  type GutterSettings,
} from "../../paged-layout/sectionGeometry";
import type {
  BlockContent,
  Endnote,
  EndnotePosition,
  EndnoteProperties,
  SectionProperties,
} from "../../types/document";
import type { NoteStoryKey } from "../../types/editor-story";
import { getColumns } from "../sectionColumns";
import {
  collectEndnoteRefs,
  computeNoteDisplayNumbers,
  type ConvertFootnoteOptions,
  convertNoteStoryToFlowBlocks,
  type MeasureBlocksFn,
  measureNoteStory,
  noteStoryBlocks,
} from "./footnoteLayout";

type EndnoteNumberingInput = {
  blocks: readonly FlowBlock[];
  endnotes: readonly Endnote[] | undefined;
  sections: readonly (SectionProperties | undefined)[];
  defaults: EndnoteProperties | undefined;
};

/** Use the referring section's settings even when a later section displays the note. */
export function resolveEndnoteNumbering({
  blocks,
  endnotes,
  sections,
  defaults,
}: EndnoteNumberingInput) {
  const displayTexts = new Map<number, string>();
  if (!endnotes?.length) {
    return { displayNumbers: new Map<number, number>(), displayTexts };
  }

  const referenceSections = firstReferenceSections(blocks);
  const displayNumbers = computeNoteDisplayNumbers(endnotes, [
    ...referenceSections.keys(),
  ]);
  let activeSection: number | undefined;
  let nextNumber = 1;
  for (const noteId of displayNumbers.keys()) {
    const section =
      referenceSections.get(noteId) ??
      panic("Missing endnote reference section");
    const properties = sections[section]?.endnotePr;
    const start = properties?.numStart ?? defaults?.numStart ?? 1;
    const restart = properties?.numRestart ?? defaults?.numRestart;
    if (
      activeSection === undefined ||
      (section !== activeSection && restart === "eachSect")
    ) {
      nextNumber = start;
    }
    activeSection = section;
    displayNumbers.set(noteId, nextNumber);
    displayTexts.set(
      noteId,
      formatOoxmlCounter(
        nextNumber,
        properties?.numFmt ?? defaults?.numFmt ?? "lowerRoman",
      ),
    );
    nextNumber += 1;
  }
  return { displayNumbers, displayTexts };
}

/** A story an endnote area stacks: its separator, or one of its notes. */
type AreaStory = {
  note: (NoteStoryKey & { kind: "endnote" }) | undefined;
  blocks: FlowBlock[];
};

/** One endnote area and the body position it follows. */
type EndnoteArea = {
  /**
   * The body `sectionBreak` block the area precedes, counted from zero; `null`
   * places it after the last body block.
   */
  beforeSectionBreak: number | null;
  blocks: ResolvedFlowBlock[];
  measures: Measure[];
};

export type PreparedEndnoteAreas = {
  areas: readonly EndnoteArea[];
  noteAreas: NoteAreaLayout;
  /** The endnote each area content block belongs to, by block id. */
  noteStoryByBlockId: ReadonlyMap<string, NoteStoryKey>;
};

export type PrepareEndnoteAreasInput = {
  /** The body's top-level flow blocks, markers already renumbered. */
  blocks: readonly FlowBlock[];
  endnotes: readonly Endnote[] | undefined;
  /** Endnote `w:id` → reference-order number, as the body markers show it. */
  displayNumbers: ReadonlyMap<number, number>;
  /** Endnote `w:id` → the formatted number the body marker shows. */
  displayTexts: ReadonlyMap<number, string>;
  position: EndnotePosition;
  /**
   * Section properties by section index: `w:noEndnote`, and the column width
   * an area wraps to in the section it follows.
   */
  sections: readonly (SectionProperties | undefined)[];
  /** Which margin each section's gutter joins. */
  gutterSettings: GutterSettings | undefined;
  /** The endnotes part's `w:separator` and `w:continuationSeparator` stories. */
  separatorStories: {
    separator: Endnote | undefined;
    continuationSeparator: Endnote | undefined;
  };
  options: ConvertFootnoteOptions & { measureBlocks: MeasureBlocksFn };
};

/**
 * The separator story a notes part is written with (folio writes it too), for
 * a part that holds none:
 * `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>`
 * around the mark run, in the document's default paragraph style.
 */
const SEPARATOR_STORY: BlockContent[] = [
  {
    type: "paragraph",
    formatting: { spaceAfter: 0, lineSpacing: 240, lineSpacingRule: "auto" },
    content: [],
  },
];

/**
 * Convert and measure every referenced endnote into the areas `w:pos` asks
 * for. `undefined` when no reference names a note, so a document without
 * endnotes lays out exactly as it did before.
 */
export function prepareEndnoteAreas(
  input: PrepareEndnoteAreasInput,
): PreparedEndnoteAreas | undefined {
  const notesById = new Map<number, Endnote>();
  for (const note of input.endnotes ?? []) {
    if (note.noteType === "normal") {
      notesById.set(note.id, note);
    }
  }
  if (notesById.size === 0 || input.displayNumbers.size === 0) {
    return undefined;
  }

  const finalSection = countSectionBreaks(input.blocks);
  const referenceSection = firstReferenceSections(input.blocks);
  // `displayNumbers` is in reference order, which is the order notes appear in.
  const notesBySection = new Map<number, number[]>();
  for (const noteId of input.displayNumbers.keys()) {
    if (!notesById.has(noteId)) {
      continue;
    }
    const section =
      input.position === "sectEnd"
        ? collectingSection(
            referenceSection.get(noteId) ?? finalSection,
            finalSection,
            input,
          )
        : finalSection;
    const noteIds = notesBySection.get(section) ?? [];
    noteIds.push(noteId);
    notesBySection.set(section, noteIds);
  }

  const separatorBlockIds = new Map<string, NoteSeparatorKind>();
  const noteStoryByBlockId = new Map<string, NoteStoryKey>();
  const areas: EndnoteArea[] = [];

  for (const [section, noteIds] of [...notesBySection].sort(
    ([left], [right]) => left - right,
  )) {
    const width = endnoteAreaWidth(
      section === finalSection
        ? input.sections.at(-1)
        : input.sections[section],
      input.gutterSettings,
    );
    const areaKey = `endnote-area-${String(section)}`;
    const separatorId = `${areaKey}-separator`;
    const separator = separatorStoryBlocks(
      separatorId,
      input.separatorStories.separator,
      input.options,
    );
    // The separator never ends a page on its own: it travels with the first note.
    for (const block of separator) {
      if (block.kind === "paragraph") {
        block.attrs = { ...block.attrs, keepNext: true };
      }
    }
    separatorBlockIds.set(separatorId, "separator");
    const stories: AreaStory[] = [{ note: undefined, blocks: separator }];
    for (const noteId of noteIds) {
      const note = notesById.get(noteId)!; // SAFETY: filtered above
      stories.push({
        note: { kind: "endnote", noteId },
        blocks: noteStoryBlocks(note, input.displayNumbers.get(noteId) ?? 0, {
          ...input.options,
          displayText: input.displayTexts.get(noteId) ?? String(noteId),
        }),
      });
    }
    // The area's spacing resolves across its stories, as the painter reads
    // it. Each story is measured from that resolution with its own fields,
    // before its blocks leave its positions behind.
    const resolved = resolveEffectiveParagraphSpacingTree(
      stories.flatMap(({ blocks }) => blocks),
    );
    const measures: Measure[] = [];
    const blocks: FlowBlock[] = [];
    let start = 0;
    for (const { note, blocks: storyBlocks } of stories) {
      const slice = resolved.slice(start, start + storyBlocks.length);
      start += storyBlocks.length;
      measures.push(...measureNoteStory(slice, width, input.options, note));
      if (note === undefined) {
        blocks.push(...slice);
        continue;
      }
      for (const [index, block] of slice.entries()) {
        const id = `endnote-${String(note.noteId)}-${String(index)}`;
        blocks.push(withId(stripFlowBlockPmAnchors(block), id));
        noteStoryByBlockId.set(id, note);
      }
    }
    areas.push({
      beforeSectionBreak: section === finalSection ? null : section,
      // Ids and positions do not take part in resolving spacing, so the
      // renamed blocks resolve as the measured ones did.
      blocks: resolveEffectiveParagraphSpacingTree(blocks),
      measures,
    });
  }

  const continuationSeparator = continuationSeparatorParagraph(
    "endnote-continuation-separator",
    input.separatorStories.continuationSeparator,
    endnoteAreaWidth(input.sections.at(-1), input.gutterSettings),
    input.options,
  );
  separatorBlockIds.set(
    String(continuationSeparator.block.id),
    "continuationSeparator",
  );

  return {
    areas,
    noteAreas: { separatorBlockIds, noteStoryByBlockId, continuationSeparator },
    noteStoryByBlockId,
  };
}

/**
 * The body blocks with each endnote area in place: before the section break
 * that ends the section it follows, or after the last body block.
 */
export function spliceEndnoteAreas(
  blocks: ResolvedFlowBlock[],
  measures: Measure[],
  prepared: PreparedEndnoteAreas | undefined,
): { blocks: ResolvedFlowBlock[]; measures: Measure[] } {
  if (prepared === undefined || prepared.areas.length === 0) {
    return { blocks, measures };
  }
  const areasByBreak = new Map<number, EndnoteArea>();
  let documentEndArea: EndnoteArea | undefined;
  for (const area of prepared.areas) {
    if (area.beforeSectionBreak === null) {
      documentEndArea = area;
    } else {
      areasByBreak.set(area.beforeSectionBreak, area);
    }
  }

  // An area sits before a section break or after the last block, so no
  // body paragraph's spacing resolves against it, and a note is a story of
  // its own: the spliced flow is resolved as its parts are.
  const splicedBlocks: ResolvedFlowBlock[] = [];
  const splicedMeasures: Measure[] = [];
  let sectionBreakIndex = 0;
  for (const [index, block] of blocks.entries()) {
    if (block.kind === "sectionBreak") {
      const area = areasByBreak.get(sectionBreakIndex);
      if (area !== undefined) {
        splicedBlocks.push(...area.blocks);
        splicedMeasures.push(...area.measures);
      }
      sectionBreakIndex += 1;
    }
    splicedBlocks.push(block);
    splicedMeasures.push(measures[index]!); // SAFETY: one measure per body block
  }
  if (documentEndArea !== undefined) {
    splicedBlocks.push(...documentEndArea.blocks);
    splicedMeasures.push(...documentEndArea.measures);
  }
  return { blocks: splicedBlocks, measures: splicedMeasures };
}

/**
 * The endnotes a `docEnd` area collects after the body's last block, for
 * `toFlowBlocks`' `trailingEndnoteIds`. Empty for `sectEnd`, whose final area
 * depends on where the references fall.
 */
export function trailingEndnoteIds(
  endnotes: readonly Endnote[] | undefined,
  position: EndnotePosition,
): ReadonlySet<number> {
  if (position !== "docEnd") {
    return new Set();
  }
  return new Set(
    (endnotes ?? []).flatMap((note) =>
      note.noteType === "normal" ? [note.id] : [],
    ),
  );
}

/** `w:pos` for the document: the settings value, else the final section's. */
export function resolveEndnotePosition(
  settingsPosition: EndnotePosition | undefined,
  finalSection: SectionProperties | undefined,
): EndnotePosition {
  return settingsPosition ?? finalSection?.endnotePr?.position ?? "docEnd";
}

/** The first column's width in a section: what an endnote area there wraps to. */
export function endnoteAreaWidth(
  section: SectionProperties | undefined,
  gutterSettings: GutterSettings | undefined,
): number {
  const pageSize = getPageSize(section);
  const margins = getMargins(section, gutterSettings);
  const [firstColumn] = calculateColumnWidths(
    pageSize.w,
    margins.left,
    margins.right,
    getColumns(section) ?? { count: 1, gap: 0 },
  );
  return firstColumn ?? pageSize.w - margins.left - margins.right;
}

function countSectionBreaks(blocks: readonly FlowBlock[]): number {
  let count = 0;
  for (const block of blocks) {
    if (block.kind === "sectionBreak") {
      count += 1;
    }
  }
  return count;
}

/** The section each endnote is first referenced in. */
function firstReferenceSections(
  blocks: readonly FlowBlock[],
): Map<number, number> {
  const sections = new Map<number, number>();
  let section = 0;
  for (const block of blocks) {
    if (block.kind === "sectionBreak") {
      section += 1;
      continue;
    }
    for (const { endnoteId } of collectEndnoteRefs([block])) {
      if (!sections.has(endnoteId)) {
        sections.set(endnoteId, section);
      }
    }
  }
  return sections;
}

/**
 * The section whose end collects a note referenced in `section`: a section
 * with `w:noEndnote` passes its endnotes on to the next section that shows
 * them, and the document's end collects whatever is left.
 */
function collectingSection(
  section: number,
  finalSection: number,
  input: PrepareEndnoteAreasInput,
): number {
  let target = section;
  while (target < finalSection && input.sections[target]?.noEndnote === true) {
    target += 1;
  }
  return target;
}

/**
 * A separator story's blocks, converted as a note's text is, the first named
 * `id` (the paragraph whose first line the rule crosses). The default story
 * stands in for a part without one, or with one that does not open with a
 * paragraph.
 */
function separatorStoryBlocks(
  id: string,
  story: Endnote | undefined,
  options: ConvertFootnoteOptions,
): [ParagraphBlock, ...FlowBlock[]] {
  const converted = convertNoteStoryToFlowBlocks(
    story?.content ?? SEPARATOR_STORY,
    options,
  ).flowBlocks.map((block) => stripFlowBlockPmAnchors(block));
  const [first, ...rest] = converted;
  if (first?.kind !== "paragraph") {
    return story === undefined
      ? [{ kind: "paragraph", id, runs: [{ kind: "text", text: "" }] }]
      : separatorStoryBlocks(id, undefined, options);
  }
  return [
    { ...first, id },
    ...rest.map((block, index) => withId(block, `${id}-${String(index + 1)}`)),
  ];
}

/**
 * The paragraph a page opens with while an endnote area continues onto it:
 * the continuation separator story's first paragraph, measured as a note's
 * text is.
 */
function continuationSeparatorParagraph(
  id: string,
  story: Endnote | undefined,
  width: number,
  options: ConvertFootnoteOptions & { measureBlocks: MeasureBlocksFn },
): { block: ParagraphBlock; measure: ParagraphMeasure } {
  const [block] = resolveEffectiveParagraphSpacingTree(
    separatorStoryBlocks(id, story, options).slice(0, 1),
  );
  if (block?.kind !== "paragraph") {
    panic("An endnote separator story must open with a paragraph");
  }
  const [measure] = measureNoteStory([block], width, options, undefined);
  if (measure?.kind !== "paragraph") {
    panic("An endnote separator paragraph must measure as a paragraph");
  }
  return { block, measure };
}

function withId(block: FlowBlock, id: string): FlowBlock {
  return { ...block, id };
}

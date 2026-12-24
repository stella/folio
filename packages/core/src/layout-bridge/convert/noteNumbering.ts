/**
 * Footnote and endnote numbering (ECMA-376 §17.11).
 *
 * Both kinds count the same way: a note takes the next ordinal of the range its
 * section restarts in, and shows `w:numStart` counted on from it, in the
 * section's `w:numFmt`. The ordinal of a section that does not restart is the
 * note's place in the whole document, so the notes of a restarting section
 * between two others still count towards the later one.
 *
 * A reference with `w:customMarkFollows` (§17.11.14, §17.11.7) shows the sign
 * its run holds and takes no ordinal; the note takes its ordinal at its first
 * automatic reference.
 *
 * Only the section's own properties number its notes; the settings part's note
 * properties do not reach a section that states none.
 */

import { counterFormatOf } from "../../docx/numberingParser";
import { formatOoxmlCounter } from "../../docx/ooxmlCounterFormatter";
import type { FlowBlock } from "../../layout-engine/types";
import type {
  Endnote,
  Footnote,
  NumberFormat,
  SectionProperties,
} from "../../types/document";
import { collectNoteRefs, NOTE_MARK_SOURCE } from "./noteReferences";
import type { NoteMarkSource } from "./noteReferences";

type NoteKind = Footnote["type"] | Endnote["type"];

/** How one note is identified, in the body and in front of its own text. */
export type NoteLabel = {
  /**
   * `automatic`: an automatic reference and the note's own mark show `text`.
   * `custom`: every reference holds its own sign as text, and so does the note.
   * Only a `w:footnoteRef`/`w:endnoteRef` left in such a note shows `text`, the
   * number the next automatic note takes.
   */
  source: NoteMarkSource;
  text: string;
};

/** Note `w:id` → label, in the order the body first references the notes. */
export type NoteLabels = ReadonlyMap<number, NoteLabel>;

const NOTE_KINDS = {
  footnote: {
    idKey: "footnoteRefId",
    propertiesKey: "footnotePr",
    defaultFormat: "decimal",
  },
  endnote: {
    idKey: "endnoteRefId",
    propertiesKey: "endnotePr",
    defaultFormat: "lowerRoman",
  },
} as const satisfies Record<
  NoteKind,
  {
    idKey: "footnoteRefId" | "endnoteRefId";
    propertiesKey: "footnotePr" | "endnotePr";
    defaultFormat: NumberFormat;
  }
>;

type ResolveNoteLabelsOptions = {
  kind: NoteKind;
  /** The body's top-level flow blocks. */
  blocks: readonly FlowBlock[];
  notes: readonly Pick<Footnote | Endnote, "id" | "noteType">[] | undefined;
  /** Section properties by section index. */
  sections: readonly (SectionProperties | undefined)[];
};

/**
 * Label every note the body references, by reference order: `w:id` values may
 * be non-contiguous or out of document order. Separator stories and references
 * to missing notes take no label and no ordinal.
 */
export const resolveNoteLabels = ({
  kind,
  blocks,
  notes,
  sections,
}: ResolveNoteLabelsOptions): NoteLabels => {
  const labels = new Map<number, NoteLabel>();
  const numberable = new Set<number>();
  for (const note of notes ?? []) {
    if (note.noteType === "normal") {
      numberable.add(note.id);
    }
  }
  if (numberable.size === 0) {
    return labels;
  }

  const { idKey, propertiesKey, defaultFormat } = NOTE_KINDS[kind];
  let section = 0;
  let inDocument = 0;
  let inSection = 0;
  for (const block of blocks) {
    if (block.kind === "sectionBreak") {
      section += 1;
      inSection = 0;
      continue;
    }
    for (const { noteId, mark } of collectNoteRefs([block], idKey)) {
      const known = labels.get(noteId);
      if (
        !numberable.has(noteId) ||
        (known !== undefined &&
          (known.source === NOTE_MARK_SOURCE.automatic ||
            mark === known.source))
      ) {
        continue;
      }
      const properties = sections[section]?.[propertiesKey];
      const { numRestart = "continuous", numStart = 1 } = properties ?? {};
      // A page restart needs the pages, which the marks' own widths decide:
      // until layout feeds them back, it counts from the section's start.
      const ordinal = numRestart === "continuous" ? inDocument : inSection;
      const { numFmt = defaultFormat, numFmtFormat } = properties ?? {};
      const format = counterFormatOf({
        numFmt,
        ...(numFmtFormat === undefined ? {} : { numFmtFormat }),
      });
      labels.set(noteId, {
        source: mark,
        text: formatOoxmlCounter(ordinal + numStart, format),
      });
      if (mark === NOTE_MARK_SOURCE.automatic) {
        inDocument += 1;
        inSection += 1;
      }
    }
  }
  return labels;
};

/** What one reference shows for its note: a custom sign is text of its own. */
export const shownReferenceMark = (
  reference: NoteMarkSource,
  { text }: Pick<NoteLabel, "text">,
): string => (reference === NOTE_MARK_SOURCE.custom ? "" : text);

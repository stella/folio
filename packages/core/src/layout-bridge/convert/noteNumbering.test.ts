/**
 * Note marks as a reader sees them, from a package: in the body, and in front
 * of the note's own text.
 */

import { beforeEach, describe, expect, test } from "bun:test";

import { createDocx } from "../../docx/rezip";
import { layoutDocxHeadless } from "../../headless-layout";
import { installFixedWidthProvider } from "../../layout-engine/measure/__tests__/fixedWidthProvider";
import type { FlowBlock } from "../../layout-engine/types";
import type {
  Document,
  Endnote,
  Footnote,
  FootnoteProperties,
  Paragraph,
  Run,
} from "../../types/document";
import { createEmptyDocument } from "../../utils/createDocument";

beforeEach(() => {
  installFixedWidthProvider();
});

type NoteKind = "footnote" | "endnote";
/** One note: the sign its reference holds, or `null` for an automatic number. */
type NoteSpec = {
  sign: string | null;
  /** A second reference to the same note, in the next paragraph. */
  again?: Pick<NoteSpec, "sign">;
};
type SectionSpec = {
  properties: Pick<FootnoteProperties, "numFmt" | "numStart" | "numRestart">;
  notes: readonly NoteSpec[];
};

const textRun = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const noteText = (kind: NoteKind, { sign, again }: NoteSpec): Paragraph[] => [
  {
    type: "paragraph",
    content: [
      sign === null || again?.sign === null
        ? { type: "run", content: [{ type: "noteMarker", kind }] }
        : textRun(sign),
      textRun(" note"),
    ],
  },
];

const bodyParagraph = (
  kind: NoteKind,
  { sign }: NoteSpec,
  id: number,
): Paragraph => {
  const type = kind === "footnote" ? "footnoteRef" : "endnoteRef";
  return {
    type: "paragraph",
    content: [
      textRun("body"),
      {
        type: "run",
        content:
          sign === null
            ? [{ type, id }]
            : [
                { type, id, customMarkFollows: true },
                { type: "text", text: sign },
              ],
      },
    ],
  };
};

const packageOf = (
  kind: NoteKind,
  sections: readonly SectionSpec[],
): Document => {
  const document = createEmptyDocument();
  const body = document.package.document;
  const base = body.finalSectionProperties ?? {};
  const footnotes: Footnote[] = [];
  const endnotes: Endnote[] = [];
  const paragraphs: Paragraph[] = [];
  for (const [index, { properties, notes }] of sections.entries()) {
    for (const note of notes) {
      const id = paragraphs.length + 1;
      const content = noteText(kind, note);
      if (kind === "footnote") {
        footnotes.push({ type: kind, id, noteType: "normal", content });
      } else {
        endnotes.push({ type: kind, id, noteType: "normal", content });
      }
      paragraphs.push(bodyParagraph(kind, note, id));
      if (note.again !== undefined) {
        paragraphs.push(bodyParagraph(kind, note.again, id));
      }
    }
    const sectionProperties =
      kind === "footnote"
        ? { ...base, footnotePr: properties }
        : { ...base, endnotePr: properties };
    const last = paragraphs.at(-1);
    if (index === sections.length - 1) {
      body.finalSectionProperties = sectionProperties;
    } else if (last !== undefined) {
      last.sectionProperties = sectionProperties;
    }
  }
  body.content = paragraphs;
  if (kind === "footnote") {
    document.package.footnotes = footnotes;
  } else {
    document.package.endnotes = endnotes;
  }
  return document;
};

const blockText = (block: FlowBlock | undefined): string =>
  block?.kind === "paragraph"
    ? block.runs.map((run) => (run.kind === "text" ? run.text : "")).join("")
    : "";

const shownMarks = async (kind: NoteKind, sections: readonly SectionSpec[]) => {
  const result = await layoutDocxHeadless(
    await createDocx(packageOf(kind, sections)),
    { pageGap: 0 },
  );
  if (result.isErr()) {
    throw result.error;
  }
  const { blockLookup, furniture } = result.value;
  const placed = [...blockLookup.values()];
  const body = placed.flatMap(({ block, noteStory }) => {
    const text = blockText(block);
    return noteStory === undefined && text.startsWith("body")
      ? [text.slice("body".length)]
      : [];
  });
  const notes =
    kind === "footnote"
      ? [...(furniture.footnoteContentById?.values() ?? [])].map(({ blocks }) =>
          blockText(blocks[0]),
        )
      : placed.flatMap(({ block, noteStory }) =>
          noteStory === undefined ? [] : [blockText(block)],
        );
  return { body, notes: notes.map((text) => text.replace(/ note$/u, "")) };
};

const automatic: NoteSpec = { sign: null };

describe.each(["footnote", "endnote"] as const)("%s marks", (kind) => {
  test("a note with its own sign shows only the sign and uses up no number", async () => {
    const shown = await shownMarks(kind, [
      {
        properties: { numFmt: "decimal" },
        notes: [automatic, { sign: "*" }, automatic, { sign: "††" }, automatic],
      },
    ]);
    const expected = ["1", "*", "2", "††", "3"];
    expect(shown).toEqual({ body: expected, notes: expected });
  });

  test("each reference shows its own mark, in either order", async () => {
    const shown = await shownMarks(kind, [
      {
        properties: { numFmt: "decimal" },
        notes: [
          { sign: "*", again: automatic },
          { sign: null, again: { sign: "†" } },
          automatic,
        ],
      },
    ]);
    expect(shown).toEqual({
      body: ["*", "1", "2", "†", "3"],
      notes: ["1", "2", "3"],
    });
  });

  test("each section shows its own format, start and restart", async () => {
    const two = [automatic, automatic];
    const shown = await shownMarks(kind, [
      { properties: { numFmt: "decimal" }, notes: two },
      { properties: { numFmt: "lowerRoman", numStart: 3 }, notes: two },
      {
        properties: {
          numFmt: "upperLetter",
          numStart: 5,
          numRestart: "eachSect",
        },
        notes: two,
      },
      { properties: { numFmt: "decimal" }, notes: two },
      {
        properties: { numFmt: "chicago", numRestart: "eachSect" },
        notes: two,
      },
    ]);
    const expected = ["1", "2", "v", "vi", "E", "F", "7", "8", "*", "†"];
    expect(shown).toEqual({ body: expected, notes: expected });
  });
});

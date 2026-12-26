import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { FlowBlock, TextRun } from "../../layout-engine/types";
import type { SectionProperties } from "../../types/document";
import { resolveNoteLabels } from "./noteNumbering";
import { NOTE_MARK_SOURCE } from "./noteReferences";
import type { NoteMarkSource } from "./noteReferences";

const RESTARTS = [undefined, "continuous", "eachSect"] as const;

const markArbitrary = fc.constantFrom(...Object.values(NOTE_MARK_SOURCE));

const sectionArbitrary = fc.record({
  restart: fc.constantFrom(...RESTARTS),
  start: fc.option(fc.integer({ min: 1, max: 40 }), { nil: undefined }),
  refs: fc.array(
    fc.record({
      mark: markArbitrary,
      repeated: fc.option(markArbitrary, { nil: undefined }),
    }),
    { maxLength: 5 },
  ),
});

const KINDS = [
  { kind: "footnote", idKey: "footnoteRefId", propertiesKey: "footnotePr" },
  { kind: "endnote", idKey: "endnoteRefId", propertiesKey: "endnotePr" },
] as const;

const referenceRun = (
  idKey: (typeof KINDS)[number]["idKey"],
  id: number,
  mark: NoteMarkSource,
): TextRun => {
  const run: TextRun = { kind: "text", text: String(id), [idKey]: id };
  if (mark === NOTE_MARK_SOURCE.custom) {
    run.noteMarkSource = mark;
  }
  return run;
};

describe("note numbering", () => {
  test(
    "a note shows its place in its range counted on from the section's start",
    async () => {
      await assertProperty(
        fc.property(
          fc.constantFrom(...KINDS),
          fc.array(sectionArbitrary, { minLength: 1, maxLength: 5 }),
          ({ kind, idKey, propertiesKey }, sections) => {
            const blocks: FlowBlock[] = [];
            const placed: { id: number; section: number; custom: boolean }[] =
              [];
            for (const [section, { refs }] of sections.entries()) {
              for (const { mark, repeated } of refs) {
                // Ids run against reference order: only the order may count.
                const id = 1000 - placed.length;
                const marks = [mark, repeated].filter(
                  (reference) => reference !== undefined,
                );
                const custom = !marks.includes(NOTE_MARK_SOURCE.automatic);
                const runs = marks.map((reference) =>
                  referenceRun(idKey, id, reference),
                );
                blocks.push({ kind: "paragraph", id: `p${String(id)}`, runs });
                placed.push({ id, section, custom });
              }
              if (section < sections.length - 1) {
                blocks.push({
                  kind: "sectionBreak",
                  id: `break${String(section)}`,
                });
              }
            }

            const labels = resolveNoteLabels({
              kind,
              blocks,
              notes: placed
                .map(({ id }) => ({ id, noteType: "normal" as const }))
                .toReversed(),
              sections: sections.map(
                ({ restart, start }): SectionProperties => ({
                  [propertiesKey]: {
                    numFmt: "decimal",
                    ...(restart === undefined ? {} : { numRestart: restart }),
                    ...(start === undefined ? {} : { numStart: start }),
                  },
                }),
              ),
            });

            expect([...labels.keys()]).toEqual(placed.map(({ id }) => id));
            for (const [index, { id, section, custom }] of placed.entries()) {
              const { restart, start = 1 } = sections[section] ?? {};
              const numberedBefore = placed
                .slice(0, index)
                .filter(
                  (other) =>
                    !other.custom &&
                    (restart !== "eachSect" || other.section === section),
                ).length;
              expect(labels.get(id)).toEqual({
                source: custom
                  ? NOTE_MARK_SOURCE.custom
                  : NOTE_MARK_SOURCE.automatic,
                text: String(numberedBefore + start),
              });
            }
          },
        ),
        { id: "notes count on from their section's start" },
      );
    },
    propertyTestTimeout(30_000),
  );
});

import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import {
  type Document,
  NO_READER_CAPTURES,
  type Paragraph,
} from "../../../model/document";
import { DOCUMENT_OP_SCHEMA_VERSION } from "../../types";
import { dependentChanges } from "../dependentContent";
import { createSequencer } from "../sequencer";

test(
  "own changes and equivalent rebuilds leave a decision available",
  async () => {
    await assertProperty(
      fc.property(
        fc.constantFrom("footnote" as const, "endnote" as const),
        fc.constantFrom("accept" as const, "reject" as const),
        fc.array(fc.constantFrom("x", "β", "中", "🙂", " "), {
          minLength: 1,
          maxLength: 8,
        }),
        (kind, decision, letters) => {
          const note: Paragraph = {
            type: "paragraph",
            paraId: "00000002",
            content: [
              { type: "run", content: [{ type: "text", text: "net" }] },
            ],
          };
          const host: Paragraph = {
            type: "paragraph",
            paraId: "00000001",
            content: [
              {
                type: decision === "reject" ? "insertion" : "deletion",
                info: { id: 7, author: "author", date: "2026-01-01T00:00:00Z" },
                content: [
                  {
                    type: "run",
                    content: [
                      {
                        type:
                          kind === "footnote" ? "footnoteRef" : "endnoteRef",
                        id: 1,
                      },
                    ],
                  },
                ],
              },
            ],
          };
          const doc: Document = {
            package: {
              readerCaptures: NO_READER_CAPTURES,
              document: { content: [host] },
            },
          };
          if (kind === "footnote")
            doc.package.footnotes = [{ type: kind, id: 1, content: [note] }];
          else doc.package.endnotes = [{ type: kind, id: 1, content: [note] }];
          const room = createSequencer(doc);
          const common = {
            actor: "A",
            schema: DOCUMENT_OP_SCHEMA_VERSION,
          } as const;
          for (const text of letters) {
            const at = {
              story: { kind, id: 1 },
              blockId: "00000002",
              offset: 0,
            };
            expect(
              room.submit({
                ...common,
                opId: "edit" + room.headRev,
                baseRev: room.headRev,
                ops: [{ type: "insertText", at, text, runProps: "inherit" }],
              }).type,
            ).toBe("ack");
          }
          const delta = dependentChanges(
            room.document,
            structuredClone(room.document),
          );
          expect(delta.changed).toEqual([]);
          expect(delta.removed.size).toBe(0);
          expect(
            room.submit({
              ...common,
              baseRev: 0,
              opId: "review",
              ops: [
                {
                  type: "resolveRevision",
                  revisionIds: [7],
                  story: "main",
                  decision,
                },
              ],
            }).type,
          ).toBe("ack");
        },
      ),
      {
        id: "room decisions preserve actor ownership across rebuilt stories",
        numRuns: 100,
      },
    );
  },
  propertyTestTimeout(30000),
);

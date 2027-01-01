import { expect, spyOn, test } from "bun:test";

import type { BookmarkEnd } from "../../model/content";
import type { Document } from "../../model/document";
import { applyDocumentOp } from "../apply";
import * as equality from "../equality";
import * as keptCut from "../keptCut";
import type { TrackedWrapper } from "../review";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const change = (
  type: "insertion" | "deletion",
  id: number,
): TrackedWrapper => ({
  type,
  info: {
    id,
    author: "A",
    date: new Date(Date.UTC(2026, 0, 1, 0, 0, id)).toISOString(),
  },
  content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
});

const removals: ["insertion" | "deletion", RevisionDecision][] = [
  ["insertion", REVISION_DECISIONS.REJECT],
  ["deletion", REVISION_DECISIONS.ACCEPT],
];

test.each(removals)(
  "removing four times as many changes (%s, %s) from a paragraph takes linear comparisons",
  (type, decision) => {
    const compared = spyOn(equality, "structurallyEqual");
    const work = (count: number): number => {
      const document: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                paraId: "00000001",
                content: Array.from({ length: count }, (_, index) =>
                  change(type, index + 1),
                ),
              },
            ],
          },
        },
      };
      compared.mockClear();
      const applied = applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: Array.from({ length: count }, (_, index) => index + 1),
        decision,
      });
      if (applied.isErr()) throw applied.error;
      const [paragraph] = applied.value.document.package.document.content;
      expect(paragraph).toMatchObject({ type: "paragraph", content: [] });
      return compared.mock.calls.length;
    };
    try {
      const small = work(32);
      expect(work(128)).toBeLessThanOrEqual(5 * small + 5);
    } finally {
      compared.mockRestore();
    }
  },
);

const keptMarkerCases: [
  side: "before" | "after",
  dates: "same" | "alternating",
][] = [
  ["before", "same"],
  ["before", "alternating"],
  ["after", "same"],
  ["after", "alternating"],
];

test.each(keptMarkerCases)(
  "resolving a change beside four times as many kept markers (%s, %s dates) takes linear scans",
  (side, dates) => {
    const checked = spyOn(keptCut, "keptCutHeldBy");
    const work = (count: number): number => {
      const markers: BookmarkEnd[] = Array.from({ length: count }, (_, i) => ({
        type: "bookmarkEnd",
        id: i + 1,
        keptCut: {
          keptFrom:
            dates === "same" || i % 2 === 0
              ? "2026-03-04T05:00:01Z"
              : "2026-03-04T05:00:02Z",
          holders: side === "before" ? { after: 1 } : { before: 1 },
        },
      }));
      const pending: TrackedWrapper = {
        type: "deletion",
        info: { id: 1, author: "A", date: "2026-03-04T05:00:00Z" },
        content: [
          {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [{ type: "run", content: [{ type: "text", text: "x" }] }],
          },
        ],
        resolutionJoins: { before: 0, after: 0, remove: 0 },
      };
      const document: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                paraId: "00000001",
                content:
                  side === "before"
                    ? [...markers, pending]
                    : [pending, ...markers],
              },
            ],
          },
        },
      };
      checked.mockClear();
      const applied = applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [1],
        decision: REVISION_DECISIONS.ACCEPT,
      });
      if (applied.isErr()) throw applied.error;
      const [paragraph] = applied.value.document.package.document.content;
      expect(
        paragraph?.type === "paragraph" ? paragraph.content.length : 0,
      ).toBe(count);
      return checked.mock.calls.length;
    };
    try {
      const small = work(64);
      expect(small).toBeGreaterThan(0);
      expect(work(256)).toBeLessThanOrEqual(5 * small + 5);
    } finally {
      checked.mockRestore();
    }
  },
);

/**
 * A paragraph mark ending a block content control, deleted, joins the bare
 * paragraph after the control once accepted, which goes when it has nothing
 * to bring in. When that paragraph holds only content pending removal, the
 * accepted mark waits on it: accepting the removal then takes the paragraph,
 * rejecting it keeps the paragraph and the break. Every order, with a save
 * and reopen between the decisions, resolves alike; Accept All resolves a
 * record with nothing to show along with the rest.
 */
import { describe, expect, test } from "bun:test";

import type { Document } from "@stll/docx-core/model";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";

type Follower = "deletedWords" | "emptyMoveSource";

const DATE = { mark: "2026-01-01T00:00:00Z", follower: "2026-01-02T00:00:00Z" };

const documentWith = (follower: Follower): Document =>
  ({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "0000000A",
            content: [
              { type: "run", content: [{ type: "text", text: "Opening" }] },
            ],
          },
          {
            type: "blockSdt",
            properties: { sdtType: "richText", id: 1, tag: "clause" },
            content: [
              {
                type: "paragraph",
                paraId: "0000000B",
                content: [
                  { type: "run", content: [{ type: "text", text: "Clause" }] },
                ],
                pPrMark: {
                  kind: "del",
                  info: { id: 3, author: "Marker", date: DATE.mark },
                },
              },
            ],
          },
          {
            type: "paragraph",
            paraId: "0000000C",
            content:
              follower === "deletedWords"
                ? [
                    {
                      type: "deletion",
                      info: { id: 4, author: "Remover", date: DATE.follower },
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "Tail" }],
                        },
                      ],
                    },
                  ]
                : [
                    {
                      type: "moveFrom",
                      info: { id: 4, author: "Remover", date: DATE.follower },
                      content: [
                        {
                          type: "hyperlink",
                          rId: "rId9",
                          href: "https://example.org",
                          children: [],
                        },
                      ],
                    },
                  ],
          },
        ],
      },
    },
  }) as unknown as Document;

const open = async (bytes: ArrayBuffer | Uint8Array) =>
  FolioDocxReviewer.fromBuffer(
    bytes instanceof Uint8Array ? bytes.slice().buffer : bytes.slice(0),
    { author: "Reviewer", session: "canonical" },
  );

const original = async (follower: Follower): Promise<Uint8Array> => {
  const prepared = await prepareCanonicalDocxInput(
    await createDocx(documentWith(follower)),
  );
  if (prepared.isErr()) throw prepared.error;
  return prepared.value;
};

/** Each paragraph's id, the control's bracketed. */
const read = (reviewer: FolioDocxReviewer): string[] =>
  reviewer.toDocument().package.document.content.flatMap((block) => {
    if (block.type === "paragraph") return [block.paraId ?? ""];
    if (block.type !== "blockSdt") return [];
    return block.content.flatMap((inner) =>
      inner.type === "paragraph" ? [`[${inner.paraId ?? ""}]`] : [],
    );
  });

const words = (reviewer: FolioDocxReviewer): string =>
  reviewer.getContentAsText().replace(/^\[[^\]\n]*\]\s*/gmu, "");

type Decision = "accept" | "reject";

const resolved = async (
  steps: readonly (readonly [author: string, decision: Decision])[],
  { reopen }: { reopen: boolean },
): Promise<{ blocks: string[]; words: string }> => {
  let reviewer = await open(await original("deletedWords"));
  for (const [author, decision] of steps) {
    for (const change of reviewer.getChanges())
      if (change.author === author) {
        if (decision === "accept") reviewer.acceptChange(change);
        else reviewer.rejectChange(change);
      }
    // oxlint-disable-next-line no-await-in-loop -- each reopen reads the previous save
    if (reopen) reviewer = await open(await reviewer.toBuffer());
  }
  return { blocks: read(reviewer), words: words(reviewer) };
};

const DECISIONS: readonly (readonly [Decision, Decision])[] = [
  ["accept", "accept"],
  ["accept", "reject"],
  ["reject", "accept"],
  ["reject", "reject"],
];

describe("a deleted mark ending a content control before content pending removal", () => {
  for (const [mark, follower] of DECISIONS)
    for (const reopen of [false, true])
      test(`resolves alike in either order (mark ${mark}ed, removal ${follower}ed${reopen ? ", reopened" : ""})`, async () => {
        const markFirst = await resolved(
          [
            ["Marker", mark],
            ["Remover", follower],
          ],
          { reopen },
        );
        const removalFirst = await resolved(
          [
            ["Remover", follower],
            ["Marker", mark],
          ],
          { reopen },
        );
        expect(markFirst).toEqual(removalFirst);
        // Only both accepted take the paragraph after the control.
        expect(markFirst.blocks).toEqual(
          mark === "accept" && follower === "accept"
            ? ["0000000A", "[0000000B]"]
            : ["0000000A", "[0000000B]", "0000000C"],
        );
      });

  test("only the pending removal remains actionable after accepting the mark", async () => {
    const reviewer = await open(await original("deletedWords"));
    for (const change of reviewer.getChanges())
      if (change.author === "Marker") reviewer.acceptChange(change);
    const reopened = await open(await reviewer.toBuffer());
    for (const current of [reviewer, reopened]) {
      const pending = current.getChanges();
      expect(pending).toHaveLength(1);
      expect(pending.at(0)?.author).toBe("Remover");
      expect(pending.at(0)?.type).not.toBe("paragraphMarkDeleted");
      current.acceptAll();
      expect(current.getChanges()).toEqual([]);
      expect(read(current)).toEqual(["0000000A", "[0000000B]"]);
    }
  });

  for (const decision of ["accept", "reject"] as const)
    test(`bulk ${decision} settles the join even when no visible changes remain`, async () => {
      const reviewer = await open(await original("emptyMoveSource"));
      for (const change of reviewer.getChanges()) reviewer.acceptChange(change);
      const reopened = await open(await reviewer.toBuffer());
      for (const current of [reviewer, reopened]) {
        expect(current.getChanges()).toEqual([]);
        const result =
          decision === "accept" ? current.acceptAll() : current.rejectAll();
        expect(result.resolved).toBe(0);
        expect(result.skipped).toEqual([]);
        expect(read(current)).toEqual(
          decision === "accept"
            ? ["0000000A", "[0000000B]"]
            : ["0000000A", "[0000000B]", "0000000C"],
        );
        const control = current.toDocument().package.document.content.at(1);
        const clause =
          control?.type === "blockSdt" ? control.content.at(0) : undefined;
        expect(clause?.type).toBe("paragraph");
        if (clause?.type === "paragraph")
          expect(clause.pPrMark).toBeUndefined();
      }
    });

  test("Accept All resolves a removal with nothing to show along with the mark", async () => {
    const reviewer = await open(await original("emptyMoveSource"));
    expect(reviewer.getChanges().map(({ type }) => type)).toEqual([
      "paragraphMarkDeleted",
    ]);
    reviewer.acceptAll();
    expect(reviewer.getChanges()).toEqual([]);
    expect(read(reviewer)).toEqual(["0000000A", "[0000000B]"]);
  });
});

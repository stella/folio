import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { FolioDocxReviewer } from "../packages/core/src/ai-edits/headless";
import { ZipArchive } from "../packages/docx-core/src/zip/archive";
import {
  renderFixtureSpec,
  specParaId,
} from "../test/consumer-scenarios/support/fixture-render";
import {
  shrinkFixtureSpec,
  shrinkPayloads,
  type Spend,
} from "../test/consumer-scenarios/support/fixture-shrink";
import {
  bodyParagraphs,
  drawFixtureSpec,
  type FixtureSpec,
  fixtureSpecDigest,
  fixtureSpecFeatures,
  inlinesOf,
  parseFixtureSpec,
} from "../test/consumer-scenarios/support/fixture-spec";
import {
  actionsOf,
  type FlowFile,
  flowId,
  LEGACY_ACTIONS,
  parseFlowFile,
  TARGETED_ACTIONS,
} from "../test/consumer-scenarios/support/flow-file";
import { mutateFlow } from "../test/consumer-scenarios/support/flow-mutate";
import { createRandom } from "../test/consumer-scenarios/support/random";
import { shrinkFlow } from "../test/consumer-scenarios/support/shrink";
import { assertProperty, propertyTestTimeout } from "../test/property-testing";

const open = (bytes: Uint8Array) =>
  FolioDocxReviewer.fromBuffer(
    bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer,
    { author: "Tester", session: "canonical" },
  );

const budget = (maxAttempts = 2_000): Spend => {
  let attempts = 0;
  return {
    spent: () => attempts >= maxAttempts,
    count: () => {
      attempts += 1;
    },
  };
};

/** The features a run of seeds must reach between them. */
const FEATURES = [
  "block-control",
  "bookmark",
  "cell-control",
  "columns",
  "comment",
  "comment-reply",
  "complex-field",
  "even-footer",
  "even-header",
  "external-link",
  "first-footer",
  "first-header",
  "footer",
  "grid-span",
  "header",
  "heading",
  "image",
  "inline-control",
  "internal-link",
  "landscape",
  "move",
  "multi-author",
  "nested-field",
  "nested-table",
  "paragraph-format-change",
  "paragraph-mark",
  "ragged-row",
  "run-format-change",
  "sections",
  "simple-field",
  "spanning-bookmark",
  "stacked-revision",
  "table",
  "title-page",
  "tracked-deletion",
  "tracked-insertion",
  "tracked-row",
  "vertical-merge",
];

describe("fixture grammar", () => {
  test("a seed draws one spec, stored and read back by value", () => {
    const spec = drawFixtureSpec(42);
    expect(drawFixtureSpec(42)).toEqual(spec);
    expect(drawFixtureSpec(43)).not.toEqual(spec);
    const stored = parseFixtureSpec(JSON.parse(JSON.stringify(spec)));
    expect(stored).toEqual(spec);
    expect(fixtureSpecDigest(stored)).toBe(fixtureSpecDigest(spec));
    expect(() => parseFixtureSpec({ version: 2 })).toThrow(TypeError);
  });

  test("sixty seeds reach every feature the grammar has", () => {
    const seen = new Set<string>();
    for (let seed = 1; seed <= 60; seed += 1)
      for (const feature of fixtureSpecFeatures(drawFixtureSpec(seed)))
        seen.add(feature);
    expect(FEATURES.filter((feature) => !seen.has(feature))).toEqual([]);
  });

  test("drawn specs render to packages that open, keep their ids and save", async () => {
    for (let seed = 1; seed <= 12; seed += 1) {
      const spec = drawFixtureSpec(seed);
      const { bytes, paraIds } = await renderFixtureSpec(spec);
      const reviewer = await open(bytes);
      const ids = new Set(reviewer.getContent().map((block) => block.id));
      const body = bodyParagraphs(spec)
        .filter((p) => p.content.length > 0)
        .map((p) => specParaId(p.id));
      expect(body.filter((id) => !ids.has(id))).toEqual([]);
      for (const id of body) expect(paraIds.has(id)).toBe(true);
      expect(reviewer.getChanges().length).toBeGreaterThan(0);
      expect((await reviewer.toBuffer()).byteLength).toBeGreaterThan(0);
    }
  });

  test("a cut spec still renders: dangling ends are repaired, not refused", async () => {
    const rev = { author: 0, date: 0 };
    const spec: FixtureSpec = {
      version: 1,
      sections: [
        {
          size: "A4",
          headers: { default: 3 },
          blocks: [
            {
              k: "p",
              id: 1,
              content: [
                { t: "text", text: "Opening " },
                { t: "bookmarkStart", name: "lonely" },
                { t: "moveFrom", name: "half", rev, text: "moved " },
                {
                  t: "comment",
                  comment: 9,
                  content: [{ t: "text", text: "x" }],
                },
              ],
            },
            {
              k: "tbl",
              rows: [
                { cells: [{ vMerge: "continue", blocks: [] }] },
                { cells: [] },
              ],
            },
          ],
        },
      ],
      headers: [],
      footers: [],
      comments: [
        { id: 4, author: 1, date: 1, text: "Reply.", parent: 8, paraId: 50 },
      ],
      media: 0,
    };
    const { bytes } = await renderFixtureSpec(spec);
    const zip = await ZipArchive.read(bytes);
    const document = (await zip.entry("word/document.xml")?.text()) ?? "";
    expect(document).not.toContain("bookmarkStart");
    expect(document).not.toContain("moveFrom");
    expect(document).toContain("<w:del ");
    expect(document).not.toContain("commentRangeStart");
    expect(document).not.toContain("<w:vMerge");
    expect(zip.has("word/comments.xml")).toBe(false);
    const reviewer = await open(bytes);
    expect(reviewer.getContent().map((block) => block.id)).toContain(
      specParaId(1),
    );
  });

  test("shrinking a spec keeps what the predicate needs and little else", async () => {
    const spec = drawFixtureSpec(5);
    // A reply the package carries: anchored, with its parent.
    const hasReply = async (candidate: FixtureSpec) => {
      const zip = await ZipArchive.read(
        (await renderFixtureSpec(candidate)).bytes,
      );
      const extended = await zip.entry("word/commentsExtended.xml")?.text();
      return extended?.includes("w15:paraIdParent") ?? false;
    };
    expect(await hasReply(spec)).toBe(true);
    const shrunk = await shrinkFixtureSpec(spec, hasReply, budget());
    expect(await hasReply(shrunk)).toBe(true);
    expect(shrunk.sections).toHaveLength(1);
    expect(shrunk.headers).toEqual([]);
    expect(shrunk.footers).toEqual([]);
    expect(shrunk.comments).toHaveLength(2);
    const paragraphs = bodyParagraphs(shrunk);
    // The reply is anchored by its parent's range: one paragraph holding it.
    expect(paragraphs).toHaveLength(1);
    expect(inlinesOf(paragraphs[0]?.content ?? []).map(({ t }) => t)).toEqual([
      "comment",
    ]);
    // What is left still renders.
    expect((await renderFixtureSpec(shrunk)).bytes.byteLength).toBeGreaterThan(
      0,
    );
  });

  test("shrinking payloads drops optional keys, cuts text and lowers offsets", async () => {
    const operations = [
      {
        type: "splitBlock",
        id: "op1",
        blockId: "10000003",
        offset: 37,
        text: "payment terms apply",
        range: { blockId: "10000003", start: 12, end: 20 },
      },
    ];
    const needsOffset = (candidate: Record<string, unknown>[]) =>
      Promise.resolve(typeof candidate[0]?.["offset"] === "number");
    const shrunk = await shrinkPayloads(operations, needsOffset, budget());
    expect(shrunk).toEqual([
      { type: "splitBlock", id: "op1", blockId: "10000003", offset: 0 },
    ]);
    const needsText = (candidate: Record<string, unknown>[]) =>
      Promise.resolve(typeof candidate[0]?.["text"] === "string");
    expect(
      (await shrinkPayloads(operations, needsText, budget()))[0]?.["text"],
    ).toBe("payment");
  });
});

describe("grammar flow files", () => {
  const spec = drawFixtureSpec(3);
  const grammarFlow: FlowFile = {
    version: 1,
    kind: "random",
    generation: "grammar",
    fixture: "grammar",
    mode: "tracked-changes",
    seed: 3,
    steps: [
      { action: "accept by author", seed: 1 },
      {
        action: "core batch",
        seed: 2,
        operations: [
          {
            type: "mergeTableCells",
            blockId: "10000004",
            endBlockId: "10000005",
          },
        ],
      },
      { action: "reject range", seed: 3 },
    ],
    fixtureSpec: spec,
    fixtureDigest: fixtureSpecDigest(spec),
  };

  test("the earlier generations keep their action lists", () => {
    expect(actionsOf("legacy")).toBe(LEGACY_ACTIONS);
    expect(actionsOf("targeted")).toBe(TARGETED_ACTIONS);
    expect(actionsOf("grammar").slice(0, TARGETED_ACTIONS.length)).toEqual([
      ...TARGETED_ACTIONS,
    ]);
  });

  test("a grammar flow parses only with its spec and a matching digest", () => {
    expect(parseFlowFile(JSON.parse(JSON.stringify(grammarFlow)))).toEqual(
      grammarFlow,
    );
    const { fixtureSpec: _spec, fixtureDigest: _digest, ...bare } = grammarFlow;
    expect(() => parseFlowFile(bare)).toThrow(/fixtureSpec/u);
    expect(() =>
      parseFlowFile({ ...grammarFlow, fixtureDigest: "0000000000000000" }),
    ).toThrow(/does not match/u);
    expect(() =>
      parseFlowFile({ ...grammarFlow, generation: "targeted" }),
    ).toThrow(/fixtureSpec/u);
  });

  test("a flow's id follows its fixture spec", () => {
    const other = drawFixtureSpec(4);
    expect(
      flowId({
        ...grammarFlow,
        fixtureSpec: other,
        fixtureDigest: fixtureSpecDigest(other),
      }),
    ).not.toBe(flowId(grammarFlow));
  });

  test(
    "corpus mutations preserve the grammar fixture needed for replay",
    async () => {
      const fixtureSpec = {
        version: 1,
        sections: [{ size: "A4", blocks: [{ k: "p", id: 1, content: [] }] }],
        headers: [],
        footers: [],
        comments: [],
        media: 0,
      } satisfies FixtureSpec;
      const parent = {
        version: 1,
        kind: "random",
        generation: "grammar",
        fixture: "grammar",
        mode: "direct",
        seed: 0,
        steps: [{ action: "save and reopen", seed: 0 }],
        fixtureSpec,
        fixtureDigest: fixtureSpecDigest(fixtureSpec),
      } satisfies FlowFile;
      await assertProperty(
        fc.property(fc.constant(parent), fc.nat(), (flow, seed) => {
          const mutant = mutateFlow(flow, createRandom(seed), {
            donors: [flow],
          });
          const replay = parseFlowFile(mutant.flow);
          expect(replay.fixtureSpec).toEqual(flow.fixtureSpec);
          expect(replay.fixtureDigest).toBe(flow.fixtureDigest);
        }),
        { numRuns: 30, id: "grammar-mutants-preserve-fixture" },
      );
    },
    propertyTestTimeout(2_000),
  );

  test("shrinking a grammar flow cuts its fixture and stores it with its digest", async () => {
    const holds = (candidate: FlowFile) =>
      Promise.resolve(
        candidate.steps.some(({ seed }) => seed === 2) &&
          candidate.fixtureSpec !== undefined &&
          fixtureSpecFeatures(candidate.fixtureSpec).includes("move"),
      );
    expect(await holds(grammarFlow)).toBe(true);
    const shrunk = await shrinkFlow(grammarFlow, {
      holds,
      materialize: (candidate) => Promise.resolve(candidate),
      budget: { maxAttempts: 2_000, deadline: Date.now() + 60_000 },
    });
    expect(shrunk.flow.steps.map(({ seed }) => seed)).toEqual([2]);
    const parsed = parseFlowFile(JSON.parse(JSON.stringify(shrunk.flow)));
    expect(parsed.fixtureDigest).toBe(
      fixtureSpecDigest(parsed.fixtureSpec as FixtureSpec),
    );
    expect(
      bodyParagraphs(parsed.fixtureSpec as FixtureSpec).length,
    ).toBeLessThan(bodyParagraphs(spec).length);
    expect(await holds(parsed)).toBe(true);
  });
});

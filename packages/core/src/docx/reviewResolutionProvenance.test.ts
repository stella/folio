import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { escapeXmlAttribute } from "@stll/docx-core";
import {
  MAX_REVISION_ID,
  PARAGRAPH_MARK_CHANGE_KINDS,
} from "@stll/docx-core/model";
import { isCopyOriginAncestors } from "@stll/docx-core/ops";

import { assertExactModel } from "../../../../test/exactModel";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { readParagraphAttrs } from "../prosemirror/attrs";
import { proseDocToBlocks } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { schema } from "../prosemirror/schema";
import type {
  Paragraph,
  ParagraphContent,
  ParagraphMarkChange,
  TrackedRunChange,
} from "../types/document";
import { parseParagraph } from "./paragraphParser";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import {
  parseCopyOriginAncestors,
  parseParagraphMarkResolutionJoin,
  parseParagraphPropertyChangeOwner,
  parseResolutionJoins,
  parseSplitResolutionPiece,
  parseTableGeometryChange,
  reviewProvenanceIssue,
  ReviewResolutionProvenanceError,
  serializeBoundaryJoins,
  serializeCopyOriginAncestors,
  serializeParagraphMarkResolutionJoin,
  serializeParagraphPropertyChangeOwner,
  serializeResolutionJoins,
  serializeSplitResolutionPiece,
  serializeTableGeometryChange,
  versionOneKeptMarkers,
} from "./reviewResolutionProvenance";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import { serializePartElement } from "./serializer/partNamespaces";
import {
  findChild,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  NAMESPACES,
  parseXmlDocument,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

const element = (xml: string) => {
  const parsed = parseXmlDocument(xml);
  if (parsed === null)
    throw new TypeError("The provenance fixture is not XML.");
  return parsed;
};

const nestedMove = {
  rows: [51],
  paragraphs: [["00000001", "00000002"]],
} as const;
const authoredBookmark = { id: 0, name: "Source" };
const placedBookmark = { id: 6, name: "Placed" };

const gridChangeElement = (attributes: string) =>
  element(
    `<w:tblGridChange xmlns:w="${NAMESPACES.w}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"${attributes}/>`,
  );

test("nested table bookmark handoffs round-trip through review provenance", () => {
  const geometryChange = {
    type: "mergeCells",
    revisionIds: [50, 51],
    nestedMoves: [
      { ...nestedMove, bookmarks: [[authoredBookmark, placedBookmark]] },
    ],
  } as const;
  const attributes = serializeTableGeometryChange({
    id: 50,
    columns: [],
    geometryChange,
  });
  expect(parseTableGeometryChange(gridChangeElement(attributes))).toEqual({
    geometryChange,
  });
});

test.each([
  { malformed: "empty history", bookmarks: [] },
  { malformed: "incomplete pair", bookmarks: [[authoredBookmark]] },
  {
    malformed: "invalid identifier",
    bookmarks: [
      [authoredBookmark, { ...placedBookmark, id: MAX_REVISION_ID + 1 }],
    ],
  },
  {
    malformed: "empty name",
    bookmarks: [[authoredBookmark, { ...placedBookmark, name: "" }]],
  },
  {
    malformed: "shared identifier",
    bookmarks: [
      [authoredBookmark, { ...placedBookmark, id: authoredBookmark.id }],
    ],
  },
  {
    malformed: "shared name with different casing",
    bookmarks: [
      [
        authoredBookmark,
        { ...placedBookmark, name: authoredBookmark.name.toLowerCase() },
      ],
    ],
  },
  {
    malformed: "overlapping pairs",
    bookmarks: [
      [authoredBookmark, placedBookmark],
      [placedBookmark, { id: 7, name: "Another" }],
    ],
  },
])(
  "rejects nested table bookmark handoffs with $malformed",
  ({ bookmarks }) => {
    const value = {
      type: "mergeCells",
      revisionIds: [50, 51],
      nestedMoves: [{ ...nestedMove, bookmarks }],
    };
    const encoded = escapeXmlAttribute(JSON.stringify({ version: 2, value }));
    expect(
      parseTableGeometryChange(
        gridChangeElement(` folio:tableGeometryChange="${encoded}"`),
      ),
    ).toEqual({});
  },
);

for (const wordNamespace of WORDPROCESSINGML_NAMESPACE_URIS) {
  test(`generated seam metadata survives ${wordNamespace} with arbitrary bound prefixes`, async () => {
    await assertProperty(
      fc.property(
        fc.constantFrom("history", "capture", "different"),
        fc.record(
          {
            before: fc.integer({ min: 0, max: 3 }),
            after: fc.integer({ min: 0, max: 3 }),
            remove: fc.integer({ min: 0, max: 3 }),
          },
          { requiredKeys: ["before", "after", "remove"] },
        ),
        fc.subarray(["before", "after"] as const),
        fc.constantFrom(...PARAGRAPH_MARK_CHANGE_KINDS),
        fc.oneof(
          fc.constantFrom("absent", "undefined"),
          fc.integer({ min: 0, max: 4 }),
          fc.constant(MAX_REVISION_ID),
        ),
        fc.option(
          fc.uniqueArray(
            fc.record(
              {
                depth: fc.integer({ min: 0, max: 4 }),
                blockers: fc.uniqueArray(
                  fc.oneof(
                    fc.constant(0),
                    fc.constant(MAX_REVISION_ID),
                    fc.integer({ min: 1, max: MAX_REVISION_ID - 1 }),
                  ),
                  { minLength: 1, maxLength: 3 },
                ),
              },
              { requiredKeys: ["depth", "blockers"] },
            ),
            {
              minLength: 1,
              maxLength: 3,
              selector: (group) => JSON.stringify(group),
            },
          ),
          { nil: undefined },
        ),
        fc.option(fc.constant("merge-plain-runs"), { nil: undefined }),
        (
          prefix,
          depths,
          boundaryJoins,
          kind,
          resolutionJoin,
          deferredRemove,
          acceptance,
        ) => {
          const paragraphMark = {
            kind,
            info: { id: 3, author: "Reviewer" },
            ...(resolutionJoin === "absent"
              ? {}
              : {
                  resolutionJoin:
                    resolutionJoin === "undefined" ? undefined : resolutionJoin,
                }),
          } satisfies ParagraphMarkChange;
          const paragraphMarkAttrs = serializeParagraphMarkResolutionJoin(
            paragraphMark,
          ).replace("folio:", `${prefix}:`);
          const joins = {
            ...depths,
            ...(acceptance === undefined ? {} : { acceptance }),
            openSides: ["before"],
            ...(deferredRemove === undefined
              ? {}
              : {
                  deferredRemove: deferredRemove.map(({ depth, blockers }) => ({
                    depth,
                    blockers,
                  })),
                }),
            retainedAfter: [
              {
                depth: 0,
                source: [{ space: "revision", id: 20 }],
                target: [{ space: "revision", id: 21 }],
              },
            ],
          } as const;
          const attrs = serializeResolutionJoins(joins).replace(
            "folio:",
            `${prefix}:`,
          );
          const boundaryAttrs = serializeBoundaryJoins(boundaryJoins).replace(
            "folio:",
            `${prefix}:`,
          );
          const paragraph = parseParagraph(
            element(
              `<q:p xmlns:q="${wordNamespace}" xmlns:${prefix}="${FOLIO_REVIEW_HISTORY_NAMESPACE}"><q:pPr><q:rPr><q:${kind} q:id="3" q:author="Reviewer"${paragraphMarkAttrs}/></q:rPr></q:pPr><q:ins q:id="1" q:author="Reviewer"${attrs}><q:r><q:rPr><q:b/><q:rPrChange q:id="2" q:author="Reviewer"${boundaryAttrs}><q:rPr/></q:rPrChange></q:rPr><q:t>text</q:t></q:r></q:ins></q:p>`,
            ),
            null,
            null,
            null,
            null,
            null,
          );
          assertExactModel(paragraph.pPrMark, paragraphMark);
          const pmDoc = toProseDoc({
            package: { document: { content: [paragraph] } },
          });
          const projected = proseDocToBlocks(pmDoc, [paragraph]).at(0);
          if (projected?.type !== "paragraph")
            throw new TypeError("Projected paragraph disappeared.");
          assertExactModel(projected.pPrMark, paragraphMark);
          const wrapper = paragraph.content.at(0);
          if (wrapper?.type !== "insertion")
            throw new TypeError("A tracked wrapper disappeared.");
          assertExactModel(wrapper.resolutionJoins, joins);
          const run = wrapper.content.at(0);
          if (run?.type !== "run")
            throw new TypeError("A reviewed run disappeared.");
          assertExactModel(
            run.propertyChanges?.at(0)?.boundaryJoins,
            boundaryJoins,
          );
          const saved = serializePartElement({
            partPath: "word/document.xml",
            rootName: "w:document",
            baselinePrefixes: ["w"],
            sourceBindings: undefined,
            model: paragraph,
            body: serializeParagraph(paragraph),
          });
          expect(saved).toContain(
            'xmlns:folio="urn:stella:folio:review-history:1"',
          );
          expect(saved).toMatch(/mc:Ignorable="[^"]*folio/u);
          const reopenedNode = findChild(element(saved), "w", "p");
          if (reopenedNode === null)
            throw new TypeError("Saved paragraph disappeared.");
          const reopened = parseParagraph(
            reopenedNode,
            null,
            null,
            null,
            null,
            null,
          );
          assertExactModel(reopened.pPrMark, paragraphMark);
          const reopenedWrapper = reopened.content.at(0);
          if (reopenedWrapper?.type !== "insertion")
            throw new TypeError("Saved wrapper disappeared.");
          assertExactModel(reopenedWrapper.resolutionJoins, joins);
          const reopenedRun = reopenedWrapper.content.at(0);
          if (reopenedRun?.type !== "run")
            throw new TypeError("Saved run disappeared.");
          assertExactModel(
            reopenedRun.propertyChanges?.at(0)?.boundaryJoins,
            boundaryJoins,
          );
        },
      ),
      {
        numRuns: 30,
        id: "generated seam metadata survives ${wordNamespace} with arbitrary bound prefixes",
      },
    );
  });
}

test("malformed and future provenance is dropped on read and reported", () => {
  for (const encoded of [
    "not-json",
    ...[
      null,
      { depth: -1, blockers: [1] },
      { depth: MAX_REVISION_ID + 1, blockers: [1] },
      { depth: 0, blockers: [] },
      { depth: 0, blockers: [1, 1] },
      { depth: 0, blockers: [-1] },
      { depth: 0, blockers: [MAX_REVISION_ID + 1] },
      { depth: 0, blockers: [1], extra: true },
    ].map((deferredRemove) =>
      JSON.stringify({
        version: 1,
        value: { before: 0, after: 0, remove: 0, deferredRemove },
      }),
    ),
    ...[
      [],
      [
        { depth: 0, blockers: [1] },
        { depth: 0, blockers: [1] },
      ],
      [
        { depth: 0, blockers: [1] },
        { depth: -1, blockers: [2] },
      ],
    ].map((deferredRemove) =>
      JSON.stringify({
        version: 1,
        value: { before: 0, after: 0, remove: 0, deferredRemove },
      }),
    ),
    ...["unknown", null, 1, {}, ["merge-plain-runs"]].map((acceptance) =>
      JSON.stringify({
        version: 1,
        value: { before: 0, after: 0, remove: 0, acceptance },
      }),
    ),
    JSON.stringify({ version: 3, value: { before: 0, after: 0, remove: 0 } }),
    // Only version 1 names kept markers on a change.
    JSON.stringify({
      version: 2,
      value: { before: 1, after: 0, remove: 0, keptFrom: "2026-03-04" },
    }),
    JSON.stringify({
      version: 2,
      value: {
        before: 0,
        after: 0,
        remove: 0,
        deferredRemove: [{ depth: 1, blockers: [1], keptFrom: "2026-03-04" }],
      },
    }),
    JSON.stringify({
      version: 1,
      value: { before: 1, after: 0, remove: 0, keptCount: 1 },
    }),
    JSON.stringify({ version: 1, value: { before: -1, after: 0, remove: 0 } }),
    JSON.stringify({
      version: 1,
      value: {
        before: 0,
        after: 0,
        remove: 0,
        retainedAfter: [
          { depth: 0, source: [{ space: "revision", id: 1 }], target: [] },
        ],
      },
    }),
  ]) {
    const escaped = escapeXmlAttribute(encoded);
    const node = element(
      `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:resolutionJoins="${escaped}"/>`,
    );
    // Advisory metadata: the reader drops it, and says why.
    expect(parseResolutionJoins(node)).toBeUndefined();
    expect(reviewProvenanceIssue("resolutionJoins", encoded)).toBeDefined();
  }
  expect(
    parseResolutionJoins(
      element(
        '<r xmlns:history="urn:unrelated" history:resolutionJoins="invalid"/>',
      ),
    ),
  ).toBeUndefined();
});

test("version 1 joins naming kept markers are read without those names", () => {
  const encoded = JSON.stringify({
    version: 1,
    value: {
      before: 1,
      after: 0,
      remove: 0,
      keptFrom: "2026-03-04T05:00:01Z",
      keptCount: 2,
      deferredRemove: [
        { depth: 1, blockers: [1], keptFrom: "2026-03-04T05:00:01Z" },
        { depth: 1, blockers: [1], keptFrom: "2026-03-04T05:00:02Z" },
      ],
    },
  });
  const read = parseResolutionJoins(
    element(
      `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:resolutionJoins="${escapeXmlAttribute(encoded)}"/>`,
    ),
  );
  // Groups only their kept dates told apart are one seam.
  expect(read).toEqual({
    before: 1,
    after: 0,
    remove: 0,
    deferredRemove: [{ depth: 1, blockers: [1] }],
  });
  expect(read === undefined ? undefined : versionOneKeptMarkers(read)).toEqual({
    change: { keptFrom: "2026-03-04T05:00:01Z", keptCount: 2 },
    groups: [{ keptFrom: "2026-03-04T05:00:01Z" }],
  });
  expect(reviewProvenanceIssue("resolutionJoins", encoded)).toBeUndefined();
});

test("paragraph cut provenance validates private envelopes and typed projection attributes", () => {
  for (const encoded of [
    "not-json",
    JSON.stringify({ version: 3, value: 0 }),
    JSON.stringify({ version: 1, value: -1 }),
    JSON.stringify({ version: 1, value: 0.5 }),
    JSON.stringify({ version: 1, value: MAX_REVISION_ID + 1 }),
    JSON.stringify({ version: 1, value: "undefined" }),
    JSON.stringify({ version: 1, value: 0, extra: true }),
  ]) {
    const node = element(
      `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:resolutionJoin="${escapeXmlAttribute(encoded)}"/>`,
    );
    expect(parseParagraphMarkResolutionJoin(node)).toEqual({});
    expect(reviewProvenanceIssue("resolutionJoin", encoded)).toBeDefined();
  }
  assertExactModel(
    parseParagraphMarkResolutionJoin(
      element(
        '<r xmlns:history="urn:unrelated" history:resolutionJoin="invalid"/>',
      ),
    ),
    {},
  );
  for (const resolutionJoin of [
    -1,
    0.5,
    MAX_REVISION_ID + 1,
    Number.NaN,
    Number.POSITIVE_INFINITY,
  ]) {
    expect(() =>
      serializeParagraphMarkResolutionJoin({
        kind: "ins",
        info: { id: 3, author: "Reviewer" },
        resolutionJoin,
      }),
    ).toThrow(ReviewResolutionProvenanceError);
    const node = schema.node("paragraph", {
      pPrMark: {
        kind: "ins",
        info: { id: 3, author: "Reviewer" },
        resolutionJoin,
      },
    });
    const parsed = readParagraphAttrs(node);
    expect(parsed.ok).toBe(false);
  }
});

test("a cut record's identity handoff has its own private attribute", () => {
  const joins = {
    before: 0,
    after: 2,
    remove: 0,
    retainedEnclosing: [
      {
        levels: 1,
        source: [{ space: "revision", id: 7 }],
        target: [{ space: "revision", id: 2 }],
      },
    ],
  } as const;
  const written = serializeResolutionJoins(joins);
  // Its own attribute beside the joins, never a field inside them: a reader
  // that does not know it keeps the joins and drops only the handoff.
  expect(written).toContain("folio:retainedEnclosing=");
  const stored = /folio:resolutionJoins="([^"]*)"/u.exec(written)?.[1] ?? "";
  expect(stored).not.toContain("retainedEnclosing");
  const read = (attributes: string) =>
    parseResolutionJoins(
      element(
        `<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"${attributes}/>`,
      ),
    );
  expect(read(written)).toEqual(joins);
  // A split change carries it on its first piece, beside the piece's joins.
  const piece = serializeSplitResolutionPiece({ piece: 0, pieces: 2, joins });
  expect(piece).toContain("folio:retainedEnclosing=");
  expect(
    parseSplitResolutionPiece(
      element(`<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"${piece}/>`),
    ),
  ).toEqual({ piece: 0, pieces: 2, joins });
  // An unreadable handoff drops only itself, and says so.
  const { retainedEnclosing: _handoff, ...withoutHandoff } = joins;
  for (const encoded of [
    JSON.stringify({
      version: 1,
      value: [{ levels: 0, source: [], target: [] }],
    }),
    JSON.stringify({ version: 3, value: joins.retainedEnclosing }),
    "levels",
  ]) {
    const attributes = `${serializeResolutionJoins(withoutHandoff)} folio:retainedEnclosing="${escapeXmlAttribute(encoded)}"`;
    expect(read(attributes)).toEqual(withoutHandoff);
    expect(reviewProvenanceIssue("retainedEnclosing", encoded)).toBeDefined();
  }
  // Inside the joins attribute it is not folio's own writing: dropped.
  expect(
    read(
      ` folio:resolutionJoins="${escapeXmlAttribute(JSON.stringify({ version: 1, value: joins }))}"`,
    ),
  ).toBeUndefined();
});

test("lifted ownership provenance accepts one piece and rejects nonpositive counts", () => {
  for (const pieces of [1, 2, 3]) {
    const source = {
      piece: 0,
      pieces,
      joins: { before: 0, after: 0, remove: 0 },
    };
    const encoded = serializeSplitResolutionPiece(source);
    expect(
      parseSplitResolutionPiece(
        element(
          `<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"${encoded}/>`,
        ),
      ),
    ).toEqual(source);
  }
  for (const pieces of [0, -1]) {
    const source = { piece: 0, pieces };
    expect(() => serializeSplitResolutionPiece(source)).toThrow(
      ReviewResolutionProvenanceError,
    );
    const encoded = JSON.stringify({ version: 1, value: source });
    expect(
      parseSplitResolutionPiece(
        element(
          `<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}" folio:splitResolutionJoins="${escapeXmlAttribute(encoded)}"/>`,
        ),
      ),
    ).toBeUndefined();
    expect(
      reviewProvenanceIssue("splitResolutionJoins", encoded),
    ).toBeDefined();
  }
});

test("the paragraph a rejected mark keeps has its own private attribute", () => {
  const mark = {
    kind: "ins",
    info: { id: 3, author: "Reviewer" },
    resolutionJoin: 0,
    survivor: "first",
    takenOverMark: 7,
  } as const;
  const written = serializeParagraphMarkResolutionJoin(mark);
  // Its own attribute beside the join depth, never a field inside it.
  expect(written).toContain("folio:rejectionSurvivor=");
  expect(written).toContain("folio:resolutionJoin=");
  const node = element(
    `<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"${written}/>`,
  );
  expect(parseParagraphMarkResolutionJoin(node)).toEqual({
    resolutionJoin: 0,
    survivor: "first",
    takenOverMark: 7,
  });
  const legacy = element(
    `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:rejectionSurvivor="{&quot;version&quot;:1,&quot;value&quot;:&quot;first&quot;}"/>`,
  );
  expect(parseParagraphMarkResolutionJoin(legacy)).toEqual({
    survivor: "first",
  });
  // An unreadable value drops only the marker, and says so.
  for (const encoded of [
    JSON.stringify({ version: 1, value: "second" }),
    JSON.stringify({ version: 1, value: { takenOverMark: -1 } }),
    JSON.stringify({ version: 3, value: "first" }),
    "first",
  ]) {
    const dropped = element(
      `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:rejectionSurvivor="${escapeXmlAttribute(encoded)}"/>`,
    );
    expect(parseParagraphMarkResolutionJoin(dropped)).toEqual({});
    expect(reviewProvenanceIssue("rejectionSurvivor", encoded)).toBeDefined();
  }
});

test("when the split a deleted mark's cut belongs to was made has its own private attribute", () => {
  const mark = {
    kind: "del",
    info: { id: 2, author: "Reviewer" },
    resolutionJoin: 2,
    splitDate: "2026-03-04T05:00:00Z",
  } as const;
  const written = serializeParagraphMarkResolutionJoin(mark);
  expect(written).toContain("folio:splitDate=");
  expect(written).toContain("folio:resolutionJoin=");
  const node = element(
    `<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"${written}/>`,
  );
  expect(parseParagraphMarkResolutionJoin(node)).toEqual({
    resolutionJoin: 2,
    splitDate: "2026-03-04T05:00:00Z",
  });
  // An unreadable value drops only the date, and says so.
  for (const encoded of [
    JSON.stringify({ version: 2, value: 5 }),
    JSON.stringify({ version: 3, value: "2026-03-04T05:00:00Z" }),
    "2026-03-04T05:00:00Z",
  ]) {
    const dropped = element(
      `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:splitDate="${escapeXmlAttribute(encoded)}"/>`,
    );
    expect(parseParagraphMarkResolutionJoin(dropped)).toEqual({});
    expect(reviewProvenanceIssue("splitDate", encoded)).toBeDefined();
  }
});

test("a paragraph property handover survives only on a deleted mark", () => {
  const mark = {
    kind: "del",
    info: { id: 2, author: "Reviewer" },
    handsOverProperties: true,
  } as const satisfies ParagraphMarkChange;
  const attributes = serializeParagraphMarkResolutionJoin(mark);
  expect(attributes).toContain("folio:handsOverProperties=");
  for (const namespace of WORDPROCESSINGML_NAMESPACE_URIS)
    for (const kind of PARAGRAPH_MARK_CHANGE_KINDS) {
      const paragraph = parseParagraph(
        element(
          `<q:p xmlns:q="${namespace}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"><q:pPr><q:rPr><q:${kind} q:id="2" q:author="Reviewer"${attributes}/></q:rPr></q:pPr></q:p>`,
        ),
        null,
        null,
        null,
      );
      const expected = kind === "del" ? mark : { kind, info: mark.info };
      assertExactModel(paragraph.pPrMark, expected);
      const doc = toProseDoc({
        package: { document: { content: [paragraph] } },
      });
      const projected = proseDocToBlocks(doc, [paragraph]).at(0);
      if (projected?.type !== "paragraph")
        throw new TypeError("Projected paragraph disappeared.");
      assertExactModel(projected.pPrMark, expected);
      const saved = serializePartElement({
        partPath: "word/document.xml",
        rootName: "w:document",
        baselinePrefixes: ["w"],
        sourceBindings: undefined,
        model: projected,
        body: serializeParagraph(projected),
      });
      expect(saved.includes("folio:handsOverProperties=")).toBe(kind === "del");
      if (kind === "del") expect(saved).toMatch(/mc:Ignorable="[^"]*folio/u);
      const reopened = findChild(element(saved), "w", "p");
      if (reopened === null)
        throw new TypeError("Saved paragraph disappeared.");
      assertExactModel(
        parseParagraph(reopened, null, null, null).pPrMark,
        expected,
      );
    }

  const malformed = JSON.stringify({ version: 2, value: false });
  const deleted = element(
    `<w:del xmlns:w="${NAMESPACES.w}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}" folio:handsOverProperties="${escapeXmlAttribute(malformed)}"/>`,
  );
  expect(parseParagraphMarkResolutionJoin(deleted)).toEqual({});
  expect(reviewProvenanceIssue("handsOverProperties", malformed)).toBe(
    "invalid",
  );
});

test("the piece an acceptance emptied away from an added mark's cut survives only on an added mark", () => {
  const mark = {
    kind: "ins",
    info: { id: 2, author: "Reviewer" },
    resolutionJoin: 1,
    emptiedCutPiece: "before",
  } as const satisfies ParagraphMarkChange;
  const attributes = serializeParagraphMarkResolutionJoin(mark);
  expect(attributes).toContain("folio:emptiedCutPiece=");
  for (const kind of PARAGRAPH_MARK_CHANGE_KINDS) {
    const added = kind === "ins" || kind === "moveTo";
    const paragraph = parseParagraph(
      element(
        `<w:p xmlns:w="${NAMESPACES.w}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"><w:pPr><w:rPr><w:${kind} w:id="2" w:author="Reviewer"${attributes}/></w:rPr></w:pPr></w:p>`,
      ),
      null,
      null,
      null,
    );
    const expected = added
      ? { ...mark, kind }
      : { kind, info: mark.info, resolutionJoin: 1 };
    assertExactModel(paragraph.pPrMark, expected);
    const doc = toProseDoc({
      package: { document: { content: [paragraph] } },
    });
    const projected = proseDocToBlocks(doc, [paragraph]).at(0);
    if (projected?.type !== "paragraph")
      throw new TypeError("Projected paragraph disappeared.");
    assertExactModel(projected.pPrMark, expected);
    const saved = serializePartElement({
      partPath: "word/document.xml",
      rootName: "w:document",
      baselinePrefixes: ["w"],
      sourceBindings: undefined,
      model: projected,
      body: serializeParagraph(projected),
    });
    expect(saved.includes("folio:emptiedCutPiece=")).toBe(added);
    const reopened = findChild(element(saved), "w", "p");
    if (reopened === null) throw new TypeError("Saved paragraph disappeared.");
    assertExactModel(
      parseParagraph(reopened, null, null, null).pPrMark,
      expected,
    );
  }

  const malformed = JSON.stringify({ version: 2, value: "both" });
  const inserted = element(
    `<w:ins xmlns:w="${NAMESPACES.w}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}" folio:emptiedCutPiece="${escapeXmlAttribute(malformed)}"/>`,
  );
  expect(parseParagraphMarkResolutionJoin(inserted)).toEqual({});
  expect(reviewProvenanceIssue("emptiedCutPiece", malformed)).toBe("invalid");
});

test("copy-origin ancestry uses the bounded versioned private envelope", () => {
  const encoded = serializeCopyOriginAncestors([0, 2, 4]);
  expect(encoded).toBe(JSON.stringify({ version: 2, value: [0, 2, 4] }));
  expect(
    parseCopyOriginAncestors(
      element(
        `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:copyOriginAncestors="${escapeXmlAttribute(encoded ?? "")}"/>`,
      ),
    ),
  ).toEqual([0, 2, 4]);
  expect(
    parseCopyOriginAncestors(
      element(
        '<r xmlns:history="urn:unrelated" history:copyOriginAncestors="invalid"/>',
      ),
    ),
  ).toBeUndefined();

  const invalidEnvelopes = [
    "not-json",
    JSON.stringify({ version: 3, value: [0] }),
    JSON.stringify({ version: 1, value: [] }),
    JSON.stringify({ version: 1, value: [0, 0] }),
    JSON.stringify({ version: 1, value: [1, 0] }),
    JSON.stringify({ version: 1, value: [Number.MAX_SAFE_INTEGER + 1] }),
    " ".repeat(32_769),
  ];
  for (const invalid of invalidEnvelopes) {
    const node = element(
      `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:copyOriginAncestors="${escapeXmlAttribute(invalid)}"/>`,
    );
    expect(parseCopyOriginAncestors(node)).toBeUndefined();
    expect(reviewProvenanceIssue("copyOriginAncestors", invalid)).toBeDefined();
  }
  expect(() => serializeCopyOriginAncestors([])).toThrow(
    ReviewResolutionProvenanceError,
  );
  // A copy owned by more nested insertions than any fixed count reads back:
  // the envelope's length is the only bound.
  const deep = Array.from({ length: 257 }, (_, index) => index);
  if (!isCopyOriginAncestors(deep))
    throw new TypeError("Every ancestor may own the copy.");
  expect(
    parseCopyOriginAncestors(
      element(
        `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:copyOriginAncestors="${escapeXmlAttribute(serializeCopyOriginAncestors(deep) ?? "")}"/>`,
      ),
    ),
  ).toEqual(deep);
});

/** The paragraph read back from what the serializer wrote for it. */
const reopened = (xml: string): Paragraph => {
  const root = element(
    `<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}">${xml}</root>`,
  );
  const paragraph = findChild(root, "w", "p");
  if (!paragraph) throw new TypeError("The paragraph disappeared.");
  return parseParagraph(paragraph, null, null, null);
};

test("single lifted pieces take joins only from their ownership provenance", () => {
  const pieceJoins = { before: 9, after: 8, remove: 7 };
  for (const joins of [undefined, { before: 0, after: 0, remove: 0 }]) {
    const split = serializeSplitResolutionPiece(
      joins === undefined
        ? { piece: 0, pieces: 1 }
        : { piece: 0, pieces: 1, joins },
    );
    const parsed = reopened(
      `<w:p><w:hyperlink w:anchor="target"><w:ins w:id="7" w:author="Reviewer"${serializeResolutionJoins(pieceJoins)}${split}><w:r><w:t>linked</w:t></w:r></w:ins></w:hyperlink></w:p>`,
    );
    const change = parsed.content.at(0);
    expect(change?.type).toBe("insertion");
    expect(change?.type === "insertion" && change.resolutionJoins).toEqual(
      joins,
    );
    expect(change?.type === "insertion" && change.content.at(0)?.type).toBe(
      "hyperlink",
    );
  }
});

test("a change holding only a link keeps its joins through a save", () => {
  const paragraph = {
    type: "paragraph",
    content: [
      {
        type: "insertion",
        info: { id: 1, author: "Reviewer" },
        resolutionJoins: { before: 1, after: 1, remove: 1 },
        content: [
          {
            type: "hyperlink",
            href: "https://example.com",
            children: [
              { type: "run", content: [{ type: "text", text: "link" }] },
            ],
          },
        ],
      },
    ],
  } satisfies Paragraph;
  const xml = serializeParagraph(paragraph);
  const change = reopened(xml).content[0];
  expect(change?.type === "insertion" && change.resolutionJoins).toEqual({
    before: 1,
    after: 1,
    remove: 1,
  });
  expect(serializeParagraph(reopened(xml))).toBe(xml);
});

test("where a handed join came from survives a save", () => {
  const joins = {
    before: 2,
    after: 0,
    remove: 0,
    handedFrom: { before: "later" },
  } as const;
  const paragraph = {
    type: "paragraph",
    content: [
      {
        type: "insertion",
        info: { id: 1, author: "Reviewer" },
        resolutionJoins: joins,
        content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
      },
    ],
  } satisfies Paragraph;
  const xml = serializeParagraph(paragraph);
  const change = reopened(xml).content[0];
  expect(change?.type === "insertion" && change.resolutionJoins).toEqual(joins);
});

test("nested hyperlink lifting splits enclosing resolution provenance and reads it back", () => {
  const paragraph = {
    type: "paragraph",
    content: [
      {
        type: "insertion",
        info: { id: 35, author: "Outer Reviewer" },
        resolutionJoins: { before: 1, after: 1, remove: 1 },
        content: [
          { type: "run", content: [{ type: "text", text: "before" }] },
          {
            type: "deletion",
            info: { id: 37, author: "Inner Reviewer" },
            content: [
              {
                type: "hyperlink",
                anchor: "target",
                children: [
                  { type: "run", content: [{ type: "text", text: "linked" }] },
                ],
              },
            ],
          },
          { type: "run", content: [{ type: "text", text: "after" }] },
        ],
      },
    ],
  } satisfies Paragraph;
  const xml = serializeParagraph(paragraph);
  expectNoHyperlinkInsideRevision(xml);
  const change = reopened(xml).content[0];
  expect(
    change?.type === "insertion" && {
      joins: change.resolutionJoins,
      kinds: change.content.map(({ type }) => type),
    },
  ).toEqual({
    joins: { before: 1, after: 1, remove: 1 },
    kinds: ["run", "deletion", "run"],
  });
  expect(serializeParagraph(reopened(xml))).toBe(xml);
});

type RecursiveInlineContainerKind = Extract<
  ParagraphContent,
  { content: ParagraphContent[] }
>["type"];
const RECURSIVE_CONTAINER_KINDS = {
  insertion: fc.constant("insertion" as const),
  deletion: fc.constant("deletion" as const),
  moveFrom: fc.constant("moveFrom" as const),
  moveTo: fc.constant("moveTo" as const),
  simpleField: fc.constant("simpleField" as const),
  inlineSdt: fc.constant("inlineSdt" as const),
  inlineWrapper: fc.constantFrom(
    "bidiEmbedding",
    "bidiOverride",
    "smartTag",
    "customXml",
  ),
} satisfies Record<RecursiveInlineContainerKind, fc.Arbitrary<string>>;

type OwnerPiece = {
  split: { piece: number; pieces: number } | undefined;
  joins: TrackedRunChange["resolutionJoins"];
};

const savedOwnerPieces = (paragraph: XmlElement) => {
  const owners = new Map<number, OwnerPiece[]>();
  const visit = (node: XmlElement) => {
    if (
      WORDPROCESSINGML_NAMESPACE_URIS.has(node.namespaceUri ?? "") &&
      ["ins", "del", "moveFrom", "moveTo"].includes(getLocalName(node.name))
    ) {
      const id = Number(
        getAttributeByNamespaceUri(node, WORDPROCESSINGML_NAMESPACE_URIS, "id"),
      );
      const parts = owners.get(id) ?? [];
      const split = parseSplitResolutionPiece(node);
      parts.push({
        split: split && { piece: split.piece, pieces: split.pieces },
        joins: split ? split.joins : parseResolutionJoins(node),
      });
      owners.set(id, parts);
    }
    for (const child of getChildElements(node)) visit(child);
  };
  visit(paragraph);
  return owners;
};

test(
  "generated nested lifting splits provenance into pieces and reads it back",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(fc.oneof(...Object.values(RECURSIVE_CONTAINER_KINDS)), {
          minLength: 1,
          maxLength: 5,
        }),
        fc.constantFrom("plain", "field"),
        fc.constantFrom("linked", "unlinked"),
        fc.constantFrom("none", "outer", "inner", "every"),
        fc.record({
          before: fc.integer({ min: 0, max: 4 }),
          after: fc.integer({ min: 0, max: 4 }),
          remove: fc.integer({ min: 0, max: 4 }),
        }),
        (kinds, carrier, link, provenance, joins) => {
          const run = {
            type: "run",
            content: [{ type: "text", text: "result" }],
          } as const;
          const leaf =
            link === "linked"
              ? {
                  type: "hyperlink" as const,
                  anchor: "target",
                  children: [{ ...run, content: [...run.content] }],
                }
              : { ...run, content: [...run.content] };
          let content: TrackedRunChange["content"] =
            carrier === "field"
              ? [
                  {
                    type: "simpleField",
                    instruction: "REF target",
                    fieldType: "REF",
                    content: [leaf],
                  },
                ]
              : [leaf];
          // Each layer adds a run on either side. They share the existing
          // edge runs unless a lifted shell separates them from those runs.
          let pieces = 1;
          let liftedEdge = link === "linked";
          let holdsCustomXml = false;
          const expected = new Map<number, OwnerPiece[]>();
          let owners = 0;
          // Owners whose joins travel in pieces across a link or custom XML.
          let splitOwners = 0;
          const recordOwner = (id: number, retains: boolean) => {
            const split = pieces > 1 || liftedEdge;
            if (retains) {
              owners++;
              if (split) splitOwners++;
            }
            expected.set(
              id,
              Array.from({ length: pieces }, (_, piece) => ({
                split: split ? { piece, pieces } : undefined,
                joins: retains && piece === 0 ? joins : undefined,
              })),
            );
          };
          for (const [index, kind] of kinds.entries()) {
            if (liftedEdge) pieces += 2;
            liftedEdge = false;
            const retains =
              provenance === "every" ||
              (provenance === "inner" && index === 0) ||
              (provenance === "outer" && index === kinds.length - 1);
            const nestedContent: TrackedRunChange["content"] = [
              { type: "run", content: [{ type: "text", text: "before" }] },
            ];
            nestedContent.push(...content);
            nestedContent.push({
              type: "run",
              content: [{ type: "text", text: "after" }],
            });
            switch (kind) {
              case "insertion":
              case "deletion":
              case "moveFrom":
              case "moveTo":
                recordOwner(index + 1, retains);
                content = [
                  {
                    type: kind,
                    info: { id: index + 1, author: "Reviewer" },
                    ...(retains ? { resolutionJoins: joins } : {}),
                    content: nestedContent,
                  },
                ];
                break;
              case "simpleField":
                recordOwner(index + 1, retains);
                content = [
                  {
                    type: "simpleField",
                    instruction: "REF target",
                    fieldType: "REF",
                    content: [
                      {
                        type: "insertion",
                        info: { id: index + 1, author: "Reviewer" },
                        ...(retains ? { resolutionJoins: joins } : {}),
                        content: nestedContent,
                      },
                    ],
                  },
                ];
                break;
              case "inlineSdt":
                // A control contains a link, but moves out with custom XML.
                if (!holdsCustomXml) pieces = 1;
                liftedEdge = holdsCustomXml;
                content = [
                  {
                    type: "inlineSdt",
                    properties: { sdtType: "richText" },
                    content: nestedContent,
                  },
                ];
                break;
              case "bidiEmbedding":
              case "bidiOverride":
                liftedEdge = holdsCustomXml;
                content = [
                  {
                    type: "inlineWrapper",
                    kind: "bidi",
                    control:
                      kind === "bidiEmbedding" ? "embedding" : "override",
                    direction: "rtl",
                    content: nestedContent,
                  },
                ];
                break;
              case "smartTag":
              case "customXml":
                if (kind === "customXml") holdsCustomXml = true;
                liftedEdge = holdsCustomXml;
                content = [
                  {
                    type: "inlineWrapper",
                    kind,
                    element: "tag",
                    uri: "urn:tag",
                    content: nestedContent,
                  },
                ];
                break;
              default: {
                const untested: never = kind;
                return untested;
              }
            }
          }
          recordOwner(100, false);
          // Every generated container stack is inside a tracked owner, including
          // stacks made entirely from fields, transparent wrappers and controls.
          content = [
            {
              type: "insertion",
              info: { id: 100, author: "Root Reviewer" },
              content,
            },
          ];
          const paragraph: Paragraph = { type: "paragraph", content };
          const xml = serializeParagraph(paragraph);
          const parsedRoot = element(
            `<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}">${xml}</root>`,
          );
          const parsedParagraph = findChild(parsedRoot, "w", "p");
          if (!parsedParagraph)
            throw new TypeError("Generated paragraph disappeared.");
          expect(savedOwnerPieces(parsedParagraph)).toEqual(expected);
          expectNoHyperlinkInsideRevision(xml);
          expect(xml.match(/folio:resolutionJoins=/gu)?.length ?? 0).toBe(
            owners - splitOwners,
          );
          // Each split owner's first piece carries its joins.
          expect(
            xml.match(
              /folio:splitResolutionJoins="[^"]*&quot;piece&quot;:0,&quot;pieces&quot;:\d+,&quot;joins&quot;/gu,
            )?.length ?? 0,
          ).toBe(splitOwners);
          if (owners > splitOwners)
            expect(xml).toContain(serializeResolutionJoins(joins));
          const reopenedXml = serializeParagraph(
            parseParagraph(parsedParagraph, null, null, null),
          );
          expectNoHyperlinkInsideRevision(reopenedXml);
          // Reading the pieces back rebuilds each change with its joins, so
          // writing it again writes the same pieces. The one shape the reader
          // keeps as markup instead is a link whose lift stops at a content
          // control with a transparent wrapper outermost below it and a change
          // inside that wrapper: a revision inside a wrapper inside a link.
          const lift = kinds.indexOf("inlineSdt");
          const lifted = lift < 0 ? [] : kinds.slice(0, lift);
          const wrapperKinds: ReadonlySet<string> = new Set([
            "bidiEmbedding",
            "bidiOverride",
            "smartTag",
            "customXml",
          ]);
          const capturedByReader =
            link === "linked" &&
            lifted.length > 0 &&
            wrapperKinds.has(lifted.at(-1) ?? "") &&
            lifted.some((kind) => !wrapperKinds.has(kind));
          if (!capturedByReader) expect(reopenedXml).toBe(xml);
          expect(reopenedXml.match(/<w:hyperlink\b/gu)?.length ?? 0).toBe(
            link === "linked" ? 1 : 0,
          );
        },
      ),
      {
        numRuns: 80,
        id: "generated nested lifting splits provenance into pieces and reads it back",
      },
    );
  },
  propertyTestTimeout(10_000),
);

const expectNoHyperlinkInsideRevision = (xml: string) => {
  const root = element(
    `<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${xml}</root>`,
  );
  const pending = [{ node: root, revisionDepth: 0 }];
  while (pending.length > 0) {
    const next = pending.pop();
    if (!next) continue;
    const name = getLocalName(next.node.name);
    if (name === "hyperlink") expect(next.revisionDepth).toBe(0);
    const revisionDepth =
      name === "sdt"
        ? 0
        : next.revisionDepth +
          (["ins", "del", "moveFrom", "moveTo"].includes(name) ? 1 : 0);
    for (const child of getChildElements(next.node))
      pending.push({ node: child, revisionDepth });
  }
};

for (const provenance of ["none", "joins"] as const) {
  test(`tracked field wrapper hyperlink uses lifted revision placement (${provenance})`, () => {
    const paragraph = {
      type: "paragraph",
      content: [
        {
          type: "insertion",
          info: { id: 35, author: "Reviewer" },
          ...(provenance === "joins"
            ? { resolutionJoins: { before: 1, after: 1, remove: 1 } }
            : {}),
          content: [
            {
              type: "simpleField",
              instruction: "REF target",
              fieldType: "REF",
              content: [
                {
                  type: "inlineWrapper",
                  kind: "bidi",
                  control: "embedding",
                  direction: "rtl",
                  content: [
                    {
                      type: "hyperlink",
                      anchor: "target",
                      children: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "linked" }],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
    } satisfies Paragraph;
    const xml = serializeParagraph(paragraph);
    if (provenance === "joins") {
      const change = reopened(xml).content[0];
      expect(change?.type === "insertion" && change.resolutionJoins).toEqual({
        before: 1,
        after: 1,
        remove: 1,
      });
    }
    expect(serializeParagraph(reopened(xml))).toBe(xml);
    expectNoHyperlinkInsideRevision(xml);
    expect(xml).toContain("<w:hyperlink");
    expect(xml).toMatch(/<w:dir\b[^>]*\bw:val="rtl"/u);
    expect(xml).toContain("linked");
  });
}

test("opaque tracked captures refuse untyped hyperlinks", () => {
  expect(() =>
    serializeParagraph({
      type: "paragraph",
      content: [
        {
          type: "insertion",
          info: { id: 35, author: "Reviewer" },
          content: [
            {
              type: "preservedInline",
              text: "linked",
              xml: '<w:dir w:val="rtl"><w:hyperlink w:anchor="target"><w:r><w:t>linked</w:t></w:r></w:hyperlink></w:dir>',
            },
          ],
        },
      ],
    }),
  ).toThrow(/tracked capture/);
});

test("hyperlink revision hoisting descends through transparent revision containers", () => {
  const paragraph = parseParagraph(
    element(
      '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:hyperlink w:anchor="target"><w:ins w:id="1" w:author="Outer"><w:dir w:val="rtl"><w:del w:id="2" w:author="Inner"><w:r><w:delText>linked</w:delText></w:r></w:del></w:dir></w:ins></w:hyperlink></w:p>',
    ),
    null,
    null,
    null,
  );
  const xml = serializeParagraph(paragraph);
  expect(xml.match(/<w:hyperlink\b/gu)).toHaveLength(1);
  expect(xml).toContain('w:anchor="target"');
  expect(xml).toContain('w:id="1"');
  expect(xml).toContain('w:id="2"');
  expect(JSON.stringify(paragraph)).not.toContain('"type":"preservedInline"');
  expectNoHyperlinkInsideRevision(xml);
});

test("the merge a paragraph property change belongs to has its own private attribute", () => {
  const change = {
    type: "paragraphPropertyChange",
    info: { id: 3, author: "Reviewer" },
    resolvesWith: 2,
  } as const;
  const written = serializeParagraphPropertyChangeOwner(change);
  expect(written).toBe(
    ` folio:resolvesWith="${escapeXmlAttribute(JSON.stringify({ version: 2, value: 2 }))}"`,
  );
  expect(
    parseParagraphPropertyChangeOwner(
      element(`<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"${written}/>`),
    ),
  ).toEqual({ resolvesWith: 2 });
  const { resolvesWith: _owner, ...unlinked } = change;
  expect(serializeParagraphPropertyChangeOwner(unlinked)).toBe("");
  // An unreadable value drops only the link, and says so.
  for (const encoded of [
    JSON.stringify({ version: 2, value: -1 }),
    JSON.stringify({ version: 2, value: MAX_REVISION_ID + 1 }),
    JSON.stringify({ version: 3, value: 2 }),
    "2",
  ]) {
    const dropped = element(
      `<r xmlns:history="${FOLIO_REVIEW_HISTORY_NAMESPACE}" history:resolvesWith="${escapeXmlAttribute(encoded)}"/>`,
    );
    expect(parseParagraphPropertyChangeOwner(dropped)).toEqual({});
    expect(reviewProvenanceIssue("resolvesWith", encoded)).toBeDefined();
  }
  // A version 1 file is still read.
  const versionOne = JSON.stringify({ version: 1, value: 2 });
  expect(
    parseParagraphPropertyChangeOwner(
      element(
        `<r xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}" folio:resolvesWith="${escapeXmlAttribute(versionOne)}"/>`,
      ),
    ),
  ).toEqual({ resolvesWith: 2 });
});

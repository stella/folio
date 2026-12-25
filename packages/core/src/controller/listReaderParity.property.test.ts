import { Result } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";
import { readFileSync } from "node:fs";
import path from "node:path";
import { Fragment } from "prosemirror-model";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import {
  type Node,
  parseSourceModule,
  walkAst,
} from "../../../../scripts/lib/oxc-ast";
import { expectParagraphFlowBlock } from "../../../../test/paragraphBlock";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../../../../test/subprocess";
import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { normalizeCanonicalListRendering } from "../canonical/canonicalListRendering";
import {
  computeListMarker,
  type ComputeListMarkerOptions,
  startedLevelKey,
} from "../docx/listMarkerComputation";
import {
  computeListRendering,
  getCachedNumberingMap,
} from "../docx/numberingParser";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { analyzeDocxBlocks } from "../docx/server/templatePlan/blocks";
import { convertParagraphAttrs } from "../layout-bridge/convert/paragraphAttrs";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { continuesNumberedSequence } from "../layout-engine/paragraphSequence";
import { newContext } from "../markdown/internals";
import { renderParagraph } from "../markdown/renderParagraph";
import { expectParagraphAttrs } from "../prosemirror/attrs";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import {
  createListLabelCounter,
  listLabelAttrsFromRendering,
} from "../prosemirror/listLabels";
import {
  advanceVisibleListMarker,
  cloneListCounterState,
  createListCounterState,
} from "../prosemirror/listMarker";
import { resolveNumberedRefFields } from "../prosemirror/numberedRefFields";
import {
  effectiveParagraphNumberingReference,
  paragraphNumberingSourcesFromBoundary,
} from "../prosemirror/numberingAttr";
import { schema } from "../prosemirror/schema";
import type { ParagraphAttrs } from "../prosemirror/schema/nodes";
import type {
  Document,
  Paragraph,
  ParagraphFormatting,
} from "../types/document";

// Each production import of a counting owner belongs to an exercised reader.
// Discovery below also catches aliases and new files, so this registry cannot
// silently omit another counter producer.
const PRODUCER_READERS = {
  "packages/core/src/prosemirror/listMarker.ts::advanceVisibleListMarker": "pm",
  "packages/core/src/docx/listMarkerComputation.ts::computeListMarker":
    "parser",
  "packages/core/src/docx/blockContentParser.ts::p": "parser",
  "packages/core/src/docx/blockContentParser.ts::countContainedListMarkers":
    "parser",
  "packages/core/src/docx/listModelNormalization.ts::normalizeBlock":
    "canonical",
  "packages/core/src/prosemirror/listLabels.ts::listLabelAttrsFromRendering":
    "model",
  "packages/core/src/prosemirror/listLabels.ts::createListLabelCounter":
    "snapshot",
  "packages/core/src/markdown/countParagraphList.ts::countParagraphList":
    "markdown",
  "packages/core/src/markdown/internals.ts::newContext": "markdown",
  "packages/core/src/ai-edits/snapshot.ts::createFolioAIEditSnapshotInternal":
    "snapshot",
  "packages/core/src/layout-bridge/convert/paragraphAttrs.ts::convertParagraphAttrs":
    "layout",
  "packages/core/src/layout-bridge/convert/paragraphConversion.ts::paragraphListMarker":
    "layout",
  "packages/core/src/prosemirror/numberedRefFields.ts::numberTargetForParagraph":
    "refs",
  "packages/core/src/docx/server/templatePlan/labels.ts::next": "blockManifest",
} as const;
const COUNTER_OWNERS = new Set([
  "computeListMarker",
  "advanceListMarker",
  "advanceVisibleListMarker",
  "createListLabelCounter",
  "listLabelAttrsFromRendering",
]);
const isFunctionValue = (node: Node | null | undefined): boolean =>
  node?.type === "ArrowFunctionExpression" ||
  node?.type === "FunctionExpression";
// The name a producer function is declared under, if `node` declares one.
const producerName = (node: Node): string | undefined => {
  if (
    node.type === "Property" &&
    node.kind === "init" &&
    !node.method &&
    !node.computed &&
    node.key.type === "Identifier" &&
    isFunctionValue(node.value)
  )
    return node.key.name;
  if (
    (node.type === "FunctionDeclaration" ||
      node.type === "TSDeclareFunction") &&
    node.id
  )
    return node.id.name;
  if (
    node.type === "VariableDeclarator" &&
    node.id.type === "Identifier" &&
    isFunctionValue(node.init)
  )
    return node.id.name;
  return undefined;
};
const producerFunctions = (file: string, source: string): string[] => {
  // The file name selects the dialect: declaration files have no bodies.
  const { program } = parseSourceModule(file, source);
  const owners = new Set<string>();
  const namespaces = new Set<string>();
  for (const statement of program.body) {
    if (statement.type !== "ImportDeclaration") continue;
    if (
      !/\/(?:listMarker|listLabels|listMarkerComputation)(?:\.[cm]?ts|\.js)?$/u.test(
        statement.source.value,
      )
    )
      continue;
    const namespace = statement.specifiers.find(
      (specifier) => specifier.type === "ImportNamespaceSpecifier",
    );
    if (namespace) {
      namespaces.add(namespace.local.name);
      continue;
    }
    for (const binding of statement.specifiers) {
      if (binding.type !== "ImportSpecifier") continue;
      const imported =
        binding.imported.type === "Identifier"
          ? binding.imported.name
          : binding.imported.value;
      if (COUNTER_OWNERS.has(imported)) owners.add(binding.local.name);
    }
  }
  const functions = new Set<string>();
  walkAst(program, (node, ancestors) => {
    if (
      (node.type === "FunctionDeclaration" ||
        node.type === "TSDeclareFunction") &&
      node.id?.name === "advanceVisibleListMarker"
    )
      functions.add(node.id.name);
    if (
      node.type === "VariableDeclarator" &&
      node.id.type === "Identifier" &&
      ["listLabelAttrsFromRendering", "computeListMarker"].includes(
        node.id.name,
      )
    )
      functions.add(node.id.name);
    if (
      node.type === "CallExpression" &&
      ((node.callee.type === "Identifier" && owners.has(node.callee.name)) ||
        (node.callee.type === "MemberExpression" &&
          !node.callee.computed &&
          node.callee.object.type === "Identifier" &&
          namespaces.has(node.callee.object.name) &&
          node.callee.property.type === "Identifier" &&
          COUNTER_OWNERS.has(node.callee.property.name)))
    ) {
      const owner = ancestors
        .map(producerName)
        .findLast((name) => name !== undefined);
      functions.add(owner ?? "<module>");
    }
  });
  return [...functions];
};
const discoveredProducers = (sources: ReadonlyMap<string, string>): string[] =>
  [...sources].flatMap(([file, source]) =>
    producerFunctions(file, source).map((name) => `${file}::${name}`),
  );
const unregisteredProducers = (
  sources: ReadonlyMap<string, string>,
): string[] =>
  discoveredProducers(sources).filter(
    (producer) => !Object.hasOwn(PRODUCER_READERS, producer),
  );

const ROOT = path.resolve(import.meta.dir, "../../../..");
test.each([
  ["listMarker", "advanceVisibleListMarker"],
  ["listLabels", "createListLabelCounter"],
  ["listMarkerComputation", "computeListMarker"],
])(
  "counter registry rejects aliased and namespace readers from %s",
  (module, helper) => {
    for (const source of [
      `import { ${helper} as advance } from './${module}'; export const newReader = () => advance(attrs, streams);`,
      `import * as owner from './${module}'; export const newReader = () => owner.${helper}(attrs, streams);`,
    ]) {
      expect(
        unregisteredProducers(
          new Map([["packages/core/src/newReader.ts", source]]),
        ),
      ).toEqual(["packages/core/src/newReader.ts::newReader"]);
    }
  },
);
test(
  "every production counter producer belongs to an exercised reader",
  () => {
    const listing = expectExited(
      runChild(["git", "ls-files", "packages/core/src"], { cwd: ROOT }),
    );
    expect(listing.exitCode).toBe(0);
    const files = listing.stdout
      .trim()
      .split("\n")
      .filter((file) => file.endsWith(".ts") && !file.endsWith(".test.ts"));
    const sources = new Map(
      files.map((file) => [file, readFileSync(path.join(ROOT, file), "utf8")]),
    );
    expect(unregisteredProducers(sources)).toEqual([]);
    expect(discoveredProducers(sources).sort()).toEqual(
      Object.keys(PRODUCER_READERS).sort(),
    );
  },
  // This structural guard lists and parses every production source file.
  subprocessTestTimeout(),
);

const streams = () => ({
  final: createListCounterState(),
  original: createListCounterState(),
});
const stateSnapshot = (state: ReturnType<typeof streams>) => ({
  final: cloneListCounterState(state.final),
  original: cloneListCounterState(state.original),
});
const INFO = { id: 1636, author: "Reviewer", date: "2026-01-01T00:00:00Z" };
type Source = "absent" | "levelOnly" | "reference" | "none";
const sourceFormatting = (
  source: Source,
  numId: number,
  ilvl: number,
): ParagraphFormatting => {
  const overrides = {
    absent: undefined,
    reference: paragraphNumberingReference({ numId, ilvl }),
    levelOnly: { kind: "levelOnly", ilvl },
    none: { kind: "none" },
  } as const;
  const numPr = overrides[source];
  return {
    styleId: `Numbered${numId}`,
    ...(numPr === undefined ? {} : { numPr }),
  };
};
const PLAIN_STYLE_ID = "Plain";
const plainFormatting = (
  source: Source,
  numId: number,
  ilvl: number,
): ParagraphFormatting => ({
  ...sourceFormatting(source, numId, ilvl),
  styleId: PLAIN_STYLE_ID,
});
const paragraph = (formatting?: ParagraphFormatting): Paragraph => ({
  type: "paragraph",
  ...(formatting === undefined ? {} : { formatting }),
  content: [{ type: "run", content: [{ type: "text", text: "item" }] }],
});

// Explicitly enumerate source states, transition directions, and both separator
// positions in every generated document family rather than hoping random draws
// eventually reach a reader's distinct boundary semantics.
const documents = ({
  numId,
  abstractNumId,
  start,
  level,
}: {
  numId: number;
  abstractNumId: number;
  start: number;
  level: number;
}): Document[] => {
  const result: Document[] = [];
  for (const source of ["absent", "levelOnly", "reference", "none"] as const) {
    for (const direction of [
      "styleToDirect",
      "directToStyle",
      "directToPlain",
    ] as const) {
      for (const before of [false, true])
        for (const after of [false, true]) {
          const inherited = sourceFormatting(source, numId, level);
          const direct = sourceFormatting("reference", numId + 1, level);
          const transitions = {
            styleToDirect: { original: inherited, current: direct },
            directToStyle: { original: direct, current: inherited },
            directToPlain: {
              original: direct,
              current: plainFormatting(source, numId, level),
            },
          } as const;
          const { original, current } = transitions[direction];
          const changed = paragraph(current);
          changed.propertyChanges = [
            {
              type: "paragraphPropertyChange",
              info: INFO,
              previousFormatting: original,
            },
          ];
          const deleted = paragraph(direct);
          deleted.pPrMark = { kind: "del", info: INFO };
          result.push({
            package: {
              document: {
                content: [
                  paragraph(sourceFormatting("absent", numId, level)),
                  ...(before ? [paragraph()] : []),
                  changed,
                  ...(after ? [paragraph()] : []),
                  deleted,
                  paragraph(inherited),
                  paragraph(direct),
                  paragraph(sourceFormatting("absent", numId, level)),
                ],
              },
              styles: {
                styles: [
                  ...[numId, numId + 1].map((id) => ({
                    type: "paragraph",
                    styleId: `Numbered${id}`,
                    pPr: {
                      numPr: paragraphNumberingReference({
                        numId: id,
                        ilvl: level,
                      }),
                    },
                  })),
                  { type: "paragraph", styleId: PLAIN_STYLE_ID },
                ],
              },
              numbering: {
                nums: [
                  { numId, abstractNumId },
                  {
                    numId: numId + 1,
                    abstractNumId,
                    levelOverrides: [{ ilvl: level, startOverride: start }],
                  },
                ],
                abstractNums: [
                  {
                    abstractNumId,
                    levels: Array.from({ length: 9 }, (_, ilvl) => ({
                      ilvl,
                      numFmt: "decimal",
                      lvlText: `%${ilvl + 1}.`,
                      start: 1,
                    })),
                  },
                ],
              },
            },
          });
        }
    }
  }
  return result;
};

test(
  "all numbering readers preserve labels and complete counter streams",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.record({
          numId: fc.integer({ min: 1, max: 500 }),
          abstractNumId: fc.integer({ min: 1, max: 500 }),
          start: fc.integer({ min: 2, max: 20 }),
          level: fc.integer({ min: 0, max: 2 }),
          definedLevels: fc.uniqueArray(fc.integer({ min: 0, max: 8 }), {
            minLength: 1,
            maxLength: 8,
          }),
          hiddenLevel: fc.integer({ min: 0, max: 8 }),
          templateDepth: fc.integer({ min: 1, max: 9 }),
        }),
        async (options) => {
          const exercised = new Set<string>();
          for (const document of documents(options)) {
            const pm = toProseDoc(document);
            const converted = fromProseDoc(pm, document, {
              stylesheetSource: { type: "package" },
            });
            const owner = streams();
            const snapshot = streams();
            const model = streams();
            const markdown = streams();
            const layout = streams();
            const nextSnapshot = createListLabelCounter(snapshot);
            const nextModel = createListLabelCounter(model);
            const ctx = newContext({}, document.package.styles);
            let markdownLabel: string | undefined;
            const nextMarkdown = createListLabelCounter(markdown);
            ctx.nextListLabel = (attrs) => {
              const visible = nextMarkdown(attrs);
              markdownLabel = visible.label;
              return visible;
            };
            const labels: (string | undefined)[] = [];
            pm.forEach((node, _offset, index) => {
              const attrs = expectParagraphAttrs(node);
              const para = converted.package.document.content[index];
              if (para?.type !== "paragraph")
                throw new Error(
                  "Generated reader fixture must contain paragraphs",
                );
              const expected =
                advanceVisibleListMarker(attrs, owner).marker ?? undefined;
              labels.push(expected);
              expect(
                nextSnapshot(attrs).label,
                `snapshot label at paragraph ${index}`,
              ).toEqual(expected);
              const adapted = listLabelAttrsFromRendering(
                para.listRendering,
                paragraphNumberingSourcesFromBoundary({
                  numPr: para.formatting?.numPr,
                  numPrFromStyle:
                    para.formatting?.numPrFromStyle ??
                    ctx.paragraphNumbering(para.formatting?.styleId),
                }),
              );
              const modelAttrs = {
                ...adapted,
                pPrMark: attrs.pPrMark,
                _propertyChanges: attrs._propertyChanges,
              };
              expect(
                nextModel(modelAttrs).label,
                `model label at paragraph ${index}`,
              ).toEqual(expected);
              const renderedMarkdown = renderParagraph(
                ctx,
                converted.package,
                para,
                "flow",
              );
              expect(
                markdownLabel,
                `Markdown label at paragraph ${index}`,
              ).toEqual(expected);
              expect(
                renderedMarkdown.trimStart(),
                `Markdown text at paragraph ${index}`,
              ).toBe(expected === undefined ? "item" : `${expected} item`);
              const flow = convertParagraphAttrs(attrs, {
                theme: undefined,
                fontAlternates: undefined,
                listCounterStreams: layout,
                defaultTabStopTwips: undefined,
                doNotUseHTMLParagraphAutoSpacing: false,
                paragraphMarkFormatting: () => undefined,
              });
              expect(
                flow.listMarker,
                `layout label at paragraph ${index}`,
              ).toEqual(expected);
              for (const [reader, actual] of Object.entries({
                snapshot,
                model,
                markdown,
                layout,
              }))
                expect(
                  stateSnapshot(actual),
                  `${reader} counter streams at paragraph ${index}`,
                ).toEqual(stateSnapshot(owner));
            });
            const snapshotBlocks = createFolioAIEditSnapshot(pm).blocks;
            expect(
              snapshotBlocks.map((block) =>
                block.kind === "diagnostic" ? undefined : block.displayLabel,
              ),
            ).toEqual(labels);
            const numbering = document.package.numbering;
            const definedLevels = new Set(
              (numbering?.nums ?? []).flatMap(
                ({ numId: id, abstractNumId: abstractId }) =>
                  (
                    numbering?.abstractNums.find(
                      (entry) => entry.abstractNumId === abstractId,
                    )?.levels ?? []
                  ).map(({ ilvl }) => `${id}:${ilvl}`),
              ),
            );
            for (const [index, block] of snapshotBlocks.entries()) {
              if (
                block.kind === "diagnostic" ||
                block.displayLabel === undefined
              )
                continue;
              const reference = block.listReference;
              expect(
                reference === undefined
                  ? undefined
                  : definedLevels.has(`${reference.numId}:${reference.level}`),
                `list reference beside label ${block.displayLabel} at paragraph ${index}`,
              ).toBe(true);
            }
            expect(
              toFlowBlocks(pm)
                .filter((block) => block.kind === "paragraph")
                .map((block) => block.attrs?.listMarker),
            ).toEqual(labels);
            // Layout's list-sequence reader (spacing collapse, cached-break
            // reconciliation) agrees with the owner on which list every pair
            // of paragraphs belongs to, whichever tier states the numbering.
            const flowParagraphs = toFlowBlocks(pm).filter(
              (block) => block.kind === "paragraph",
            );
            const ownerLists = Array.from({ length: pm.childCount }, (_, i) => {
              const attrs = expectParagraphAttrs(pm.child(i));
              const reference = effectiveParagraphNumberingReference(
                paragraphNumberingSourcesFromBoundary({
                  numPr: attrs.numPr,
                  numPrFromStyle: attrs.numPrFromStyle,
                }),
              );
              return reference && `${reference.numId}:${reference.ilvl}`;
            });
            for (const [i, left] of flowParagraphs.entries())
              for (const [j, right] of flowParagraphs.entries())
                expect(
                  continuesNumberedSequence(left, right, "level"),
                  `layout list sequence for paragraphs ${i} and ${j}`,
                ).toBe(
                  ownerLists[i] !== undefined &&
                    ownerLists[i] === ownerLists[j],
                );
            const field = schema.node("field", {
              fieldType: "REF",
              instruction: "REF counter-target \\n",
              displayText: "",
            });
            const first = pm.child(0);
            const firstWithRef = first.type.create(
              {
                ...first.attrs,
                bookmarks: [
                  { id: 1636, name: "counter-target" },
                ] satisfies NonNullable<ParagraphAttrs["bookmarks"]>,
              },
              first.content.append(Fragment.from(field)),
              first.marks,
            );
            const refDocument = pm.type.create(pm.attrs, [
              firstWithRef,
              ...Array.from({ length: pm.childCount - 1 }, (_, index) =>
                pm.child(index + 1),
              ),
            ]);
            const refs = streams();
            expect(
              resolveNumberedRefFields(refDocument, {
                listCounterState: refs.final,
                originalListCounterState: refs.original,
              }).get(field),
            ).toBe(labels.at(0)?.replace(/\.$/u, ""));
            expect(stateSnapshot(refs)).toEqual(stateSnapshot(owner));
            for (const reader of [
              "snapshot",
              "model",
              "markdown",
              "layout",
              "pm",
              "refs",
            ])
              exercised.add(reader);
          }
          await assertSparseReaders(options);
          exercised.add("parser");
          exercised.add("canonical");
          exercised.add("blockManifest");
          expect([...new Set(Object.values(PRODUCER_READERS))].sort()).toEqual(
            [...exercised].sort(),
          );
        },
      ),
      {
        numRuns: 8,
        id: "all numbering readers preserve labels and complete counter streams",
      },
    );
  },
  propertyTestTimeout(30_000),
);

// Dense fixtures and owner-derived expectations missed undefined-level boundaries.
const assertSparseReaders = async ({
  numId,
  abstractNumId,
  definedLevels,
  hiddenLevel,
  templateDepth,
}: {
  numId: number;
  abstractNumId: number;
  definedLevels: readonly number[];
  hiddenLevel: number;
  templateDepth: number;
}) => {
  const numberingDefinitions = {
    nums: [{ numId, abstractNumId }],
    abstractNums: [
      {
        abstractNumId,
        levels: definedLevels.map((ilvl) => ({
          ilvl,
          numFmt: "decimal" as const,
          start: 1,
          lvlText:
            Array.from(
              { length: templateDepth },
              (_, index) => `%${index + 1}`,
            ).join(".") + ".",
          ...(ilvl === hiddenLevel ? { rPr: { hidden: true } } : {}),
        })),
      },
    ],
  };
  const numbering = getCachedNumberingMap(numberingDefinitions);
  const parser: ComputeListMarkerOptions = {
    numbering,
    listCounters: new Map<number, number[]>(),
    abstractCounters: new Map<number, number[]>(),
    startedLevels: new Set<number>(),
    styleLanguage: () => undefined,
  };
  const reader = streams();
  const next = createListLabelCounter(reader);
  const content: Paragraph[] = [];
  const expected: (string | undefined)[] = [];
  // Every defined level brackets every possible absent parent or child level.
  for (const defined of definedLevels)
    for (let absent = 0; absent <= 8; absent += 1) {
      for (const ilvl of [defined, absent, defined]) {
        const numPr = paragraphNumberingReference({ numId, ilvl });
        const rendering = computeListRendering(numPr, numbering) ?? undefined;
        const para = {
          ...paragraph({ numPr }),
          paraId: (content.length + 1).toString(16).padStart(8, "0"),
          ...(rendering === undefined
            ? {}
            : { listRendering: { ...rendering } }),
        };
        computeListMarker(para, parser);
        const label = para.listRendering?.markerHidden
          ? undefined
          : para.listRendering?.marker;
        expect(
          next(
            listLabelAttrsFromRendering(rendering, {
              numPr,
              numPrFromStyle: undefined,
            }),
          ).label,
        ).toEqual(label);
        for (const stream of [reader.final, reader.original]) {
          expect(stream.counters).toEqual(parser.listCounters);
          expect(stream.abstractCounters).toEqual(parser.abstractCounters);
          // Both keep which levels of which instances have been used.
          expect(
            [...stream.seenLevels].map((seen) => {
              const [instance, level] = seen.split(":").map(Number);
              return startedLevelKey(instance ?? 0, level ?? 0);
            }),
          ).toEqual([...parser.startedLevels]);
        }
        content.push(para);
        expected.push(label);
      }
    }
  const document = {
    package: { document: { content }, numbering: numberingDefinitions },
  };
  const labels = (doc: Document) =>
    doc.package.document.content.map((block) =>
      block.type === "paragraph" && !block.listRendering?.markerHidden
        ? block.listRendering?.marker
        : undefined,
    );
  expect(labels(normalizeCanonicalListRendering(document).document)).toEqual(
    expected,
  );
  const packed = await createDocx(document);
  const parsed = await parseDocx(packed, {
    detectVariables: false,
    preloadFonts: false,
  });
  expect(labels(parsed)).toEqual(expected);
  const manifest = await analyzeDocxBlocks(new Uint8Array(packed));
  if (Result.isError(manifest)) throw manifest.error;
  expect(manifest.value.blocks.map(({ label }) => label ?? undefined)).toEqual(
    expected,
  );
  const pm = toProseDoc(parsed);
  const layoutBlocks = toFlowBlocks(pm).filter(
    (block) => block.kind === "paragraph",
  );
  expect(
    layoutBlocks.map(({ attrs }) => ({
      marker: attrs?.listMarker,
      hidden: attrs?.listMarkerHidden === true,
    })),
  ).toEqual(
    parsed.package.document.content.map((block) => ({
      marker:
        block.type === "paragraph" ? block.listRendering?.marker : undefined,
      hidden:
        block.type === "paragraph" &&
        block.listRendering?.markerHidden === true,
    })),
  );
  // Layout retains a hidden marker as metadata; the painter consults this flag.
  expect(
    layoutBlocks.map(({ attrs }) =>
      attrs?.listMarkerHidden ? undefined : attrs?.listMarker,
    ),
  ).toEqual(expected);
  const converted = fromProseDoc(pm, parsed, {
    stylesheetSource: { type: "package" },
  });
  expect(labels(converted)).toEqual(expected);
  const ctx = newContext({}, parsed.package.styles);
  ctx.nextListLabel = createListLabelCounter(numbering);
  converted.package.document.content.forEach((block, index) => {
    if (block.type !== "paragraph") throw new Error("Expected paragraph");
    const label = expected.at(index);
    expect(
      renderParagraph(ctx, converted.package, block, "flow").trimStart(),
    ).toBe(label === undefined ? "item" : `${label} item`);
  });
  expect(
    createFolioAIEditSnapshot(pm).blocks.map((block) =>
      block.kind === "diagnostic" ? undefined : block.displayLabel,
    ),
  ).toEqual(expected);
};

test("preserves template punctuation across readers for unresolved child placeholders", async () => {
  const source = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "12345678",
            formatting: {
              numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
            },
            content: [
              { type: "run", content: [{ type: "text", text: "Parent" }] },
            ],
          },
        ],
      },
      numbering: {
        nums: [{ numId: 2, abstractNumId: 2 }],
        abstractNums: [
          {
            abstractNumId: 2,
            levels: [
              {
                ilvl: 0,
                numFmt: "decimal",
                start: 1,
                lvlText: "%1.%2.",
              },
            ],
          },
        ],
      },
    },
  } satisfies Document;
  const parsed = await parseDocx(await createDocx(source), {
    preloadFonts: false,
  });
  const parsedParagraph = parsed.package.document.content.at(0);
  expect(
    parsedParagraph?.type === "paragraph"
      ? parsedParagraph.listRendering?.marker
      : undefined,
  ).toBe("1..");
  const canonical =
    normalizeCanonicalListRendering(
      parsed,
    ).document.package.document.content.at(0);
  expect(
    canonical?.type === "paragraph"
      ? canonical.listRendering?.marker
      : undefined,
  ).toBe("1..");
  const pm = toProseDoc(parsed);
  const snapshot = createFolioAIEditSnapshot(pm).blocks.at(0);
  expect(
    snapshot && snapshot.kind !== "diagnostic"
      ? snapshot.displayLabel
      : undefined,
  ).toBe("1..");
  const blocks = toFlowBlocks(pm);
  expect(blocks.at(0)?.kind).toBe("paragraph");
  expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe("1..");
});

import { expect, test } from "bun:test";
import fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  type ParagraphNumberingOverride,
  paragraphNumberingReference,
} from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import {
  acceptAllChanges,
  rejectAllChanges,
} from "../../__tests__/reference-editor/comments";
import { createSuggestionModePlugin } from "../../__tests__/reference-editor/suggestionMode";
import { FolioDocxReviewer } from "../../ai-edits/headless";
import { ensureParaIds } from "../../docx/ensureParaIds";
import { parseDocx } from "../../docx/parser";
import { createDocx, repackDocx } from "../../docx/rezip";
import { findChild, findChildren, parseXml } from "../../docx/xmlParser";
import type { Document } from "../../types/document";
import { expectParagraphAttrs } from "../attrs";
import { fromProseDoc } from "../conversion/fromProseDoc";
import { toProseDoc } from "../conversion/toProseDoc";
import {
  ListExtension,
  toggleBulletList,
} from "../extensions/features/ListExtension";
import {
  advanceListMarker,
  advanceVisibleListMarker,
  createListCounterState,
} from "../listMarker";
import { paragraphNumberingAttr } from "../numberingAttr";
import { carryParagraphProperties } from "../paragraphPropertyCarry";
import {
  createDocumentNumberingPlugin,
  getDocumentNumbering,
} from "../plugins/documentNumbering";
import {
  createDocumentStylesPlugin,
  getDocumentStyleResolver,
} from "../plugins/documentStyles";
import { schema } from "../schema";

type NumberingSource = "style" | "paragraph" | "style-level";

type SourceDocumentOptions = {
  numId: number;
  level: number;
  numberingSource: NumberingSource;
};

/** What the editor's `numPr` attrs hold for a model numbering. */
const numberingAttrOf = (numbering: ParagraphNumberingOverride | undefined) =>
  numbering === undefined ? undefined : paragraphNumberingAttr(numbering);

const numberingStateForSource = ({
  numId,
  level,
  numberingSource,
}: SourceDocumentOptions) => {
  const reference = paragraphNumberingReference({ numId, ilvl: level });
  switch (numberingSource) {
    case "style":
      return { direct: undefined, inherited: reference };
    case "paragraph":
      return { direct: reference, inherited: undefined };
    case "style-level":
      return {
        direct: { kind: "levelOnly", ilvl: level } as const,
        inherited: reference,
      };
    default: {
      const unreachable: never = numberingSource;
      return unreachable;
    }
  }
};

const sourceDocument = (options: SourceDocumentOptions): Document => {
  const { numId, level } = options;
  const { direct } = numberingStateForSource(options);
  return {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            formatting: { styleId: "Plain" },
            content: [
              { type: "run", content: [{ type: "text", text: "Source" }] },
            ],
          },
          {
            type: "paragraph",
            formatting: {
              styleId: "Numbered",
              ...(direct === undefined ? {} : { numPr: direct }),
            },
            content: [
              { type: "run", content: [{ type: "text", text: "Target" }] },
            ],
          },
        ],
      },
      styles: {
        styles: [
          { type: "paragraph", styleId: "Plain" },
          {
            type: "paragraph",
            styleId: "Numbered",
            pPr: { numPr: paragraphNumberingReference({ numId, ilvl: level }) },
          },
        ],
      },
      numbering: {
        nums: [{ numId, abstractNumId: 1 }],
        abstractNums: [
          {
            abstractNumId: 1,
            levels: [
              {
                ilvl: level,
                numFmt: "decimal",
                lvlText: `%${level + 1}.`,
                start: 1,
              },
            ],
          },
        ],
      },
    },
  };
};

type ExerciseOptions = {
  numId: number;
  level: number;
  operation: "carry" | "list" | "carry then list";
  decision: "accept" | "reject";
  numberingSource: NumberingSource;
};

const exercise = async ({
  numId,
  level,
  operation,
  decision,
  numberingSource,
}: ExerciseOptions) => {
  const numberingState = numberingStateForSource({
    numId,
    level,
    numberingSource,
  });
  const document = await parseDocx(
    await createDocx(sourceDocument({ numId, level, numberingSource })),
  );
  let state = EditorState.create({
    doc: toProseDoc(document),
    plugins: [
      createDocumentStylesPlugin(document.package.styles),
      createDocumentNumberingPlugin(document.package.numbering),
      createSuggestionModePlugin(true, "Reviewer"),
    ],
  });
  const position = state.doc.child(0).nodeSize;
  if (operation !== "list") {
    const tr = state.tr;
    carryParagraphProperties({
      tr,
      position,
      source: state.doc.child(0),
      styleResolver: getDocumentStyleResolver(state),
      numbering: getDocumentNumbering(state),
      revision: { id: 42, author: "Reviewer", date: "2026-09-01T00:00:00Z" },
    });
    state = state.apply(tr);
  }
  if (operation !== "carry") {
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, position + 1)),
    );
    expect(
      toggleBulletList(state, (tr) => {
        state = state.apply(tr);
      }),
    ).toBe(true);
  }
  const record = expectParagraphAttrs(state.doc.child(1))._propertyChanges?.at(
    0,
  );
  expect(record).toBeDefined();
  expect(record?.previousFormatting?.numPr ?? undefined).toEqual(
    numberingAttrOf(numberingState.direct),
  );
  const resolve = decision === "accept" ? acceptAllChanges : rejectAllChanges;
  expect(
    resolve()(state, (tr) => {
      state = state.apply(tr);
    }),
  ).toBe(true);
  const attrs = expectParagraphAttrs(state.doc.child(1));
  if (decision === "reject") {
    expect(attrs.numPr ?? undefined).toEqual(
      numberingAttrOf(numberingState.direct),
    );
    expect(attrs.numPrFromStyle ?? undefined).toEqual(
      numberingAttrOf(numberingState.inherited),
    );
    expect(attrs.listNumFmt).toBe("decimal");
  } else if (operation !== "carry") {
    expect(attrs.numPr?.kind).toBe("reference");
    if (attrs.numPr?.kind !== "reference")
      throw new Error("The list command lost its reference.");
    expect(attrs.numPr.numId).not.toBe(numId);
    expect(attrs.listIsBullet).toBe(true);
    expect(attrs.listNumFmt).toBe("bullet");
  }
  const saved = fromProseDoc(state.doc, document, {
    stylesheetSource: { type: "package" },
  });
  const bytes = await repackDocx(saved);
  const reopened = await parseDocx(bytes);
  const paragraph = reopened.package.document.content.at(1);
  expect(paragraph?.type).toBe("paragraph");
  if (paragraph?.type !== "paragraph")
    throw new Error("Expected target paragraph");
  expect(paragraph.propertyChanges).toBeUndefined();
  if (decision === "reject" || operation === "carry") {
    const xml = await (
      await ZipArchive.read(bytes)
    )
      .entry("word/document.xml")
      ?.text();
    expect(xml).toBeDefined();
    const root = parseXml(xml ?? "");
    const body = findChild(findChild(root, "w", "document"), "w", "body");
    const target = findChildren(body, "w", "p").at(1);
    const directNumbering = findChild(
      findChild(target, "w", "pPr"),
      "w",
      "numPr",
    );
    if (decision === "reject") {
      const directNumberingKind = numberingState.direct?.kind ?? "undefined";
      switch (directNumberingKind) {
        case "reference":
          expect(directNumbering).not.toBeNull();
          expect(paragraph.formatting?.numPr).toEqual(
            paragraphNumberingReference({ numId, ilvl: level }),
          );
          expect(paragraph.formatting?.numPrFromStyle).toBeUndefined();
          break;
        case "levelOnly":
          expect(directNumbering).not.toBeNull();
          if (!directNumbering)
            throw new Error("Expected direct level-only numbering");
          expect(findChild(directNumbering, "w", "numId")).toBeNull();
          expect(paragraph.formatting?.numPr).toEqual({
            kind: "levelOnly",
            ilvl: level,
          });
          expect(paragraph.formatting?.numPrFromStyle).toEqual(
            numberingState.inherited,
          );
          break;
        case "undefined":
          expect(directNumbering).toBeNull();
          expect(paragraph.formatting?.numPr).toBeUndefined();
          expect(paragraph.formatting?.numPrFromStyle).toEqual(
            numberingState.inherited,
          );
          break;
        default: {
          const unreachable: never = directNumberingKind;
          return unreachable;
        }
      }
    } else {
      expect(directNumbering).toBeNull();
    }
    expect(paragraph.formatting?.styleId).toBe(
      decision === "reject" ? "Numbered" : "Plain",
    );
  } else {
    expect(paragraph.formatting?.numPr?.kind).toBe("reference");
    expect(paragraph.listRendering?.isBullet).toBe(true);
    expect(paragraph.listRendering?.numFmt).toBe("bullet");
  }
  expect(expectParagraphAttrs(toProseDoc(reopened).child(1)).numPr).toEqual(
    attrs.numPr,
  );
};

type StyleNumberingRequest =
  "toggle bullet" | "toggle number" | "change level" | "new list" | "cancel";

const styleNumberingDocument = (): Document => {
  const document = sourceDocument({
    numId: 4,
    level: 0,
    numberingSource: "style",
  });
  const numbering = document.package.numbering;
  if (!numbering) throw new Error("Expected numbering definitions");
  const abstractNum = numbering.abstractNums[0];
  if (!abstractNum)
    throw new Error("Expected an abstract numbering definition");
  abstractNum.levels = [
    { ilvl: 0, numFmt: "decimal", lvlText: "%1.", start: 1 },
    { ilvl: 1, numFmt: "lowerLetter", lvlText: "%1.%2.", start: 1 },
  ];
  return document;
};

const targetProjection = (reviewer: FolioDocxReviewer) => {
  const block = reviewer.getContent().find(({ text }) => text === "Target");
  if (!block || block.kind === "diagnostic")
    throw new Error("Expected the target paragraph");
  return block;
};

const assertStyleNumberingRequest = async (request: StyleNumberingRequest) => {
  const { docx } = await ensureParaIds(
    await createDocx(styleNumberingDocument()),
  );
  let saved: ArrayBuffer;
  if (request === "new list" || request === "cancel") {
    const reviewer = await FolioDocxReviewer.fromBuffer(docx, {
      author: "Reviewer",
    });
    const result = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode: "direct",
        operations: [
          {
            id: "numbering-request",
            type: "setBlockParagraphProperties",
            blockId: targetProjection(reviewer).id,
            properties: {
              numbering:
                request === "new list"
                  ? { kind: "newList", format: "numbered" }
                  : { kind: "none" },
            },
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(result.status).toBe("committed");
    expect(result.issues).toEqual([]);
    saved = await reviewer.toBuffer();
  } else {
    const document = await parseDocx(docx);
    let state = EditorState.create({
      doc: toProseDoc(document),
      plugins: [
        createDocumentStylesPlugin(document.package.styles),
        createDocumentNumberingPlugin(document.package.numbering),
      ],
    });
    const targetPosition = state.doc.child(0).nodeSize;
    state = state.apply(
      state.tr.setSelection(
        TextSelection.create(state.doc, targetPosition + 1),
      ),
    );
    const runtime = ListExtension().onSchemaReady({ schema });
    const command = (() => {
      switch (request) {
        case "toggle bullet":
          return runtime.commands?.["toggleBulletList"]?.();
        case "toggle number":
          return runtime.commands?.["toggleNumberedList"]?.();
        case "change level":
          return runtime.commands?.["increaseListLevel"]?.();
        default: {
          const unreachable: never = request;
          throw new Error(`Unknown list command: ${unreachable}`);
        }
      }
    })();
    if (!command)
      throw new Error(`List extension has no command for ${request}`);
    expect(
      command(state, (transaction) => {
        state = state.apply(transaction);
      }),
    ).toBe(true);
    saved = await repackDocx(
      fromProseDoc(state.doc, document, {
        stylesheetSource: { type: "package" },
      }),
    );
  }

  const reopenedBytes = await parseDocx(saved);
  const reopenedProse = toProseDoc(reopenedBytes);
  const renderedAttrs = expectParagraphAttrs(reopenedProse.child(1));
  const reopenedReviewer = await FolioDocxReviewer.fromBuffer(saved);
  const projection = targetProjection(reopenedReviewer);
  const hasEffectiveReference = projection.listReference !== undefined;
  const hasRenderedMarker = renderedAttrs.listNumFmt !== undefined;
  expect(hasEffectiveReference).toBe(hasRenderedMarker);

  switch (request) {
    case "toggle bullet":
      expect(projection.listReference).toBeDefined();
      expect(projection.displayLabel).toBe("•");
      expect(renderedAttrs.listIsBullet).toBe(true);
      expect(projection.statedNumbering.kind).toBe("reference");
      break;
    case "toggle number":
    case "cancel":
      expect(projection.listReference).toBeUndefined();
      expect(projection.displayLabel).toBeUndefined();
      expect(renderedAttrs.listNumFmt).toBeUndefined();
      expect(projection.statedNumbering.kind).toBe("none");
      break;
    case "change level":
      expect(projection.listReference).toEqual({ numId: 4, level: 1 });
      expect(projection.displayLabel).toBe("1.a.");
      expect(renderedAttrs.listNumFmt).toBe("lowerLetter");
      expect(projection.statedNumbering).toEqual({
        kind: "levelOnly",
        ilvl: 1,
      });
      break;
    case "new list":
      expect(projection.listReference).toBeDefined();
      expect(projection.listReference?.numId).not.toBe(4);
      expect(projection.listReference?.level).toBe(0);
      expect(projection.displayLabel).toBe("1.");
      expect(renderedAttrs.listNumFmt).toBe("decimal");
      expect(projection.statedNumbering.kind).toBe("reference");
      break;
    default: {
      const unreachable: never = request;
      throw new Error(`Unknown numbering request: ${unreachable}`);
    }
  }
};

test("rejecting a suggested property change keeps style numbering inherited", async () => {
  await exercise({
    numId: 4,
    level: 0,
    operation: "carry",
    decision: "reject",
    numberingSource: "style",
  });
});

test("style-numbered requests keep effective membership aligned with saved rendering", async () => {
  for (const request of [
    "toggle bullet",
    "toggle number",
    "change level",
    "new list",
    "cancel",
  ] as const) {
    await assertStyleNumberingRequest(request);
  }
});

test(
  "tracked property records and resolution preserve style numbering provenance",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 1, max: 20 }),
        fc.integer({ min: 0, max: 8 }),
        async (numId, level) => {
          for (const operation of [
            "carry",
            "list",
            "carry then list",
          ] as const) {
            for (const decision of ["accept", "reject"] as const) {
              for (const numberingSource of [
                "style",
                "paragraph",
                "style-level",
              ] as const) {
                await exercise({
                  numId,
                  level,
                  operation,
                  decision,
                  numberingSource,
                });
              }
            }
          }
        },
      ),
      {
        numRuns: 20,
        id: "tracked property records and resolution preserve style numbering provenance",
      },
    );
  },
  propertyTestTimeout(30_000),
);

const pendingCounterProjection = (doc: PMNode) => {
  const streams = {
    final: createListCounterState(),
    original: createListCounterState(),
  };
  const final: (string | null)[] = [];
  const original: (string | null)[] = [];
  doc.forEach((node) => {
    const projected = advanceVisibleListMarker(
      expectParagraphAttrs(node),
      streams,
    );
    final.push(
      projected.advances.find(({ stream }) => stream === "final")?.marker ??
        null,
    );
    original.push(
      projected.advances.find(({ stream }) => stream === "original")?.marker ??
        null,
    );
  });
  return { final, original, streams };
};

const resolvedCounterProjection = (doc: PMNode) => {
  const counters = createListCounterState();
  const markers: (string | null)[] = [];
  doc.forEach((node) =>
    markers.push(advanceListMarker(expectParagraphAttrs(node), counters)),
  );
  return { markers, counters };
};

test(
  "pending style-numbering counter streams equal resolved documents",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 1, max: 20 }),
        fc.integer({ min: 0, max: 8 }),
        async (numId, level) => {
          for (const authored of [
            "absent",
            "levelOnly",
            "reference",
            "none",
          ] as const) {
            for (const transition of [
              "remove",
              "switch",
              "style then switch",
            ] as const) {
              const source = sourceDocument({
                numId,
                level,
                numberingSource: "style",
              });
              const target = source.package.document.content.at(1);
              if (target?.type !== "paragraph")
                throw new Error("Expected target paragraph");
              const overrides = {
                absent: undefined,
                levelOnly: { kind: "levelOnly", ilvl: level },
                none: { kind: "none" },
                reference: paragraphNumberingReference({ numId, ilvl: level }),
              } as const;
              const numPr = overrides[authored];
              target.formatting = {
                styleId: "Numbered",
                ...(numPr === undefined ? {} : { numPr }),
              };
              source.package.document.content.push({
                type: "paragraph",
                formatting: { styleId: "Numbered" },
                content: [
                  {
                    type: "run",
                    content: [{ type: "text", text: "Following" }],
                  },
                ],
              });
              const document = await parseDocx(await createDocx(source));
              let state = EditorState.create({
                doc: toProseDoc(document),
                plugins: [
                  createDocumentStylesPlugin(document.package.styles),
                  createDocumentNumberingPlugin(document.package.numbering),
                  createSuggestionModePlugin(true, "Reviewer"),
                ],
              });
              const position = state.doc.child(0).nodeSize;
              if (transition === "style then switch") {
                const tr = state.tr;
                carryParagraphProperties({
                  tr,
                  position,
                  source: state.doc.child(0),
                  styleResolver: getDocumentStyleResolver(state),
                  numbering: getDocumentNumbering(state),
                  revision: {
                    id: 42,
                    author: "Reviewer",
                    date: "2026-09-01T00:00:00Z",
                  },
                });
                state = state.apply(tr);
              }
              state = state.apply(
                state.tr.setSelection(
                  TextSelection.create(state.doc, position + 1),
                ),
              );
              const runtime = ListExtension().onSchemaReady({ schema });
              const command =
                transition === "remove"
                  ? runtime.commands?.["removeList"]?.()
                  : runtime.commands?.["toggleBulletList"]?.();
              if (!command) throw new Error("Expected list transition command");
              command(state, (tr) => {
                state = state.apply(tr);
              });
              for (const pendingDoc of [
                state.doc,
                toProseDoc(
                  await parseDocx(
                    await repackDocx(
                      fromProseDoc(state.doc, document, {
                        stylesheetSource: { type: "package" },
                      }),
                    ),
                  ),
                ),
              ]) {
                const pending = pendingCounterProjection(pendingDoc);
                for (const decision of ["accept", "reject"] as const) {
                  let resolved = EditorState.create({
                    doc: pendingDoc,
                    plugins: [
                      createDocumentStylesPlugin(document.package.styles),
                      createDocumentNumberingPlugin(document.package.numbering),
                    ],
                  });
                  const resolve =
                    decision === "accept" ? acceptAllChanges : rejectAllChanges;
                  resolve()(resolved, (tr) => {
                    resolved = resolved.apply(tr);
                  });
                  const expected = resolvedCounterProjection(resolved.doc);
                  const stream = decision === "accept" ? "final" : "original";
                  expect(
                    pending[stream],
                    `${authored}/${transition}/${decision}`,
                  ).toEqual(expected.markers);
                  expect(pending.streams[stream]).toEqual(expected.counters);
                }
              }
            }
          }
        },
      ),
      {
        numRuns: 10,
        id: "pending style-numbering counter streams equal resolved documents",
      },
    );
  },
  propertyTestTimeout(30_000),
);

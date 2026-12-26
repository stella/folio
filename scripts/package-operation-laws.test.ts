import { TaggedError } from "better-result";
/** Package byte and scope laws extend the corpus oracle to every operation kind in unit CI. */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";
import { cloneDocumentWithParagraphPropertySources } from "@stll/folio-core/docx/document-clone";
import { parseDocx } from "@stll/folio-core/docx/parser";
import { createDocx } from "@stll/folio-core/docx/rezip";

import { visitDocxParagraphs } from "../packages/core/src/docx/paragraphTraversal";
import { opSeedArbitrary } from "../packages/docx-core/src/ops/__tests__/documentArbitraries";
import { applyDocumentOps } from "../packages/docx-core/src/ops/apply";
import { normalizeForOps } from "../packages/docx-core/src/ops/contract";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
} from "../packages/docx-core/src/ops/types";
import { failureMarker } from "../test/consumer-scenarios/support/failure-fingerprints";
import {
  captureDocumentArbitrary,
  GENERATED_PACKAGE_OP_KINDS,
  GENERATED_PACKAGE_STORIES,
  generatedCaseFor,
  LATER_PACKAGE_OP_KINDS,
  packageDocumentArbitrary,
  PINNED_PACKAGE_OP_KINDS,
} from "../test/generators/packageOperationArbitraries";
import {
  OPERATION_LAW_DISPOSITIONS,
  type OperationLawDisposition,
} from "../test/operation-law-dispositions";
import {
  assertKnownProperty,
  assertProperty,
  propertyTestTimeout,
} from "../test/property-testing";
import {
  inverseSequenceFailures,
  serializedInverseStepFailures,
} from "./lib/corpus-invariants/op-inverse";
import {
  localityStepFailures,
  serializedLocalityStepFailures,
} from "./lib/corpus-invariants/op-locality";
import {
  exactOpModel,
  generateOpSequence,
  sameOpModel,
  serializedOpParts,
  serializeOpDocument,
} from "./lib/corpus-invariants/op-sequences";
import { operationPackageBytes } from "./lib/corpus-invariants/package-fixtures";

class OperationPackageLawError extends TaggedError("OperationPackageLawError")<{
  message: string;
}> {}

const LAW_TITLE =
  "every operation preserves package inverse and declared scope laws";
const LAW_KEY = `scripts/package-operation-laws.test.ts::${LAW_TITLE}`;

const knownFailures = (disposition: OperationLawDisposition, kind: string) => {
  if (disposition === "holds") return [];
  const issues = "knownIssue" in disposition ? [disposition] : disposition;
  return issues.map(({ knownIssue, fingerprint }) => ({
    family: knownIssue,
    fingerprint,
    matches: (value: readonly unknown[]) => value.at(0) === kind,
  }));
};

type UnexpectedFailureOptions = {
  kind: keyof typeof OPERATION_LAW_DISPOSITIONS;
  failures: readonly string[];
  disposition?: OperationLawDisposition;
};
const unexpectedFailure = ({
  kind,
  failures,
  disposition = OPERATION_LAW_DISPOSITIONS[kind],
}: UnexpectedFailureOptions) => {
  const expected = knownFailures(disposition, kind);
  return failures.find((message) => {
    const marker = failureMarker({
      test: LAW_KEY,
      seed: 0,
      repro: "",
      failure: new OperationPackageLawError({ message }),
    });
    return !expected.some(
      ({ fingerprint }) => fingerprint === marker.fingerprint,
    );
  });
};

test("a recorded inverse symptom cannot hide a new scope violation", () => {
  const inverse =
    "joinBlocks inverse changed the original serialized package parts: word/header1.xml";
  const scope =
    "joinBlocks changed unrelated serialized part: word/comments.xml";
  expect(
    unexpectedFailure({
      kind: "joinBlocks",
      failures: [inverse, scope],
      disposition: { knownIssue: "T4", fingerprint: "af2bdcaabf37424e" },
    }),
  ).toBe(scope);
  expect(unexpectedFailure({ kind: "insertText", failures: [inverse] })).toBe(
    inverse,
  );
});

test(
  "block deletion does not own comments whose ranges it leaves untouched",
  async () => {
    const before = (
      await fc.sample(packageDocumentArbitrary, { seed: 1336, numRuns: 1 })
    ).at(0);
    if (!before)
      throw new OperationPackageLawError({ message: "Missing law fixture" });
    const target = before.package.document.content.at(1);
    if (target?.type !== "paragraph" || !target.paraId)
      throw new OperationPackageLawError({
        message: "Missing block deletion target",
      });
    const document = structuredClone(before);
    delete document.package.document.comments;
    const failures = localityStepFailures({
      before,
      op: {
        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
        story: "main",
        blockIds: [target.paraId],
      },
      edit: {
        document,
        inverse: [],
        touched: { modified: [], inserted: [], removed: [] },
        revisions: [],
        folded: [],
      },
    });
    expect(failures).toContain(
      "deleteBlocks changed records outside its declared story and section fields",
    );
  },
  propertyTestTimeout(10_000),
);

const assertPackageOperationLaws = async ({
  kind,
  document,
  seed,
  story,
}: Parameters<typeof generatedCaseFor>[0]) => {
  const bytes = await operationPackageBytes(document, seed);
  const packaged = normalizeForOps(
    await parseDocx(bytes, { preloadFonts: false }),
  );
  const generated = generatedCaseFor({ document: packaged, seed, story, kind });
  expect(generated.op.type).toBe(kind);
  const before = generated.document;
  const originalModel = exactOpModel(before);
  const originalXml = serializeOpDocument(before);
  const control = await serializedOpParts(before);
  if (kind === "joinBlocks" || kind === "setParagraphProps") {
    // Anchor the inverse control to authored bytes, so losing captures before
    // the baseline cannot make both sides agree on an already damaged package.
    const source = await ZipArchive.read(bytes);
    for (const part of source
      .entries()
      .filter(({ path }) =>
        /^word\/(?:document|header[^/]*|footer[^/]*)\.xml$/u.test(path),
      )) {
      const xml = await part.text();
      // The XML parser normalizes CR and CRLF before capturing paragraph XML.
      const capturedPrefix = xml
        .replace(/\r\n?/gu, "\n")
        .match(/<w:pPr>\s+/u)
        ?.at(0);
      if (capturedPrefix === undefined)
        throw new OperationPackageLawError({
          message: "Authored paragraph whitespace is missing.",
        });
      const saved = control.get(part.path);
      if (saved === undefined)
        throw new OperationPackageLawError({
          message: `The baseline lost ${part.path}.`,
        });
      expect(
        new TextDecoder().decode(saved).replace(/\r\n?/gu, "\n"),
      ).toContain(capturedPrefix);
    }
  }
  const applied = applyDocumentOps(before, [generated.op]);
  if (applied.isErr())
    throw new OperationPackageLawError({
      message: `${kind} refused generated case: ${applied.error.reason}: ${applied.error.message}`,
    });
  const edit = applied.value;
  const step = { before, op: generated.op, edit };
  const failures = inverseSequenceFailures({
    original: before,
    originalModel,
    originalXml,
    document: edit.document,
    steps: [step],
    inverse: [...edit.inverse],
    mutations: sameOpModel(before, originalModel) ? [] : [kind],
    refusals: [],
  });
  failures.push(...localityStepFailures(step));
  const restored = applyDocumentOps(edit.document, edit.inverse);
  if (restored.isOk()) {
    const restoredParts = await serializedOpParts(restored.value.document);
    failures.push(
      ...serializedInverseStepFailures({
        step,
        control,
        restored: restoredParts,
      }),
    );
  }
  const edited = await serializedOpParts(edit.document);
  failures.push(
    ...serializedLocalityStepFailures({
      step,
      control,
      edited,
      documentPart: "word/document.xml",
    }),
  );
  if (failures.length > 0)
    throw new OperationPackageLawError({
      message: unexpectedFailure({ kind, failures }) ?? failures.join("\n"),
    });
};

test(
  "every declared operation and story pair preserves package laws",
  async () => {
    const fixture = (
      await fc.sample(packageDocumentArbitrary, { seed: 1336, numRuns: 1 })
    ).at(0);
    const operationSeed = (
      await fc.sample(opSeedArbitrary, { seed: 1339, numRuns: 1 })
    ).at(0);
    if (!fixture || !operationSeed)
      throw new OperationPackageLawError({ message: "Missing law fixture" });
    const examples = GENERATED_PACKAGE_OP_KINDS.flatMap((kind) =>
      GENERATED_PACKAGE_STORIES.map(
        (
          story,
        ): [
          typeof kind,
          typeof fixture,
          typeof operationSeed,
          typeof story,
        ] => [kind, fixture, operationSeed, story],
      ),
    );
    const exercised = new Set<string>();
    for (const [kind, document, seed, story] of examples) {
      await assertPackageOperationLaws({ kind, document, seed, story });
      exercised.add(JSON.stringify([kind, story]));
    }
    expect(exercised).toEqual(
      new Set(
        GENERATED_PACKAGE_OP_KINDS.flatMap((kind) =>
          GENERATED_PACKAGE_STORIES.map((story) =>
            JSON.stringify([kind, story]),
          ),
        ),
      ),
    );
    expect(exercised.size).toBeGreaterThan(0);
  },
  propertyTestTimeout(120_000),
);

type LawKinds = readonly (keyof typeof OPERATION_LAW_DISPOSITIONS)[];

const operationLaw = (kinds: LawKinds) =>
  fc.property(
    fc.constantFrom(...kinds),
    packageDocumentArbitrary,
    opSeedArbitrary,
    fc.constantFrom(...GENERATED_PACKAGE_STORIES),
    async (kind, document, seed, story) =>
      assertPackageOperationLaws({ kind, document, seed, story }),
  );

const expectedFailuresOf = (kinds: LawKinds) =>
  kinds.flatMap((kind) =>
    knownFailures(OPERATION_LAW_DISPOSITIONS[kind], kind),
  );

type LaterPackageOpKind = Exclude<
  DocumentOp["type"],
  (typeof PINNED_PACKAGE_OP_KINDS)[number]
>;

/**
 * A kind added after the pinned draw order gets a law of its own, so adding
 * one never moves the case another law's pinned seed reaches. Each states the
 * literal ID its seeds select; a kind with a recorded known failure needs a
 * known-failure law instead.
 */
const LATER_KIND_LAWS = {
  setDrawing: () =>
    test(
      "setDrawing preserves package inverse and declared scope laws",
      async () => {
        const kinds = [DOCUMENT_OP_TYPES.SET_DRAWING];
        expect(expectedFailuresOf(kinds)).toEqual([]);
        await assertProperty(operationLaw(kinds), {
          numRuns: 20,
          id: "setDrawing preserves package inverse and declared scope laws",
        });
      },
      propertyTestTimeout(60_000),
    ),
} satisfies Record<LaterPackageOpKind, () => void>;

test(
  "every operation preserves package inverse and declared scope laws",
  async () => {
    expect(
      new Set([...PINNED_PACKAGE_OP_KINDS, ...LATER_PACKAGE_OP_KINDS]),
    ).toEqual(new Set(Object.values(DOCUMENT_OP_TYPES)));
    expect(new Set(Object.keys(LATER_KIND_LAWS))).toEqual(
      new Set(LATER_PACKAGE_OP_KINDS),
    );
    const expected = expectedFailuresOf(PINNED_PACKAGE_OP_KINDS);
    if (expected.length > 0)
      await assertKnownProperty(operationLaw(PINNED_PACKAGE_OP_KINDS), {
        numRuns: 135,
        expectedFailures: expected,
        id: "every operation preserves package inverse and declared scope laws",
      });
    else
      await assertProperty(operationLaw(PINNED_PACKAGE_OP_KINDS), {
        numRuns: 135,
        id: "every operation preserves package inverse and declared scope laws without known failures",
      });
  },
  propertyTestTimeout(120_000),
);

for (const register of Object.values(LATER_KIND_LAWS)) register();

test(
  "paragraph property package inverses retain authored stories",
  async () => {
    await assertProperty(
      fc.property(
        captureDocumentArbitrary,
        opSeedArbitrary,
        fc.constantFrom(...GENERATED_PACKAGE_STORIES),
        async (document, seed, story) => {
          await assertPackageOperationLaws({
            kind: "setParagraphProps",
            document,
            seed,
            story,
          });
        },
      ),
      {
        numRuns: 100,
        id: "paragraph property package inverses retain authored stories",
      },
    );
  },
  propertyTestTimeout(60_000),
);

test(
  "join package inverses retain authored stories",
  async () => {
    await assertProperty(
      fc.property(
        captureDocumentArbitrary,
        opSeedArbitrary,
        fc.constantFrom(...GENERATED_PACKAGE_STORIES),
        async (document, seed, story) => {
          await assertPackageOperationLaws({
            kind: "joinBlocks",
            document,
            seed,
            story,
          });
        },
      ),
      { numRuns: 100, id: "join package inverses retain authored stories" },
    );
  },
  propertyTestTimeout(60_000),
);

test(
  "operation sequence generation retains the parsed package control",
  async () => {
    await assertProperty(
      fc.property(
        captureDocumentArbitrary,
        fc.integer({ min: 0, max: 0x7fffffff }),
        fc.constantFrom(" ", "\n", "\r\n", "\t"),
        async (document, seed, whitespace) => {
          const zip = await ZipArchive.read(await createDocx(document));
          const xml = await zip.entry("word/document.xml")?.text();
          if (!xml) throw new TypeError("Missing document part");
          expect(xml).toContain("<w:pPr>");
          zip.set(
            "word/document.xml",
            xml.replaceAll("<w:pPr>", `<w:pPr>${whitespace}`),
          );
          const bytes = (await zip.generate({ compression: "store" })).buffer;
          const parsed = normalizeForOps(
            await parseDocx(bytes, { preloadFonts: false }),
          );
          const control = await serializedOpParts(parsed);
          const sequence = generateOpSequence(parsed, seed);
          const initial = await serializedOpParts(sequence.original);
          expect(initial).toEqual(control);
          const withoutCaptures = cloneDocumentWithParagraphPropertySources(
            sequence.original,
          );
          let removed = 0;
          visitDocxParagraphs(
            { documentBody: withoutCaptures.package.document },
            (paragraph) => {
              for (const key of Object.getOwnPropertySymbols(paragraph)) {
                if (key.description !== "paragraphPropertyCapture") continue;
                expect(Reflect.deleteProperty(paragraph, key)).toBe(true);
                removed++;
              }
            },
          );
          expect(removed).toBeGreaterThan(0);
          expect(
            structuredClone(withoutCaptures.package.document.content),
          ).toStrictEqual(
            structuredClone(sequence.original.package.document.content),
          );
          const mutated = await serializedOpParts(withoutCaptures);
          expect(mutated.get("word/document.xml")).not.toEqual(
            control.get("word/document.xml"),
          );
        },
      ),
      {
        numRuns: 12,
        id: "operation sequence generation retains the parsed package control",
      },
    );
  },
  propertyTestTimeout(60_000),
);

test(
  "created story removal restores authored package registrations exactly",
  async () => {
    await assertProperty(
      fc.property(
        packageDocumentArbitrary,
        opSeedArbitrary,
        async (document, seed) => {
          await assertPackageOperationLaws({
            kind: "removeHeaderFooter",
            document,
            seed,
            story: "main",
          });
        },
      ),
      {
        numRuns: 30,
        id: "created story removal restores authored package registrations exactly",
      },
    );
  },
  propertyTestTimeout(30_000),
);

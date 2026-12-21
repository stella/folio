/**
 * A canonical headless reviewer's save gives back what it reads.
 *
 * Each case draws a document a reviewer lists every story of (or a body with
 * review marks of every shape) and one public operation built from the
 * blocks a reader sees, applied directly or tracked. The reviewer saves
 * through the editor's canonical save, and a canonical reviewer reopened on
 * the saved package reads exactly what the saving reviewer read. A second
 * save of the reopened package is a fixed point of those reads, and
 * resolving every change after the save gives what resolving it before the
 * save gives.
 */

import { describe, expect, test } from "bun:test";
import fc from "fast-check";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";

import {
  createEditorIntentIdAllocator,
  createSequencer,
  idLeaseHolds,
  leasedIdCensus,
  OP_STORIES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { reviewerDocumentArbitrary } from "../../../../test/generators/reviewerDocumentArbitraries";
import {
  type OperationDraw,
  operationDrawArbitrary,
  operationFor,
} from "../../../../test/generators/reviewerOperationDraws";
import { checkCoverageSample } from "../../../../test/property-coverage";
import { namedProperty } from "../../../../test/property-symptoms";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { CanonicalSessionError } from "../canonical/canonicalSession";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import type { Document, ParagraphContent, Run } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const FIXTURES_DIR = path.join(
  import.meta.dir,
  "../docx/__tests__/__fixtures__/corpus",
);

const FIXTURE_FILES: string[] = readdirSync(FIXTURES_DIR)
  .filter((name) => name.endsWith(".docx"))
  .sort();

const readFixture = (filename: string): ArrayBuffer => {
  const bytes = readFileSync(path.join(FIXTURES_DIR, filename));
  return bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  );
};

/** The package as a host stores it: every paragraph and control identified. */
const ingested = async (buffer: ArrayBuffer): Promise<ArrayBuffer> => {
  const prepared = await prepareCanonicalDocxInput(buffer);
  if (prepared.isErr()) throw prepared.error;
  return prepared.value.slice().buffer;
};

type Reviewer = FolioDocxReviewer;
type Mode = "direct" | "tracked-changes";

const open = (buffer: ArrayBuffer): Promise<Reviewer> =>
  FolioDocxReviewer.fromBuffer(buffer.slice(0), {
    author: "Canonical Reviewer",
    session: "canonical",
  });

/** Every read a save must give back. */
const reads = (reviewer: Reviewer) => ({
  content: reviewer.getContent(),
  text: reviewer.getContentAsText({ annotated: true }),
  notes: reviewer.getNotesAsText(),
  stories: reviewer.listStories(),
  readStory: reviewer
    .listStories()
    .map(({ handle }) => reviewer.readStory(handle)),
  changes: reviewer.getChanges(),
  comments: reviewer.getComments(),
  numbering: reviewer.readNumberingDefinitions(),
  // A save stamps the package's modified time; every other property stays.
  properties: { ...reviewer.getDocumentProperties(), modified: undefined },
});

const PARAGRAPH_ID = /\bw14:paraId="([0-9A-Fa-f]{8})"/gu;

/** Every paragraph id the package's XML parts hold, upper-cased. */
const packageParagraphIds = async (
  buffer: ArrayBuffer,
): Promise<Set<string>> => {
  const zip = await ZipArchive.read(buffer.slice(0));
  const ids = new Set<string>();
  for (const name of zip.paths()) {
    if (!name.endsWith(".xml")) continue;
    const xml = (await zip.entry(name)?.text()) ?? "";
    for (const [, id = ""] of xml.matchAll(PARAGRAPH_ID))
      ids.add(id.toUpperCase());
  }
  return ids;
};

/**
 * The reads as a reopened package gives them: a minted id the save wrote is a
 * package fact once written, so a paragraph holding one reads stable after
 * the save. Only that stability may change; the id and every other read stay.
 */
const asSavedWith = (value: unknown, written: ReadonlySet<string>): unknown => {
  if (Array.isArray(value))
    return value.map((item) => asSavedWith(item, written));
  // Only plain records hold ids; a date or other value stays as it is.
  if (
    typeof value !== "object" ||
    value === null ||
    Object.getPrototypeOf(value) !== Object.prototype
  )
    return value;
  const entries = Object.entries(value).map(
    ([key, item]) => [key, asSavedWith(item, written)] as const,
  );
  const record = Object.fromEntries(entries);
  const id = record["id"];
  if (
    record["idStability"] === "positional" &&
    typeof id === "string" &&
    written.has(id.toUpperCase())
  )
    delete record["idStability"];
  return record;
};

/** The body once every change is resolved, or `null` when that refuses. */
const resolvedBody = (
  reviewer: Reviewer,
  resolution: "accept" | "reject",
): string | null => {
  try {
    const { skipped } =
      resolution === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
    return skipped.length > 0 ? null : reviewer.getContentAsText();
  } catch (error) {
    if (CanonicalSessionError.is(error)) return null;
    throw error;
  }
};

type SaveOutcome =
  | "saved"
  | "notAPackage"
  | "sessionRefused"
  | "noOperation"
  | "refusedOperation";

const saveLaws = async (
  buffer: ArrayBuffer,
  draw: OperationDraw,
  mode: Mode,
): Promise<SaveOutcome> => {
  let reviewer: Reviewer;
  try {
    reviewer = await open(buffer);
  } catch (error) {
    if (CanonicalSessionError.is(error)) return "sessionRefused";
    throw error;
  }
  const operation = operationFor(reviewer, draw);
  if (operation === null) return "noOperation";
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      operations: [operation],
      mode,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  if (result.applied.length === 0) return "refusedOperation";

  const before = reads(reviewer);
  const saved = await reviewer.toBuffer();
  const reopened = await open(saved);
  // Ids the save wrote that the opened package did not hold.
  const sourceIds = await packageParagraphIds(buffer);
  const written = new Set(
    [...(await packageParagraphIds(saved))].filter((id) => !sourceIds.has(id)),
  );
  const expected = asSavedWith(before, written);
  expect(reads(reopened)).toEqual(expected);
  // Saving the reopened package writes the same reads again.
  expect(reads(await open(await reopened.toBuffer()))).toEqual(expected);

  // Resolving after the save gives what resolving before it gives.
  for (const resolution of ["accept", "reject"] as const) {
    const live = await open(buffer);
    live.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        operations: [operation],
        mode,
      },
      { snapshot: live.snapshot(), undefinedReferences: "refuse" },
    );
    const liveBody = resolvedBody(live, resolution);
    const savedBody = resolvedBody(await open(saved), resolution);
    // Either both resolve, to the same body, or both refuse.
    expect(savedBody).toBe(liveBody);
  }
  return "saved";
};

/** The generated model as a package, or nothing when the writer refuses it. */
const packaged = async (document: Document): Promise<ArrayBuffer | null> => {
  try {
    return await ingested(await createDocx(structuredClone(document)));
  } catch {
    return null;
  }
};

const generatedSaves = (tally: Map<SaveOutcome, number>) =>
  fc.asyncProperty(
    reviewerDocumentArbitrary,
    operationDrawArbitrary,
    fc.constantFrom<Mode>("direct", "tracked-changes"),
    async (document, draw, mode) => {
      const buffer = await packaged(document);
      const outcome =
        buffer === null ? "notAPackage" : await saveLaws(buffer, draw, mode);
      tally.set(outcome, (tally.get(outcome) ?? 0) + 1);
    },
  );

type FieldKind = "simple" | "complex";

/** A linked, wrapped field: the simple form is captured on its first parse. */
const fieldDeletionDocument = (kind: FieldKind, result: string): Document => {
  const document = createEmptyDocument();
  const paragraph = document.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") {
    throw new Error("an empty document must start with a paragraph");
  }
  const run = {
    type: "run",
    content: [{ type: "text", text: result }],
  } satisfies Run;
  const field: ParagraphContent =
    kind === "simple"
      ? {
          type: "simpleField",
          fieldType: "PAGE",
          instruction: "PAGE",
          content: [run],
        }
      : {
          type: "complexField",
          fieldType: "PAGE",
          instruction: "PAGE",
          fieldCode: [],
          fieldResult: [run],
        };
  paragraph.content = [
    {
      type: "hyperlink",
      anchor: "page",
      children: [
        {
          type: "inlineWrapper",
          kind: "bidi",
          control: "embedding",
          content: [field],
        },
      ],
    },
  ];
  document.package.document.content.push({ type: "paragraph", content: [] });
  return document;
};

const trackedFieldDeletionSaves = fc.asyncProperty(
  fc.constantFrom<FieldKind>("simple", "complex"),
  fc.constantFrom("3", "page", "é"),
  async (kind, result) => {
    const buffer = await packaged(fieldDeletionDocument(kind, result));
    expect(buffer).not.toBeNull();
    if (buffer === null) return;
    expect(
      await saveLaws(
        buffer,
        { kind: "deleteBlock", block: 0, word: 0, text: "" },
        "tracked-changes",
      ),
    ).toBe("saved");
  },
);

const splitRevisionSource = {
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "00000002",
          content: [
            {
              type: "insertion",
              info: { id: 1, author: "A" },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "a" }],
                },
                {
                  type: "hyperlink",
                  rId: "rId9",
                  href: "https://example.org",
                  children: [],
                },
                {
                  type: "mathEquation",
                  display: "inline",
                  ommlXml: "<m:oMath/>",
                },
              ],
            },
          ],
        },
        { type: "paragraph", paraId: "00000003", content: [] },
      ],
    },
  },
} satisfies Document;

const GENERATED_RUNS = 30;
const COVERAGE_RUNS = 30;

describe("a canonical reviewer's save gives back what it reads", () => {
  test("corpus fixtures are present", () => {
    expect(FIXTURE_FILES.length).toBeGreaterThan(0);
  });

  const fixtureOutcomes = new Map<string, SaveOutcome>();
  test.each(FIXTURE_FILES)(
    "%s: a tracked replacement saves and reopens to the same reads",
    async (filename) => {
      fixtureOutcomes.set(
        filename,
        await saveLaws(
          await ingested(readFixture(filename)),
          { kind: "replaceInBlock", block: 0, word: 0, text: "revised" },
          "tracked-changes",
        ),
      );
    },
    propertyTestTimeout(30_000),
  );

  test("most corpus fixtures reach the save", () => {
    const saved = [...fixtureOutcomes.values()].filter(
      (outcome) => outcome === "saved",
    );
    expect(saved.length).toBeGreaterThanOrEqual(FIXTURE_FILES.length / 3);
  });

  test(
    "generated documents save and reopen to the same reads",
    async () => {
      await assertProperty(
        namedProperty(
          "save.reopen-same-reads",
          "Saved documents reopen to the same reads",
          generatedSaves(new Map()),
        ),
        {
          id: "generated documents save and reopen to the same reads",
          numRuns: GENERATED_RUNS,
        },
      );
    },
    propertyTestTimeout(120_000),
  );

  test(
    "tracked insertions beside split source revisions keep their ids when saved",
    async () => {
      const draw = {
        kind: "insertBeforeBlock",
        block: 400348703,
        word: 0,
        text: "revised",
      } as const satisfies OperationDraw;
      await assertProperty(
        namedProperty(
          "save.reopen-same-reads",
          "Saved documents reopen to the same reads",
          fc.asyncProperty(
            fc.constant(splitRevisionSource),
            fc.constant(draw),
            fc.constant("tracked-changes"),
            async (document, operation, writeMode) => {
              const buffer = await packaged(document);
              expect(buffer).not.toBeNull();
              if (buffer === null) return;
              expect(await saveLaws(buffer, operation, writeMode)).toBe(
                "saved",
              );
            },
          ),
        ),
        {
          id: "tracked insertions beside split source revisions keep their ids when saved",
          numRuns: 1,
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("a room grant and a client lease both exclude physical source wrappers", async () => {
    const buffer = await createDocx(structuredClone(splitRevisionSource));
    const { document } = await FolioDocxReviewer.openRoomBase(buffer);
    // The two continuation elements are not logical records the model reads.
    expect([...leasedIdCensus(document).revision]).toEqual([1]);
    const sequencer = createSequencer(document);
    const grant = sequencer.grantIdLease("reviewer").unwrap();
    expect(idLeaseHolds(grant, "revision", 2)).toBe(false);

    const allocation = createEditorIntentIdAllocator()(
      document,
      {
        type: "insertParagraphs",
        story: OP_STORIES.MAIN,
        at: { type: "before", blockId: "00000002" },
        paragraphs: [{ type: "paragraph", content: [] }],
      },
      {
        blocks: [
          { kind: "paragraph", start: 50, end: 60 },
          { kind: "revision", start: 2, end: 26 },
        ],
      },
    ).unwrap();
    expect(allocation.revisionId).toBe(3);
    expect(allocation.newIds.revision).not.toContain(2);
  });

  test(
    "tracked field deletions save and reopen across field kinds",
    async () => {
      await assertProperty(trackedFieldDeletionSaves, {
        id: "tracked field deletions save and reopen across field kinds",
        numRuns: 12,
        examples: [
          ["simple", "3"],
          ["complex", "3"],
        ],
      });
    },
    propertyTestTimeout(30_000),
  );

  test(
    "most generated cases reach the save",
    async () => {
      const tally = new Map<SaveOutcome, number>();
      await checkCoverageSample(generatedSaves(tally), COVERAGE_RUNS);
      expect(tally.get("saved") ?? 0).toBeGreaterThanOrEqual(COVERAGE_RUNS / 3);
    },
    propertyTestTimeout(120_000),
  );
});

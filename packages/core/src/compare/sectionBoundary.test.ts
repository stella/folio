import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import type {
  Document,
  Paragraph,
  SectionProperties,
  Table,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const OPTIONS = {
  author: "Section reviewer",
  timestamp: "2026-09-09T12:00:00.000Z",
} as const;

const SESSIONS: readonly HeadlessReviewerSession[] = ["canonical"];

const SECTION_A = {
  sectionStart: "nextPage",
  pageWidth: 10_000,
  pageHeight: 14_000,
  marginLeft: 720,
} as const satisfies SectionProperties;

const SECTION_B = {
  sectionStart: "oddPage",
  pageWidth: 11_000,
  pageHeight: 15_000,
  columnCount: 2,
  columnSpace: 500,
} as const satisfies SectionProperties;

const FOLLOWING_SECTION = {
  sectionStart: "continuous",
  pageWidth: 12_000,
  pageHeight: 16_000,
  marginRight: 900,
  titlePg: true,
} as const satisfies SectionProperties;

const paragraph = (
  paraId: string,
  text: string,
  sectionProperties?: SectionProperties,
): Paragraph => ({
  type: "paragraph",
  paraId,
  textId: paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
  ...(sectionProperties === undefined ? {} : { sectionProperties }),
});

const table = (text: string): Table => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [
        {
          type: "tableCell",
          content: [paragraph("10000001", text)],
        },
      ],
    },
  ],
});

const documentWith = (
  content: Document["package"]["document"]["content"],
): Document => {
  const document = createEmptyDocument();
  return {
    ...document,
    package: {
      ...document.package,
      document: { ...document.package.document, content },
    },
  };
};

const paragraphSectionProjection = (reviewer: FolioDocxReviewer) =>
  reviewer
    .toDocument()
    .package.document.content.filter(
      (block): block is Paragraph => block.type === "paragraph",
    )
    .map(({ paraId, sectionProperties }) => ({
      paraId,
      sectionProperties:
        sectionProperties === undefined
          ? null
          : Object.fromEntries(Object.entries(sectionProperties)),
    }));

const storyProjection = (reviewer: FolioDocxReviewer) => ({
  blocks: reviewer
    .snapshot()
    .blocks.map(({ id, kind, text }) => ({ id, kind, text })),
  sections: paragraphSectionProjection(reviewer),
  topLevelKinds: reviewer
    .toDocument()
    .package.document.content.map(({ type }) => type),
});

type ReopenResolvedOptions = {
  buffer: ArrayBuffer;
  mode: "accept" | "reject";
  /** The engine to resolve and reopen on; the default one when omitted. */
  session?: HeadlessReviewerSession;
};

const reopenResolved = async ({
  buffer,
  mode,
  session,
}: ReopenResolvedOptions): Promise<FolioDocxReviewer> => {
  const open = (saved: ArrayBuffer) =>
    FolioDocxReviewer.fromBuffer(
      saved,
      session === undefined ? {} : { session },
    );
  const reviewer = await open(buffer);
  if (mode === "accept") {
    reviewer.acceptAll();
  } else {
    reviewer.rejectAll();
  }
  const first = await reviewer.toBuffer();
  const second = await reviewer.toBuffer();
  const [concurrentFirst, concurrentSecond] = await Promise.all([
    reviewer.toBuffer(),
    reviewer.toBuffer(),
  ]);
  const documentXml = async (saved: ArrayBuffer) =>
    (await ZipArchive.read(saved)).entry("word/document.xml")?.text();
  const expectedXml = await documentXml(first);
  expect(await documentXml(second)).toBe(expectedXml);
  expect(await documentXml(concurrentFirst)).toBe(expectedXml);
  expect(await documentXml(concurrentSecond)).toBe(expectedXml);
  const [
    reopenedFirst,
    reopenedSecond,
    reopenedConcurrentFirst,
    reopenedConcurrentSecond,
  ] = await Promise.all([
    open(first),
    open(second),
    open(concurrentFirst),
    open(concurrentSecond),
  ]);
  const expectedProjection = storyProjection(reopenedFirst);
  expect(storyProjection(reopenedSecond)).toEqual(expectedProjection);
  expect(storyProjection(reopenedConcurrentFirst)).toEqual(expectedProjection);
  expect(storyProjection(reopenedConcurrentSecond)).toEqual(expectedProjection);
  return reopenedFirst;
};

const expectResolvedTerminals = async (
  baseDocument: Document,
  targetDocument: Document,
  session?: HeadlessReviewerSession,
) => {
  const [base, target] = await Promise.all([
    createDocx(baseDocument),
    createDocx(targetDocument),
  ]);
  const sessionOptions = session === undefined ? {} : { session };
  const [baseReviewer, targetReviewer] = await Promise.all([
    FolioDocxReviewer.fromBuffer(base, sessionOptions),
    FolioDocxReviewer.fromBuffer(target, sessionOptions),
  ]);
  const result = await compareDocx(base, target, {
    ...OPTIONS,
    ...sessionOptions,
  });
  if (result.isErr()) {
    throw result.error;
  }
  expect(result.value.verification).toEqual({ status: "verified" });
  const pendingXml = await (
    await ZipArchive.read(result.value.buffer)
  )
    .entry("word/document.xml")
    ?.text();
  expect(pendingXml).toMatch(/<w:rPr><w:del\b[^>]*\/><\/w:rPr><w:sectPr>/u);

  const [accepted, rejected] = await Promise.all([
    reopenResolved({ buffer: result.value.buffer, mode: "accept", session }),
    reopenResolved({ buffer: result.value.buffer, mode: "reject", session }),
  ]);
  expect(storyProjection(accepted)).toEqual(storyProjection(targetReviewer));
  expect(storyProjection(rejected)).toEqual(storyProjection(baseReviewer));
  return { baseReviewer, targetReviewer };
};

const expectPendingTerminals = async ({
  pendingDocument,
  acceptedDocument,
  rejectedDocument,
  session,
}: {
  pendingDocument: Document;
  acceptedDocument: Document;
  rejectedDocument: Document;
  session: HeadlessReviewerSession;
}) => {
  const [pending, accepted, rejected] = await Promise.all([
    createDocx(pendingDocument),
    createDocx(acceptedDocument),
    createDocx(rejectedDocument),
  ]);
  const [pendingZip, acceptedReviewer, rejectedReviewer] = await Promise.all([
    ZipArchive.read(pending),
    FolioDocxReviewer.fromBuffer(accepted),
    FolioDocxReviewer.fromBuffer(rejected),
  ]);
  const pendingXml = await pendingZip.entry("word/document.xml")?.text();
  expect(pendingXml).toMatch(
    /<w:pPr><w:rPr><w:ins\b[^>]*\/><\/w:rPr><w:sectPr>/u,
  );

  const [resolvedAccepted, resolvedRejected] = await Promise.all([
    reopenResolved({ buffer: pending, mode: "accept", session }),
    reopenResolved({ buffer: pending, mode: "reject", session }),
  ]);
  expect(storyProjection(resolvedAccepted)).toEqual(
    storyProjection(acceptedReviewer),
  );
  expect(storyProjection(resolvedRejected)).toEqual(
    storyProjection(rejectedReviewer),
  );
};

describe("tracked section-boundary ownership", () => {
  test("accept removes a source endpoint before an ordinary paragraph", async () => {
    // The paragraph left is the one whose mark stays: the second.
    await expectResolvedTerminals(
      documentWith([
        paragraph("00000001", "Alpha", SECTION_A),
        paragraph("00000002", "Beta"),
      ]),
      documentWith([paragraph("00000002", "AlphaBeta")]),
    );
  });

  test.each(SESSIONS)(
    "%s: reject removes an inserted endpoint and restores the source paragraph",
    async (session) => {
      const insertedMark = {
        kind: "ins" as const,
        info: { id: 1, author: "Section reviewer", date: OPTIONS.timestamp },
      };
      await expectPendingTerminals({
        session,
        pendingDocument: documentWith([
          {
            ...paragraph("00000001", "Alpha", SECTION_A),
            pPrMark: insertedMark,
          },
          paragraph("00000002", "Beta", FOLLOWING_SECTION),
        ]),
        acceptedDocument: documentWith([
          paragraph("00000001", "Alpha", SECTION_A),
          paragraph("00000002", "Beta", FOLLOWING_SECTION),
        ]),
        rejectedDocument: documentWith([
          paragraph("00000002", "AlphaBeta", FOLLOWING_SECTION),
        ]),
      });
    },
  );

  // An inserted break's section never stood in the original: rejecting the
  // break takes the section with it.
  test.each(SESSIONS)(
    "%s: rejecting a boundary after a table takes its section with it",
    async (session) => {
      const insertedMark = {
        kind: "ins" as const,
        info: { id: 1, author: OPTIONS.author, date: OPTIONS.timestamp },
      };
      await expectPendingTerminals({
        session,
        pendingDocument: documentWith([
          table("Cell"),
          {
            ...paragraph("00000001", "Alpha", SECTION_A),
            pPrMark: insertedMark,
          },
          paragraph("00000002", "Beta"),
        ]),
        acceptedDocument: documentWith([
          table("Cell"),
          paragraph("00000001", "Alpha", SECTION_A),
          paragraph("00000002", "Beta"),
        ]),
        rejectedDocument: documentWith([
          table("Cell"),
          paragraph("00000002", "AlphaBeta"),
        ]),
      });
    },
  );

  // The final section's revision is resolved in the same commit as the
  // paragraph marks, one of which takes a section break with it.
  test.each([{ removed: "base" }, { removed: "target" }] as const)(
    "resolves a section endpoint only the $removed has alongside a changed final section",
    async ({ removed }) => {
      const sectioned = documentWith([
        paragraph("00000001", "Alpha", SECTION_A),
        paragraph("00000002", "Beta"),
      ]);
      const unsectioned = documentWith([paragraph("00000002", "AlphaBeta")]);
      const withFinalSection = (
        document: Document,
        properties: SectionProperties,
      ): Document => ({
        ...document,
        package: {
          ...document.package,
          document: {
            ...document.package.document,
            finalSectionProperties: properties,
          },
        },
      });
      const base = withFinalSection(
        removed === "base" ? sectioned : unsectioned,
        SECTION_B,
      );
      const target = withFinalSection(
        removed === "base" ? unsectioned : sectioned,
        FOLLOWING_SECTION,
      );
      const result = await compareDocx(
        await createDocx(base),
        await createDocx(target),
        OPTIONS,
      );
      if (result.isErr()) throw result.error;
      expect(result.value.verification).toEqual({ status: "verified" });
      const finalSection = (reviewer: FolioDocxReviewer) =>
        reviewer.toDocument().package.document.finalSectionProperties;
      const [accepted, rejected] = await Promise.all([
        reopenResolved({ buffer: result.value.buffer, mode: "accept" }),
        reopenResolved({ buffer: result.value.buffer, mode: "reject" }),
      ]);
      expect(finalSection(accepted)).toMatchObject(FOLLOWING_SECTION);
      expect(finalSection(rejected)).toMatchObject(SECTION_B);
      const sections = (reviewer: FolioDocxReviewer) =>
        paragraphSectionProjection(reviewer).map(
          ({ sectionProperties }) => sectionProperties,
        );
      expect(sections(accepted)).toEqual(
        sections(await FolioDocxReviewer.fromBuffer(await createDocx(target))),
      );
      expect(sections(rejected)).toEqual(
        sections(await FolioDocxReviewer.fromBuffer(await createDocx(base))),
      );
    },
  );

  test("accept removes consecutive source section endpoints and reject restores them", async () => {
    const baseDocument = documentWith([
      paragraph("00000001", "Keep"),
      paragraph("00000002", "Delete section A", SECTION_A),
      paragraph("00000003", "Delete section B", SECTION_B),
      paragraph("00000004", "Tail", FOLLOWING_SECTION),
    ]);
    const targetDocument = documentWith([
      paragraph("00000001", "Keep"),
      paragraph("00000004", "Tail", FOLLOWING_SECTION),
    ]);
    const expectedBase = [
      { paraId: "00000001", sectionProperties: null },
      { paraId: "00000002", sectionProperties: SECTION_A },
      { paraId: "00000003", sectionProperties: SECTION_B },
      { paraId: "00000004", sectionProperties: FOLLOWING_SECTION },
    ];
    const expectedTarget = [
      { paraId: "00000001", sectionProperties: null },
      { paraId: "00000004", sectionProperties: FOLLOWING_SECTION },
    ];

    const { baseReviewer, targetReviewer } = await expectResolvedTerminals(
      baseDocument,
      targetDocument,
    );
    expect(paragraphSectionProjection(baseReviewer)).toEqual(expectedBase);
    expect(paragraphSectionProjection(targetReviewer)).toEqual(expectedTarget);
  });

  test("accept-all removes one section endpoint alongside ordinary deleted paragraphs", async () => {
    await expectResolvedTerminals(
      documentWith([
        paragraph("00000001", "Keep"),
        paragraph("00000002", "Remove section", SECTION_A),
        paragraph("00000003", "Remove ordinary"),
        paragraph("00000004", "Tail", FOLLOWING_SECTION),
      ]),
      documentWith([
        paragraph("00000001", "Keep"),
        paragraph("00000004", "Tail", FOLLOWING_SECTION),
      ]),
    );
  });

  test("an overlapping resolution cannot change the state captured by an in-flight save", async () => {
    const pending = await createDocx(
      documentWith([
        {
          ...paragraph("00000001", "Alpha", SECTION_A),
          pPrMark: {
            kind: "del",
            info: { id: 1, author: OPTIONS.author, date: OPTIONS.timestamp },
          },
        },
        {
          ...paragraph("00000002", "Beta", SECTION_B),
          pPrMark: {
            kind: "del",
            info: { id: 2, author: OPTIONS.author, date: OPTIONS.timestamp },
          },
        },
        paragraph("00000003", "Tail", FOLLOWING_SECTION),
      ]),
    );
    const reviewer = await FolioDocxReviewer.fromBuffer(pending);

    expect(reviewer.acceptChange(1)).toBe(true);
    const firstSave = reviewer.toBuffer();
    expect(reviewer.acceptChange(2)).toBe(true);
    const secondSave = reviewer.toBuffer();

    const [first, second] = await Promise.all([firstSave, secondSave]);
    const [reopenedFirst, reopenedSecond] = await Promise.all([
      FolioDocxReviewer.fromBuffer(first),
      FolioDocxReviewer.fromBuffer(second),
    ]);
    expect(storyProjection(reopenedFirst)).toEqual({
      blocks: [
        { id: "00000002", kind: "paragraph", text: "AlphaBeta" },
        { id: "00000003", kind: "paragraph", text: "Tail" },
      ],
      sections: [
        { paraId: "00000002", sectionProperties: SECTION_B },
        { paraId: "00000003", sectionProperties: FOLLOWING_SECTION },
      ],
      topLevelKinds: ["paragraph", "paragraph"],
    });
    expect(reopenedFirst.getChanges()).toHaveLength(1);
    expect(storyProjection(reopenedSecond)).toEqual({
      blocks: [{ id: "00000003", kind: "paragraph", text: "AlphaBetaTail" }],
      sections: [{ paraId: "00000003", sectionProperties: FOLLOWING_SECTION }],
      topLevelKinds: ["paragraph"],
    });
    expect(reopenedSecond.getChanges()).toHaveLength(0);
  });

  test.each(["canonical"] as const)(
    "accept removes an emptied endpoint before a table and reject restores it (%s)",
    async (session) => {
      await expectResolvedTerminals(
        documentWith([
          paragraph("00000001", "Remove", SECTION_B),
          table("Cell"),
          paragraph("00000002", "Tail", FOLLOWING_SECTION),
        ]),
        documentWith([
          table("Cell"),
          paragraph("00000002", "Tail", FOLLOWING_SECTION),
        ]),
        session,
      );
    },
  );
});

test.each(SESSIONS)(
  "%s: an inserted section imports its header part and keeps the rejected body unchanged",
  async (session) => {
    const base = documentWith([
      paragraph("00000001", "Alpha"),
      paragraph("00000002", "Tail"),
    ]);
    const target = documentWith([
      paragraph("00000001", "Alpha"),
      paragraph("00000003", "", {
        ...SECTION_A,
        headerReferences: [{ type: "default", rId: "rId_new_header" }],
      }),
      paragraph("00000002", "Tail"),
    ]);
    target.package.headers = new Map([
      [
        "rId_new_header",
        {
          type: "header",
          hdrFtrType: "default",
          content: [paragraph("00000004", "Section heading")],
        },
      ],
    ]);
    const baseBuffer = await createDocx(base);
    const result = await compareDocx(baseBuffer, await createDocx(target), {
      ...OPTIONS,
      session,
    });
    if (result.isErr()) throw result.error;
    expect(result.value.verification).toEqual({ status: "verified" });
    const { buffer } = result.value;
    const accepted = await reopenResolved({ buffer, mode: "accept", session });
    const endpoint = accepted
      .toDocument()
      .package.document.content.find(
        (block) =>
          block.type === "paragraph" &&
          block.sectionProperties?.headerReferences,
      );
    if (endpoint?.type !== "paragraph")
      throw new Error("Missing inserted section");
    const reference = endpoint.sectionProperties?.headerReferences?.at(0);
    if (!reference) throw new Error("Missing section header reference");
    expect(
      accepted.readStory({ type: "header", relationshipId: reference.rId })
        ?.text,
    ).toBe("Section heading");
    const original = await FolioDocxReviewer.fromBuffer(baseBuffer, {
      session,
    });
    const expectOriginal = (rejected: FolioDocxReviewer) => {
      expect(storyProjection(rejected)).toEqual(storyProjection(original));
      expect(
        rejected.listStories().filter(({ handle }) => handle.type === "header"),
      ).toEqual([]);
    };
    expectOriginal(await reopenResolved({ buffer, mode: "reject", session }));
    // Rejecting the inserted break alone takes its section, and the section's
    // own pending change, with it.
    const pending = await FolioDocxReviewer.fromBuffer(buffer, { session });
    const inserted = pending
      .getChanges()
      .find(({ type }) => type === "paragraphMarkInserted");
    if (inserted === undefined) throw new Error("Missing inserted break");
    expect(pending.rejectChange(inserted)).toBe(true);
    expect(pending.getChanges()).toEqual([]);
    expectOriginal(pending);
    expectOriginal(
      await FolioDocxReviewer.fromBuffer(await pending.toBuffer(), { session }),
    );
    // Rejecting only the section's change, its break still pending: an empty
    // previous record is how an added section is stored, so the section goes
    // and no default one stands in for it.
    const unsectioned = await FolioDocxReviewer.fromBuffer(buffer, { session });
    const sectionChange = unsectioned
      .getChanges()
      .find(({ type }) => type === "sectionPropertiesChanged");
    if (sectionChange === undefined) throw new Error("Missing section change");
    expect(unsectioned.rejectChange(sectionChange)).toBe(true);
    expect(unsectioned.getChanges().map(({ type }) => type)).toEqual([
      "paragraphMarkInserted",
    ]);
    const sections = (reviewer: FolioDocxReviewer) =>
      reviewer
        .toDocument()
        .package.document.content.map((block) =>
          block.type === "paragraph" ? (block.sectionProperties ?? null) : null,
        );
    expect(sections(unsectioned)).toEqual([null, null, null]);
    const reopened = await FolioDocxReviewer.fromBuffer(
      await unsectioned.toBuffer(),
      { session },
    );
    expect(sections(reopened)).toEqual([null, null, null]);
    reopened.acceptAll();
    expect(reopened.getChanges()).toEqual([]);
    expect(sections(reopened)).toEqual([null, null, null]);
  },
);

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type { Document, SectionProperties } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const OPTIONS = {
  author: "Section reviewer",
  timestamp: "2026-09-13T12:00:00.000Z",
} as const;

const SESSIONS = ["canonical"] as const;

const documentWithFinalSection = (
  finalSectionProperties: SectionProperties,
): Document => {
  const document = createEmptyDocument();
  return {
    ...document,
    package: {
      ...document.package,
      document: { ...document.package.document, finalSectionProperties },
    },
  };
};

const finalSection = (
  reviewer: FolioDocxReviewer,
): SectionProperties | undefined =>
  reviewer.toDocument().package.document.finalSectionProperties;

describe.each(SESSIONS)("%s session", (session) => {
  const open = (buffer: ArrayBuffer) =>
    FolioDocxReviewer.fromBuffer(buffer, { session });

  describe("final section property comparison", () => {
    test("tracks modeled body section properties and resolves through save and reopen", async () => {
      const base = documentWithFinalSection({
        pageWidth: 12_240,
        pageHeight: 15_840,
        marginLeft: 1_440,
        marginRight: 1_440,
        docGrid: { linePitch: 360 },
        titlePg: false,
      });
      const target = documentWithFinalSection({
        pageWidth: 11_000,
        pageHeight: 16_000,
        marginLeft: 1_800,
        marginRight: 1_800,
        columnCount: 2,
        columnSpace: 720,
        docGrid: { type: "lines", linePitch: 480, charSpace: 20 },
        titlePg: true,
        textDirection: "tbRl",
        formProtection: true,
        pageNumbering: { start: 4, format: "decimal" },
      });
      const [baseBuffer, targetBuffer] = await Promise.all([
        createDocx(base),
        createDocx(target),
      ]);
      const result = await compareDocx(baseBuffer, targetBuffer, {
        ...OPTIONS,
        session,
      });
      if (result.isErr()) throw result.error;

      expect(result.value.verification).toEqual({ status: "verified" });
      expect(result.value.changes).toContainEqual({
        kind: "section-properties",
        location: { story: { type: "main" } },
      });
      const pendingXml = await (
        await ZipArchive.read(result.value.buffer)
      )
        .entry("word/document.xml")
        ?.text();
      expect(pendingXml).toContain("<w:sectPrChange");

      const accepting = await open(result.value.buffer);
      expect(accepting.acceptAll().resolved).toBe(1);
      const acceptedReopened = await open(await accepting.toBuffer());
      expect(finalSection(acceptedReopened)).toEqual(
        finalSection(await open(targetBuffer)),
      );

      const rejecting = await open(result.value.buffer);
      expect(rejecting.rejectAll().resolved).toBe(1);
      const rejectedReopened = await open(await rejecting.toBuffer());
      expect(finalSection(rejectedReopened)).toEqual(
        finalSection(await open(baseBuffer)),
      );
    });

    // A body without `w:sectPr` has every section property at its default,
    // as an empty one does.
    test.each(["base", "target"] as const)(
      "tracks final section properties only the %s does not state",
      async (bare) => {
        const stated = documentWithFinalSection({
          pageWidth: 11_000,
          pageHeight: 16_000,
          marginLeft: 1_800,
          titlePg: true,
        });
        const unstated = createEmptyDocument();
        unstated.package.document.finalSectionProperties = undefined;
        const [baseBuffer, targetBuffer] = await Promise.all([
          createDocx(bare === "base" ? unstated : stated),
          createDocx(bare === "base" ? stated : unstated),
        ]);
        const bareXml = await (
          await ZipArchive.read(bare === "base" ? baseBuffer : targetBuffer)
        )
          .entry("word/document.xml")
          ?.text();
        expect(bareXml).not.toContain("<w:sectPr");
        const result = await compareDocx(baseBuffer, targetBuffer, {
          ...OPTIONS,
          session,
        });
        if (result.isErr()) throw result.error;
        expect(result.value.verification).toEqual({ status: "verified" });
        expect(result.value.changes).toContainEqual({
          kind: "section-properties",
          location: { story: { type: "main" } },
        });

        const resolvedFinalSection = async (mode: "accept" | "reject") => {
          const reviewer = await open(result.value.buffer);
          const outcome =
            mode === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
          expect(outcome.resolved).toBe(1);
          return finalSection(await open(await reviewer.toBuffer())) ?? {};
        };
        expect(await resolvedFinalSection("accept")).toEqual(
          finalSection(await open(targetBuffer)) ?? {},
        );
        expect(await resolvedFinalSection("reject")).toEqual(
          finalSection(await open(baseBuffer)) ?? {},
        );
      },
    );

    test("resolves individual final section revisions without hiding the remaining chain", async () => {
      const buffer = await createDocx(
        documentWithFinalSection({
          pageWidth: 12_240,
          propertyChanges: [
            {
              type: "sectionPropertyChange",
              info: { id: 71, author: OPTIONS.author, date: OPTIONS.timestamp },
              previousProperties: { pageWidth: 10_000 },
            },
            {
              type: "sectionPropertyChange",
              info: { id: 72, author: OPTIONS.author, date: OPTIONS.timestamp },
              previousProperties: { pageWidth: 11_000 },
            },
          ],
        }),
      );

      const rejectingEarlier = await open(buffer);
      expect(rejectingEarlier.getChanges().map(({ id }) => id)).toEqual([
        71, 72,
      ]);
      expect(rejectingEarlier.rejectChange(71)).toBe(true);
      expect(finalSection(rejectingEarlier)?.pageWidth).toBe(12_240);
      expect(rejectingEarlier.getChanges().map(({ id }) => id)).toEqual([72]);
      expect(rejectingEarlier.rejectChange(72)).toBe(true);
      expect(finalSection(rejectingEarlier)?.pageWidth).toBe(10_000);

      const acceptingEarlier = await open(buffer);
      expect(acceptingEarlier.acceptChange(71)).toBe(true);
      expect(acceptingEarlier.getChanges().map(({ id }) => id)).toEqual([72]);
      expect(acceptingEarlier.rejectChange(72)).toBe(true);
      expect(finalSection(acceptingEarlier)?.pageWidth).toBe(11_000);
    });
    test("resolves a revision shared by body content and final section properties", async () => {
      const info = { id: 73, author: OPTIONS.author, date: OPTIONS.timestamp };
      const document = documentWithFinalSection({
        pageWidth: 12_240,
        propertyChanges: [
          {
            type: "sectionPropertyChange",
            info,
            previousProperties: { pageWidth: 10_000 },
          },
        ],
      });
      document.package.document.content = [
        {
          type: "paragraph",
          content: [
            {
              type: "insertion",
              info,
              content: [
                { type: "run", content: [{ type: "text", text: "Inserted" }] },
              ],
            },
          ],
        },
      ];
      const archive = await ZipArchive.read(await createDocx(document));
      const xml = await archive.entry("word/document.xml")?.text();
      if (xml === undefined) throw new Error("Missing synthetic document part");
      archive.set(
        "word/document.xml",
        xml.replace(/(<w:sectPrChange[^>]*w:id=")[^"]+/, "$173"),
      );
      const buffer = (await archive.generate({ compression: "store" })).buffer;
      for (const mode of ["accept", "reject"] as const) {
        const reviewer = await open(buffer);
        const resolve = (id: number) =>
          mode === "accept"
            ? reviewer.acceptChange(id)
            : reviewer.rejectChange(id);
        expect(resolve(73)).toBe(true);
        if (session === "canonical") {
          // The session opens each record repeating an id under an id of its
          // own, so the section change resolves as a change of its own.
          const section = reviewer.getChanges();
          expect(section).toEqual([
            expect.objectContaining({ type: "sectionPropertiesChanged" }),
          ]);
          const id = section.at(0)?.id;
          expect(id).not.toBe(73);
          expect(id !== undefined && resolve(id)).toBe(true);
        }
        expect(reviewer.getChanges()).toEqual([]);
        expect(finalSection(reviewer)?.pageWidth).toBe(
          mode === "accept" ? 12_240 : 10_000,
        );
        const reopened = await open(await reviewer.toBuffer());
        expect(reopened.getChanges()).toEqual([]);
        expect(finalSection(reopened)?.pageWidth).toBe(
          mode === "accept" ? 12_240 : 10_000,
        );
      }
    });
  });

  test("Folio-exact header removal restores references on reject and removes retired parts on accept", async () => {
    const base = documentWithFinalSection({
      marginLeft: 1440,
      headerReferences: [{ type: "default", rId: "rId_header" }],
      footerReferences: [{ type: "first", rId: "rId_footer" }],
    });
    base.package.headers = new Map([
      [
        "rId_header",
        {
          type: "header",
          hdrFtrType: "default",
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Header" }] },
              ],
            },
          ],
        },
      ],
    ]);
    base.package.footers = new Map([
      [
        "rId_footer",
        {
          type: "footer",
          hdrFtrType: "first",
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Footer" }] },
              ],
            },
          ],
        },
      ],
    ]);
    const baseBuffer = await createDocx(base);
    const targetBuffer = await createDocx(
      documentWithFinalSection({ marginLeft: 1440 }),
    );
    const portable = await compareDocx(baseBuffer, targetBuffer, {
      ...OPTIONS,
      session,
    });
    // Standard markup tracks the parts' text and keeps both references, which
    // name empty parts once accepted (`headerFooterPresence.ts`).
    if (portable.isErr()) throw portable.error;
    expect(portable.value.verification).toEqual({ status: "verified" });
    expect(portable.value.compatibility).toEqual({
      status: "standard-ooxml",
    });
    const result = await compareDocx(baseBuffer, targetBuffer, {
      ...OPTIONS,
      revisionFormat: "folio-exact",
    });
    if (result.isErr()) throw result.error;
    expect(result.value.verification).toEqual({ status: "verified" });
    expect(result.value.compatibility).toEqual({
      status: "requires-folio",
      reasons: ["section-reference-history"],
    });
    const accepting = await open(result.value.buffer);
    const pendingSave = accepting.toBuffer();
    expect(accepting.acceptAll().resolved).toBe(1);
    expect(accepting.listStories()).toHaveLength(1);
    const acceptedBuffer = await accepting.toBuffer();
    const acceptedZip = await ZipArchive.read(acceptedBuffer);
    expect(
      acceptedZip
        .paths()
        .filter((name) => /^word\/(?:header|footer)\d*\.xml$/u.test(name)),
    ).toEqual([]);
    const accepted = await open(acceptedBuffer);
    expect(finalSection(accepted)).toEqual(
      finalSection(await open(targetBuffer)),
    );
    expect(accepted.listStories()).toHaveLength(1);
    const rejecting = await open(await pendingSave);
    expect(rejecting.rejectAll().resolved).toBe(1);
    const rejected = await open(await rejecting.toBuffer());
    expect(finalSection(rejected)).toEqual(
      finalSection(await open(baseBuffer)),
    );
    expect(rejected.listStories().map(({ text }) => text)).toContain("Header");
    expect(rejected.listStories().map(({ text }) => text)).toContain("Footer");
  });

  test.each(["accept", "reject"] as const)(
    "partial reference history survives saving after %s of the earlier change",
    async (decision) => {
      const references = (rId: string) => [{ type: "default" as const, rId }];
      const document = documentWithFinalSection({
        propertyChanges: [
          {
            type: "sectionPropertyChange",
            info: { id: 71, author: OPTIONS.author, date: OPTIONS.timestamp },
            previousProperties: {},
            previousReferences: { headerReferences: references("rId_a") },
          },
          {
            type: "sectionPropertyChange",
            info: { id: 72, author: OPTIONS.author, date: OPTIONS.timestamp },
            previousProperties: {},
            previousReferences: { headerReferences: references("rId_b") },
          },
        ],
      });
      document.package.headers = new Map(
        ["a", "b"].map((name) => [
          `rId_${name}`,
          {
            type: "header" as const,
            hdrFtrType: "default" as const,
            content: [
              {
                type: "paragraph" as const,
                content: [
                  {
                    type: "run" as const,
                    content: [{ type: "text" as const, text: name }],
                  },
                ],
              },
            ],
          },
        ]),
      );
      const reviewer = await open(await createDocx(document));
      expect(
        decision === "accept"
          ? reviewer.acceptChange(71)
          : reviewer.rejectChange(71),
      ).toBe(true);
      const remaining = await open(await reviewer.toBuffer());
      expect(remaining.getChanges().map(({ id }) => id)).toEqual([72]);
      expect(remaining.rejectChange(72)).toBe(true);
      const resolved = await open(await remaining.toBuffer());
      const name = decision === "accept" ? "b" : "a";
      expect(finalSection(resolved)?.headerReferences).toEqual(
        references(`rId_${name}`),
      );
      expect(
        resolved
          .listStories()
          .filter(({ handle }) => handle.type === "header")
          .map(({ text }) => text),
      ).toEqual([name]);
    },
  );
});

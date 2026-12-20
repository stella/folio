/**
 * The tracked changes a paragraph mark states, and those its formatting
 * change records from before it: a plain save keeps every record, and after a
 * decision the list, the saved file and the reopened document hold the same
 * changes. The file's records are counted in its XML, not by folio's reader.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { FolioDocxReviewer } from "./headless";

const BY = `w:author="Reviewer" w:date="2026-01-01T00:00:00Z"`;
/** Each kind's id on the mark itself, in the schema's order. */
const OWN_IDS = { ins: 21, del: 22, moveFrom: 23, moveTo: 24 } as const;
type Kind = keyof typeof OWN_IDS;
const KINDS = ["ins", "del", "moveFrom", "moveTo"] as const satisfies Kind[];
const CHANGE_ID = 11;
const EARLIER_ID = 12;

/**
 * The paragraphs left once the formatting change and the insertion it records
 * from before it are both rejected. ECMA-376 does not say whether that
 * insertion's break goes with it; folio takes it, as it takes a pending one.
 */
const TEXT_AFTER_REJECTING_AN_EARLIER_INSERTION = ["OneTwo", "Three"];

const sideOf = (kind: Kind) =>
  kind === "ins" || kind === "moveTo" ? "added" : "removed";

type Shape = { own: Kind[]; earlier: Kind };
const CASES: Shape[] = Array.from({ length: 2 ** KINDS.length }, (_, mask) =>
  KINDS.filter((_kind, at) => Math.floor(mask / 2 ** at) % 2 === 1),
).flatMap((own) => KINDS.map((earlier) => ({ own, earlier })));
const named = CASES.map(
  (shape) => [shape.own.join("+") || "nothing", shape.earlier, shape] as const,
);

const record = (kind: Kind, id: number) => `<w:${kind} w:id="${id}" ${BY}/>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const body = ({ own, earlier }: Shape) =>
  `<w:p><w:pPr><w:rPr>${own.map((kind) => record(kind, OWN_IDS[kind])).join("")}<w:b/>` +
  `<w:rPrChange w:id="${CHANGE_ID}" ${BY}><w:rPr>${record(earlier, EARLIER_ID)}<w:i/></w:rPr></w:rPrChange>` +
  `</w:rPr></w:pPr>${text("One")}</w:p>` +
  `<w:p>${text("Two")}</w:p><w:p>${text("Three")}</w:p>${SECTION()}`;

const open = async (shape: Shape) => {
  const bytes = await buildRawPackage({ styles: null, body: body(shape) });
  return await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
};

const bodyXml = async (saved: ArrayBuffer): Promise<string> => {
  const zip = await ZipArchive.read(saved);
  return (await zip.entry("word/document.xml")?.text()) ?? "";
};
const rawRecords = async (saved: ArrayBuffer): Promise<string[]> =>
  [
    ...(await bodyXml(saved)).matchAll(
      /<w:(ins|del|moveFrom|moveTo|rPrChange) [^>]*?w:id="(\d+)"/gu,
    ),
  ].map(([, kind, id]) => `${id}:${kind}`);
const rawParagraphs = async (saved: ArrayBuffer): Promise<string[]> =>
  [...(await bodyXml(saved)).matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(
    ([paragraph]) =>
      [...paragraph.matchAll(/<w:t[^>]*>([^<]*)/gu)]
        .map(([, run]) => run)
        .join(""),
  );
const listed = (reviewer: FolioDocxReviewer) =>
  reviewer.getChanges().map(({ id, type }) => `${id}:${type}`);

const ownRecords = (own: readonly Kind[]) =>
  own.map((kind) => `${OWN_IDS[kind]}:${kind}`);

describe("a paragraph mark's tracked changes, with one its formatting change records", () => {
  test.each(named)(
    "a plain save keeps %s and %s",
    async (_own, _was, shape) => {
      const saved = await (await open(shape)).toBuffer();
      expect(await rawRecords(saved)).toEqual([
        ...ownRecords(shape.own),
        `${CHANGE_ID}:rPrChange`,
        `${EARLIER_ID}:${shape.earlier}`,
      ]);
    },
  );

  describe.each(["acceptAll", "rejectAll"] as const)("%s", (decide) => {
    test.each(named)(
      "leaves nothing of %s and %s",
      async (_own, _was, shape) => {
        const reviewer = await open(shape);
        expect(reviewer[decide]().skipped).toEqual([]);
        expect(listed(reviewer)).toEqual([]);
        const saved = await reviewer.toBuffer();
        expect(await rawRecords(saved)).toEqual([]);
        expect(listed(await FolioDocxReviewer.fromBuffer(saved))).toEqual([]);
      },
    );
  });

  test.each(named)(
    "rejecting the formatting alone lists what the file states: %s, %s",
    async (_own, _was, shape) => {
      const { own, earlier } = shape;
      const reviewer = await open(shape);
      const restated = own.includes(earlier);
      if (!restated && own.some((kind) => sideOf(kind) === sideOf(earlier))) {
        const before = listed(reviewer);
        expect(reviewer.rejectChange(CHANGE_ID)).toBe(false);
        expect(listed(reviewer)).toEqual(before);
        expect(await rawRecords(await reviewer.toBuffer())).toHaveLength(
          own.length + 2,
        );
        return;
      }
      expect(reviewer.rejectChange(CHANGE_ID)).toBe(true);
      const changes = listed(reviewer);
      const saved = await reviewer.toBuffer();
      expect((await rawRecords(saved)).toSorted()).toEqual(
        [
          ...ownRecords(own),
          ...(restated ? [] : [`${EARLIER_ID}:${earlier}`]),
        ].toSorted(),
      );
      // Two records saying the break was added are one change, and two saying
      // it was removed are another.
      expect(changes).toHaveLength(new Set([...own, earlier].map(sideOf)).size);
      expect(listed(await FolioDocxReviewer.fromBuffer(saved))).toEqual(
        changes,
      );
    },
  );

  test("reversing the mark with tracking reverses its copy too", async () => {
    const reviewer = await open({ own: ["ins"], earlier: "ins" });
    expect(reviewer.rejectChange(OWN_IDS.ins, { mode: "tracked" })).toBe(true);
    const records = await rawRecords(await reviewer.toBuffer());
    expect(records.map((entry) => entry.split(":")[1])).toEqual([
      "del",
      "rPrChange",
    ]);
    expect(reviewer.rejectChange(CHANGE_ID)).toBe(true);
    expect(await rawRecords(await reviewer.toBuffer())).toEqual(
      records.slice(0, 1),
    );
  });

  test("a mark with another earlier change has no tracked reversal", async () => {
    const shape: Shape = { own: ["ins"], earlier: "del" };
    const reviewer = await open(shape);
    const before = listed(reviewer);
    for (const id of [OWN_IDS.ins, CHANGE_ID])
      expect(() => reviewer.rejectChange(id, { mode: "tracked" })).toThrow(
        "without tracking",
      );
    expect(listed(reviewer)).toEqual(before);
  });

  test("rejecting everything takes the break an earlier insertion added", async () => {
    const reviewer = await open({ own: [], earlier: "ins" });
    reviewer.rejectAll();
    expect(await rawParagraphs(await reviewer.toBuffer())).toEqual(
      TEXT_AFTER_REJECTING_AN_EARLIER_INSERTION,
    );
  });
});

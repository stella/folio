import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createEmptyDocx } from "../docx/rezip";
import { FolioDocxReviewer } from "./headless";

const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const CHANGES = ["ins", "del", "moveFrom", "moveTo"] as const;
type Change = (typeof CHANGES)[number];
const FIELDS = ["fldSimple", "fldChar"] as const;

type Piece =
  | { type: "words" }
  | { type: "change"; change: Change; content: readonly Piece[] }
  | {
      type: "field";
      field: (typeof FIELDS)[number];
      content: readonly Piece[];
    };

const words: fc.Arbitrary<Piece> = fc.constant({ type: "words" });
const change = (content: fc.Arbitrary<Piece>): fc.Arbitrary<Piece> =>
  fc.record({
    type: fc.constant("change" as const),
    change: fc.constantFrom(...CHANGES),
    content: fc.array(content, { minLength: 1, maxLength: 3 }),
  });
const field = (content: fc.Arbitrary<Piece>): fc.Arbitrary<Piece> =>
  fc.record({
    type: fc.constant("field" as const),
    field: fc.constantFrom(...FIELDS),
    content: fc.array(content, { minLength: 1, maxLength: 3 }),
  });

/** A field over words and changes, a change over words and one such field. */
const pieces = fc.array(
  fc.oneof(
    words,
    change(words),
    field(fc.oneof(words, change(words))),
    change(fc.oneof(words, field(words))),
  ),
  { minLength: 1, maxLength: 4 },
);

/** The paragraph, what stands once all is accepted, and each change's words. */
const written = (content: readonly Piece[]) => {
  let count = 0;
  const changes: { kind: "insertion" | "deletion"; text: string }[] = [];
  const mark = (type: string) =>
    `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const write = (
    piece: Piece,
    isDeleted: boolean,
  ): { xml: string; all: string; accepted: string } => {
    if (piece.type === "words") {
      const text = `w${String(count++)}.`;
      const name = isDeleted ? "delText" : "t";
      return {
        xml: `<w:r><w:${name}>${text}</w:${name}></w:r>`,
        all: text,
        accepted: text,
      };
    }
    const id = String(count++);
    const inner = piece.content.map((each) =>
      write(
        each,
        isDeleted || (piece.type === "change" && piece.change === "del"),
      ),
    );
    const xml = inner.map((each) => each.xml).join("");
    const all = inner.map((each) => each.all).join("");
    const accepted = inner.map((each) => each.accepted).join("");
    if (piece.type === "field")
      return {
        xml:
          piece.field === "fldSimple"
            ? `<w:fldSimple w:instr=" TITLE ">${xml}</w:fldSimple>`
            : `${mark("begin")}<w:r><w:instrText> TITLE </w:instrText></w:r>${mark("separate")}${xml}${mark("end")}`,
        all,
        accepted,
      };
    const isRemoved = piece.change === "del" || piece.change === "moveFrom";
    changes.push({ kind: isRemoved ? "deletion" : "insertion", text: all });
    return {
      xml: `<w:${piece.change} w:id="${id}" w:author="A${id}" w:date="2026-01-01T00:00:00Z">${xml}</w:${piece.change}>`,
      all,
      accepted: isRemoved ? "" : accepted,
    };
  };
  const paragraph = content.map((piece) => write(piece, false));
  return {
    xml: paragraph.map(({ xml }) => xml).join(""),
    accepted: paragraph.map(({ accepted }) => accepted).join(""),
    changes,
  };
};

const open = async (paragraph: string) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${WORD}"><w:body><w:p>${paragraph}</w:p></w:body></w:document>`,
  );
  return await FolioDocxReviewer.fromBuffer(
    new Uint8Array(await zip.generate()).slice().buffer,
    { author: "Reviewer" },
  );
};

const expectRead = async (content: readonly Piece[]) => {
  const { xml, accepted, changes } = written(content);
  const reviewer = await open(xml);
  expect(reviewer.getContent().at(0)?.text).toBe(accepted);
  expect(
    reviewer
      .getChanges()
      .map(({ type, text }) => `${type} ${text}`)
      .toSorted(),
  ).toEqual(changes.map(({ kind, text }) => `${kind} ${text}`).toSorted());
  reviewer.acceptAll();
  expect(reviewer.getContent().at(0)?.text).toBe(accepted);
};

test(
  "a paragraph reads as it stands once its changes are accepted, and each change lists its words",
  async () => {
    await assertProperty(fc.asyncProperty(pieces, expectRead), {
      numRuns: 100,
      id: "a paragraph reads as it stands once its changes are accepted, and each change lists its words",
    });
  },
  propertyTestTimeout(20_000),
);

test("an insertion in a passage that moved away is not in the text", async () => {
  const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
  const reviewer = await open(
    `${run("Stays.")}<w:moveFrom w:id="1" w:author="A">${run("Moved")}<w:ins w:id="2" w:author="B">${run(" new")}</w:ins></w:moveFrom>`,
  );
  expect(reviewer.getContent().at(0)?.text).toBe("Stays.");
  expect(reviewer.getChanges().map(({ type, text }) => [type, text])).toEqual([
    ["deletion", "Moved new"],
    ["insertion", " new"],
  ]);
});

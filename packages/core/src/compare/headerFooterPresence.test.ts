import { describe, expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type {
  BlockContent,
  Document,
  HeaderFooter,
  ParagraphContent,
  SectionProperties,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";
import type { HeaderFooterKind } from "./headerFooterPresence";
import { CompareDocxRoundTripError } from "./types";

const OPTIONS = {
  author: "Section reviewer",
  timestamp: "2026-12-07T12:00:00.000Z",
} as const;
const REFUSED = "final section relationship references differ";

const paragraph = (value: string): BlockContent => ({
  type: "paragraph",
  content:
    value === ""
      ? []
      : [{ type: "run", content: [{ type: "text", text: value }] }],
});

const story = (kind: HeaderFooterKind, value: string): HeaderFooter => ({
  type: kind,
  hdrFtrType: "default",
  content: [paragraph(value)],
});

const referencesOf = (kind: HeaderFooterKind, rId: string) =>
  kind === "header"
    ? { headerReferences: [{ type: "default" as const, rId }] }
    : { footerReferences: [{ type: "default" as const, rId }] };

type DocumentOptions = {
  kind: HeaderFooterKind;
  /** The final section's part, or none. */
  text: string | undefined;
  /** A section before the final one that states the same slot. */
  earlier?: true;
  final?: SectionProperties;
};

const documentWith = ({
  kind,
  text,
  earlier,
  final = {},
}: DocumentOptions): Document => {
  const document = createEmptyDocument();
  const parts = new Map<string, HeaderFooter>();
  if (text !== undefined) parts.set("rId_final", story(kind, text));
  if (earlier) parts.set("rId_earlier", story(kind, "Earlier"));
  const content: BlockContent[] = [
    earlier
      ? {
          type: "paragraph",
          content: [{ type: "run", content: [{ type: "text", text: "One" }] }],
          sectionProperties: referencesOf(kind, "rId_earlier"),
        }
      : paragraph("One"),
    paragraph("Two"),
  ];
  return {
    ...document,
    package: {
      ...document.package,
      ...(kind === "header" ? { headers: parts } : { footers: parts }),
      document: {
        ...document.package.document,
        content,
        finalSectionProperties: {
          ...document.package.document.finalSectionProperties,
          ...final,
          ...(text !== undefined && referencesOf(kind, "rId_final")),
        },
      },
    },
  };
};

const open = (buffer: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buffer, { session: "canonical" });

/** The text of each paragraph of the final section's part of `kind`, or `null` without one. */
const finalPartText = async (
  buffer: ArrayBuffer,
  kind: HeaderFooterKind,
): Promise<string[] | null> => {
  const document = (await open(buffer)).toDocument();
  const section = document.package.document.finalSectionProperties;
  const reference = (
    kind === "header" ? section?.headerReferences : section?.footerReferences
  )?.find(({ type }) => type === "default");
  if (reference === undefined) return null;
  const part = (
    kind === "header" ? document.package.headers : document.package.footers
  )?.get(reference.rId);
  return (part?.content ?? []).map((block) =>
    block.type === "paragraph"
      ? block.content
          .flatMap((item) => (item.type === "run" ? item.content : []))
          .map((item) => (item.type === "text" ? item.text : ""))
          .join("")
      : "?",
  );
};

/** The round-trip failure strict mode refuses the comparison with. */
const refusalOf = (result: Awaited<ReturnType<typeof compareDocx>>) =>
  result.isErr() && CompareDocxRoundTripError.is(result.error)
    ? result.error.failures.at(0)?.detail
    : undefined;

const resolved = async (
  buffer: ArrayBuffer,
  resolution: "accept" | "reject",
): Promise<ArrayBuffer> => {
  const reviewer = await open(buffer);
  if (resolution === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  return reviewer.toBuffer();
};

describe.each(["header", "footer"] as const)("a %s", (kind) => {
  // A tracked section change cannot record a reference, so the result keeps
  // it on both views; the side without the part sees an empty one, which
  // renders as none.
  test.each([
    { change: "added", base: undefined, target: "Draft" },
    { change: "removed", base: "Draft", target: undefined },
  ])(
    "only one side has is tracked as its content when $change",
    async ({ base, target }) => {
      const result = await compareDocx(
        await createDocx(documentWith({ kind, text: base })),
        await createDocx(documentWith({ kind, text: target })),
        OPTIONS,
      );
      if (result.isErr()) throw result.error;
      expect(result.value.verification).toEqual({ status: "verified" });
      const expected = (text: string | undefined) =>
        text === undefined ? [""] : [text];
      expect(
        await finalPartText(
          await resolved(result.value.buffer, "accept"),
          kind,
        ),
      ).toEqual(expected(target));
      expect(
        await finalPartText(
          await resolved(result.value.buffer, "reject"),
          kind,
        ),
      ).toEqual(expected(base));
    },
  );

  // An absent reference inherits an earlier section's part; an empty one
  // does not, so the two render differently.
  test("an earlier section stating the slot keeps the refusal", async () => {
    const result = await compareDocx(
      await createDocx(documentWith({ kind, text: undefined, earlier: true })),
      await createDocx(documentWith({ kind, text: "Draft", earlier: true })),
      OPTIONS,
    );
    expect(refusalOf(result)).toBe(REFUSED);
  });

  // With the distance at the margin, even an empty line moves the body.
  test("a margin with no room for an empty line keeps the refusal", async () => {
    const final: SectionProperties =
      kind === "header"
        ? { marginTop: 720, headerDistance: 720 }
        : { marginBottom: 720, footerDistance: 720 };
    const result = await compareDocx(
      await createDocx(documentWith({ kind, text: undefined, final })),
      await createDocx(documentWith({ kind, text: "Draft", final })),
      OPTIONS,
    );
    expect(refusalOf(result)).toBe(REFUSED);
  });
});

// A part only the base has is tracked as removed against an empty story; none
// of its content crosses into the other package, so content that could not
// cross does not keep the part from comparing. A bookmark the removal leaves
// marks nothing a page shows.
const PACKAGE_BOUND = {
  bookmark: [
    { type: "bookmarkStart", id: 3, name: "Draft" },
    { type: "run", content: [{ type: "text", text: "Draft" }] },
    { type: "bookmarkEnd", id: 3 },
  ],
} as const satisfies Record<string, readonly ParagraphContent[]>;

describe.each(["header", "footer"] as const)("a removed %s", (kind) => {
  test.each(Object.entries(PACKAGE_BOUND))(
    "holding a %s is tracked as removed",
    async (_, content) => {
      const base = documentWith({ kind, text: "Draft" });
      const part = (
        kind === "header" ? base.package.headers : base.package.footers
      )?.get("rId_final");
      if (part === undefined) throw new Error("expected the base's part");
      part.content = [{ type: "paragraph", content: [...content] }];
      const result = await compareDocx(
        await createDocx(base),
        await createDocx(documentWith({ kind, text: undefined })),
        OPTIONS,
      );
      if (result.isErr()) throw result.error;
      expect(result.value.verification).toEqual({ status: "verified" });
      expect(
        await finalPartText(
          await resolved(result.value.buffer, "accept"),
          kind,
        ),
      ).toEqual([""]);
    },
  );
});

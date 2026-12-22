/**
 * Saving a threaded comment set must be a fixed point after the first save.
 *
 * The first save is allowed to normalise: it rewrites `word/comments.xml`, and
 * it mints the `w14:paraId` a thread needs when the model has none. What it may
 * not do is write a part the next save cannot reproduce. The public corpus
 * found it doing exactly that on `word/commentsExtended.xml`: comments.xml is
 * written top-level-first, so the reparse hands the comments back in that
 * order, while the extended part was built by walking the model's own order.
 *
 * The property generates comment forests rather than examples because the
 * defect is about order and about which comments carry an id: a fixture pins
 * one arrangement, and the arrangement is the variable.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import type { Comment, Document } from "../types/document";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import { attemptSelectiveSave } from "./selectiveSave";
import { getChildElements, getLocalName, parseXml } from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W_NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14_NAMESPACE = "http://schemas.microsoft.com/office/word/2010/wordml";
const W15_NAMESPACE = "http://schemas.microsoft.com/office/word/2012/wordml";

/**
 * Markup a comment list holds between its entries that is no comment: range
 * and bookmark markers, a revision, and an element of another namespace.
 */
const LIST_CHILDREN = ["range", "bookmark", "insertion", "foreign"] as const;
type ListChild = (typeof LIST_CHILDREN)[number];

const listChildXml = (kind: ListChild, id: number): string => {
  switch (kind) {
    case "range":
      return `<w:customXmlInsRangeStart w:id="${id}" w:author="Author" w:date="2024-01-01T00:00:00Z"/><w:customXmlInsRangeEnd w:id="${id}"/>`;
    case "bookmark":
      return `<w:bookmarkStart w:id="${id}" w:name="mark${id}"/><w:bookmarkEnd w:id="${id}"/>`;
    case "insertion":
      return `<w:ins w:id="${id}" w:author="Author" w:date="2024-01-01T00:00:00Z"><w:r><w:t>kept${id}</w:t></w:r></w:ins>`;
    case "foreign":
      return `<x:note xmlns:x="urn:folio:test" x:val="${id}"/>`;
    default:
      kind satisfies never;
      throw new Error(`unknown list child ${String(kind)}`);
  }
};

const listChildArbitrary = fc.array(fc.constantFrom(...LIST_CHILDREN), {
  maxLength: 2,
});

type GeneratedComment = {
  /** Index of the comment this one replies to, or `null` for a thread root. */
  parent: number | null;
  done: boolean | undefined;
  text: string;
  /** Whether the model hands the save a comment with no paraId to thread by. */
  keepsParaId: boolean;
  /** What the comment list holds just before this comment. */
  before: readonly ListChild[];
};

/**
 * A forest: every reply points at an earlier comment, so the generated shape is
 * always one Word would accept, and the order of roots and replies varies.
 */
const commentForest = fc
  .array(
    fc.record({
      parentOffset: fc.option(fc.nat({ max: 5 }), { nil: null }),
      done: fc.option(fc.boolean(), { nil: undefined }),
      text: fc.stringMatching(/^[A-Za-z0-9 ]{1,12}$/u),
      keepsParaId: fc.boolean(),
      before: listChildArbitrary,
    }),
    { minLength: 1, maxLength: 6 },
  )
  .map((rows): GeneratedComment[] =>
    rows.map(({ parentOffset, done, text, keepsParaId, before }, index) => ({
      parent:
        parentOffset === null || index === 0 ? null : parentOffset % index,
      done,
      text,
      keepsParaId,
      before,
    })),
  );

/** Ids for list children, clear of the comments' own `1..n`. */
const listChildId = (slot: number, at: number): number => 100 + slot * 10 + at;

const commentId = (index: number): number => index + 1;
const paraId = (index: number): string =>
  (0x0000_1000 + index).toString(16).toUpperCase().padStart(8, "0");
const repeatedParaId = (index: number): string =>
  (0x0000_2000 + index).toString(16).toUpperCase().padStart(8, "0");

const buildDocx = async (
  forest: readonly GeneratedComment[],
  options: {
    anchorLayout: "separate" | "shared";
    replyRanges: "anchored" | "missing";
    /** What the comment list holds after its last comment. */
    trailing?: readonly ListChild[];
    /**
     * Without `commentsExtended.xml` there is no thread state, so a selective
     * save need not decline for it.
     */
    extendedPart?: "present" | "absent";
    /**
     * Comments whose definition is followed by a second one under the same
     * id, which the parser drops: the list's later children move down with
     * the comments after it.
     */
    repeated?: ReadonlySet<number>;
  },
): Promise<ArrayBuffer> => {
  const listChildren = (kinds: readonly ListChild[], slot: number): string =>
    kinds.map((kind, at) => listChildXml(kind, listChildId(slot, at))).join("");
  const zip = await ZipArchive.read(await createEmptyDocx());
  const anchored = forest.flatMap(({ parent }, index) =>
    options.replyRanges === "missing" &&
    parent !== null &&
    forest[parent]?.parent === null
      ? []
      : [index],
  );
  const start = (index: number): string =>
    `<w:commentRangeStart w:id="${commentId(index)}"/>`;
  const end = (index: number): string =>
    `<w:commentRangeEnd w:id="${commentId(index)}"/>` +
    `<w:r><w:commentReference w:id="${commentId(index)}"/></w:r>`;
  const anchors =
    options.anchorLayout === "shared"
      ? `<w:p>${anchored.map(start).join("")}<w:r><w:t>anchor</w:t></w:r>${anchored.map(end).join("")}</w:p>`
      : anchored
          .map(
            (index) =>
              `<w:p>${start(index)}<w:r><w:t>anchor</w:t></w:r>${end(index)}</w:p>`,
          )
          .join("");
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document xmlns:w="${W_NAMESPACE}"><w:body>${anchors}<w:sectPr/></w:body></w:document>`,
  );
  zip.set(
    "word/comments.xml",
    `${XML_DECLARATION}<w:comments xmlns:w="${W_NAMESPACE}" xmlns:w14="${W14_NAMESPACE}">` +
      forest
        .map(
          ({ text, before }, index) =>
            listChildren(before, index) +
            `<w:comment w:id="${commentId(index)}" w:author="Author" w:date="2024-01-01T00:00:00Z">` +
            `<w:p w14:paraId="${paraId(index)}"><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>` +
            (options.repeated?.has(index) === true
              ? `<w:comment w:id="${commentId(index)}" w:author="Author" w:date="2024-01-01T00:00:00Z">` +
                `<w:p w14:paraId="${repeatedParaId(index)}"><w:r><w:t>Repeated</w:t></w:r></w:p></w:comment>`
              : ""),
        )
        .join("") +
      listChildren(options.trailing ?? [], forest.length) +
      "</w:comments>",
  );
  const extended = options.extendedPart !== "absent";
  if (extended)
    zip.set(
      "word/commentsExtended.xml",
      `${XML_DECLARATION}<w15:commentsEx xmlns:w="${W_NAMESPACE}" xmlns:w15="${W15_NAMESPACE}">` +
        forest
          .map(({ parent, done }, index) => {
            const parentAttribute =
              parent === null ? "" : ` w15:paraIdParent="${paraId(parent)}"`;
            const doneAttribute =
              done === undefined ? "" : ` w15:done="${done ? 1 : 0}"`;
            return `<w15:commentEx w15:paraId="${paraId(index)}"${parentAttribute}${doneAttribute}/>`;
          })
          .join("") +
        "</w15:commentsEx>",
    );
  const types = await zip.entry("[Content_Types].xml")?.text();
  const rels = await zip.entry("word/_rels/document.xml.rels")?.text();
  if (types === undefined || rels === undefined) {
    throw new Error("the empty package lost its packaging parts");
  }
  zip.set(
    "[Content_Types].xml",
    types.replace(
      "</Types>",
      '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' +
        (extended
          ? '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>'
          : "") +
        "</Types>",
    ),
  );
  zip.set(
    "word/_rels/document.xml.rels",
    rels.replace(
      "</Relationships>",
      '<Relationship Id="rIdPropComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' +
        (extended
          ? '<Relationship Id="rIdPropCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>'
          : "") +
        "</Relationships>",
    ),
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

/**
 * Take the paraIds away that the generated case says the model does not have.
 *
 * This is the state the editor hands the save when a reply was written in the
 * app: a comment with a parent and no id to thread by, which the save has to
 * mint. Minting is what has to land in the save's own output.
 */
const stripParaIds = (
  comments: readonly Comment[],
  forest: readonly GeneratedComment[],
): void => {
  for (const [index, comment] of comments.entries()) {
    if (forest[index]?.keepsParaId !== false) {
      continue;
    }
    for (const paragraph of comment.content ?? []) {
      paragraph.paraId = undefined;
    }
  }
};

/** Every part of a package, by path, as text or bytes. */
const packageParts = async (
  buffer: ArrayBuffer,
): Promise<Map<string, string>> => {
  const zip = await ZipArchive.read(buffer);
  const entries = zip
    .entries()
    .map((archiveEntry) => [archiveEntry.path, archiveEntry] as const);
  return new Map(
    await Promise.all(
      entries.map(async ([path, file]): Promise<readonly [string, string]> => [
        path,
        Buffer.from(await file.bytes()).toString("base64"),
      ]),
    ),
  );
};

/** Which comment each comment replies to, keyed by comment id. */
const threading = ({
  package: { document },
}: Document): Record<number, number | null> =>
  Object.fromEntries(
    (document.comments ?? []).map((comment) => [
      comment.id,
      comment.parentId ?? null,
    ]),
  );

describe("saving threaded comments is a fixed point after the first save", () => {
  test("co-located reply ranges retain their order through the reviewer", async () => {
    await fc.assert(
      fc.asyncProperty(fc.integer({ min: 1, max: 4 }), async (replyCount) => {
        const forest: GeneratedComment[] = [
          {
            parent: null,
            done: false,
            text: "first",
            keepsParaId: true,
            before: [],
          },
          {
            parent: null,
            done: false,
            text: "second",
            keepsParaId: true,
            before: [],
          },
          ...Array.from({ length: replyCount }, (_, index) => ({
            parent: 0,
            done: index % 2 === 0,
            text: `reply${index}`,
            keepsParaId: index % 2 === 1,
            before: [],
          })),
        ];
        const parsed = await parseDocx(
          await buildDocx(forest, {
            anchorLayout: "shared",
            replyRanges: "missing",
          }),
          {
            preloadFonts: false,
          },
        );
        stripParaIds(parsed.package.document.comments ?? [], forest);
        const first = await repackDocx(parsed, { updateModifiedDate: false });
        const reviewer = await FolioDocxReviewer.fromBuffer(first);
        const second = await repackDocx(reviewer.toDocument(), {
          updateModifiedDate: false,
        });
        const documentXml = async (
          buffer: ArrayBuffer,
        ): Promise<string | undefined> =>
          (await ZipArchive.read(buffer)).entry("word/document.xml")?.text();
        const markers = (xml: string | undefined): string[] =>
          xml?.match(
            /<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\/>/gu,
          ) ?? [];
        expect(markers(await documentXml(second))).toEqual(
          markers(await documentXml(first)),
        );
      }),
      propertyConfig({ numRuns: 12 }),
    );
  });

  test("every part is byte-stable from the second save on", async () => {
    await fc.assert(
      fc.asyncProperty(
        commentForest,
        fc.constantFrom("separate", "shared"),
        fc.constantFrom("anchored", "missing"),
        async (forest, anchorLayout, replyRanges) => {
          const parsed = await parseDocx(
            await buildDocx(forest, { anchorLayout, replyRanges }),
            {
              preloadFonts: false,
            },
          );
          stripParaIds(parsed.package.document.comments ?? [], forest);
          const expectedThreading = threading(parsed);
          const expectedResolution = Object.fromEntries(
            (parsed.package.document.comments ?? []).map(({ id, done }) => [
              id,
              done,
            ]),
          );

          const first = await repackDocx(parsed, { updateModifiedDate: false });
          const reparsed = await parseDocx(first, { preloadFonts: false });
          const second = await repackDocx(reparsed, {
            updateModifiedDate: false,
          });

          const firstParts = await packageParts(first);
          const secondParts = await packageParts(second);
          expect([...secondParts.keys()].sort()).toEqual(
            [...firstParts.keys()].sort(),
          );
          for (const [path, content] of firstParts) {
            expect({ path, content }).toEqual({
              path,
              content: secondParts.get(path),
            });
          }

          // A stable byte sequence that lost the threading would be a fixed point
          // and a data loss, so the reply links are asserted separately.
          expect(threading(reparsed)).toEqual(expectedThreading);
          expect(
            Object.fromEntries(
              (reparsed.package.document.comments ?? []).map(({ id, done }) => [
                id,
                done,
              ]),
            ),
          ).toEqual(expectedResolution);
        },
      ),
      propertyConfig({ numRuns: 40 }),
    );
  });
});

/** The elements one generated list child is written as. */
const LIST_CHILD_ELEMENTS = {
  range: ["customXmlInsRangeStart", "customXmlInsRangeEnd"],
  bookmark: ["bookmarkStart", "bookmarkEnd"],
  insertion: ["ins"],
  foreign: ["note"],
} as const satisfies Record<ListChild, readonly string[]>;

type ListPlacement = { element: string; commentsBefore: number };

/** Each child of a comment list that is no comment, with how many comments precede it. */
const listPlacements = (commentsXml: string): ListPlacement[] => {
  const root = parseXml(commentsXml);
  const list =
    getChildElements(root).find(
      (element) => getLocalName(element.name) === "comments",
    ) ?? root;
  const placements: ListPlacement[] = [];
  let commentsBefore = 0;
  for (const child of getChildElements(list)) {
    const element = getLocalName(child.name);
    if (element === "comment") commentsBefore += 1;
    else placements.push({ element, commentsBefore });
  }
  return placements;
};

describe("saving an edited comment keeps the comment list's other children", () => {
  test("every child that is no comment survives both writers in place", async () => {
    await fc.assert(
      fc.asyncProperty(
        commentForest,
        listChildArbitrary,
        fc.nat(),
        fc.constantFrom("present", "absent"),
        fc.uniqueArray(fc.nat({ max: 5 }), { maxLength: 2 }),
        async (forest, trailing, editedAt, extendedPart, repeated) => {
          const source = await buildDocx(forest, {
            anchorLayout: "separate",
            replyRanges: "anchored",
            trailing,
            extendedPart,
            repeated: new Set(repeated),
          });
          const expected = [
            ...forest.map(({ before }) => before),
            trailing,
          ].flatMap((kinds, commentsBefore) =>
            kinds.flatMap((kind) =>
              LIST_CHILD_ELEMENTS[kind].map((element) => ({
                element,
                commentsBefore,
              })),
            ),
          );
          const parsed = await parseDocx(source, { preloadFonts: false });
          const comments = parsed.package.document.comments ?? [];
          const edited = comments.at(editedAt % comments.length);
          expect(edited).toBeDefined();
          if (edited === undefined) return;
          edited.content = [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Edited" }] },
              ],
            },
          ];

          const savedCommentsXml = async (saved: ArrayBuffer) => {
            const xml = await (
              await ZipArchive.read(saved)
            )
              .entry("word/comments.xml")
              ?.text();
            expect(xml).toContain("Edited");
            return xml ?? "";
          };
          const full = await savedCommentsXml(
            await repackDocx(parsed, { updateModifiedDate: false }),
          );
          expect(listPlacements(full)).toEqual(expected);

          // Each writer is asserted to have run: a selective save that
          // declined would otherwise pass on the full writer's output.
          const declines: unknown[] = [];
          const selective = await attemptSelectiveSave(parsed, source, {
            changedParaIds: new Set(),
            structuralChange: false,
            hasUntrackedChanges: false,
            onSelectiveDecline: (decline) => declines.push(decline),
          });
          // The selective writer may hand a threading part it cannot patch to
          // the full writer, and for nothing else; whenever it writes, the
          // list's other children stay where they were.
          switch (extendedPart) {
            case "absent":
              expect(declines).toEqual([]);
              break;
            case "present":
              if (selective === null)
                expect(declines).toEqual([
                  {
                    scope: "part",
                    part: "word/commentsExtended.xml",
                    reason: "commentsExtended",
                  },
                ]);
              break;
            default:
              extendedPart satisfies never;
          }
          if (selective !== null)
            expect(listPlacements(await savedCommentsXml(selective))).toEqual(
              expected,
            );
        },
      ),
      propertyConfig({ numRuns: 40 }),
    );
  });

  test("a list holding no comment follows the model in both writers", async () => {
    await fc.assert(
      fc.asyncProperty(
        fc.array(fc.constantFrom(...LIST_CHILDREN), {
          minLength: 1,
          maxLength: 3,
        }),
        fc.constantFrom("kept", "removed"),
        fc.constantFrom("present", "absent"),
        async (trailing, children, extendedPart) => {
          const source = await buildDocx([], {
            anchorLayout: "separate",
            replyRanges: "anchored",
            trailing,
            extendedPart,
          });
          const sourceXml = await (
            await ZipArchive.read(source)
          )
            .entry("word/comments.xml")
            ?.text();
          const parsed = await parseDocx(source, { preloadFonts: false });
          expect(parsed.package.document.commentsPreserved).toBeDefined();
          switch (children) {
            case "kept":
              break;
            case "removed":
              delete parsed.package.document.commentsPreserved;
              break;
            default:
              children satisfies never;
          }
          const savedCommentsXml = async (saved: ArrayBuffer) =>
            (await (
              await ZipArchive.read(saved)
            )
              .entry("word/comments.xml")
              ?.text()) ?? "";
          const full = await savedCommentsXml(
            await repackDocx(parsed, { updateModifiedDate: false }),
          );
          const declines: unknown[] = [];
          const selective = await attemptSelectiveSave(parsed, source, {
            changedParaIds: new Set(),
            structuralChange: false,
            hasUntrackedChanges: false,
            onSelectiveDecline: (decline) => declines.push(decline),
          });
          // Each writer is asserted to have run, or the property would pass on
          // the full writer alone. The selective writer may hand a threading
          // part it cannot patch to the full writer once the list changed, and
          // for nothing else.
          if (children === "removed" && extendedPart === "present") {
            if (selective === null)
              expect(declines).toEqual([
                {
                  scope: "part",
                  part: "word/commentsExtended.xml",
                  reason: "commentsExtended",
                },
              ]);
          } else {
            expect(declines).toEqual([]);
            expect(selective).not.toBeNull();
          }
          const written = [
            full,
            ...(selective === null ? [] : [await savedCommentsXml(selective)]),
          ];
          for (const xml of written)
            switch (children) {
              case "kept":
                // An unchanged list is replayed byte for byte.
                expect(xml).toBe(sourceXml ?? "");
                break;
              case "removed":
                expect(listPlacements(xml)).toEqual([]);
                break;
              default:
                children satisfies never;
            }
        },
      ),
      propertyConfig({ numRuns: 20 }),
    );
  });

  test("a rewritten parent still joins the original lowercase thread reference", async () => {
    const source = await buildDocx(
      [
        {
          parent: null,
          text: "Parent",
          done: false,
          keepsParaId: true,
          before: [],
        },
        {
          parent: 0,
          text: "Reply",
          done: false,
          keepsParaId: true,
          before: [],
        },
      ],
      { anchorLayout: "separate", replyRanges: "anchored" },
    );
    const zip = await ZipArchive.read(source);
    for (const part of ["word/comments.xml", "word/commentsExtended.xml"]) {
      const xml = await zip.entry(part)?.text();
      if (!xml) throw new Error("Missing comment part");
      zip.set(part, xml.replaceAll(paraId(0), "12abcdef"));
    }
    const bytes = await zip.generate({ compression: "store" });
    const parsed = await parseDocx(bytes.buffer, { preloadFonts: false });
    const parent = parsed.package.document.comments?.at(0)?.content.at(0);
    if (!parent) throw new Error("Missing comment paragraph");
    expect(parent.paraId).toBe("12ABCDEF");
    parent.content = [
      { type: "run", content: [{ type: "text", text: "Updated" }] },
    ];
    const saved = await attemptSelectiveSave(parsed, bytes.buffer, {
      changedParaIds: new Set(),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    if (saved === null) throw new Error("Expected a selective comment save");
    const parts = await ZipArchive.read(saved);
    expect(await parts.entry("word/comments.xml")?.text()).toContain(
      'w14:paraId="12ABCDEF"',
    );
    const extended = await parts.entry("word/commentsExtended.xml")?.text();
    expect(extended).toContain('w15:paraIdParent="12abcdef"');
    expect(extended).toBe(await zip.entry("word/commentsExtended.xml")?.text());
    const reopened = await parseDocx(saved, { preloadFonts: false });
    expect(reopened.package.document.comments?.at(1)?.parentId).toBe(
      commentId(0),
    );
  });

  test("a list whose other children changed is written from the model, not replayed", async () => {
    const forest = [
      {
        parent: null,
        done: undefined,
        text: "Kept",
        keepsParaId: true,
        before: ["foreign"],
      },
    ] satisfies GeneratedComment[];
    const parsed = await parseDocx(
      await buildDocx(forest, {
        anchorLayout: "separate",
        replyRanges: "anchored",
      }),
      { preloadFonts: false },
    );
    expect(parsed.package.document.commentsPreserved).toBeDefined();
    delete parsed.package.document.commentsPreserved;
    const saved = await (
      await ZipArchive.read(
        await repackDocx(parsed, { updateModifiedDate: false }),
      )
    )
      .entry("word/comments.xml")
      ?.text();
    expect(listPlacements(saved ?? "")).toEqual([]);
  });
});

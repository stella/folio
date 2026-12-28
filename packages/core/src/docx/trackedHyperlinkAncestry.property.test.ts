import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { isDeepStrictEqual } from "node:util";

import {
  applyDocumentOp,
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
} from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  Document,
  Hyperlink,
  InlineWrapper,
  Paragraph,
  ParagraphContent,
  Run,
  TrackedRunChange,
} from "../types/document";
import { parseParagraph } from "./paragraphParser";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import { parseXmlDocument } from "./xmlParser";

/** Keep each leaf under its ordered shells and record every revision that owns it. */
const owners = (items: readonly ParagraphContent[], empty?: string[]) => {
  const marks: unknown[] = [];
  const walk = (
    nodes: readonly ParagraphContent[],
    ancestry: readonly unknown[],
  ): unknown[] =>
    nodes.flatMap((node): unknown[] => {
      switch (node.type) {
        case "inlineSdt":
        case "inlineWrapper":
        case "hyperlink": {
          const content = walk(
            node.type === "hyperlink" ? node.children : node.content,
            ancestry,
          );
          if (empty && content.length === 0) {
            empty.push(node.type === "inlineWrapper" ? node.kind : node.type);
            return [];
          }
          return [
            node.type === "hyperlink"
              ? { ...node, children: content }
              : { ...node, content },
          ];
        }
        case "deletion":
        case "insertion":
        case "moveFrom":
        case "moveTo": {
          const { content, ...mark } = node;
          marks.push(mark);
          return walk(content, [...ancestry, mark]);
        }
        default:
          return [{ node, ancestry }];
      }
    });
  return { tree: walk(items, []), marks };
};

// Only two distinct models with identical saved markup can use the
// empty-wrapper allowance. All other cases require exact equality.
const collides = (before: Paragraph, after: Paragraph) => {
  if (isDeepStrictEqual(before.content, after.content)) return false;
  const xml = serializeParagraph(before);
  expect(xml).toContain("<w:customXml");
  expect(serializeParagraph(after)).toBe(xml);
  const expected = owners(before.content);
  expect(expected.marks.length).toBeGreaterThan(1);
  expect(owners(after.content)).toEqual(expected);
  return true;
};

const wrapperKinds = [
  "embedding",
  "override",
  "smartTag",
  "customXml",
] as const;
const revisionKinds = ["insertion", "deletion", "moveFrom", "moveTo"] as const;
const joins = { before: 0, after: 0, remove: 0 };
const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const wrapper = (
  kind: (typeof wrapperKinds)[number],
  content: ParagraphContent[],
): InlineWrapper => {
  switch (kind) {
    case "embedding":
    case "override":
      return {
        type: "inlineWrapper",
        kind: "bidi",
        control: kind,
        direction: "rtl",
        content,
      };
    case "smartTag":
    case "customXml":
      return {
        type: "inlineWrapper",
        kind,
        element: "scope",
        uri: "urn:scope",
        content,
      };
  }
};

type RevisionOptions = Pick<TrackedRunChange, "type" | "content"> & {
  id: number;
};
const revision = ({
  type,
  content,
  id,
}: RevisionOptions): TrackedRunChange => ({
  type,
  info: { id, author: "Reviewer", date: "2026-01-01T00:00:00Z" },
  resolutionJoins: joins,
  content,
});

const reopen = (paragraph: Paragraph): Paragraph => {
  const xml = serializeParagraph(paragraph).replace(
    "<w:p",
    `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"`,
  );
  const parsed = parseXmlDocument(xml);
  if (parsed === null) throw new TypeError("The saved paragraph is not XML.");
  return parseParagraph(parsed, new Map(), null, null);
};

test(
  "saving a lifted hyperlink preserves its revision and wrapper ancestry through resolution",
  async () => {
    await assertProperty(
      fc.property(
        fc.constantFrom(...revisionKinds),
        fc.array(
          fc.record({
            kind: fc.constantFrom(...wrapperKinds),
            revision: fc.constantFrom(...revisionKinds),
          }),
          { minLength: 1, maxLength: 4 },
        ),
        fc.constantFrom("only", "before", "after", "both", "links"),
        fc.boolean(),
        fc.array(fc.constantFrom(...wrapperKinds), { maxLength: 3 }),
        (type, layers, layout, nested, innerLayers) => {
          let linkedContent: Hyperlink["children"] = [run("linked")];
          for (const kind of innerLayers.toReversed())
            linkedContent = [wrapper(kind, linkedContent)];
          const link = {
            type: "hyperlink",
            anchor: "Target",
            href: "#Target",
            children: linkedContent,
          } as const satisfies ParagraphContent;
          let content: TrackedRunChange["content"] = [link];
          if (layout === "before" || layout === "both")
            content.unshift(run("before"));
          if (layout === "after" || layout === "both")
            content.push(run("after"));
          if (layout === "links")
            content.push({
              type: "hyperlink",
              anchor: "Other",
              href: "#Other",
              children: [run("other")],
            });
          const revisionIds = [7];
          for (const [index, layer] of layers.toReversed().entries()) {
            const { kind } = layer;
            content = [wrapper(kind, content)];
            if (nested) {
              const id = 8 + index;
              revisionIds.push(id);
              content = [revision({ type: layer.revision, content, id })];
            }
          }
          const source = {
            type: "paragraph",
            paraId: "10000000",
            content: [revision({ type, content, id: 7 })],
          } as const satisfies Paragraph;
          const saved = reopen(source);
          const collision = collides(source, saved);
          expect(reopen(saved).content).toEqual(saved.content);
          const document = (paragraph: Paragraph): Document => ({
            package: { document: { content: [paragraph] } },
          });
          for (const decision of [
            REVISION_DECISIONS.ACCEPT,
            REVISION_DECISIONS.REJECT,
          ]) {
            const operation = {
              type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
              story: OP_STORIES.MAIN,
              revisionIds,
              decision,
            } as const;
            const resolved = applyDocumentOp(
              document(saved),
              operation,
            ).unwrap();
            const comparable = (doc: Document) =>
              doc.package.document.content.map((block) =>
                collision && block.type === "paragraph"
                  ? { ...block, content: owners(block.content, []) }
                  : block,
              );
            expect(comparable(resolved.document)).toEqual(
              comparable(
                applyDocumentOp(document(source), operation).unwrap().document,
              ),
            );
            expect(
              applyDocumentOps(resolved.document, resolved.inverse).unwrap()
                .document,
            ).toEqual(document(saved));
            expect(
              applyDocumentOps(
                resolved.document,
                JSON.parse(JSON.stringify(resolved.inverse)),
              ).unwrap().document,
            ).toEqual(document(saved));
          }
        },
      ),
      {
        numRuns: 100,
        id: "saving a lifted hyperlink preserves its revision and wrapper ancestry through resolution",
        examples: [
          [
            "deletion",
            [{ kind: "embedding", revision: "insertion" }],
            "only",
            false,
            [],
          ],
          [
            "insertion",
            [
              { kind: "embedding", revision: "deletion" },
              { kind: "embedding", revision: "insertion" },
            ],
            "only",
            true,
            ["customXml"],
          ],
        ],
      },
    );
  },
  propertyTestTimeout(30_000),
);

const wrappers = [
  "customXml",
  "smartTag",
  "sdt",
  "dir",
  "bdo",
  "hyperlink",
] as const;
type Shell = (typeof wrappers)[number];
function* paths(path: Shell[] = []): Generator<Shell[]> {
  if (path.includes("customXml")) yield path;
  if (path.length === 3) return;
  for (const tag of wrappers) {
    if (path.includes("hyperlink") && (tag === "hyperlink" || tag === "sdt"))
      continue;
    yield* paths([...path, tag]);
  }
}

const authored = (layers: readonly string[], leaf: string) => {
  let body = leaf;
  for (const [index, tag] of [...layers.entries()].reverse()) {
    const text = body;
    switch (tag) {
      case "fldSimple":
        body = `<w:fldSimple w:instr=" QUOTE x ">${text}</w:fldSimple>`;
        break;
      case "sdt":
        body = `<w:sdt><w:sdtPr><w:id w:val="${90 + index}"/><w:text/></w:sdtPr><w:sdtContent>${text}</w:sdtContent></w:sdt>`;
        break;
      case "dir":
      case "bdo":
        body = `<w:${tag} w:val="rtl">${text}</w:${tag}>`;
        break;
      case "smartTag":
      case "customXml":
        body = `<w:${tag} w:element="field${index}">${text}</w:${tag}>`;
        break;
      case "hyperlink":
        body = `<w:hyperlink w:anchor="dest">${text}</w:hyperlink>`;
        break;
      default:
        body = `<w:${tag} w:id="${tag === "del" ? 1 : 2}" w:author="${tag}" w:date="2026-01-01T00:00:00Z">${text}</w:${tag}>`;
        break;
    }
  }
  const parsed = parseXmlDocument(
    `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="10000000">${body}</w:p>`,
  );
  if (!parsed) throw new TypeError("Invalid fixture");
  return parseParagraph(parsed, new Map(), null, null);
};

const decide = (
  paragraph: Paragraph,
  id: number,
  decision: "accept" | "reject",
) => {
  const doc = { package: { document: { content: [paragraph] } } };
  const result = applyDocumentOp(doc, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [id],
    decision,
  }).unwrap();
  const block = result.document.package.document.content.at(0);
  if (block?.type !== "paragraph") throw new TypeError("Missing paragraph");
  return block;
};

test(
  "custom XML keeps its content through each decision in both orders",
  () => {
    const counts = new Map<string, number>();
    const compare = (
      source: Paragraph,
      saved: Paragraph,
      collision: boolean,
      pending: boolean,
    ) => {
      if (isDeepStrictEqual(source.content, saved.content)) return;
      expect(collision).toBe(true);
      const before: string[] = [];
      const after: string[] = [];
      const expected = owners(source.content, before);
      const actual = owners(saved.content, after);
      const tree = actual.tree;
      expect(tree).toEqual(expected.tree);
      // A retained empty shell can still carry the original outer deletion.
      if (
        pending &&
        tree.length === 0 &&
        expected.marks.length === 0 &&
        actual.marks.length === 1 &&
        after.length > 0
      ) {
        expect(actual.marks).toEqual([
          {
            type: "deletion",
            info: { id: 1, author: "del", date: "2026-01-01T00:00:00Z" },
          },
        ]);
      } else expect(actual.marks).toEqual(expected.marks);
      if (pending) return;
      for (const kind of [...before]) {
        if (!after.includes(kind)) continue;
        before.splice(before.indexOf(kind), 1);
        after.splice(after.indexOf(kind), 1);
      }
      for (const kind of before)
        counts.set("lost " + kind, (counts.get("lost " + kind) ?? 0) + 1);
      for (const kind of after)
        counts.set("kept " + kind, (counts.get("kept " + kind) ?? 0) + 1);
    };
    for (const path of paths()) {
      const link = path.indexOf("hyperlink");
      const end = link < 0 ? path.length : link;
      for (let inner = 0; inner <= end; inner++)
        for (let outer = 0; outer <= inner; outer++) {
          const layers: string[] = [...path];
          layers.splice(inner, 0, "ins");
          layers.splice(outer, 0, "del");
          const source = authored(layers, "<w:r><w:t>x</w:t></w:r>");
          const saved = reopen(source);
          const collision = collides(source, saved);
          expect(serializeParagraph(saved)).toBe(serializeParagraph(source));
          expect(reopen(saved).content).toEqual(saved.content);
          for (const [first, last] of [
            [1, 2],
            [2, 1],
          ] as const)
            for (const d of ["accept", "reject"] as const) {
              const a = decide(source, first, d);
              const b = decide(saved, first, d);
              compare(a, b, collision, true);
              for (const e of ["accept", "reject"] as const)
                compare(
                  decide(a, last, e),
                  decide(b, last, e),
                  collision,
                  false,
                );
            }
        }
    }
    expect(Object.fromEntries(counts)).toEqual({
      "kept bidi": 112,
      "kept customXml": 100,
      "kept hyperlink": 8,
      "kept inlineSdt": 54,
      "kept smartTag": 56,
      "lost bidi": 12,
      "lost customXml": 6,
      "lost inlineSdt": 6,
      "lost smartTag": 6,
    });
  },
  propertyTestTimeout(60_000),
);

test(
  "one revision keeps every nested shell and marker on two saves",
  () => {
    const payload =
      '<w:bookmarkStart w:id="5" w:name="dest"/><w:commentRangeStart w:id="4"/><w:r><w:t>x</w:t></w:r><w:commentRangeEnd w:id="4"/><w:bookmarkEnd w:id="5"/>';
    for (const path of paths()) {
      const end = path.includes("hyperlink")
        ? path.indexOf("hyperlink")
        : path.length;
      for (let at = 0; at <= end; at++) {
        for (const kind of ["ins", "del", "moveFrom", "moveTo"]) {
          const layers: string[] = [...path];
          layers.splice(at, 0, kind);
          const source = authored(
            layers,
            kind === "del" ? payload.replaceAll("w:t>", "w:delText>") : payload,
          );
          const xml = serializeParagraph(source);
          expect(xml).not.toMatch(
            /<w:(del|ins|moveFrom|moveTo)\b[^>]*>(?:(?!<\/w:\1>)[\s\S])*?<w:customXml\b/u,
          );
          expect(reopen(source).content).toEqual(source.content);
          expect(serializeParagraph(reopen(source))).toBe(xml);
        }
      }
    }
  },
  propertyTestTimeout(30_000),
);

test.each(revisionKinds)(
  "%s spanning empty custom XML and adjacent runs reopens as one change",
  (kind) => {
    const word = run("word");
    const item = wrapper("customXml", []);
    const change = revision({
      id: 1,
      type: kind,
      content: [
        word,
        wrapper("customXml", [word, wrapper("smartTag", [item]), word]),
        word,
      ],
    });
    const source = {
      type: "paragraph",
      paraId: "10000000",
      content: [change],
    } as const satisfies Paragraph;
    expect(reopen(source).content).toEqual(source.content);
  },
);

test("a simple field rejoins one change across custom XML after a nearby edit", () => {
  for (const outer of [[], ["sdt"], ["hyperlink"]]) {
    for (const kind of ["del", "ins"]) {
      const tag = kind === "del" ? "delText" : "t";
      const text = (value: string) =>
        `<w:r><w:${tag}>${value}</w:${tag}></w:r>`;
      const xml = `<w:customXml w:element="term">${text("B")}</w:customXml>`;
      for (const content of [text("A") + xml + text("C"), xml]) {
        const source = authored([...outer, "fldSimple", kind], content);
        const parent = source.content.at(0);
        if (parent?.type === "hyperlink") {
          // A link keeps a directly nested field as one verbatim child.
          expect(parent.children).toMatchObject([{ type: "preservedInline" }]);
        } else {
          const field =
            parent?.type === "inlineSdt" ? parent.content.at(0) : parent;
          if (field?.type !== "simpleField")
            throw new TypeError("Missing field");
          const change = field.content.at(0);
          if (change?.type !== "deletion" && change?.type !== "insertion")
            throw new TypeError("Missing field revision");
          change.resolutionJoins = joins;
        }
        source.content.unshift(run("Earlier"));
        const saved = reopen(source);
        expect(saved.content).toEqual(source.content);
        expect(serializeParagraph(saved)).toBe(serializeParagraph(source));
        expect(reopen(saved).content).toEqual(saved.content);
      }
    }
  }
});

test("tracked hyperlinks see nested links through custom XML up to a content control", () => {
  const serialize = (child: InlineWrapper) =>
    serializeParagraph({
      type: "paragraph",
      content: [
        revision({
          type: "insertion",
          id: 1,
          content: [{ type: "hyperlink", anchor: "outer", children: [child] }],
        }),
      ],
    });
  const inner = {
    type: "hyperlink",
    anchor: "inner",
    children: [run("x")],
  } as const satisfies Hyperlink;
  const message = "A tracked hyperlink cannot contain another hyperlink.";
  expect(() => serialize(wrapper("customXml", [inner]))).toThrow(message);
  expect(() =>
    serialize(
      wrapper("smartTag", [
        wrapper("customXml", [
          { ...inner, children: [wrapper("customXml", [run("x")])] },
        ]),
      ]),
    ),
  ).toThrow(message);
  expect(
    serialize(
      wrapper("customXml", [
        {
          type: "inlineSdt",
          properties: { sdtType: "richText" },
          content: [wrapper("customXml", [inner])],
        },
      ]),
    ),
  ).toContain('w:anchor="inner"');
});

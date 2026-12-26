/**
 * A link edit over an existing link changes only what it was asked to: the
 * address, or the text. The link's frame, history flag, tooltip and location
 * in the target document stay, except that a location in another document
 * goes once the link points to an anchor in this one, and the link's runs
 * keep how they look.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  Hyperlink,
  ParagraphContent,
  Run,
} from "../../model/document";
import { applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import type { HyperlinkEditorIntent } from "../hyperlinkIntent";
import { OP_STORIES } from "../types";

setDefaultTimeout(propertyTestTimeout(30_000));

const FIELDS = {
  rId: "rIdLink",
  href: "https://example.test/old",
  tooltip: "Old page",
  target: "_blank",
  history: true,
  docLocation: "part2",
} as const satisfies Omit<Hyperlink, "type" | "children">;

const RED = { rgb: "C00000" };
const coloured = (text: string): Run => ({
  type: "run",
  formatting: { bold: true, color: RED },
  content: [{ type: "text", text }],
});
const link = (children: Hyperlink["children"]): Hyperlink => ({
  type: "hyperlink",
  ...FIELDS,
  children,
});

const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: "12345678",
  offset,
});

/** The paragraph after `intent`, applied and undone as an editor does. */
const edited = (
  content: ParagraphContent[],
  intent: HyperlinkEditorIntent,
): ParagraphContent[] => {
  const document: Document = {
    package: {
      document: {
        content: [{ type: "paragraph", paraId: "12345678", content }],
      },
    },
  };
  const ids = allocateEditorIntentIds(document, intent).unwrap();
  const compiled = compileEditorIntent(document, {
    intent,
    mode: { type: "editing", newIds: ids.newIds },
  }).unwrap();
  const result = applyDocumentOps(document, compiled.ops).unwrap();
  expect(contractViolation(result.document)).toBeUndefined();
  expect(
    applyDocumentOps(result.document, result.inverse).unwrap().document,
  ).toEqual(document);
  const [paragraph] = result.document.package.document.content;
  return paragraph?.type === "paragraph" ? paragraph.content : [];
};

/** The one link `content` holds, without its children. */
const onlyLink = (content: readonly ParagraphContent[]) => {
  const links = content.filter((item) => item.type === "hyperlink");
  expect(links).toHaveLength(1);
  const [found] = links;
  if (found === undefined) return undefined;
  const { children, ...fields } = found;
  return { fields, children };
};

const retarget = (to: number, href: string): HyperlinkEditorIntent => ({
  type: "setHyperlink",
  from: at(0),
  to: at(to),
  href,
});

describe("setting a link's address over a link", () => {
  test("keeps its frame, history flag, tooltip, location and colour", () => {
    const result = onlyLink(
      edited(
        [link([coloured("site")])],
        retarget(4, "https://example.test/new"),
      ),
    );
    expect(result?.fields).toEqual({
      type: "hyperlink",
      href: "https://example.test/new",
      tooltip: "Old page",
      target: "_blank",
      history: true,
      docLocation: "part2",
    });
    expect(result?.children).toEqual([coloured("site")]);
  });

  test("drops the location in another document when it turns to an anchor", () => {
    expect(
      onlyLink(edited([link([coloured("site")])], retarget(4, "#Section")))
        ?.fields,
    ).toEqual({
      type: "hyperlink",
      anchor: "Section",
      tooltip: "Old page",
      target: "_blank",
      history: true,
    });
  });

  test("takes the colour off text it newly links", () => {
    expect(
      onlyLink(edited([coloured("site")], retarget(4, "https://example.test/")))
        ?.children,
    ).toEqual([
      {
        type: "run",
        formatting: { bold: true },
        content: [{ type: "text", text: "site" }],
      },
    ]);
  });

  test("keeps the fields of a link whose text sits in a wrapper", () => {
    const content = edited(
      [
        {
          type: "hyperlink",
          ...FIELDS,
          children: [
            {
              type: "inlineWrapper",
              kind: "bidi",
              control: "embedding",
              content: [coloured("site")],
            },
          ],
        },
      ],
      retarget(4, "https://example.test/new"),
    );
    // The wrapper stays outside the link, and the link inside it keeps the
    // source's fields and the run's colour.
    expect(content.map(({ type }) => type)).toEqual(["inlineWrapper"]);
    const [held] = content;
    expect(
      held?.type === "inlineWrapper" ? onlyLink(held.content) : null,
    ).toEqual({
      fields: {
        type: "hyperlink",
        href: "https://example.test/new",
        tooltip: "Old page",
        target: "_blank",
        history: true,
        docLocation: "part2",
      },
      children: [coloured("site")],
    });
  });
});

describe("writing new text over a link", () => {
  test("keeps the link's fields and the look of its first run", () => {
    const result = onlyLink(
      edited([link([coloured("the site")])], {
        type: "insertHyperlink",
        from: at(0),
        to: at(8),
        text: "our page",
        href: "https://example.test/new",
      }),
    );
    expect(result?.fields).toEqual({
      type: "hyperlink",
      href: "https://example.test/new",
      tooltip: "Old page",
      target: "_blank",
      history: true,
      docLocation: "part2",
    });
    expect(result?.children).toEqual([coloured("our page")]);
  });

  test("keeps them when the link's text sits in a wrapper", () => {
    const result = onlyLink(
      edited(
        [
          link([
            {
              type: "inlineWrapper",
              kind: "bidi",
              control: "embedding",
              content: [coloured("the site")],
            },
          ]),
        ],
        {
          type: "insertHyperlink",
          from: at(0),
          to: at(8),
          text: "our page",
          href: "https://example.test/new",
        },
      ),
    );
    expect(result?.fields).toEqual({
      type: "hyperlink",
      href: "https://example.test/new",
      tooltip: "Old page",
      target: "_blank",
      history: true,
      docLocation: "part2",
    });
    expect(result?.children).toEqual([coloured("our page")]);
  });

  test("over text no link holds, writes a plain new link", () => {
    const result = onlyLink(
      edited([coloured("the site")], {
        type: "insertHyperlink",
        from: at(0),
        to: at(8),
        text: "our page",
        href: "https://example.test/new",
      }),
    );
    expect(result).toEqual({
      fields: { type: "hyperlink", href: "https://example.test/new" },
      children: [
        { type: "run", content: [{ type: "text", text: "our page" }] },
      ],
    });
  });
});

/** Addresses as files hold them, also those an edit could not write anew. */
const storedAddress = fc.oneof(
  fc.constantFrom(
    "ftp://example.test/file",
    "HTTPS://Example.TEST",
    " https://example.test/a b ",
    "file:///share/a.docx",
    "../terms.docx",
    "custom:x",
  ),
  fc.webUrl(),
  fc.string({ minLength: 1 }).filter((value) => !value.startsWith("#")),
);
const addressFields: fc.Arbitrary<Pick<Hyperlink, "href" | "anchor" | "rId">> =
  fc.oneof(
    fc.record(
      {
        href: storedAddress,
        anchor: fc.constant("part"),
        rId: fc.constant("r"),
      },
      { requiredKeys: ["href"] },
    ),
    fc.record(
      { anchor: fc.constant("part"), rId: fc.constant("r") },
      { requiredKeys: [] },
    ),
  );

describe("an address an edit leaves as it is", () => {
  test("is stored as it was, whatever the edit changes beside it", async () => {
    await assertProperty(
      fc.property(
        addressFields,
        fc.constantFrom("tooltip", "text"),
        (address, changed) => {
          const source: Hyperlink = {
            type: "hyperlink",
            tooltip: "Old page",
            ...address,
            children: [coloured("site")],
          };
          const range = {
            from: at(0),
            to: at(4),
            href:
              address.href ??
              (address.anchor === undefined ? "" : `#${address.anchor}`),
          };
          const result = onlyLink(
            edited(
              [source],
              changed === "tooltip"
                ? { type: "setHyperlink", ...range, tooltip: "New page" }
                : { type: "insertHyperlink", ...range, text: "page" },
            ),
          );
          expect(result?.fields).toEqual({
            type: "hyperlink",
            ...address,
            tooltip: changed === "tooltip" ? "New page" : "Old page",
          });
        },
      ),
      { id: "hyperlink-untouched-address", numRuns: 200 },
    );
  });

  test("gives up its tooltip to an empty one", () => {
    const intent = { ...retarget(4, FIELDS.href), tooltip: "" };
    const { tooltip: _tooltip, ...kept } = FIELDS;
    expect(
      onlyLink(edited([link([coloured("site")])], intent))?.fields,
    ).toEqual({ type: "hyperlink", ...kept });
  });
});

import { expect, test } from "bun:test";

import { resolveNamespaceUri } from "@stll/docx-core/xml/namespaces";
import { ZipArchive } from "@stll/docx-core/zip";

import type { Document, Paragraph } from "../types/document";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { createDocx } from "./rezip";
import {
  findAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  NAMESPACES,
  parseXmlDocument,
  type XmlElement,
} from "./xmlParser";

const deletion = (): Paragraph => ({
  type: "paragraph",
  content: [
    {
      type: "deletion",
      info: { id: 7, author: "Reviewer" },
      content: [
        {
          type: "inlineWrapper",
          kind: "customXml",
          element: "term",
          content: [{ type: "run", content: [{ type: "text", text: "term" }] }],
        },
      ],
    },
  ],
});

const box = (): Paragraph => ({
  type: "paragraph",
  content: [
    {
      type: "run",
      content: [
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            id: "box",
            size: { width: 2_000_000, height: 800_000 },
            textBody: { content: [deletion()] },
          },
        },
      ],
    },
  ],
});

const header = (paragraph: Paragraph): Document["package"] => ({
  document: {
    content: [],
    finalSectionProperties: {
      headerReferences: [{ type: "default", rId: "rIdHeader" }],
    },
  },
  headers: new Map([
    [
      "rIdHeader",
      { type: "header", hdrFtrType: "default", content: [paragraph] },
    ],
  ]),
});

// Each package has just one source of split markers. A sibling paragraph
// must not supply a missing declaration for a text box or a table cell.
const cases = [
  ["document", "body", { document: { content: [deletion()] } }],
  [
    "document",
    "tc",
    {
      document: {
        content: [
          {
            type: "table",
            rows: [
              {
                type: "tableRow",
                cells: [{ type: "tableCell", content: [deletion()] }],
              },
            ],
          },
        ],
      },
    },
  ],
  ["document", "txbxContent", { document: { content: [box()] } }],
  ["header1", "hdr", header(deletion())],
  ["header1", "txbxContent", header(box())],
  [
    "footer1",
    "ftr",
    {
      document: {
        content: [],
        finalSectionProperties: {
          footerReferences: [{ type: "default", rId: "rIdFooter" }],
        },
      },
      footers: new Map([
        [
          "rIdFooter",
          { type: "footer", hdrFtrType: "default", content: [deletion()] },
        ],
      ]),
    },
  ],
  [
    "footnotes",
    "footnote",
    {
      document: { content: [] },
      footnotes: [{ type: "footnote", id: 2, content: [deletion()] }],
    },
  ],
  [
    "endnotes",
    "endnote",
    {
      document: { content: [] },
      endnotes: [{ type: "endnote", id: 2, content: [deletion()] }],
    },
  ],
  [
    "comments",
    "comment",
    {
      document: {
        content: [
          { type: "paragraph", content: [{ type: "commentReference", id: 1 }] },
        ],
        comments: [{ id: 1, author: "Reviewer", content: [deletion()] }],
      },
    },
  ],
] satisfies [string, string, Document["package"]][];

const compatibility = new Set([NAMESPACES.mc]);
const history = new Set([FOLIO_REVIEW_HISTORY_NAMESPACE]);

test.each(cases)(
  "split markers are ignorable in %s under %s",
  async (part, host, pkg) => {
    const zip = await ZipArchive.read(await createDocx({ package: pkg }));
    const xml = await zip.entry(`word/${part}.xml`)?.text();
    const root = xml && parseXmlDocument(xml);
    if (!root) throw new TypeError(`Missing XML for ${part}`);

    const marked: string[][] = [];
    const visit = (
      node: XmlElement,
      scope: { parents: string[]; ignorable: boolean },
    ) => {
      const parents =
        node.namespaceUri === NAMESPACES.w
          ? [...scope.parents, getLocalName(node.name)]
          : scope.parents;
      const declaration = findAttributeByNamespaceUri(
        node,
        compatibility,
        "Ignorable",
      );
      let ignorable = scope.ignorable;
      if (declaration?.value.split(/\s+/u).includes("folio")) {
        expect(declaration.name).toBe("mc:Ignorable");
        expect(resolveNamespaceUri(node.namespaceScope, "folio")).toBe(
          FOLIO_REVIEW_HISTORY_NAMESPACE,
        );
        ignorable = true;
      }
      const marker = findAttributeByNamespaceUri(
        node,
        history,
        "splitResolutionJoins",
      );
      if (marker) {
        expect(marker.name).toBe("folio:splitResolutionJoins");
        expect(ignorable).toBe(true);
        marked.push(parents);
      }
      for (const child of getChildElements(node))
        visit(child, { parents, ignorable });
    };
    visit(root, { parents: [], ignorable: false });
    expect(marked.map((path) => path.slice(-3))).toEqual([
      [host, "p", "customXml"],
      ["p", "customXml", "del"],
    ]);
  },
);

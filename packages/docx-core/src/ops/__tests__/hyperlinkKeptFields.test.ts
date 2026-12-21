/**
 * Setting a link's address over an existing link changes only the address:
 * the frame, the history flag, the tooltip and the location in the target
 * document stay, except that a location in another document goes once the
 * link points to an anchor in this one.
 */
import { describe, expect, test } from "bun:test";

import type { Document, Hyperlink } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import type { HyperlinkEditorIntent } from "../hyperlinkIntent";
import { OP_STORIES } from "../types";

const SOURCE: Hyperlink = {
  type: "hyperlink",
  rId: "rIdLink",
  href: "https://example.test/old",
  tooltip: "Old page",
  target: "_blank",
  history: true,
  docLocation: "part2",
  children: [{ type: "run", content: [{ type: "text", text: "site" }] }],
};

const documentOf = (link: Hyperlink): Document => ({
  package: {
    document: {
      content: [{ type: "paragraph", paraId: "12345678", content: [link] }],
    },
  },
});
const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: "12345678",
  offset,
});

/** The link after setting `href` over all of it, applied and undone as an editor does. */
const retargeted = (href: string): Hyperlink => {
  const document = documentOf(SOURCE);
  const intent: HyperlinkEditorIntent = {
    type: "setHyperlink",
    from: at(0),
    to: at(4),
    href,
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
  const links =
    paragraph?.type === "paragraph"
      ? paragraph.content.filter((item) => item.type === "hyperlink")
      : [];
  expect(links).toHaveLength(1);
  return links[0] ?? SOURCE;
};

describe("setting a link's address over a link", () => {
  test("keeps its frame, history flag, tooltip and location", () => {
    const { children: _children, ...fields } = retargeted(
      "https://example.test/new",
    );
    expect(fields).toEqual({
      type: "hyperlink",
      href: "https://example.test/new",
      tooltip: "Old page",
      target: "_blank",
      history: true,
      docLocation: "part2",
    });
  });

  test("drops the location in another document when it turns to an anchor", () => {
    const { children: _children, ...fields } = retargeted("#Section");
    expect(fields).toEqual({
      type: "hyperlink",
      anchor: "Section",
      tooltip: "Old page",
      target: "_blank",
      history: true,
    });
  });
});

import { beforeAll, describe, expect, test } from "bun:test";

import { analyzeDocxBlocks } from "../blocks";
import type { TemplatePlanItem } from "../types";
import { buildTemplate, p, r, readPart } from "./fixtures";
import {
  applyFor,
  buildSourceWith,
  issuesOf,
  type PlannedBlock,
  unwrap,
} from "./planning";

/** A party's line: its name bold, the rest plain; and a name line whose
 *  paragraph style is bold. */
const SOURCE_STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="PartyName"><w:name w:val="Party Name"/><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style>';

const source = async (): Promise<Uint8Array> =>
  await buildSourceWith({
    body: [
      p(
        `${r("Acme s.r.o.", "<w:b/>")}${r(", registered office Praha 1, ID No. 123")}`,
      ),
      p(r("Beta GmbH"), '<w:pStyle w:val="PartyName"/>'),
    ].join(""),
    styles: SOURCE_STYLES,
  });

const placed =
  (styles: Record<string, string>, emphasis: boolean) =>
  (blocks: PlannedBlock[]): TemplatePlanItem[] =>
    blocks.map(({ id, hash }) => ({
      kind: "source",
      blockId: id,
      hash,
      numbering: null,
      ...(styles[id] === undefined ? {} : { styleId: styles[id] }),
      ...(emphasis ? { emphasis: "source" as const } : {}),
    }));

const paragraphsOf = async (docx: Uint8Array): Promise<string[]> =>
  ((await readPart(docx, "word/document.xml")) ?? "").match(
    /<w:p>(?:(?!<\/w:p>).)*(?:Acme|Beta)(?:(?!<\/w:p>).)*<\/w:p>/gu,
  ) ?? [];

let template: Uint8Array;

beforeAll(async () => {
  template = await buildTemplate();
});

test("the manifest tells a line with some bold from one all bold and one with none", async () => {
  const docx = await buildSourceWith({
    body: [
      p(`${r("Acme s.r.o.", "<w:b/>")}${r(", registered office Praha 1")}`),
      p(r("Beta GmbH"), '<w:pStyle w:val="PartyName"/>'),
      p(r("and")),
    ].join(""),
    styles: SOURCE_STYLES,
  });
  expect(
    unwrap(await analyzeDocxBlocks(docx)).blocks.map(({ bold }) => bold),
  ).toEqual(["some", "all", undefined]);
});

describe("a paragraph that shows the source's emphasis", () => {
  // HouseTitle is bold and in capitals; HouseBody is plain.
  const styles = { p0: "HouseTitle", p1: "HouseBody" };

  test("keeps the name bold and the rest plain on a bold style, and a style's bold on a plain one", async () => {
    const applied = await applyFor({
      source: await source(),
      template,
      items: placed(styles, true),
    });
    expect(issuesOf(applied)).toEqual([]);
    const [party, name] = await paragraphsOf(unwrap(applied).docx);
    expect(party).toContain(
      '<w:r><w:rPr><w:caps w:val="0"/></w:rPr><w:t xml:space="preserve">Acme s.r.o.</w:t></w:r>',
    );
    expect(party).toContain(
      '<w:r><w:rPr><w:b w:val="0"/><w:caps w:val="0"/></w:rPr><w:t xml:space="preserve">, registered office Praha 1, ID No. 123</w:t></w:r>',
    );
    expect(name).toContain(
      '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Beta GmbH</w:t></w:r>',
    );
  });

  test("without it, a run carries only what it states over its own paragraph's style", async () => {
    const [party, name] = await paragraphsOf(
      unwrap(
        await applyFor({
          source: await source(),
          template,
          items: placed(styles, false),
        }),
      ).docx,
    );
    expect(party).not.toContain('w:val="0"');
    expect(name).toContain(
      '<w:r><w:t xml:space="preserve">Beta GmbH</w:t></w:r>',
    );
  });
});

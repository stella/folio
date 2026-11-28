import { beforeAll, describe, expect, test } from "bun:test";

import {
  buildTemplate,
  NS,
  p,
  r,
  readPart,
  replacePart,
  XML,
} from "./fixtures";
import { applyFor, buildSourceWith, issuesOf, unwrap } from "./planning";

const sourceSettings = (inner: string): string =>
  `${XML}<w:settings ${NS}><w:defaultTabStop w:val="708"/>${inner}<w:characterSpacingControl w:val="doNotCompress"/></w:settings>`;

const sourceWith = async (
  settings: string,
  styles?: string,
): Promise<Uint8Array> =>
  await buildSourceWith({
    body: p(r("Die Vertragsparteien verpflichten sich zur Geheimhaltung.")),
    relationships: [{ id: "rId93", type: "settings", target: "settings.xml" }],
    parts: { "word/settings.xml": sourceSettings(settings) },
    ...(styles === undefined ? {} : { styles }),
  });

const settingsOf = async (docx: Uint8Array): Promise<string> =>
  (await readPart(docx, "word/settings.xml")) ?? "";

let template: Uint8Array;
let templateSettings: string;

beforeAll(async () => {
  template = await buildTemplate();
  templateSettings = await settingsOf(template);
});

describe("the source's automatic hyphenation", () => {
  test("goes into the output's settings with its word on capitals, in the schema's order", async () => {
    const applied = await applyFor({
      source: await sourceWith(
        '<w:autoHyphenation/><w:hyphenationZone w:val="357"/><w:doNotHyphenateCaps/>',
      ),
      template,
    });
    expect(issuesOf(applied)).toEqual([]);
    const settings = await settingsOf(unwrap(applied).docx);
    expect(settings).toMatch(
      /<w:defaultTabStop w:val="708"\/><(\w+):autoHyphenation [^>]*\/><\1:doNotHyphenateCaps [^>]*\/><w:characterSpacingControl/u,
    );
    // The zone stays the template's (none stated here).
    expect(settings).not.toContain("hyphenationZone");
  });

  test("is left out where the source does not hyphenate or the template states its own", async () => {
    const plain = unwrap(
      await applyFor({ source: await sourceWith(""), template }),
    );
    expect(await settingsOf(plain.docx)).toBe(templateSettings);
    // Switched on and suppressed in every paragraph, as converters write it.
    const suppressed = unwrap(
      await applyFor({
        source: await sourceWith(
          '<w:autoHyphenation w:val="true"/>',
          '<w:docDefaults><w:pPrDefault><w:pPr><w:suppressAutoHyphens w:val="true"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>',
        ),
        template,
      }),
    );
    expect(await settingsOf(suppressed.docx)).toBe(templateSettings);
    const stated = templateSettings.replace(
      '<w:defaultTabStop w:val="708"/>',
      '<w:defaultTabStop w:val="708"/><w:autoHyphenation w:val="0"/>',
    );
    const own = await replacePart(template, "word/settings.xml", stated);
    const kept = unwrap(
      await applyFor({
        source: await sourceWith("<w:autoHyphenation/><w:doNotHyphenateCaps/>"),
        template: own,
      }),
    );
    expect(await settingsOf(kept.docx)).toBe(stated);
  });
});

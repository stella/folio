import { describe, expect, test } from "bun:test";

import { serializeSettingsXml } from "./serializer/settingsSerializer";
import { DEFAULT_TAB_STOP_TWIPS, parseSettings } from "./settingsParser";

const SETTINGS_HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`;
const SETTINGS_TAIL = `</w:settings>`;

function wrap(inner: string): string {
  return `${SETTINGS_HEAD}${inner}${SETTINGS_TAIL}`;
}

test("field variables and enforced edit modes survive settings serialization", () => {
  for (const edit of [
    "comments",
    "forms",
    "readOnly",
    "trackedChanges",
  ] as const) {
    const settings = {
      defaultTabStop: 720,
      documentProtection: { edit, enforcement: true },
      docVars: { "Party & Co": 'The "Buyer"' },
    };
    const parsed = parseSettings(serializeSettingsXml(settings));
    expect(parsed.documentProtection).toEqual(settings.documentProtection);
    expect(parsed.docVars).toEqual(settings.docVars);
    expect(parsed.enforcedReview).toBe(
      edit === "trackedChanges" ? edit : undefined,
    );
  }
});

describe("parseSettings — w:defaultTabStop (§17.6.13)", () => {
  test("returns OOXML default when settings.xml is missing", () => {
    expect(parseSettings(null).defaultTabStop).toBe(DEFAULT_TAB_STOP_TWIPS);
  });

  test("returns OOXML default when w:defaultTabStop element is absent", () => {
    expect(parseSettings(wrap("")).defaultTabStop).toBe(DEFAULT_TAB_STOP_TWIPS);
  });

  test("parses w:defaultTabStop val attribute", () => {
    expect(
      parseSettings(wrap(`<w:defaultTabStop w:val="1440"/>`)).defaultTabStop,
    ).toBe(1440);
  });

  test("ignores non-positive values (Word never emits them)", () => {
    expect(
      parseSettings(wrap(`<w:defaultTabStop w:val="0"/>`)).defaultTabStop,
    ).toBe(DEFAULT_TAB_STOP_TWIPS);
    expect(
      parseSettings(wrap(`<w:defaultTabStop w:val="-100"/>`)).defaultTabStop,
    ).toBe(DEFAULT_TAB_STOP_TWIPS);
  });

  test("floors near-zero values that would force thousands of tab stops per line", () => {
    expect(
      parseSettings(wrap(`<w:defaultTabStop w:val="1"/>`)).defaultTabStop,
    ).toBe(DEFAULT_TAB_STOP_TWIPS);
  });

  test("ignores non-numeric values", () => {
    expect(
      parseSettings(wrap(`<w:defaultTabStop w:val="banana"/>`)).defaultTabStop,
    ).toBe(DEFAULT_TAB_STOP_TWIPS);
  });

  test("ignores values beyond Word's maximum margin (~22 inches)", () => {
    // 50000 twips ≈ 34.7 inches — past any plausible page width; reject.
    expect(
      parseSettings(wrap(`<w:defaultTabStop w:val="50000"/>`)).defaultTabStop,
    ).toBe(DEFAULT_TAB_STOP_TWIPS);
  });
});

describe("parseSettings — w:evenAndOddHeaders (§17.10.1)", () => {
  test("absent flag leaves evenAndOddHeaders undefined", () => {
    expect(parseSettings(wrap("")).evenAndOddHeaders).toBeUndefined();
    expect(parseSettings(null).evenAndOddHeaders).toBeUndefined();
  });

  test("a bare element records the on state", () => {
    expect(
      parseSettings(wrap(`<w:evenAndOddHeaders/>`)).evenAndOddHeaders,
    ).toBe(true);
  });

  test('an explicit w:val="0" is an off, not an absence', () => {
    // The serializer writes the off back, so folding it into the absence would
    // delete an element the settings part stated.
    expect(
      parseSettings(wrap(`<w:evenAndOddHeaders w:val="0"/>`)).evenAndOddHeaders,
    ).toBe(false);
  });
});

describe("parseSettings — w:mirrorMargins (§17.15.1.57)", () => {
  test("records all three states", () => {
    expect(parseSettings(wrap(`<w:mirrorMargins/>`)).mirrorMargins).toBe(true);
    expect(
      parseSettings(wrap(`<w:mirrorMargins w:val="0"/>`)).mirrorMargins,
    ).toBe(false);
    expect(parseSettings(wrap("")).mirrorMargins).toBeUndefined();
  });
});

describe("parseSettings — w:gutterAtTop (§17.15.1.50)", () => {
  test("records all three states", () => {
    expect(parseSettings(wrap(`<w:gutterAtTop/>`)).gutterAtTop).toBe(true);
    expect(parseSettings(wrap(`<w:gutterAtTop w:val="0"/>`)).gutterAtTop).toBe(
      false,
    );
    expect(parseSettings(wrap("")).gutterAtTop).toBeUndefined();
  });
});

describe("parseSettings — w:themeFontLang (§17.15.1.88)", () => {
  test("reads eastAsia and bidi tags", () => {
    expect(
      parseSettings(
        wrap(
          `<w:themeFontLang w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"/>`,
        ),
      ).themeFontLang,
    ).toEqual({ eastAsia: "ja-JP", bidi: "ar-SA" });
  });

  test("keeps only the EastAsian tag when bidi is absent", () => {
    expect(
      parseSettings(wrap(`<w:themeFontLang w:val="en-US" w:eastAsia="ja-JP"/>`))
        .themeFontLang,
    ).toEqual({ eastAsia: "ja-JP" });
  });

  test("is undefined when only the primary (w:val) lang is present", () => {
    expect(
      parseSettings(wrap(`<w:themeFontLang w:val="en-US"/>`)).themeFontLang,
    ).toBeUndefined();
  });

  test("is undefined when the element is absent", () => {
    expect(parseSettings(wrap("")).themeFontLang).toBeUndefined();
    expect(parseSettings(null).themeFontLang).toBeUndefined();
  });
});

describe("parseSettings — document line-breaking rules", () => {
  test("reads language-scoped prohibited line-start and line-end characters", () => {
    const settings = parseSettings(
      wrap(`
        <w:noLineBreaksBefore w:lang="ja-JP" w:val="、。"/>
        <w:noLineBreaksAfter w:lang="ja-JP" w:val="（［"/>
      `),
    );

    expect(settings.lineBreakRules).toEqual({
      noLineBreaksBefore: { language: "ja-JP", characters: "、。" },
      noLineBreaksAfter: { language: "ja-JP", characters: "（［" },
    });
  });

  test("reads the legacy Ethiopic and Amharic breaking compatibility flag", () => {
    expect(
      parseSettings(wrap(`<w:compat><w:applyBreakingRules/></w:compat>`))
        .lineBreakRules,
    ).toEqual({ useLegacyEthiopicAmharicRules: true });
  });

  test("ignores disabled and incomplete line-breaking controls", () => {
    expect(
      parseSettings(
        wrap(`
          <w:noLineBreaksBefore w:lang="ja-JP"/>
          <w:compat><w:applyBreakingRules w:val="0"/></w:compat>
        `),
      ).lineBreakRules,
    ).toBeUndefined();
  });

  test("caps a hostile prohibited-character list instead of carrying it in full", () => {
    const hostileCharacters = "、".repeat(10_000);
    const settings = parseSettings(
      wrap(
        `<w:noLineBreaksBefore w:lang="ja-JP" w:val="${hostileCharacters}"/>`,
      ),
    );

    expect(
      settings.lineBreakRules?.noLineBreaksBefore?.characters,
    ).toHaveLength(128);
  });
});

describe("parseSettings — w:noColumnBalance", () => {
  test("preserves the enabled and disabled states from w:compat", () => {
    expect(
      parseSettings(wrap(`<w:compat><w:noColumnBalance/></w:compat>`))
        .noColumnBalance,
    ).toBe(true);
    expect(
      parseSettings(wrap(`<w:compat><w:noColumnBalance w:val="0"/></w:compat>`))
        .noColumnBalance,
    ).toBe(false);
    expect(parseSettings(wrap(`<w:compat/>`)).noColumnBalance).toBeUndefined();
  });
});

describe("parseSettings — application compatibility generation", () => {
  test("parses the named compatibilityMode setting", () => {
    expect(
      parseSettings(
        wrap(
          `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat>`,
        ),
      ).compatibilityMode,
    ).toBe(14);
  });

  test("ignores unrelated and malformed compatibility settings", () => {
    expect(
      parseSettings(
        wrap(
          `<w:compat><w:compatSetting w:name="other" w:val="14"/><w:compatSetting w:name="compatibilityMode" w:val="invalid"/></w:compat>`,
        ),
      ).compatibilityMode,
    ).toBeUndefined();
  });
});

describe("parseSettings — automatic paragraph spacing", () => {
  test("records only an enabled doNotUseHTMLParagraphAutoSpacing flag", () => {
    expect(
      parseSettings(
        wrap(`<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>`),
      ),
    ).toMatchObject({ doNotUseHTMLParagraphAutoSpacing: true });
    expect(
      parseSettings(
        wrap(
          `<w:compat><w:doNotUseHTMLParagraphAutoSpacing w:val="false"/></w:compat>`,
        ),
      ),
    ).not.toHaveProperty("doNotUseHTMLParagraphAutoSpacing");
    expect(parseSettings(wrap(""))).not.toHaveProperty(
      "doNotUseHTMLParagraphAutoSpacing",
    );
  });
});

test("line spacing switches require an enabled value under the compatibility element", () => {
  for (const name of ["suppressTopSpacing", "noExtraLineSpacing"] as const) {
    for (const namespace of [
      "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ]) {
      const read = (xml: string) =>
        parseSettings(
          `<q:settings xmlns:q="${namespace}" xmlns:x="urn:other"><q:compat>${xml}</q:compat></q:settings>`,
        )[name];
      expect(read(`<q:${name}/>`)).toBe(true);
      expect(read(`<q:${name} q:val="false"/>`)).toBeUndefined();
      expect(read(`<x:${name}/>`)).toBeUndefined();
      expect(parseSettings(wrap(`<w:${name}/>`))[name]).toBeUndefined();
    }
  }
});

describe("parseSettings — table line-grid compatibility", () => {
  test("records only an enabled adjustLineHeightInTable flag", () => {
    expect(
      parseSettings(wrap(`<w:compat><w:adjustLineHeightInTable/></w:compat>`)),
    ).toMatchObject({
      adjustLineHeightInTable: true,
    });
    expect(
      parseSettings(
        wrap(`<w:compat><w:adjustLineHeightInTable w:val="0"/></w:compat>`),
      ),
    ).not.toHaveProperty("adjustLineHeightInTable");
    expect(parseSettings(wrap(""))).not.toHaveProperty(
      "adjustLineHeightInTable",
    );
  });

  test("resolves the setting by namespace URI", () => {
    const strictNamespace = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const alternatePrefix = `<?xml version="1.0"?><q:settings xmlns:q="${strictNamespace}"><q:compat><q:adjustLineHeightInTable/></q:compat></q:settings>`;
    const foreignChild = `<?xml version="1.0"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:example:foreign"><w:compat><x:adjustLineHeightInTable/></w:compat></w:settings>`;

    expect(parseSettings(alternatePrefix)).toMatchObject({
      adjustLineHeightInTable: true,
    });
    expect(parseSettings(foreignChild)).not.toHaveProperty(
      "adjustLineHeightInTable",
    );
  });
});

describe("parseSettings — numbering tab compatibility", () => {
  test("records only an enabled doNotUseIndentAsNumberingTabStop flag", () => {
    expect(
      parseSettings(
        wrap(`<w:compat><w:doNotUseIndentAsNumberingTabStop/></w:compat>`),
      ),
    ).toMatchObject({ doNotUseIndentAsNumberingTabStop: true });
    expect(
      parseSettings(
        wrap(
          `<w:compat><w:doNotUseIndentAsNumberingTabStop w:val="false"/></w:compat>`,
        ),
      ),
    ).not.toHaveProperty("doNotUseIndentAsNumberingTabStop");
    expect(parseSettings(wrap(""))).not.toHaveProperty(
      "doNotUseIndentAsNumberingTabStop",
    );
  });
});

describe("parseSettings — document automatic hyphenation", () => {
  test("reads the Word hyphenation controls", () => {
    expect(
      parseSettings(
        wrap(`
          <w:autoHyphenation/>
          <w:doNotHyphenateCaps/>
          <w:consecutiveHyphenLimit w:val="2"/>
          <w:hyphenationZone w:val="360"/>
        `),
      ),
    ).toMatchObject({
      autoHyphenation: true,
      doNotHyphenateCaps: true,
      consecutiveHyphenLimit: 2,
      hyphenationZoneTwips: 360,
    });
  });

  test("preserves explicit disabled on/off values", () => {
    expect(
      parseSettings(
        wrap(`
          <w:autoHyphenation w:val="0"/>
          <w:doNotHyphenateCaps w:val="false"/>
        `),
      ),
    ).toMatchObject({
      autoHyphenation: false,
      doNotHyphenateCaps: false,
    });
  });

  test("ignores absent, malformed, negative, and out-of-range integer controls", () => {
    expect(parseSettings(wrap("")).autoHyphenation).toBeUndefined();
    const settings = parseSettings(
      wrap(`
        <w:consecutiveHyphenLimit w:val="-1"/>
        <w:hyphenationZone w:val="31681"/>
      `),
    );

    expect(settings.consecutiveHyphenLimit).toBeUndefined();
    expect(settings.hyphenationZoneTwips).toBeUndefined();
  });
});

describe("parseSettings — break-only paragraph placement", () => {
  test("records only an enabled splitPgBreakAndParaMark compatibility flag", () => {
    expect(
      parseSettings(wrap(`<w:compat><w:splitPgBreakAndParaMark/></w:compat>`))
        .splitPageBreakAndParagraphMark,
    ).toBe(true);
    expect(
      parseSettings(
        wrap(`<w:compat><w:splitPgBreakAndParaMark w:val="0"/></w:compat>`),
      ).splitPageBreakAndParagraphMark,
    ).toBeUndefined();
    expect(
      parseSettings(wrap("")).splitPageBreakAndParagraphMark,
    ).toBeUndefined();
  });
});

describe("parseSettings — on/off flags resolve by namespace URI", () => {
  const TRANSITIONAL_NS =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const STRICT_HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main">`;
  const FOREIGN_HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="${TRANSITIONAL_NS}" xmlns:x="urn:example:foreign">`;
  const flags = [
    "updateFields",
    "evenAndOddHeaders",
    "mirrorMargins",
    "gutterAtTop",
  ] as const;

  test.each(flags)(
    "%s: transitional, strict, and alternate-prefix forms are honoured",
    (flag) => {
      expect(parseSettings(wrap(`<w:${flag}/>`))[flag]).toBe(true);
      expect(
        parseSettings(`${STRICT_HEAD}<w:${flag}/>${SETTINGS_TAIL}`)[flag],
      ).toBe(true);
      expect(
        parseSettings(
          `${FOREIGN_HEAD}<x:${flag} xmlns:x="${TRANSITIONAL_NS}"/>${SETTINGS_TAIL}`,
        )[flag],
      ).toBe(true);
    },
  );

  test.each(flags)(
    "%s: a foreign-namespace element with the same local name is ignored",
    (flag) => {
      expect(
        parseSettings(`${FOREIGN_HEAD}<x:${flag}/>${SETTINGS_TAIL}`)[flag],
      ).toBeUndefined();
      expect(
        parseSettings(`${FOREIGN_HEAD}<${flag}/>${SETTINGS_TAIL}`)[flag],
      ).toBeUndefined();
    },
  );
});

describe("parseSettings — w:endnotePr (§17.11.4)", () => {
  test("reads the document-wide endnote placement and numbering", () => {
    const settings = parseSettings(
      wrap(
        '<w:endnotePr><w:pos w:val="sectEnd"/><w:numFmt w:val="decimal"/>' +
          '<w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>',
      ),
    );
    expect(settings.endnotePr).toEqual({
      position: "sectEnd",
      numFmt: "decimal",
    });
  });

  test("leaves the properties absent when only special-note references are listed", () => {
    const settings = parseSettings(
      wrap(
        '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>',
      ),
    );
    expect(settings.endnotePr).toBeUndefined();
  });
});

test.each([
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "http://purl.oclc.org/ooxml/wordprocessingml/main",
])(
  "table-style precedence uses the document's compatibility setting in %s",
  (namespace) => {
    const name = "overrideTableStyleFontSizeAndJustification";
    const uri = "http://schemas.microsoft.com/office/word";
    for (const [raw, value] of [
      ["off", false],
      ["1", true],
      ["unknown", undefined],
    ] as const) {
      const settings = parseSettings(
        `<q:settings xmlns:q="${namespace}" xmlns:f="urn:other"><q:compat>
        <f:compatSetting q:name="${name}" q:uri="${uri}" q:val="1"/>
        <q:compatSetting q:name="${name}" q:uri="urn:other" q:val="1"/>
        <q:compatSetting q:name="${name}" q:uri="${uri}" q:val="${raw}"/>
        <q:compatSetting q:name="${name}" q:uri="${uri}" q:val="0"/>
      </q:compat></q:settings>`,
      );
      expect(settings[name]).toBe(value);
      const saved = serializeSettingsXml(settings);
      expect(saved.includes(name)).toBe(value !== undefined);
      expect(parseSettings(saved)[name]).toBe(value);
    }
  },
);

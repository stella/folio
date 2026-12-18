import { describe, expect, test } from "bun:test";

import { itemAt } from "../../../../test/itemAt";
import { getParagraphText, parseParagraph } from "./paragraphParser";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import type { XmlElement } from "./xmlParser";
import { parseXmlDocument } from "./xmlParser";

function parseParagraphXml(xml: string) {
  const root = parseXmlDocument(xml) as XmlElement | null;
  if (!root) {
    throw new Error("Failed to parse paragraph XML fixture");
  }
  return parseParagraph(root, null, null, null, null, null);
}

describe("parseParagraph tracked-change hardening", () => {
  for (const { tag, type, textTag } of [
    { tag: "ins", type: "insertion", textTag: "t" },
    { tag: "del", type: "deletion", textTag: "delText" },
    { tag: "moveFrom", type: "moveFrom", textTag: "t" },
    { tag: "moveTo", type: "moveTo", textTag: "t" },
  ] as const) {
    test(`keeps bookmark boundaries inside w:${tag}`, () => {
      const paragraph = parseParagraphXml(`
        <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:${tag} w:id="7" w:author="Reviewer">
            <w:bookmarkStart w:id="9" w:name="TrackedTerm"/>
            <w:r><w:${textTag}>term</w:${textTag}></w:r>
            <w:bookmarkEnd w:id="9"/>
          </w:${tag}>
        </w:p>
      `);

      const change = paragraph.content.at(0);
      expect(change?.type).toBe(type);
      if (
        !change ||
        (change.type !== "insertion" &&
          change.type !== "deletion" &&
          change.type !== "moveFrom" &&
          change.type !== "moveTo")
      ) {
        return;
      }
      expect(change.content.map(({ type: childType }) => childType)).toEqual([
        "bookmarkStart",
        "run",
        "bookmarkEnd",
      ]);

      const serialized = serializeParagraph(paragraph);
      expect(serialized).toContain(
        `<w:${tag} w:id="7" w:author="Reviewer"><w:bookmarkStart w:id="9" w:name="TrackedTerm"/>`,
      );
      expect(serialized).toContain(`<w:bookmarkEnd w:id="9"/></w:${tag}>`);
    });
  }

  test("parses deletion text from w:delText runs", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:del w:id="7" w:author="Reviewer" w:date="2026-02-22T10:00:00Z">
          <w:r>
            <w:delText xml:space="preserve"> removed </w:delText>
          </w:r>
        </w:del>
      </w:p>
    `);

    const deletion = paragraph.content[0];
    expect(deletion?.type).toBe("deletion");
    if (!deletion || deletion.type !== "deletion") {
      return;
    }

    expect(deletion.info.id).toBe(7);
    expect(deletion.info.author).toBe("Reviewer");
    expect(deletion.info.date).toBe("2026-02-22T10:00:00Z");
    expect(deletion.content).toHaveLength(1);
    const run = itemAt(deletion.content, 0);
    expect(run.type).toBe("run");
    if (run.type !== "run") {
      return;
    }

    expect(run.content).toHaveLength(1);
    const runContent = itemAt(run.content, 0);
    expect(runContent.type).toBe("text");
    if (runContent.type !== "text") {
      return;
    }
    expect(runContent.text).toBe(" removed ");
  });

  test("keeps a deleted instruction with no field as its markup, saved as w:delInstrText", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:del w:id="8" w:author="Reviewer">
          <w:r>
            <w:delInstrText> MERGEFIELD name </w:delInstrText>
          </w:r>
        </w:del>
      </w:p>
    `);

    const deletion = paragraph.content[0];
    expect(deletion?.type).toBe("deletion");
    if (!deletion || deletion.type !== "deletion") {
      return;
    }

    const run = itemAt(deletion.content, 0);
    expect(run.type).toBe("run");
    if (run.type !== "run") {
      return;
    }

    // No field reads it, so there is no model to give it: the markup is kept.
    expect(run.content.map(({ type }) => type)).toEqual(["preservedXml"]);
    expect(serializeParagraph(paragraph)).toContain(
      "<w:delInstrText> MERGEFIELD name </w:delInstrText>",
    );
  });

  test.each(["del", "moveFrom"] as const)(
    "keeps nested property-change namespace metadata while normalizing x:%s text",
    (tag) => {
      const paragraph = parseParagraphXml(`
        <x:p xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <x:${tag} x:id="7" x:author="Reviewer">
            <x:r>
              <x:rPr>
                <x:b/>
                <x:rPrChange x:id="92" x:author="Formatter" x:date="2026-09-09T00:01:00Z">
                  <x:rPr><x:i/></x:rPr>
                </x:rPrChange>
              </x:rPr>
              <x:delText>removed</x:delText>
            </x:r>
          </x:${tag}>
        </x:p>
      `);
      const change = paragraph.content.at(0);
      if (change?.type !== "deletion" && change?.type !== "moveFrom") {
        throw new Error("Expected deletion-side wrapper");
      }
      const run = change.content.at(0);
      if (run?.type !== "run") {
        throw new Error("Expected run");
      }

      expect(run.propertyChanges?.at(0)?.info).toEqual({
        id: 92,
        author: "Formatter",
        date: "2026-09-09T00:01:00Z",
      });
      expect(run.propertyChanges?.at(0)?.previousFormatting?.italic).toBe(true);
      expect(run.propertyChanges?.at(0)?.currentFormatting?.bold).toBe(true);
      expect(serializeParagraph(paragraph)).toContain(
        '<w:rPrChange w:id="92" w:author="Formatter" w:date="2026-09-09T00:01:00Z">',
      );
    },
  );

  test("normalizes tracked-change metadata when attributes are invalid or blank", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:ins w:id="invalid" w:author="   " w:date="   ">
          <w:r><w:t>Added</w:t></w:r>
        </w:ins>
      </w:p>
    `);

    const insertion = paragraph.content[0];
    expect(insertion?.type).toBe("insertion");
    if (!insertion || insertion.type !== "insertion") {
      return;
    }

    expect(insertion.info.id).toBe(0);
    expect(insertion.info.author).toBe("Unknown");
    expect(insertion.info.date).toBeUndefined();
  });

  test("preserves tracked-change metadata for marker-only wrappers", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:ins w:id="12" w:author="Reviewer">
          <w:bookmarkStart w:id="5" w:name="insertedMarker"/>
        </w:ins>
      </w:p>
    `);

    expect(paragraph.content.map((content) => content.type)).toEqual([
      "insertion",
    ]);
    const insertion = paragraph.content.at(0);
    expect(insertion?.type).toBe("insertion");
    if (!insertion || insertion.type !== "insertion") {
      return;
    }
    expect(insertion.info).toMatchObject({ id: 12, author: "Reviewer" });
    expect(insertion.content).toEqual([
      { type: "bookmarkStart", id: 5, name: "insertedMarker" },
    ]);
  });

  test("preserves inline SDT metadata for marker-only controls", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:sdt>
          <w:sdtPr>
            <w:alias w:val="Clause marker"/>
            <w:tag w:val="clause-marker"/>
          </w:sdtPr>
          <w:sdtContent>
            <w:bookmarkStart w:id="9" w:name="controlledMarker"/>
          </w:sdtContent>
        </w:sdt>
      </w:p>
    `);

    expect(paragraph.content.map((content) => content.type)).toEqual([
      "inlineSdt",
    ]);
    const sdt = paragraph.content.at(0);
    expect(sdt?.type).toBe("inlineSdt");
    if (!sdt || sdt.type !== "inlineSdt") {
      return;
    }
    expect(sdt.properties).toMatchObject({
      alias: "Clause marker",
      tag: "clause-marker",
    });
    expect(sdt.content).toEqual([
      { type: "bookmarkStart", id: 9, name: "controlledMarker" },
    ]);
  });

  test("reads inline date-SDT format from <w:dateFormat>, not <w:date w:fullDate>", () => {
    // Regression: parseSdtProperties used to read w:date@w:fullDate as the
    // format, but w:fullDate is the bound *value*; the display format lives
    // in the child <w:dateFormat w:val="..."/>. Picked up from upstream
    // eigenpal/docx-editor#661.
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:sdt>
          <w:sdtPr>
            <w:tag w:val="effective-date"/>
            <w:date w:fullDate="2026-06-02T00:00:00Z">
              <w:dateFormat w:val="d MMMM yyyy"/>
              <w:lid w:val="en-GB"/>
            </w:date>
          </w:sdtPr>
          <w:sdtContent><w:r><w:t>2 June 2026</w:t></w:r></w:sdtContent>
        </w:sdt>
      </w:p>
    `);

    const sdt = paragraph.content.at(0);
    if (!sdt || sdt.type !== "inlineSdt") {
      throw new Error("expected inline SDT");
    }
    expect(sdt.properties).toMatchObject({
      sdtType: "date",
      tag: "effective-date",
      dateFormat: "d MMMM yyyy",
    });
  });

  test("preserves point comment references from runs", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:t>Commented text</w:t></w:r>
        <w:r>
          <w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>
          <w:commentReference w:id="42"/>
        </w:r>
      </w:p>
    `);

    expect(paragraph.content.at(0)?.type).toBe("run");
    expect(paragraph.content.at(1)).toEqual({
      type: "commentReference",
      id: 42,
    });
  });

  test("keeps a bookmark boundary owned by its tracked-change wrapper", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:bookmarkStart w:id="5" w:name="deletedRange"/>
        <w:del w:id="7" w:author="Reviewer">
          <w:r><w:delText>removed</w:delText></w:r>
          <w:bookmarkEnd w:id="5"/>
        </w:del>
      </w:p>
    `);

    expect(paragraph.content.map((content) => content.type)).toEqual([
      "bookmarkStart",
      "deletion",
    ]);
    const deletion = paragraph.content.at(1);
    expect(deletion?.type).toBe("deletion");
    if (deletion?.type !== "deletion") {
      return;
    }
    expect(deletion.content.at(-1)).toEqual({ type: "bookmarkEnd", id: 5 });
  });

  test("folds an out-of-range id on an inline w:ins into the int32 range (eigenpal #1093)", () => {
    const OUT_OF_RANGE = "2147483654"; // MAX_REVISION_ID + 7
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:ins w:id="${OUT_OF_RANGE}" w:author="A">
          <w:r><w:t>added</w:t></w:r>
        </w:ins>
      </w:p>
    `);

    const insertion = paragraph.content.find((c) => c.type === "insertion");
    expect(insertion?.type).toBe("insertion");
    if (!insertion || insertion.type !== "insertion") {
      return;
    }
    expect(insertion.info.id).toBeLessThanOrEqual(2_147_483_647);
    expect(insertion.info.id).toBeGreaterThanOrEqual(0);
  });

  test("folds an out-of-range id on a paragraph-mark w:ins (pPrMark)", () => {
    const OUT_OF_RANGE = "2147483654";
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr><w:rPr><w:ins w:id="${OUT_OF_RANGE}" w:author="A"/></w:rPr></w:pPr>
        <w:r><w:t>text</w:t></w:r>
      </w:p>
    `);

    expect(paragraph.pPrMark).toBeDefined();
    expect(paragraph.pPrMark?.info.id).toBeLessThanOrEqual(2_147_483_647);
    expect(paragraph.pPrMark?.info.id).toBeGreaterThanOrEqual(0);
  });
});

describe("parseParagraph whitespace normalization", () => {
  test("normalizes whitespace-sensitive text to a save/reopen fixed point", () => {
    const parsed = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r>
          <w:t> leading</w:t>
          <w:t>trailing </w:t>
          <w:t>two  spaces</w:t>
        </w:r>
      </w:p>
    `);

    const run = parsed.content.at(0);
    expect(run?.type).toBe("run");
    if (!run || run.type !== "run") {
      return;
    }
    expect(run.content).toEqual([
      { type: "text", text: " leading" },
      { type: "text", text: "trailing " },
      { type: "text", text: "two  spaces" },
    ]);
    // The serializer re-derives `xml:space` from the text, so the attribute
    // comes back on exactly the three texts that need it.
    expect(
      serializeParagraph(parsed).match(/xml:space="preserve"/gu),
    ).toHaveLength(3);

    const serialized = serializeParagraph(parsed);
    expect(parseParagraphXml(serialized)).toEqual(parsed);
  });
});

describe("parseParagraph tab leader normalization", () => {
  test("normalizes the default leader to a save/reopen fixed point", () => {
    const parsed = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:tabs>
            <w:tab w:val="left" w:pos="720" w:leader="none"/>
            <w:tab w:val="right" w:pos="1440" w:leader="dot"/>
          </w:tabs>
        </w:pPr>
        <w:r><w:t>text</w:t></w:r>
      </w:p>
    `);

    expect(parsed.formatting?.tabs).toEqual([
      { position: 720, alignment: "left" },
      { position: 1440, alignment: "right", leader: "dot" },
    ]);

    const serialized = serializeParagraph(parsed);
    expect(parseParagraphXml(serialized)).toEqual(parsed);
  });
});

describe("parseParagraph empty-run normalization", () => {
  test("ignores syntactically empty runs before consolidating adjacent text", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:t>A</w:t></w:r>
        <w:r/>
        <w:r><w:rPr/></w:r>
        <w:r><w:t>B</w:t></w:r>
      </w:p>
    `);

    expect(paragraph.content).toHaveLength(1);
    expect(getParagraphText(paragraph)).toBe("AB");
  });

  test("keeps an unmodelled run payload as a consolidation boundary", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:t>A</w:t></w:r>
        <w:r><w:yearLong/></w:r>
        <w:r><w:t>B</w:t></w:r>
      </w:p>
    `);

    // Three runs, not two: the middle one now holds the `w:yearLong` as a
    // preserved capture rather than parsing to nothing, so it is a boundary
    // the model itself states instead of one only the source element knows.
    expect(paragraph.content).toHaveLength(3);
    expect(paragraph.content.at(1)).toEqual({
      type: "run",
      content: [{ type: "preservedXml", xml: "<w:yearLong/>", text: "" }],
    });
    expect(getParagraphText(paragraph)).toBe("AB");
  });

  test("preserves positional tab semantics across XML serialization", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:t>Section</w:t></w:r>
        <w:r>
          <w:ptab w:relativeTo="margin" w:alignment="right" w:leader="dot"/>
        </w:r>
        <w:r><w:t>A.1</w:t></w:r>
      </w:p>
    `);

    expect(paragraph.content).toHaveLength(3);
    expect(paragraph.content.at(1)).toEqual({
      type: "run",
      content: [
        {
          type: "tab",
          positional: {
            relativeTo: "margin",
            alignment: "right",
            leader: "dot",
          },
        },
      ],
    });

    const serialized = serializeParagraph(paragraph);
    expect(serialized).toContain(
      '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="dot"/>',
    );
    expect(parseParagraphXml(serialized)).toEqual(paragraph);
  });

  test("normalizes empty runs inside a sole hyperlink", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:hyperlink w:anchor="_Toc1">
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText> PAGEREF _Toc1 \\h </w:instrText></w:r>
          <w:r><w:rPr/></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>7</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:hyperlink>
      </w:p>
    `);

    const hyperlink = paragraph.content.at(0);
    expect(hyperlink?.type).toBe("hyperlink");
    if (!hyperlink || hyperlink.type !== "hyperlink") {
      return;
    }

    // The link holds the page number field whole.
    const field = hyperlink.children.at(0);
    expect(hyperlink.children).toHaveLength(1);
    expect(field?.type).toBe("complexField");
    if (field?.type !== "complexField") return;
    expect(
      [...field.fieldCode, ...field.fieldResult].some(
        (run) => run.content.length === 0,
      ),
    ).toBe(false);

    // Read back in the namespace the part's root declares, as a package does.
    const serialized = serializeParagraph(paragraph).replace(
      /^<w:p\b/u,
      '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
    );
    expect(parseParagraphXml(serialized)).toEqual(paragraph);
  });
});

describe("parseParagraph rendered page break markers", () => {
  test("marks a paragraph when Word rendered-page-break appears before visible text", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:proofErr w:type="spellStart"/>
        <w:r>
          <w:lastRenderedPageBreak/>
          <w:t>Moved to next page</w:t>
        </w:r>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBe(true);
  });

  test("does not treat a hard page break as a cached rendered-page hint", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r>
          <w:br w:type="page"/>
          <w:t>After hard break</w:t>
        </w:r>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBeUndefined();
  });

  test("keeps a real rendered-page hint after a hard-break paragraph", () => {
    const hardBreak = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:br w:type="page"/></w:r>
      </w:p>
    `);
    const cachedNextPage = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:lastRenderedPageBreak/><w:t>Next page</w:t></w:r>
      </w:p>
    `);

    expect(hardBreak.renderedPageBreakBefore).toBeUndefined();
    expect(cachedNextPage.renderedPageBreakBefore).toBe(true);
  });

  test("keeps a real rendered-page hint that precedes a hard break", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:lastRenderedPageBreak/><w:br w:type="page"/></w:r>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBe(true);
  });

  test("does not mark a paragraph when rendered page break follows visible text", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r>
          <w:t>Previous page text</w:t>
          <w:lastRenderedPageBreak/>
        </w:r>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBeUndefined();
    expect(paragraph.content.at(0)).toMatchObject({
      type: "run",
      content: [
        { type: "text", text: "Previous page text" },
        { type: "renderedPageBreak" },
      ],
    });
  });

  test("lastRenderedPageBreak inside a hyperlink wrapper is honored", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:hyperlink>
          <w:r><w:lastRenderedPageBreak/><w:t>Hyper</w:t></w:r>
        </w:hyperlink>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBe(true);
  });

  test("treats alternate drawing content after a rendered-page marker as visible", () => {
    const paragraph = parseParagraphXml(`
      <w:p
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      >
        <w:r>
          <w:lastRenderedPageBreak/>
          <mc:AlternateContent>
            <mc:Choice Requires="wpg"><w:drawing/></mc:Choice>
            <mc:Fallback><w:pict/></mc:Fallback>
          </mc:AlternateContent>
        </w:r>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBe(true);
  });

  test("skips smart-tag metadata while finding a leading rendered-page marker", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:smartTag>
          <w:smartTagPr><w:attr w:name="kind" w:val="example"/></w:smartTagPr>
          <w:r><w:lastRenderedPageBreak/><w:t>Tagged text</w:t></w:r>
        </w:smartTag>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBe(true);
  });

  test("skips content-control metadata while finding a leading rendered-page marker", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:sdt>
          <w:sdtPr><w:tag w:val="example"/></w:sdtPr>
          <w:sdtEndPr><w:rPr><w:b/></w:rPr></w:sdtEndPr>
          <w:sdtContent>
            <w:r><w:lastRenderedPageBreak/><w:t>Controlled text</w:t></w:r>
          </w:sdtContent>
        </w:sdt>
      </w:p>
    `);

    expect(paragraph.renderedPageBreakBefore).toBe(true);
  });
});

describe("parseParagraph spacing explicit flags", () => {
  test("inline w:before is flagged", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr><w:spacing w:before="200"/></w:pPr>
      </w:p>
    `);

    expect(paragraph.formatting?.spacingExplicit).toEqual({ before: true });
  });

  test("inline w:after only is flagged", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr><w:spacing w:after="100"/></w:pPr>
      </w:p>
    `);

    expect(paragraph.formatting?.spacingExplicit).toEqual({ after: true });
  });

  test("paragraph without inline w:spacing has no explicit flags", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr><w:pStyle w:val="Normal"/></w:pPr>
      </w:p>
    `);

    expect(paragraph.formatting?.spacingExplicit).toBeUndefined();
  });
});

// Mirror of upstream eigenpal/docx-editor PR #482 parser tests
// (see commit 29f95751d). OOXML allows simple/complex fields, nested
// SDTs, and math equations directly inside `<w:sdtContent>`. The folio
// fork previously split these out as siblings of the SDT wrapper, so
// docProps-bound title fields (and similar template content) lost their
// wrapper on parse.
describe("parseParagraph SDT content preservation", () => {
  test("keeps tracked run changes inside an inline SDT", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:sdt>
          <w:sdtPr><w:alias w:val="reviewed-control"/></w:sdtPr>
          <w:sdtContent>
            <w:ins w:id="1" w:author="Reviewer"><w:r><w:t>added</w:t></w:r></w:ins>
            <w:del w:id="2" w:author="Reviewer"><w:r><w:delText>removed</w:delText></w:r></w:del>
          </w:sdtContent>
        </w:sdt>
      </w:p>
    `);

    expect(paragraph.content).toHaveLength(1);
    const sdt = paragraph.content.at(0);
    expect(sdt?.type).toBe("inlineSdt");
    if (sdt?.type !== "inlineSdt") {
      return;
    }
    expect(sdt.content.map((content) => content.type)).toEqual([
      "insertion",
      "deletion",
    ]);
  });

  test("keeps a simple field that lives inside an inline SDT", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:sdt>
          <w:sdtPr><w:alias w:val="title-control"/></w:sdtPr>
          <w:sdtContent>
            <w:fldSimple w:instr="TITLE">
              <w:r><w:t>Cached title</w:t></w:r>
            </w:fldSimple>
          </w:sdtContent>
        </w:sdt>
      </w:p>
    `);

    expect(paragraph.content).toHaveLength(1);
    const sdt = itemAt(paragraph.content, 0);
    expect(sdt.type).toBe("inlineSdt");
    if (sdt.type !== "inlineSdt") {
      return;
    }
    expect(sdt.content).toHaveLength(1);
    expect(itemAt(sdt.content, 0).type).toBe("simpleField");
  });

  test("keeps a complex field that lives inside an inline SDT", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:sdt>
          <w:sdtPr><w:alias w:val="page-ref"/></w:sdtPr>
          <w:sdtContent>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText> PAGE </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>3</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:sdtContent>
        </w:sdt>
      </w:p>
    `);

    expect(paragraph.content).toHaveLength(1);
    const sdt = itemAt(paragraph.content, 0);
    expect(sdt.type).toBe("inlineSdt");
    if (sdt.type !== "inlineSdt") {
      return;
    }
    expect(sdt.content).toHaveLength(1);
    expect(itemAt(sdt.content, 0).type).toBe("complexField");
  });

  test("keeps a nested inline SDT inside an inline SDT", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:sdt>
          <w:sdtPr><w:alias w:val="outer"/></w:sdtPr>
          <w:sdtContent>
            <w:sdt>
              <w:sdtPr><w:alias w:val="inner"/></w:sdtPr>
              <w:sdtContent>
                <w:r><w:t>Nested text</w:t></w:r>
              </w:sdtContent>
            </w:sdt>
          </w:sdtContent>
        </w:sdt>
      </w:p>
    `);

    const outer = itemAt(paragraph.content, 0);
    expect(outer.type).toBe("inlineSdt");
    if (outer.type !== "inlineSdt") {
      return;
    }
    expect(outer.content).toHaveLength(1);
    expect(itemAt(outer.content, 0).type).toBe("inlineSdt");
  });
});

describe("parseParagraph complex field formatting (#909)", () => {
  test("captures the field run's w:rPr when there is no separate result run", () => {
    // Footer pattern: begin / instrText / separate / end all in a single run
    // carrying the w:rPr, with no separate result run. The formatting must
    // survive on the ComplexField so the rendered PAGE number keeps the
    // footer's size and color instead of falling back to the default.
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r>
          <w:rPr><w:color w:val="595959"/><w:sz w:val="14"/><w:szCs w:val="14"/></w:rPr>
          <w:fldChar w:fldCharType="begin"/>
          <w:instrText xml:space="preserve"> PAGE </w:instrText>
          <w:fldChar w:fldCharType="separate"/>
          <w:fldChar w:fldCharType="end"/>
        </w:r>
      </w:p>
    `);

    const field = paragraph.content.find((c) => c.type === "complexField");
    expect(field?.type).toBe("complexField");
    if (!field) {
      return;
    }
    expect(field.fieldResult).toHaveLength(0);
    expect(field.formatting?.color).toEqual({ rgb: "595959" });
    // raw w:sz is in half-points (14 half-points = 7pt).
    expect(field.formatting?.fontSize).toBe(14);
  });

  test("captures a later run's formatting when the begin run's w:rPr is empty", () => {
    // The begin run carries an empty <w:rPr/>; the size/colour lives on the
    // result run. The empty object must not block capturing the later run.
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r>
          <w:rPr/>
          <w:fldChar w:fldCharType="begin"/>
          <w:instrText xml:space="preserve"> PAGE </w:instrText>
          <w:fldChar w:fldCharType="separate"/>
        </w:r>
        <w:r>
          <w:rPr><w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr>
          <w:t>1</w:t>
        </w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    `);

    const field = paragraph.content.find((c) => c.type === "complexField");
    expect(field?.type).toBe("complexField");
    if (!field) {
      return;
    }
    expect(field.formatting?.color).toEqual({ rgb: "FF0000" });
    expect(field.formatting?.fontSize).toBe(28);
  });
});

describe("parseParagraph legacy form checkboxes", () => {
  test.each([
    {
      name: "unchecked default",
      properties: '<w:sizeAuto/><w:default w:val="0"/>',
      expected: "☐",
      expectedFontSize: 20,
    },
    {
      name: "checked default",
      properties: '<w:sizeAuto/><w:default w:val="1"/>',
      expected: "☒",
      expectedFontSize: 20,
    },
    {
      name: "checked current state",
      properties: '<w:sizeAuto/><w:default w:val="0"/><w:checked/>',
      expected: "☒",
      expectedFontSize: 20,
    },
    {
      name: "unchecked current state",
      properties: '<w:sizeAuto/><w:default w:val="1"/><w:checked w:val="0"/>',
      expected: "☐",
      expectedFontSize: 20,
    },
    {
      name: "explicit checkbox size",
      properties: '<w:size w:val="24"/><w:default w:val="0"/>',
      expected: "☐",
      expectedFontSize: 24,
    },
  ])(
    "synthesizes the $name as a display fallback, not authored content, when the field has no cached result",
    ({ properties, expected, expectedFontSize }) => {
      const paragraph = parseParagraphXml(`
        <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:r>
            <w:rPr><w:sz w:val="20"/></w:rPr>
            <w:fldChar w:fldCharType="begin">
              <w:ffData><w:checkBox>${properties}</w:checkBox></w:ffData>
            </w:fldChar>
          </w:r>
          <w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
      `);

      const field = paragraph.content.find(
        (content) => content.type === "complexField",
      );
      expect(field?.type).toBe("complexField");
      if (field?.type !== "complexField") {
        return;
      }
      // The glyph is modeled for display (the editor still needs something to
      // paint) but flagged as a fallback the source never authored.
      expect(field.fieldResult).toEqual([
        {
          type: "run",
          formatting: { fontSize: expectedFontSize },
          content: [{ type: "text", text: expected }],
        },
      ]);
      expect(field.fieldResultIsFallback).toBe(true);
      // A no-edit save must not invent a result run the source never had: no
      // glyph text, and no `w:rPr` leaked onto the structural runs from it.
      const serialized = serializeParagraph(paragraph);
      expect(serialized).not.toContain(`<w:t>${expected}</w:t>`);
      expect(serialized).toContain(
        `<w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:fldChar w:fldCharType="end"/>`,
      );
    },
  );

  test("ignores checkbox metadata on a different field instruction", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r>
          <w:fldChar w:fldCharType="begin">
            <w:ffData><w:checkBox><w:checked/></w:checkBox></w:ffData>
          </w:fldChar>
        </w:r>
        <w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    `);

    const field = paragraph.content.find(
      (content) => content.type === "complexField",
    );
    expect(field?.type).toBe("complexField");
    if (field?.type !== "complexField") {
      return;
    }
    expect(field.fieldResult).toEqual([]);
  });
});

describe("parseParagraph smartTag wrapper", () => {
  test("recurses into w:smartTag instead of dropping wrapped runs", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="City">
          <w:r><w:t>SMARTTAG-CITY</w:t></w:r>
        </w:smartTag>
        <w:r><w:t xml:space="preserve">, STATE</w:t></w:r>
      </w:p>
    `);

    const text = getParagraphText(paragraph);
    expect(text).toContain("SMARTTAG-CITY");
    expect(text).toContain(", STATE");
  });
});

describe("parseParagraph native frame geometry", () => {
  test("captures frame size, offsets, anchors, and wrap spacing", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:framePr w:dropCap="none" w:lines="2" w:w="3600" w:h="1440" w:hSpace="144" w:vSpace="72"
            w:hAnchor="page" w:vAnchor="text" w:x="720" w:y="144" w:wrap="around"/>
        </w:pPr>
        <w:r><w:t>Framed text</w:t></w:r>
      </w:p>
    `);

    expect(paragraph.formatting?.frame).toEqual({
      dropCap: "none",
      lines: 2,
      width: 3600,
      height: 1440,
      hSpace: 144,
      vSpace: 72,
      hAnchor: "page",
      vAnchor: "text",
      x: 720,
      y: 144,
      wrap: "around",
    });
  });
});

describe("complex field begin flags", () => {
  test("keeps w:dirty and w:fldLock from the begin fldChar and re-serialises them", () => {
    const paragraph = parseParagraphXml(`
      <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:fldChar w:fldCharType="begin" w:dirty="true" w:fldLock="true"/></w:r>
        <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>placeholder</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    `);

    const field = paragraph.content[0];
    expect(field?.type).toBe("complexField");
    if (field?.type !== "complexField") {
      return;
    }
    expect(field.dirty).toBe(true);
    expect(field.fldLock).toBe(true);

    const xml = serializeParagraph(paragraph);
    expect(xml).toContain('w:fldCharType="begin" w:fldLock="1" w:dirty="1"');
  });
});

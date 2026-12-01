import { describe, expect, test } from "bun:test";

import type { Paragraph, Run } from "../types/document";
import { parseDocumentBody } from "./documentParser";
import { parseNumbering } from "./numberingParser";
import { serializeDocumentBody } from "./serializer/documentSerializer";
import { getDocumentText } from "./storyPlainText";

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const numberingXml = `${XML_DECLARATION}
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="lowerLetter"/>
      <w:lvlText w:val="%1"/>
    </w:lvl>
    <w:lvl w:ilvl="1">
      <w:start w:val="1"/>
      <w:numFmt w:val="lowerLetter"/>
      <w:lvlText w:val="%1.%2"/>
    </w:lvl>
    <w:lvl w:ilvl="2">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:isLgl/>
      <w:lvlText w:val="%1.%2.%3"/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="9">
    <w:abstractNumId w:val="1"/>
  </w:num>
  <w:num w:numId="10">
    <w:abstractNumId w:val="1"/>
  </w:num>
</w:numbering>`;

const repeatedPlaceholderNumberingXml = `${XML_DECLARATION}
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="2">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="lowerLetter"/>
      <w:lvlText w:val="%1.%1"/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="11">
    <w:abstractNumId w:val="2"/>
  </w:num>
</w:numbering>`;

const numberedParagraphXml = (
  paraId: string,
  ilvl: number,
  text: string,
  numId = 9,
) =>
  `<w:p w14:paraId="${paraId}"><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

const textBoxDrawingContentXml = (
  content: string,
  bodyProperties = "<wps:bodyPr/>",
) => `
  <w:drawing>
    <wp:inline>
      <wp:extent cx="914400" cy="457200"/>
      <wp:docPr id="11" name="Text Box 11"/>
      <a:graphic>
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp>
            <wps:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </wps:spPr>
            <wps:txbx>
              <w:txbxContent>
                ${content}
              </w:txbxContent>
            </wps:txbx>
            ${bodyProperties}
          </wps:wsp>
        </a:graphicData>
      </a:graphic>
    </wp:inline>
  </w:drawing>`;

const textBoxDrawingXml = (text: string, bodyProperties = "<wps:bodyPr/>") =>
  textBoxDrawingContentXml(
    `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`,
    bodyProperties,
  );

describe("parseDocumentBody section ordering", () => {
  test("canonicalizes a leading body sectPr without reversing effective section formats", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
    <w:p><w:r><w:t>First section</w:t></w:r></w:p>
    <w:p>
      <w:pPr><w:sectPr/></w:pPr>
      <w:r><w:t>Section break</w:t></w:r>
    </w:p>
    <w:p><w:r><w:t>Second section</w:t></w:r></w:p>
  </w:body>
</w:document>`);

    const sectionBreak = body.content.at(1);
    expect(sectionBreak?.type).toBe("paragraph");
    if (sectionBreak?.type !== "paragraph") {
      throw new Error("expected the second block to be a paragraph");
    }
    expect(sectionBreak.sectionProperties).toMatchObject({
      pageWidth: 11_906,
      pageHeight: 16_838,
    });
    expect(body.finalSectionProperties?.pageWidth).toBeUndefined();
    expect(body.finalSectionProperties?.pageHeight).toBeUndefined();

    const serialized = serializeDocumentBody(body);
    expect(serialized.indexOf('w:w="11906"')).toBeLessThan(
      serialized.lastIndexOf("<w:sectPr/>"),
    );
  });
});

describe("parseDocumentBody generic AlternateContent", () => {
  test("normalizes the selected run and block branches without duplicating fallback text", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <w:body>
    <w:p><w:r><mc:AlternateContent>
      <mc:Choice Requires="w14"><w:t>Selected run</w:t></mc:Choice>
      <mc:Fallback><w:t>Fallback run</w:t></mc:Fallback>
    </mc:AlternateContent></w:r></w:p>
    <w:p><mc:AlternateContent>
      <mc:Choice Requires="w14"><w:r><w:t>Selected paragraph</w:t></w:r></mc:Choice>
      <mc:Fallback><w:r><w:t>Fallback paragraph</w:t></w:r></mc:Fallback>
    </mc:AlternateContent></w:p>
    <mc:AlternateContent>
      <mc:Choice Requires="w14"><w:p><w:r><w:t>Selected block</w:t></w:r></w:p></mc:Choice>
      <mc:Fallback><w:p><w:r><w:t>Fallback block</w:t></w:r></w:p></mc:Fallback>
    </mc:AlternateContent>
    <w:tbl><w:tr><w:tc><mc:AlternateContent>
      <mc:Choice Requires="w14"><w:p><w:r><w:t>Selected cell</w:t></w:r></w:p></mc:Choice>
      <mc:Fallback><w:p><w:r><w:t>Fallback cell</w:t></w:r></w:p></mc:Fallback>
    </mc:AlternateContent></w:tc></w:tr></w:tbl>
  </w:body>
</w:document>`);

    expect(getDocumentText(body)).toBe(
      "Selected run\nSelected paragraph\nSelected block\nSelected cell",
    );

    const reopened = parseDocumentBody(`${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${serializeDocumentBody(body)}</w:body>
</w:document>`);
    expect(getDocumentText(reopened)).toBe(
      "Selected run\nSelected paragraph\nSelected block\nSelected cell",
    );
  });
});

describe("parseDocumentBody list numbering", () => {
  test("renders legal multilevel numbering with decimal parent counters", () => {
    const numbering = parseNumbering(numberingXml);
    const paragraphs: string[] = [];

    for (let index = 1; index <= 7; index += 1) {
      paragraphs.push(numberedParagraphXml(`L0${index}`, 0, `Level ${index}`));
    }
    for (let index = 1; index <= 5; index += 1) {
      paragraphs.push(
        numberedParagraphXml(`L1${index}`, 1, `Level 7.${index}`),
      );
    }
    paragraphs.push(numberedParagraphXml("L201", 2, "Level 7.5.1"));

    const body = parseDocumentBody(
      `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>${paragraphs.join("")}</w:body>
</w:document>`,
      null,
      null,
      numbering,
    );
    const listParagraphs = body.content.filter(
      (block): block is Paragraph => block.type === "paragraph",
    );

    expect(listParagraphs.at(-1)?.listRendering?.marker).toBe("7.5.1");
    expect(listParagraphs.at(-1)?.listRendering?.levelNumFmts).toEqual([
      "decimal",
      "decimal",
      "decimal",
    ]);
  });

  test("carries parent counters across concrete numIds that share an abstract numbering definition", () => {
    const numbering = parseNumbering(numberingXml);
    const paragraphs: string[] = [];

    for (let index = 1; index <= 7; index += 1) {
      paragraphs.push(numberedParagraphXml(`L0${index}`, 0, `Level ${index}`));
    }
    for (let index = 1; index <= 5; index += 1) {
      paragraphs.push(
        numberedParagraphXml(`L1${index}`, 1, `Level 7.${index}`),
      );
    }
    paragraphs.push(numberedParagraphXml("L201", 2, "Level 7.5.1", 10));

    const body = parseDocumentBody(
      `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>${paragraphs.join("")}</w:body>
</w:document>`,
      null,
      null,
      numbering,
    );
    const listParagraphs = body.content.filter(
      (block): block is Paragraph => block.type === "paragraph",
    );

    expect(listParagraphs.at(-1)?.listRendering?.marker).toBe("7.5.1");
  });

  test("renders repeated placeholders and repeated-letter counters after z", () => {
    const numbering = parseNumbering(repeatedPlaceholderNumberingXml);
    const paragraphs = Array.from({ length: 28 }, (_unused, index) =>
      numberedParagraphXml(
        `R${String(index + 1).padStart(2, "0")}`,
        0,
        `Item ${index + 1}`,
        11,
      ),
    );

    const body = parseDocumentBody(
      `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>${paragraphs.join("")}</w:body>
</w:document>`,
      null,
      null,
      numbering,
    );
    const listParagraphs = body.content.filter(
      (block): block is Paragraph => block.type === "paragraph",
    );

    expect(listParagraphs.at(0)?.listRendering?.marker).toBe("a.a");
    expect(listParagraphs.at(25)?.listRendering?.marker).toBe("z.z");
    expect(listParagraphs.at(26)?.listRendering?.marker).toBe("aa.aa");
    expect(listParagraphs.at(27)?.listRendering?.marker).toBe("bb.bb");
  });
});

describe("parseDocumentBody text box enrichment", () => {
  test("keeps tables in text boxes in source order", () => {
    const textBoxContent = `
      <w:p w14:paraId="7B810001"><w:r><w:t>Before table</w:t></w:r></w:p>
      <w:tbl>
        <w:tblPr/>
        <w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
        <w:tr><w:tc><w:tcPr/><w:p w14:paraId="7B810002"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr>
      </w:tbl>
      <w:p w14:paraId="7B810003"><w:r><w:t>After table</w:t></w:r></w:p>`;
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body><w:p><w:r>${textBoxDrawingContentXml(textBoxContent)}</w:r></w:p></w:body>
</w:document>`);

    const host = body.content.at(0);
    const run = host?.type === "paragraph" ? host.content.at(0) : undefined;
    const shape = run?.type === "run" ? run.content.at(0) : undefined;

    expect(shape?.type).toBe("shape");
    if (shape?.type !== "shape") {
      return;
    }
    expect(shape.shape.textBody?.content.map(({ type }) => type)).toEqual([
      "paragraph",
      "table",
      "paragraph",
    ]);
    const table = shape.shape.textBody?.content.at(1);
    expect(table?.type).toBe("table");
    if (table?.type !== "table") {
      return;
    }
    expect(table.rows.at(0)?.cells.at(0)?.content.at(0)).toMatchObject({
      type: "paragraph",
      paraId: "7B810002",
    });
  });

  test("keeps tables in legacy text boxes", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:v="urn:schemas-microsoft-com:vml">
  <w:body><w:p><w:r><w:pict>
    <v:shape style="width:2in;height:1in">
      <v:textbox><w:txbxContent>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Legacy cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
      </w:txbxContent></v:textbox>
    </v:shape>
  </w:pict></w:r></w:p></w:body>
</w:document>`);

    const host = body.content.at(0);
    const run = host?.type === "paragraph" ? host.content.at(0) : undefined;
    const shape = run?.type === "run" ? run.content.at(0) : undefined;

    expect(shape?.type).toBe("shape");
    if (shape?.type !== "shape") {
      return;
    }
    expect(shape.shape.textBody?.content.at(0)?.type).toBe("table");
  });

  test("keeps a text box in its source run before following boundaries", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p w14:paraId="TXB00001">
      <w:r><w:t>Before </w:t></w:r>
      <w:r><w:t>merged</w:t>${textBoxDrawingXml(
        "Inside text box",
        '<wps:bodyPr wrap="none"><a:spAutoFit/></wps:bodyPr>',
      )}</w:r>
      <w:bookmarkStart w:id="1" w:name="afterTextbox"/>
      <w:bookmarkEnd w:id="1"/>
      <w:r><w:t>After boundary</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`);

    const paragraph = body.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (!paragraph || paragraph.type !== "paragraph") {
      return;
    }

    const firstRun = paragraph.content.at(0);
    expect(firstRun?.type).toBe("run");
    if (!firstRun || firstRun.type !== "run") {
      return;
    }

    expect(firstRun.content.map((content) => content.type)).toEqual(["text"]);
    expect(firstRun.content.at(0)).toMatchObject({
      type: "text",
      text: "Before ",
    });

    const sourceRun = paragraph.content.at(1);
    expect(sourceRun?.type).toBe("run");
    if (!sourceRun || sourceRun.type !== "run") {
      return;
    }
    expect(sourceRun.content.map((content) => content.type)).toEqual([
      "text",
      "shape",
    ]);
    expect(sourceRun.content.at(0)).toMatchObject({
      type: "text",
      text: "merged",
    });

    const shapeContent = sourceRun.content.at(1);
    expect(shapeContent?.type).toBe("shape");
    if (!shapeContent || shapeContent.type !== "shape") {
      return;
    }
    expect(shapeContent.shape.shapeType).toBe("textBox");
    expect(shapeContent.shape.textBody?.content.at(0)?.type).toBe("paragraph");
    expect(shapeContent.shape.textBody?.autoFit).toBe("shape");
    expect(shapeContent.shape.textBody?.textWrap).toBe("none");

    const bookmarkStartIndex = paragraph.content.findIndex(
      (content) => content.type === "bookmarkStart",
    );
    expect(bookmarkStartIndex).toBeGreaterThan(0);

    let hasShapeAfterBoundary = false;
    for (const content of paragraph.content.slice(bookmarkStartIndex + 1)) {
      if (content.type !== "run") {
        continue;
      }
      hasShapeAfterBoundary ||= content.content.some(
        (runContent) => runContent.type === "shape",
      );
    }
    expect(hasShapeAfterBoundary).toBe(false);
  });

  test("preserves textbox-only runs between same-format text runs", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p w14:paraId="TXB00002">
      <w:r><w:t>Before</w:t></w:r>
      <w:r>${textBoxDrawingXml("Middle text box")}</w:r>
      <w:r><w:t>After</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`);

    const paragraph = body.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (!paragraph || paragraph.type !== "paragraph") {
      return;
    }

    expect(paragraph.content.map((content) => content.type)).toEqual([
      "run",
      "run",
      "run",
    ]);

    const middleRun = paragraph.content.at(1);
    expect(middleRun?.type).toBe("run");
    if (!middleRun || middleRun.type !== "run") {
      return;
    }
    expect(middleRun.content.at(0)?.type).toBe("shape");
  });

  test.each([
    ["ins", "insertion"],
    ["del", "deletion"],
    ["moveFrom", "moveFrom"],
    ["moveTo", "moveTo"],
  ] as const)(
    "enriches text boxes inside w:%s wrappers",
    (elementName, contentType) => {
      const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p w14:paraId="TXB00003">
      <w:${elementName} w:id="41" w:author="Reviewer" w:date="2026-07-15T12:00:00Z">
        <w:r>${textBoxDrawingXml("Tracked text box")}</w:r>
      </w:${elementName}>
    </w:p>
  </w:body>
</w:document>`);

      const paragraph = body.content.at(0);
      if (paragraph?.type !== "paragraph") {
        throw new Error("Expected paragraph");
      }
      const trackedChange = paragraph.content.at(0);
      expect(trackedChange?.type).toBe(contentType);
      if (
        trackedChange?.type !== "insertion" &&
        trackedChange?.type !== "deletion" &&
        trackedChange?.type !== "moveFrom" &&
        trackedChange?.type !== "moveTo"
      ) {
        throw new Error("Expected tracked change wrapper");
      }
      expect(trackedChange.info).toEqual({
        id: 41,
        author: "Reviewer",
        date: "2026-07-15T12:00:00Z",
      });

      const run = trackedChange.content.at(0);
      if (run?.type !== "run") {
        throw new Error("Expected tracked run");
      }
      const shape = run.content.at(0);
      if (shape?.type !== "shape") {
        throw new Error("Expected text-box shape");
      }
      expect(shape.shape.textBody?.content.at(0)).toMatchObject({
        type: "paragraph",
        content: [
          {
            type: "run",
            content: [{ type: "text", text: "Tracked text box" }],
          },
        ],
      });
    },
  );

  test("enriches text boxes across inline content-control segments", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p w14:paraId="TXB00004">
      <w:sdt>
        <w:sdtPr><w:alias w:val="Summary"/><w:tag w:val="summary"/><w:richText/></w:sdtPr>
        <w:sdtContent>
          <w:r><w:t>Before</w:t></w:r>
          <w:bookmarkStart w:id="7" w:name="inside-control"/>
          <w:r>${textBoxDrawingXml("Controlled text box")}</w:r>
          <w:bookmarkEnd w:id="7"/>
          <w:r><w:t>After</w:t></w:r>
        </w:sdtContent>
      </w:sdt>
    </w:p>
  </w:body>
</w:document>`);

    const paragraph = body.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    const controlledRuns = paragraph.content.flatMap((content) =>
      content.type === "inlineSdt"
        ? content.content.filter((item): item is Run => item.type === "run")
        : [],
    );
    const shapes = controlledRuns.flatMap((run) =>
      run.content.filter((content) => content.type === "shape"),
    );

    expect(shapes).toHaveLength(1);
    expect(shapes.at(0)?.shape.textBody?.content.at(0)).toMatchObject({
      type: "paragraph",
      content: [
        {
          type: "run",
          content: [{ type: "text", text: "Controlled text box" }],
        },
      ],
    });
  });

  test("preserves inline w:sdt elements whose w:sdtContent child is omitted", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:sdt>
        <w:sdtPr><w:id w:val="136"/></w:sdtPr>
        <w:sdtContent>
          <w:sdt>
            <w:sdtPr><w:id w:val="137"/></w:sdtPr>
          </w:sdt>
        </w:sdtContent>
      </w:sdt>
    </w:p>
  </w:body>
</w:document>`);

    const paragraph = body.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    const outer = paragraph.content.at(0);
    if (outer?.type !== "inlineSdt") {
      throw new Error("Expected outer inlineSdt");
    }
    expect(outer.properties.id).toBe(136);
    const inner = outer.content.at(0);
    if (inner?.type !== "inlineSdt") {
      throw new Error("Expected inner inlineSdt");
    }
    expect(inner.properties.id).toBe(137);
    expect(inner.content).toEqual([]);
  });

  // Regression: Word stores anchored wps:wsp text boxes inside an
  // <mc:AlternateContent> block — Choice Requires="wps" holds the modern
  // shape, Fallback holds a VML rendering. scanRunForTextBoxDrawings only
  // walked the direct children of <w:r>, so the <w:drawing> inside the
  // Choice branch never reached the text-box pipeline and the shape text
  // (e.g. "Organisation Chart" cards) was silently dropped (eigenpal #567).
  test("extracts text-box drawings wrapped in mc:AlternateContent", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <w:body>
    <w:p w14:paraId="ACTB0001">
      <w:r><w:t>Host text</w:t></w:r>
      <w:r>
        <mc:AlternateContent>
          <mc:Choice Requires="wps">${textBoxDrawingXml("Card title")}</mc:Choice>
          <mc:Fallback>
            <w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>VML fallback</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>
          </mc:Fallback>
        </mc:AlternateContent>
      </w:r>
    </w:p>
  </w:body>
</w:document>`);

    const paragraph = body.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }

    const shapes = paragraph.content
      .filter((c) => c.type === "run")
      .flatMap((r) => r.content.filter((c) => c.type === "shape"));

    expect(shapes).toHaveLength(1);
    const shape = shapes.at(0);
    if (!shape) {
      throw new Error("Expected shape");
    }
    expect(shape.shape.shapeType).toBe("textBox");
    const innerPara = shape.shape.textBody?.content.at(0);
    if (innerPara?.type !== "paragraph") {
      throw new Error("Expected text-box inner paragraph");
    }
    const innerRun = innerPara.content.at(0);
    if (innerRun?.type !== "run") {
      throw new Error("Expected text-box inner run");
    }
    const innerText = innerRun.content.at(0);
    if (innerText?.type !== "text") {
      throw new Error("Expected text-box inner text");
    }
    expect(innerText.text).toBe("Card title");
  });

  // Regression: with multiple AlternateContent-only <w:r> elements followed by
  // a text run, the strict `parsedIndex < paragraph.content.length` check used
  // to drop shapes past the first (consolidateParagraphContent collapses
  // shape-only <w:r> into the surrounding parsed runs). All shapes must
  // survive — anchored boxes are off-flow, the owning run matters less than
  // keeping them in the model so downstream positioning has something to
  // position.
  test("preserves multiple AlternateContent-only runs in the same paragraph", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <w:body>
    <w:p w14:paraId="ACTB0002">
      <w:r><mc:AlternateContent><mc:Choice Requires="wps">${textBoxDrawingXml("Card 1")}</mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>
      <w:r><mc:AlternateContent><mc:Choice Requires="wps">${textBoxDrawingXml("Card 2")}</mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>
      <w:r><mc:AlternateContent><mc:Choice Requires="wps">${textBoxDrawingXml("Card 3")}</mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>
      <w:r><w:t>Trailing text</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`);

    const paragraph = body.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }

    const cardTitles = paragraph.content
      .filter((c) => c.type === "run")
      .flatMap((r) => r.content.filter((c) => c.type === "shape"))
      .map((shape) => {
        const inner = shape.shape.textBody?.content.at(0);
        if (inner?.type !== "paragraph") {
          return null;
        }
        const run = inner.content.at(0);
        if (run?.type !== "run") {
          return null;
        }
        const text = run.content.at(0);
        return text?.type === "text" ? text.text : null;
      });

    expect(cardTitles).toEqual(["Card 1", "Card 2", "Card 3"]);
  });
});

describe("parseDocumentBody bookmark placement", () => {
  test("a body-level bookmark marker stays a block of its own, between the same two", () => {
    const body = parseDocumentBody(`${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:bookmarkStart w:id="1" w:name="beforeFirst"/>
    <w:p>
      <w:r><w:t>First</w:t></w:r>
      <w:bookmarkStart w:id="2" w:name="afterParagraph"/>
    </w:p>
    <w:bookmarkEnd w:id="2"/>
    <w:p><w:r><w:t>Second</w:t></w:r></w:p>
    <w:bookmarkEnd w:id="1"/>
  </w:body>
</w:document>`);

    // Body order, unchanged: the range over both paragraphs still covers both,
    // and the one that closes between them still closes between them.
    expect(body.content.map((block) => block.type)).toEqual([
      "bookmarkStart",
      "paragraph",
      "bookmarkEnd",
      "paragraph",
      "bookmarkEnd",
    ]);
    expect(body.content.at(0)).toMatchObject({ type: "bookmarkStart", id: 1 });
    expect(body.content.at(2)).toMatchObject({ type: "bookmarkEnd", id: 2 });
    expect(body.content.at(-1)).toMatchObject({ type: "bookmarkEnd", id: 1 });

    // The marker the paragraph itself held is still the paragraph's.
    const firstParagraph = body.content.at(1);
    expect(firstParagraph?.type).toBe("paragraph");
    if (firstParagraph?.type !== "paragraph") {
      return;
    }
    expect(firstParagraph.content.at(-1)).toMatchObject({
      type: "bookmarkStart",
      id: 2,
    });
  });
});

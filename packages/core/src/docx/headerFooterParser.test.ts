import { describe, expect, test } from "bun:test";

import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, HeaderFooter, Paragraph } from "../types/document";
import { parseFooter, parseHeader } from "./headerFooterParser";
import { isCompositePict } from "./shapeAlternateContent";

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
].join(" ");

const textBoxDrawingXml = (text: string, anchor?: string): string => `
  <w:drawing>
    <wp:anchor distT="45720" distB="45720" distL="114300" distR="114300"
      simplePos="0" relativeHeight="251695104" behindDoc="0" locked="0"
      layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>
      <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
      <wp:extent cx="1390650" cy="278130"/>
      <wp:effectExtent l="0" t="0" r="0" b="0"/>
      <wp:wrapNone/>
      <wp:docPr id="1" name="Text Box 1"/>
      <wp:cNvGraphicFramePr/>
      <a:graphic>
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp>
            <wps:cNvSpPr txBox="1"/>
            <wps:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="1390650" cy="278130"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </wps:spPr>
            <wps:txbx>
              <w:txbxContent>
                <w:p><w:r><w:t>${text}</w:t></w:r></w:p>
              </w:txbxContent>
            </wps:txbx>
            <wps:bodyPr${anchor ? ` anchor="${anchor}"` : ""}/>
          </wps:wsp>
        </a:graphicData>
      </a:graphic>
    </wp:anchor>
  </w:drawing>`;

const textBoxRunXml = (
  text: string,
  alternateContent: boolean,
  anchor?: string,
): string => {
  const drawing = textBoxDrawingXml(text, anchor);

  if (!alternateContent) {
    return `<w:r>${drawing}</w:r>`;
  }

  return `
    <w:r>
      <mc:AlternateContent>
        <mc:Choice Requires="wps">${drawing}</mc:Choice>
        <mc:Fallback><w:pict/></mc:Fallback>
      </mc:AlternateContent>
    </w:r>`;
};

const headerFooterXml = (
  rootName: "hdr" | "ftr",
  text: string,
  alternateContent: boolean,
  anchor?: string,
): string => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <w:${rootName} ${NAMESPACES}>
    <w:p>${textBoxRunXml(text, alternateContent, anchor)}</w:p>
  </w:${rootName}>`;

const getShapeTexts = (headerFooter: HeaderFooter): string[] => {
  const texts: string[] = [];

  for (const block of headerFooter.content) {
    if (block.type !== "paragraph") {
      continue;
    }
    collectParagraphShapeTexts(block, texts);
  }

  return texts;
};

const collectParagraphShapeTexts = (paragraph: Paragraph, texts: string[]) => {
  for (const paragraphContent of paragraph.content) {
    if (paragraphContent.type !== "run") {
      continue;
    }

    for (const runContent of paragraphContent.content) {
      if (runContent.type !== "shape") {
        continue;
      }

      const firstBlock = runContent.shape.textBody?.content.at(0);
      if (firstBlock?.type !== "paragraph") {
        continue;
      }

      const firstRun = firstBlock.content.at(0);
      if (firstRun?.type !== "run") {
        continue;
      }

      const firstContent = firstRun.content.at(0);
      if (firstContent?.type === "text") {
        texts.push(firstContent.text);
      }
    }
  }
};

describe("header/footer text boxes", () => {
  test("parses AlternateContent-wrapped text boxes in headers", () => {
    const header = parseHeader(headerFooterXml("hdr", "Header Box", true));

    expect(getShapeTexts(header)).toEqual(["Header Box"]);
  });

  test("parses bare drawing text boxes in headers", () => {
    const header = parseHeader(
      headerFooterXml("hdr", "Bare Header Box", false),
    );

    expect(getShapeTexts(header)).toEqual(["Bare Header Box"]);
  });

  test("carries DrawingML text-box anchors through the layout pipeline", () => {
    const header = parseHeader(
      headerFooterXml("hdr", "Bottom Header Box", false, "b"),
    );
    const paragraph = header.content.at(0);
    const run =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
    if (shapeContent?.type !== "shape") {
      throw new Error("Expected anchored DrawingML text box");
    }
    expect(shapeContent.shape.textBody?.anchor).toBe("bottom");

    const document: Document = {
      package: { document: { content: header.content } },
    };
    expect(toFlowBlocks(toProseDoc(document)).at(0)).toMatchObject({
      kind: "textBox",
      verticalAlign: "bottom",
    });
  });

  test("parses AlternateContent-wrapped text boxes in footers", () => {
    const footer = parseFooter(headerFooterXml("ftr", "Footer Box", true));

    expect(getShapeTexts(footer)).toEqual(["Footer Box"]);
  });

  test("parses positioned VML text boxes in footers", () => {
    const footer = parseFooter(`
      <w:ftr ${NAMESPACES}>
        <w:p><w:r><w:pict>
          <v:shape id="footer-box" style="position:absolute;margin-left:72pt;margin-top:720pt;width:216pt;height:18pt;z-index:-1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" filled="f" stroked="f">
            <v:textbox inset="0,0,0,0">
              <w:txbxContent><w:p><w:r><w:t>Positioned footer</w:t></w:r></w:p></w:txbxContent>
            </v:textbox>
          </v:shape>
        </w:pict></w:r></w:p>
      </w:ftr>`);

    expect(getShapeTexts(footer)).toEqual(["Positioned footer"]);
    const paragraph = footer.content.at(0);
    const run =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
    if (shapeContent?.type !== "shape") {
      throw new Error("Expected positioned text box");
    }
    expect(shapeContent.shape).toMatchObject({
      id: "footer-box",
      shapeType: "textBox",
      size: { width: 2_743_200, height: 228_600 },
      position: {
        horizontal: { relativeTo: "page", posOffset: 914_400 },
        vertical: { relativeTo: "page", posOffset: 9_144_000 },
      },
      wrap: { type: "behind" },
      fill: { type: "none" },
      textBody: { margins: { left: 0, top: 0, right: 0, bottom: 0 } },
    });
  });

  test("retains an explicit VML text-box stroke", () => {
    const footer = parseFooter(`
      <w:ftr ${NAMESPACES}>
        <w:p><w:r><w:pict>
          <v:shape style="width:216pt;height:18pt" stroked="t" strokecolor="#112233" strokeweight="2pt">
            <v:textbox><w:txbxContent><w:p><w:r><w:t>Outlined</w:t></w:r></w:p></w:txbxContent></v:textbox>
          </v:shape>
        </w:pict></w:r></w:p>
      </w:ftr>`);
    const paragraph = footer.content.at(0);
    const run =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
    if (shapeContent?.type !== "shape") {
      throw new Error("Expected a VML text box");
    }

    expect(shapeContent.shape.outline).toEqual({
      color: { rgb: "112233" },
      width: 25_400,
      join: "miter",
    });
  });

  test.each(["f", "false", "0"])(
    "omits a VML text-box stroke when stroked is %s",
    (stroked) => {
      const footer = parseFooter(`
        <w:ftr ${NAMESPACES}>
          <w:p><w:r><w:pict>
            <v:shape style="width:216pt;height:18pt" stroked="${stroked}" strokecolor="#112233" strokeweight="2pt">
              <v:textbox><w:txbxContent><w:p><w:r><w:t>Unoutlined</w:t></w:r></w:p></w:txbxContent></v:textbox>
            </v:shape>
          </w:pict></w:r></w:p>
        </w:ftr>`);
      const paragraph = footer.content.at(0);
      const run =
        paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
      const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
      if (shapeContent?.type !== "shape") {
        throw new Error("Expected a VML text box");
      }

      expect(shapeContent.shape.outline).toBeUndefined();
    },
  );

  test("keeps a VML text box with a negative stroke width as written", () => {
    const footer = parseFooter(`
      <w:ftr ${NAMESPACES}>
        <w:p><w:r><w:pict>
          <v:shape style="width:216pt;height:18pt" stroked="t" strokecolor="#112233" strokeweight="-2pt">
            <v:textbox><w:txbxContent><w:p><w:r><w:t>Zero width</w:t></w:r></w:p></w:txbxContent></v:textbox>
          </v:shape>
        </w:pict></w:r></w:p>
      </w:ftr>`);
    const paragraph = footer.content.at(0);
    const run =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
    if (shapeContent?.type !== "shape") {
      throw new Error("Expected a VML text box");
    }

    expect(shapeContent.shape.outline).toBeUndefined();
    expect(isCompositePict(shapeContent)).toBe(true);
  });

  test("applies authored and default values in sparse VML text-box insets", () => {
    const footer = parseFooter(`
      <w:ftr ${NAMESPACES}>
        <w:p><w:r><w:pict>
          <v:shape id="sparse-inset" style="position:absolute;width:216pt;height:18pt" filled="f" stroked="f">
            <v:textbox inset="20pt,0,,0" style="v-text-anchor:bottom">
              <w:txbxContent><w:p><w:r><w:t>Sparse inset</w:t></w:r></w:p></w:txbxContent>
            </v:textbox>
          </v:shape>
        </w:pict></w:r></w:p>
        <w:p><w:r><w:t>Adjacent footer</w:t></w:r></w:p>
      </w:ftr>`);

    const paragraph = footer.content.at(0);
    const run =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
    if (shapeContent?.type !== "shape") {
      throw new Error("Expected sparse-inset text box");
    }
    expect(shapeContent.shape.textBody?.margins).toEqual({
      left: 254_000,
      top: 0,
      right: 91_440,
      bottom: 0,
    });
    expect(shapeContent.shape.textBody?.anchor).toBe("bottom");

    const document: Document = {
      package: { document: { content: footer.content } },
    };
    const blocks = toFlowBlocks(toProseDoc(document));
    const textBox = blocks.at(0);
    if (textBox?.kind !== "textBox") {
      throw new Error("Expected sparse-inset text box flow block");
    }
    expect(textBox.margins).toEqual({
      left: 27,
      top: 0,
      right: 10,
      bottom: 0,
    });
    expect(textBox.verticalAlign).toBe("bottom");
    expect(blocks.at(1)?.kind).toBe("paragraph");
  });

  test("uses standard VML text-box insets when the attribute is absent", () => {
    const footer = parseFooter(`
      <w:ftr ${NAMESPACES}>
        <w:p><w:r><w:pict>
          <v:shape style="width:216pt;height:18pt">
            <v:textbox>
              <w:txbxContent><w:p><w:r><w:t>Default inset</w:t></w:r></w:p></w:txbxContent>
            </v:textbox>
          </v:shape>
        </w:pict></w:r></w:p>
      </w:ftr>`);

    const paragraph = footer.content.at(0);
    const run =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
    if (shapeContent?.type !== "shape") {
      throw new Error("Expected default-inset text box");
    }
    expect(shapeContent.shape.textBody?.margins).toEqual({
      left: 91_440,
      top: 45_720,
      right: 91_440,
      bottom: 45_720,
    });
  });

  test("rejects VML text-box inset values beyond the four-field bound", () => {
    const footer = parseFooter(`
      <w:ftr ${NAMESPACES}>
        <w:p><w:r><w:pict>
          <v:shape style="width:216pt;height:18pt">
            <v:textbox inset="1pt 2pt 3pt 4pt 5pt">
              <w:txbxContent><w:p><w:r><w:t>Bounded inset</w:t></w:r></w:p></w:txbxContent>
            </v:textbox>
          </v:shape>
        </w:pict></w:r></w:p>
      </w:ftr>`);

    const paragraph = footer.content.at(0);
    const run =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const shapeContent = run?.type === "run" ? run.content.at(0) : undefined;
    if (shapeContent?.type !== "shape") {
      throw new Error("Expected bounded-inset text box");
    }
    expect(shapeContent.shape.textBody?.margins).toBeUndefined();
  });

  test("rejects VML style attributes beyond the parser bound", () => {
    const oversizedStyle = `width:216pt;height:18pt;${"x".repeat(16_385)}`;
    const footer = parseFooter(`
      <w:ftr ${NAMESPACES}>
        <w:p><w:r><w:pict>
          <v:shape style="${oversizedStyle}">
            <v:textbox style="v-text-anchor:bottom">
              <w:txbxContent><w:p><w:r><w:t>Oversized style</w:t></w:r></w:p></w:txbxContent>
            </v:textbox>
          </v:shape>
        </w:pict></w:r></w:p>
      </w:ftr>`);

    expect(getShapeTexts(footer)).toEqual([]);
  });
});

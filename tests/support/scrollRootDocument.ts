import { ZipArchive } from "@stll/docx-core/zip";

import {
  SCROLL_CONTROL_TAG,
  SCROLL_REVISION_ID,
  SCROLL_TARGET_PARA_ID,
  SCROLL_TARGET_TEXT,
} from "../../packages/playground/src/scrollParityBridge";
import { generateDocxFixture } from "./validatedDocxFixture";

const PICTURE_RELATIONSHIP_ID = "rId2";
/** 300 by 40 pixels, 300 pixels into the column: beside one line of large text. */
const SQUARE_PICTURE = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>2857500</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="2857500" cy="381000"/><wp:wrapSquare wrapText="left"/><wp:docPr id="1" name="Picture 1"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="picture.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${PICTURE_RELATIONSHIP_ID}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2857500" cy="381000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
const ONE_PIXEL_PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
  "base64",
);

/**
 * Explicit page boundaries and OOXML paragraph identifiers make navigation
 * targets stable. `fillerPages` adds that many pages before the target's, so
 * the target starts on a page far from the first. `numbered` puts a clause
 * number and a tab before the target's text, in a hanging indent. `beside` puts
 * a picture at the right of the first line of the target, in large text.
 */
export const buildScrollRootDocument = ({
  fillerPages = 0,
  numbered = false,
  beside,
}: {
  fillerPages?: number;
  numbered?: boolean;
  beside?: "picture";
} = {}) => {
  const targetIndent = numbered
    ? `<w:ind w:left="1440" w:hanging="1000"/>`
    : "";
  const targetSize = beside ? `<w:rPr><w:sz w:val="96"/></w:rPr>` : "";
  const targetPicture = beside ? SQUARE_PICTURE : "";
  // Without it the target's text is its whole paragraph.
  const targetRevision = beside
    ? ""
    : `<w:ins w:id="${SCROLL_REVISION_ID}" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"><w:r><w:t> revised</w:t></w:r></w:ins>`;
  const targetNumber = numbered
    ? `<w:r><w:tab/><w:t>(8a)</w:t><w:tab/></w:r>`
    : "";
  const filler = Array.from(
    { length: fillerPages },
    (_, index) =>
      `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Filler page ${String(index + 1)}</w:t></w:r></w:p>`,
  ).join("");
  const zip = new ZipArchive();
  const options = { modified: new Date("2026-01-01T00:00:00Z") };
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    options,
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    options,
  );
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>
<w:p w14:paraId="13300100"><w:r><w:t>First page</w:t></w:r></w:p>
<w:p w14:paraId="13300200"><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page</w:t></w:r></w:p>${filler}
<w:p w14:paraId="${SCROLL_TARGET_PARA_ID}"><w:pPr><w:pageBreakBefore/>${targetIndent}</w:pPr>${targetPicture}${targetNumber}<w:r>${targetSize}<w:t>${SCROLL_TARGET_TEXT}</w:t></w:r>${targetRevision}</w:p>
<w:sdt><w:sdtPr><w:id w:val="1330"/><w:tag w:val="${SCROLL_CONTROL_TAG}"/><w:text/></w:sdtPr><w:sdtContent><w:p w14:paraId="13300301"><w:r><w:t>Content control destination</w:t></w:r></w:p></w:sdtContent></w:sdt>
<w:p w14:paraId="13300400"><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Fourth page</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
</w:body></w:document>`,
    options,
  );
  if (beside) {
    zip.set(
      "word/_rels/document.xml.rels",
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${PICTURE_RELATIONSHIP_ID}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/picture.png"/></Relationships>`,
      options,
    );
    zip.set("word/media/picture.png", ONE_PIXEL_PNG, options);
  }
  return generateDocxFixture(zip, "scroll-root");
};

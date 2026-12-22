import { expect, test } from "bun:test";

import { MAX_TABLE_GRID_COLUMNS } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  CanonicalDocxInputError,
  openCanonicalDocx,
  openOwnedCanonicalDocx,
} from "../docx/canonicalSessionInput";
import { DocxParseError } from "../docx/parser";
import { createEmptyDocx } from "../docx/rezip";
import {
  openCanonicalDocxSession,
  openCanonicalRoomBase,
} from "./canonicalRoomBase";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

for (const open of [
  openCanonicalDocx,
  openOwnedCanonicalDocx,
  openCanonicalDocxSession,
  openCanonicalRoomBase,
]) {
  test(`${open.name} returns a parse refusal after normalization`, async () => {
    const zip = await ZipArchive.read(await createEmptyDocx());
    zip.set(
      "word/document.xml",
      `<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblGrid><w:gridCol/></w:tblGrid>
      <w:tr><w:tc><w:tcPr><w:gridSpan w:val="${MAX_TABLE_GRID_COLUMNS + 1}"/></w:tcPr><w:p/></w:tc></w:tr>
    </w:tbl></w:body></w:document>`,
    );
    const bytes = (await zip.generate()).buffer;
    const result = await open(bytes);
    if (result.isOk())
      return expect.unreachable("expected the parser to refuse the table");
    expect(result.error).toBeInstanceOf(CanonicalDocxInputError);
    expect(result.error.cause).toBeInstanceOf(DocxParseError);
    expect(result.error.message).toContain(
      `more than ${MAX_TABLE_GRID_COLUMNS} grid columns`,
    );
  });
}

import { describe, expect, test } from "bun:test";

import type { DocxPackage, DrawingContent } from "../../model/document";
import { packageDrawingIdentities } from "../ids";
import { withFreshDrawingIdentity } from "../tablePictureMove";

const drawing = (rawXml: string, id?: string): DrawingContent => ({
  type: "drawing",
  image: {
    type: "image",
    ...(id === undefined ? {} : { id }),
    size: { width: 1, height: 1 },
    wrap: { type: "inline" },
  },
  rawXml,
});
const packageOf = (...drawings: DrawingContent[]): DocxPackage => ({
  document: {
    content: [
      {
        type: "paragraph",
        paraId: "10000001",
        content: [{ type: "run", content: drawings }],
      },
    ],
  },
});
/** A set that counts how often it is asked for a value. */
class CountingSet<T> extends Set<T> {
  probes = 0;
  override has(value: T): boolean {
    this.probes += 1;
    return super.has(value);
  }
}
/** A copy of `source` beside it, then a second copy. */
const copies = (source: DrawingContent) => {
  const used = packageDrawingIdentities(packageOf(source));
  return [
    withFreshDrawingIdentity(source, used),
    withFreshDrawingIdentity(source, used),
  ].map(({ image, rawXml }) => ({ id: image.id, rawXml }));
};

describe("a copied drawing's identity", () => {
  test("numbers DrawingML and its picture alike, and keeps every other byte", () => {
    const xml = (id: number) =>
      `<w:drawing><wp:inline  distT='0'><wp:docPr name="id=&quot;3&quot;" id="${id}"/><a:graphic><pic:cNvPr id="${id}" name="3"/><pic:cNvPr id="0"/></a:graphic></wp:inline></w:drawing>`;
    expect(copies(drawing(xml(3), "3"))).toEqual([
      { id: "1", rawXml: xml(1) },
      { id: "2", rawXml: xml(2) },
    ]);
  });

  test("names a VML shape, its shape number and an embedded object apart", () => {
    const xml = (shape: string, spid: string, object: string) =>
      `<w:object><v:shapetype id="_x0000_t75"/><v:shape id="${shape}" o:spid="${spid}" type="#_x0000_t75"><v:imagedata id="rId1"/></v:shape><o:OLEObject ShapeID="${shape}" ObjectID="${object}"/></w:object>`;
    expect(
      copies(drawing(xml("Object 9", "_x0000_i1025", "_1700000009"))),
    ).toEqual([
      {
        id: undefined,
        rawXml: xml("Object 10", "_x0000_i1026", "_1700000010"),
      },
      {
        id: undefined,
        rawXml: xml("Object 11", "_x0000_i1027", "_1700000011"),
      },
    ]);
  });

  test("resolves names by namespace, and a reference ahead of its shape follows it", () => {
    const xml = (shape: string) =>
      `<d:object xmlns:d="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:s="urn:schemas-microsoft-com:vml"><d:control d:shapeid="${shape}"/><s:rect id="${shape}"/><x:rect xmlns:x="urn:example:other" id="button"/></d:object>`;
    expect(copies(drawing(xml("button"))).map(({ rawXml }) => rawXml)).toEqual([
      xml("button1"),
      xml("button2"),
    ]);
  });

  test("is kept where the package holds none like it", () => {
    const source = drawing('<w:drawing><wp:docPr id="8"/></w:drawing>', "8");
    const used = packageDrawingIdentities(packageOf());
    expect(withFreshDrawingIdentity(source, used)).toEqual(source);
    expect(used.numbers).toEqual(new Set([8]));
  });

  test("avoids every identity the package retains, whatever field holds its markup", () => {
    const shape = (id: number) =>
      `<w:pict><v:shape id="_x0000_s${id}" o:spid="_x0000_s${id}"/></w:pict>`;
    const pkg = packageOf(drawing(shape(1025)));
    pkg.headers = new Map([
      [
        "rId1",
        {
          type: "header",
          hdrFtrType: "default",
          content: [],
          rawWatermarkXml: shape(1026),
          verbatimXml: `<w:hdr><w:p>${shape(1027)}<wp:docPr id="1"/></w:p></w:hdr>`,
        },
      ],
    ]);
    // An object's namespace can be declared on the part's root alone.
    pkg.document.content.push({
      type: "paragraph",
      paraId: "10000002",
      content: [
        {
          type: "run",
          content: [
            drawing('<w:object><o:OLEObject ObjectID="_5"/></w:object>'),
          ],
        },
      ],
    });
    const used = packageDrawingIdentities(pkg);
    expect(withFreshDrawingIdentity(drawing(shape(1025)), used).rawXml).toBe(
      shape(1028),
    );
    expect(used.numbers).toEqual(new Set([1]));
    expect(used.names).toContain("_5");
  });

  test("is found in one pass over what is taken, however many are asked for", () => {
    const source = drawing(
      '<w:object><wp:docPr id="1"/><v:shape id="Shape 1"/></w:object>',
    );
    const used = packageDrawingIdentities(packageOf(source));
    const numbers = new CountingSet(used.numbers);
    const names = new CountingSet(used.names);
    used.numbers = numbers;
    used.names = names;
    const count = 200;
    for (let copy = 0; copy < count; copy += 1)
      withFreshDrawingIdentity(source, used);
    expect(used.numbers.size).toBe(count + 1);
    expect(used.names.size).toBe(count + 1);
    expect(numbers.probes + names.probes).toBeLessThan(10 * count);
  });
});

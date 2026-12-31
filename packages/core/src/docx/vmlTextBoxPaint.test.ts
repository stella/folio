/** The fill and line an old-format text box shows, and has once it is written again. */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { parseDocx } from "./parser";
import { createDocx, createEmptyDocx } from "./rezip";
import { isCompositePict } from "./shapeAlternateContent";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"';
const pict = (shape: string, children = "", type = "") =>
  `<w:pict>${type}<v:shape type="#_x0000_t202" style="width:100pt;height:50pt" ${shape}>${children}<v:textbox><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>`;

const open = async (markup: string) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document ${NS}><w:body><w:p><w:r>${markup}</w:r></w:p><w:sectPr/></w:body></w:document>`,
  );
  const document = await parseDocx((await zip.generate()).slice().buffer);
  const block = document.package.document.content.at(0);
  const run = block?.type === "paragraph" ? block.content.at(0) : undefined;
  const item = run?.type === "run" ? run.content.at(0) : undefined;
  if (item?.type !== "shape") return panic("The box was not read");
  // Without the source package the box is written from the model.
  delete document.originalBuffer;
  const saved = await ZipArchive.read(await createDocx(document));
  const xml =
    (await saved.entry("word/document.xml")?.text()) ?? panic("Missing body");
  return { item, xml };
};

const paint = async (markup: string) => {
  const { item, xml } = await open(markup);
  const { fill, outline } = item.shape;
  const written = /<\/a:prstGeom>(.*?)<\/wps:spPr>/su.exec(xml)?.at(1);
  return { fill, outline, written };
};
const solid = (rgb: string) =>
  `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;

describe("fill of an old-format text box", () => {
  for (const [shape, children, type, rgb] of [
    ["", "", "", "FFFFFF"],
    ['fillcolor="#abc"', "", "", "AABBCC"],
    ['fillcolor="#fbe4d5 [661]"', "", "", "FBE4D5"],
    ['fillcolor="white [3201]"', "", "", "FFFFFF"],
    ['fillcolor="window"', "", "", "FFFFFF"],
    ['fillcolor="Teal"', "", "", "008080"],
    ['filled="t" fillcolor="silver"', "", "", "C0C0C0"],
    ["", "", '<v:shapetype id="_x0000_t202" fillcolor="red"/>', "FF0000"],
    ['filled="t"', "", '<v:shapetype id="_x0000_t202" filled="f"/>', "FFFFFF"],
    ['filled="f"', "", "", undefined],
    ['filled="false" fillcolor="red"', "", "", undefined],
    ['filled="0"', "", "", undefined],
    ["", '<v:fill on="f"/>', "", undefined],
    ['filled="f"', '<v:fill on="f" color="red"/>', "", undefined],
    ['fillcolor="red"', '<v:fill opacity="1"/>', "", "FF0000"],
    ['filled="perhaps"', "", "", "FFFFFF"],
    ["", '<v:fill type="solid" color2="red"/>', "", "FFFFFF"],
    ["", "", '<v:shapetype id="_x0000_t202" filled="f"/>', undefined],
    ["", "", '<v:shapetype id="_x0000_t75" filled="f"/>', "FFFFFF"],
    [
      "",
      "",
      '<v:shapetype id="_x0000_t75" fillcolor="red"/><v:shapetype id="_x0000_t202" filled="f"/>',
      undefined,
    ],
    [
      "",
      "",
      '<v:shapetype id="_x0000_t75" filled="f"/><v:shapetype id="_x0000_t202" fillcolor="red"/>',
      "FF0000",
    ],
  ] as const)
    test(`${shape} ${children} ${type}`, async () => {
      const { fill, written } = await paint(
        pict(`stroked="f" ${shape}`, children, type),
      );
      expect(fill).toEqual(
        rgb === undefined
          ? { type: "none" }
          : { type: "solid", color: { rgb } },
      );
      expect(written).toBe(rgb === undefined ? "<a:noFill/>" : solid(rgb));
    });
});

describe("line of an old-format text box", () => {
  for (const [shape, children, expected] of [
    ["", "", { color: { rgb: "000000" }, width: 9525 }],
    ['strokecolor="red"', "", { color: { rgb: "FF0000" }, width: 9525 }],
    [
      'strokecolor="#4f81bd [3204]" strokeweight="2pt"',
      "",
      { color: { rgb: "4F81BD" }, width: 25_400 },
    ],
    ['strokeweight="1pt"', "", { color: { rgb: "000000" }, width: 12_700 }],
    ['stroked="f"', "", undefined],
    ['stroked="false" strokecolor="red"', "", undefined],
    ['stroked="0"', "", undefined],
    ["", '<v:stroke on="false"/>', undefined],
    [
      "",
      '<v:stroke dashstyle="solid" joinstyle="miter"/>',
      { color: { rgb: "000000" }, width: 9525 },
    ],
    ['strokeweight="0"', "", { color: { rgb: "000000" }, width: 0 }],
  ] as const)
    test(`${shape} ${children}`, async () => {
      const { outline, written } = await paint(
        pict(`filled="f" ${shape}`, children),
      );
      expect(outline).toEqual(expected && { ...expected, join: "miter" });
      expect(written).toBe(
        expected === undefined
          ? "<a:noFill/>"
          : `<a:noFill/><a:ln w="${expected.width}">${solid(expected.color.rgb)}<a:miter/></a:ln>`,
      );
    });
});

describe("a box whose fill or line the model does not hold is written as it was", () => {
  for (const [shape, children] of [
    ['fillcolor="fill darken(118)"', ""],
    ['strokecolor="mauvish"', ""],
    ['strokeweight="thick"', ""],
    ['filled="f"', '<v:fill on="t"/>'],
    ['stroked="t"', '<v:stroke on="f"/>'],
    ['fillcolor="red"', '<v:fill color="blue"/>'],
    ['strokeweight="1pt"', '<v:stroke weight="2pt"/>'],
    ["", '<v:fill opacity="0"/>'],
    ['fillcolor="red"', '<v:fill opacity="0%"/>'],
    ['fillcolor="red"', '<v:fill opacity="0f"/>'],
    ['fillcolor="red"', '<v:fill opacity="65536f"/>'],
    ["", '<v:fill opacity=".5"/>'],
    ["", '<v:fill color="teal" type="solid" color2="red"/>'],
    ['fillcolor="#f00"', '<v:fill color="red"/>'],
    ["", '<v:stroke opacity="0"/>'],
    ["", '<v:stroke color="red" weight="1pt" dashstyle="solid"/>'],
    ["", '<v:fill opacity="32768f"/>'],
    ["", '<v:fill type="gradient" color2="red"/>'],
    ["", '<v:fill type="pattern"/>'],
    ["", '<v:fill type="tile"/>'],
    ["", '<v:stroke opacity="50%"/>'],
    ["", '<v:stroke dashstyle="dash"/>'],
    ["", '<v:stroke linestyle="thinThin"/>'],
    ["", '<v:stroke joinstyle="bevel"/>'],
    ["", '<v:stroke joinstyle="round"/>'],
  ] as const)
    test(`${shape} ${children}`, async () => {
      const { item, xml } = await open(pict(shape, children));
      expect(isCompositePict(item)).toBe(true);
      expect(xml).toContain(shape);
      expect(xml).toContain(children);
      expect(xml).not.toContain("wps:wsp");
    });
});

import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { drawnPicture } from "./__tests__/drawableSvg";
import { parseGroupDrawing } from "./groupDrawingParser";
import { PRESET_GEOMETRIES } from "./presetGeometries";
import { standalonePreviewLedger } from "./previewBudget";
import { shapePaths } from "./shapeGeometry";
import type { ShapePath } from "./shapeGeometry";
import { parseXmlDocument } from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(10_000));

const NAMESPACES =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" ' +
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';

const preset = (name: string, adjustments = ""): string =>
  `<a:prstGeom prst="${name}"><a:avLst>${adjustments}</a:avLst></a:prstGeom>`;

const pathsOf = (
  geometry: string,
  box = { x: 0, y: 0, width: 200, height: 100 },
): ShapePath[] | undefined =>
  shapePaths(
    parseXmlDocument(`<wps:spPr ${NAMESPACES}>${geometry}</wps:spPr>`),
    box,
  );

const numbersIn = (d: string): number[] =>
  (d.match(/-?\d+(?:\.\d+)?/gu) ?? []).map(Number);

/** Where each command of the path ends. */
const endsOf = (d: string): { x: number; y: number }[] =>
  d
    .split(/(?=[MLQCZ])/u)
    .map(numbersIn)
    .filter((numbers) => numbers.length > 0)
    .flatMap((numbers) => {
      const [x, y] = numbers.slice(-2);
      return x === undefined || y === undefined ? [] : [{ x, y }];
    });

const lengths = fc.integer({ min: 1, max: 5_000_000 });
const offsets = fc.integer({ min: -1_000_000, max: 1_000_000 });

test("every preset outline is drawn inside the shape's box", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom(...PRESET_GEOMETRIES.keys()),
      fc.record({ x: offsets, y: offsets, width: lengths, height: lengths }),
      (name, box) => {
        const paths = pathsOf(preset(name), box);
        // A path with a guide that has no value is left out.
        expect(paths).toHaveLength(
          PRESET_GEOMETRIES.get(name)?.paths.length ?? 0,
        );
        // The definitions round the constants of regular polygons.
        const slackX = 0.01 + box.width * 1e-4;
        const slackY = 0.01 + box.height * 1e-4;
        for (const { x, y } of (paths ?? []).flatMap(({ d }) => endsOf(d))) {
          expect(x).toBeGreaterThanOrEqual(box.x - slackX);
          expect(x).toBeLessThanOrEqual(box.x + box.width + slackX);
          expect(y).toBeGreaterThanOrEqual(box.y - slackY);
          expect(y).toBeLessThanOrEqual(box.y + box.height + slackY);
        }
      },
    ),
    { id: "docx.shape-geometry.presets-inside-box" },
  );
});

test("a full ellipse arc closes on its start from any angle", async () => {
  await assertProperty(
    fc.property(
      fc.integer({ min: 1, max: 10_000 }),
      fc.integer({ min: 1, max: 10_000 }),
      fc.integer({ min: 0, max: 21_599_999 }),
      fc.boolean(),
      (radiusX, radiusY, start, clockwise) => {
        const [path] =
          pathsOf(
            `<a:custGeom><a:pathLst><a:path><a:moveTo><a:pt x="50" y="60"/></a:moveTo>` +
              `<a:arcTo wR="${radiusX}" hR="${radiusY}" stAng="${start}" swAng="${clockwise ? "" : "-"}21600000"/>` +
              `</a:path></a:pathLst></a:custGeom>`,
          ) ?? [];
        const ends = endsOf(path?.d ?? "");
        const end = ends.at(-1);
        expect(end?.x).toBeCloseTo(50, 2);
        expect(end?.y).toBeCloseTo(60, 2);
        expect(path?.d).toContain("C ");
        // Half way round, the arc is a diameter from its start, and no
        // diameter is shorter than the smaller axis.
        const reach = Math.max(
          ...ends.map(({ x, y }) => Math.hypot(x - 50, y - 60)),
        );
        expect(reach).toBeGreaterThanOrEqual(
          2 * Math.min(radiusX, radiusY) - 0.01,
        );
      },
    ),
    { id: "docx.shape-geometry.full-arc-closes" },
  );
});

test("an arc runs from its start angle through its sweep", () => {
  const [path] =
    pathsOf(
      `<a:custGeom><a:gdLst><a:gd name="top" fmla="*/ h 0 100"/></a:gdLst><a:pathLst><a:path w="100" h="100">` +
        `<a:moveTo><a:pt x="l" y="50"/></a:moveTo><a:arcTo wR="50" hR="50" stAng="cd2" swAng="cd4"/>` +
        `<a:lnTo><a:pt x="100" y="top"/></a:lnTo></a:path></a:pathLst></a:custGeom>`,
    ) ?? [];
  expect(endsOf(path?.d ?? "")).toEqual([
    { x: 0, y: 50 },
    { x: 100, y: 0 },
    { x: 200, y: 0 },
  ]);
});

test("a shape's own adjustment replaces the preset's", () => {
  const [path] =
    pathsOf(preset("triangle", '<a:gd name="adj" fmla="val 25000"/>')) ?? [];
  expect(path?.d).toBe("M 0 100 L 50 0 L 200 100 Z");
});

const EMU_PER_UNIT = {
  mm: 36_000,
  cm: 360_000,
  in: 914_400,
  pt: 12_700,
  pc: 152_400,
  pi: 152_400,
} as const;

test("a length that states its unit draws as the same length in EMU", async () => {
  const unit = fc.constantFrom("mm", "cm", "in", "pt", "pc", "pi");
  const length = fc
    .tuple(fc.integer({ min: 1, max: 1000 }), unit)
    .map(([tenths, name]) => ({
      stated: `${tenths / 10}${name}`,
      emu: String((tenths * EMU_PER_UNIT[name]) / 10),
    }));
  await assertProperty(
    fc.property(
      fc.array(length, { minLength: 10, maxLength: 10 }),
      (values) => {
        const drawn = (spelling: "stated" | "emu"): ShapePath[] | undefined => {
          const [x, y, wR, hR, ...points] = values.map(
            (value) => value[spelling],
          );
          const [a, b, c, d, e, f] = points;
          return pathsOf(
            `<a:custGeom><a:pathLst><a:path w="914400" h="914400"><a:moveTo><a:pt x="${x}" y="${y}"/></a:moveTo>` +
              `<a:arcTo wR="${wR}" hR="${hR}" stAng="cd4" swAng="5400000"/>` +
              `<a:cubicBezTo><a:pt x="${a}" y="${b}"/><a:pt x="${c}" y="${d}"/><a:pt x="${e}" y="${f}"/></a:cubicBezTo>` +
              `</a:path></a:pathLst></a:custGeom>`,
          );
        };
        expect(drawn("stated")).toHaveLength(1);
        expect(drawn("stated")).toEqual(drawn("emu"));
      },
    ),
    { id: "docx.shape-geometry.unit-lengths-as-emu" },
  );
});

const customPath = (commands: string): string =>
  `<a:path><a:moveTo><a:pt x="1in" y="0"/></a:moveTo>${commands}</a:path>`;
const customShape = (guides: string, ...paths: string[]): string =>
  `<a:custGeom><a:gdLst>${guides}</a:gdLst><a:pathLst>${paths.join("")}</a:pathLst></a:custGeom>`;
const UNREADABLE = customPath('<a:lnTo><a:pt x="missing" y="0"/></a:lnTo>');

test("a guide's name counts before a length spelled the same", () => {
  const [path] =
    pathsOf(customShape('<a:gd name="1in" fmla="val 7"/>', customPath(""))) ??
    [];
  expect(path?.d).toBe("M 7 0");
});

test("a shape none of whose paths can be read stays its box", () => {
  expect(pathsOf(customShape("", UNREADABLE))).toBeUndefined();
  // An angle has no length.
  expect(
    pathsOf(
      customShape(
        "",
        customPath('<a:arcTo wR="5" hR="5" stAng="1in" swAng="cd4"/>'),
      ),
    ),
  ).toBeUndefined();
  expect(pathsOf(customShape("", UNREADABLE, customPath("")))).toHaveLength(1);
});

test("a shape without an outline here stays its box", () => {
  expect(pathsOf(preset("rect"))).toBeUndefined();
  expect(pathsOf("")).toBeUndefined();
});

test("a group draws the arcs and preset outlines of its shapes", () => {
  const line =
    '<a:ln w="9525"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln>';
  const shape = (geometry: string, y: number): string =>
    `<wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="${y}"/><a:ext cx="200000" cy="100000"/></a:xfrm>${geometry}${line}</wps:spPr></wps:wsp>`;
  const drawing = parseXmlDocument(
    `<w:drawing ${NAMESPACES}><wp:inline><wp:extent cx="200000" cy="300000"/><a:graphic><a:graphicData><wpg:wgp>` +
      shape(preset("ellipse"), 0) +
      shape(preset("straightConnector1"), 100_000) +
      shape(
        '<a:custGeom><a:pathLst><a:path w="200" h="100"><a:moveTo><a:pt x="0" y="50"/></a:moveTo>' +
          '<a:arcTo wR="100" hR="50" stAng="10800000" swAng="10800000"/></a:path></a:pathLst></a:custGeom>',
        200_000,
      ) +
      "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>",
  );
  if (!drawing) {
    throw new TypeError("Expected a drawing");
  }
  const image = parseGroupDrawing(drawing, standalonePreviewLedger());
  const svg = decodeURIComponent(image?.src?.split(",").at(1) ?? "");

  expect(svg).not.toContain("<rect");
  const paths = [...svg.matchAll(/<path d="([^"]+)"/gu)].map(([, d = ""]) =>
    endsOf(d),
  );
  expect(paths).toEqual([
    [
      { x: 0, y: 50_000 },
      { x: 100_000, y: 0 },
      { x: 200_000, y: 50_000 },
      { x: 100_000, y: 100_000 },
      { x: 0, y: 50_000 },
    ],
    [
      { x: 0, y: 100_000 },
      { x: 200_000, y: 200_000 },
    ],
    [
      { x: 0, y: 250_000 },
      { x: 100_000, y: 200_000 },
      { x: 200_000, y: 250_000 },
    ],
  ]);
  drawnPicture(svg);
});

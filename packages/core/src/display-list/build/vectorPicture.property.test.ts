/**
 * Property: an SVG picture reads as the same drawing, or not at all.
 *
 * Nested transforms and clips are flattened, so each is checked against the
 * same steps applied to a point one at a time. A picture holding anything the
 * reader does not know is refused whole, wherever in it that stands.
 */

import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../test/arbitraryValue";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { drawnPicture, refusalOf } from "../../docx/__tests__/drawableSvg";
import { parseGroupDrawing } from "../../docx/groupDrawingParser";
import { standalonePreviewLedger } from "../../docx/previewBudget";
import {
  renderStandaloneVmlPreview,
  renderVmlGroupPreview,
} from "../../docx/vmlPreview";
import { parseXmlDocument } from "../../docx/xmlParser";

/** As long as a picture's own space, so that the two are one. */
const SIZE = { width: 1000, height: 500 };

const svgOf = (content: string): string =>
  `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${String(SIZE.width)} ${String(SIZE.height)}" width="${String(SIZE.width)}" height="${String(SIZE.height)}">${content}</svg>`;

type Point = readonly [number, number];
type Step = { readonly text: string; readonly apply: (at: Point) => Point };

const coordinate = fc.integer({ min: -50, max: 50 });
const factor = fc.constantFrom(-2, -1, 0.5, 1, 3);

const turnAbout = (degrees: number, [x, y]: Point, [cx, cy]: Point): Point => {
  const radians = (degrees * Math.PI) / 180;
  const [dx, dy] = [x - cx, y - cy];
  return [
    cx + dx * Math.cos(radians) - dy * Math.sin(radians),
    cy + dx * Math.sin(radians) + dy * Math.cos(radians),
  ];
};

const stepArbitrary: fc.Arbitrary<Step> = fc.oneof(
  fc.tuple(coordinate, coordinate).map(([dx, dy]) => ({
    text: `translate(${String(dx)} ${String(dy)})`,
    apply: ([x, y]: Point): Point => [x + dx, y + dy],
  })),
  fc.tuple(factor, factor).map(([sx, sy]) => ({
    text: `scale(${String(sx)}, ${String(sy)})`,
    apply: ([x, y]: Point): Point => [x * sx, y * sy],
  })),
  fc.tuple(coordinate, coordinate, coordinate).map(([degrees, cx, cy]) => ({
    text: `rotate(${String(degrees)} ${String(cx)} ${String(cy)})`,
    apply: (at: Point): Point => turnAbout(degrees, at, [cx, cy]),
  })),
  fc.tuple(factor, factor, coordinate).map(([a, d, e]) => ({
    text: `matrix(${String(a)} 0 0 ${String(d)} ${String(e)} 7)`,
    apply: ([x, y]: Point): Point => [x * a + e, y * d + 7],
  })),
);

/** The transforms of one element; the last one written is applied first. */
const applyAll = (steps: readonly Step[], at: Point): Point => {
  let point = at;
  for (const { apply } of steps.toReversed()) {
    point = apply(point);
  }
  return point;
};

const transformOf = (steps: readonly Step[]): string =>
  steps.map(({ text }) => text).join(" ");

const expectPoint = (
  actual: { readonly xPx: number; readonly yPx: number } | undefined,
  [x, y]: Point,
) => {
  expect(actual?.xPx ?? Number.NaN).toBeCloseTo(x, 6);
  expect(actual?.yPx ?? Number.NaN).toBeCloseTo(y, 6);
};

describe("an SVG picture as drawing instructions", () => {
  test(
    "every point lands where the nested transforms put it",
    async () => {
      const nesting = fc.array(
        fc.array(stepArbitrary, { minLength: 1, maxLength: 3 }),
        { minLength: 1, maxLength: 4 },
      );
      await assertProperty(
        fc.property(
          nesting,
          fc.tuple(coordinate, coordinate),
          fc.tuple(coordinate, coordinate),
          (groups, start, end) => {
            const place = (at: Point): Point => applyAll(groups.flat(), at);
            const open = groups
              .map((steps) => `<g transform="${transformOf(steps)}">`)
              .join("");
            const [mark] = drawnPicture(
              svgOf(
                `${open}<path d="M ${start.join(" ")} L${end.join(",")}" fill="none" stroke="#123456"/>${"</g>".repeat(groups.length)}`,
              ),
            ).marks;

            if (mark?.kind !== "path") {
              throw new Error("expected one path");
            }
            // A stretched outline keeps a space of its own to be drawn in.
            const [a, b, c, d, e, f] = mark.matrix ?? [1, 0, 0, 1, 0, 0];
            const placed = mark.path.commands.map((command) =>
              command.op === "M" || command.op === "L"
                ? {
                    xPx: a * command.xPx + c * command.yPx + e,
                    yPx: b * command.xPx + d * command.yPx + f,
                  }
                : undefined,
            );
            expect(placed).toHaveLength(2);
            expectPoint(placed[0], place(start));
            expectPoint(placed[1], place(end));
            // The outline covers what its width does in the space it is drawn
            // in: every step here scales an area by the product of its sides.
            const [ox, oy] = place([0, 0]);
            const [ux, uy] = place([1, 0]);
            const [vx, vy] = place([0, 1]);
            const area = Math.abs(
              (ux - ox) * (vy - oy) - (uy - oy) * (vx - ox),
            );
            expect(
              (mark.stroke?.widthPx ?? 0) ** 2 * Math.abs(a * d - b * c),
            ).toBeCloseTo(area, 4);
          },
        ),
        { id: "SVG picture transforms place every point", numRuns: 300 },
      );
    },
    propertyTestTimeout(20_000),
  );

  test("a clip path stands in the space of the element it clips", () => {
    const { marks } = drawnPicture(
      svgOf(
        '<defs><clipPath id="outer"><rect x="1" y="2" width="10" height="10"/></clipPath><clipPath id="inner" clip-path="url(#outer)"><path d="M3 4H8V9Z" clip-rule="evenodd"/></clipPath></defs><g transform="translate(100 0)"><g clip-path="url(#inner)"><rect x="0" y="0" width="5" height="5"/></g></g>',
      ),
    );
    const [mark] = marks;

    expect(mark?.clips.map(({ rule }) => rule)).toEqual(["nonzero", "evenodd"]);
    expect(mark?.clips.map(({ commands }) => commands.at(0))).toEqual([
      { op: "M", xPx: 101, yPx: 2 },
      { op: "M", xPx: 103, yPx: 4 },
    ]);
  });

  test("a picture inside a picture keeps its place, size and clips", () => {
    const inner = encodeURIComponent(
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><rect x="0" y="0" width="5" height="10" stroke="red"/></svg>',
    );
    const { marks } = drawnPicture(
      svgOf(
        `<image x="20" y="30" width="40" height="40" href="data:image/svg+xml;charset=utf-8,${inner}" preserveAspectRatio="none"/>`,
      ),
    );
    const [mark] = marks;

    expect(marks).toHaveLength(1);
    // What the inner picture draws past its own edge stays hidden.
    expect(mark?.clips.map(({ commands }) => commands.slice(0, 3))).toEqual([
      [
        { op: "M", xPx: 20, yPx: 30 },
        { op: "L", xPx: 60, yPx: 30 },
        { op: "L", xPx: 60, yPx: 70 },
      ],
    ]);
    expect(mark?.kind === "path" && mark.path.commands.slice(0, 3)).toEqual([
      { op: "M", xPx: 20, yPx: 30 },
      { op: "L", xPx: 40, yPx: 30 },
      { op: "L", xPx: 40, yPx: 70 },
    ]);
    expect(mark?.kind === "path" && mark.stroke?.widthPx).toBe(4);
  });

  test("an outline stretched one way is thicker along that way alone", () => {
    const [mark] = drawnPicture(
      svgOf(
        '<g transform="scale(4 1)"><rect width="10" height="10" stroke="red" stroke-width="2"/></g>',
      ),
    ).marks;
    const path = mark?.kind === "path" ? mark : undefined;
    const widthPx = path?.stroke?.widthPx ?? 0;

    expect(widthPx * (path?.matrix?.[0] ?? 0)).toBeCloseTo(8, 9);
    expect(widthPx * (path?.matrix?.[3] ?? 0)).toBeCloseTo(2, 9);
  });

  test("a picture's own space does not depend on its view box", () => {
    const { widthPx, heightPx, marks } = drawnPicture(
      '<svg viewBox="0 0 400000 100000"><rect width="200000" height="100000"/></svg>',
    );
    const [mark] = marks;

    expect([widthPx, heightPx]).toEqual([1000, 250]);
    expect(mark?.kind === "path" && mark.path.commands.at(2)).toEqual({
      op: "L",
      xPx: 500,
      yPx: 250,
    });
  });

  test("a line of text starts where its text element says", () => {
    const [mark] = drawnPicture(
      svgOf('<text x="50" y="20"><tspan>Hi</tspan></text>'),
    ).marks;

    expect(mark?.kind === "text" && mark.matrix.slice(4)).toEqual([50, 20]);
  });

  test.each([
    {
      name: "a long clip path named by shapes that draw nothing",
      reason: "more than one picture may draw",
      svg: () =>
        svgOf(
          `<clipPath id="a"><path d="M0 0${"L1 1".repeat(10_000)}"/></clipPath>${'<g clip-path="url(#a)"/>'.repeat(10_000)}`,
        ),
    },
    {
      name: "elements nested without end",
      reason: "cannot be read",
      svg: () => svgOf("<g>".repeat(50_000) + "</g>".repeat(50_000)),
    },
    {
      name: "a number that never ends and is none",
      reason: "not a plain number",
      svg: () =>
        svgOf(`<rect x="${"1".repeat(200_000)}a" width="1" height="1"/>`),
    },
    {
      name: "a shape beyond any picture",
      reason: "not a plain number",
      svg: () => svgOf('<rect x="1e999" width="5" height="5"/>'),
    },
    {
      name: "a transform past every number",
      reason: "not a plain number",
      svg: () =>
        svgOf(
          `<g transform="${"scale(1e99)".repeat(5)}"><rect x="1" width="5" height="5"/></g>`,
        ),
    },
    {
      name: "text larger than any page",
      reason: "too far outside",
      svg: () =>
        svgOf(
          '<g transform="scale(1e9)"><text font-size="16"><tspan>a</tspan></text></g>',
        ),
    },
    {
      name: "a miter limit without end",
      reason: "not a plain number",
      svg: () =>
        svgOf('<path d="M0 0L1 1" stroke="red" stroke-miterlimit="1e309"/>'),
    },
    {
      name: "a view box without end",
      reason: "not a plain number",
      svg: () => '<svg width="1" height="1" viewBox="0 0 1e309 10"/>',
    },
    {
      name: "a view box of nearly nothing",
      reason: "no view box",
      svg: () => '<svg width="1" height="1" viewBox="0 0 1e-320 1e-320"/>',
    },
    {
      name: "a view box too thin for its digits",
      reason: "too thin",
      svg: () =>
        '<svg viewBox="0 0 10000000000 0.000001"><rect width="1" height="1"/></svg>',
    },
    {
      name: "a moved root",
      reason: "its own root",
      svg: () =>
        '<svg viewBox="0 0 10 10" transform="translate(20 0)"><rect width="5" height="5"/></svg>',
    },
    {
      name: "a clipped root",
      reason: "its own root",
      svg: () =>
        '<svg viewBox="0 0 10 10" clip-path="url(#a)"><clipPath id="a"><rect width="1" height="1"/></clipPath><rect width="5" height="5"/></svg>',
    },
  ])(
    "$name is refused",
    ({ svg, reason }) => {
      expect(refusalOf(svg())).toContain(reason);
    },
    propertyTestTimeout(20_000),
  );

  test.each(["scale(1 0)", "scale(0)"])(
    "a space pressed flat by %s shows nothing and takes nothing with it",
    (transform) => {
      const inner = encodeURIComponent(
        '<svg viewBox="0 0 10 10"><path d="M0 0L9 9" stroke="red"/></svg>',
      );
      const { marks } = drawnPicture(
        svgOf(
          `<g transform="${transform}"><image width="10" height="10" href="data:image/svg+xml;charset=utf-8,${inner}" preserveAspectRatio="none"/><rect width="5" height="5" stroke="red"/><text><tspan>a</tspan></text></g><rect width="5" height="5"/>`,
        ),
      );

      expect(marks).toHaveLength(1);
    },
  );

  test("a long chain of clip paths is checked once a link", () => {
    // One large clip under 255 small ones, as a converted metafile writes an
    // intersection of clip regions.
    const corners = Array.from(
      { length: 400 },
      (_, index) =>
        `M${String(index)} 0L${String(index + 1)} 0L${String(index + 1)} 1Z`,
    ).join("");
    const chain = Array.from(
      { length: 255 },
      (_, index) =>
        `<clipPath id="c${String(index + 1)}" clip-path="url(#c${String(index)})"><rect width="10" height="10"/></clipPath>`,
    ).join("");
    const { marks } = drawnPicture(
      svgOf(
        `<defs><clipPath id="c0"><path d="${corners}"/></clipPath>${chain}</defs><rect width="5" height="5" clip-path="url(#c255)"/>`,
      ),
    );

    expect(marks).toHaveLength(1);
  });

  test("a clip path that names itself is refused", () => {
    expect(() =>
      drawnPicture(
        svgOf(
          '<clipPath id="a" clip-path="url(#a)"><rect width="1" height="1"/></clipPath><rect width="5" height="5" clip-path="url(#a)"/>',
        ),
      ),
    ).toThrow("names itself");
  });

  test(
    "anything the reader does not know refuses the picture, at any depth",
    async () => {
      const unknown = fc.constantFrom(
        "<style>rect{fill:red}</style>",
        '<use href="#a"/>',
        '<defs><linearGradient id="a"/></defs>',
        '<rect width="5" height="5" style="fill:red"/>',
        '<rect width="5" height="5" opacity="0.5"/>',
        '<rect width="5" height="5" fill="url(#a)"/>',
        '<rect width="50%" height="5"/>',
        '<path d="M0 0l5 5"/>',
        '<path d="M0 0A5 5 0 0 1 9 9"/>',
        '<g transform="skewX(5)"><rect width="5" height="5"/></g>',
        '<rect width="5" height="5" clip-path="url(#missing)"/>',
        "<text><tspan>a<tspan>b</tspan></tspan></text>",
        "<text>a</text>",
        '<text stroke="red"><tspan>a</tspan></text>',
        '<g transform="scale()"><rect width="5" height="5"/></g>',
        '<rect width="5" height="5" stroke="red" stroke-miterlimit="0"/>',
        '<path d="L5 5"/>',
        '<rect width="5" height="5"><animate attributeName="x"/></rect>',
        '<image width="5" height="5" preserveAspectRatio="none" href="data:,"><g/></image>',
        '<clipPath id="unused"><g><rect width="1" height="1"/></g></clipPath>',
        '<defs><clipPath id="unused"><rect width="1" height="1"><set/></rect></clipPath></defs>',
        '<defs><clipPath id="unused"><path d="L5 5"/></clipPath></defs>',
        '<clipPath id="unused"><rect width="1" height="1" clip-path="url(#x)"/></clipPath>',
        '<clipPath id="unused" transform="scale()"><rect width="1" height="1"/></clipPath>',
        '<text fill="none"><tspan fill="red">a</tspan></text>',
        '<text font-size="0"><g/></text>',
      );
      await assertProperty(
        fc.property(
          unknown,
          fc.integer({ min: 0, max: 5 }),
          fc.boolean(),
          (content, depth, first) => {
            const known = '<rect width="5" height="5"/>';
            const body = first ? content + known : known + content;
            const picture = svgOf(
              "<g>".repeat(depth) + body + "</g>".repeat(depth),
            );
            expect(refusalOf(picture)).toBeString();
          },
        ),
        { id: "SVG picture refuses what it does not know", numRuns: 100 },
      );
    },
    propertyTestTimeout(20_000),
  );

  test(
    "every VML preview is drawn, in the colours a browser gives it",
    async () => {
      const NAMES = {
        green: [0, 128, 0],
        lime: [0, 255, 0],
        navy: [0, 0, 128],
        "#1a2": [0x11, 0xaa, 0x22],
        c0ffee: [0xc0, 0xff, 0xee],
      } as const;
      const shape = fc.record({
        tag: fc.constantFrom("rect", "roundrect", "oval"),
        color: fc.constantFrom(
          ...(Object.keys(NAMES) as (keyof typeof NAMES)[]),
        ),
        left: fc.integer({ min: 0, max: 100 }),
        width: fc.integer({ min: 1, max: 100 }),
        stroked: fc.boolean(),
      });
      const xmlOf = ({
        tag,
        color,
        left,
        width,
        stroked,
      }: ArbitraryValue<typeof shape>): string =>
        `<v:${tag} xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;left:${String(left)};top:0;width:${String(width)}pt;height:20pt" fillcolor="${color}" stroked="${stroked ? "t" : "f"}"/>`;
      const previewOf = (xml: string, group: boolean): string => {
        const element = parseXmlDocument(xml);
        if (element === null) {
          throw new Error("expected a shape");
        }
        const preview = group
          ? renderVmlGroupPreview(element)
          : renderStandaloneVmlPreview(element);
        if (preview.type !== "rendered") {
          throw new Error("expected a preview");
        }
        return preview.svg;
      };

      await assertProperty(
        fc.property(
          fc.array(shape, { minLength: 1, maxLength: 4 }),
          (shapes) => {
            const [first] = shapes;
            if (first === undefined) {
              return;
            }
            const alone = drawnPicture(previewOf(xmlOf(first), false));
            const group = drawnPicture(
              previewOf(
                `<v:group xmlns:v="urn:schemas-microsoft-com:vml" style="width:200pt;height:20pt" coordsize="200,20">${shapes.map(xmlOf).join("").replaceAll("pt;height:20pt", ";height:20")}</v:group>`,
                true,
              ),
            );
            expect(alone.marks).toHaveLength(1);
            expect(
              group.marks.map((mark) => mark.kind === "path" && mark.fill),
            ).toEqual(
              shapes.map(({ color }) => {
                const [r, g, b] = NAMES[color];
                return { r, g, b, a: 1 };
              }),
            );
          },
        ),
        { id: "VML previews are drawn from their SVG", numRuns: 100 },
      );
    },
    propertyTestTimeout(20_000),
  );

  test("a shape group is drawn with its text, turned and placed", () => {
    const drawing = parseXmlDocument(
      '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wp:inline><wp:extent cx="1905000" cy="952500"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wps:wsp><wps:spPr><a:xfrm><a:off x="952500" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:solidFill><a:srgbClr val="DBEDF3"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>',
    );
    const image =
      drawing === null
        ? null
        : parseGroupDrawing(drawing, standalonePreviewLedger());
    const { widthPx, heightPx, marks } = drawnPicture(
      decodeURIComponent(image?.src?.split(",").at(1) ?? ""),
    );

    expect([widthPx, heightPx]).toEqual([1000, 500]);
    expect(marks.map(({ kind }) => kind)).toEqual(["path", "text", "text"]);
    const lines = marks.filter((mark) => mark.kind === "text");
    expect(lines.map(({ run }) => run.text)).toEqual(["One", "Two"]);
    const [first, second] = lines;
    expect(first?.matrix.slice(0, 4).map((part) => Math.round(part))).toEqual([
      1, 0, 0, 1,
    ]);
    expect(first?.matrix[4]).toBeCloseTo(500, 3);
    // The default size, and one line of 1.15 between the two baselines.
    const fontSizePx = first?.run.fontSizePx ?? 0;
    expect(first?.matrix[5]).toBeCloseTo(fontSizePx, 3);
    expect((second?.matrix[5] ?? 0) - (first?.matrix[5] ?? 0)).toBeCloseTo(
      fontSizePx * 1.15,
      3,
    );
  });
});

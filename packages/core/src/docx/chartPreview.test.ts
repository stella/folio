import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { MediaFile } from "../types/document";
import { describedPreview } from "./__tests__/describedPreview";
import { parseChartPreview } from "./chartPreview";
import { MAX_PREVIEW_POINTS, MAX_PREVIEW_SHAPES } from "./diagramPreview";
import { parseDocx } from "./parser";
import { parseRelationships } from "./relsParser";
import { createEmptyDocx, repackDocx } from "./rezip";
import { parseRun } from "./runParser";
import { parseXmlDocument } from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

const NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const drawingXml = (namespace = NS) =>
  `<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="${namespace}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline><wp:extent cx="1000" cy="1000"/><a:graphic><a:graphicData uri="${namespace}"><c:chart r:id="rChart"/></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const relationships = parseRelationships(
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>`,
);
const xmlFile = (path: string, xml: string): [string, MediaFile] => [
  path,
  {
    path,
    filename: path.split("/").at(-1),
    mimeType: "application/xml",
    data: new TextEncoder().encode(xml).buffer,
  },
];
const cache = (name: "cat" | "val", values: readonly (string | number)[]) =>
  `<c:${name}><c:${name === "cat" ? "strRef" : "numRef"}><c:${name === "cat" ? "strCache" : "numCache"}><c:ptCount val="${values.length}"/>${values.map((value, index) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`).join("")}</c:${name === "cat" ? "strCache" : "numCache"}></c:${name === "cat" ? "strRef" : "numRef"}></c:${name}>`;
const indexedCache = (
  name: "cat" | "val",
  count: number,
  points: readonly (readonly [number, string | number])[],
) =>
  `<c:${name}><c:${name === "cat" ? "strRef" : "numRef"}><c:${name === "cat" ? "strCache" : "numCache"}><c:ptCount val="${count}"/>${points.map(([index, value]) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`).join("")}</c:${name === "cat" ? "strCache" : "numCache"}></c:${name === "cat" ? "strRef" : "numRef"}></c:${name}>`;
const series = (values: readonly (string | number)[], color = "4472C4") =>
  `<c:ser><c:spPr><a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="${color}"/></a:solidFill></c:spPr>${cache(
    "cat",
    values.map((_, index) => `C${index}`),
  )}${cache("val", values)}</c:ser>`;
const chart = (kind: string, body: string, namespace = NS) =>
  `<c:chartSpace xmlns:c="${namespace}"><c:chart><c:title><c:tx><c:rich><a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>Sample</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:${kind}>${body}</c:${kind}></c:plotArea></c:chart></c:chartSpace>`;
const preview = (
  xml: string,
  namespace = NS,
  extra: [string, MediaFile][] = [],
) => {
  const drawing = parseXmlDocument(drawingXml(namespace));
  if (!drawing) throw new Error("drawing did not parse");
  return parseChartPreview(
    drawing,
    relationships,
    new Map([xmlFile("word/charts/chart1.xml", xml), ...extra]),
  );
};

const parsedDrawing = (xml: string) => {
  const drawing = parseXmlDocument(xml);
  if (!drawing) throw new Error("drawing did not parse");
  return drawing;
};

const expectEmptyFrame = (image: ReturnType<typeof preview>): void => {
  expect(image?.preview?.kind).toBe("chart");
  expect(describedPreview(image)?.shapes).toEqual([]);
  expect(image?.size).toEqual({ width: 1000, height: 1000 });
};

describe("chart previews", () => {
  test("identifies the descriptor as a chart", () => {
    expect(preview(chart("barChart", series([1])))?.preview?.kind).toBe(
      "chart",
    );
  });

  test("column geometry uses a zero baseline and puts negative values below it", () => {
    const image = preview(
      chart(
        "barChart",
        `<c:barDir val="col"/><c:grouping val="clustered"/>${series([-5, 10])}`,
      ),
    );
    const shapes = describedPreview(image)?.shapes ?? [];
    expect(shapes).toHaveLength(2);
    expect(shapes[0]).toEqual({
      type: "rect",
      x: 123,
      y: 640.0000000000001,
      width: 344,
      height: 280,
      color: "4472C4",
    });
    expect(shapes[1]).toEqual({
      type: "rect",
      x: 553,
      y: 80,
      width: 344,
      height: 560.0000000000001,
      color: "4472C4",
    });
  });

  test.each([
    [
      "stacked bar",
      "barChart",
      `<c:barDir val="bar"/><c:grouping val="stacked"/>${series([2, 3])}${series([4, 1], "ED7D31")}`,
    ],
    ["line", "lineChart", series([1, 3, 2])],
    ["pie", "pieChart", series([1, 2, 3])],
    ["doughnut", "doughnutChart", series([1, 2, 3])],
  ])("renders a bounded %s chart", (_name, kind, body) => {
    const shapes = describedPreview(preview(chart(kind, body)))?.shapes ?? [];
    expect(shapes.length).toBeGreaterThan(0);
    expect(shapes.length).toBeLessThanOrEqual(MAX_PREVIEW_SHAPES);
    expect(
      shapes.every((shape) =>
        shape.type === "rect"
          ? shape.x >= 0 &&
            shape.y >= 0 &&
            shape.x + shape.width <= 1000 &&
            shape.y + shape.height <= 1000
          : shape.points.every(
              ({ x, y }) => x >= 0 && y >= 0 && x <= 1000 && y <= 1000,
            ),
      ),
    ).toBe(true);
  });

  test("uses a DrawingML picture from an AlternateContent fallback", () => {
    const run = parseXmlDocument(
      `<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="${NS}" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><mc:AlternateContent><mc:Choice Requires="c">${drawingXml()}</mc:Choice><mc:Fallback><w:drawing><wp:inline><wp:extent cx="10" cy="20"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rFallback"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Fallback></mc:AlternateContent></w:r>`,
    );
    if (!run) throw new Error("run did not parse");
    const rels = parseRelationships(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/><Relationship Id="rFallback" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fallback.png"/></Relationships>`,
    );
    const fallback: MediaFile = {
      path: "word/media/fallback.png",
      filename: "fallback.png",
      mimeType: "image/png",
      data: new ArrayBuffer(1),
      dataUrl: "data:image/png;base64,AA==",
    };
    const parsed = parseRun(
      run,
      null,
      null,
      rels,
      new Map([
        xmlFile("word/charts/chart1.xml", chart("barChart", series([1]))),
        [fallback.path, fallback],
      ]),
    );
    const content = parsed.content.at(0);
    expect(content?.type).toBe("drawing");
    if (content?.type !== "drawing")
      throw new Error("fallback was not a drawing");
    expect(content.image.src).toBe(fallback.dataUrl);
    expect(content.image.size).toEqual({ width: 1000, height: 1000 });
    expect(content.rawXml).toContain("mc:AlternateContent");
  });

  test("does not use a chart picture fill as a fallback preview", () => {
    const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/fill.png"/></Relationships>`;
    const image: MediaFile = {
      path: "word/media/fill.png",
      mimeType: "image/png",
      data: new ArrayBuffer(1),
      dataUrl: "data:image/png;base64,AA==",
    };
    const result = preview(
      chart(
        "barChart",
        `<c:spPr><a:blipFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rImage"/></a:blipFill></c:spPr>${series([1])}`,
      ),
      NS,
      [xmlFile("word/charts/_rels/chart1.xml.rels", rels), [image.path, image]],
    );
    expect(result?.src).toBeUndefined();
    expect(describedPreview(result)?.shapes).toHaveLength(1);
  });

  test("connects four line points without implicit markers", () => {
    const shapes =
      describedPreview(preview(chart("lineChart", series([1, 3, 2, 4]))))
        ?.shapes ?? [];
    expect(shapes).toHaveLength(1);
    const line = shapes.at(0);
    expect(line?.type).toBe("polyline");
    if (line?.type !== "polyline")
      throw new Error("line chart did not produce a polyline");
    expect(line.points).toHaveLength(4);
    for (const [index, expected] of [
      [80, 900],
      [360, 366.6667],
      [640, 633.3333],
      [920, 100],
    ].entries()) {
      expect(line.points.at(index)?.x).toBeCloseTo(expected[0]!, 3);
      expect(line.points.at(index)?.y).toBeCloseTo(expected[1]!, 3);
    }
  });

  test("draws no marks when polyline points exceed the descriptor bound", () => {
    const values = Array.from({ length: 64 }, (_unused, index) => index + 1);
    const seriesCount = Math.floor(MAX_PREVIEW_POINTS / values.length) + 1;
    expectEmptyFrame(
      preview(
        chart(
          "lineChart",
          Array.from({ length: seriesCount }, () => series(values)).join(""),
        ),
      ),
    );
  });

  test("keeps sparse cache positions and breaks lines across missing values", () => {
    const caches = `${indexedCache("cat", 3, [
      [0, "A"],
      [1, "B"],
      [2, "C"],
    ])}${indexedCache("val", 3, [
      [0, 1],
      [2, 2],
    ])}`;
    const bars = describedPreview(
      preview(
        chart("barChart", `<c:barDir val="col"/><c:ser>${caches}</c:ser>`),
      ),
    )?.shapes;
    expect(bars).toHaveLength(2);
    expect(
      bars?.map((shape) => (shape.type === "rect" ? shape.x : null)),
    ).toEqual([108.66666666666667, 682]);

    const lines = describedPreview(
      preview(
        chart(
          "lineChart",
          `<c:ser><c:marker><c:symbol val="circle"/></c:marker>${caches}</c:ser>`,
        ),
      ),
    )?.shapes;
    expect(lines).toHaveLength(2);
    expect(lines?.every((shape) => shape.type === "rect")).toBe(true);
  });

  test("associates out-of-order cache points by index", () => {
    const caches = `${indexedCache("cat", 3, [
      [2, "C"],
      [0, "A"],
      [1, "B"],
    ])}${indexedCache("val", 3, [
      [2, 3],
      [0, 1],
      [1, 2],
    ])}`;
    const shapes = describedPreview(
      preview(chart("lineChart", `<c:ser>${caches}</c:ser>`)),
    )?.shapes;
    const line = shapes?.at(0);
    expect(line?.type).toBe("polyline");
    if (line?.type !== "polyline")
      throw new Error("line chart did not produce a polyline");
    expect(line.points.map(({ y }) => y)).toEqual([
      900, 500, 99.99999999999997,
    ]);
  });

  test.each([
    indexedCache("val", 2, [[2, 1]]),
    indexedCache("val", 2, [
      [0, 1],
      [0, 2],
    ]),
  ])("draws no marks for an invalid cache index", (values) => {
    const categories = indexedCache("cat", 2, [
      [0, "A"],
      [1, "B"],
    ]);
    expectEmptyFrame(
      preview(chart("barChart", `<c:ser>${categories}${values}</c:ser>`)),
    );
  });

  test("pie sectors start at twelve o'clock and use proportional angles", () => {
    const shapes =
      describedPreview(preview(chart("pieChart", series([1, 1, 2]))))?.shapes ??
      [];
    expect(
      shapes.map((shape) =>
        shape.type === "polygon" ? shape.points.at(0) : null,
      ),
    ).toEqual([
      { x: 500, y: 80 },
      { x: 920, y: 500 },
      { x: 500, y: 920 },
    ]);
  });

  test("doughnut geometry stays outside the authored hole", () => {
    const shapes =
      describedPreview(
        preview(
          chart("doughnutChart", `${series([1, 1])}<c:holeSize val="60"/>`),
        ),
      )?.shapes ?? [];
    for (const shape of shapes)
      if (shape.type === "polygon")
        for (const point of shape.points) {
          expect(
            Math.hypot(point.x - 500, point.y - 500),
          ).toBeGreaterThanOrEqual(252 - 0.000001);
        }
  });

  test("draws no marks without caches and for non-finite values", () => {
    expectEmptyFrame(preview(chart("barChart", `<c:ser/>`)));
    expectEmptyFrame(preview(chart("barChart", series(["NaN"]))));
    expectEmptyFrame(preview(chart("barChart", series(["Infinity"]))));
  });

  test.each(["areaChart", "scatterChart", "bar3DChart"])(
    "keeps the frame of a %s, which draws no marks yet",
    (kind) => {
      expectEmptyFrame(preview(chart(kind, series([1, 2]))));
    },
  );

  test("keeps the frame when the chart part is missing", () => {
    expectEmptyFrame(
      parseChartPreview(parsedDrawing(drawingXml()), relationships, new Map()),
    );
  });

  test("a drawing that is not a chart is not given a frame", () => {
    expect(
      parseChartPreview(
        parsedDrawing(
          drawingXml().replace(
            `<c:chart r:id="rChart"/>`,
            `<c:notAChart r:id="rChart"/>`,
          ),
        ),
        relationships,
        new Map(),
      ),
    ).toBeNull();
  });

  test("draws no marks when chart settings produce non-finite geometry", () => {
    expectEmptyFrame(
      preview(
        chart(
          "pieChart",
          `${series([1, 2])}<c:firstSliceAng val="9999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999999"/>`,
        ),
      ),
    );
  });

  test("caps oversized cached charts", () => {
    const manySeries = Array.from({ length: 40 }, (_, index) =>
      series(Array.from({ length: 100 }, () => index + 1)),
    ).join("");
    expect(
      describedPreview(
        preview(chart("barChart", `<c:barDir val="col"/>${manySeries}`)),
      )?.shapes.length,
    ).toBe(MAX_PREVIEW_SHAPES);
  });

  test("recognises the strict chart namespace", () => {
    const strict = "http://purl.oclc.org/ooxml/drawingml/chart";
    expect(
      describedPreview(
        preview(chart("lineChart", series([1, 2]), strict), strict),
      )?.shapes.length,
    ).toBe(1);
  });

  test("finite cached series always stay inside the extent and never throw", async () => {
    await fc.assert(
      fc.property(
        fc.constantFrom("barChart", "lineChart", "pieChart", "doughnutChart"),
        fc.array(fc.double({ noNaN: true, noDefaultInfinity: true }), {
          minLength: 1,
          maxLength: 32,
        }),
        (kind, values) => {
          const body = `${kind === "barChart" ? '<c:barDir val="col"/><c:grouping val="stacked"/>' : ""}${series(values)}${kind === "barChart" ? series(values, "ED7D31") : ""}`;
          const shapes =
            describedPreview(preview(chart(kind, body)))?.shapes ?? [];
          return shapes.every((shape) =>
            shape.type === "rect"
              ? [shape.x, shape.y, shape.width, shape.height].every(
                  Number.isFinite,
                ) &&
                shape.x >= 0 &&
                shape.y >= 0 &&
                shape.x + shape.width <= 1000.000001 &&
                shape.y + shape.height <= 1000.000001
              : shape.points.every(
                  ({ x, y }) =>
                    Number.isFinite(x) &&
                    Number.isFinite(y) &&
                    x >= 0 &&
                    y >= 0 &&
                    x <= 1000.000001 &&
                    y <= 1000.000001,
                ),
          );
        },
      ),
      propertyConfig({ numRuns: 100 }),
    );
  });

  test.each([Number.MAX_VALUE, Number.MIN_VALUE])(
    "keeps extreme finite values within the extent",
    (value) => {
      for (const [kind, body] of [
        ["pieChart", series([value, value])],
        ["lineChart", series([value, value / 2 || value])],
        [
          "barChart",
          `<c:barDir val="col"/><c:grouping val="stacked"/>${series([value])}${series([value], "ED7D31")}`,
        ],
      ] as const) {
        const shapes =
          describedPreview(preview(chart(kind, body)))?.shapes ?? [];
        expect(
          shapes.every((shape) =>
            shape.type === "rect"
              ? [shape.x, shape.y, shape.width, shape.height].every(
                  Number.isFinite,
                )
              : shape.points.every(
                  ({ x, y }) => Number.isFinite(x) && Number.isFinite(y),
                ),
          ),
        ).toBe(true);
      }
    },
  );
  test("round-trips chart XML and chart relationships unchanged", async () => {
    const chartXml = chart(
      "barChart",
      `<c:barDir val="col"/><c:grouping val="clustered"/>${series([1, 2])}`,
    );
    const chartRels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/chart.png"/></Relationships>`;
    const zip = await ZipArchive.read(await createEmptyDocx());
    zip.set(
      "word/document.xml",
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="${NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r>${drawingXml()}</w:r></w:p><w:sectPr/></w:body></w:document>`,
    );
    zip.set(
      "word/_rels/document.xml.rels",
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>`,
    );
    zip.set("word/charts/chart1.xml", chartXml);
    zip.set("word/charts/_rels/chart1.xml.rels", chartRels);
    zip.set("word/media/chart.png", new Uint8Array([0]));
    const source = (await zip.generate({ compression: "store" })).buffer;
    const saved = await repackDocx(
      await parseDocx(source, { preloadFonts: false }),
      {
        updateModifiedDate: false,
      },
    );
    const result = await ZipArchive.read(saved);
    expect(await result.entry("word/charts/chart1.xml")?.text()).toBe(chartXml);
    expect(
      await result.entry("word/charts/_rels/chart1.xml.rels")?.text(),
    ).toBe(chartRels);
  });
});

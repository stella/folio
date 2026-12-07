/**
 * `rendersAsAbsentReference` against folio's own layout.
 *
 * For a generated section (margins, distances, title page, odd and even
 * pages, an earlier section) and default paragraph style, the same document
 * is laid out twice: once with the slot unreferenced, once referencing an
 * empty story. Wherever the predicate admits the reference, both must lay out
 * alike: the same pages and body fragments, the same ink in every page's
 * header and footer, and the same body edges once the editor clears the
 * header and footer (`bodyMarginsClearHeaderFooter`).
 */
import { afterAll, beforeAll, expect, test } from "bun:test";
import fc from "fast-check";

import { coverageSample } from "../../../../test/property-coverage";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createDocx } from "../docx/rezip";
import { installHeadlessMeasureProvider } from "../fonts/headlessMeasure";
import { layoutDocxHeadless } from "../headless-layout";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import type { HeaderFooterContent, Page } from "../layout-engine/types";
import { selectSectionHeaderFooterRIds } from "../layout-painter/renderPage";
import type {
  BlockContent,
  Document,
  DocumentSettings,
  HeaderFooter,
  HeaderFooterType,
  LineSpacingRule,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import {
  type HeaderFooterKind,
  rendersAsAbsentReference,
} from "./headerFooterPresence";

const ARIMO = new URL(
  "../../../fonts/fonts/arimo/files/arimo-latin-400-normal.woff",
  import.meta.url,
);
const EMPTY = "rId_empty";
const EARLIER = "rId_earlier";

let restore = getMeasureProvider();
beforeAll(async () => {
  restore = getMeasureProvider();
  const face = new Uint8Array(await Bun.file(ARIMO).arrayBuffer());
  installHeadlessMeasureProvider({ load: () => [face] });
});
afterAll(() => setMeasureProvider(restore));

type Configuration = {
  kind: HeaderFooterKind;
  type: HeaderFooterType;
  titlePg: boolean;
  evenAndOddHeaders: boolean;
  earlier: boolean;
  margin: number;
  distance: number;
  fontSize: number;
  spaceAfter: number;
  line: { rule: LineSpacingRule; value: number };
};

const configurations = fc.record({
  kind: fc.constantFrom<HeaderFooterKind>("header", "footer"),
  type: fc.constantFrom<HeaderFooterType>("default", "first", "even"),
  titlePg: fc.boolean(),
  evenAndOddHeaders: fc.boolean(),
  earlier: fc.boolean(),
  margin: fc.integer({ min: -1440, max: 2160 }),
  distance: fc.integer({ min: 0, max: 1440 }),
  fontSize: fc.integer({ min: 16, max: 72 }),
  spaceAfter: fc.integer({ min: 0, max: 600 }),
  line: fc.oneof(
    fc.record({
      rule: fc.constant<LineSpacingRule>("auto"),
      value: fc.integer({ min: 240, max: 480 }),
    }),
    fc.record({
      rule: fc.constantFrom<LineSpacingRule>("exact", "atLeast"),
      value: fc.integer({ min: 120, max: 960 }),
    }),
  ),
});

const textParagraph = (
  text: string,
  pageBreakBefore = false,
): BlockContent => ({
  type: "paragraph",
  ...(pageBreakBefore && { formatting: { pageBreakBefore } }),
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const part = (
  kind: HeaderFooterKind,
  type: HeaderFooterType,
  content: BlockContent[],
): HeaderFooter => ({ type: kind, hdrFtrType: type, content });

/** The document, with the slot unreferenced or referencing an empty story. */
const documentOf = (
  configuration: Configuration,
  referenced: boolean,
): Document => {
  const { kind, type, earlier } = configuration;
  const document = createEmptyDocument();
  const parts = new Map<string, HeaderFooter>();
  if (referenced)
    parts.set(EMPTY, part(kind, type, [{ type: "paragraph", content: [] }]));
  if (earlier) parts.set(EARLIER, part(kind, type, [textParagraph("Earlier")]));
  const referencesOf = (rId: string) =>
    kind === "header"
      ? { headerReferences: [{ type, rId }] }
      : { footerReferences: [{ type, rId }] };
  const geometry =
    kind === "header"
      ? {
          marginTop: configuration.margin,
          headerDistance: configuration.distance,
        }
      : {
          marginBottom: configuration.margin,
          footerDistance: configuration.distance,
        };
  const final = {
    ...document.package.document.finalSectionProperties,
    ...geometry,
    ...(configuration.titlePg && { titlePg: true }),
    ...(referenced && referencesOf(EMPTY)),
  };
  const content: BlockContent[] = [
    {
      ...textParagraph("One"),
      ...(earlier && {
        sectionProperties: {
          ...document.package.document.finalSectionProperties,
          ...referencesOf(EARLIER),
        },
      }),
    },
    textParagraph("Two", true),
    textParagraph("Three", true),
  ];
  const settings: DocumentSettings = document.package.settings ?? {
    defaultTabStop: 720,
  };
  settings.evenAndOddHeaders = configuration.evenAndOddHeaders;
  return {
    ...document,
    package: {
      ...document.package,
      ...(kind === "header" ? { headers: parts } : { footers: parts }),
      settings,
      styles: {
        docDefaults: {
          rPr: { fontSize: configuration.fontSize },
          pPr: {
            spaceAfter: configuration.spaceAfter,
            lineSpacing: configuration.line.value,
            lineSpacingRule: configuration.line.rule,
          },
        },
        styles: [
          {
            styleId: "Normal",
            type: "paragraph",
            name: "Normal",
            default: true,
          },
        ],
      },
      document: {
        ...document.package.document,
        content,
        finalSectionProperties: final,
      },
    },
  };
};

type FlowRun = Extract<
  HeaderFooterContent["blocks"][number],
  { kind: "paragraph" }
>["runs"][number];

/** What a run draws: its text, or its kind for anything else. */
const runInk = (run: FlowRun): string[] => {
  if (run.kind !== "text") return [run.kind];
  return run.text === "" ? [] : [run.text];
};

/** What a header or footer draws: its text and non-text runs, in order. */
const inkOf = (content: HeaderFooterContent | undefined): string[] =>
  (content?.blocks ?? []).flatMap((block) =>
    block.kind === "paragraph" ? block.runs.flatMap(runInk) : [block.kind],
  );

/** The body edge the editor gives a page once its header or footer is cleared. */
const clearedEdge = (
  edge: number,
  distance: number | undefined,
  content: HeaderFooterContent | undefined,
): number =>
  edge < 0
    ? -edge
    : Math.max(
        edge,
        content
          ? (distance ?? 0) + (content.marginPushBottom ?? content.height)
          : 0,
      );

type PageView = {
  geometry: unknown;
  headerInk: string[];
  footerInk: string[];
  top: number;
  bottom: number;
};

const pagesOf = async (document: Document): Promise<PageView[]> => {
  const laid = await layoutDocxHeadless(await createDocx(document), {
    now: new Date(0),
  });
  if (laid.isErr()) throw laid.error;
  const { headerContentByRId, footerContentByRId } = laid.value.furniture;
  return laid.value.layout.pages.map((page: Page) => {
    const { headerRId, footerRId } = selectSectionHeaderFooterRIds(page);
    const header =
      headerRId === undefined ? undefined : headerContentByRId?.get(headerRId);
    const footer =
      footerRId === undefined ? undefined : footerContentByRId?.get(footerRId);
    return {
      geometry: {
        size: page.size,
        margins: page.margins,
        fragments: page.fragments.map(({ kind, x, y, width }) => ({
          kind,
          x,
          y,
          width,
        })),
      },
      headerInk: inkOf(header),
      footerInk: inkOf(footer),
      top: clearedEdge(page.margins.top, page.margins.header, header),
      bottom: clearedEdge(page.margins.bottom, page.margins.footer, footer),
    };
  });
};

/** Whether the predicate admits the configuration's empty reference. */
const admits = (configuration: Configuration): boolean => {
  const referenced = documentOf(configuration, true);
  return rendersAsAbsentReference({
    document: referenced,
    section: referenced.package.document.finalSectionProperties ?? {},
    slot: { kind: configuration.kind, type: configuration.type },
    relationshipId: EMPTY,
    styles: referenced,
  });
};

test("the generator reaches both admitted and refused configurations", () => {
  const decisions = new Set(
    coverageSample(configurations, 60).map((configuration) =>
      admits(configuration),
    ),
  );
  expect([...decisions].toSorted()).toEqual([false, true]);
});

test(
  "an admitted empty reference lays out as no reference",
  async () => {
    await fc.assert(
      fc.asyncProperty(configurations, async (configuration) => {
        if (!admits(configuration)) return;
        const referenced = documentOf(configuration, true);
        const [absent, empty] = await Promise.all([
          pagesOf(documentOf(configuration, false)),
          pagesOf(referenced),
        ]);
        expect(empty).toEqual(absent);
      }),
      propertyConfig({ numRuns: 60 }),
    );
  },
  propertyTestTimeout(120_000),
);

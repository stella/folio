/**
 * `exportDocxToPdf` depends only on its arguments: the same package and the
 * same options give the same PDF bytes, whatever the process's clock, time
 * zone or locale. A header `DATE` or `TIME` field is the one place a layout
 * reads a clock, so every generated package puts one there, and the property
 * also holds the PDF to painting that field at the text its layout measured.
 */
import { afterEach, describe, expect, setSystemTime, test } from "bun:test";
import fc from "fast-check";
import { createHash } from "node:crypto";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../test/property-testing";
import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../../../test/subprocess";
import { buildDisplayList } from "./display-list/build/buildDisplayList";
import type { DisplayGlyphRun, DisplayPrimitive } from "./display-list/types";
import { exportDocxToPdf, type ExportDocxToPdfOptions } from "./export-pdf";
import {
  DEFAULT_FIELD_LOCALE,
  DEFAULT_FIELD_TIME_ZONE,
} from "./fields/fieldClock";
import { installHeadlessMeasureProvider } from "./fonts/headlessMeasure";
import { layoutDocxHeadless } from "./headless-layout";
import type { FieldRun } from "./layout-engine/types";

const WORDPROCESSING =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";

const FIELD_INSTRUCTIONS = [
  'DATE \\@ "MMMM d, yyyy"',
  'DATE \\@ "dddd"',
  'TIME \\@ "HH:mm:ss"',
  'TIME \\@ "h:mm am/pm"',
  "DATE",
  "TIME",
] as const;

const ALIGNMENTS = ["left", "center", "right"] as const;

const HEADER_RELATIONSHIP = "rId7";

const TIME_ZONES = [
  "UTC",
  "Europe/Prague",
  "Pacific/Kiritimati",
  "America/Los_Angeles",
  "Asia/Kolkata",
] as const;

const LOCALES = ["en-US", "cs-CZ", "de-DE", "ja-JP"] as const;

type HeaderField = {
  readonly instruction: (typeof FIELD_INSTRUCTIONS)[number];
  readonly alignment: (typeof ALIGNMENTS)[number];
};

const escapeAttribute = (value: string): string =>
  value.replaceAll("&", "&amp;").replaceAll('"', "&quot;");

/** A one-page package whose default header holds `field` between two words. */
const packageWithHeaderField = async ({
  instruction,
  alignment,
}: HeaderField): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${RELATIONSHIPS}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="${HEADER_RELATIONSHIP}" Type="${RELATIONSHIPS}/header" Target="header1.xml"/></Relationships>`,
  );
  zip.set(
    "word/header1.xml",
    `<w:hdr xmlns:w="${WORDPROCESSING}"><w:p><w:pPr><w:jc w:val="${alignment}"/></w:pPr>` +
      `<w:r><w:t xml:space="preserve">Issued </w:t></w:r>` +
      `<w:fldSimple w:instr=" ${escapeAttribute(instruction)} "><w:r><w:t>1</w:t></w:r></w:fldSimple>` +
      `<w:r><w:t xml:space="preserve"> here</w:t></w:r></w:p></w:hdr>`,
  );
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${WORDPROCESSING}" xmlns:r="${RELATIONSHIPS}"><w:body>` +
      `<w:p><w:r><w:t>Body</w:t></w:r></w:p>` +
      `<w:sectPr><w:headerReference w:type="default" r:id="${HEADER_RELATIONSHIP}"/></w:sectPr>` +
      `</w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

type ClockOptions = Pick<
  ExportDocxToPdfOptions,
  "timestamp" | "timeZone" | "locale"
>;

const digestOf = async (
  input: ArrayBuffer,
  options: ClockOptions,
): Promise<string> => {
  const exported = await exportDocxToPdf(input, {
    fonts: { load: () => [] },
    ...options,
  });
  if (exported.isErr()) {
    throw exported.error;
  }
  return createHash("sha256").update(exported.value.bytes).digest("hex");
};

const glyphRunsOf = (
  primitives: readonly DisplayPrimitive[],
): DisplayGlyphRun[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return [primitive];
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        return glyphRunsOf(primitive.children);
      default:
        return [];
    }
  });

type HeaderFieldTexts = { readonly measured: string; readonly painted: string };

/**
 * The header field's text as the layout measured it and as the display list
 * the PDF is written from paints it. The field paints between the runs that
 * end at its start and start at its end; its own glyphs name no model range.
 */
const headerFieldTexts = async (
  input: ArrayBuffer,
  { timestamp, timeZone, locale }: ClockOptions,
): Promise<HeaderFieldTexts> => {
  installHeadlessMeasureProvider({ load: () => [] });
  const laidOut = await layoutDocxHeadless(input, {
    pageGap: 0,
    clock: {
      instant: new Date(timestamp),
      timeZone: timeZone ?? DEFAULT_FIELD_TIME_ZONE,
      locale: locale ?? DEFAULT_FIELD_LOCALE,
    },
  });
  if (laidOut.isErr()) {
    throw laidOut.error;
  }
  const { layout, blockLookup, documentFeatures, furniture, embeddedFonts } =
    laidOut.value;
  const header = furniture.headerContentByRId?.get(HEADER_RELATIONSHIP);
  const field = header?.blocks
    .flatMap((block) => (block.kind === "paragraph" ? block.runs : []))
    .find((run): run is FieldRun => run.kind === "field");
  if (field?.pmStart === undefined || field.pmEnd === undefined) {
    return expect.unreachable("the header holds no field run");
  }
  const measured = header?.fieldValues.get(field.pmStart);
  expect(measured?.type).toBe("fixed");
  const list = buildDisplayList({
    layout,
    blockLookup,
    documentFeatures,
    ...furniture,
    embeddedFonts,
  });
  const runs = glyphRunsOf(list.pages.at(0)?.primitives ?? []);
  const inHeader = (run: DisplayGlyphRun): boolean =>
    run.pmRange?.story.kind === "header";
  const before = runs.findIndex(
    (run) => inHeader(run) && run.pmRange?.end === field.pmStart,
  );
  const after = runs.findIndex(
    (run) => inHeader(run) && run.pmRange?.start === field.pmEnd,
  );
  expect(before).toBeGreaterThanOrEqual(0);
  expect(after).toBeGreaterThan(before);
  return {
    measured: measured?.type === "fixed" ? measured.text : "",
    painted: runs
      .slice(before + 1, after)
      .map((run) => run.text)
      .join(""),
  };
};

const instantArbitrary = fc.date({
  min: new Date("2000-01-01T00:00:00.000Z"),
  max: new Date("2099-12-31T23:59:59.999Z"),
  noInvalidDate: true,
});

const clockOptionsArbitrary: fc.Arbitrary<ClockOptions> = fc.record(
  {
    timestamp: instantArbitrary.map((date) => date.toISOString()),
    timeZone: fc.constantFrom(...TIME_ZONES),
    locale: fc.constantFrom(...LOCALES),
  },
  { requiredKeys: ["timestamp"] },
);

const headerFieldArbitrary: fc.Arbitrary<HeaderField> = fc.record({
  instruction: fc.constantFrom(...FIELD_INSTRUCTIONS),
  alignment: fc.constantFrom(...ALIGNMENTS),
});

afterEach(() => setSystemTime());

describe("a PDF export depends only on its arguments", () => {
  test(
    "the same package and options give the same bytes at any process time",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          headerFieldArbitrary,
          clockOptionsArbitrary,
          instantArbitrary,
          instantArbitrary,
          async (field, options, firstRun, secondRun) => {
            const input = await packageWithHeaderField(field);
            setSystemTime(firstRun);
            const first = await digestOf(input, options);
            setSystemTime(secondRun);
            const second = await digestOf(input, options);
            setSystemTime();
            expect(second).toBe(first);
            const { measured, painted } = await headerFieldTexts(
              input,
              options,
            );
            expect(painted).toBe(measured);
          },
        ),
        { id: "export-pdf/clock-independent-bytes", numRuns: 25 },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "the same package and options give the same bytes in any process time zone and locale",
    async () => {
      const field: HeaderField = {
        instruction: "TIME",
        alignment: "center",
      };
      const options: ClockOptions = {
        timestamp: "2026-06-08T23:30:45.000Z",
        timeZone: "Europe/Prague",
        locale: "cs-CZ",
      };
      const directory = await mkdtemp(join(tmpdir(), "export-pdf-clock-"));
      try {
        const packagePath = join(directory, "header-field.docx");
        await Bun.write(packagePath, await packageWithHeaderField(field));
        const child = join(
          import.meta.dir,
          "__tests__",
          "exportPdfDigest.child.ts",
        );
        const digests = [
          { TZ: "Pacific/Kiritimati", LANG: "ja_JP.UTF-8" },
          { TZ: "America/Los_Angeles", LANG: "de_DE.UTF-8" },
        ].map((environment) => {
          const exited = expectExited(
            runChild(
              [process.execPath, child, packagePath, JSON.stringify(options)],
              {
                env: {
                  ...process.env,
                  ...environment,
                  LC_ALL: environment.LANG,
                },
              },
            ),
          );
          expect(exited.stderr).toBe("");
          expect(exited.exitCode).toBe(0);
          return exited.stdout;
        });
        expect(digests.at(1)).toBe(digests.at(0));
        expect(digests.at(0)).toBe(
          await digestOf(await packageWithHeaderField(field), options),
        );
      } finally {
        await rm(directory, { recursive: true, force: true });
      }
    },
    subprocessTestTimeout(2),
  );
});

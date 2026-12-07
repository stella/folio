import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";

import { ZipArchive } from "@stll/docx-core/zip";

import { encodeUtf16LE } from "../../utils/textEncoding";
import { compoundFileWithoutPackage } from "../encryption/__tests__/compoundFiles";
import { createEmptyDocx } from "../rezip";
import type {
  FolioDocxConformanceCheckId,
  FolioDocxConformanceReport,
} from "./validateDocxConformance";
import {
  FOLIO_DOCX_CONFORMANCE_PROFILE,
  FOLIO_DOCX_CONFORMANCE_REPORT_VERSION,
  validateDocxConformance,
} from "./validateDocxConformance";

const ENCRYPTED_FIXTURE_PATH = join(
  import.meta.dir,
  "..",
  "encryption",
  "fixtures",
  "encrypted-agile-example.docx",
);

const checkStatus = (
  report: FolioDocxConformanceReport,
  id: FolioDocxConformanceCheckId,
) => report.checks.find((check) => check.id === id)?.status;

type MutatePackage = (zip: ZipArchive) => void;

const mutateEmptyPackage = async (
  mutate: MutatePackage,
): Promise<Uint8Array> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  mutate(zip);
  return await zip.generate({ compression: "store" });
};

describe("validateDocxConformance", () => {
  test("reports the exact profile and unverified dimensions for a supported package", async () => {
    const report = await validateDocxConformance(await createEmptyDocx());

    expect(report).toMatchObject({
      version: FOLIO_DOCX_CONFORMANCE_REPORT_VERSION,
      profile: FOLIO_DOCX_CONFORMANCE_PROFILE,
      status: "conformant",
      conformanceClass: "transitional",
      issues: [],
    });
    expect(report.checks.every(({ status }) => status === "passed")).toBe(true);
    expect(report.unverifiedStandardsDimensions).toEqual([
      "complete-schema-constraints",
      "markup-compatibility-processing",
      "consumer-specific-rendering",
    ]);
  });

  test("fails a malformed XML part and does not run semantic checks", async () => {
    const bytes = await mutateEmptyPackage((zip) => {
      zip.set("word/document.xml", "<w:document>");
    });

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("invalid");
    expect(checkStatus(report, "xml-well-formedness")).toBe("failed");
    expect(checkStatus(report, "package-roots")).toBe("not-run");
    expect(report.issues).toContainEqual({
      check: "xml-well-formedness",
      code: "xml-not-well-formed",
      message: "An XML package part is not well formed.",
      severity: "error",
      part: "word/document.xml",
    });
  });

  test("reads an XML part written in UTF-16 with a byte order mark", async () => {
    const utf16 = (xml: string): Uint8Array =>
      Uint8Array.from([0xff, 0xfe, ...encodeUtf16LE(xml)]);
    const wellFormed = await mutateEmptyPackage((zip) => {
      zip.set(
        "customXml/item1.xml",
        utf16(
          '<?xml version="1.0" encoding="utf-16"?><b:Sources xmlns:b="urn:example:sources"/>',
        ),
      );
    });
    expect(
      checkStatus(
        await validateDocxConformance(wellFormed),
        "xml-well-formedness",
      ),
    ).toBe("passed");

    const malformed = await mutateEmptyPackage((zip) => {
      zip.set("customXml/item1.xml", utf16("<b:Sources>"));
    });
    const report = await validateDocxConformance(malformed);
    expect(checkStatus(report, "xml-well-formedness")).toBe("failed");
    expect(report.issues.at(0)).toMatchObject({
      code: "xml-not-well-formed",
      part: "customXml/item1.xml",
    });
  });

  test("rejects document type declarations in XML package parts", async () => {
    const bytes = await mutateEmptyPackage((zip) => {
      zip.set("custom.xml", "<!DOCTYPE root [<!ELEMENT root EMPTY>]><root/>");
    });

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("invalid");
    expect(report.issues.at(0)).toMatchObject({
      check: "xml-well-formedness",
      code: "xml-doctype-forbidden",
      part: "custom.xml",
    });
  });

  test.each(["<root>&custom;</root>", "<root>&#0;</root>"])(
    "rejects invalid entity references in XML package parts: %s",
    async (xml) => {
      const bytes = await mutateEmptyPackage((zip) => {
        zip.set("custom.xml", xml);
      });

      const report = await validateDocxConformance(bytes);

      expect(report.status).toBe("invalid");
      expect(checkStatus(report, "xml-well-formedness")).toBe("failed");
      expect(checkStatus(report, "package-roots")).toBe("not-run");
      expect(report.issues).toContainEqual({
        check: "xml-well-formedness",
        code: "xml-not-well-formed",
        message: "An XML package part contains an invalid entity reference.",
        severity: "error",
        part: "custom.xml",
      });
    },
  );

  test("fails missing required parts with their package paths", async () => {
    const bytes = await mutateEmptyPackage((zip) => {
      zip.delete("_rels/.rels");
    });

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("invalid");
    expect(checkStatus(report, "required-parts")).toBe("failed");
    expect(report.issues).toContainEqual({
      check: "required-parts",
      code: "required-part-missing",
      message: "A required package part is missing.",
      severity: "error",
      part: "_rels/.rels",
    });
  });

  test("fails an invalid main document package binding", async () => {
    const bytes = await mutateEmptyPackage((zip) => {
      zip.set(
        "_rels/.rels",
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
      );
    });

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("invalid");
    expect(checkStatus(report, "package-roots")).toBe("failed");
    expect(report.issues.some(({ part }) => part === "_rels/.rels")).toBe(true);
  });

  test("accepts prefixed package vocabulary roots", async () => {
    const bytes = await mutateEmptyPackage((zip) => {
      zip.set(
        "[Content_Types].xml",
        `<ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types">
          <ct:Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
        </ct:Types>`,
      );
      zip.set(
        "_rels/.rels",
        `<r:Relationships xmlns:r="http://schemas.openxmlformats.org/package/2006/relationships">
          <r:Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
        </r:Relationships>`,
      );
    });

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("conformant");
    expect(checkStatus(report, "package-roots")).toBe("passed");
  });

  test("accepts a package-root-relative main document target", async () => {
    const bytes = await mutateEmptyPackage((zip) => {
      zip.set(
        "_rels/.rels",
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/word/document.xml"/>
        </Relationships>`,
      );
    });

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("conformant");
    expect(checkStatus(report, "package-roots")).toBe("passed");
  });

  test("reports an unknown main document namespace as indeterminate", async () => {
    const bytes = await mutateEmptyPackage((zip) => {
      zip.set(
        "word/document.xml",
        '<x:document xmlns:x="urn:example"><x:body><x:p/></x:body></x:document>',
      );
    });

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("indeterminate");
    expect(report.conformanceClass).toBe("unknown");
    expect(checkStatus(report, "conformance-class")).toBe("indeterminate");
    expect(report.issues).toContainEqual({
      check: "conformance-class",
      code: "conformance-class-unknown",
      message:
        "The main document namespace does not identify a supported conformance class.",
      severity: "warning",
      part: "word/document.xml",
    });
  });

  test("reports encrypted containers as indeterminate before archive loading", async () => {
    const report = await validateDocxConformance(
      new Uint8Array(readFileSync(ENCRYPTED_FIXTURE_PATH)),
    );

    expect(report.status).toBe("indeterminate");
    expect(checkStatus(report, "archive-safety")).toBe("indeterminate");
    expect(checkStatus(report, "required-parts")).toBe("not-run");
  });

  test("fails a compound file without an encrypted package as a legacy container", async () => {
    const report = await validateDocxConformance(compoundFileWithoutPackage());

    expect(report.status).toBe("invalid");
    expect(checkStatus(report, "archive-safety")).toBe("failed");
    expect(report.issues.at(0)?.code).toBe("legacy-container");
  });

  test("leaves a compound file that does not read indeterminate, not legacy", async () => {
    const report = await validateDocxConformance(
      new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]),
    );

    expect(report.status).toBe("indeterminate");
    expect(checkStatus(report, "archive-safety")).toBe("indeterminate");
    expect(report.issues.at(0)?.code).toBe("encrypted-container");
  });

  test("fails packages that exceed configured archive limits", async () => {
    const report = await validateDocxConformance(await createEmptyDocx(), {
      archive: { maxEntries: 1 },
    });

    expect(report.status).toBe("invalid");
    expect(checkStatus(report, "archive-safety")).toBe("failed");
    expect(report.issues.at(0)?.code).toBe("archive-too-many-entries");
  });

  test("fails packages whose parts pass the compression-ratio limit", async () => {
    const zip = await ZipArchive.read(await createEmptyDocx());
    zip.set(
      "word/header1.xml",
      `<w:hdr>${"x".repeat(5 * 1024 * 1024)}</w:hdr>`,
    );
    const bytes = await zip.generate();

    const report = await validateDocxConformance(bytes);

    expect(report.status).toBe("invalid");
    expect(checkStatus(report, "archive-safety")).toBe("failed");
    expect(report.issues.at(0)?.code).toBe(
      "archive-compression-ratio-exceeded",
    );
  });

  test("fails invalid archive limits before package loading", async () => {
    const report = await validateDocxConformance(await createEmptyDocx(), {
      archive: { maxEntries: Number.NaN },
    });

    expect(report.status).toBe("invalid");
    expect(checkStatus(report, "archive-safety")).toBe("failed");
    expect(report.issues.at(0)?.code).toBe("archive-invalid-options");
  });
});

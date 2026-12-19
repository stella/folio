/**
 * Child of `export-pdf.clock.property.test.ts`: export the package at argv[2]
 * with the options JSON at argv[3] and print the SHA-256 of the PDF bytes, so
 * the test can compare exports made under different process environments.
 */
import { createHash } from "node:crypto";

import { exportDocxToPdf } from "../export-pdf";

const [packagePath, optionsJson] = process.argv.slice(2);
if (packagePath === undefined || optionsJson === undefined) {
  process.stderr.write("usage: exportPdfDigest.child.ts <docx> <options>\n");
  process.exit(2);
}
const exported = await exportDocxToPdf(
  await Bun.file(packagePath).arrayBuffer(),
  { fonts: { load: () => [] }, ...JSON.parse(optionsJson) },
);
if (exported.isErr()) {
  process.stderr.write(`${exported.error.message}\n`);
  process.exit(1);
}
process.stdout.write(
  createHash("sha256").update(exported.value.bytes).digest("hex"),
);

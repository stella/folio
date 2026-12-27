#!/usr/bin/env bun

import {
  buildModeFrom,
  buildRustWasmArtifact,
  type RustWasmArtifact,
} from "./lib/rust-wasm-artifact.ts";

const mode = buildModeFrom(
  process.argv[2],
  "bun scripts/build-docx-kernel-wasm.ts",
);

// Review content and UTF-8/UTF-16 spans have an explicit additive budget so
// unrelated feature growth cannot consume their allowance unnoticed.
const maximumReviewDetailBytes = 11 * 1024;
const maximumReviewDetailBrotliBytes = 2 * 1024;
// Direct paragraph styles and resolved outline levels have their own bounded
// allowance so future projection growth cannot consume it silently.
const maximumParagraphStructureBytes = 2 * 1024;
const maximumParagraphStructureBrotliBytes = 1024;
// Effective run formatting, style-cascade resolution, and visible non-text run
// fallbacks have an explicit allowance so future projection growth stays bounded.
const maximumEffectiveTextBytes = 11 * 1024;
const maximumEffectiveTextBrotliBytes = 5 * 1024;
// Unicode-script classification lets mixed-script runs select b versus bCs at
// exact UTF-16 boundaries without host calls or a second document pass.
const maximumComplexScriptFormattingBytes = 29 * 1024;
const maximumComplexScriptFormattingBrotliBytes = 8 * 1024;
// Prepared paragraph-style results prevent every paragraph and run from walking
// the same style cascade again during projection and structural materialization.
const maximumPreparedStylesBytes = 3 * 1024;
const maximumPreparedStylesBrotliBytes = 1024;
// Paragraph-boundary bookmark resolution has its own allowance so accepting
// schema-valid markers outside paragraphs cannot hide unrelated parser growth.
const maximumBookmarkBoundaryBytes = 4 * 1024;
const maximumBookmarkBoundaryBrotliBytes = 2 * 1024;
// Bounded numbering parsing and effective indentation resolution have a
// separate allowance so later projection work cannot silently consume it.
const maximumNumberingStructureBytes = 13 * 1024;
const maximumNumberingStructureBrotliBytes = 5 * 1024;
// Effective `w:jc` resolution across the paragraph, its style chain, and
// document defaults has its own allowance so later projection work cannot
// silently consume it.
const maximumParagraphAlignmentBytes = 2 * 1024;
const maximumParagraphAlignmentBrotliBytes = 1024;
// Locating tracked paragraph marks and translating review locations across
// view paragraph joins has its own allowance so later projection work cannot
// silently consume it.
const maximumReviewRelocationBytes = 2 * 1024;
const maximumReviewRelocationBrotliBytes = 1024;

// Review-fact relocation across joins and hidden annotations has a bounded
// allowance so later projection growth cannot consume it silently.
const maximumReviewFactRelocationBytes = 2 * 1024;
// Table property revision spans have a separate allowance based on their
// measured raw and compressed artifact growth, rounded to 512-byte increments.
const maximumTablePropertyRevisionSpansBytes = 2560;
const maximumTablePropertyRevisionSpansBrotliBytes = 1024;

// Effective projection styles have their own measured allowance, separate
// from table property revision spans, rounded to 512-byte increments.
const maximumEffectiveProjectionStylesBytes = 3584;
const maximumEffectiveProjectionStylesBrotliBytes = 1536;

// Original property snapshots and their exception revision kind have a
// measured allowance rounded independently to 512-byte increments.
const maximumOriginalPropertySnapshotsBytes = 4608;
const maximumOriginalPropertySnapshotsBrotliBytes = 1536;

// Bounded Flat OPC selection and namespace-preserving extraction reuse the
// shared projection. Canonical raw delta: 12,512 bytes (run 37981048348);
// canonical Brotli delta: 4,872 bytes (run 37981828814, baseline 37971302068).
const maximumFlatOpcMainProjectionBytes = 12512;
const maximumFlatOpcMainProjectionBrotliBytes = 4872;

// The Unicode 18 script tables (unicode-script 0.5.9). Measured raw delta:
// 411 bytes, rounded to 512-byte increments.
const maximumUnicode18ScriptTablesBytes = 512;

// The wasm-bindgen 0.2.130 runtime glue. Measured raw size 333,258 bytes
// against the prior budget of 332,000, rounded to 512-byte increments.
const maximumWasmBindgenRuntimeBytes = 1536;

// The rawzip 0.5.3 ZIP reader update. Measured raw size 335,452 bytes
// against the prior budget of 333,536, rounded to 512-byte increments.
const maximumRawzipBytes = 2048;

// The quick-xml 0.43.0 parser update. Measured raw size 338,876 bytes
// against the prior budget of 335,584, rounded to 512-byte increments.
const maximumQuickXmlBytes = 3584;

const kernel = {
  label: "DOCX kernel",
  crate: "stella-docx-kernel",
  crateDirectory: "crates/docx-kernel",
  cargoArtifact: "stella_docx_kernel",
  outName: "docx_kernel",
  generatedDirectory: "packages/docx-core/src/generated",
  regenerateCommand: "bun --filter @stll/docx-core wasm:generate",
  buildScript: "scripts/build-docx-kernel-wasm.ts",
  maximumWasmBytes:
    222 * 1024 +
    maximumReviewDetailBytes +
    maximumParagraphStructureBytes +
    maximumEffectiveTextBytes +
    maximumComplexScriptFormattingBytes +
    maximumPreparedStylesBytes +
    maximumBookmarkBoundaryBytes +
    maximumNumberingStructureBytes +
    maximumParagraphAlignmentBytes +
    maximumReviewRelocationBytes +
    maximumReviewFactRelocationBytes +
    maximumTablePropertyRevisionSpansBytes +
    maximumEffectiveProjectionStylesBytes +
    maximumOriginalPropertySnapshotsBytes +
    maximumFlatOpcMainProjectionBytes +
    maximumUnicode18ScriptTablesBytes +
    maximumWasmBindgenRuntimeBytes +
    maximumRawzipBytes +
    maximumQuickXmlBytes,
  maximumBrotliBytes:
    100 * 1024 +
    maximumReviewDetailBrotliBytes +
    maximumParagraphStructureBrotliBytes +
    maximumEffectiveTextBrotliBytes +
    maximumComplexScriptFormattingBrotliBytes +
    maximumPreparedStylesBrotliBytes +
    maximumBookmarkBoundaryBrotliBytes +
    maximumNumberingStructureBrotliBytes +
    maximumParagraphAlignmentBrotliBytes +
    maximumReviewRelocationBrotliBytes +
    maximumTablePropertyRevisionSpansBrotliBytes +
    maximumEffectiveProjectionStylesBrotliBytes +
    maximumOriginalPropertySnapshotsBrotliBytes +
    maximumFlatOpcMainProjectionBrotliBytes,
} as const satisfies RustWasmArtifact;

await buildRustWasmArtifact(kernel, mode);

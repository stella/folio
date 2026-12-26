import type { SaveDiagnostic } from "../packages/core/src/docx/saveDiagnostics";

/** A successful full save reports that the selective writer declined the body. */
export const CANONICAL_SAVE_FALLBACK_DIAGNOSTIC = {
  type: "selectiveSaveRefused",
  part: "word/document.xml",
} as const satisfies SaveDiagnostic;

type SaveDiagnosticDisposition<Type extends SaveDiagnostic["type"]> =
  | { status: "failure" }
  | {
      status: "permitted";
      diagnostic: { type: Type; part: "word/document.xml" };
    };

/**
 * Every diagnostic kind requires a decision shared with the adapter contract.
 * A permitted one only lets a run go on: it still compares the reopened
 * document with the one saved.
 */
export const CANONICAL_SAVE_DIAGNOSTIC_DISPOSITIONS = {
  sourceReplayMismatch: { status: "failure" },
  selectiveSaveRefused: {
    status: "permitted",
    diagnostic: CANONICAL_SAVE_FALLBACK_DIAGNOSTIC,
  },
  sourceReplayUnavailable: { status: "failure" },
  // The control keeps its own text in the document, only a store lacks it.
  boundControlUnwritten: {
    status: "permitted",
    diagnostic: { type: "boundControlUnwritten", part: "word/document.xml" },
  },
  boundControlUnmatched: {
    status: "permitted",
    diagnostic: { type: "boundControlUnmatched", part: "word/document.xml" },
  },
  // The controls agree in the file, on the value accepted last.
  boundControlReplaced: {
    status: "permitted",
    diagnostic: { type: "boundControlReplaced", part: "word/document.xml" },
  },
  // The saved control lost its binding, so it is not the one the session holds.
  boundControlUnbound: { status: "failure" },
} as const satisfies {
  [Type in SaveDiagnostic["type"]]: SaveDiagnosticDisposition<Type>;
};

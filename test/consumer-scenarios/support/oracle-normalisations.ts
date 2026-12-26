/**
 * Every normalisation an oracle applies before it compares: what it leaves
 * out, and the test that seeds a defect it must still let through. A
 * normalisation that grows past its statement hides real defects silently,
 * so each one has a probe: equivalent inputs read the same once normalised,
 * and inputs with a seeded defect still differ.
 *
 * scripts/oracle-normalisations.test.ts holds the registry to the code: every
 * declaration in support/ whose name says it normalises (`without…`,
 * `normalize…`, `comparable…`, `canonical…Model`, `project…Identities`,
 * `IGNORED_…`, `VOLATILE_…`, `TRANSPARENT`) must be listed here, every entry
 * must still be declared in its file, and every probe must name it (or the
 * public function it is probed through, `via`) in a test with that title.
 * Imports nothing: the guard reads it under Bun.
 */

export type NormalisationProbe = {
  /** The support file (relative to test/consumer-scenarios/support) declaring it. */
  file: string;
  /** What the comparison no longer sees once it is applied. */
  leavesOut: string;
  /** The test that seeds a defect the normalisation must keep detectable. */
  probe: {
    /** Relative to the repository root. */
    file: string;
    /** The test's exact title. */
    test: string;
  };
  /** A private normalisation is probed through this public function. */
  via?: string;
};

const PROBES =
  "test/consumer-scenarios/scenarios/oracle-normalisations.test.ts";
const STRUCTURE_PROBES = "scripts/structure-normalisations.test.ts";

export const ORACLE_NORMALISATIONS = {
  // Metamorphic relations (support/metamorphic.ts).
  blockView: {
    file: "metamorphic.ts",
    leavesOut: "block ids (a new block's id is the allocator's choice)",
    probe: {
      file: PROBES,
      test: "blockView leaves ids out and keeps every compared field",
    },
  },
  commentView: {
    file: "metamorphic.ts",
    leavesOut: "the order comments come in",
    probe: {
      file: PROBES,
      test: "commentView leaves order out and keeps text, anchor and count",
    },
  },
  withoutHeldComments: {
    file: "metamorphic.ts",
    leavesOut: "comments, by exact text, a pending deletion held",
    probe: {
      file: PROBES,
      test: "withoutHeldComments leaves out only the held texts",
    },
  },
  nameStartedLists: {
    file: "metamorphic.ts",
    leavesOut: "the w:numId the edits minted for lists they started",
    probe: {
      file: PROBES,
      test: "nameStartedLists leaves minted list ids out and keeps list membership",
    },
  },
  withoutStatedFinalParagraph: {
    file: "metamorphic.ts",
    leavesOut:
      "one trailing empty paragraph with the stated id after a deleted table",
    probe: {
      file: PROBES,
      test: "withoutStatedFinalParagraph allows exactly the stated paragraph",
    },
  },
  tolerantDifferences: {
    file: "metamorphic.ts",
    leavesOut: "what each named tolerance strips",
    probe: {
      file: PROBES,
      test: "tolerantDifferences reconciles only what its tolerances strip",
    },
  },
  VOLATILE_PART: {
    file: "metamorphic.ts",
    leavesOut: "docProps/ parts (save timestamps)",
    probe: {
      file: PROBES,
      test: "partDifference leaves docProps out and keeps every other part",
    },
    via: "partDifference",
  },

  // The requested-outcome oracle (support/oracle.ts).
  withoutMintedIds: {
    file: "oracle.ts",
    leavesOut: "ids folio minted for paragraphs the package names no id for",
    probe: {
      file: PROBES,
      test: "withoutMintedIds leaves positional ids out and keeps authored ids, order and text",
    },
  },

  // Review outcomes (support/review.ts).
  settledText: {
    file: "review.ts",
    leavesOut: "empty paragraphs and non-content blocks",
    probe: {
      file: PROBES,
      test: "settledText leaves empty blocks out and keeps kind, text and order",
    },
  },

  // Identity projections (support/identity.ts).
  projectContentPair: {
    file: "identity.ts",
    leavesOut: "positional ids paired by position",
    probe: {
      file: "test/consumer-scenarios/scenarios/identity-oracle.test.ts",
      test: "a recomputed positional id cannot hide authored identity, order, count, or content drift",
    },
  },
  withoutIdStability: {
    file: "identity.ts",
    leavesOut: "idStability on rows compared by position",
    probe: {
      file: "test/consumer-scenarios/scenarios/identity-oracle.test.ts",
      test: "a recomputed positional id cannot hide authored identity, order, count, or content drift",
    },
    via: "projectContentPair",
  },
  projectSnapshotIdentities: {
    file: "identity.ts",
    leavesOut: "positional block ids in bridge snapshot blocks and anchors",
    probe: {
      file: "test/consumer-scenarios/scenarios/identity-oracle.test.ts",
      test: "bridge snapshot projection maps typed block and anchor identities only",
    },
  },
  projectMarkdownIdentities: {
    file: "identity.ts",
    leavesOut: "positional paragraph ids in default image paths",
    probe: {
      file: "test/consumer-scenarios/scenarios/identity-oracle.test.ts",
      test: "an image path compares its paragraph id as the paragraph row does",
    },
  },
  projectCommentIdentities: {
    file: "identity.ts",
    leavesOut: "positional block ids comments name",
    probe: {
      file: PROBES,
      test: "projectCommentIdentities maps aliased block ids only",
    },
  },

  // Markdown and reader views (support/markdown-comparison.ts, readers.ts).
  comparableMarkdown: {
    file: "markdown-comparison.ts",
    leavesOut: "revision ids and revision wrapper splits",
    probe: {
      file: "test/consumer-scenarios/scenarios/markdown-comparison.test.ts",
      test: "normalization keeps author, kind, text, hyperlink and untracked-gap changes detectable",
    },
  },
  normalizeNumber: {
    file: "readers.ts",
    leavesOut: "a bullet's glyph (read as one bullet marker)",
    probe: {
      file: "test/consumer-scenarios/scenarios/reader-oracle.test.ts",
      test: "normalizes bullet table cells in GFM and HTML without hiding changed text",
    },
    via: "markdownViews",
  },
  withoutParagraphEdges: {
    file: "readers.ts",
    leavesOut: "blanks at a cell paragraph's edges",
    probe: {
      file: "test/consumer-scenarios/scenarios/reader-oracle.test.ts",
      test: "normalizes bullet table cells in GFM and HTML without hiding changed text",
    },
    via: "markdownViews",
  },
  withoutLabelBlanks: {
    file: "readers.ts",
    leavesOut: "blanks between a cell paragraph's label and its words",
    probe: {
      file: "test/consumer-scenarios/scenarios/markdown-cell-paragraphs.test.ts",
      test: "a cell paragraph's label and words stay compared past the blanks between them",
    },
    via: "markdownViews",
  },
  withoutNoteTrailer: {
    file: "readers.ts",
    leavesOut: "the exported note definition trailer",
    probe: {
      file: "test/consumer-scenarios/scenarios/reader-oracle.test.ts",
      test: "separates appended exported note definitions from body paragraphs",
    },
    via: "markdownViews",
  },

  // Review model comparison (support/review-comparison.ts, field-model.ts).
  canonicalReviewModel: {
    file: "review-comparison.ts",
    leavesOut: "capture metadata and splits between mergeable adjacent runs",
    probe: {
      file: "test/consumer-scenarios/scenarios/review-comparison.test.ts",
      test: "model comparison normalizes only safely mergeable adjacent runs",
    },
  },
  projectCanonicalReviewModel: {
    file: "review-comparison.ts",
    leavesOut: "capture metadata (the projection canonicalReviewModel runs)",
    probe: {
      file: "test/consumer-scenarios/scenarios/review-comparison.test.ts",
      test: "model projection keeps authored identities and revision dates strict",
    },
    via: "canonicalReviewModel",
  },
  canonicalResolvedReviewModel: {
    file: "review-comparison.ts",
    leavesOut: "run splits and capture metadata of a resolved model",
    probe: {
      file: "test/consumer-scenarios/scenarios/review-comparison.test.ts",
      test: "resolved projection rejects metadata on runs removed by consolidation",
    },
  },
  canonicalFieldModel: {
    file: "field-model.ts",
    leavesOut: "the simple or complex form a field is written in",
    probe: {
      file: "test/consumer-scenarios/scenarios/review-comparison.test.ts",
      test: "field model comparison preserves meaning across simple and complex forms",
    },
    via: "canonicalReviewModel",
  },

  // Whole documents two sets of calls reached (support/document-comparison.ts).
  normalizeDocumentForComparison: {
    file: "document-comparison.ts",
    leavesOut:
      "the ids and dates the calls allocated (matched by first appearance), w14:textId, rsids, the nsid and tmpl of a list they started, the source bytes kept beside the model, and reader captures",
    probe: {
      file: PROBES,
      test: "normalizeDocumentForComparison leaves allocated ids and stamps out and keeps everything else",
    },
  },

  // The raw-XML structure reader (support/structure-signature.ts).
  IGNORED_BOOKMARKS: {
    file: "structure-signature.ts",
    leavesOut: "the last-edit position bookmark (_GoBack)",
    probe: {
      file: STRUCTURE_PROBES,
      test: "IGNORED_BOOKMARKS leaves _GoBack out and keeps every other bookmark",
    },
    via: "structureOf",
  },
  TRANSPARENT: {
    file: "structure-signature.ts",
    leavesOut: "smartTag, customXml, dir and bdo wrappers around runs",
    probe: {
      file: STRUCTURE_PROBES,
      test: "TRANSPARENT wrappers leave their content's structure as it is",
    },
    via: "structureOf",
  },
} as const satisfies Record<string, NormalisationProbe>;

export type OracleNormalisation = keyof typeof ORACLE_NORMALISATIONS;

/**
 * Declarations whose names match the normalisation pattern but leave
 * nothing out of a comparison, with why.
 */
export const NOT_NORMALISATIONS: Readonly<Record<string, string>> = {
  normalizeAssertion:
    "failure-fingerprints.ts: groups failure messages for issue filing; no oracle compares through it",
};

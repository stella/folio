/**
 * Reusable projections of folio's versioned document-operation contract for
 * tool builders: a JSON Schema for one operation, a JSON Schema for the
 * versioned batch envelope, and a Standard Schema V1 wrapper around
 * `parseBlockGuardedFolioDocumentOperationBatch` so downstream tool definitions (e.g.
 * TanStack AI tools) can consume the contract directly instead of
 * hand-mirroring it in valibot/zod.
 *
 * The strict throwing parser in `@stll/folio-core` stays the single source of
 * truth for semantics; everything here is a projection of it. Constraints
 * JSON Schema cannot express (`endOffset > startOffset`, unique operation
 * ids within a batch, per-type mode support) are noted in `description`s and
 * enforced by the parser.
 */

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  FOLIO_DOCUMENT_OPERATION_MODES,
  FOLIO_EXISTING_REVISION_POLICIES,
  FOLIO_HIGHLIGHT_COLOR_VALUES,
  FOLIO_LINE_SPACING_RULE_VALUES,
  FOLIO_LIST_NUMBER_FORMAT_VALUES,
  FOLIO_MAX_TABLE_COLUMN_COUNT,
  FOLIO_PAGE_BREAK_CLEAR_VALUES,
  FOLIO_PARAGRAPH_ALIGNMENT_VALUES,
  InvalidFolioDocumentOperationBatchError,
  parseBlockGuardedFolioDocumentOperationBatch,
  UnsupportedFolioDocumentOperationVersionError,
} from "@stll/folio-core/document-operations";
import type { FolioBlockGuardedDocumentOperationBatch } from "@stll/folio-core/server";
import type {
  LineSpacingRule,
  ParagraphAlignment,
} from "@stll/folio-core/types/document";
import { CONTENT_HASH_128_PATTERN } from "@stll/folio-core/utils/contentHash128";

/** Compact public shape for the runtime JSON Schema projections. */
export type FolioJsonSchema = {
  readonly type?: string;
  readonly description?: string;
  readonly enum?: readonly unknown[];
  readonly minimum?: number;
  readonly maximum?: number;
  readonly minLength?: number;
  readonly minProperties?: number;
  readonly pattern?: string;
  readonly properties?: Readonly<Record<string, FolioJsonSchema>>;
  readonly required?: readonly string[];
  readonly additionalProperties?: boolean;
  readonly items?: FolioJsonSchema;
  readonly oneOf?: readonly FolioJsonSchema[];
  readonly not?: FolioJsonSchema;
};

/**
 * Pattern for the normalized text hash a range handle carries
 * (`selectedTextHash`). Mirrors the parser's check in `@stll/folio-core`'s
 * `document-operations.ts`.
 */
const NORMALIZED_TEXT_HASH_PATTERN = "^h[0-9a-z]+$";

/**
 * JSON Schema for the contract's `textRange` handle (a serializable range
 * over the visible text of one main-story block, as returned by `find_text`
 * style tools). Shared between {@link FOLIO_DOCUMENT_OPERATION_JSON_SCHEMA}
 * and the `suggest_changes` tool schema in `tools.ts` so the two cannot
 * drift. `endOffset` must be greater than `startOffset`; JSON Schema cannot
 * express that relation, the parser enforces it.
 */
export const FOLIO_TEXT_RANGE_JSON_SCHEMA: FolioJsonSchema = {
  type: "object",
  description:
    "A range over the visible text of one main-story block. Offsets are zero-based UTF-16 " +
    "boundaries; `endOffset` must be greater than `startOffset`. Copy range objects verbatim " +
    "from the tool that produced them — `selectedTextHash` makes a shifted or edited " +
    "selection fail as stale instead of hitting the wrong text.",
  properties: {
    type: { type: "string", enum: ["textRange"] },
    story: { type: "string", enum: ["main"] },
    blockId: { type: "string", minLength: 1 },
    startOffset: {
      type: "integer",
      minimum: 0,
      maximum: Number.MAX_SAFE_INTEGER,
    },
    endOffset: {
      type: "integer",
      minimum: 1,
      maximum: Number.MAX_SAFE_INTEGER,
      description: "Exclusive end offset; must be greater than `startOffset`.",
    },
    selectedTextHash: {
      type: "string",
      pattern: NORMALIZED_TEXT_HASH_PATTERN,
      description:
        "Normalized hash of the selected text, used to detect stale ranges.",
    },
  },
  required: [
    "type",
    "story",
    "blockId",
    "startOffset",
    "endOffset",
    "selectedTextHash",
  ],
  additionalProperties: false,
};

/**
 * JSON Schema for the contract's optional `precondition` guard: `{
 * blockContentHash }`, echoed from a `blockContentHash` returned by a document
 * read (`read_document`, `read_section`, `find_text`). Exported so
 * `tools.ts` can attach the same shape to `suggest_changes` and
 * `add_comment` without redeclaring it.
 */
export const FOLIO_PRECONDITION_JSON_SCHEMA: FolioJsonSchema = {
  type: "object",
  description:
    "Optional guard against editing a block that changed since you read it: echo the `blockContentHash` " +
    "returned by read_document / read_section / find_text for this block. The operation is skipped " +
    "(reason `preconditionFailed`) unless the target block's current content hash still matches.",
  properties: {
    blockContentHash: {
      type: "string",
      pattern: CONTENT_HASH_128_PATTERN.source,
      description:
        "The target block's content hash from a prior document read: 32 lowercase hexadecimal digits covering its text, images, fields, note references, comments and bookmarks.",
    },
  },
  required: ["blockContentHash"],
  additionalProperties: false,
};

/**
 * The same guard, required: an operation that removes or rewrites a whole
 * block (`FOLIO_GUARDED_BLOCK_OPERATION_TYPES`) names the read it acts on.
 */
const requiredPreconditionJsonSchema: FolioJsonSchema = {
  ...FOLIO_PRECONDITION_JSON_SCHEMA,
  description:
    "Required: echo the `blockContentHash` returned for this block by read_document / read_section / " +
    "find_text, or by an earlier suggest_changes result. The operation is skipped (reason " +
    "`preconditionFailed`) unless the block's current content hash still matches.",
};

const commentJsonSchema = {
  type: "object",
  description: "A comment attached to the text affected by this operation.",
  properties: {
    text: { type: "string", description: "The comment body." },
  },
  required: ["text"],
  additionalProperties: false,
} as const;

/**
 * Properties every operation variant accepts: the required `id` plus the
 * optional review metadata (`severity`, `area`) and `precondition` guard.
 * `suggestionId` joins them on every variant except `commentOnRange`
 * (comments are not tracked changes, so there is nothing to group).
 */
const operationMetaProperties = {
  id: {
    type: "string",
    description:
      "Caller-supplied operation id, echoed back in `applied` / `skipped` results. Must be " +
      "unique within a batch (enforced by the parser).",
  },
  severity: {
    type: "string",
    enum: ["low", "medium", "high"],
    description: "Optional review severity for structured-review workflows.",
  },
  area: {
    type: "string",
    description:
      'Optional review area label (e.g. "Penalty") for structured-review workflows.',
  },
  precondition: FOLIO_PRECONDITION_JSON_SCHEMA,
} as const;

const suggestionIdProperty = {
  suggestionId: {
    type: "string",
    description:
      'Optional host-side grouping key: in "suggested" mode every mark this operation produces ' +
      "carries it so the whole suggestion is accepted or rejected as one unit.",
  },
} as const;

const blockIdProperty = {
  type: "string",
  description: "Id of the target block, from a prior document read.",
} as const;

export const FOLIO_CLEARABLE_PARAGRAPH_STYLE_ID_JSON_SCHEMA: {
  readonly oneOf: readonly [
    {
      readonly type: "string";
    },
    {
      readonly type: "null";
    },
  ];
  readonly description: string;
} = {
  oneOf: [{ type: "string" }, { type: "null" }],
  description:
    "Paragraph style id; it must name a paragraph style the document defines, or the operation " +
    "skips with `missingStyle`. null clears the direct style.",
} as const satisfies FolioJsonSchema;

/** Direct `w:outlineLvl`, or null to restore style inheritance. */
export const FOLIO_CLEARABLE_OUTLINE_LEVEL_JSON_SCHEMA: FolioJsonSchema = {
  oneOf: [
    {
      type: "object",
      properties: {
        kind: { type: "string", enum: ["heading"] },
        level: { type: "integer", minimum: 0, maximum: 8 },
      },
      required: ["kind", "level"],
      additionalProperties: false,
    },
    {
      type: "object",
      properties: { kind: { type: "string", enum: ["bodyText"] } },
      required: ["kind"],
      additionalProperties: false,
    },
    { type: "null" },
  ],
  description:
    "Direct outline level (`w:outlineLvl`): a heading level from 0 (top) to 8, or body text. " +
    "null removes it and lets the paragraph style decide.",
};

/** Complete direct `w:ind` attributes, or null to restore style inheritance. */
export const FOLIO_CLEARABLE_PARAGRAPH_INDENTATION_JSON_SCHEMA: {
  readonly oneOf: readonly [
    {
      readonly type: "object";
      readonly properties: {
        readonly indentLeft: {
          readonly type: "integer";
          readonly minimum: number;
          readonly maximum: number;
        };
        readonly indentRight: {
          readonly type: "integer";
          readonly minimum: number;
          readonly maximum: number;
        };
        readonly indentFirstLine: {
          readonly type: "integer";
          readonly minimum: number;
          readonly maximum: number;
        };
        readonly hangingIndent: {
          readonly type: "boolean";
        };
      };
      readonly minProperties: 1;
      readonly additionalProperties: false;
    },
    {
      readonly type: "null";
    },
  ];
  readonly description: "Complete direct paragraph indentation (`w:ind`); null removes the direct child and restores style inheritance.";
} = {
  oneOf: [
    {
      type: "object",
      properties: {
        indentLeft: {
          type: "integer",
          minimum: Number.MIN_SAFE_INTEGER,
          maximum: Number.MAX_SAFE_INTEGER,
        },
        indentRight: {
          type: "integer",
          minimum: Number.MIN_SAFE_INTEGER,
          maximum: Number.MAX_SAFE_INTEGER,
        },
        indentFirstLine: {
          type: "integer",
          minimum: Number.MIN_SAFE_INTEGER,
          maximum: Number.MAX_SAFE_INTEGER,
        },
        hangingIndent: { type: "boolean" },
      },
      minProperties: 1,
      additionalProperties: false,
    },
    { type: "null" },
  ],
  description:
    "Complete direct paragraph indentation (`w:ind`); null removes the direct child and restores style inheritance.",
} as const satisfies FolioJsonSchema;

export const FOLIO_INSERT_FORMATTING_SCOPE_JSON_SCHEMA: {
  readonly type: "string";
  readonly enum: readonly ["firstParagraph", "allParagraphs"];
  readonly description: string;
} = {
  type: "string",
  enum: ["firstParagraph", "allParagraphs"],
  description:
    "Which paragraphs split from `text` receive the operation's paragraph formatting: " +
    "`firstParagraph` (default) formats only the first, for a heading followed by its body; " +
    "`allParagraphs` formats every paragraph alike, for several list items in one operation.",
} as const satisfies FolioJsonSchema;

export const FOLIO_INSERT_TABLE_PLACEMENT_JSON_SCHEMA: {
  readonly type: "string";
  readonly enum: readonly ["inCell", "besideTable"];
  readonly description: string;
} = {
  type: "string",
  enum: ["inCell", "besideTable"],
  description:
    "For an anchor inside a table cell: `inCell` (default) puts the paragraph in that cell, " +
    "right beside the anchor; `besideTable` puts it beside the outermost table holding the cell, " +
    "the way to add a paragraph before a table that starts the document. No effect outside tables.",
} as const satisfies FolioJsonSchema;

export const FOLIO_PARAGRAPH_NUMBERING_JSON_SCHEMA: {
  readonly oneOf: readonly [
    {
      readonly type: "object";
      readonly properties: {
        readonly kind: {
          readonly type: "string";
          readonly enum: readonly ["none"];
        };
      };
      readonly required: readonly ["kind"];
      readonly additionalProperties: false;
    },
    {
      readonly type: "object";
      readonly properties: {
        readonly kind: {
          readonly type: "string";
          readonly enum: readonly ["inherit"];
        };
      };
      readonly required: readonly ["kind"];
      readonly additionalProperties: false;
    },
    {
      readonly type: "object";
      readonly properties: {
        readonly kind: {
          readonly type: "string";
          readonly enum: readonly ["levelOnly"];
        };
        readonly ilvl: {
          readonly type: "integer";
          readonly minimum: 0;
          readonly maximum: 8;
        };
      };
      readonly required: readonly ["kind", "ilvl"];
      readonly additionalProperties: false;
    },
    {
      readonly type: "object";
      readonly properties: {
        readonly kind: {
          readonly type: "string";
          readonly enum: readonly ["reference"];
        };
        readonly numId: {
          readonly type: "integer";
          readonly minimum: 1;
          readonly maximum: number;
        };
        readonly ilvl: {
          readonly type: "integer";
          readonly minimum: 0;
          readonly maximum: 8;
        };
      };
      readonly required: readonly ["kind", "numId"];
      readonly additionalProperties: false;
    },
    {
      readonly type: "object";
      readonly properties: {
        readonly kind: {
          readonly type: "string";
          readonly enum: readonly ["newList"];
        };
        readonly format: {
          readonly type: "string";
          readonly enum: readonly ["bullet", "numbered"];
        };
        readonly level: {
          readonly type: "integer";
          readonly minimum: 0;
          readonly maximum: 8;
        };
        readonly numFmt: {
          readonly type: "string";
          readonly enum: typeof FOLIO_LIST_NUMBER_FORMAT_VALUES;
        };
        readonly lvlText: { readonly type: "string" };
        readonly start: {
          readonly type: "integer";
          readonly minimum: 0;
          readonly maximum: number;
        };
      };
      readonly required: readonly ["kind", "format"];
      readonly additionalProperties: false;
    },
  ];
  readonly description: string;
} = {
  oneOf: [
    {
      type: "object",
      properties: {
        kind: { type: "string", enum: ["none"] },
      },
      required: ["kind"],
      additionalProperties: false,
    },
    {
      type: "object",
      properties: {
        kind: { type: "string", enum: ["inherit"] },
      },
      required: ["kind"],
      additionalProperties: false,
    },
    {
      type: "object",
      properties: {
        kind: { type: "string", enum: ["levelOnly"] },
        ilvl: { type: "integer", minimum: 0, maximum: 8 },
      },
      required: ["kind", "ilvl"],
      additionalProperties: false,
    },
    {
      type: "object",
      properties: {
        kind: { type: "string", enum: ["reference"] },
        numId: {
          type: "integer",
          minimum: 1,
          maximum: Number.MAX_SAFE_INTEGER,
        },
        ilvl: { type: "integer", minimum: 0, maximum: 8 },
      },
      required: ["kind", "numId"],
      additionalProperties: false,
    },
    {
      type: "object",
      properties: {
        kind: { type: "string", enum: ["newList"] },
        format: { type: "string", enum: ["bullet", "numbered"] },
        level: { type: "integer", minimum: 0, maximum: 8 },
        numFmt: { type: "string", enum: FOLIO_LIST_NUMBER_FORMAT_VALUES },
        lvlText: { type: "string" },
        start: {
          type: "integer",
          minimum: 0,
          maximum: Number.MAX_SAFE_INTEGER,
        },
      },
      required: ["kind", "format"],
      additionalProperties: false,
    },
  ],
  description:
    "A paragraph numbering request: `none` cancels numbering, `inherit` removes the direct " +
    "numbering reference, `levelOnly` sets only `w:ilvl`, `reference` selects a defined " +
    "numbering instance with an optional level override, and `newList` starts a list with " +
    "the requested template and optional numbering format, label text, and start value at the selected level.",
} as const satisfies FolioJsonSchema;

export const FOLIO_HARD_PAGE_BREAK_JSON_SCHEMA: {
  readonly type: "object";
  readonly properties: {
    readonly clear: {
      readonly type: "string";
      readonly enum: readonly ["none", "left", "right", "all"];
    };
  };
  readonly additionalProperties: false;
  readonly description: "Insert an empty hard page-break run; it cannot be combined with text, pageBreakBefore, or lineBreakMode.";
} = {
  type: "object",
  properties: {
    clear: { type: "string", enum: FOLIO_PAGE_BREAK_CLEAR_VALUES },
  },
  additionalProperties: false,
  description:
    "Insert an empty hard page-break run; it cannot be combined with text, pageBreakBefore, or lineBreakMode.",
} as const satisfies FolioJsonSchema;

/** Shared cross-field constraint for insertion and suggest-changes projections. */
export const FOLIO_HARD_PAGE_BREAK_OPERATION_CONSTRAINT: Pick<
  FolioJsonSchema,
  "oneOf"
> = {
  oneOf: [
    { not: { required: ["hardPageBreak"] } },
    {
      required: ["hardPageBreak", "text"],
      properties: {
        type: { enum: ["insertAfterBlock", "insertBeforeBlock"] },
        text: { enum: [""] },
        pageBreakBefore: { not: {} },
        lineBreakMode: { not: {} },
      },
    },
  ],
};

/** Complete direct `w:spacing` attributes, or null to restore style inheritance. */
export const FOLIO_CLEARABLE_PARAGRAPH_SPACING_JSON_SCHEMA: {
  readonly oneOf: readonly [
    {
      readonly type: "object";
      readonly properties: {
        readonly spaceBefore: {
          readonly type: "integer";
          readonly minimum: 0;
          readonly maximum: number;
          readonly description: "Non-negative space before, in twips.";
        };
        readonly spaceAfter: {
          readonly type: "integer";
          readonly minimum: 0;
          readonly maximum: number;
          readonly description: "Non-negative space after, in twips.";
        };
        readonly lineSpacing: {
          readonly type: "integer";
          readonly minimum: number;
          readonly maximum: number;
          readonly description: "Signed line spacing: 240ths of a line with the auto rule, otherwise twips.";
        };
        readonly lineSpacingRule: {
          readonly type: "string";
          readonly enum: readonly LineSpacingRule[];
          readonly description: "How `lineSpacing` is interpreted.";
        };
        readonly beforeAutospacing: {
          readonly type: "boolean";
          readonly description: "Whether the application determines spacing before automatically.";
        };
        readonly afterAutospacing: {
          readonly type: "boolean";
          readonly description: "Whether the application determines spacing after automatically.";
        };
      };
      readonly minProperties: 1;
      readonly additionalProperties: false;
    },
    {
      readonly type: "null";
    },
  ];
  readonly description: "Complete direct paragraph spacing (`w:spacing`); omitted attributes stay absent, while zero and false remain explicit. Null removes the direct spacing child and restores style inheritance.";
} = {
  oneOf: [
    {
      type: "object",
      properties: {
        spaceBefore: {
          type: "integer",
          minimum: 0,
          maximum: Number.MAX_SAFE_INTEGER,
          description: "Non-negative space before, in twips.",
        },
        spaceAfter: {
          type: "integer",
          minimum: 0,
          maximum: Number.MAX_SAFE_INTEGER,
          description: "Non-negative space after, in twips.",
        },
        lineSpacing: {
          type: "integer",
          minimum: Number.MIN_SAFE_INTEGER,
          maximum: Number.MAX_SAFE_INTEGER,
          description:
            "Signed line spacing: 240ths of a line with the auto rule, otherwise twips.",
        },
        lineSpacingRule: {
          type: "string",
          enum: FOLIO_LINE_SPACING_RULE_VALUES,
          description: "How `lineSpacing` is interpreted.",
        },
        beforeAutospacing: {
          type: "boolean",
          description:
            "Whether the application determines spacing before automatically.",
        },
        afterAutospacing: {
          type: "boolean",
          description:
            "Whether the application determines spacing after automatically.",
        },
      },
      minProperties: 1,
      additionalProperties: false,
    },
    { type: "null" },
  ],
  description:
    "Complete direct paragraph spacing (`w:spacing`); omitted attributes stay absent, while zero and false remain explicit. Null removes the direct spacing child and restores style inheritance.",
} as const satisfies FolioJsonSchema;

export const FOLIO_BLOCK_PARAGRAPH_PROPERTIES_JSON_SCHEMA: {
  readonly type: "object";
  readonly description: "The paragraph properties to set; at least one.";
  readonly properties: {
    readonly styleId: {
      readonly oneOf: readonly [
        {
          readonly type: "string";
        },
        {
          readonly type: "null";
        },
      ];
      readonly description: string;
    };
    readonly outlineLevel: FolioJsonSchema;
    readonly numbering: {
      readonly oneOf: readonly [
        {
          readonly type: "object";
          readonly properties: {
            readonly kind: {
              readonly type: "string";
              readonly enum: readonly ["none"];
            };
          };
          readonly required: readonly ["kind"];
          readonly additionalProperties: false;
        },
        {
          readonly type: "object";
          readonly properties: {
            readonly kind: {
              readonly type: "string";
              readonly enum: readonly ["inherit"];
            };
          };
          readonly required: readonly ["kind"];
          readonly additionalProperties: false;
        },
        {
          readonly type: "object";
          readonly properties: {
            readonly kind: {
              readonly type: "string";
              readonly enum: readonly ["levelOnly"];
            };
            readonly ilvl: {
              readonly type: "integer";
              readonly minimum: 0;
              readonly maximum: 8;
            };
          };
          readonly required: readonly ["kind", "ilvl"];
          readonly additionalProperties: false;
        },
        {
          readonly type: "object";
          readonly properties: {
            readonly kind: {
              readonly type: "string";
              readonly enum: readonly ["reference"];
            };
            readonly numId: {
              readonly type: "integer";
              readonly minimum: 1;
              readonly maximum: number;
            };
            readonly ilvl: {
              readonly type: "integer";
              readonly minimum: 0;
              readonly maximum: 8;
            };
          };
          readonly required: readonly ["kind", "numId"];
          readonly additionalProperties: false;
        },
        {
          readonly type: "object";
          readonly properties: {
            readonly kind: {
              readonly type: "string";
              readonly enum: readonly ["newList"];
            };
            readonly format: {
              readonly type: "string";
              readonly enum: readonly ["bullet", "numbered"];
            };
            readonly level: {
              readonly type: "integer";
              readonly minimum: 0;
              readonly maximum: 8;
            };
            readonly numFmt: {
              readonly type: "string";
              readonly enum: typeof FOLIO_LIST_NUMBER_FORMAT_VALUES;
            };
            readonly lvlText: { readonly type: "string" };
            readonly start: {
              readonly type: "integer";
              readonly minimum: 0;
              readonly maximum: number;
            };
          };
          readonly required: readonly ["kind", "format"];
          readonly additionalProperties: false;
        },
      ];
      readonly description: string;
    };
    readonly indentation: {
      readonly oneOf: readonly [
        {
          readonly type: "object";
          readonly properties: {
            readonly indentLeft: {
              readonly type: "integer";
              readonly minimum: number;
              readonly maximum: number;
            };
            readonly indentRight: {
              readonly type: "integer";
              readonly minimum: number;
              readonly maximum: number;
            };
            readonly indentFirstLine: {
              readonly type: "integer";
              readonly minimum: number;
              readonly maximum: number;
            };
            readonly hangingIndent: {
              readonly type: "boolean";
            };
          };
          readonly minProperties: 1;
          readonly additionalProperties: false;
        },
        {
          readonly type: "null";
        },
      ];
      readonly description: "Complete direct paragraph indentation (`w:ind`); null removes the direct child and restores style inheritance.";
    };
    readonly alignment: {
      readonly oneOf: readonly [
        {
          readonly type: "string";
          readonly enum: readonly ParagraphAlignment[];
        },
        {
          readonly type: "null";
        },
      ];
      readonly description: "Direct paragraph alignment; null restores style inheritance.";
    };
    readonly spacing: {
      readonly oneOf: readonly [
        {
          readonly type: "object";
          readonly properties: {
            readonly spaceBefore: {
              readonly type: "integer";
              readonly minimum: 0;
              readonly maximum: number;
              readonly description: "Non-negative space before, in twips.";
            };
            readonly spaceAfter: {
              readonly type: "integer";
              readonly minimum: 0;
              readonly maximum: number;
              readonly description: "Non-negative space after, in twips.";
            };
            readonly lineSpacing: {
              readonly type: "integer";
              readonly minimum: number;
              readonly maximum: number;
              readonly description: "Signed line spacing: 240ths of a line with the auto rule, otherwise twips.";
            };
            readonly lineSpacingRule: {
              readonly type: "string";
              readonly enum: readonly LineSpacingRule[];
              readonly description: "How `lineSpacing` is interpreted.";
            };
            readonly beforeAutospacing: {
              readonly type: "boolean";
              readonly description: "Whether the application determines spacing before automatically.";
            };
            readonly afterAutospacing: {
              readonly type: "boolean";
              readonly description: "Whether the application determines spacing after automatically.";
            };
          };
          readonly minProperties: 1;
          readonly additionalProperties: false;
        },
        {
          readonly type: "null";
        },
      ];
      readonly description: "Complete direct paragraph spacing (`w:spacing`); omitted attributes stay absent, while zero and false remain explicit. Null removes the direct spacing child and restores style inheritance.";
    };
  };
  readonly minProperties: 1;
  readonly additionalProperties: false;
} = {
  type: "object",
  description: "The paragraph properties to set; at least one.",
  properties: {
    styleId: FOLIO_CLEARABLE_PARAGRAPH_STYLE_ID_JSON_SCHEMA,
    outlineLevel: FOLIO_CLEARABLE_OUTLINE_LEVEL_JSON_SCHEMA,
    numbering: FOLIO_PARAGRAPH_NUMBERING_JSON_SCHEMA,
    indentation: FOLIO_CLEARABLE_PARAGRAPH_INDENTATION_JSON_SCHEMA,
    alignment: {
      oneOf: [
        { type: "string", enum: FOLIO_PARAGRAPH_ALIGNMENT_VALUES },
        { type: "null" },
      ],
      description:
        "Direct paragraph alignment; null restores style inheritance.",
    },
    spacing: FOLIO_CLEARABLE_PARAGRAPH_SPACING_JSON_SCHEMA,
  },
  minProperties: 1,
  additionalProperties: false,
} as const satisfies FolioJsonSchema;

export const INLINE_FORMATTING_JSON_SCHEMA: FolioJsonSchema = {
  type: "object",
  description: "Inline formatting to apply. Set at least one property.",
  properties: {
    bold: { type: "boolean" },
    italic: { type: "boolean" },
    underline: { type: "boolean" },
    highlight: {
      description:
        'Named OOXML highlight color. Use "none" to disable highlighting or null to remove the direct value.',
      oneOf: [
        { type: "string", enum: FOLIO_HIGHLIGHT_COLOR_VALUES },
        { type: "null" },
      ],
    },
  },
  minProperties: 1,
  additionalProperties: false,
};

export const MARKDOWN_INSERTION_TEXT_FORMAT_JSON_SCHEMA: FolioJsonSchema = {
  type: "string",
  enum: ["markdown"],
  description:
    "Parse text as Markdown paragraphs, headings, or a standalone flat list. " +
    "For insertTable, supply one plain Markdown table without rows. " +
    "Use without insertion formatting fields, moveId, or a comment.",
};

/**
 * JSON Schema (draft-07 compatible) for ONE document operation: the full
 * union accepted by `parseBlockGuardedFolioDocumentOperationBatch` in
 * `@stll/folio-core`, one `oneOf` variant per entry in
 * `FOLIO_DOCUMENT_OPERATION_TYPES`. Intended for LLM tool definitions and
 * other consumers that need the contract's wire shape without re-declaring
 * it; note that the `suggest_changes` tool in `tools.ts` deliberately
 * narrows this union (see the comment there).
 */
export const FOLIO_DOCUMENT_OPERATION_JSON_SCHEMA: FolioJsonSchema = {
  description:
    "One document operation, discriminated by `type`. Mirrors the operation union accepted by " +
    "`parseBlockGuardedFolioDocumentOperationBatch` in @stll/folio-core.",
  oneOf: [
    {
      type: "object",
      description: "Replace an exact text match inside one block.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["replaceInBlock"] },
        blockId: blockIdProperty,
        find: {
          type: "string",
          description: "The exact text to find within the block.",
        },
        replace: { type: "string", description: "The replacement text." },
        comment: commentJsonSchema,
      },
      required: ["id", "type", "blockId", "find", "replace"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Replace the text covered by a range handle.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["replaceRange"] },
        range: FOLIO_TEXT_RANGE_JSON_SCHEMA,
        replace: { type: "string", description: "The replacement text." },
        comment: commentJsonSchema,
      },
      required: ["id", "type", "range", "replace"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Attach a comment to the text covered by a range handle.",
      properties: {
        ...operationMetaProperties,
        type: { type: "string", enum: ["commentOnRange"] },
        range: FOLIO_TEXT_RANGE_JSON_SCHEMA,
        comment: commentJsonSchema,
      },
      required: ["id", "type", "range", "comment"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Apply inline formatting to the text covered by a range handle in direct or tracked mode.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["formatRange"] },
        range: FOLIO_TEXT_RANGE_JSON_SCHEMA,
        formatting: INLINE_FORMATTING_JSON_SCHEMA,
      },
      required: ["id", "type", "range", "formatting"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Insert a new paragraph after the anchor block, in the anchor's table cell when it sits in one.",
      ...FOLIO_HARD_PAGE_BREAK_OPERATION_CONSTRAINT,
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["insertAfterBlock"] },
        blockId: blockIdProperty,
        text: {
          type: "string",
          description:
            "The paragraph text to insert. A line break splits this into consecutive " +
            "paragraphs at the same anchor instead of one paragraph with embedded newlines. " +
            "By default only the first paragraph gets `styleId` / `numbering` / " +
            "`alignment` / `spacing` / `inheritFormatting` and later ones use body formatting; " +
            'set `formattingScope: "allParagraphs"` to format every paragraph alike, for ' +
            "example several list items. Prefer one paragraph per operation otherwise: " +
            "several operations after the same block keep the order you list them in.",
        },
        textFormat: MARKDOWN_INSERTION_TEXT_FORMAT_JSON_SCHEMA,
        inheritFormatting: {
          type: "boolean",
          description:
            "Inherit the anchor block's formatting for the inserted paragraph.",
        },
        pageBreakBefore: {
          type: "boolean",
          description:
            "Start the inserted paragraph on a new page (`pageBreakBefore`).",
        },
        styleId: FOLIO_CLEARABLE_PARAGRAPH_STYLE_ID_JSON_SCHEMA,
        outlineLevel: FOLIO_CLEARABLE_OUTLINE_LEVEL_JSON_SCHEMA,
        alignment: {
          oneOf: [
            { type: "string", enum: FOLIO_PARAGRAPH_ALIGNMENT_VALUES },
            { type: "null" },
          ],
          description:
            "Direct paragraph alignment; null restores style inheritance.",
        },
        spacing: FOLIO_CLEARABLE_PARAGRAPH_SPACING_JSON_SCHEMA,
        indentation: FOLIO_CLEARABLE_PARAGRAPH_INDENTATION_JSON_SCHEMA,
        lineBreakMode: { type: "string", enum: ["paragraph", "inline"] },
        formattingScope: FOLIO_INSERT_FORMATTING_SCOPE_JSON_SCHEMA,
        tablePlacement: FOLIO_INSERT_TABLE_PLACEMENT_JSON_SCHEMA,
        numbering: FOLIO_PARAGRAPH_NUMBERING_JSON_SCHEMA,
        hardPageBreak: FOLIO_HARD_PAGE_BREAK_JSON_SCHEMA,
        moveId: {
          type: "string",
          description:
            "Links this operation to the other half of one relocation: a `deleteBlock` and " +
            "an insertion sharing a `moveId` are written as `w:moveFrom` / `w:moveTo`. An id " +
            "that does not name exactly one of each applies as an ordinary edit.",
        },
        comment: commentJsonSchema,
      },
      required: ["id", "type", "blockId", "text"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Insert a new paragraph before the anchor block, in the anchor's table cell when it sits in one.",
      ...FOLIO_HARD_PAGE_BREAK_OPERATION_CONSTRAINT,
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["insertBeforeBlock"] },
        blockId: blockIdProperty,
        text: {
          type: "string",
          description:
            "The paragraph text to insert. A line break splits this into consecutive " +
            "paragraphs at the same anchor instead of one paragraph with embedded newlines. " +
            "By default only the first paragraph gets `styleId` / `numbering` / " +
            "`alignment` / `spacing` / `inheritFormatting` and later ones use body formatting; " +
            'set `formattingScope: "allParagraphs"` to format every paragraph alike, for ' +
            "example several list items. Prefer one paragraph per operation otherwise.",
        },
        textFormat: MARKDOWN_INSERTION_TEXT_FORMAT_JSON_SCHEMA,
        inheritFormatting: {
          type: "boolean",
          description:
            "Inherit the anchor block's formatting for the inserted paragraph.",
        },
        pageBreakBefore: {
          type: "boolean",
          description:
            "Start the inserted paragraph on a new page (`pageBreakBefore`).",
        },
        styleId: FOLIO_CLEARABLE_PARAGRAPH_STYLE_ID_JSON_SCHEMA,
        outlineLevel: FOLIO_CLEARABLE_OUTLINE_LEVEL_JSON_SCHEMA,
        alignment: {
          oneOf: [
            { type: "string", enum: FOLIO_PARAGRAPH_ALIGNMENT_VALUES },
            { type: "null" },
          ],
          description:
            "Direct paragraph alignment; null restores style inheritance.",
        },
        spacing: FOLIO_CLEARABLE_PARAGRAPH_SPACING_JSON_SCHEMA,
        indentation: FOLIO_CLEARABLE_PARAGRAPH_INDENTATION_JSON_SCHEMA,
        lineBreakMode: { type: "string", enum: ["paragraph", "inline"] },
        formattingScope: FOLIO_INSERT_FORMATTING_SCOPE_JSON_SCHEMA,
        tablePlacement: FOLIO_INSERT_TABLE_PLACEMENT_JSON_SCHEMA,
        numbering: FOLIO_PARAGRAPH_NUMBERING_JSON_SCHEMA,
        hardPageBreak: FOLIO_HARD_PAGE_BREAK_JSON_SCHEMA,
        moveId: {
          type: "string",
          description:
            "Links this operation to the other half of one relocation: a `deleteBlock` and " +
            "an insertion sharing a `moveId` are written as `w:moveFrom` / `w:moveTo`. An id " +
            "that does not name exactly one of each applies as an ordinary edit.",
        },
        comment: commentJsonSchema,
      },
      required: ["id", "type", "blockId", "text"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Replace one block's entire text.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["replaceBlock"] },
        blockId: blockIdProperty,
        precondition: requiredPreconditionJsonSchema,
        text: { type: "string", description: "The new block text." },
        preserveFormatting: {
          type: "boolean",
          description:
            "Keep the block's existing formatting for the replacement text.",
        },
        styleId: FOLIO_CLEARABLE_PARAGRAPH_STYLE_ID_JSON_SCHEMA,
        comment: commentJsonSchema,
      },
      required: ["id", "type", "blockId", "precondition", "text"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Delete one block.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["deleteBlock"] },
        blockId: blockIdProperty,
        precondition: requiredPreconditionJsonSchema,
        moveId: {
          type: "string",
          description:
            "Links this operation to the other half of one relocation: a `deleteBlock` and " +
            "an insertion sharing a `moveId` are written as `w:moveFrom` / `w:moveTo`. An id " +
            "that does not name exactly one of each applies as an ordinary edit.",
        },
        comment: commentJsonSchema,
      },
      required: ["id", "type", "blockId", "precondition"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Break one block in two at `offset`: a paragraph mark is inserted and no words change.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["splitBlock"] },
        blockId: blockIdProperty,
        offset: {
          type: "integer",
          minimum: 0,
          maximum: Number.MAX_SAFE_INTEGER,
          description:
            "Character offset in the block's text where the break goes. Must fall strictly inside it.",
        },
        separator: {
          type: "string",
          description:
            "Text at `offset` the break replaces, usually the space between the halves.",
        },
        firstParagraphProperties: {
          ...FOLIO_BLOCK_PARAGRAPH_PROPERTIES_JSON_SCHEMA,
          description:
            "Properties for the first result; omitted properties keep the source paragraph's value.",
        },
        secondParagraphProperties: {
          ...FOLIO_BLOCK_PARAGRAPH_PROPERTIES_JSON_SCHEMA,
          description:
            "Properties for the second result; omitted properties keep the source paragraph's value.",
        },
      },
      required: ["id", "type", "blockId", "offset"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Join one block with the block after it in the same container: a paragraph mark is deleted. The joined paragraph keeps the next block's id and this block's id is retired, applied directly or accepted.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["mergeBlockWithNext"] },
        blockId: blockIdProperty,
        precondition: requiredPreconditionJsonSchema,
        separator: {
          type: "string",
          description:
            "Text the join inserts between the two halves, usually a space.",
        },
        mergedParagraphProperties: {
          ...FOLIO_BLOCK_PARAGRAPH_PROPERTIES_JSON_SCHEMA,
          description:
            "Properties for the joined result; omitted properties keep the first paragraph's value.",
        },
      },
      required: ["id", "type", "blockId", "precondition"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Change one block's paragraph properties without touching its words, recorded as a `w:pPrChange`.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["setBlockParagraphProperties"] },
        blockId: blockIdProperty,
        properties: FOLIO_BLOCK_PARAGRAPH_PROPERTIES_JSON_SCHEMA,
      },
      required: ["id", "type", "blockId", "properties"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Insert a whole table next to the anchor block.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["insertTable"] },
        blockId: blockIdProperty,
        position: {
          type: "string",
          enum: ["after", "before"],
          description:
            "Place the table after the anchor (default) or before it.",
        },
        textFormat: {
          type: "string",
          enum: ["markdown"],
          description:
            "Insert a standalone Markdown table with plain, unaligned cells.",
        },
        text: { type: "string", description: "The complete Markdown table." },
        rows: {
          type: "array",
          description:
            "Cell texts row by row; every row must hold the same number of cells.",
          items: { type: "array", items: { type: "string" } },
        },
      },
      required: ["id", "type", "blockId"],
      oneOf: [
        {
          required: ["rows"],
          properties: { text: { not: {} }, textFormat: { not: {} } },
        },
        {
          required: ["text", "textFormat"],
          properties: { rows: { not: {} } },
        },
      ],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Delete the whole table the anchor block sits in.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["deleteTable"] },
        blockId: blockIdProperty,
      },
      required: ["id", "type", "blockId"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Attach a comment to one block, optionally quoting text within it.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["commentOnBlock"] },
        blockId: blockIdProperty,
        quote: {
          type: "string",
          description: "Exact text within the block the comment is about.",
        },
        comment: commentJsonSchema,
      },
      required: ["id", "type", "blockId", "comment"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Insert a signature table next to the anchor block. Direct mode only (table insertion " +
        "is not representable as a tracked change).",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["insertSignatureTable"] },
        blockId: blockIdProperty,
        position: {
          type: "string",
          enum: ["after", "before"],
          description:
            'Insert after the anchor block (default) or before it. Defaults to "after".',
        },
        parties: {
          type: "array",
          description:
            "The signing parties, one table cell per party. Name each party once and list " +
            "everyone signing for it under its `signatories`.",
          items: {
            type: "object",
            properties: {
              name: {
                type: "string",
                description: "Party name (rendered bold).",
              },
              signatories: {
                type: "array",
                description:
                  "The people signing for this party, one signing line each, in order. " +
                  "Empty leaves one blank line to sign by hand.",
                items: {
                  type: "object",
                  properties: {
                    name: {
                      type: "string",
                      description: "Name of the person signing.",
                    },
                    title: {
                      type: "string",
                      description: "Their role or title (rendered in italics).",
                    },
                  },
                  additionalProperties: false,
                },
              },
            },
            required: ["name", "signatories"],
            additionalProperties: false,
          },
        },
        comment: commentJsonSchema,
      },
      required: ["id", "type", "blockId", "parties"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Insert a row next to the row containing the anchor block.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["insertTableRow"] },
        blockId: blockIdProperty,
        position: {
          type: "string",
          enum: ["after", "before"],
          description:
            'Insert after the anchor row (default) or before it. Defaults to "after".',
        },
        cellTexts: {
          type: "array",
          description:
            "Initial text for physical cells in source order; omitted cells stay empty.",
          items: { type: "string" },
        },
      },
      required: ["id", "type", "blockId"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Delete the row containing the anchor block.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["deleteTableRow"] },
        blockId: blockIdProperty,
      },
      required: ["id", "type", "blockId"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Insert one or more adjacent columns next to the column containing the anchor block.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["insertTableColumn"] },
        blockId: blockIdProperty,
        position: {
          type: "string",
          enum: ["after", "before"],
          description:
            'Insert after the anchor column (default) or before it. Defaults to "after".',
        },
        columnCount: {
          type: "integer",
          minimum: 1,
          maximum: FOLIO_MAX_TABLE_COLUMN_COUNT,
          description:
            "How many adjacent columns to insert (default 1). Tracked, they are one change: accepting or rejecting it resolves every one of them.",
        },
        cellTexts: {
          type: "array",
          description:
            "Initial text for newly created physical cells in reading order: row by row, left to right within a row.",
          items: { type: "string" },
        },
      },
      required: ["id", "type", "blockId"],
      additionalProperties: false,
    },
    {
      type: "object",
      description: "Delete the column containing the anchor block.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["deleteTableColumn"] },
        blockId: blockIdProperty,
      },
      required: ["id", "type", "blockId"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Merge a region targeted by an opposite-cell anchor or a downward row count. Tracked mode supports vertical-only regions with empty continuation cells.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["mergeTableCells"] },
        blockId: blockIdProperty,
        endBlockId: {
          type: "string",
          minLength: 1,
          description:
            "Stable paragraph anchor inside the opposite corner cell.",
        },
        rowCount: {
          type: "integer",
          minimum: 2,
          maximum: Number.MAX_SAFE_INTEGER,
          description:
            "Number of grid rows to merge downward from the anchored cell.",
        },
      },
      required: ["id", "type", "blockId"],
      oneOf: [{ required: ["endBlockId"] }, { required: ["rowCount"] }],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Split one spanned table cell into individual cells. Tracked mode supports vertical-only spans.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["splitTableCell"] },
        blockId: blockIdProperty,
      },
      required: ["id", "type", "blockId"],
      additionalProperties: false,
    },
    {
      type: "object",
      description:
        "Delete a footnote or endnote through its reference in the block. Tracked, the reference " +
        "and the note text are deleted together: accepting removes the note, rejecting keeps it. " +
        "Direct and tracked-changes modes only.",
      properties: {
        ...operationMetaProperties,
        ...suggestionIdProperty,
        type: { type: "string", enum: ["deleteNote"] },
        blockId: blockIdProperty,
        marker: {
          type: "string",
          pattern: "^\\[\\^e?[1-9][0-9]*\\]$",
          description:
            "The reference as the block text shows it: `[^1]` for the first footnote, `[^e1]` for the first endnote.",
        },
      },
      required: ["id", "type", "blockId", "marker"],
      additionalProperties: false,
    },
  ],
};

export const FOLIO_EXISTING_REVISIONS_JSON_SCHEMA: FolioJsonSchema = {
  type: "string",
  enum: FOLIO_EXISTING_REVISION_POLICIES,
  description:
    "Whether to refuse tracked edits inside another author's pending revision. Defaults to allow.",
};

/** Shared description of batch operation execution order across schemas and tool definitions. */
export const FOLIO_BATCH_OPERATIONS_ORDER_DESCRIPTION =
  "All operations name blocks and offsets as they are before the batch. " +
  "Where operations touch the same or neighbouring blocks, the result can differ from applying them in the order listed; " +
  "for example, an insertion next to a block runs before the deletion of that block. " +
  "When one change must build on another, send it in a later call.";

/** JSON Schema (draft-07 compatible) for a versioned document operation batch. */
export const FOLIO_DOCUMENT_OPERATION_BATCH_JSON_SCHEMA: FolioJsonSchema = {
  type: "object",
  description:
    "A versioned batch of document operations. Operation ids must be unique within the batch " +
    "(enforced by the parser, not expressible in JSON Schema).",
  properties: {
    version: {
      type: "integer",
      enum: [FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION],
      description: "Document-operation contract version.",
    },
    operations: {
      type: "array",
      description: FOLIO_BATCH_OPERATIONS_ORDER_DESCRIPTION,
      items: FOLIO_DOCUMENT_OPERATION_JSON_SCHEMA,
    },
    mode: {
      type: "string",
      enum: FOLIO_DOCUMENT_OPERATION_MODES,
      description:
        'How edits land: "tracked-changes" (default) proposes revisions for human review, ' +
        '"direct" applies immediately. `insertSignatureTable` supports "direct" only. ' +
        "Tracked cell merge and split operations support unambiguous vertical-only topology.",
    },
    atomic: {
      type: "boolean",
      description:
        "Reject the whole batch when any operation would be skipped.",
    },
    existingRevisions: FOLIO_EXISTING_REVISIONS_JSON_SCHEMA,
    dryRun: {
      type: "boolean",
      description: "Preview the batch without mutating the document.",
    },
    precondition: {
      type: "object",
      description:
        "Batch-level guard: the host document version this batch was authored against. A surface " +
        "that knows its document version skips the whole batch (reason `documentVersionMismatch`) " +
        "when the token differs.",
      properties: {
        documentVersion: {
          type: "string",
          minLength: 1,
          description:
            "Opaque host version token (an entity version id, a checkpoint).",
        },
      },
      required: ["documentVersion"],
      additionalProperties: false,
    },
  },
  required: ["version", "operations"],
  additionalProperties: false,
};

/**
 * Minimal structural subset of the Standard Schema V1 interface
 * (https://standardschema.dev). Declared locally instead of depending on
 * `@standard-schema/spec` — the spec is a tiny type-only interface designed
 * to be inlined, and this keeps the package dependency-free. Consumers that
 * accept the spec type (TanStack AI, tRPC, etc.) match it structurally.
 */
type StandardSchemaV1Issue = {
  readonly message: string;
  readonly path?: readonly PropertyKey[] | undefined;
};

type StandardSchemaV1Result<Output> =
  | { readonly value: Output; readonly issues?: undefined }
  | { readonly issues: readonly StandardSchemaV1Issue[] };

type StandardSchemaV1<Input = unknown, Output = Input> = {
  readonly "~standard": {
    readonly version: 1;
    readonly vendor: string;
    readonly validate: (value: unknown) => StandardSchemaV1Result<Output>;
    readonly types?:
      { readonly input: Input; readonly output: Output } | undefined;
  };
};

type FolioDocumentOperationBatchSchema = StandardSchemaV1<
  unknown,
  FolioBlockGuardedDocumentOperationBatch
> & {
  /**
   * The batch envelope's JSON Schema
   * ({@link FOLIO_DOCUMENT_OPERATION_BATCH_JSON_SCHEMA}), attached so tool
   * builders get the runtime validator and the LLM-facing schema from one
   * import.
   */
  readonly jsonSchema: FolioJsonSchema;
};

/**
 * Convert the parser's JSONPath-style location (`$.operations[0].blockId`)
 * into a Standard Schema issue path (`["operations", 0, "blockId"]`).
 * Returns `undefined` for the root path so root-level issues carry no path.
 */
const toStandardSchemaPath = (
  path: string,
): readonly PropertyKey[] | undefined => {
  const segments: PropertyKey[] = [];
  for (const match of path.matchAll(/\.(?<key>[^.[\]]+)|\[(?<index>\d+)\]/gu)) {
    const { key, index } = match.groups ?? {};
    if (key !== undefined) {
      segments.push(key);
    } else if (index !== undefined) {
      segments.push(Number(index));
    }
  }
  return segments.length > 0 ? segments : undefined;
};

const toStandardSchemaIssue = (error: unknown): StandardSchemaV1Issue => {
  if (error instanceof InvalidFolioDocumentOperationBatchError) {
    const path = toStandardSchemaPath(error.path);
    return { message: error.message, ...(path !== undefined && { path }) };
  }
  if (error instanceof UnsupportedFolioDocumentOperationVersionError) {
    return { message: error.message, path: ["version"] };
  }
  return { message: error instanceof Error ? error.message : String(error) };
};

/**
 * Standard Schema V1 (https://standardschema.dev) validator for a document
 * operation batch, for spec-aware consumers (TanStack AI tool `inputSchema`,
 * tRPC input, etc.). Delegates to `parseBlockGuardedFolioDocumentOperationBatch` from
 * `@stll/folio-core`, so the strict parser stays the single source of truth:
 * `validate` never throws, returning `{ value }` with the parser's exact
 * output on success and `{ issues }` (message plus a key path when the parser
 * reported one) on failure. The matching LLM-facing JSON schema is attached
 * as {@link FolioDocumentOperationBatchSchema.jsonSchema}.
 */
export const folioDocumentOperationBatchSchema: FolioDocumentOperationBatchSchema =
  {
    "~standard": {
      version: 1,
      vendor: "folio",
      validate: (value) => {
        // Boundary adapter: the Standard Schema spec mandates a non-throwing
        // result surface over the intentionally throwing core parser.
        try {
          return { value: parseBlockGuardedFolioDocumentOperationBatch(value) };
        } catch (error) {
          return { issues: [toStandardSchemaIssue(error)] };
        }
      },
    },
    jsonSchema: FOLIO_DOCUMENT_OPERATION_BATCH_JSON_SCHEMA,
  };

import type {
  FolioAITextRangeHandle,
  FolioDocumentSectionHandle,
  FolioDocumentStoryHandle,
} from "@stll/folio-core/server";
import { CONTENT_HASH_128_PATTERN } from "@stll/folio-core/utils/contentHash128";

import { FOLIO_TEXT_RANGE_JSON_SCHEMA } from "./operation-schema";
import type { FolioAgentJsonObjectSchema } from "./types";

export type FolioAgentSuggestionStory = Extract<
  FolioDocumentStoryHandle,
  { type: "header" | "footer" }
>;

export const FOLIO_SUGGESTION_STORY_JSON_SCHEMA: FolioAgentJsonObjectSchema = {
  type: "object",
  properties: {
    type: { type: "string", enum: ["header", "footer"] },
    relationshipId: { type: "string", minLength: 1 },
  },
  required: ["type", "relationshipId"],
  additionalProperties: false,
  description:
    "Header or footer handle from list_stories. Omit to edit the body.",
};

const NORMALIZED_TEXT_HASH_PATTERN = /^h[0-9a-z]+$/;

const isPlainObject = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isNonEmptyString = (value: unknown): value is string =>
  typeof value === "string" && value.length > 0;

export const FOLIO_STORY_HANDLE_JSON_SCHEMA: {
  readonly type: "object";
  readonly properties: {
    readonly type: {
      readonly type: "string";
      readonly enum: readonly [
        "main",
        "header",
        "footer",
        "footnote",
        "endnote",
      ];
    };
    readonly relationshipId: {
      readonly type: "string";
    };
    readonly noteId: {
      readonly type: "integer";
    };
  };
  readonly required: readonly ["type"];
  readonly additionalProperties: false;
} = {
  type: "object",
  properties: {
    type: {
      type: "string",
      enum: ["main", "header", "footer", "footnote", "endnote"],
    },
    relationshipId: { type: "string" },
    noteId: { type: "integer" },
  },
  required: ["type"],
  additionalProperties: false,
} as const satisfies FolioAgentJsonObjectSchema;

export const FOLIO_SECTION_HANDLE_JSON_SCHEMA: {
  readonly type: "object";
  readonly properties: {
    readonly type: {
      readonly type: "string";
      readonly enum: readonly ["headingSection"];
    };
    readonly story: {
      readonly type: "string";
      readonly enum: readonly ["main"];
    };
    readonly headingBlockId: {
      readonly type: "string";
    };
    readonly headingContentHash: {
      readonly type: "string";
    };
    readonly headingLevel: {
      readonly type: "integer";
      readonly minimum: 1;
      readonly maximum: 9;
    };
  };
  readonly required: readonly [
    "type",
    "story",
    "headingBlockId",
    "headingContentHash",
    "headingLevel",
  ];
  readonly additionalProperties: false;
} = {
  type: "object",
  properties: {
    type: { type: "string", enum: ["headingSection"] },
    story: { type: "string", enum: ["main"] },
    headingBlockId: { type: "string" },
    headingContentHash: { type: "string" },
    headingLevel: { type: "integer", minimum: 1, maximum: 9 },
  },
  required: [
    "type",
    "story",
    "headingBlockId",
    "headingContentHash",
    "headingLevel",
  ],
  additionalProperties: false,
} as const satisfies FolioAgentJsonObjectSchema;

export const FOLIO_SCOPED_HANDLE_JSON_SCHEMA: {
  readonly type: "object";
  readonly properties: {
    readonly type: {
      readonly type: "string";
      readonly enum: readonly [
        "main",
        "header",
        "footer",
        "footnote",
        "endnote",
        "headingSection",
      ];
    };
    readonly story: {
      readonly type: "string";
      readonly enum: readonly ["main"];
    };
    readonly relationshipId: {
      readonly type: "string";
    };
    readonly noteId: {
      readonly type: "integer";
    };
    readonly headingBlockId: {
      readonly type: "string";
    };
    readonly headingContentHash: {
      readonly type: "string";
    };
    readonly headingLevel: {
      readonly type: "integer";
      readonly minimum: 1;
      readonly maximum: 9;
    };
  };
  readonly required: readonly ["type"];
  readonly additionalProperties: false;
} = {
  type: "object",
  properties: {
    type: {
      type: "string",
      enum: [
        "main",
        "header",
        "footer",
        "footnote",
        "endnote",
        "headingSection",
      ],
    },
    story: { type: "string", enum: ["main"] },
    relationshipId: { type: "string" },
    noteId: { type: "integer" },
    headingBlockId: { type: "string" },
    headingContentHash: { type: "string" },
    headingLevel: { type: "integer", minimum: 1, maximum: 9 },
  },
  required: ["type"],
  additionalProperties: false,
} as const satisfies FolioAgentJsonObjectSchema;

export const FOLIO_COMMENT_ID_JSON_SCHEMA = {
  type: "string",
  description: "The comment id string from `read_comments`.",
} as const;

export type FolioAgentCommentId = {
  raw: string;
  numeric: number;
};

export const decodeSectionHandle = (
  value: unknown,
): FolioDocumentSectionHandle | null => {
  if (!isPlainObject(value)) {
    return null;
  }
  const headingBlockId = value["headingBlockId"];
  const headingContentHash = value["headingContentHash"];
  const headingLevel = value["headingLevel"];
  if (
    value["type"] !== "headingSection" ||
    value["story"] !== "main" ||
    !isNonEmptyString(headingBlockId) ||
    !isNonEmptyString(headingContentHash) ||
    !CONTENT_HASH_128_PATTERN.test(headingContentHash) ||
    typeof headingLevel !== "number" ||
    !Number.isInteger(headingLevel) ||
    headingLevel < 1 ||
    headingLevel > 9
  ) {
    return null;
  }
  return {
    type: "headingSection",
    story: "main",
    headingBlockId,
    headingContentHash,
    headingLevel,
  };
};

export const decodeStoryHandle = (
  value: unknown,
): FolioDocumentStoryHandle | null => {
  if (!isPlainObject(value)) {
    return null;
  }
  const type = value["type"];
  if (type === "main") {
    return { type };
  }
  if (type === "header" || type === "footer") {
    const relationshipId = value["relationshipId"];
    if (!isNonEmptyString(relationshipId)) {
      return null;
    }
    return { type, relationshipId };
  }
  if (type === "footnote" || type === "endnote") {
    const noteId = value["noteId"];
    if (typeof noteId !== "number" || !Number.isInteger(noteId)) {
      return null;
    }
    return { type, noteId };
  }
  return null;
};

/** Decode the editable header/footer subset of a story handle. */
export const decodeSuggestionStory = (
  value: unknown,
): FolioAgentSuggestionStory | null => {
  if (
    !isPlainObject(value) ||
    Object.keys(value).some((key) => key !== "type" && key !== "relationshipId")
  ) {
    return null;
  }
  const story = decodeStoryHandle(value);
  return story?.type === "header" || story?.type === "footer" ? story : null;
};

export const decodeMainStoryTextRangeHandle = (
  value: unknown,
): FolioAITextRangeHandle | null => {
  if (!isPlainObject(value)) {
    return null;
  }
  const blockId = value["blockId"];
  const startOffset = value["startOffset"];
  const endOffset = value["endOffset"];
  const selectedTextHash = value["selectedTextHash"];
  if (
    value["type"] !== "textRange" ||
    value["story"] !== "main" ||
    !isNonEmptyString(blockId) ||
    typeof startOffset !== "number" ||
    !Number.isInteger(startOffset) ||
    startOffset < 0 ||
    typeof endOffset !== "number" ||
    !Number.isInteger(endOffset) ||
    endOffset <= startOffset ||
    !isNonEmptyString(selectedTextHash) ||
    !NORMALIZED_TEXT_HASH_PATTERN.test(selectedTextHash)
  ) {
    return null;
  }
  return {
    type: "textRange",
    story: "main",
    blockId,
    startOffset,
    endOffset,
    selectedTextHash,
  };
};

export const decodeCommentId = (value: unknown): FolioAgentCommentId | null => {
  if (typeof value !== "string" || !/^\d+$/u.test(value)) {
    return null;
  }
  const numeric = Number(value);
  if (!Number.isSafeInteger(numeric)) {
    return null;
  }
  return { raw: value, numeric };
};

export { FOLIO_TEXT_RANGE_JSON_SCHEMA };

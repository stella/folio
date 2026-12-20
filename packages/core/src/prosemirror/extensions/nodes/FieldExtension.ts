/**
 * Field extensions — atomic inline fields (PAGE, NUMPAGES, REF, etc.).
 *
 * Ordinary fields are true ProseMirror leaves, so `textContent`, `textBetween`,
 * and the default plain-text clipboard serializer can use `leafText`.
 * Fields that preserve run metadata or inline structure use a distinct atomic
 * node with inline children; their visible text comes from those children.
 */

import type { Node as PMNode } from "prosemirror-model";
import { Plugin } from "prosemirror-state";

import { parseFieldInstruction } from "../../../docx/fieldParser";
import {
  expectFieldAttrs,
  isValidEmptyFieldResultRuns,
  isValidFieldCode,
} from "../../attrs";
import { RUN_CONTENT_INLINE_NODE_NAMES } from "../../runContentProjection";
import {
  isInsideField,
  selectionOutsideFields,
  STRUCTURED_FIELD_NODE_NAME,
} from "../../structuredFieldSelection";
import { createNodeExtension } from "../create";
import type { NodeExtension } from "../types";

type FieldOptions = {
  getInternalClipboardToken?: () => string;
};

const createFieldAttrs = () => ({
  fieldType: { default: "UNKNOWN" },
  instruction: { default: "" },
  displayText: { default: "" },
  _numberedRefBaseline: { default: undefined },
  fieldKind: { default: "simple" },
  // Three states, as `@w:fldLock` and `@w:dirty` have: `null` is the absence
  // that states nothing, and `false` is an explicit off the document authored.
  fldLock: { default: null },
  dirty: { default: null },
  // Whether `displayText` is a rendering fallback folio synthesized rather
  // than authored content (see `ComplexField.fieldResultIsFallback`).
  fieldResultIsFallback: { default: null },
  formFieldDataXml: { default: null },
  numberingChangeXml: { default: null },
  _docxEmptyResultRuns: { default: null },
  _docxFieldCode: { default: null },
});

/** A `data-` flag a pasted field carried: absent states nothing. */
const statedFlag = (value: string | undefined): boolean | null =>
  value === undefined ? null : value === "true";

const readEmptyResultRuns = (value: string | undefined) => {
  if (value === undefined) return null;
  try {
    const parsed: unknown = JSON.parse(value);
    return isValidEmptyFieldResultRuns(parsed) ? parsed : null;
  } catch {
    return null;
  }
};

const readFieldCode = (value: string | undefined) => {
  if (value === undefined) return null;
  try {
    const parsed: unknown = JSON.parse(value);
    return isValidFieldCode(parsed) ? parsed : null;
  } catch {
    return null;
  }
};

const readFieldDomAttrs = (dom: HTMLElement) => {
  const emptyResultRuns = readEmptyResultRuns(dom.dataset["emptyResultRuns"]);
  return {
    fieldType: dom.dataset["fieldType"] ?? "UNKNOWN",
    instruction: dom.dataset["instruction"] ?? "",
    displayText:
      (emptyResultRuns === null ? undefined : dom.dataset["displayText"]) ??
      dom.textContent ??
      "",
    fieldKind: dom.dataset["fieldKind"] ?? "simple",
    fldLock: statedFlag(dom.dataset["fldLock"]),
    dirty: statedFlag(dom.dataset["dirty"]),
    fieldResultIsFallback: statedFlag(dom.dataset["fieldResultIsFallback"]),
    formFieldDataXml: dom.dataset["formFieldDataXml"] ?? null,
    numberingChangeXml: dom.dataset["numberingChangeXml"] ?? null,
    _docxEmptyResultRuns: emptyResultRuns,
    _docxFieldCode: readFieldCode(dom.dataset["fieldCode"]),
  };
};

const getFieldDomAttrs = (node: PMNode) => {
  const {
    fieldType,
    instruction,
    fieldKind,
    fldLock,
    dirty,
    fieldResultIsFallback,
    formFieldDataXml,
    numberingChangeXml,
    _docxEmptyResultRuns,
    _docxFieldCode,
  } = expectFieldAttrs(node);
  return {
    class: `docx-field docx-field-${fieldType.toLowerCase()}`,
    "data-field-type": fieldType,
    "data-instruction": instruction,
    "data-field-kind": fieldKind,
    ...(fldLock === undefined ? {} : { "data-fld-lock": String(fldLock) }),
    ...(dirty === undefined ? {} : { "data-dirty": String(dirty) }),
    ...(fieldResultIsFallback === undefined
      ? {}
      : { "data-field-result-is-fallback": String(fieldResultIsFallback) }),
    ...(formFieldDataXml === undefined
      ? {}
      : { "data-form-field-data-xml": formFieldDataXml }),
    ...(numberingChangeXml === undefined
      ? {}
      : { "data-numbering-change-xml": numberingChangeXml }),
    ...(_docxEmptyResultRuns === undefined
      ? {}
      : { "data-empty-result-runs": JSON.stringify(_docxEmptyResultRuns) }),
    ...(_docxFieldCode === undefined
      ? {}
      : { "data-field-code": JSON.stringify(_docxFieldCode) }),
    style:
      "outline: 1px solid var(--doc-field-outline, rgba(200,200,200,0.4)); padding: 0 1px; border-radius: 2px;",
  };
};

const getFieldVisibleText = (node: PMNode): string => {
  const { fieldType, instruction, displayText } = expectFieldAttrs(node);
  if (displayText) {
    return displayText;
  }
  switch (fieldType) {
    case "PAGE":
      return "{page}";
    case "NUMPAGES":
      return "{pages}";
    case "DATE":
    case "TIME":
    case "CREATEDATE":
    case "SAVEDATE":
      return new Date().toLocaleDateString();
    case "MERGEFIELD":
      return `«${getMergeFieldName(instruction)}»`;
    default:
      return `{${fieldType}}`;
  }
};

export const FieldExtension: (
  options?: Partial<FieldOptions> | undefined,
) => NodeExtension = createNodeExtension<FieldOptions>({
  name: "field",
  schemaNodeName: "field",
  nodeSpec: (options) => ({
    inline: true,
    group: "inline",
    atom: true,
    selectable: true,
    attrs: createFieldAttrs(),
    leafText: getFieldVisibleText,
    parseDOM: [
      {
        tag: "span.docx-field:not([data-field-structured])",
        getAttrs: readFieldDomAttrs,
      },
    ],
    toDOM(node) {
      const { displayText, _docxEmptyResultRuns } = expectFieldAttrs(node);
      return [
        "span",
        {
          ...getFieldDomAttrs(node),
          ...(options.getInternalClipboardToken
            ? {
                "data-docx-internal-clipboard":
                  options.getInternalClipboardToken(),
              }
            : {}),
          ...(_docxEmptyResultRuns ? { "data-display-text": displayText } : {}),
        },
        getFieldVisibleText(node),
      ];
    },
  }),
});

export const StructuredFieldExtension: (
  options?: Partial<FieldOptions> | undefined,
) => NodeExtension = createNodeExtension<FieldOptions>({
  name: STRUCTURED_FIELD_NODE_NAME,
  schemaNodeName: STRUCTURED_FIELD_NODE_NAME,
  nodeSpec: (options) => ({
    inline: true,
    group: "inline",
    content: `(${[
      ...RUN_CONTENT_INLINE_NODE_NAMES,
      "bookmarkBoundary",
      "commentRangeBoundary",
      "commentReference",
      "rangeAnchor",
      "sdt",
    ].join(" | ")})+`,
    atom: true,
    selectable: true,
    attrs: createFieldAttrs(),
    parseDOM: [
      {
        tag: 'span.docx-field[data-field-structured="true"]',
        getAttrs(dom) {
          const fieldKind = dom.dataset["fieldKind"];
          const hasHyperlink = dom.querySelector("a[href]") !== null;
          if (
            (fieldKind === "complex" && hasHyperlink) ||
            (fieldKind !== "simple" && fieldKind !== "complex")
          ) {
            return false;
          }
          return readFieldDomAttrs(dom);
        },
      },
    ],
    toDOM(node) {
      return [
        "span",
        {
          ...getFieldDomAttrs(node),
          "data-field-structured": "true",
          // ProseMirror leaves a node with content editable, atom or not.
          contenteditable: "false",
          ...(options.getInternalClipboardToken
            ? {
                "data-docx-internal-clipboard":
                  options.getInternalClipboardToken(),
              }
            : {}),
        },
        0,
      ];
    },
  }),
  onSchemaReady: () => ({
    plugins: [
      new Plugin({
        props: {
          // A drop names its own position. Inside a field it has no gap to
          // go to, so the dragged content stays where it was.
          handleDrop(view, { clientX: left, clientY: top }) {
            const target = view.posAtCoords({ left, top });
            return target !== null && isInsideField(view.state.doc, target.pos);
          },
        },
        appendTransaction(_transactions, oldState, newState) {
          const outside = selectionOutsideFields(newState, oldState);
          return outside === undefined
            ? null
            : newState.tr.setSelection(outside);
        },
      }),
    ],
  }),
});

function getMergeFieldName(instruction: string): string {
  return parseFieldInstruction(instruction).argument ?? "";
}

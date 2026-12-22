import { TaggedError, type TaggedErrorClass } from "better-result";

import type {
  PreservedInline,
  Run,
  SimpleField,
  TrackedRunChange,
} from "../../types/document";
import { TRACKED_RUN_WORDPROCESSING_CHILDREN } from "../containerChildren.gen";
import { parseSimpleField as parseCapturedSimpleField } from "../fieldParser";
import { fieldStateAttributes } from "../fieldState";
import {
  captureVerbatimXml,
  createCapturedXmlSanitizer,
} from "../verbatimCapture";
import {
  getChildElements,
  getLocalName,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "../xmlParser";

const UnrepresentableTrackedFieldChildErrorBase: TaggedErrorClass<"UnrepresentableTrackedFieldChildError"> =
  TaggedError("UnrepresentableTrackedFieldChildError");

export class UnrepresentableTrackedFieldChildError extends UnrepresentableTrackedFieldChildErrorBase<{
  message: string;
}> {}

const TRACKED_FIELD_CAPTURE_NAMES: ReadonlySet<string> = new Set(
  TRACKED_RUN_WORDPROCESSING_CHILDREN,
);
const CAPTURED_SIMPLE_FIELD_CHILDREN: ReadonlySet<string> = new Set([
  "r",
  "fldData",
]);
const replayableFieldDataXml = createCapturedXmlSanitizer({
  allowedLocalNames: new Set(["fldData"]),
  allowedNamespaceUris: WORDPROCESSINGML_NAMESPACE_URIS,
  inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
});

/** Lower a tracked field into run-level structure before revision/link segmentation. */
export const trackedSimpleFieldContent = (
  field: SimpleField,
): TrackedRunChange["content"] => {
  const formatting = field.content.find(
    (item) => item.type === "run",
  )?.formatting;
  const structuralRun = (content: Run["content"]): Run => ({
    type: "run",
    content,
    ...(formatting && { formatting }),
  });
  let fieldDataXml: string | null = null;
  const result: SimpleField["content"] = [];
  for (const item of field.content) {
    if (item.type !== "preservedInline") {
      result.push(item);
      continue;
    }
    const captured = parseXml(item.xml, OOXML_NAMESPACE_SCOPE);
    const root = captured.elements?.at(0);
    if (
      captured.elements?.length !== 1 ||
      !root ||
      !WORDPROCESSINGML_NAMESPACE_URIS.has(root.namespaceUri ?? "")
    ) {
      throw new UnrepresentableTrackedFieldChildError({
        message:
          "A tracked field capture has no representable revision-level home.",
      });
    }
    const name = getLocalName(root.name);
    if (name === "fldData") {
      const data = replayableFieldDataXml(item.xml);
      if (!data || fieldDataXml !== null) {
        throw new UnrepresentableTrackedFieldChildError({
          message: "A tracked field requires at most one valid fldData child.",
        });
      }
      fieldDataXml = data;
      continue;
    }
    if (!TRACKED_FIELD_CAPTURE_NAMES.has(name)) {
      throw new UnrepresentableTrackedFieldChildError({
        message: `A tracked field capture cannot lower ${name} into a revision wrapper.`,
      });
    }
    result.push(item);
  }
  // fldData belongs to CT_FldChar, not CT_RunTrackChange. Keep its captured bytes
  // on the begin character; the parser retains this structure instead of assembling it.
  const begin = fieldDataXml
    ? structuralRun([
        {
          type: "preservedXml",
          text: "",
          xml: `<w:fldChar w:fldCharType="begin"${fieldStateAttributes(field)
            .map((attr) => ` ${attr}`)
            .join("")}>${fieldDataXml}</w:fldChar>`,
        },
      ])
    : structuralRun([
        {
          type: "fieldChar",
          charType: "begin",
          ...(field.fldLock !== undefined && { fldLock: field.fldLock }),
          ...(field.dirty !== undefined && { dirty: field.dirty }),
        },
      ]);
  return [
    begin,
    ...(field.instruction.length
      ? [structuralRun([{ type: "instrText", text: field.instruction }])]
      : []),
    structuralRun([{ type: "fieldChar", charType: "separate" }]),
    ...result,
    structuralRun([{ type: "fieldChar", charType: "end" }]),
  ];
};

/** A captured simple field that a transparent container could not model. */
export const trackedCapturedSimpleField = (
  item: PreservedInline,
): TrackedRunChange["content"] | null => {
  const captured = parseXml(item.xml, OOXML_NAMESPACE_SCOPE);
  const root = captured.elements?.at(0);
  if (
    captured.elements?.length !== 1 ||
    !root ||
    !WORDPROCESSINGML_NAMESPACE_URIS.has(root.namespaceUri ?? "") ||
    getLocalName(root.name) !== "fldSimple"
  ) {
    return null;
  }
  const children = getChildElements(root);
  const unsupported = children.find(
    (child) =>
      !WORDPROCESSINGML_NAMESPACE_URIS.has(child.namespaceUri ?? "") ||
      !CAPTURED_SIMPLE_FIELD_CHILDREN.has(getLocalName(child.name)),
  );
  if (unsupported) {
    throw new UnrepresentableTrackedFieldChildError({
      message: `A captured tracked field cannot lower ${getLocalName(unsupported.name)} into a revision wrapper.`,
    });
  }
  const field = parseCapturedSimpleField(root, null, null);
  const fieldData = children.find(
    (child) => getLocalName(child.name) === "fldData",
  );
  if (fieldData) {
    field.content.unshift({
      type: "preservedInline",
      xml: captureVerbatimXml(fieldData),
      text: "",
    });
  }
  return trackedSimpleFieldContent(field);
};

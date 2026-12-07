// A control that cannot act says why through `disabledReason` (an injected
// Button, a ToolbarButton) or a `ControlReasonHint` (a native button), never
// through `title`.
//
// A native `title` is not an accessible description, opens no tooltip on
// focus or touch, and a host design-system Button may not render it at all.
// Folio gates a control with `aria-disabled` (it stays focusable and says
// why), so any `title` beside `aria-disabled` is flagged. Native `disabled`
// is for a control with nothing to act on, whose `title` is its name or
// shortcut ("Undo (Ctrl+Z)"); there a `title` is flagged only when it
// switches with state, since a title that changes is an explanation.
//
// Flagged:
//   <Button aria-disabled title={reason} />
//   <ToolbarButton disabled={held} title={held ? heldReason : t("accept")} />
//   <button disabled={!ready} title={reason ?? t("next")} />
//
// Safe:
//   <Button aria-disabled disabledReason={reason} />
//   <ToolbarButton disabled={!canUndo} title={t("undoShortcut")} />
//   <button title={t("bold")} />                    // nothing gates it
//   <button {...(gate ? gatedProps : { title })} /> // typed per branch

import type { Rule } from "@oxlint/plugins";

type JsxAttribute = { name: string; value: unknown };

const jsxAttribute = (attribute: unknown): JsxAttribute | null => {
  if (
    typeof attribute !== "object" ||
    attribute === null ||
    !("type" in attribute) ||
    attribute.type !== "JSXAttribute" ||
    !("name" in attribute)
  ) {
    return null;
  }
  const name = attribute.name;
  return typeof name === "object" &&
    name !== null &&
    "type" in name &&
    name.type === "JSXIdentifier" &&
    "name" in name &&
    typeof name.name === "string"
    ? { name: name.name, value: "value" in attribute ? attribute.value : null }
    : null;
};

const STATE_DEPENDENT_EXPRESSIONS = new Set([
  "ConditionalExpression",
  "LogicalExpression",
]);

/** `title={a ? b : c}` or `title={a ?? b}`: a title that changes with state. */
const isStateDependent = (value: unknown): boolean => {
  if (
    typeof value !== "object" ||
    value === null ||
    !("type" in value) ||
    value.type !== "JSXExpressionContainer" ||
    !("expression" in value)
  ) {
    return false;
  }
  const expression = value.expression;
  return (
    typeof expression === "object" &&
    expression !== null &&
    "type" in expression &&
    typeof expression.type === "string" &&
    STATE_DEPENDENT_EXPRESSIONS.has(expression.type)
  );
};

const reasonNotInTitle = {
  meta: {
    type: "problem",
    messages: {
      reasonNotInTitle:
        "A gated control must not carry its reason in `title`: it is no accessible description and shows no tooltip on focus. Pass the reason as `disabledReason` (injected Button, ToolbarButton) or render a `ControlReasonHint` after a native button, and name the control with `aria-label`.",
    },
  },
  create(context) {
    return {
      JSXOpeningElement(node) {
        let title: JsxAttribute | null = null;
        let ariaDisabled = false;
        let disabled = false;
        for (const candidate of node.attributes) {
          const attribute = jsxAttribute(candidate);
          if (attribute === null) continue;
          if (attribute.name === "title") title = attribute;
          if (attribute.name === "aria-disabled") ariaDisabled = true;
          if (attribute.name === "disabled") disabled = true;
        }
        if (title === null) return;
        if (ariaDisabled || (disabled && isStateDependent(title.value))) {
          context.report({ node: node.name, messageId: "reasonNotInTitle" });
        }
      },
    };
  },
} satisfies Rule;

export default {
  meta: { name: "folio-control-reason" },
  rules: { "reason-not-in-title": reasonNotInTitle },
};

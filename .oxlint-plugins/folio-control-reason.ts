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
// switches with state (a `?:` or `&&` in it), since a title that changes is
// an explanation; a fallback (`title ?? defaultTitle`) is still a name.
//
// Attributes spread from an object literal count too, per branch of a
// `?:` that picks the object.
//
// Flagged:
//   <Button aria-disabled title={reason} />
//   <Button aria-disabled title={`${name}\n${reason}`} />
//   <Button {...{ "aria-disabled": true, title: reason }} />
//   <ToolbarButton disabled={held} title={held ? heldReason : t("accept")} />
//   <button disabled={!ready} title={(held && reason) || t("next")} />
//
// Safe:
//   <Button aria-disabled disabledReason={reason} />
//   <ToolbarButton disabled={!canUndo} title={t("undoShortcut")} />
//   <button title={t("bold")} />                    // nothing gates it
//   <button {...(gate ? gatedProps : { title })} /> // typed per branch

import type { JSXOpeningElement } from "oxc-parser";

type RuleContext = {
  report: (descriptor: {
    node: JSXOpeningElement["name"];
    messageId: "reasonNotInTitle";
  }) => void;
};

export type ControlAttribute = { name: string; value: unknown };

const jsxAttribute = (attribute: unknown): ControlAttribute | null => {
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

const isObject = (value: unknown): value is object =>
  typeof value === "object" && value !== null;

/** A property's static key (`title`, `"aria-disabled"`), or `null`. */
const propertyKey = (property: unknown): string | null => {
  if (!isObject(property) || !("type" in property)) return null;
  if (property.type !== "Property" || !("key" in property)) return null;
  if ("computed" in property && property.computed === true) return null;
  const key = property.key;
  if (!isObject(key) || !("type" in key)) return null;
  if (key.type === "Identifier" && "name" in key) {
    return typeof key.name === "string" ? key.name : null;
  }
  if (key.type === "Literal" && "value" in key) {
    return typeof key.value === "string" ? key.value : null;
  }
  return null;
};

/**
 * The attributes a spread may set, one list per branch: an object literal
 * gives its static keys (and `title` values), a `?:` gives each branch's,
 * and anything else gives nothing knowable.
 */
export const spreadBranches = (expression: unknown): ControlAttribute[][] => {
  if (!isObject(expression) || !("type" in expression)) return [[]];
  if (expression.type === "ParenthesizedExpression") {
    return "expression" in expression
      ? spreadBranches(expression.expression)
      : [[]];
  }
  if (
    expression.type === "ConditionalExpression" &&
    "consequent" in expression &&
    "alternate" in expression
  ) {
    return [
      ...spreadBranches(expression.consequent),
      ...spreadBranches(expression.alternate),
    ];
  }
  if (expression.type !== "ObjectExpression" || !("properties" in expression)) {
    return [[]];
  }
  const { properties } = expression;
  if (!Array.isArray(properties)) return [[]];
  return [
    properties.flatMap((property: unknown) => {
      const name = propertyKey(property);
      if (name === null || !isObject(property) || !("value" in property)) {
        return [];
      }
      return [{ name, value: property.value }];
    }),
  ];
};

/**
 * Whether an expression picks between values by state: a `?:` or an `&&`
 * anywhere in it. A bare fallback (`title ?? defaultTitle`) is a default
 * name, not an explanation.
 */
const picksByState = (node: unknown): boolean => {
  if (typeof node !== "object" || node === null) return false;
  if (Array.isArray(node)) return node.some(picksByState);
  if (!("type" in node)) return false;
  if (node.type === "ConditionalExpression") return true;
  if (
    node.type === "LogicalExpression" &&
    "operator" in node &&
    node.operator === "&&"
  ) {
    return true;
  }
  return Object.entries(node).some(
    ([key, value]) => key !== "parent" && picksByState(value),
  );
};

/**
 * `title={a ? b : c}` or `title={(a && b) || c}` (or the same as a spread
 * property's value): a title that changes with state.
 */
const isStateDependent = (value: unknown): boolean =>
  isObject(value) &&
  "type" in value &&
  (value.type === "JSXExpressionContainer"
    ? "expression" in value && picksByState(value.expression)
    : picksByState(value));

/** The effective `title` when it carries a reason. */
export const findReasonTitle = <Attribute extends ControlAttribute>(
  attributes: readonly Attribute[],
): Attribute | undefined => {
  const title = attributes.findLast((attribute) => attribute.name === "title");
  if (title === undefined) return undefined;
  const named = (name: string) =>
    attributes.some((attribute) => attribute.name === name);
  return named("aria-disabled") ||
    (named("disabled") && isStateDependent(title.value))
    ? title
    : undefined;
};

const reasonNotInTitle = {
  meta: {
    type: "problem",
    messages: {
      reasonNotInTitle:
        "A gated control must not carry its reason in `title`: it is no accessible description and shows no tooltip on focus. Pass the reason as `disabledReason` (injected Button, ToolbarButton) or render a `ControlReasonHint` inside a native button, and name the control with `aria-label`.",
    },
  },
  create(context: RuleContext) {
    return {
      JSXOpeningElement(node: JSXOpeningElement) {
        let branches: ControlAttribute[][] = [[]];
        for (const candidate of node.attributes) {
          const attribute = jsxAttribute(candidate);
          if (attribute !== null) {
            for (const branch of branches) branch.push(attribute);
            continue;
          }
          if (
            isObject(candidate) &&
            "type" in candidate &&
            candidate.type === "JSXSpreadAttribute" &&
            "argument" in candidate
          ) {
            const spread = spreadBranches(candidate.argument);
            branches = branches.flatMap((branch) =>
              spread.map((more) => branch.concat(more)),
            );
          }
        }
        if (branches.some((branch) => findReasonTitle(branch) !== undefined)) {
          context.report({ node: node.name, messageId: "reasonNotInTitle" });
        }
      },
    };
  },
};

export default {
  meta: { name: "folio-control-reason" },
  rules: { "reason-not-in-title": reasonNotInTitle },
};

/**
 * A Vue control acts on its click, never on a press start. Enter, Space and
 * assistive technology activate a control by dispatching `click` alone, so an
 * action bound to `mousedown` (or `pointerdown`, `touchstart`) on a button,
 * link, component or activatable role is unreachable without a pointer. A
 * control that must keep the editor's focus or selection cancels the press
 * with a bare `@mousedown.prevent` and acts on `@click`.
 */
import { parse, type SFCTemplateBlock } from "@vue/compiler-sfc";
import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import { scanTestTimeout } from "../test/scan-timeout";
import {
  type Node,
  nodeText,
  parseLikeTypeScript,
  staticStringValue,
} from "./lib/oxc-ast";

setDefaultTimeout(scanTestTimeout(30_000));

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const SOURCE_GLOB = "packages/*/src/**/*.vue";

const PRESS_START_EVENTS: ReadonlySet<string> = new Set([
  "mousedown",
  "pointerdown",
  "touchstart",
]);
const ACTIVATABLE_TAGS: ReadonlySet<string> = new Set(["a", "button"]);
/** `<input>` types a click activates; a text field's press selects text. */
const ACTIVATABLE_INPUT_TYPES: ReadonlySet<string> = new Set([
  "button",
  "checkbox",
  "image",
  "radio",
  "reset",
  "submit",
]);
const ACTIVATABLE_ROLES: ReadonlySet<string> = new Set([
  "button",
  "checkbox",
  "link",
  "menuitem",
  "menuitemcheckbox",
  "menuitemradio",
  "option",
  "radio",
  "switch",
  "tab",
  "treeitem",
]);

/**
 * Press-start handlers that are pointer interactions, not a control's
 * action, by file and handler expression (whitespace collapsed). Each one
 * sits on an element whose role arrives through a `v-bind` object, so the
 * guard cannot rule the element out.
 */
const POINTER_ONLY_HANDLERS: Readonly<Record<string, readonly string[]>> = {
  // Ruler markers start a drag on press; their keyboard path is the
  // slider role and arrow keys bound through `controls.*.attributes`.
  "packages/vue/src/components/ui/HorizontalRuler.vue": [
    "editable ? startDrag('leftMargin', $event) : null",
    "editable ? startDrag('rightMargin', $event) : null",
    "editable ? startDrag('firstLineIndent', $event) : null",
    "startDrag('leftIndent', $event)",
    "startDrag('rightIndent', $event)",
  ],
  "packages/vue/src/components/ui/VerticalRuler.vue": [
    "startDrag('topMargin', $event)",
    "startDrag('bottomMargin', $event)",
  ],
};

type TemplateAst = NonNullable<SFCTemplateBlock["ast"]>;
type TemplateNode = TemplateAst["children"][number];
type ElementNode = Extract<TemplateNode, { tagType: unknown }>;
type ElementProp = ElementNode["props"][number];

type Finding = { line: number; handler: string };

const collapse = (text: string): string => text.replace(/\s+/gu, " ").trim();

const isComponentTag = (tag: string): boolean =>
  tag === "component" || /^[A-Z]/u.test(tag) || tag.includes("-");

/**
 * Whether an element may be activated by a click it does not see as a
 * pointer press. A role (or an `<input>` type) bound dynamically or spread
 * from an object is unknown, and a component may render a button, so all
 * three count.
 */
const isActivatable = (element: ElementNode): boolean => {
  if (ACTIVATABLE_TAGS.has(element.tag) || isComponentTag(element.tag)) {
    return true;
  }
  const isInput = element.tag === "input";
  return element.props.some((prop) => {
    if (!("exp" in prop)) {
      const value = prop.value?.content.trim().toLowerCase() ?? "";
      return (
        (prop.name === "role" && ACTIVATABLE_ROLES.has(value)) ||
        (isInput && prop.name === "type" && ACTIVATABLE_INPUT_TYPES.has(value))
      );
    }
    if (prop.name !== "bind") return false;
    const { arg } = prop;
    if (arg === undefined) return true;
    if (!("isStatic" in arg) || !arg.isStatic) return true;
    return arg.content === "role" || (isInput && arg.content === "type");
  });
};

const staticArg = (prop: ElementProp): string | undefined => {
  if (!("exp" in prop) || prop.arg === undefined) return undefined;
  const { arg } = prop;
  return "isStatic" in arg && arg.isStatic ? arg.content : undefined;
};

/** A listener prop name (`onMousedown`, `on-mousedown`, `onMousedownCapture`). */
const isPressStartProp = (name: string): boolean => {
  const lower = name.toLowerCase();
  return (
    lower.startsWith("on") &&
    PRESS_START_EVENTS.has(
      lower.replace(/^on-?/u, "").replace(/(?:capture|once|passive)+$/u, ""),
    )
  );
};

/** One entry of an object literal: its static key, or how the key is unknown. */
type ObjectEntry =
  | { kind: "static"; key: string; value: string }
  | { kind: "computed" | "spread"; value: string };

const unparenthesized = (node: Node): Node =>
  node.type === "ParenthesizedExpression"
    ? unparenthesized(node.expression)
    : node;

/** The entries of an object literal expression; `undefined` for any other expression. */
const objectLiteralEntries = (source: string): ObjectEntry[] | undefined => {
  const text = `(${source});`;
  const { program } = parseLikeTypeScript("binding.ts", text, "ts");
  const statement = program.body.at(0);
  if (program.body.length !== 1 || statement?.type !== "ExpressionStatement") {
    return undefined;
  }
  const expression = unparenthesized(statement.expression);
  if (expression.type !== "ObjectExpression") return undefined;
  return expression.properties.map((property): ObjectEntry => {
    if (property.type === "SpreadElement") {
      return { kind: "spread", value: nodeText(text, property) };
    }
    const key =
      property.key.type === "Identifier"
        ? property.key.name
        : staticStringValue(property.key);
    return property.computed || key === undefined
      ? { kind: "computed", value: nodeText(text, property) }
      : { kind: "static", key, value: nodeText(text, property.value) };
  });
};

/**
 * The press-start handlers a prop binds. A `v-on` listener object that is
 * not a literal, a dynamic event name, and a literal key that cannot be read
 * all count. A `v-bind` object that is not a literal, or a spread inside a
 * literal one, is not read: it may carry `onMousedown` unseen.
 */
const pressStartHandlers = (prop: ElementProp): string[] => {
  if (!("exp" in prop)) {
    return isPressStartProp(prop.name)
      ? [prop.value?.content ?? prop.name]
      : [];
  }
  const expression = prop.exp?.loc.source;
  if (prop.name === "on") {
    if (prop.arg === undefined) {
      const entries = objectLiteralEntries(expression ?? "");
      if (entries === undefined) return [`v-on="${expression ?? ""}"`];
      return entries.flatMap((entry) =>
        entry.kind !== "static" || PRESS_START_EVENTS.has(entry.key)
          ? [entry.value]
          : [],
      );
    }
    const event = staticArg(prop);
    if (event === undefined) return [prop.loc.source];
    return PRESS_START_EVENTS.has(event) && expression !== undefined
      ? [expression]
      : [];
  }
  if (prop.name === "bind") {
    if (prop.arg === undefined) {
      return (objectLiteralEntries(expression ?? "") ?? []).flatMap((entry) => {
        switch (entry.kind) {
          case "static":
            return isPressStartProp(entry.key) ? [entry.value] : [];
          case "computed":
            return [entry.value];
          case "spread":
            return [];
          default:
            entry satisfies never;
            return panic("Unknown object literal entry");
        }
      });
    }
    const name = staticArg(prop);
    return name !== undefined && isPressStartProp(name)
      ? [expression ?? prop.loc.source]
      : [];
  }
  return [];
};

const pressStartActions = (file: string, source: string): Finding[] => {
  const { descriptor, errors } = parse(source, { filename: file });
  if (errors.length > 0) {
    panic(`${file}: SFC parse failed: ${errors.map(String).join("; ")}`);
  }
  if (descriptor.template === null) return [];
  const ast =
    descriptor.template.ast ?? panic(`${file}: template has no parsed AST`);
  const findings: Finding[] = [];
  const visit = (nodes: readonly TemplateNode[]): void => {
    for (const node of nodes) {
      if (!("tagType" in node)) continue;
      if (isActivatable(node)) {
        for (const prop of node.props) {
          for (const handler of pressStartHandlers(prop)) {
            findings.push({
              line: prop.loc.start.line,
              handler: collapse(handler),
            });
          }
        }
      }
      visit(node.children);
    }
  };
  visit(ast.children);
  return findings;
};

test("Vue controls act on click, not on a press start", () => {
  const files = [
    ...new Bun.Glob(SOURCE_GLOB).scanSync({ cwd: REPO_ROOT }),
  ].toSorted();
  expect(files.length).toBeGreaterThan(50);
  const violations: string[] = [];
  const allowed = new Set<string>();
  for (const file of files) {
    const source = readFileSync(path.join(REPO_ROOT, file), "utf8");
    const pointerOnly = POINTER_ONLY_HANDLERS[file] ?? [];
    for (const { line, handler } of pressStartActions(file, source)) {
      if (pointerOnly.includes(handler)) {
        allowed.add(`${file}: ${handler}`);
        continue;
      }
      violations.push(`${file}:${line}: ${handler}`);
    }
  }
  expect(violations).toEqual([]);
  // A stale entry would let a future control reuse the exemption.
  const listed = Object.entries(POINTER_ONLY_HANDLERS).flatMap(
    ([file, handlers]) => handlers.map((handler) => `${file}: ${handler}`),
  );
  expect([...allowed].toSorted()).toEqual(listed.toSorted());
});

const sfc = (template: string) =>
  `<template>\n${template}\n</template>\n<script setup lang="ts">\n</script>\n`;

test("a press-start action on a control is found", () => {
  for (const [template, handler] of [
    ['<button @mousedown.prevent="apply">Go</button>', "apply"],
    ['<button v-on:mousedown="apply">Go</button>', "apply"],
    ['<button @pointerdown="apply">Go</button>', "apply"],
    ['<a href="#x" @mousedown="go()">x</a>', "go()"],
    ['<div role="menuitem" @mousedown.prevent="pick(item)" />', "pick(item)"],
    ['<li role="option" @touchstart="pick(item)" />', "pick(item)"],
    ['<div :role="kind" @mousedown="pick" />', "pick"],
    ['<div v-bind="attrs" @mousedown="pick" />', "pick"],
    ['<FolioButton @mousedown.prevent="findNext">x</FolioButton>', "findNext"],
    ['<folio-button @mousedown="findNext" />', "findNext"],
    ['<button :onMousedown="apply" />', "apply"],
    ['<button v-on="listeners" />', 'v-on="listeners"'],
    ['<button @[eventName]="apply" />', '@[eventName]="apply"'],
    ['<button v-on="{ mousedown: apply, click: other }" />', "apply"],
    ['<button v-on="{ [eventName]: apply }" />', "[eventName]: apply"],
    ['<button v-on="{ ...listeners }" />', "...listeners"],
    ['<button v-bind="{ onMousedown: apply, title }" />', "apply"],
    ["<button v-bind=\"{ 'onPointerdown': apply }\" />", "apply"],
    ['<button v-bind="{ onMousedownCapture: apply }" />', "apply"],
    ['<button v-bind="{ [handlerName]: apply }" />', "[handlerName]: apply"],
    ['<button :onMousedownOnce="apply" />', "apply"],
    ['<input type="button" @mousedown="apply" />', "apply"],
    ['<input type="submit" @mousedown="apply" />', "apply"],
    ['<input type="reset" @mousedown="apply" />', "apply"],
    ['<input type="image" @mousedown="apply" />', "apply"],
    ['<input type="checkbox" @mousedown="toggle" />', "toggle"],
    ['<input type="radio" @pointerdown="pick" />', "pick"],
    ['<input :type="kind" @mousedown="apply" />', "apply"],
    [
      '<div v-if="open"><span><button @mousedown="apply" /></span></div>',
      "apply",
    ],
  ] as const) {
    expect({
      template,
      handlers: pressStartActions("fixture.vue", sfc(template)).map(
        (finding) => finding.handler,
      ),
    }).toEqual({ template, handlers: [handler] });
  }
});

test("a cancelled press, a click action or a pointer surface is not flagged", () => {
  for (const template of [
    '<button @mousedown.prevent @click="apply">Go</button>',
    '<button @mousedown.stop @click="apply">Go</button>',
    '<FolioButton @mousedown.prevent @click="findNext">x</FolioButton>',
    '<div role="menu" @mousedown.prevent><button @click="pick" /></div>',
    '<div class="backdrop" @mousedown.self="close" />',
    '<div class="handle" @mousedown.prevent.stop="startResize($event)" />',
    '<div role="dialog" @mousedown="onPanelMouseDown" />',
    '<aside @mousedown="onSidebarMouseDown" />',
    '<button @keydown="onKey" @click="apply" />',
    '<button v-on="{ click: apply }" />',
    '<button v-on="{ click: apply, keydown: onKey }" />',
    '<button v-bind="{ onClick: apply, title }" />',
    // Not read: a bound object that is not a literal, or a spread in one.
    '<button v-bind="buttonAttrs(gate)" />',
    '<button v-bind="{ ...attrs, title }" />',
    '<input @mousedown="startSelect" />',
    '<input type="text" @mousedown="startSelect" />',
  ]) {
    expect({
      template,
      findings: pressStartActions("fixture.vue", sfc(template)),
    }).toEqual({ template, findings: [] });
  }
});

test("an unparsable component fails the guard instead of passing it", () => {
  expect(() =>
    pressStartActions("broken.vue", "<template><button></template>"),
  ).toThrow();
});

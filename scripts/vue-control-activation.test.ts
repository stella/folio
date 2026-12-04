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

setDefaultTimeout(scanTestTimeout(30_000));

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const SOURCE_GLOB = "packages/*/src/**/*.vue";

const PRESS_START_EVENTS: ReadonlySet<string> = new Set([
  "mousedown",
  "pointerdown",
  "touchstart",
]);
const ACTIVATABLE_TAGS: ReadonlySet<string> = new Set(["a", "button"]);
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
 * pointer press. A role bound dynamically or spread from an object is
 * unknown, and a component may render a button, so both count.
 */
const isActivatable = (element: ElementNode): boolean =>
  ACTIVATABLE_TAGS.has(element.tag) ||
  isComponentTag(element.tag) ||
  element.props.some((prop) => {
    if (!("exp" in prop)) {
      return (
        prop.name === "role" &&
        ACTIVATABLE_ROLES.has(prop.value?.content.trim() ?? "")
      );
    }
    if (prop.name !== "bind") return false;
    const { arg } = prop;
    if (arg === undefined) return true;
    return !("isStatic" in arg) || !arg.isStatic || arg.content === "role";
  });

const staticArg = (prop: ElementProp): string | undefined => {
  if (!("exp" in prop) || prop.arg === undefined) return undefined;
  const { arg } = prop;
  return "isStatic" in arg && arg.isStatic ? arg.content : undefined;
};

const isPressStartProp = (name: string): boolean =>
  PRESS_START_EVENTS.has(name.toLowerCase().replace(/^on-?/u, ""));

/**
 * The press-start handler a prop binds, if it binds one. Listener objects
 * (`v-on="…"`) and dynamic event names cannot be read, so they count.
 */
const pressStartHandler = (prop: ElementProp): string | undefined => {
  if (!("exp" in prop)) {
    return prop.name.toLowerCase().startsWith("on") &&
      isPressStartProp(prop.name)
      ? (prop.value?.content ?? prop.name)
      : undefined;
  }
  const expression = prop.exp?.loc.source;
  if (prop.name === "on") {
    if (prop.arg === undefined) return `v-on="${expression ?? ""}"`;
    const event = staticArg(prop);
    if (event === undefined) return prop.loc.source;
    return PRESS_START_EVENTS.has(event) && expression !== undefined
      ? expression
      : undefined;
  }
  if (prop.name === "bind") {
    const name = staticArg(prop);
    return name !== undefined && /^on-?/iu.test(name) && isPressStartProp(name)
      ? (expression ?? prop.loc.source)
      : undefined;
  }
  return undefined;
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
          const handler = pressStartHandler(prop);
          if (handler !== undefined) {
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

/**
 * A gated Vue control carries its reason in a `ControlReasonHint`, never in
 * `title`: a native `title` is no accessible description and shows no
 * tooltip on focus or touch. Mirrors the React rule
 * `folio-control-reason/reason-not-in-title` (oxlint does not read Vue
 * templates): a `title` beside `aria-disabled` is flagged, and a `title`
 * that switches with state beside `disabled`, since a natively disabled
 * control's static `title` is its name. A `v-bind` object chosen per state
 * (`held ? { 'aria-disabled': 'true' } : { title }`) is typed per branch and
 * passes, as does a fallback name (`title ?? defaultTitle`).
 */
import { parse, type SFCTemplateBlock } from "@vue/compiler-sfc";
import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  type ControlAttribute,
  findReasonTitle,
  spreadBranches,
} from "../.oxlint-plugins/folio-control-reason";
import { scanTestTimeout } from "../test/scan-timeout";
import { parseLikeTypeScript } from "./lib/oxc-ast";

setDefaultTimeout(scanTestTimeout(30_000));

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const SOURCE_GLOB = "packages/*/src/**/*.vue";

type TemplateAst = NonNullable<SFCTemplateBlock["ast"]>;
type TemplateNode = TemplateAst["children"][number];
type ElementNode = Extract<TemplateNode, { tagType: unknown }>;
type ElementProp = ElementNode["props"][number];

/** The attribute a prop sets (`title`, `:title`), or `undefined`. */
const attributeName = (prop: ElementProp): string | undefined => {
  if (!("exp" in prop)) return prop.name;
  if (prop.name !== "bind" || prop.arg === undefined) return undefined;
  return "isStatic" in prop.arg && prop.arg.isStatic
    ? prop.arg.content
    : undefined;
};

const bindingExpression = (prop: ElementProp) => {
  if (!("exp" in prop) || !prop.exp || !("content" in prop.exp)) {
    return undefined;
  }
  const { program } = parseLikeTypeScript(
    "binding.ts",
    `(${prop.exp.content});`,
    "ts",
  );
  const statement = program.body.at(0);
  return statement?.type === "ExpressionStatement"
    ? statement.expression
    : undefined;
};

type VueAttribute = ControlAttribute & { line: number };

const propBranches = (prop: ElementProp): VueAttribute[][] => {
  const name = attributeName(prop);
  const line = prop.loc.start.line;
  if (name !== undefined) {
    return [
      [
        {
          name,
          value: name === "title" ? bindingExpression(prop) : undefined,
          line,
        },
      ],
    ];
  }
  if (!("exp" in prop) || prop.name !== "bind" || prop.arg !== undefined) {
    return [[]];
  }
  return spreadBranches(bindingExpression(prop)).map((branch) =>
    branch.map((attribute) => ({ ...attribute, line })),
  );
};

const reasonsInTitle = (file: string, source: string): number[] => {
  const { descriptor, errors } = parse(source, { filename: file });
  if (errors.length > 0) {
    panic(`${file}: SFC parse failed: ${errors.map(String).join("; ")}`);
  }
  if (descriptor.template === null) return [];
  const ast =
    descriptor.template.ast ?? panic(`${file}: template has no parsed AST`);
  const lines: number[] = [];
  const visit = (nodes: readonly TemplateNode[]): void => {
    for (const node of nodes) {
      if (!("tagType" in node)) continue;
      let branches: VueAttribute[][] = [[]];
      for (const prop of node.props) {
        const choices = propBranches(prop);
        branches = branches.flatMap((branch) =>
          choices.map((choice) => [...branch, ...choice]),
        );
      }
      const title = branches
        .map(findReasonTitle)
        .find((candidate) => candidate !== undefined);
      if (title !== undefined) lines.push(title.line);
      visit(node.children);
    }
  };
  visit(ast.children);
  return lines;
};

test("no gated Vue control carries its reason in title", () => {
  const files = [
    ...new Bun.Glob(SOURCE_GLOB).scanSync({ cwd: REPO_ROOT }),
  ].toSorted();
  expect(files.length).toBeGreaterThan(50);
  const violations = files.flatMap((file) =>
    reasonsInTitle(file, readFileSync(path.join(REPO_ROOT, file), "utf8")).map(
      (line) => `${file}:${line}`,
    ),
  );
  expect(violations).toEqual([]);
});

const sfc = (template: string) =>
  `<template>\n${template}\n</template>\n<script setup lang="ts">\n</script>\n`;

test("a reason in title on a gated control is found", () => {
  for (const template of [
    '<button aria-disabled="true" title="Start editing" />',
    '<button :aria-disabled="gated" :title="reason" />',
    '<FolioButton aria-disabled="true" :title="`${name}\\n${reason}`" />',
    '<button :disabled="held" :title="held ? reason : t(\'accept\')" />',
    '<button disabled :title="(held && reason) || name" />',
    "<button v-bind=\"{ 'aria-disabled': true, title: reason }\" />",
    '<button disabled title="Bold" v-bind="{ title: held ? reason : name }" />',
  ]) {
    expect({ template, lines: reasonsInTitle("x.vue", sfc(template)) }).toEqual(
      { template, lines: [2] },
    );
  }
});

test("a name on a disabled control, a hint, or a per-state v-bind passes", () => {
  for (const template of [
    '<button :disabled="!canUndo" :title="t(\'undo\')" />',
    '<button title="Bold" />',
    '<button disabled v-bind="{ title: held ? reason : name }" title="Bold" />',
    '<button aria-disabled="true"><ControlReasonHint :reason="reason" /></button>',
    "<button v-bind=\"held ? { 'aria-disabled': 'true' } : { title: name }\" />",
  ]) {
    expect({ template, lines: reasonsInTitle("x.vue", sfc(template)) }).toEqual(
      { template, lines: [] },
    );
  }
});

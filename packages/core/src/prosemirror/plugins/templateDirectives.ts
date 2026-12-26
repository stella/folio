/**
 * Template-directives scan plugin.
 *
 * Scans the document for legal-template markers and exposes their
 * PM ranges so the paged-canvas overlay can paint rich widgets
 * (field chips, conditional/loop bands) in place of the raw
 * `{{ ... }}` / `{% ... %}` text. Mirrors the anonymization plugin's
 * shape via the shared {@link createDocScanPlugin} factory; the
 * document text is the only input, so there is no host-pushed config.
 *
 * The grammar itself is NOT defined here: the kinds and the marker
 * parser come from `@stll/template-conditions` ({@link scanMarkers}),
 * the docxtpl dialect of Jinja the fill pipeline uses. This file only
 * maps the scanner's text offsets onto ProseMirror positions, so a new
 * directive added to the shared grammar is highlighted here
 * automatically.
 */

import type { Node as PMNode } from "prosemirror-model";
import type { EditorState, Plugin, PluginKey } from "prosemirror-state";

import {
  assertNever,
  type DirectiveKind,
  isBlockDirectiveKind,
  type MarkerMeta,
  scanMarkers,
  type ScannedMarker,
} from "@stll/template-conditions";

import { createPluginKeyOwner } from "../pluginKeyOwner";
import { createDocScanPlugin, getDocScanRanges } from "./createDocScanPlugin";
import type { DocScanState } from "./createDocScanPlugin";
import {
  collectTextblockChunks,
  joinChunks,
  offsetToDocPos,
} from "./pmTextScan";

export type { DirectiveKind };

export type DirectiveRange = {
  /** Inclusive PM doc position of the marker start. */
  from: number;
  /** Exclusive PM doc position of the marker end. */
  to: number;
  kind: DirectiveKind;
  /**
   * Field path, clause name, key, condition, or — for a `for` marker — the
   * array path the loop iterates (`{% for row in items %}` ⇒ `items`).
   */
  expr: string;
  /**
   * For an `if` / `elif` whose body is one field path plus a filter chain
   * (`{% if consented | checkbox | label("…") %}`), that path; `expr` keeps
   * the body as authored. Unset for every other tag.
   */
  conditionPath?: string;
  /** Clause-slot version selector, e.g. "v3" or "latest". */
  clauseVersion?: string;
  /** Loop alias of a `for` marker (`{% for row in items %}` ⇒ `row`); unset
   *  for every other kind. */
  alias?: string;
  /** True for block directives that occupy their own paragraph. */
  block: boolean;
};

/**
 * The body of an `if` / `elif` tag as authored: its inner text after the
 * keyword. The grammar reads a body that is one path plus a filter chain as
 * that path, with the chain in `filters`; the document still holds the whole
 * body, and that is what a host keys a condition by.
 */
const conditionBody = ({ inner, meta }: ScannedMarker): string =>
  inner.slice(meta.kind.length).trim();

/** The display expression for a marker (field path, clause name, key,
 *  condition as authored, loop array path, loop property). */
const directiveExpr = (marker: ScannedMarker): string => {
  const { meta } = marker;
  switch (meta.kind) {
    case "placeholder":
      return meta.expr;
    case "clause":
      return meta.name;
    case "num":
    case "ref":
      return meta.key;
    case "loop":
      return meta.property;
    case "if":
    case "elif":
      return conditionBody(marker);
    case "for":
      return meta.path;
    case "else":
    case "endif":
    case "endfor":
      return "";
    default:
      return assertNever(meta);
  }
};

/** Block-directive openers (`{% if %}`, `{% for %}`) that start a gutter-rail band. */
const BLOCK_OPENER_KINDS = new Set<DirectiveKind>(["if", "for"]);
/** Block-directive closers (`{% endif %}`, `{% endfor %}`) that end a gutter-rail band. */
const BLOCK_CLOSER_KINDS = new Set<DirectiveKind>(["endif", "endfor"]);

/**
 * Nesting depth (0-based) of every block-directive opener, derived purely from
 * the scanned ranges by containment: walk the block openers/closers in document
 * order with a kind-aware stack, and record each opener's depth as the stack size
 * before it is pushed. Only `block:true` if/for pairs participate (inline markers
 * resolve within a paragraph and get no rail).
 *
 * Matching is kind-aware so a mid-edit / unbalanced template stays sane: a closer
 * pops the nearest opener of the *same family* (`{% endif %}` ⇒ `{% if %}`,
 * `{% endfor %}` ⇒ `{% for %}`), dropping any still-open openers nested above it;
 * a closer with no matching opener is ignored (never decrements a foreign block's
 * depth). A blind open/close counter would mis-count here: e.g. a stray
 * `{% endfor %}` between `{% if %}` and a nested `{% for %}` would wrongly pull
 * the inner `{% for %}` back to depth 0.
 *
 * Keyed by the opener's `from` PM position, which is unique per marker, so the
 * overlay can look a band's depth up from its opener range. This is a pure
 * function of the ranges (no layout), hence unit-testable in isolation; the
 * overlay caps the *visual* indentation separately.
 */
export const computeBlockDepths = (
  ranges: readonly DirectiveRange[],
): Map<number, number> => {
  const depths = new Map<number, number>();
  const stack: DirectiveKind[] = [];
  const ordered = ranges
    .filter(
      (r) =>
        r.block &&
        (BLOCK_OPENER_KINDS.has(r.kind) || BLOCK_CLOSER_KINDS.has(r.kind)),
    )
    .slice()
    .sort((a, b) => a.from - b.from);
  for (const range of ordered) {
    if (BLOCK_OPENER_KINDS.has(range.kind)) {
      depths.set(range.from, stack.length);
      stack.push(range.kind);
      continue;
    }
    const wantOpener: DirectiveKind = range.kind === "endif" ? "if" : "for";
    const matchIdx = stack.lastIndexOf(wantOpener);
    if (matchIdx !== -1) {
      stack.length = matchIdx;
    }
  }
  return depths;
};

/** The loop alias a `for` marker binds, or undefined for every other kind. */
const directiveAlias = (meta: MarkerMeta): string | undefined =>
  meta.kind === "for" ? meta.alias : undefined;

/** The path a condition's filter chain configures, or undefined without a chain. */
const directiveConditionPath = (meta: MarkerMeta): string | undefined =>
  (meta.kind === "if" || meta.kind === "elif") && meta.filters.length > 0
    ? meta.expr
    : undefined;

/** The directives of one textblock, with positions relative to it. */
const scanTextblock = (block: PMNode): readonly DirectiveRange[] => {
  const ranges: DirectiveRange[] = [];

  for (const chunks of collectTextblockChunks(block, 0)) {
    const joined = joinChunks(chunks);
    const trimmed = joined.trim();

    // A whole paragraph that is a single block directive gets a block range
    // spanning the line (the overlay pairs opener→closer into a gutter rail).
    const lineMarkers = scanMarkers(trimmed);
    const sole = lineMarkers.length === 1 ? lineMarkers[0] : undefined;
    if (sole && sole.raw === trimmed && isBlockDirectiveKind(sole.meta.kind)) {
      const last = chunks.at(-1);
      const alias = directiveAlias(sole.meta);
      const conditionPath = directiveConditionPath(sole.meta);
      ranges.push({
        from: chunks[0]?.start ?? 0,
        to: last ? (last.end ?? last.start + last.text.length) : 0,
        kind: sole.meta.kind,
        expr: directiveExpr(sole),
        block: true,
        ...(alias !== undefined ? { alias } : {}),
        ...(conditionPath !== undefined ? { conditionPath } : {}),
      });
      continue;
    }

    // Otherwise, inline markers. Mid-line if/elif/else/endif and
    // `{% for %}`/`{% endfor %}` are emitted with `block:false`: the fill engine
    // resolves inline conditional spans and inline loops within a paragraph,
    // so they get the marker tint and join the outline, while the gutter-rail
    // bands stay block-only (the overlay checks `block`).
    for (const marker of scanMarkers(joined)) {
      const clauseVersion =
        marker.meta.kind === "clause" ? marker.meta.version : undefined;
      const alias = directiveAlias(marker.meta);
      const conditionPath = directiveConditionPath(marker.meta);
      ranges.push({
        from: offsetToDocPos(chunks, marker.start),
        to: offsetToDocPos(chunks, marker.end, "end"),
        kind: marker.meta.kind,
        expr: directiveExpr(marker),
        block: false,
        ...(clauseVersion !== undefined ? { clauseVersion } : {}),
        ...(alias !== undefined ? { alias } : {}),
        ...(conditionPath !== undefined ? { conditionPath } : {}),
      });
    }
  }

  return ranges;
};

/** An edit keeps the node of every block it leaves alone, and so its scan. */
const scannedTextblocks = new WeakMap<PMNode, readonly DirectiveRange[]>();

export const scanDirectives = (doc: PMNode): DirectiveRange[] => {
  const ranges: DirectiveRange[] = [];
  doc.descendants((node, position) => {
    if (!node.isTextblock) return true;
    let scanned = scannedTextblocks.get(node);
    if (scanned === undefined) {
      scanned = scanTextblock(node);
      scannedTextblocks.set(node, scanned);
    }
    for (const range of scanned)
      ranges.push({
        ...range,
        from: range.from + position,
        to: range.to + position,
      });
    return false;
  });
  return ranges;
};

export const templateDirectivesKey: Readonly<{
  key: string;
  createKey: () => PluginKey<DocScanState<undefined, DirectiveRange>>;
  owns: (plugin: Plugin<DocScanState<undefined, DirectiveRange>>) => boolean;
  get: (
    state: EditorState,
  ) => Plugin<DocScanState<undefined, DirectiveRange>> | undefined;
  getState: (
    state: EditorState,
  ) => DocScanState<undefined, DirectiveRange> | undefined;
}> =
  createPluginKeyOwner<DocScanState<undefined, DirectiveRange>>(
    "templateDirectives",
  );

export type TemplateDirectivesPluginOptions = {
  onRangesChange?: (ranges: readonly DirectiveRange[]) => void;
};

export const createTemplateDirectivesPlugin = ({
  onRangesChange,
}: TemplateDirectivesPluginOptions = {}): Plugin<
  DocScanState<undefined, DirectiveRange>
> =>
  createDocScanPlugin<undefined, DirectiveRange>({
    key: templateDirectivesKey,
    initialConfig: undefined,
    isViewState: true,
    scan: (doc) => scanDirectives(doc),
    ...(onRangesChange ? { onRangesChange } : {}),
  });

export const getTemplateDirectives = (
  state: EditorState,
): readonly DirectiveRange[] => getDocScanRanges(templateDirectivesKey, state);

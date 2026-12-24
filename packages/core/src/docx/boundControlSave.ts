/**
 * What a save writes for bound plain text controls. A control whose content a
 * session changed writes its value to its store node and to every other
 * control bound to that node; a control it left alone writes nothing.
 *
 * A binding opening does not resolve is written nowhere: such a control keeps
 * its own content, which is what the next open shows.
 */
import { readDocxZip } from "@stll/docx-core/zip";

import type {
  BlockSdt,
  Document,
  HeaderFooter,
  InlineSdt,
  Paragraph,
  Run,
  RunContent,
} from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import {
  type BoundControl,
  type BoundControlChanges,
  boundControlsIn,
  boundControlStories,
  boundControlText,
  characterOf,
  DATA_BINDING,
  paragraphsOf,
  shownRunsOf,
} from "./boundControls";
import {
  type BoundNode,
  controlBindingOf,
  createBindingResolver,
  CUSTOM_XML_PREFIX,
  storeWithValue,
} from "./boundControlValues";
import { cloneDocumentWithParagraphPropertySources } from "./paragraphPropertySource";
import { parseRelationships } from "./relsParser";
import { withoutPreservedSdtChild } from "./sdtProperties";
import { parseXmlDocument } from "./xmlParser";

const DOCUMENT_RELATIONSHIPS = "word/_rels/document.xml.rels";

const paragraphIdsOf = (paragraphs: readonly Paragraph[]): string[] =>
  paragraphs.flatMap(({ paraId }) => paraId ?? []);

/** Whether opening fills the control from its store when the two disagree. */
const isFilledOnOpen = (control: BlockSdt | InlineSdt): boolean => {
  const [block] = control.content;
  const own = control.type === "inlineSdt" ? control.content : [];
  const content =
    control.content.length === 1 && block?.type === "paragraph"
      ? block.content
      : own;
  return (
    content.length > 0 &&
    content.every(
      (item) =>
        item.type === "run" &&
        item.content.every(({ type }) => type === "text"),
    )
  );
};

export type BoundControlSave = {
  /** What to write: the document given, or a copy with controls filled. */
  document: Document;
  /** Paragraphs of the controls filled, which the session has not changed. */
  filledParagraphs: readonly string[];
  /**
   * Every paragraph, header and footer with a control on a node the changes
   * reached: an earlier save of the session may have written them otherwise.
   */
  reachedParagraphs: readonly string[];
  reachedHeaderFooters: ReadonlySet<string>;
  /** The text of each store part the changes reach, by its lower-case path. */
  stores: ReadonlyMap<string, string>;
  /**
   * A block control's own properties may differ from the last package written,
   * which writing paragraphs alone would not show.
   */
  changesBlockControl: boolean;
  /** Controls that keep content other than their store's value. */
  unmatched: number;
  /** Controls written without their binding, each holding text of its own. */
  unbound: number;
};

const resolverOf = async (source: ArrayBuffer) => {
  const zip = await readDocxZip(source);
  const parts = new Map<string, string>();
  for (const entry of zip.entries())
    if (entry.path.toLowerCase().startsWith(CUSTOM_XML_PREFIX))
      // oxlint-disable-next-line no-await-in-loop -- one part at a time bounds the bytes held at once
      parts.set(entry.path.toLowerCase(), await entry.text());
  const rels = await zip.entry(DOCUMENT_RELATIONSHIPS)?.text();
  return createBindingResolver(
    parts,
    rels === undefined ? new Map() : parseRelationships(rels),
  );
};

/** `text` as the content of one run: a line end is a break, a tab a tab. */
const runContentOf = (text: string): RunContent[] =>
  text
    .split(/([\n\t])/u)
    .filter((piece) => piece !== "")
    .map((piece) => {
      if (piece === "\n") return { type: "break" };
      return piece === "\t" ? { type: "tab" } : { type: "text", text: piece };
    });

/**
 * Show `value` in a control of a document no one else holds: its first run
 * takes the text, and markers and pictures stay where they stand. Whether it
 * could: a control of several paragraphs, or of none, has no one place for it.
 */
const fill = (control: BlockSdt | InlineSdt, value: string): boolean => {
  const lines = shownRunsOf(control);
  const [runs] = lines;
  if (lines.length !== 1 || runs === undefined) return false;
  const [first] = runs;
  if (first === undefined) {
    if (value === "") return true;
    const run: Run = { type: "run", content: runContentOf(value) };
    if (control.type === "inlineSdt") control.content.push(run);
    else paragraphsOf(control.content).at(0)?.content.push(run);
  }
  for (const run of runs)
    run.content = [
      ...(run === first ? runContentOf(value) : []),
      ...run.content.filter((item) => characterOf(item) === undefined),
    ];
  delete control.properties.showingPlaceholder;
  return true;
};

type SaveBoundControlsOptions = {
  document: Document;
  changes: BoundControlChanges;
  /** The opened package: its stores hold the values before any change. */
  source: ArrayBuffer;
};

export const saveBoundControls = async ({
  document,
  changes,
  source,
}: SaveBoundControlsOptions): Promise<BoundControlSave | undefined> => {
  const resolve = await resolverOf(source);
  const nodes = new Map<string, BoundNode | undefined>();
  const nodeOf = (xml: string) => {
    if (!nodes.has(xml)) {
      const element = parseXmlDocument(xml);
      const binding = element === null ? undefined : controlBindingOf(element);
      nodes.set(xml, binding && resolve(binding));
    }
    return nodes.get(xml);
  };
  const reached = new Map<string, BoundNode>();
  for (const binding of changes.changedBindings) {
    const node = nodeOf(binding);
    if (node !== undefined) reached.set(node.key, node);
  }
  if (reached.size === 0) return undefined;

  const isReached = (control: BoundControl) => {
    const node = nodeOf(control.binding);
    return node !== undefined && reached.has(node.key);
  };
  const bound = (from: Document) =>
    boundControlStories(from).flatMap(boundControlsIn).filter(isReached);
  const controls = bound(document);

  const openedControls = new Map(
    bound(changes.opened).map(({ id, control }) => [id, control]),
  );
  const isChanged = ({ id, control, binding }: BoundControl) => {
    const text = boundControlText(control);
    const opened = openedControls.get(id);
    if (opened === undefined) return changes.changedAt.has(id);
    return (
      text !== boundControlText(opened) ||
      // Resolving a change or removing a marker can leave plain text the next
      // open would fill from a store that never agreed with it.
      (text !== nodeOf(binding)?.value &&
        isFilledOnOpen(control) &&
        canonicalJson(control.content) !== canonicalJson(opened.content))
    );
  };
  const values = new Map<string, { node: BoundNode; value: string }>();
  const changedAt = ({ id }: BoundControl) => changes.changedAt.get(id) ?? 0;
  for (const control of controls
    .filter(
      (candidate) => !changes.cut.has(candidate.id) && isChanged(candidate),
    )
    .toSorted((left, right) => changedAt(left) - changedAt(right))) {
    const node = nodeOf(control.binding);
    if (node !== undefined)
      values.set(node.key, { node, value: boundControlText(control.control) });
  }

  const stores = new Map<string, string>();
  for (const { store } of reached.values()) stores.set(store.path, store.xml);
  for (const { node, value } of values.values())
    if (value !== node.value)
      stores.set(
        node.store.path,
        storeWithValue(
          stores.get(node.store.path) ?? node.store.xml,
          node,
          value,
        ),
      );

  /** The value the save leaves in a control's node, and whether it wrote it. */
  const savedValue = ({ binding }: BoundControl) => {
    const node = nodeOf(binding);
    const changed = node && values.get(node.key);
    return {
      value: changed?.value ?? node?.value,
      isWritten: changed !== undefined,
    };
  };
  const holdsOwnText = (control: BoundControl) =>
    changes.cut.has(control.id) &&
    boundControlText(control.control) !== savedValue(control).value;
  const disagrees = (control: BoundControl) => {
    const { value, isWritten } = savedValue(control);
    return isWritten && boundControlText(control.control) !== value;
  };
  let written = document;
  let unmatched = 0;
  let unbound = 0;
  const filledParagraphs: string[] = [];
  if (controls.some((control) => holdsOwnText(control) || disagrees(control))) {
    written = cloneDocumentWithParagraphPropertySources(document);
    for (const entry of bound(written)) {
      const { control, paragraphs } = entry;
      if (holdsOwnText(entry)) {
        const { properties } = control;
        const preserved = withoutPreservedSdtChild(
          properties.preserved,
          DATA_BINDING,
        );
        if (preserved === undefined) delete properties.preserved;
        else properties.preserved = preserved;
        unbound += 1;
      } else if (!disagrees(entry)) continue;
      else if (!fill(control, savedValue(entry).value ?? "")) {
        unmatched += 1;
        continue;
      }
      filledParagraphs.push(...paragraphIdsOf(paragraphs));
    }
  }
  const holds = ([, { content }]: [string, HeaderFooter]) =>
    boundControlsIn(content).some(isReached);
  const { headers, footers } = document.package;
  return {
    document: written,
    filledParagraphs,
    reachedParagraphs: controls.flatMap(({ paragraphs }) =>
      paragraphIdsOf(paragraphs),
    ),
    reachedHeaderFooters: new Set(
      [...(headers ?? []), ...(footers ?? [])].filter(holds).map(([id]) => id),
    ),
    stores,
    changesBlockControl: controls.some(
      ({ id, control: { type, properties } }) =>
        type === "blockSdt" &&
        (properties.showingPlaceholder === true || changes.cut.has(id)),
    ),
    unmatched,
    unbound,
  };
};

/** `saved` with the store parts a save's bound controls state. */
export const withBoundStores = async (
  saved: ArrayBuffer,
  stores: ReadonlyMap<string, string>,
): Promise<ArrayBuffer> => {
  const zip = await readDocxZip(saved);
  let changed = false;
  for (const entry of zip.entries()) {
    const xml = stores.get(entry.path.toLowerCase());
    // oxlint-disable-next-line no-await-in-loop -- one part at a time bounds the bytes held at once
    if (xml === undefined || xml === (await entry.text())) continue;
    zip.set(entry.path, xml, { modified: entry.modified });
    changed = true;
  }
  if (!changed) return saved;
  return (await zip.generate({ level: 6 })).buffer;
};

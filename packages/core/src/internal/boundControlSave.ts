/**
 * What a save writes for bound plain text controls. A control whose content a
 * session changed writes its value to its store node and to every other
 * control bound to that node; a control it left alone writes nothing.
 *
 * A binding opening does not resolve is written nowhere: such a control keeps
 * its own content, which is what the next open shows, and the save counts it.
 */
import { readDocxZip } from "@stll/docx-core/zip";

import {
  type BoundNode,
  controlBindingOf,
  createBindingResolver,
  CUSTOM_XML_PREFIX,
  storeWithValue,
} from "../docx/boundControlValues";
import { cloneDocumentWithParagraphPropertySources } from "../docx/paragraphPropertySource";
import {
  visitDirectParagraphRuns,
  visitInlineContentSlotsInContent,
} from "../docx/paragraphTraversal";
import { parseRelationships } from "../docx/relsParser";
import { withoutPreservedSdtChild } from "../docx/sdtProperties";
import { parseXmlDocument } from "../docx/xmlParser";
import type {
  Document,
  HeaderFooter,
  Paragraph,
  Run,
  RunContent,
} from "../types/document";
import type {
  BoundControlChanges,
  BoundControlRecord,
} from "./boundControlChanges";
import {
  type BoundControl,
  boundControlsIn,
  boundControlStories,
  characterOf,
  collectBoundControls,
  DATA_BINDING,
  holdsSuggestedText,
  isShown,
  linesOf,
  recordOfUntouched,
  shownRunsOf,
  shownTextOf,
  showsPrompt,
  statedTextOf,
  statesNothing,
} from "./boundControls";
import { liveBindings, singleBoundProposal } from "./singleBoundProposal";

const DOCUMENT_RELATIONSHIPS = "word/_rels/document.xml.rels";

const paragraphIdsOf = (paragraphs: readonly Paragraph[]): string[] =>
  paragraphs.flatMap(({ paraId }) => paraId ?? []);

/** Whether a control holds, or is, a tracked change no one has judged. */
const hasPendingChange = (control: BoundControl): boolean => {
  let isPending =
    control.suggestion !== undefined || holdsSuggestedText(control);
  visitInlineContentSlotsInContent(linesOf(control).flat(), ({ item }) => {
    visitDirectParagraphRuns(item, ({ propertyChanges }) => {
      if (propertyChanges !== undefined && propertyChanges.length > 0)
        isPending = true;
    });
  });
  return isPending;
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
  /**
   * Paragraphs of the controls an edit reached. Opening may have filled them,
   * so the source can show other text where the model did not change since.
   */
  editedParagraphs: readonly string[];
  reachedHeaderFooters: ReadonlySet<string>;
  /** Those of either list that stand in a footnote or an endnote. */
  noteParagraphs: ReadonlySet<string>;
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
  /** Edited controls whose value no store takes. */
  unwritten: number;
  /** Edited controls whose value an accepted suggestion of another replaced. */
  replaced: number;
};

const resolverOf = async (source: ArrayBuffer) => {
  const zip = await readDocxZip(source);
  const parts = new Map<string, string>();
  for (const entry of zip.entries())
    if (entry.path.toLowerCase().startsWith(CUSTOM_XML_PREFIX))
      // oxlint-disable-next-line no-await-in-loop -- one part at a time bounds the bytes held at once
      parts.set(entry.path.toLowerCase(), await entry.text());
  const rels = await zip.entry(DOCUMENT_RELATIONSHIPS)?.text();
  return {
    zip,
    resolve: createBindingResolver(
      parts,
      rels === undefined ? new Map() : parseRelationships(rels),
    ),
  };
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
 * could: a control of several paragraphs, or of none, has no one place for it,
 * and one with a pending tracked change keeps what a reviewer has yet to judge.
 */
const fill = (control: BoundControl, value: string): boolean => {
  const [line, ...others] = linesOf(control);
  if (
    control.access === "unsupported" ||
    line === undefined ||
    others.length > 0 ||
    hasPendingChange(control)
  )
    return false;
  const runs = shownRunsOf(control).flat();
  const [first] = runs;
  if (first === undefined) {
    const run: Run = { type: "run", content: runContentOf(value) };
    line.push(run);
  }
  for (const run of runs)
    run.content = [
      ...(run === first ? runContentOf(value) : []),
      ...run.content.filter((item) => characterOf(item) === undefined),
    ];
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
}: SaveBoundControlsOptions): Promise<BoundControlSave> => {
  const { zip, resolve } = await resolverOf(source);
  const nodes = new Map<string, BoundNode | undefined>();
  const nodeOf = (xml: string) => {
    if (!nodes.has(xml)) {
      const element = parseXmlDocument(xml);
      const binding = element === null ? undefined : controlBindingOf(element);
      nodes.set(xml, binding && resolve(binding));
    }
    return nodes.get(xml);
  };
  const changedBindings = new Set(changes.changedBindings);
  const reached = new Map<string, BoundNode>();
  for (const binding of changedBindings) {
    const node = nodeOf(binding);
    if (node !== undefined) reached.set(node.key, node);
  }

  const isOnReached = ({ binding }: BoundControl) => {
    const node = nodeOf(binding);
    return (
      changedBindings.has(binding) ||
      (node !== undefined && reached.has(node.key))
    );
  };
  const isReached = (control: BoundControl) =>
    isShown(control) && isOnReached(control);
  const bound = (from: Document) =>
    boundControlStories(from).flatMap(boundControlsIn).filter(isReached);
  const live = liveBindings();
  const all = boundControlStories(document).flatMap((blocks) =>
    collectBoundControls(blocks, live.visit),
  );
  const controls = all.filter(isReached);
  const proposal = await singleBoundProposal({
    zip,
    document,
    changes,
    controls: all,
    nodeOf,
    live,
  });
  const proposedKey =
    proposal?.type === "single" ? proposal.control.key : undefined;
  const recordOf = (control: BoundControl) =>
    changes.records.get(control.key) ?? recordOfUntouched(control);
  const textOf = (control: BoundControl) =>
    control.key === proposedKey
      ? shownTextOf(control)
      : statedTextOf(control, recordOf(control));
  /** How many controls stand on each node with every suggestion rejected. */
  const onNode = new Map<string, number>();
  for (const { binding, suggestion } of all.filter(isOnReached)) {
    const node = nodeOf(binding);
    if (node !== undefined && suggestion !== "insertion")
      onNode.set(node.key, (onNode.get(node.key) ?? 0) + 1);
  }
  // Judging the tracked text in a control states what is left, also once an
  // edit removed the control. Formatting it, or taking a comment off it, states
  // nothing.
  const states = (
    { judgment }: BoundControlRecord,
    text: string,
    node: BoundNode | undefined,
  ) =>
    judgment !== undefined &&
    node !== undefined &&
    text !== node.value &&
    (judgment.isFilledOnOpen || judgment.suggested === node.value);
  const values = new Map<string, { node: BoundNode; value: string }>();
  let unwritten = 0;
  let replaced = 0;
  const edits = [
    ...controls.flatMap((control) => {
      const { binding, access, suggestion } = control;
      const record = recordOf(control);
      const { added, at, base, isAccepted, isUntyped, prompt, standing } =
        record;
      // A control an insertion adds is there once that is accepted. The one it
      // stands in for counts until then.
      if (suggestion === "insertion" && standing === undefined) return [];
      const text = textOf(control);
      const node = nodeOf(binding);
      // The last control on a node states what it shows, a prompt nothing. One
      // no one typed in leaves the node the value it came with.
      if (added !== undefined && node && onNode.get(node.key) === 1)
        return statesNothing(control, prompt)
          ? []
          : {
              binding,
              access,
              text: isUntyped && text === base ? node.value : text,
              at: Number.POSITIVE_INFINITY,
              isAccepted,
            };
      if (added === "piece") return [];
      return control.key === proposedKey ||
        text !== base ||
        states(record, text, node)
        ? { binding, access, text, at, isAccepted }
        : [];
    }),
    ...changes.removed.flatMap(
      ({ binding, access, text, isCounted, record }) =>
        isCounted &&
        record.added !== "piece" &&
        (text !== record.base || states(record, text, nodeOf(binding)))
          ? {
              binding,
              access,
              text,
              at: record.at,
              isAccepted: record.isAccepted,
            }
          : [],
    ),
  ].toSorted((left, right) => left.at - right.at);
  for (const { binding, access, text, isAccepted } of edits) {
    const node = nodeOf(binding);
    if (node === undefined || access === "unsupported")
      unwritten += text === node?.value ? 0 : 1;
    else {
      const last = values.get(node.key);
      if (isAccepted === true && last !== undefined && last.value !== text)
        replaced += 1;
      values.set(node.key, { node, value: text });
    }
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
  const isPiece = (control: BoundControl) =>
    recordOf(control).added === "piece";
  const holdsOwnText = (control: BoundControl) => {
    const { value } = savedValue(control);
    return isPiece(control) && value !== undefined && textOf(control) !== value;
  };
  const disagrees = (control: BoundControl) => {
    const { value, isWritten } = savedValue(control);
    return (
      (isWritten || recordOf(control).added === "copy") &&
      value !== undefined &&
      textOf(control) !== value
    );
  };
  /**
   * Whether its part marks it as showing a prompt an edit has replaced. The
   * mark is off in the model where opening filled the control in.
   */
  const isFilledIn = (control: BoundControl) => {
    const isMarked = control.properties[0].showingPlaceholder;
    if (isMarked === undefined) return false;
    const { added, isTouched, prompt } = recordOf(control);
    return isMarked
      ? (isTouched || added !== undefined) && !showsPrompt(control, prompt)
      : isTouched;
  };
  let written = document;
  let unmatched =
    proposal?.type === "shared" &&
    isShown(proposal.control) &&
    !disagrees(proposal.control) &&
    savedValue(proposal.control).value !== proposal.shown
      ? 1
      : 0;
  let unbound = 0;
  const filledParagraphs: string[] = [];
  if (
    controls.some(
      (control) =>
        holdsOwnText(control) || disagrees(control) || isFilledIn(control),
    )
  ) {
    written = cloneDocumentWithParagraphPropertySources(document);
    for (const control of bound(written)) {
      let hasValue = isFilledIn(control);
      let isRewritten = hasValue;
      if (holdsOwnText(control)) {
        for (const properties of control.properties) {
          const preserved = withoutPreservedSdtChild(
            properties.preserved,
            DATA_BINDING,
          );
          if (preserved === undefined) delete properties.preserved;
          else properties.preserved = preserved;
        }
        unbound += 1;
        isRewritten = true;
      } else if (disagrees(control)) {
        if (fill(control, savedValue(control).value ?? "")) {
          hasValue = true;
          isRewritten = true;
        } else unmatched += 1;
      }
      if (hasValue)
        for (const properties of control.properties)
          delete properties.showingPlaceholder;
      if (isRewritten)
        for (const id of paragraphIdsOf(control.paragraphs))
          filledParagraphs.push(id);
    }
  }
  const holds = ([, { content }]: [string, HeaderFooter]) =>
    boundControlsIn(content).some(isReached);
  const { headers, footers, footnotes, endnotes } = document.package;
  return {
    document: written,
    filledParagraphs,
    reachedParagraphs: controls.flatMap(({ paragraphs }) =>
      paragraphIdsOf(paragraphs),
    ),
    editedParagraphs: controls.flatMap((control) =>
      recordOf(control).isTouched ? paragraphIdsOf(control.paragraphs) : [],
    ),
    reachedHeaderFooters: new Set(
      [...(headers ?? []), ...(footers ?? [])].filter(holds).map(([id]) => id),
    ),
    noteParagraphs: new Set(
      [...(footnotes ?? []), ...(endnotes ?? [])].flatMap(({ content }) =>
        boundControlsIn(content)
          .filter(isReached)
          .flatMap(({ paragraphs }) => paragraphIdsOf(paragraphs)),
      ),
    ),
    stores,
    changesBlockControl: controls.some(
      (control) =>
        control.content.type === "block" &&
        (control.properties[0].showingPlaceholder !== undefined ||
          isPiece(control)),
    ),
    unmatched,
    unbound,
    unwritten,
    replaced,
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

import type {
  PreservedInline,
  PreservedXmlContent,
  Run,
} from "../types/document";
/**
 * The run-level arm of the verbatim sink.
 *
 * `parseRunContents` recognises the run children folio models and used to let
 * the rest fall off the end of its switch. That is not merely a loss: the keep
 * rule in `paragraphParser` asks the *source* element whether a run carried a
 * payload while `serializeRun` writes the *model*, so an unmodelled child makes
 * the two disagree for exactly one save — save 1 emits a run with nothing in
 * it, the next parse drops that run, and save 2 differs from save 1. Holding
 * the markup turns the whole class into a fixed point at once.
 *
 * A preserved child is opaque everywhere except text: `w:ruby` puts its
 * `w:rubyBase` on the line as the word a reader reads, so the sink carries the
 * visible text alongside the markup and text extraction, markdown and layout
 * keep working.
 */
import { sliceText } from "../utils/sliceText";
import { captureVerbatimXml } from "./verbatimCapture";
import {
  findChildrenByLocalName,
  getChildElements,
  getLocalName,
  getTextContent,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  type XmlElement,
} from "./xmlParser";

/**
 * Where a preserved run child hides text a reader sees, by local name: the
 * child elements whose `w:t` descendants are on the line rather than above,
 * beside, or nowhere.
 *
 * `w:ruby` is the whole list today. Its `w:rt` is the annotation printed above
 * the base and is not the sentence's text; its `w:rubyBase` is.
 */
const VISIBLE_TEXT_CHILDREN: ReadonlyMap<string, readonly string[]> = new Map([
  ["ruby", ["rubyBase"]],
]);

/** Cap on the text one preserved child contributes, mirroring `w:t` handling. */
const MAX_PRESERVED_TEXT_LENGTH = 100_000;

/** The parts of an element whose text is read. */
type TextSources = (element: XmlElement) => XmlElement[];

const everyPart: TextSources = (element) => [element];

const collectTextContent = (
  element: XmlElement,
  into: string[],
  sourcesOf: TextSources = everyPart,
): void => {
  for (const child of getChildElements(element)) {
    if (
      getLocalName(child.name) === "t" ||
      getLocalName(child.name) === "delText"
    ) {
      into.push(getTextContent(child));
      continue;
    }
    for (const source of sourcesOf(child))
      collectTextContent(source, into, sourcesOf);
  }
};

/** The parts of an element whose text is on the line, not above or beside it. */
export const onTheLine: TextSources = (element) =>
  VISIBLE_TEXT_CHILDREN.get(getLocalName(element.name))?.flatMap((name) =>
    findChildrenByLocalName(element, name),
  ) ?? [element];

/**
 * The visible text a preserved run child contributes, or `""` when it shows
 * nothing. Unknown markup contributes nothing on purpose: guessing at the text
 * of an element folio has never seen would put invented words in a document.
 */
export const preservedRunChildText = (element: XmlElement): string => {
  const sources = VISIBLE_TEXT_CHILDREN.get(getLocalName(element.name));
  if (sources === undefined) {
    return "";
  }
  const parts: string[] = [];
  for (const localName of sources) {
    for (const source of findChildrenByLocalName(element, localName)) {
      collectTextContent(source, parts);
    }
  }
  return sliceText({
    text: parts.join(""),
    units: "codeUnits",
    end: MAX_PRESERVED_TEXT_LENGTH,
  });
};

/**
 * Capture one unmodelled run child.
 *
 * `captureVerbatimXml` materialises exactly the namespace bindings the
 * fragment's own prefixes need and leaves the canonical ones to the rebuilt
 * root, so ordinary `w:` markup comes back byte for byte while a foreign
 * prefix still arrives bound. Copying the whole root scope onto the fragment
 * instead would rewrite every capture with declarations it does not use.
 */
export const preserveRunChild = (element: XmlElement): PreservedXmlContent => ({
  type: "preservedXml",
  xml: captureVerbatimXml(element),
  text: preservedRunChildText(element),
});

/**
 * Where an unmodelled *inline* child hides text a reader sees, by local name.
 *
 * `w:customXml` and `w:smartTag` are transparent wrappers (ECMA-376 §17.5.1,
 * §17.5.1.9): their content is ordinary inline content, so their `w:t`
 * descendants are on the line. A `w:hyperlink` and a `w:fldSimple` are here
 * for the same reason and only in one place — inside another link or another
 * field, where folio captures the inner one rather than modelling the nesting.
 * Their runs print like any other; a capture that kept the markup and not the
 * words would take a linked clause off the page.
 *
 * Every other inline child folio captures — `w:permStart`, `w:proofErr` and
 * the custom-XML revision ranges — is an empty marker, and an element folio
 * has never seen contributes nothing on purpose, because guessing at its text
 * would put invented words in a document.
 */
const VISIBLE_TEXT_INLINE_CHILDREN: ReadonlySet<string> = new Set([
  "customXml",
  "fldSimple",
  "hyperlink",
  "sdt",
  "smartTag",
]);

/**
 * One capture from the shared dispatcher's sink, as a member of the
 * container's own inline union.
 *
 * The sink holds markup the schema does not declare for the container at all,
 * so nothing is known about it beyond its bytes: `text` is empty because a
 * name folio has never seen shows nothing folio can read.
 */
export const preservedInlineCapture = (xml: string): PreservedInline => ({
  type: "preservedInline",
  xml,
  text: "",
});

/**
 * Capture one unmodelled inline child of a paragraph or an inline wrapper.
 *
 * A capture outside a field takes a position only where it has text, so its
 * text is read from every part: open rooms count positions by that reading.
 */
export const preserveInlineChild = (
  element: XmlElement,
  sourcesOf: TextSources = everyPart,
): PreservedInline => {
  const parts: string[] = [];
  if (VISIBLE_TEXT_INLINE_CHILDREN.has(getLocalName(element.name))) {
    collectTextContent(element, parts, sourcesOf);
  }
  return {
    type: "preservedInline",
    xml: captureVerbatimXml(element),
    text: sliceText({
      text: parts.join(""),
      units: "codeUnits",
      end: MAX_PRESERVED_TEXT_LENGTH,
    }),
  };
};

/** The text `xml`, inline markup of one item, puts on the line. */
export const inlineMarkupText = (xml: string): string => {
  const parts: string[] = [];
  collectTextContent(parseXml(xml, OOXML_NAMESPACE_SCOPE), parts, onTheLine);
  return sliceText({
    text: parts.join(""),
    units: "codeUnits",
    end: MAX_PRESERVED_TEXT_LENGTH,
  });
};

/**
 * Field markup that belongs to no assembled field, kept as the markup it was.
 *
 * `FieldCharContent` and `InstrTextContent` are parts of a `ComplexField`:
 * `convertField` reads them off the assembled field, and one that reaches the
 * editor's inline converter on its own is dropped. So a `w:fldChar` or a
 * `w:instrText` whose field this paragraph could not assemble (a field code
 * with a tracked change in it, a field spanning paragraphs, a `begin` with no
 * `end`) loses the editor round trip, and an orphan `w:fldChar` would also lose
 * its `w:ffData`: its name, macros, help text and checkbox state.
 *
 * `preservedXml` is the run's own capture member: the editor carries it as an
 * opaque atom and the serializer replays the source bytes. With no field to
 * read it, an instruction has no meaning folio can model, so its bytes are the
 * whole of what there is to keep. The lists line up because `parseRunContents`
 * walks the source children in order, so the nth `w:fldChar` child is the nth
 * `fieldChar` content and the nth `w:instrText` child the nth `instrText`.
 */
const LOOSE_FIELD_MARKUP = {
  fieldChar: "fldChar",
  instrText: "instrText",
} as const satisfies Partial<Record<Run["content"][number]["type"], string>>;

export const withLooseFieldMarkupPreserved = (
  run: Run,
  runElement: XmlElement,
): Run => {
  const children = getChildElements(runElement);
  const captured = new Map(
    Object.entries(LOOSE_FIELD_MARKUP).map(([type, localName]) => [
      type,
      children
        .filter((child) => getLocalName(child.name) === localName)
        .map(preserveRunChild),
    ]),
  );
  if ([...captured.values()].every((list) => list.length === 0)) {
    return run;
  }
  const next = new Map<string, number>();
  const content = run.content.map((item) => {
    const list = captured.get(item.type);
    if (list === undefined) {
      return item;
    }
    const index = next.get(item.type) ?? 0;
    next.set(item.type, index + 1);
    return list[index] ?? item;
  });
  return { ...run, content };
};

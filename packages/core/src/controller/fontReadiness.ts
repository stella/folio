/**
 * Font readiness for layout.
 *
 * Framework-neutral so both adapters share one implementation: collecting the
 * font faces and the characters a document needs (from its model + ProseMirror
 * content), gating the first layout on those faces having loaded, naming the
 * font set a layout was measured in, and re-running layout when a face that
 * can change a measured width loads afterwards. Browser globals
 * (`document.fonts`, `window`) are only touched at call time, so importing this
 * module in a non-browser host is safe (mirrors the `browserClock` precedent in
 * `layoutScheduler.ts`).
 */

import type { Mark, Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";

import { blockPlainText } from "../docx/blockPlainText";
import {
  buildDocumentFontFacts,
  type DocumentFontFacts,
} from "../fonts/documentFontFacts";
import {
  buildFontAlternates,
  type FontAlternates,
  getFontAlternate,
} from "../fonts/fontAlternates";
import {
  DEFAULT_FONT_FAMILY,
  isLayoutFontFamily,
} from "../layout-engine/measure/measureHelpers";
import {
  expectFontFamilyMarkAttrs,
  expectParagraphAttrs,
  expectRunFormattingOverrideMarkAttrs,
} from "../prosemirror/attrs";
import type { Document, TextFormatting } from "../types/document";
import {
  type DeepReadonly,
  readModel,
  type ReadonlyDocument,
} from "../types/documentModel";
import { parseFontFamilyList, resolveFontFamily } from "../utils/fontResolver";

/** The parts of a `FontFace` layout readiness reads. */
export type LayoutFontSetFace = Pick<FontFace, "family" | "status">;

type LayoutFontSetListener = (event: {
  fontfaces: readonly LayoutFontSetFace[];
}) => void;

/**
 * The parts of a `FontFaceSet` layout readiness uses; `document.fonts` in a
 * browser, a scripted stand-in in tests.
 */
export type LayoutFontSet = Iterable<LayoutFontSetFace> & {
  load: (font: string, text?: string) => Promise<unknown>;
  readonly ready: Promise<unknown>;
  addEventListener: (
    type: "loadingdone",
    listener: LayoutFontSetListener,
  ) => void;
  removeEventListener: (
    type: "loadingdone",
    listener: LayoutFontSetListener,
  ) => void;
};

export function getDocumentFontSet(): FontFaceSet | null {
  if (typeof document === "undefined" || !("fonts" in document)) {
    return null;
  }
  return document.fonts;
}

/**
 * Names the faces available to measurement: which faces of the families
 * measured stacks name have loaded. Equal signatures mean every measured glyph
 * resolves to the same face, so a measurement taken under one is valid under
 * the other; a host UI face loading leaves it unchanged.
 *
 * Counted over loaded faces only (a face never unloads, and a failed one adds
 * no glyphs) with a per-face identity sum, so a removal replaced by an addition
 * still changes it: a new face's id exceeds every earlier one. The family set
 * only grows, and a family joins it when first measured, so read it after
 * measuring to name what a layout measured in. Without a font set (a server or
 * headless host) there is nothing to load and the signature is constant.
 */
export function readFontSetSignature(
  fontSet: LayoutFontSet | null = getDocumentFontSet(),
): string {
  if (!fontSet) {
    return NO_FONT_SET_SIGNATURE;
  }
  let loadedFaces = 0;
  let loadedFaceIdSum = 0;
  for (const face of fontSet) {
    if (face.status !== "loaded") continue;
    const id = measuredFaceId(face);
    if (id === undefined) continue;
    loadedFaces += 1;
    loadedFaceIdSum += id;
  }
  return `${loadedFaces}:${loadedFaceIdSum}`;
}

const NO_FONT_SET_SIGNATURE = "none";
const fontFaceIds = new WeakMap<
  LayoutFontSetFace,
  { family: string; id: number }
>();
let nextFontFaceId = 1;

// Measured families only grow. Cache a positive match until the browser's
// family descriptor changes. A previously unrelated face may become relevant
// on the next measurement, so never cache a miss.
const measuredFaceId = (face: LayoutFontSetFace): number | undefined => {
  const { family } = face;
  const known = fontFaceIds.get(face);
  if (known?.family === family) return known.id;
  if (!isLayoutFontFamily(family)) return undefined;
  const id = nextFontFaceId;
  nextFontFaceId += 1;
  fontFaceIds.set(face, { family, id });
  return id;
};

export type WatchLayoutFontLoadsOptions = {
  /**
   * The font-set signature the committed layout was measured in, or `null`
   * before one is committed (the first layout measures whatever has loaded).
   */
  measuredFontSet: () => string | null;
  relayout: () => void;
  fontSet?: LayoutFontSet | null;
};

/**
 * Re-run layout whenever a face that can change a measured width finishes
 * loading after the committed layout measured without it.
 *
 * Tied to what loaded, never to a time window: fontsource splits each face
 * into `unicode-range` subsets the browser fetches when painted text first
 * needs them, so a subset can land at any moment after the first layout. A
 * load the committed layout already saw (its event can arrive after the layout
 * ran) leaves the signature unchanged and relays nothing, as does a face of a
 * family no measured stack names (a host UI font). Returns the unsubscribe
 * function.
 */
export function watchLayoutFontLoads({
  measuredFontSet,
  relayout,
  fontSet = getDocumentFontSet(),
}: WatchLayoutFontLoadsOptions): () => void {
  if (!fontSet) {
    return () => undefined;
  }
  const handleLoadingDone: LayoutFontSetListener = () => {
    const measured = measuredFontSet();
    if (measured === null || measured === readFontSetSignature(fontSet)) {
      return;
    }
    relayout();
  };
  fontSet.addEventListener("loadingdone", handleLoadingDone);
  return () => fontSet.removeEventListener("loadingdone", handleLoadingDone);
}

const INITIAL_LAYOUT_FONT_TIMEOUT_MS = 2000;
const CSS_GENERIC_FONT_FAMILIES = new Set([
  "serif",
  "sans-serif",
  "monospace",
  "cursive",
  "fantasy",
  "system-ui",
]);
const LAYOUT_FONT_DESCRIPTORS = [
  { style: "normal", weight: 400 },
  { style: "italic", weight: 400 },
  { style: "normal", weight: 700 },
  { style: "italic", weight: 700 },
] as const;
const REGULAR_LAYOUT_FONT_DESCRIPTOR = LAYOUT_FONT_DESCRIPTORS[0];

export type LayoutFontFace = {
  family: string;
  style: (typeof LAYOUT_FONT_DESCRIPTORS)[number]["style"];
  weight: (typeof LAYOUT_FONT_DESCRIPTORS)[number]["weight"];
};

type FontFaceResolutionContext = {
  fontAlternates: FontAlternates;
  documentFontFacts: DocumentFontFacts | undefined;
  /**
   * The families each authored family name stands for (itself, its alternate
   * and its resolved stack), resolved once per name. A document repeats a
   * few names over thousands of runs, and resolving a stack parses it.
   */
  resolvedFamilies: Map<string, readonly string[]>;
  /** The family and descriptor requests already collected. */
  requested: Set<string>;
};

/**
 * Resolve once every face the first layout will measure has loaded (`true`),
 * or after a timeout (`false`), so the first layout does not measure fallbacks.
 *
 * Each face is loaded for the document's own characters. A bundled face is a
 * set of `unicode-range` subsets, and `FontFaceSet.load` fetches only the
 * subsets covering the text it is given; without text it takes a single space
 * and loads only the Latin subset, so Czech, Polish, Greek and Cyrillic were
 * measured in a fallback.
 */
export function waitForInitialLayoutFonts(
  model: ReadonlyDocument | null,
  pmDoc: EditorState["doc"],
  fontSet: LayoutFontSet | null = getDocumentFontSet(),
): Promise<boolean> {
  if (!fontSet) {
    return Promise.resolve(true);
  }
  const documentModel = model && readModel(model);

  const { text, sharedText } = collectLayoutProbes(documentModel, pmDoc);
  const { faces, bodyFamilies } = collectLayoutFontPlan(documentModel, pmDoc);
  let timeout: ReturnType<typeof globalThis.setTimeout> | undefined;
  const loadFonts = Promise.allSettled(
    faces.map((face) =>
      fontSet.load(
        `${face.style} ${face.weight} 16px "${escapeCssFontFamily(face.family)}"`,
        bodyFamilies.has(face.family.toLowerCase()) ? text : sharedText,
      ),
    ),
  )
    .then(() => fontSet.ready)
    .then(() => true);
  return Promise.race([
    loadFonts,
    new Promise<boolean>((resolve) => {
      timeout = globalThis.setTimeout(
        () => resolve(false),
        INITIAL_LAYOUT_FONT_TIMEOUT_MS,
      );
    }),
  ]).finally(() => globalThis.clearTimeout(timeout));
}

/**
 * Every distinct character the layout will measure, as one string: the body
 * text (tracked deletions included, since All Markup paints them), list
 * markers, headers, footers and notes. Always carries a space, which every
 * line measures.
 */
export function collectLayoutText(
  documentModel: Document | null,
  pmDoc: EditorState["doc"],
): string {
  return collectLayoutProbes(documentModel, pmDoc).text;
}

// Only directly assigned Latin text has a known stack independent of styles.
// Keep ambiguous slots, markers and other stories on every candidate face.
function hasDirectLatinFont(node: PMNode): boolean {
  const family = readFontFamilyMarkAttrs(node.marks);
  if (
    !family?.ascii ||
    family.ascii !== family.hAnsi ||
    family.hint ||
    !family.ascii.trim() ||
    family.asciiTheme ||
    family.hAnsiTheme ||
    CSS_GENERIC_FONT_FAMILIES.has(family.ascii.trim().toLowerCase())
  ) {
    return false;
  }
  const override = node.marks.find(
    (mark) => mark.type.name === "runFormattingOverride",
  );
  return (
    override !== undefined &&
    expectRunFormattingOverrideMarkAttrs(
      override,
    ).directFontProperties?.includes("fontFamily") === true
  );
}

// Limit narrowing to Latin Extended A, B and Additional. Fullwidth Latin
// can use a separate East Asian slot.
const EXTENDED_LATIN = /[\u0100-\u024f\u1e00-\u1eff]/u;

function collectLayoutProbes(
  documentModel: Document | null,
  pmDoc: EditorState["doc"],
) {
  const characters = new Set<string>([" "]);
  // A long document repeats a small alphabet: each BMP code unit is looked up
  // in a table and reaches the set once.
  const seenUnits = new Uint8Array(0x1_00_00);
  const bodyOnly = 1;
  const shared = 2;
  seenUnits[0x20] = shared;
  const addText = (text: string, scope = shared) => {
    for (let index = 0; index < text.length; index += 1) {
      const unit = text.charCodeAt(index);
      if (isHighSurrogate(unit) && isLowSurrogate(text.charCodeAt(index + 1))) {
        characters.add(text.slice(index, index + 2));
        index += 1;
        continue;
      }
      const previous = seenUnits[unit];
      if (unit < 0x20 || previous === shared || previous === scope) {
        continue;
      }
      seenUnits[unit] = scope;
      characters.add(String.fromCharCode(unit));
    }
  };

  pmDoc.descendants((node) => {
    if (node.isText) {
      const text = node.text ?? "";
      addText(
        text,
        EXTENDED_LATIN.test(text) && hasDirectLatinFont(node)
          ? bodyOnly
          : shared,
      );
    } else if (node.type.name === "paragraph") {
      addText(expectParagraphAttrs(node).listMarker ?? "");
    }
    return true;
  });

  const documentPackage = documentModel?.package;
  for (const story of [
    ...(documentPackage?.headers?.values() ?? []),
    ...(documentPackage?.footers?.values() ?? []),
    ...(documentPackage?.footnotes ?? []),
    ...(documentPackage?.endnotes ?? []),
  ]) {
    addText(blockPlainText(story.content));
  }

  const alphabet = Array.from(characters);
  return {
    text: alphabet.join(""),
    sharedText: alphabet
      .filter(
        (char) =>
          seenUnits[char.charCodeAt(0)] === shared ||
          !EXTENDED_LATIN.test(char),
      )
      .join(""),
  };
}

export function collectInitialLayoutFontFamilies(
  documentModel: Document | null,
  pmDoc: EditorState["doc"],
): Set<string> {
  return new Set(
    collectInitialLayoutFontFaces(documentModel, pmDoc).map(
      ({ family }) => family,
    ),
  );
}

export function collectInitialLayoutFontFaces(
  documentModel: Document | null,
  pmDoc: EditorState["doc"],
): LayoutFontFace[] {
  return collectLayoutFontPlan(documentModel, pmDoc).faces;
}

function collectLayoutFontPlan(
  documentModel: Document | null,
  pmDoc: EditorState["doc"],
) {
  const faces = new Map<string, LayoutFontFace>();
  const resolution: FontFaceResolutionContext = {
    fontAlternates: buildFontAlternates(documentModel?.package.fontTable),
    documentFontFacts: buildDocumentFontFacts(documentModel?.package.fontTable),
    resolvedFamilies: new Map(),
    requested: new Set(),
  };
  addLayoutFontFamilyFace({
    faces,
    value: DEFAULT_FONT_FAMILY,
    descriptor: REGULAR_LAYOUT_FONT_DESCRIPTOR,
    ...resolution,
  });

  for (const family of documentModel?.requiredFonts ?? []) {
    addLayoutFontFamilyFace({
      faces,
      value: family,
      descriptor: REGULAR_LAYOUT_FONT_DESCRIPTOR,
      ...resolution,
    });
  }

  addLayoutFontFamilyFace({
    faces,
    value: documentModel?.package.theme?.fontScheme?.majorFont?.latin,
    descriptor: REGULAR_LAYOUT_FONT_DESCRIPTOR,
    ...resolution,
  });
  addLayoutFontFamilyFace({
    faces,
    value: documentModel?.package.theme?.fontScheme?.minorFont?.latin,
    descriptor: REGULAR_LAYOUT_FONT_DESCRIPTOR,
    ...resolution,
  });
  addTextFormattingFontFaces({
    faces,
    formatting: documentModel?.package.styles?.docDefaults?.rPr,
    resolution,
  });
  for (const style of documentModel?.package.styles?.styles ?? []) {
    addTextFormattingFontFaces({ faces, formatting: style.rPr, resolution });
  }

  // Share the resolution cache but track body demand independently, including
  // stacks already declared by a style. Emphasis can be inherited separately.
  const bodyFaces = new Map<string, LayoutFontFace>();
  collectProseMirrorFontFaces({
    faces: bodyFaces,
    node: pmDoc,
    inheritedTextFormatting: undefined,
    resolution: { ...resolution, requested: new Set() },
  });
  const bodyFamilies = new Set<string>();
  for (const [key, face] of bodyFaces) {
    bodyFamilies.add(face.family.toLowerCase());
    faces.set(key, face);
  }
  return { faces: Array.from(faces.values()), bodyFamilies };
}

type AddTextFormattingFontFacesOptions = {
  faces: Map<string, LayoutFontFace>;
  formatting: DeepReadonly<TextFormatting> | undefined;
  resolution: FontFaceResolutionContext;
};

function addTextFormattingFontFaces({
  faces,
  formatting,
  resolution,
}: AddTextFormattingFontFacesOptions): void {
  const standardDescriptor = layoutDescriptorFromFormatting(formatting);
  const complexScriptDescriptor = layoutDescriptorFromEmphasis(
    formatting?.boldCs ?? formatting?.bold,
    formatting?.italicCs ?? formatting?.italic,
  );
  addLayoutFontFamilyFace({
    faces,
    value: formatting?.fontFamily,
    descriptor: standardDescriptor,
    ...resolution,
    complexScriptDescriptor,
  });
}

type CollectProseMirrorFontFacesOptions = {
  faces: Map<string, LayoutFontFace>;
  node: PMNode;
  inheritedTextFormatting: DeepReadonly<TextFormatting> | undefined;
  resolution: FontFaceResolutionContext;
};

function collectProseMirrorFontFaces({
  faces,
  node,
  inheritedTextFormatting,
  resolution,
}: CollectProseMirrorFontFacesOptions): void {
  const paragraphDefaults = readParagraphDefaultTextFormatting(node);
  const textFormatting = paragraphDefaults ?? inheritedTextFormatting;
  if (paragraphDefaults) {
    addTextFormattingFontFaces({
      faces,
      formatting: paragraphDefaults,
      resolution,
    });
  }

  if (node.type.name === "paragraph") {
    addTextFormattingFontFaces({
      faces,
      formatting: expectParagraphAttrs(node).listMarkerFormatting,
      resolution,
    });
  }

  if (node.isText) {
    const descriptor = layoutDescriptorFromFormattingAndMarks(
      textFormatting,
      node.marks,
    );
    const markFontFamily = readFontFamilyMarkAttrs(node.marks);
    addLayoutFontFamilyFace({
      faces,
      value:
        markFontFamily ?? textFormatting?.fontFamily ?? DEFAULT_FONT_FAMILY,
      descriptor,
      ...resolution,
    });
  }

  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((child) => {
    collectProseMirrorFontFaces({
      faces,
      node: child,
      inheritedTextFormatting: textFormatting,
      resolution,
    });
  });
}

function readParagraphDefaultTextFormatting(
  node: PMNode,
): DeepReadonly<TextFormatting> | undefined {
  return node.type.name === "paragraph"
    ? expectParagraphAttrs(node).defaultTextFormatting
    : undefined;
}

function readFontFamilyMarkAttrs(marks: readonly Mark[]) {
  for (const mark of marks) {
    if (mark.type.name === "fontFamily") {
      return expectFontFamilyMarkAttrs(mark);
    }
  }
  return undefined;
}

function layoutDescriptorFromFormatting(
  formatting: Pick<TextFormatting, "bold" | "italic"> | undefined,
): Omit<LayoutFontFace, "family"> {
  return layoutDescriptorFromEmphasis(formatting?.bold, formatting?.italic);
}

function layoutDescriptorFromEmphasis(
  bold: boolean | undefined,
  italic: boolean | undefined,
): Omit<LayoutFontFace, "family"> {
  return {
    style: italic ? "italic" : "normal",
    weight: bold ? 700 : 400,
  };
}

function layoutDescriptorFromFormattingAndMarks(
  formatting: Pick<TextFormatting, "bold" | "italic"> | undefined,
  marks: readonly Mark[],
): Omit<LayoutFontFace, "family"> {
  let bold = formatting?.bold === true;
  let italic = formatting?.italic === true;

  for (const mark of marks) {
    if (mark.type.name === "bold") {
      bold = true;
    }
    if (mark.type.name === "italic") {
      italic = true;
    }
  }

  return {
    style: italic ? "italic" : "normal",
    weight: bold ? 700 : 400,
  };
}

type AddLayoutFontFamilyFaceOptions = FontFaceResolutionContext & {
  faces: Map<string, LayoutFontFace>;
  value: unknown;
  descriptor: Omit<LayoutFontFace, "family">;
  complexScriptDescriptor?: Omit<LayoutFontFace, "family">;
};

function addLayoutFontFamilyFace({
  faces,
  value,
  descriptor,
  complexScriptDescriptor = descriptor,
  ...resolution
}: AddLayoutFontFamilyFaceOptions): void {
  if (typeof value === "string") {
    addLayoutFontFamilyNameFace({
      faces,
      family: value,
      descriptor,
      ...resolution,
    });
    return;
  }

  if (!value || typeof value !== "object") {
    return;
  }

  // Every slot, not just the Latin ones. `w:cs` carries the complex-script face
  // (Word writes Arabic and Hebrew there) and `w:eastAsia` the CJK face, so
  // collecting only ascii/hAnsi left the first layout measuring a fallback for
  // exactly the scripts whose advances differ most from it, then repainting in
  // the real face once it loaded.
  const fontFamily = value as {
    ascii?: unknown;
    hAnsi?: unknown;
    cs?: unknown;
    eastAsia?: unknown;
  };
  addLayoutFontFamilyFace({
    faces,
    value: fontFamily.ascii,
    descriptor,
    ...resolution,
  });
  addLayoutFontFamilyFace({
    faces,
    value: fontFamily.hAnsi,
    descriptor,
    ...resolution,
  });
  addLayoutFontFamilyFace({
    faces,
    value: fontFamily.cs,
    descriptor: complexScriptDescriptor,
    ...resolution,
  });
  addLayoutFontFamilyFace({
    faces,
    value: fontFamily.eastAsia,
    descriptor,
    ...resolution,
  });
}

type AddLayoutFontFamilyNameFaceOptions = FontFaceResolutionContext & {
  faces: Map<string, LayoutFontFace>;
  family: string;
  descriptor: Omit<LayoutFontFace, "family">;
};

function addLayoutFontFamilyNameFace({
  faces,
  family,
  descriptor,
  ...resolution
}: AddLayoutFontFamilyNameFaceOptions): void {
  const request = `${family}|${descriptor.style}|${descriptor.weight}`;
  if (resolution.requested.has(request)) {
    return;
  }
  resolution.requested.add(request);
  for (const resolved of resolveLayoutFamilies(family, resolution)) {
    addLayoutFontFace(faces, resolved, descriptor);
  }
}

/**
 * The families an authored name loads: the name, its alternate and the stack
 * the renderer resolves it to, or none for a blank or generic name.
 */
function resolveLayoutFamilies(
  family: string,
  resolution: FontFaceResolutionContext,
): readonly string[] {
  const known = resolution.resolvedFamilies.get(family);
  if (known !== undefined) {
    return known;
  }
  const normalized = family.trim();
  const resolved: string[] = [];
  if (normalized && !CSS_GENERIC_FONT_FAMILIES.has(normalized)) {
    resolved.push(normalized);
    const alternate = getFontAlternate(normalized, resolution.fontAlternates);
    if (alternate) {
      resolved.push(alternate);
    }

    // Wait for the whole stack the renderer will actually use, not just the
    // name the document wrote. `resolveFontFamily` appends folio's bundled
    // substitutes and a script fallback, so an authored "Arial" run paints its
    // Arabic in the bundled Arabic face. Collecting only authored names meant
    // the gate released the first layout before that face had loaded, and
    // measurement taken against the pre-load fallback disagreed with what was
    // ultimately painted.
    //
    // Derived rather than listed: a hand-kept table of substitutes would be a
    // second copy of the resolver's mapping, free to drift from it.
    resolved.push(
      ...resolvedStackFamilies({
        family: normalized,
        alternate,
        documentFontFacts: resolution.documentFontFacts,
      }),
    );
  }
  resolution.resolvedFamilies.set(family, resolved);
  return resolved;
}

/**
 * The concrete families in a resolved CSS font stack, generics dropped.
 *
 * Parsed from the stack rather than read from a map because the stack is what
 * the painter and the measurer put in `ctx.font` and `style.fontFamily`.
 */
type ResolvedStackFamiliesOptions = {
  family: string;
  alternate: string | undefined;
  documentFontFacts: DocumentFontFacts | undefined;
};

function resolvedStackFamilies({
  family,
  alternate,
  documentFontFacts,
}: ResolvedStackFamiliesOptions): string[] {
  const { cssFallback } = resolveFontFamily(family, {
    alternateFontName: alternate,
    documentFontFacts,
  });
  return parseFontFamilyList(cssFallback).filter(
    (name) => !CSS_GENERIC_FONT_FAMILIES.has(name),
  );
}

function addLayoutFontFace(
  faces: Map<string, LayoutFontFace>,
  family: string,
  descriptor: Omit<LayoutFontFace, "family">,
): void {
  faces.set(`${family}|${descriptor.style}|${descriptor.weight}`, {
    family,
    ...descriptor,
  });
}

const isHighSurrogate = (unit: number): boolean =>
  unit >= 0xd8_00 && unit <= 0xdb_ff;

const isLowSurrogate = (unit: number): boolean =>
  unit >= 0xdc_00 && unit <= 0xdf_ff;

function escapeCssFontFamily(family: string): string {
  return family.replace(/\\/gu, "\\\\").replace(/"/gu, '\\"');
}

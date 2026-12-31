import { DRAWING_RAW_XML_MODES } from "@stll/docx-core/model";

import type {
  BreakContent,
  ColorValue,
  DrawingContent,
  FieldCharContent,
  Image,
  InstrTextContent,
  MediaFile,
  NoBreakHyphenContent,
  NoteReferenceContent,
  RelationshipMap,
  Run,
  RunContent,
  RunPropertyChange,
  ShapeContent,
  SoftHyphenContent,
  SymbolContent,
  TabContent,
  TextContent,
  TextFormatting,
  Theme,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
/**
 * Run Parser - Parse text runs (w:r) with complete formatting
 *
 * A run is a contiguous region of text with the same character formatting.
 * Runs can contain:
 * - Text (w:t)
 * - Tabs (w:tab)
 * - Line breaks (w:br)
 * - Symbols (w:sym)
 * - Footnote/endnote references
 * - Field characters
 * - Drawings/images (w:drawing)
 * - And more...
 *
 * OOXML Reference:
 * - Run: w:r
 * - Run properties: w:rPr
 * - Text content: w:t
 */
import { parseHorizontalScalePercent } from "../utils/horizontalScale";
import { sliceText } from "../utils/sliceText";
import {
  attributeRemainder,
  NO_MODELLED_ATTRIBUTES,
} from "./attributeRemainder";
import { isMisplacedAutomaticNoteMark } from "./automaticNoteMarkImport";
import { parseChartPreview } from "./chartPreview";
import {
  CAPTURE,
  type ChildHandlers,
  type ChildReader,
  dispatchChildrenWithContext,
  keptUnless,
  ownedElsewhere,
  sequencePositions,
} from "./containerChildren";
import { parseDiagramPreview } from "./diagramPreview";
import { parseFieldState } from "./fieldState";
import { isGroupDrawing, parseGroupDrawing } from "./groupDrawingParser";
import { parseImage } from "./imageParser";
import { imageRawXmlFingerprint } from "./imageRawXml";
import {
  EmphasisMarkSchema,
  FontHintSchema,
  FontThemeSchema,
  HighlightColorSchema,
  narrowEnum,
  PositionalTabAlignmentSchema,
  PositionalTabLeaderSchema,
  PositionalTabRelativeToSchema,
  TextEffectSchema,
  UnderlineStyleSchema,
} from "./parserEnums";
import { preserveRunChild } from "./preservedRunContent";
import { type PreviewLedger, standalonePreviewLedger } from "./previewBudget";
import { parseBoundaryJoins } from "./reviewResolutionProvenance";
import {
  isEmptyRunPropertiesAttribute,
  omitsPreviousRunProperties,
  retainsEmptyRunProperties,
} from "./runPropertyPresence";
import { parseShading } from "./shadingParser";
import {
  captureShapeAlternateContent,
  isSoleBranchChild,
} from "./shapeAlternateContent";
import {
  isModeledStraightLine,
  isStraightLineDrawing,
  parseShapeFromDrawing,
  parseStraightLineDrawing,
  shouldPreserveRawShapeDrawing,
} from "./shapeParser";
import type { StyleMap } from "./styleParser";
import {
  isTextBoxDrawing,
  type TextBoxDrawing,
  textBoxSources,
} from "./textBoxParser";
import { parseThemeColorAttribute } from "./themeColorAttribute";
import { resolveThemeFontRef } from "./themeParser";
import { parsePropertyChangeInfo } from "./trackedChangeInfo";
import { captureVerbatimXml } from "./verbatimCapture";
import {
  parseVmlImageContent,
  shouldPreserveRawVmlPict,
  vmlTextBoxParts,
} from "./vmlImageParser";
import {
  cloneWithXmlnsDeclarations,
  findChild,
  findChildren,
  getAttribute,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  getTextContent,
  mergeXmlnsDeclarations,
  parseBooleanElement,
  parseNumericAttribute,
  parseOnOffAttribute,
  selectAlternateContentBranch,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

/**
 * Sanity cap on `w:lang` `@w:val`/`@w:eastAsia`/`@w:bidi` tag length. BCP-47
 * tags top out well under this; a hostile/corrupt tag here would drive the
 * hyphenation dictionary lookup and segmenter cache keying with an
 * attacker-sized string per run.
 */
const MAX_LANGUAGE_TAG_LENGTH = 35;

const truncateLanguageTag = (value: string | undefined): string | undefined =>
  value === undefined
    ? undefined
    : sliceText({
        text: value,
        units: "codeUnits",
        end: MAX_LANGUAGE_TAG_LENGTH,
      });

/**
 * Parse color value from attributes
 */
type ColorAttributes = {
  rgb: string | null;
  themeColor: string | null;
  themeTint: string | null;
  themeShade: string | null;
  element: string;
};

function parseColorValue({
  rgb,
  themeColor,
  themeTint,
  themeShade,
  element,
}: ColorAttributes): ColorValue {
  const color: ColorValue = {};

  if (rgb && rgb !== "auto") {
    color.rgb = rgb;
  } else if (rgb === "auto") {
    color.auto = true;
  }

  const parsedThemeColor = parseThemeColorAttribute({
    raw: themeColor,
    element,
  });
  if (parsedThemeColor !== undefined) {
    color.themeColor = parsedThemeColor;
  }

  if (themeTint) {
    color.themeTint = themeTint;
  }

  if (themeShade) {
    color.themeShade = themeShade;
  }

  return color;
}

/**
 * Which record beside this `w:rPr` reads children out of it.
 *
 * The four owners of a run property set share one handler map, because they
 * share one content model: `CT_RPr` is `EG_RPrBase` plus `w:rPrChange`, and
 * `CT_ParaRPr` opens that with `EG_ParaRPrTrackChanges`. They differ only in
 * which children a *sibling* record has already claimed, and a child claimed
 * twice is written twice. Naming the owner states that once, at the call site
 * that knows it, instead of leaving it to whichever reader ran first.
 */
export const RUN_PROPERTY_OWNERS = {
  /** A `w:r`'s own properties: `Run.propertyChanges` reads the `w:rPrChange`. */
  run: "run",
  /**
   * `w:pPr/w:rPr`. The paragraph's record reads the mark's revision
   * (`ParagraphMarkChange`) and its `w:specVanish`
   * (`ParagraphFormatting.runInWithNext`).
   */
  paragraphMark: "paragraphMark",
  /**
   * The snapshot inside the paragraph mark's `w:rPrChange`
   * (`CT_ParaRPrOriginal`). The mark's record reads its `w:specVanish`
   * (`ParagraphMarkPropertyChange.previousFormatting.runInWithNext`) and the
   * mark revisions it states (`previousMarkRecords`).
   */
  paragraphMarkOriginal: "paragraphMarkOriginal",
  /**
   * A style, a numbering level, a comment's reference mark, the snapshot
   * inside a run's `w:rPrChange`: nothing beside it reads any of its children.
   */
  standalone: "standalone",
} as const;

export type RunPropertyOwner =
  (typeof RUN_PROPERTY_OWNERS)[keyof typeof RUN_PROPERTY_OWNERS];

/**
 * The children each owner's sibling record claims.
 *
 * Not the decision map: that one is total over the schema and lives in
 * {@link RUN_PROPERTY_HANDLERS}. This names only the children a given owner reads
 * somewhere else, so both cannot write the same element.
 */
const OWNED_BY_A_SIBLING_RECORD = {
  run: {
    rPrChange: ownedElsewhere({
      container: "run-properties",
      child: "rPrChange",
      reader: "runParser#parseRun",
    }),
  },
  paragraphMark: {
    rPrChange: ownedElsewhere({
      container: "run-properties",
      child: "rPrChange",
      reader: "paragraphParser#parseParagraphMarkPropertyChange",
    }),
    specVanish: ownedElsewhere({
      container: "run-properties",
      child: "specVanish",
      reader: "paragraphProperties#parseParagraphProperties",
    }),
    ins: ownedElsewhere({
      container: "run-properties",
      child: "ins",
      reader: "paragraphProperties#parseParagraphProperties",
    }),
    del: ownedElsewhere({
      container: "run-properties",
      child: "del",
      reader: "paragraphProperties#parseParagraphProperties",
    }),
    moveFrom: ownedElsewhere({
      container: "run-properties",
      child: "moveFrom",
      reader: "paragraphProperties#parseParagraphProperties",
    }),
    moveTo: ownedElsewhere({
      container: "run-properties",
      child: "moveTo",
      reader: "paragraphProperties#parseParagraphProperties",
    }),
  },
  paragraphMarkOriginal: {
    specVanish: ownedElsewhere({
      container: "run-properties",
      child: "specVanish",
      reader: "paragraphParser#parseParagraphMarkPropertyChange",
    }),
    ins: ownedElsewhere({
      container: "run-properties",
      child: "ins",
      reader: "paragraphParser#parseParagraphMarkPropertyChange",
    }),
    del: ownedElsewhere({
      container: "run-properties",
      child: "del",
      reader: "paragraphParser#parseParagraphMarkPropertyChange",
    }),
    moveFrom: ownedElsewhere({
      container: "run-properties",
      child: "moveFrom",
      reader: "paragraphParser#parseParagraphMarkPropertyChange",
    }),
    moveTo: ownedElsewhere({
      container: "run-properties",
      child: "moveTo",
      reader: "paragraphParser#parseParagraphMarkPropertyChange",
    }),
  },
  standalone: {},
} as const satisfies Record<
  RunPropertyOwner,
  Readonly<Partial<ChildHandlers<"run-properties">>>
>;

/** The last statement of each declared property in `rPr`, by local name. */
const lastOccurrences = (
  rPr: XmlElement,
): ReadonlyMap<string, XmlElement> | undefined => {
  if (!rPr.elements || rPr.elements.length < 2) return undefined;
  const winner = new Map<string, XmlElement>();
  for (const child of rPr.elements) {
    if (child.type !== "element") continue;
    const namespace = getNamespaceUri(child);
    // A child from another namespace never reaches a declared handler, so
    // counting it as an occurrence would let `m:r` beat `w:r`.
    if (
      namespace !== undefined &&
      !WORDPROCESSINGML_NAMESPACE_URIS.has(namespace)
    ) {
      continue;
    }
    winner.set(getLocalName(child.name), child);
  }
  return winner;
};

/** What a `w:rPr` handler reads into, and the statements that won. */
type RunPropertyReadContext = {
  formatting: TextFormatting;
  theme: DeepReadonly<Theme> | null;
  winner: ReturnType<typeof lastOccurrences>;
};

type RunPropertyReader = ChildReader<RunPropertyReadContext>;

/**
 * A property stated twice in one `w:rPr` resolves to the last statement.
 *
 * `EG_RPrBase` is an `xsd:choice` referenced `maxOccurs="unbounded"`, so a
 * repeat is valid markup rather than a malformed file with no defined answer,
 * and producers write them: 44 of the 5299 packages in the public corpus hold
 * one, almost all from LibreOffice, and `w:b`, `w:i` and `w:sz` are the names
 * that repeat. 3131 of the 3132 repeats state the same value twice and settle
 * nothing; the one that disagrees is `<w:sz w:val="24"/><w:sz w:val="26"/>` on
 * an Arabic run whose `w:szCs` is 26, so the size that was meant is the later
 * one. That is also the rule folio's style parser already applied, and the two
 * readers now answer alike.
 *
 * The statements the last one beat are not kept. The writer puts a modelled
 * child at its own place in the canonical order, so a kept earlier occurrence
 * would come back *after* the value that beat it and invert what a consumer
 * resolves. Dropping it also settles the ambiguity for everyone downstream:
 * the saved element states the property once, and a reader that takes the
 * first and a reader that takes the last then read the same value.
 *
 * The name comes off the child rather than from the map key, so the guard
 * cannot name a property the handler does not read. `undefined` is "handled,
 * nothing to capture": a beaten statement is neither read nor written.
 */
const readLastOccurrenceOnly =
  (read: RunPropertyReader): RunPropertyReader =>
  (child, context) =>
    context.winner === undefined ||
    context.winner.get(getLocalName(child.name)) === child
      ? read(child, context)
      : undefined;

/** A `w:rPr` child folio models as a tri-state `CT_OnOff` toggle. */
type RunToggleField = {
  [Field in keyof TextFormatting]-?: NonNullable<
    TextFormatting[Field]
  > extends boolean
    ? Field
    : never;
}[keyof TextFormatting];

const readToggle = (field: RunToggleField): RunPropertyReader =>
  readLastOccurrenceOnly((child, { formatting }) => {
    formatting[field] = parseBooleanElement(child);
  });

type RunNumericField = {
  [Field in keyof TextFormatting]-?: NonNullable<
    TextFormatting[Field]
  > extends number
    ? Field
    : never;
}[keyof TextFormatting];

const readNumericVal = (field: RunNumericField): RunPropertyReader =>
  readLastOccurrenceOnly((child, { formatting }) => {
    const val = parseNumericAttribute(child, "w", "val");
    if (val !== undefined) {
      formatting[field] = val;
    }
    return keptUnless(val !== undefined);
  });

/**
 * `w:vertAlign` `baseline` is the reserved value that means "no vertical
 * offset", not a third offset beside `superscript` and `subscript`. It is
 * answered here because this module reads the slot, so a consumer deciding
 * whether a run sits on the baseline cannot drift from how it was parsed.
 */
export const isBaselineVertAlign = (
  vertAlign: TextFormatting["vertAlign"],
): boolean => vertAlign === "baseline";

/**
 * Read `w:rFonts` into `fontFamily`, resolving each theme slot to the font the
 * theme names when the element did not spell one out.
 *
 * @returns whether the element stated any font at all.
 */
const readFontFamily = (
  rFonts: XmlElement,
  theme: DeepReadonly<Theme> | null,
  formatting: TextFormatting,
): boolean => {
  const fontFamily: NonNullable<TextFormatting["fontFamily"]> = {};
  const ascii = getAttribute(rFonts, "w", "ascii");
  if (ascii) {
    fontFamily.ascii = ascii;
  }
  const hAnsi = getAttribute(rFonts, "w", "hAnsi");
  if (hAnsi) {
    fontFamily.hAnsi = hAnsi;
  }
  const eastAsia = getAttribute(rFonts, "w", "eastAsia");
  if (eastAsia) {
    fontFamily.eastAsia = eastAsia;
  }
  const csFont = getAttribute(rFonts, "w", "cs");
  if (csFont) {
    fontFamily.cs = csFont;
  }
  const hint = narrowEnum(getAttribute(rFonts, "w", "hint"), FontHintSchema);
  if (hint) {
    fontFamily.hint = hint;
  }

  const asciiTheme = narrowEnum(
    getAttribute(rFonts, "w", "asciiTheme"),
    FontThemeSchema,
  );
  if (asciiTheme) {
    fontFamily.asciiTheme = asciiTheme;
    // Also resolve the actual font name for convenience.
    if (theme && !fontFamily.ascii) {
      const resolved = resolveThemeFontRef(theme, asciiTheme);
      if (resolved) {
        fontFamily.ascii = resolved;
      }
    }
  }

  const hAnsiTheme = narrowEnum(
    getAttribute(rFonts, "w", "hAnsiTheme"),
    FontThemeSchema,
  );
  if (hAnsiTheme) {
    fontFamily.hAnsiTheme = hAnsiTheme;
    if (theme && !fontFamily.hAnsi) {
      const resolved = resolveThemeFontRef(theme, hAnsiTheme);
      if (resolved) {
        fontFamily.hAnsi = resolved;
      }
    }
  }

  const eastAsiaTheme = narrowEnum(
    getAttribute(rFonts, "w", "eastAsiaTheme"),
    FontThemeSchema,
  );
  if (eastAsiaTheme) {
    fontFamily.eastAsiaTheme = eastAsiaTheme;
    if (theme && !fontFamily.eastAsia) {
      const resolved = resolveThemeFontRef(theme, eastAsiaTheme);
      if (resolved) {
        fontFamily.eastAsia = resolved;
      }
    }
  }

  // OOXML spells this attribute all-lowercase, unlike its camelCase siblings.
  const csTheme = narrowEnum(
    getAttribute(rFonts, "w", "cstheme"),
    FontThemeSchema,
  );
  if (csTheme) {
    fontFamily.csTheme = csTheme;
    if (theme && !fontFamily.cs) {
      const resolved = resolveThemeFontRef(theme, csTheme);
      if (resolved) {
        fontFamily.cs = resolved;
      }
    }
  }

  if (Object.keys(fontFamily).length === 0) {
    return false;
  }
  formatting.fontFamily = fontFamily;
  return true;
};

/** @returns whether `w:u` named an underline style the model admits. */
const readUnderline = (u: XmlElement, formatting: TextFormatting): boolean => {
  const style = narrowEnum(getAttribute(u, "w", "val"), UnderlineStyleSchema);
  if (!style) {
    return false;
  }
  formatting.underline = { style };
  const colorVal = getAttribute(u, "w", "color");
  const themeColor = getAttribute(u, "w", "themeColor");
  if (colorVal || themeColor) {
    formatting.underline.color = parseColorValue({
      rgb: colorVal,
      themeColor,
      themeTint: getAttribute(u, "w", "themeTint"),
      themeShade: getAttribute(u, "w", "themeShade"),
      element: u.name ?? "w:u",
    });
  }
  return true;
};

/** @returns whether `w:lang` named a tag for any of the three scripts. */
const readLanguage = (
  lang: XmlElement,
  formatting: TextFormatting,
): boolean => {
  const val = truncateLanguageTag(
    getAttributeByNamespaceUri(lang, WORDPROCESSINGML_NAMESPACE_URIS, "val") ||
      undefined,
  );
  const eastAsia = truncateLanguageTag(
    getAttributeByNamespaceUri(
      lang,
      WORDPROCESSINGML_NAMESPACE_URIS,
      "eastAsia",
    ) || undefined,
  );
  const bidi = truncateLanguageTag(
    getAttributeByNamespaceUri(lang, WORDPROCESSINGML_NAMESPACE_URIS, "bidi") ||
      undefined,
  );
  if (!val && !eastAsia && !bidi) {
    return false;
  }
  formatting.language = {
    ...(val ? { val } : {}),
    ...(eastAsia ? { eastAsia } : {}),
    ...(bidi ? { bidi } : {}),
  };
  return true;
};

/**
 * The `w:rPr` decision map, before the owner's own claims. Built once: every
 * reader takes the record it fills from the walk's context rather than
 * closing over it. See {@link parseRunProperties} for what each disposition
 * means.
 */
const RUN_PROPERTY_BASE_HANDLERS = {
  // `EG_ParaRPrTrackChanges`. Only a paragraph mark declares these, and
  // there the paragraph's own record reads them; under a run the schema
  // declares no such child, so anything wearing the name is markup folio
  // keeps rather than a revision it understands.
  ins: CAPTURE,
  del: CAPTURE,
  moveFrom: CAPTURE,
  moveTo: CAPTURE,

  rStyle: readLastOccurrenceOnly((child, { formatting }) => {
    const val = getAttribute(child, "w", "val");
    if (val) {
      formatting.styleId = val;
    }
    return keptUnless(Boolean(val));
  }),
  rFonts: readLastOccurrenceOnly((child, { formatting, theme }) =>
    keptUnless(readFontFamily(child, theme, formatting)),
  ),

  // `CT_OnOff`: an empty element is the value `on`, so the tri-state reader
  // always takes something and none of these can refuse.
  b: readToggle("bold"),
  bCs: readToggle("boldCs"),
  i: readToggle("italic"),
  iCs: readToggle("italicCs"),
  caps: readToggle("allCaps"),
  smallCaps: readToggle("smallCaps"),
  strike: readToggle("strike"),
  dstrike: readToggle("doubleStrike"),
  outline: readToggle("outline"),
  shadow: readToggle("shadow"),
  emboss: readToggle("emboss"),
  imprint: readToggle("imprint"),
  noProof: readToggle("noProof"),
  vanish: readToggle("hidden"),
  rtl: readToggle("rtl"),
  cs: readToggle("cs"),

  /** Whether the run follows the section's document grid; no layout slot. */
  snapToGrid: CAPTURE,
  /** Web-view-only hiding, distinct from `w:vanish`; nothing reads it. */
  webHidden: CAPTURE,

  color: readLastOccurrenceOnly((child, { formatting }) => {
    const color = parseColorValue({
      rgb: getAttribute(child, "w", "val"),
      themeColor: getAttribute(child, "w", "themeColor"),
      themeTint: getAttribute(child, "w", "themeTint"),
      themeShade: getAttribute(child, "w", "themeShade"),
      element: child.name ?? "w:color",
    });
    if (Object.keys(color).length === 0) {
      return CAPTURE;
    }
    formatting.color = color;
    return undefined;
  }),
  spacing: readNumericVal("spacing"),
  w: readLastOccurrenceOnly((child, { formatting }) => {
    const val = parseHorizontalScalePercent(getAttribute(child, "w", "val"));
    if (val !== undefined) {
      formatting.scale = val;
    }
    return keptUnless(val !== undefined);
  }),
  kern: readNumericVal("kerning"),
  position: readNumericVal("position"),
  sz: readNumericVal("fontSize"),
  szCs: readNumericVal("fontSizeCs"),
  highlight: readLastOccurrenceOnly((child, { formatting }) => {
    const val = narrowEnum(
      getAttribute(child, "w", "val"),
      HighlightColorSchema,
    );
    if (val) {
      formatting.highlight = val;
    }
    return keptUnless(Boolean(val));
  }),
  u: readLastOccurrenceOnly((child, { formatting }) =>
    keptUnless(readUnderline(child, formatting)),
  ),
  effect: readLastOccurrenceOnly((child, { formatting }) => {
    const val = narrowEnum(getAttribute(child, "w", "val"), TextEffectSchema);
    if (val) {
      formatting.effect = val;
    }
    return keptUnless(Boolean(val));
  }),
  /** A text border around the run; `BorderSpec` is a paragraph/table slot. */
  bdr: CAPTURE,
  shd: readLastOccurrenceOnly((child, { formatting }) => {
    const shading = parseShading(child);
    if (shading) {
      formatting.shading = shading;
    }
    return keptUnless(shading !== undefined);
  }),
  /** Compress the run's text into a fixed width; no layout slot holds it. */
  fitText: CAPTURE,
  vertAlign: readLastOccurrenceOnly((child, { formatting }) => {
    const val = getAttribute(child, "w", "val");
    if (val === "superscript" || val === "subscript" || val === "baseline") {
      formatting.vertAlign = val;
      return undefined;
    }
    return CAPTURE;
  }),
  em: readLastOccurrenceOnly((child, { formatting }) => {
    const val = narrowEnum(getAttribute(child, "w", "val"), EmphasisMarkSchema);
    if (val) {
      formatting.emphasisMark = val;
    }
    return keptUnless(Boolean(val));
  }),
  lang: readLastOccurrenceOnly((child, { formatting }) =>
    keptUnless(readLanguage(child, formatting)),
  ),
  /** East Asian two-lines-in-one and horizontal-in-vertical typesetting. */
  eastAsianLayout: CAPTURE,
  /**
   * The run-in heading marker. Under a run the schema declares it and folio
   * models nothing for it; a paragraph mark's record reads it instead (see
   * {@link RUN_PROPERTY_HANDLERS}).
   */
  specVanish: CAPTURE,
  /** The run is part of an equation; folio has no run-level maths slot. */
  oMath: CAPTURE,
  /**
   * The tracked property change. A run's record reads it into
   * `Run.propertyChanges`; a paragraph mark has no such record, so its
   * snapshot is kept whole rather than dropped with the revision.
   */
  rPrChange: CAPTURE,
} as const satisfies ChildHandlers<"run-properties", RunPropertyReadContext>;

/** Each owner's total `w:rPr` decision map. */
const RUN_PROPERTY_HANDLERS = {
  run: { ...RUN_PROPERTY_BASE_HANDLERS, ...OWNED_BY_A_SIBLING_RECORD.run },
  paragraphMark: {
    ...RUN_PROPERTY_BASE_HANDLERS,
    ...OWNED_BY_A_SIBLING_RECORD.paragraphMark,
  },
  paragraphMarkOriginal: {
    ...RUN_PROPERTY_BASE_HANDLERS,
    ...OWNED_BY_A_SIBLING_RECORD.paragraphMarkOriginal,
  },
  standalone: {
    ...RUN_PROPERTY_BASE_HANDLERS,
    ...OWNED_BY_A_SIBLING_RECORD.standalone,
  },
} as const satisfies Record<
  RunPropertyOwner,
  ChildHandlers<"run-properties", RunPropertyReadContext>
>;

/**
 * The one reader of a run property set (`w:rPr`).
 *
 * Every owner reads through here — a run, the paragraph mark, a style, a
 * numbering level, a comment's reference mark and the snapshot inside either
 * kind of `w:rPrChange` — so none of them can grow its own idea of which
 * children exist, which values it admits, or which of two statements of one
 * property wins. The style parser used to keep a copy of this function, and
 * the copies had drifted on all three.
 *
 * Every child the content model declares carries a decision: a handler that
 * reads it into {@link TextFormatting}, `ownedElsewhere` when the owner's
 * sibling record reads it, or `CAPTURE` for markup folio models nothing for.
 * A handler that looked and took nothing answers `CAPTURE` as well — `<w:sz/>`
 * states no size and `<w:highlight w:val="chartreuse"/>` states a value the
 * reader's enumeration does not admit, and neither can be decided by the
 * child's name. What no reader took goes to `TextFormatting.preserved` at its
 * schema ordinal, so a rebuild puts it back between the same two siblings.
 *
 * A property stated twice resolves to the last statement; see
 * {@link readLastOccurrenceOnly} for the evidence and for why the statements
 * it beat are not kept.
 *
 * An element that states nothing at all still yields a record: `undefined` here
 * means the owner carried no `w:rPr`, or a paragraph-mark carrier contained
 * only metadata owned by the paragraph. An authored empty set remains {}.
 */
export function parseRunProperties(
  rPr: XmlElement | null,
  theme: DeepReadonly<Theme> | null,
  owner: RunPropertyOwner,
): TextFormatting | undefined {
  if (!rPr) {
    return undefined;
  }

  const formatting: TextFormatting = {};
  const preserved = dispatchChildrenWithContext({
    element: rPr,
    container: "run-properties",
    handlers: RUN_PROPERTY_HANDLERS[owner],
    capturePosition: sequencePositions("run-properties", rPr),
    context: { formatting, theme, winner: lastOccurrences(rPr) },
  });
  if (preserved) {
    formatting.preserved = preserved;
  }

  // A carrier created for paragraph-owned metadata does not also state
  // empty formatting. Keep an actually empty rPr, and any formatting payload.
  if (
    owner !== RUN_PROPERTY_OWNERS.standalone &&
    Object.keys(formatting).length === 0
  ) {
    const children = getChildElements(rPr);
    if (
      children.length > 0 &&
      children.every(
        (child) =>
          WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(child) ?? "") &&
          Object.hasOwn(
            OWNED_BY_A_SIBLING_RECORD[owner],
            getLocalName(child.name),
          ),
      )
    ) {
      return undefined;
    }
  }

  // No empty-record guard, the decision `w:tblPrEx`, `w:trPr` and `w:tcPr`
  // already made: the element is optional on every one of its owners, so a
  // producer that wrote `<w:rPr/>` stated something an absent element does not,
  // and the carrier is the element rather than the properties it yielded. An
  // empty one cannot state formatting — that is what makes it empty — but on
  // the paragraph mark it is also where `w:rPrChange` and the mark's
  // `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo` live, so an empty one there is
  // pure presence and a reader that answered `undefined` deleted it.
  return formatting;
}

function parseRunPropertyChanges(
  rPr: XmlElement | null,
  theme: DeepReadonly<Theme> | null,
  currentFormatting: TextFormatting | undefined,
): RunPropertyChange[] | undefined {
  if (!rPr) {
    return undefined;
  }

  // A revision is its author, date and id; the snapshot it carries may be
  // empty. `<w:rPrChange …><w:rPr/></w:rPrChange>` on a run that states no
  // properties of its own used to be filtered out here, taking the revision
  // with it, which is the same defect `w:tblPrChange` had.
  const changes = findChildren(rPr, "w", "rPrChange").map(
    (changeElement): RunPropertyChange => {
      const previousRPr = findChild(changeElement, "w", "rPr");
      const change: RunPropertyChange = {
        type: "runPropertyChange",
        info: parsePropertyChangeInfo(changeElement),
      };
      const boundaryJoins = parseBoundaryJoins(changeElement);
      if (boundaryJoins !== undefined) change.boundaryJoins = boundaryJoins;
      const previousFormatting = parseRunProperties(
        previousRPr,
        theme,
        RUN_PROPERTY_OWNERS.standalone,
      );
      if (
        previousFormatting &&
        (!omitsPreviousRunProperties(changeElement) ||
          Object.keys(previousFormatting).length > 0)
      ) {
        change.previousFormatting = previousFormatting;
      }
      if (currentFormatting) {
        change.currentFormatting = currentFormatting;
      }
      return change;
    },
  );

  return changes.length > 0 ? changes : undefined;
}

/**
 * Parse text content (w:t)
 */
/** A carriage return and line feed pair, or either alone, inside `w:t`. */
const RAW_LINE_BREAK = /\r\n|[\r\n]/gu;
const RAW_TAB = "\t";

/**
 * The text a `w:t` (or `w:delText`) holds, as a word processor reads it: a
 * carriage return and line feed pair is one space, each other carriage return
 * or line feed is one space, none collapsing into the spaces beside it, and a
 * tab character is a tab element. An XML parser already reads a literal CR LF
 * in the source as one line feed.
 */
function parseTextContents(element: XmlElement): (TextContent | TabContent)[] {
  // `xml:space` is not read: it is a property of the serialized text, and the
  // serializer re-derives it with `requiresXmlSpacePreserve`.
  const text = getTextContent(element).replace(RAW_LINE_BREAK, " ");
  if (!text.includes(RAW_TAB)) return [{ type: "text", text }];
  const contents: (TextContent | TabContent)[] = [];
  for (const [index, piece] of text.split(RAW_TAB).entries()) {
    if (index > 0) contents.push(parseTabContent());
    if (piece !== "") contents.push({ type: "text", text: piece });
  }
  return contents;
}

/**
 * Parse tab element (w:tab)
 */
function parseTabContent(): TabContent {
  return { type: "tab" };
}

function parsePositionalTabContent(element: XmlElement): TabContent {
  const positional: NonNullable<TabContent["positional"]> = {};
  const relativeTo = narrowEnum(
    getAttribute(element, "w", "relativeTo"),
    PositionalTabRelativeToSchema,
  );
  const alignment = narrowEnum(
    getAttribute(element, "w", "alignment"),
    PositionalTabAlignmentSchema,
  );
  const leader = narrowEnum(
    getAttribute(element, "w", "leader"),
    PositionalTabLeaderSchema,
  );
  if (relativeTo !== undefined) {
    positional.relativeTo = relativeTo;
  }
  if (alignment !== undefined) {
    positional.alignment = alignment;
  }
  if (leader !== undefined) {
    positional.leader = leader;
  }
  return { type: "tab", positional };
}

/**
 * Parse break element (w:br)
 */
function parseBreakContent(element: XmlElement): BreakContent {
  const breakType = getAttribute(element, "w", "type");
  const clear = getAttribute(element, "w", "clear");

  const content: BreakContent = { type: "break" };

  if (
    breakType === "page" ||
    breakType === "column" ||
    breakType === "textWrapping"
  ) {
    content.breakType = breakType;
  }

  if (
    clear === "none" ||
    clear === "left" ||
    clear === "right" ||
    clear === "all"
  ) {
    content.clear = clear;
  }

  return content;
}

/**
 * Parse symbol element (w:sym)
 */
function parseSymbolContent(element: XmlElement): SymbolContent {
  const font = getAttribute(element, "w", "font") ?? "";
  const char = getAttribute(element, "w", "char") ?? "";

  return {
    type: "symbol",
    font,
    char,
  };
}

/**
 * Parse footnote reference (w:footnoteReference)
 */
function parseFootnoteReference(element: XmlElement): NoteReferenceContent {
  const id = parseNumericAttribute(element, "w", "id") ?? 0;
  const reference: NoteReferenceContent = {
    type: "footnoteRef",
    id,
  };
  const customMarkFollows = parseOnOffAttribute(
    element,
    "w",
    "customMarkFollows",
  );
  if (customMarkFollows !== undefined) {
    reference.customMarkFollows = customMarkFollows;
  }
  return reference;
}

/**
 * Parse endnote reference (w:endnoteReference)
 */
function parseEndnoteReference(element: XmlElement): NoteReferenceContent {
  const id = parseNumericAttribute(element, "w", "id") ?? 0;
  const reference: NoteReferenceContent = {
    type: "endnoteRef",
    id,
  };
  const customMarkFollows = parseOnOffAttribute(
    element,
    "w",
    "customMarkFollows",
  );
  if (customMarkFollows !== undefined) {
    reference.customMarkFollows = customMarkFollows;
  }
  return reference;
}

/**
 * Parse field character (w:fldChar)
 */
function parseFieldChar(element: XmlElement): FieldCharContent {
  const fldCharType = getAttribute(element, "w", "fldCharType");

  let charType: FieldCharContent["charType"] = "begin";
  if (fldCharType === "separate") {
    charType = "separate";
  } else if (fldCharType === "end") {
    charType = "end";
  }

  const content: FieldCharContent = {
    type: "fieldChar",
    charType,
    ...parseFieldState(element),
  };
  // Self-numbering fields (LISTNUM, AUTONUM, …) often skip the `separate`
  // run and stash their last-rendered display value on a `<w:numberingChange
  // w:original="…"/>` child of the end fldChar instead. Capture it so the
  // paragraph parser can fall back to it when the field carries no result.
  const numberingChange = findChild(element, "w", "numberingChange");
  if (numberingChange) {
    const original = getAttribute(numberingChange, "w", "original");
    if (original !== null) {
      content.originalValue = original;
    }
    content.numberingChangeXml = captureVerbatimXml(numberingChange);
  }
  return content;
}

/**
 * Parse instruction text (w:instrText)
 */
function parseInstrText(element: XmlElement): InstrTextContent {
  const text = getTextContent(element);

  return {
    type: "instrText",
    text,
  };
}

/**
 * Wrap raw XML the model cannot project at all.
 *
 * `DrawingContent` always carries an `Image`, so preservation-only content
 * gets a placeholder one. It names no relationship, which keeps
 * `classifyDrawingSafety` and the serializer on the replay path instead of
 * regenerating DrawingML from the placeholder.
 */
const preserveOnlyDrawing = (
  rawXml: string,
  image: Image = {
    type: "image",
    size: { width: 0, height: 0 },
    wrap: { type: "inline" },
  },
): DrawingContent => ({
  type: "drawing",
  image,
  rawXml,
  rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
});

/**
 * A text box kept as its markup until the text-box pass exchanges it for a
 * shape. The markup is written out when it is first read: an exchanged box is
 * never captured, and nested ones reach the capture limit before any capture.
 */
const preservedTextBox = (
  kept: XmlElement,
  rootXmlns: Record<string, string>,
  box: TextBoxDrawing,
): DrawingContent => {
  const carrier = preserveOnlyDrawing("");
  const property = { configurable: true, enumerable: true };
  Object.defineProperty(carrier, "rawXml", {
    ...property,
    get: () => {
      const value = captureVerbatimXml(
        cloneWithXmlnsDeclarations(kept, rootXmlns),
      );
      // A plain value from here on, which lets go of the source.
      Object.defineProperty(carrier, "rawXml", {
        ...property,
        writable: true,
        value,
      });
      return value;
    },
  });
  textBoxSources.set(carrier, box);
  return carrier;
};

/** Artwork kept as its markup, unless the text-box pass reads a box in it. */
const preservedArtwork = (
  drawing: XmlElement,
  rootXmlns: Record<string, string>,
): DrawingContent =>
  isTextBoxDrawing(drawing) || vmlTextBoxParts(drawing) !== null
    ? preservedTextBox(drawing, rootXmlns, { drawing })
    : preserveOnlyDrawing(
        captureVerbatimXml(cloneWithXmlnsDeclarations(drawing, rootXmlns)),
      );

/**
 * Parse drawing content (w:drawing).
 *
 * Dispatches by graphicData payload:
 * - `pic:pic` → image (handled by imageParser).
 * - `wps:wsp` with `<wps:txbx>` → text-box; returns null so
 *   `blockContentParser.enrichParagraphTextBoxes` can rebuild the shape
 *   with its inner paragraph content (it needs the style/numbering/theme
 *   context that is only available at the block parser level).
 * - `wps:wsp` that is a straight line without text → an image whose preview is
 *   the line, over the preserved raw XML; or a `ShapeContent` where
 *   `replaysUntilEdited` and the shape model holds the whole line.
 * - any other `wps:wsp` without text body → generic shape; parsed via
 *   `shapeParser.parseShapeFromDrawing` into a `ShapeContent`.
 * - anything the model cannot project (a group the rasterizer declines,
 *   a diagram, a shape with unmodeled properties) → preservation-only raw XML.
 */
function parseDrawingContent(
  element: XmlElement,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  previews: PreviewLedger,
  replaysUntilEdited = false,
): DrawingContent | ShapeContent | null {
  const groupImage = parseGroupDrawing(
    element,
    previews,
    rels ?? undefined,
    media ?? undefined,
  );
  if (groupImage) {
    // The rasterized group is a preview, not a projection: it replays while
    // untouched, and an edit must block the save rather than regenerate one
    // child picture in place of the group.
    return {
      type: "drawing",
      image: groupImage,
      rawXml: captureVerbatimXml(element),
      rawImageFingerprint: imageRawXmlFingerprint(groupImage),
      rawXmlMode: DRAWING_RAW_XML_MODES.PREVIEW_ONLY,
    };
  }
  // A group without a preview still holds every child shape. parseImage would
  // model it as whichever picture it finds first inside the group, so an edit
  // to that projection would serialize one picture in place of the group.
  if (isGroupDrawing(element)) {
    return preserveOnlyDrawing(captureVerbatimXml(element));
  }
  const diagramImage = parseDiagramPreview(
    element,
    rels ?? undefined,
    media ?? undefined,
  );
  if (diagramImage) {
    return {
      type: "drawing",
      image: diagramImage,
      rawXml: captureVerbatimXml(element),
      rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
    };
  }
  const chartImage = parseChartPreview(
    element,
    rels ?? undefined,
    media ?? undefined,
  );
  if (chartImage) {
    return {
      type: "drawing",
      image: chartImage,
      rawXml: captureVerbatimXml(element),
      rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
    };
  }
  // A line is an editable shape where an untouched save writes back the block
  // it came in and the shape model holds all it paints.
  const line = parseStraightLineDrawing(element);
  if (line && !(replaysUntilEdited && isModeledStraightLine(element))) {
    return preserveOnlyDrawing(captureVerbatimXml(element), line);
  }
  if (shouldPreserveRawShapeDrawing(element)) {
    return preserveOnlyDrawing(captureVerbatimXml(element));
  }

  // Generic shapes (rect/ellipse/line/arrow/...) come in here as wps:wsp
  // with no text body. Text-box shapes are left for the block-content
  // post-pass; image drawings fall through to parseImage.
  const shape = parseShapeFromDrawing(element);
  if (shape) {
    return { type: "shape", shape };
  }

  const image = parseImage(element, rels ?? undefined, media ?? undefined);
  if (!image) {
    return null;
  }
  const rawXml = captureVerbatimXml(element);
  if (image.rId === undefined) {
    // No `a:blip`, so no picture: a chart, an OLE frame, or an anchor with no
    // `a:graphic` at all. `image` records the anchor's geometry for layout, but
    // the authored XML is the content, so the drawing replays unconditionally
    // rather than regenerating into a `pic:pic` it never held.
    return {
      type: "drawing",
      image,
      rawXml,
      rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
    };
  }
  return {
    type: "drawing",
    image,
    rawXml,
    rawImageFingerprint: imageRawXmlFingerprint(image),
  };
}

/**
 * Parse all content within a run element
 */
function parseRunContents(
  runElement: XmlElement,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  previews: PreviewLedger,
  rootXmlns: Record<string, string> = {},
): RunContent[] {
  const contents: RunContent[] = [];
  const children = getChildElements(runElement);

  for (const child of children) {
    const localName = getLocalName(child.name);

    switch (localName) {
      case "t":
        // Text content
        contents.push(...parseTextContents(child));
        break;

      case "tab":
        // Tab character
        contents.push(parseTabContent());
        break;

      case "ptab":
        contents.push(parsePositionalTabContent(child));
        break;

      case "br":
        // Line/page/column break
        contents.push(parseBreakContent(child));
        break;

      case "sym":
        // Symbol character
        contents.push(parseSymbolContent(child));
        break;

      case "footnoteReference":
        // Footnote reference
        contents.push(parseFootnoteReference(child));
        break;

      case "endnoteReference":
        // Endnote reference
        contents.push(parseEndnoteReference(child));
        break;

      case "footnoteRef":
      case "endnoteRef":
        if (
          WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(child) ?? "") &&
          !isMisplacedAutomaticNoteMark(child)
        ) {
          contents.push({
            type: "noteMarker",
            kind: localName === "footnoteRef" ? "footnote" : "endnote",
          });
        } else {
          contents.push(preserveRunChild(child));
        }
        break;

      case "fldChar":
        // Field character (begin/separate/end)
        contents.push(parseFieldChar(child));
        break;

      case "instrText":
        // Field instruction text
        contents.push(parseInstrText(child));
        break;

      case "softHyphen": {
        const softHyphen: SoftHyphenContent = { type: "softHyphen" };
        contents.push(softHyphen);
        break;
      }

      case "noBreakHyphen": {
        const noBreakHyphen: NoBreakHyphenContent = { type: "noBreakHyphen" };
        contents.push(noBreakHyphen);
        break;
      }

      case "drawing": {
        // Drawing/image
        const drawing = parseDrawingContent(child, rels, media, previews);
        contents.push(drawing ?? preservedArtwork(child, rootXmlns));
        break;
      }

      case "pict": {
        // Legacy VML inline picture (e.g. an old-format header logo). Resolve
        // it to the same drawing/image node a DrawingML image produces so it
        // renders through the existing image path; the original VML round-trips
        // verbatim via the drawing's rawXml.
        const vmlDrawing = parseVmlImageContent(
          child,
          rels,
          media,
          previews,
          rootXmlns,
        );
        if (vmlDrawing) {
          contents.push(vmlDrawing);
          break;
        }
        // A VML shape with no image relationship still paints; the serializer
        // emits DrawingML only, so raw replay is the sole way to keep it.
        if (shouldPreserveRawVmlPict(child))
          contents.push(preservedArtwork(child, rootXmlns));
        break;
      }

      case "object": {
        // Embedded objects can carry a relationship-backed VML preview. Route
        // that preview through the image path while retaining the source XML.
        const objectPreview = parseVmlImageContent(
          child,
          rels,
          media,
          previews,
          rootXmlns,
        );
        // No preview resolved: nothing else claims a `w:object`, so the sink is
        // the only thing between the embedding and the floor.
        contents.push(objectPreview ?? preserveRunChild(child));
        break;
      }

      case "rPr":
        // Run properties - already handled separately
        break;

      case "commentReference":
        // Owned one level up: `parseParagraphContents` lifts it out of the run
        // into a sibling `commentReference` item and the comment serializer
        // re-emits its own run for it, so sinking it here would write the
        // reference twice.
        break;

      case "lastRenderedPageBreak":
        contents.push({ type: "renderedPageBreak" });
        break;

      case "cr": {
        const cr: BreakContent = { type: "break", sourceElement: "cr" };
        contents.push(cr);
        break;
      }

      case "AlternateContent": {
        // mc:AlternateContent — folio cannot evaluate `mc:Requires`, so it
        // renders the Choice by default. A supported grouped Choice retains
        // authored group geometry, so it takes priority over a flattened
        // fallback. Otherwise, prefer a VML `w:pict` in the Fallback only when
        // it resolves to a real media part (not a textbox / empty pict / broken
        // relationship), then fall through to the Choice's DrawingML image.
        // The whole AlternateContent is kept on save so the Choice is not lost.
        const alternateChildren = getChildElements(child);
        const choiceEl = alternateChildren.find(
          (el) => getLocalName(el.name) === "Choice",
        );
        const fallbackEl = alternateChildren.find(
          (el) => getLocalName(el.name) === "Fallback",
        );
        const contentsBeforeAlternate = contents.length;
        // A text box is rebuilt as an editable shape and a straight line is
        // painted from its own markup. Both write the whole block back, its
        // Fallback included.
        const choiceReadDrawing = choiceEl
          ? getChildElements(choiceEl).find(
              (element) =>
                getLocalName(element.name) === "drawing" &&
                (isTextBoxDrawing(element) || isStraightLineDrawing(element)),
            )
          : undefined;

        const groupedChoiceDrawing = choiceEl
          ? getChildElements(choiceEl).find(
              (element) =>
                getLocalName(element.name) === "drawing" &&
                isGroupDrawing(element),
            )
          : undefined;
        if (groupedChoiceDrawing) {
          const groupedDrawing = parseDrawingContent(
            groupedChoiceDrawing,
            rels,
            media,
            previews,
          );
          // Widen the captured XML from the Choice to the whole
          // mc:AlternateContent so the Fallback replays too. Narrowing on the
          // mode keeps the result a preview-only member rather than a widened
          // object: a group that did not rasterize falls through instead.
          if (
            groupedDrawing?.type === "drawing" &&
            groupedDrawing.rawXmlMode === DRAWING_RAW_XML_MODES.PREVIEW_ONLY &&
            groupedDrawing.image.src
          ) {
            contents.push({
              ...groupedDrawing,
              rawXml: captureVerbatimXml(child),
            });
            break;
          }
        }

        const fallbackDrawing =
          fallbackEl && !choiceReadDrawing
            ? getChildElements(fallbackEl).find(
                (el) => getLocalName(el.name) === "drawing",
              )
            : undefined;
        const fallbackImage = fallbackDrawing
          ? parseImage(fallbackDrawing, rels ?? undefined, media ?? undefined)
          : null;
        if (fallbackImage?.src && choiceEl) {
          const choiceDrawing = getChildElements(choiceEl).find(
            (el) => getLocalName(el.name) === "drawing",
          );
          const choiceImage = choiceDrawing
            ? parseImage(choiceDrawing, rels ?? undefined, media ?? undefined)
            : null;
          if (choiceImage) fallbackImage.size = choiceImage.size;
          contents.push({
            type: "drawing",
            image: fallbackImage,
            rawXml: captureVerbatimXml(child),
            rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
          });
          break;
        }

        const fallbackPict = fallbackEl
          ? getChildElements(fallbackEl).find(
              (el) => getLocalName(el.name) === "pict",
            )
          : undefined;
        const fallbackVml =
          fallbackPict && !choiceReadDrawing
            ? parseVmlImageContent(
                fallbackPict,
                rels,
                media,
                previews,
                rootXmlns,
              )
            : null;
        if (fallbackVml?.image.src) {
          fallbackVml.rawXml = captureVerbatimXml(
            cloneWithXmlnsDeclarations(child, rootXmlns),
          );
          contents.push(fallbackVml);
          break;
        }

        const targetEl = selectAlternateContentBranch(child);
        if (targetEl) {
          for (const innerChild of getChildElements(targetEl)) {
            const innerName = getLocalName(innerChild.name);
            if (innerName === "drawing") {
              const innerDrawing = parseDrawingContent(
                innerChild,
                rels,
                media,
                previews,
                isSoleBranchChild(targetEl, innerChild),
              );
              // Keep package-referenced drawings even when the browser cannot render
              // the media. The serializer must preserve the relationship reference.
              if (innerDrawing) {
                // Beside other content the drawing keeps its own markup: each
                // of them replaying the whole block would write it repeatedly.
                if (
                  innerDrawing.type === "drawing" &&
                  isSoleBranchChild(targetEl, innerChild) &&
                  (innerDrawing.rawXml !== undefined || !innerDrawing.image.src)
                ) {
                  innerDrawing.rawXml = captureVerbatimXml(child);
                }
                if (innerDrawing.type === "shape") {
                  const alternateContent = captureShapeAlternateContent({
                    shape: innerDrawing.shape,
                    alternateContent: child,
                    branch: targetEl,
                    drawing: innerChild,
                  });
                  if (alternateContent) {
                    innerDrawing.alternateContent = alternateContent;
                  }
                }
                contents.push(innerDrawing);
              } else if (!isSoleBranchChild(targetEl, innerChild)) {
                contents.push(preservedArtwork(innerChild, rootXmlns));
              }
            } else if (innerName === "pict") {
              // A VML picture in the chosen Choice (no Fallback image present).
              const innerVml = parseVmlImageContent(
                innerChild,
                rels,
                media,
                previews,
                rootXmlns,
              );
              if (innerVml) {
                if (isSoleBranchChild(targetEl, innerChild))
                  innerVml.rawXml = captureVerbatimXml(
                    cloneWithXmlnsDeclarations(child, rootXmlns),
                  );
                contents.push(innerVml);
              } else if (
                !isSoleBranchChild(targetEl, innerChild) &&
                shouldPreserveRawVmlPict(innerChild)
              ) {
                contents.push(preservedArtwork(innerChild, rootXmlns));
              }
            } else {
              // Parse one selected child at a time so text and preserved visual
              // carriers retain their original interleaving.
              contents.push(
                ...parseRunContents(
                  { ...targetEl, elements: [innerChild] },
                  rels,
                  media,
                  previews,
                  rootXmlns,
                ),
              );
            }
          }
        }

        // Every branch declined: without this the whole block, both
        // alternatives included, would leave no trace in the model and vanish
        // on save.
        if (contents.length === contentsBeforeAlternate) {
          const box = [choiceEl, fallbackEl]
            .map((branch) => {
              const drawing = getChildElements(branch).find(
                (element) =>
                  getLocalName(element.name) === "drawing" &&
                  isTextBoxDrawing(element),
              );
              return branch && drawing && isSoleBranchChild(branch, drawing)
                ? { drawing, alternateContent: { element: child, branch } }
                : undefined;
            })
            .find((source) => source !== undefined);
          contents.push(
            box
              ? preservedTextBox(child, rootXmlns, box)
              : preserveOnlyDrawing(
                  captureVerbatimXml(
                    cloneWithXmlnsDeclarations(child, rootXmlns),
                  ),
                ),
          );
        }
        break;
      }

      default:
        // Every remaining child goes to the verbatim sink, at its source
        // position: `w:ruby`, `w:contentPart`, `w:pgNum`, `w:annotationRef`,
        // the note separators,
        // the date placeholders, a foreign namespace, an element a later OOXML
        // revision adds. `w:rPr` is excluded above because
        // `parseRunProperties` reads the same element.
        contents.push(preserveRunChild(child));
        break;
    }
  }

  return contents;
}

/**
 * Parse a run element (w:r)
 *
 * @param node - The w:r XML element
 * @param _styles - Unread: a run's properties are parsed as the source wrote
 *   them, and style resolution happens above this parser
 * @param theme - Theme for resolving theme colors/fonts
 * @param rels - Relationship map for resolving image references
 * @param media - Media files map for image data
 * @param previews - The ledger of the package this run belongs to; a run read
 *   on its own charges its previews to no package
 * @returns Parsed Run object
 */
export function parseRun(
  node: XmlElement,
  _styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  rels: RelationshipMap | null = null,
  media: Map<string, MediaFile> | null = null,
  rootXmlns: Record<string, string> = {},
  previews: PreviewLedger = standalonePreviewLedger(),
): Run {
  const run: Run = {
    type: "run",
    content: [],
  };

  // Parse run properties (w:rPr)
  const rPr = findChild(node, "w", "rPr");
  if (rPr) {
    const formattingResult =
      parseRunProperties(rPr, theme, RUN_PROPERTY_OWNERS.run) ??
      (retainsEmptyRunProperties(node) ? {} : undefined);
    if (formattingResult) {
      run.formatting = formattingResult;
    }
    const propertyChangesResult = parseRunPropertyChanges(
      rPr,
      theme,
      run.formatting,
    );
    if (propertyChangesResult) {
      run.propertyChanges = propertyChangesResult;
    }
  }

  // Parse run contents (text, tabs, breaks, images, etc.). Accumulate the run's
  // own xmlns onto the inherited set so a captured VML `w:pict` replay resolves
  // any prefix scoped on the run itself.
  run.content = parseRunContents(
    node,
    rels,
    media,
    previews,
    mergeXmlnsDeclarations(rootXmlns, node),
  );

  // `CT_R` declares `w:rsidR`, `w:rsidDel` and `w:rsidRPr`, and `serializeRun`
  // writes no attribute of its own, so every attribute the source wrote is
  // the remainder.
  const remainder = attributeRemainder({
    element: node,
    modelled: NO_MODELLED_ATTRIBUTES,
  })?.filter((attribute) => !isEmptyRunPropertiesAttribute(attribute));
  if (remainder?.length) {
    run.preservedAttributes = remainder;
  }

  return run;
}

/**
 * Get plain text from a run
 *
 * @param run - Parsed Run object
 * @returns Concatenated text content
 */
export function getRunText(run: Run): string {
  let text = "";

  for (const content of run.content) {
    if (content.type === "text") {
      text += content.text;
    } else if (content.type === "tab") {
      text += "\t";
    } else if (content.type === "break") {
      if (content.breakType === "page") {
        text += "\f"; // Form feed for page break
      } else {
        text += "\n";
      }
    } else if (content.type === "softHyphen") {
      text += "\u00AD"; // Soft hyphen Unicode
    } else if (content.type === "noBreakHyphen") {
      text += "\u2011"; // Non-breaking hyphen Unicode
    }
  }

  return text;
}

/**
 * Check if a run contains any actual content
 *
 * @param run - Parsed Run object
 * @returns true if run has visible content
 */
export function hasContent(run: Run): boolean {
  return run.content.length > 0;
}

/**
 * Check if a run contains a drawing/image
 *
 * @param run - Parsed Run object
 * @returns true if run contains an image
 */
export function hasImage(run: Run): boolean {
  return run.content.some((c) => c.type === "drawing");
}

/**
 * Get all images from a run
 *
 * @param run - Parsed Run object
 * @returns Array of Image objects
 */
export function getImages(run: Run): Image[] {
  return run.content
    .filter((c): c is DrawingContent => c.type === "drawing")
    .map((c) => c.image);
}

/**
 * Check if a run is part of a complex field
 *
 * @param run - Parsed Run object
 * @returns true if run contains field characters
 */
export function hasFieldChar(run: Run): boolean {
  return run.content.some((c) => c.type === "fieldChar");
}

/**
 * Get field character type if present
 *
 * @param run - Parsed Run object
 * @returns Field character type or null
 */
export function getFieldCharType(
  run: Run,
): "begin" | "separate" | "end" | null {
  const fieldChar = run.content.find(
    (c): c is FieldCharContent => c.type === "fieldChar",
  );
  return fieldChar?.charType ?? null;
}

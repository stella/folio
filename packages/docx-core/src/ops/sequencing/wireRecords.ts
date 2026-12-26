import { BORDER_STYLES } from "../../model/borderStyle.gen";
import { DRAWING_RAW_XML_MODES, isRevisionId } from "../../model/content";
/**
 * Bounded validation of the model records operations embed on the wire.
 *
 * The batch decoder first refuses anything but plain JSON data within its
 * depth and byte bounds. These validators then check every embedded record's
 * shape: each content node's kind is one the model defines for its slot,
 * each record carries only the fields its model type declares, paragraph ids
 * are well formed, scalar formatting values have their model types, and
 * nested content is checked recursively. A drawing's image is checked whole:
 * its table is a {@link ModelFields}, whose every field takes a {@link Check}
 * proving that field's model type, so each nested record down to its leaves
 * is validated and an unchecked {@link boundedJson} does not compile there.
 * Elsewhere a field whose value is itself a deep property record (borders,
 * shading, style and section properties) is bounded by the JSON checks
 * alone. Each table below is exhaustive over its model type, so a field added
 * to the model without a decision here stops this module compiling.
 */
import {
  type AbstractNumbering,
  type BlockContent,
  type BorderSpec,
  type BorderStyleValue,
  type CellMargins,
  type ClrSchemeMapping,
  type ColorValue,
  type Comment,
  type ConditionalFormatStyle,
  type DocumentSettings,
  type DrawingAnchor,
  type DrawingColorValue,
  type DrawingContent,
  type DrawingRawXmlMode,
  type EffectExtentSlots,
  type EmphasisMark,
  type Endnote,
  type FloatingTableProperties,
  type Footnote,
  type ForeignNamespace,
  type GridColumn,
  type HeaderFooter,
  type Image,
  type ImageCrop,
  type ImageDocPrLink,
  type ImageFrameLocks,
  type ImagePadding,
  type ImagePosition,
  type ImageSize,
  type ImageTransform,
  type ImageWrap,
  type ImageWrapPolygon,
  isAdmissiblePreservedAttribute,
  type LevelLegacy,
  type LevelOverride,
  type LevelSuffix,
  type LiftedGroupTextBox,
  type LinePreview,
  type LineSpacingRule,
  type ListLevel,
  type NonVisualDrawingNames,
  type NumberingDefinitions,
  type NumberingInstance,
  type OutlineLevel,
  type Paragraph,
  type ParagraphContent,
  type ParagraphFormatting,
  type ParagraphMarkChange,
  type ParagraphMarkDeletion,
  type ParagraphMarkPropertyChange,
  type ParagraphMarkRecord,
  type ParagraphNumberingOverride,
  type ParagraphPropertyChange,
  type PreservedAttribute,
  type PreservedChild,
  type PreservedMarkup,
  PRESET_LINE_DASH_VALS,
  type PresetLineDashValue,
  type PreviewDescriptor,
  type PropertyChangeInfo,
  type RecordField,
  type Relationship,
  type RelationshipId,
  type RunContent,
  SCHEME_COLOR_SLOTS,
  type SectionProperties,
  type ShadingProperties,
  type ShapeOutline,
  type ShapeStyleLine,
  type SpacingExplicit,
  type StyleDefinitions,
  type Table,
  type TabLeader,
  type TableBorders,
  type TableCell,
  type TableCellBorders,
  type TableCellFormatting,
  type TableCellPropertyChange,
  type TableCellStructuralChange,
  type TableContentCarrier,
  type TableCustomXmlWrapper,
  type TableFormatting,
  type TableGridChange,
  type TableLook,
  type TableMeasurement,
  type TablePreservedMarkup,
  type TablePropertyChange,
  type TablePropertyExceptionChange,
  type TablePropertyExceptionFormatting,
  type TableRow,
  type TableRowFormatting,
  type TableRowPropertyChange,
  type TableRowStructuralChange,
  type TableWidthType,
  type TabStop,
  type TakenBreakSource,
  type TextEffect,
  type TextFormatting,
  THEME_COLORS,
  type ThemeColorValue,
  type TrackedChangeInfo,
  type UnderlineStyle,
  type WrapDistances,
  type WrapDistanceSlots,
  type WrapPolygonPoint,
} from "../../model/document";
import { GRID_COLUMN_KINDS } from "../../model/formatting";
import {
  NUMBER_FORMATS,
  PARAGRAPH_ALIGNMENTS,
  TAB_STOP_ALIGNMENTS,
  TABLE_ALIGNMENTS,
  TEXT_DIRECTIONS,
} from "../../model/ooxmlEnumerations.gen";
import {
  type HeadingOutlineLevel,
  headingOutlineLevel,
} from "../../model/outlineLevel";
import { isNumberingReference } from "../../model/paragraphNumbering";
import { isRelationshipId } from "../../model/relationshipId";
import { declaredUnmeasuredColumnCount } from "../../model/tableColumnWidths";
import { isTableGeometryChange } from "../../model/tableGeometryChange";
import {
  isCapturedElementForm,
  type TableCapture,
} from "../../schema/capturedElement";
import {
  isSafePreservedChildXml,
  isWithinPreservedMarkupBudget,
} from "../../schema/sequenceChildren";
import { isValidOoxmlNumericId } from "../../serialize/numericIds";
import { idKey } from "../ids";
import { isKeptCut } from "../keptCut";
import type { TablePropertyEditFields } from "../tableEdits";
import type {
  FormattingPatch,
  PackageResourceCopiedPart,
  PackageResourceMedia,
  SectionViewEntry,
  StoryParts,
} from "../types";

export type Validator = (value: unknown) => boolean;
export type Fields = Readonly<Record<string, Validator>>;

/**
 * A validator that proves its value has the model type `Value`, and no other.
 *
 * A plain {@link Validator} proves nothing, so it is not a `Check`: a table
 * typed with {@link ModelFields} takes no {@link boundedJson} for a structured
 * field. `proves` is never set; its parameter makes a check invariant in
 * `Value`, so a table takes neither a check proving less than a field's type,
 * which would let through what serialization cannot write, nor one proving
 * more, which would refuse what the reader produces.
 */
export type Check<Value> = ((value: unknown) => value is Value) & {
  readonly proves?: (value: Value) => void;
};
/**
 * Any check, whatever it proves. The predicate keeps a plain
 * {@link Validator} out, so a table holding one takes the untyped overloads.
 */
type AnyCheck = ((value: unknown) => value is unknown) & {
  readonly proves?: (value: never) => void;
};
/** What a check proves. */
type Proven<Checked> = Checked extends Check<infer Value> ? Value : never;
/** The record a table of checks proves: a field whose check admits `undefined` is optional. */
type ProvenRecord<Checks> = {
  [
    Key in keyof Checks as undefined extends Proven<Checks[Key]> ? never : Key
  ]: Proven<Checks[Key]>;
} & {
  [
    Key in keyof Checks as undefined extends Proven<Checks[Key]> ? Key : never
  ]?: Exclude<Proven<Checks[Key]>, undefined>;
};

export const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);
export const string: Check<string> = (value): value is string =>
  typeof value === "string";
export const nonemptyString: Check<string> = (value): value is string =>
  typeof value === "string" && value.length > 0;
export const boolean: Check<boolean> = (value): value is boolean =>
  typeof value === "boolean";
export const number: Check<number> = (value): value is number =>
  typeof value === "number" && Number.isFinite(value);
export const natural: Check<number> = (value): value is number =>
  typeof value === "number" && Number.isSafeInteger(value) && value >= 0;
export const integer: Check<number> = (value): value is number =>
  typeof value === "number" && Number.isSafeInteger(value);
export const numericId: Check<number> = (value): value is number =>
  typeof value === "number" && isValidOoxmlNumericId(value);
export const blockId: Check<string> = (value): value is string =>
  typeof value === "string" && /^[0-9A-Fa-f]{8}$/u.test(value);

// Only fields checked as paragraph identities participate. Opaque extension
// records can use the same property names for unrelated data.
const identityChecks = new WeakSet<Validator>([blockId]);
const identityOwners = new WeakMap<object, string[]>();

const wrappedCheck = <T extends Validator>(inner: Validator, wrapper: T): T => {
  if (identityChecks.has(inner)) identityChecks.add(wrapper);
  return wrapper;
};

const normalizeIdentity = (field: unknown): unknown => {
  if (typeof field === "string") return idKey(field);
  return Array.isArray(field) ? field.map(normalizeIdentity) : field;
};

/** Apply the checked identity fields to the decoder's private batch copy. */
export const normalizeBatchIds = (value: unknown): void => {
  if (Array.isArray(value)) {
    for (const item of value) normalizeBatchIds(item);
    return;
  }
  if (!isRecord(value)) return;
  for (const key of identityOwners.get(value) ?? []) {
    if (value[key] !== undefined) value[key] = normalizeIdentity(value[key]);
  }
  for (const child of Object.values(value)) normalizeBatchIds(child);
};
export const absent: Check<undefined> = (value): value is undefined =>
  value === undefined;
/** Any value: the decoder already bounds it as plain JSON data. */
export const boundedJson: Validator = () => true;
export const present: Validator = (value) => value !== undefined;
export function optional<Value>(check: Check<Value>): Check<Value | undefined>;
export function optional(check: Validator): Validator;
export function optional(check: Validator): Validator {
  return wrappedCheck(check, (value) => value === undefined || check(value));
}
export const nullable = (check: Validator): Validator =>
  wrappedCheck(check, (value) => value === null || check(value));
export const literal =
  <const Values extends readonly unknown[]>(
    ...values: Values
  ): Check<Values[number]> =>
  (value): value is Values[number] =>
    values.includes(value);
export function array<Value>(check: Check<Value>): Check<Value[]>;
export function array(check: Validator): Validator;
export function array(check: Validator): Validator {
  return wrappedCheck(
    check,
    (value) => Array.isArray(value) && value.every(check),
  );
}
/** {@link array} for a model field typed as a readonly array. */
export const readonlyArray = <Value>(
  check: Check<Value>,
): Check<readonly Value[]> =>
  wrappedCheck(
    check,
    (value): value is readonly Value[] =>
      Array.isArray(value) && value.every(check),
  );
/** A value any one of `checks` admits. */
export const oneOf =
  <const Checks extends readonly AnyCheck[]>(
    ...checks: Checks
  ): Check<Proven<Checks[number]>> =>
  (value): value is Proven<Checks[number]> =>
    checks.some((check) => check(value));
export function object<const Checks extends Readonly<Record<string, AnyCheck>>>(
  fields: Checks,
): Check<ProvenRecord<Checks>>;
export function object(fields: Fields): Validator;
export function object(fields: Fields): Validator {
  const entries = Object.entries(fields);
  const ids = entries
    .filter(([, check]) => identityChecks.has(check))
    .map(([key]) => key);
  return (value) => {
    if (
      !isRecord(value) ||
      !Object.keys(value).every((key) => Object.hasOwn(fields, key)) ||
      !entries.every(([key, check]) => check(value[key]))
    )
      return false;
    if (ids.length > 0) identityOwners.set(value, ids);
    return true;
  };
}
/**
 * The property set a table of checks proves: every field may be left out,
 * and a stated field may hold `undefined`, as a property set's own field does.
 */
type ProvenProperties<Checks> = {
  [Key in keyof Checks]?: Proven<Checks[Key]>;
};
/** Every field optional; a patch also admits null, which removes the key. */
export function properties<
  const Checks extends Readonly<Record<string, AnyCheck>>,
>(fields: Checks): Check<ProvenProperties<Checks>>;
export function properties<
  const Checks extends Readonly<Record<string, AnyCheck>>,
>(
  fields: Checks,
  patch: true,
): Check<FormattingPatch<ProvenProperties<Checks>>>;
export function properties(fields: Fields, patch?: boolean): Validator;
export function properties(fields: Fields, patch = false): Validator {
  return object(
    Object.fromEntries(
      Object.entries(fields).map(([key, check]) => [
        key,
        optional(patch ? nullable(check) : check),
      ]),
    ),
  );
}

/** Every field of every member of a model union, without the writable mark. */
type AllFields<Value> = Value extends unknown ? RecordField<Value> : never;
/** One validator per declared field: none may be left out. */
type RecordFields<Value> = { readonly [Key in AllFields<Value>]-?: Validator };
/** The fields of `Value` a record must state. */
type RequiredField<Value> = {
  [Key in RecordField<Value>]-?: object extends Pick<Value, Key> ? never : Key;
}[RecordField<Value>];
/**
 * One check per declared field, each proving that field's model type: a
 * stated field's check refuses `undefined`, and no field takes a check that
 * proves less than its type, so every nested record is checked to its leaves.
 */
export type ModelFields<Value> = {
  readonly [Key in RecordField<Value>]-?: Key extends RequiredField<Value>
    ? Check<Value[Key]>
    : Check<Value[Key] | undefined>;
};
/** The members of a union whose discriminant admits `Kind`. */
type KindMember<
  Union extends { type: string },
  Kind extends string,
> = Union extends unknown
  ? Kind extends Union["type"]
    ? Union
    : never
  : never;
type Kinds<Union extends { type: string }> = {
  readonly [Kind in Union["type"]]: RecordFields<KindMember<Union, Kind>>;
};

const kinded =
  (table: Readonly<Record<string, Fields>>): Validator =>
  (value) => {
    if (!isRecord(value) || typeof value["type"] !== "string") return false;
    const fields = Object.entries(table).find(
      ([kind]) => kind === value["type"],
    )?.[1];
    return fields !== undefined && object(fields)(value);
  };

// Recursive slots refer to these through function declarations.
function inline(value: unknown): boolean {
  return inlineContent(value);
}
function block(value: unknown): boolean {
  return blockContent(value);
}

const inlines = array(inline);
const blocks = array(block);

const unrecognisedToken = object({
  kind: literal("unrecognised"),
  raw: string,
});

const colorValueFields = {
  rgb: optional(string),
  themeColor: optional(
    oneOf(
      literal(...THEME_COLORS),
      unrecognisedToken,
    ) satisfies Check<ThemeColorValue>,
  ),
  themeTint: optional(string),
  themeShade: optional(string),
  auto: optional(boolean),
} satisfies ModelFields<ColorValue>;

const colorValue = object(colorValueFields);

const drawingColorValue = object({
  ...colorValueFields,
  rawXml: optional(string),
  luminanceModulation: optional(number),
  luminanceOffset: optional(number),
  alpha: optional(number),
} satisfies ModelFields<DrawingColorValue>);

const preservedAttributeShape = object({
  namespace: optional(string),
  name: string,
  value: string,
  foreignNamespace: optional(
    object({
      preferredPrefix: string,
      compatibility: literal("ignorable", "required"),
    } satisfies ModelFields<ForeignNamespace>),
  ),
} satisfies ModelFields<PreservedAttribute>);

const preservedAttribute: Check<PreservedAttribute> = (
  value,
): value is PreservedAttribute =>
  preservedAttributeShape(value) && isAdmissiblePreservedAttribute(value);
const preservedAttributes = array(preservedAttribute);

const sequencePosition: Check<number> = (value): value is number =>
  integer(value) && value >= -1;

const preservedMarkupShape = object({
  children: optional(
    array(
      object({
        index: sequencePosition,
        xml: string,
      } satisfies ModelFields<PreservedChild>),
    ),
  ),
} satisfies ModelFields<PreservedMarkup>);
/** Captured markup the save can write: the predicates the writer asserts. */
const validPreservedChildren = (value: PreservedMarkup) => {
  const children = value.children ?? [];
  return (
    isWithinPreservedMarkupBudget(children) &&
    children.every(({ xml }) => isSafePreservedChildXml(xml))
  );
};

const preservedMarkup: Check<PreservedMarkup> = (
  value,
): value is PreservedMarkup =>
  preservedMarkupShape(value) && validPreservedChildren(value);

const shading = object({
  color: optional(colorValue),
  fill: optional(colorValue),
  pattern: optional(
    literal(
      "clear",
      "solid",
      "horzStripe",
      "vertStripe",
      "reverseDiagStripe",
      "diagStripe",
      "horzCross",
      "diagCross",
      "thinHorzStripe",
      "thinVertStripe",
      "thinReverseDiagStripe",
      "thinDiagStripe",
      "thinHorzCross",
      "thinDiagCross",
      "pct5",
      "pct10",
      "pct12",
      "pct15",
      "pct20",
      "pct25",
      "pct30",
      "pct35",
      "pct37",
      "pct40",
      "pct45",
      "pct50",
      "pct55",
      "pct60",
      "pct62",
      "pct65",
      "pct70",
      "pct75",
      "pct80",
      "pct85",
      "pct87",
      "pct90",
      "pct95",
      "nil",
    ),
  ),
  preservedAttributes: optional(preservedAttributes),
} satisfies ModelFields<ShadingProperties>);

const underline = object({
  style: literal(
    "none",
    "single",
    "words",
    "double",
    "thick",
    "dotted",
    "dottedHeavy",
    "dash",
    "dashedHeavy",
    "dashLong",
    "dashLongHeavy",
    "dotDash",
    "dashDotHeavy",
    "dotDotDash",
    "dashDotDotHeavy",
    "wave",
    "wavyHeavy",
    "wavyDouble",
  ) satisfies Check<UnderlineStyle>,
  color: optional(colorValue),
} satisfies ModelFields<NonNullable<TextFormatting["underline"]>>);

const fontFamily = object({
  ascii: optional(string),
  hAnsi: optional(string),
  eastAsia: optional(string),
  cs: optional(string),
  hint: optional(literal("default", "eastAsia", "cs")),
  asciiTheme: optional(
    literal(
      "majorAscii",
      "majorHAnsi",
      "majorEastAsia",
      "majorBidi",
      "minorAscii",
      "minorHAnsi",
      "minorEastAsia",
      "minorBidi",
    ),
  ),
  hAnsiTheme: optional(string),
  eastAsiaTheme: optional(string),
  csTheme: optional(string),
} satisfies ModelFields<NonNullable<TextFormatting["fontFamily"]>>);

/** Run properties, each field checked to its leaves. */
export const runPropertyFields = {
  bold: optional(boolean),
  boldCs: optional(boolean),
  italic: optional(boolean),
  italicCs: optional(boolean),
  underline: optional(underline),
  strike: optional(boolean),
  doubleStrike: optional(boolean),
  vertAlign: optional(literal("baseline", "superscript", "subscript")),
  smallCaps: optional(boolean),
  allCaps: optional(boolean),
  hidden: optional(boolean),
  noProof: optional(boolean),
  color: optional(colorValue),
  highlight: optional(
    literal(
      "black",
      "blue",
      "cyan",
      "darkBlue",
      "darkCyan",
      "darkGray",
      "darkGreen",
      "darkMagenta",
      "darkRed",
      "darkYellow",
      "green",
      "lightGray",
      "magenta",
      "none",
      "red",
      "white",
      "yellow",
    ),
  ),
  shading: optional(shading),
  fontSize: optional(number),
  fontSizeCs: optional(number),
  fontFamily: optional(fontFamily),
  language: optional(
    object({
      val: optional(string),
      eastAsia: optional(string),
      bidi: optional(string),
    } satisfies ModelFields<NonNullable<TextFormatting["language"]>>),
  ),
  spacing: optional(number),
  position: optional(number),
  scale: optional(number),
  kerning: optional(number),
  effect: optional(
    literal(
      "none",
      "blinkBackground",
      "lights",
      "antsBlack",
      "antsRed",
      "shimmer",
      "sparkle",
    ) satisfies Check<TextEffect>,
  ),
  emphasisMark: optional(
    literal(
      "none",
      "dot",
      "comma",
      "circle",
      "underDot",
    ) satisfies Check<EmphasisMark>,
  ),
  emboss: optional(boolean),
  imprint: optional(boolean),
  outline: optional(boolean),
  shadow: optional(boolean),
  rtl: optional(boolean),
  cs: optional(boolean),
  styleId: optional(string),
  preserved: optional(preservedMarkup),
} satisfies ModelFields<TextFormatting>;

export const runProperties = properties(
  runPropertyFields,
) satisfies Check<TextFormatting>;

const borderSpec = object({
  style: oneOf(
    literal(...BORDER_STYLES),
    unrecognisedToken,
  ) satisfies Check<BorderStyleValue>,
  color: optional(colorValue),
  size: optional(number),
  space: optional(number),
  shadow: optional(boolean),
  frame: optional(boolean),
  artRelationshipId: optional(string),
  topLeftArtRelationshipId: optional(string),
  topRightArtRelationshipId: optional(string),
  bottomLeftArtRelationshipId: optional(string),
  bottomRightArtRelationshipId: optional(string),
  preservedAttributes: optional(preservedAttributes),
} satisfies ModelFields<BorderSpec>);

const paragraphBorders = object({
  top: optional(borderSpec),
  bottom: optional(borderSpec),
  left: optional(borderSpec),
  right: optional(borderSpec),
  between: optional(borderSpec),
  bar: optional(borderSpec),
} satisfies ModelFields<NonNullable<ParagraphFormatting["borders"]>>);

const tabStop = object({
  position: number,
  alignment: literal(...TAB_STOP_ALIGNMENTS),
  leader: optional(
    literal(
      "none",
      "dot",
      "hyphen",
      "underscore",
      "heavy",
      "middleDot",
    ) satisfies Check<TabLeader>,
  ),
  preservedAttributes: optional(preservedAttributes),
} satisfies ModelFields<TabStop>);

const isReferenceId = (value: unknown): value is number =>
  numericId(value) && isNumberingReference(value);

type OverrideFields<Arm> = {
  [Field in Exclude<keyof Arm & string, "kind">]-?: (
    value: unknown,
  ) => value is Arm[Field];
};
type OverrideChecks = {
  [Arm in ParagraphNumberingOverride as Arm["kind"]]: OverrideFields<Arm>;
};

const overrideChecks: OverrideChecks = {
  none: {},
  levelOnly: { ilvl: natural },
  reference: {
    numId: isReferenceId,
    ilvl: (value: unknown): value is number | undefined =>
      value === undefined || natural(value),
  },
};

const numberingOverride: Check<ParagraphNumberingOverride> = (
  value,
): value is ParagraphNumberingOverride => {
  if (!isRecord(value)) return false;
  for (const [kind, fields] of Object.entries(overrideChecks)) {
    if (value["kind"] !== kind) continue;
    return (
      Object.keys(value).every(
        (key) => key === "kind" || Object.hasOwn(fields, key),
      ) && Object.entries(fields).every(([key, check]) => check(value[key]))
    );
  }
  return false;
};

const headingLevel: Check<HeadingOutlineLevel> = (
  value,
): value is HeadingOutlineLevel =>
  number(value) && headingOutlineLevel(value) !== undefined;

const outlineLevel = oneOf(
  object({ kind: literal("bodyText") }),
  object({
    kind: literal("heading"),
    level: headingLevel,
  }),
) satisfies Check<OutlineLevel>;

const framePlacement = literal("text", "margin", "page");
const paragraphFrame = object({
  dropCap: optional(literal("none", "drop", "margin")),
  lines: optional(number),
  width: optional(number),
  height: optional(number),
  hSpace: optional(number),
  vSpace: optional(number),
  hAnchor: optional(framePlacement),
  vAnchor: optional(framePlacement),
  x: optional(number),
  y: optional(number),
  xAlign: optional(literal("left", "center", "right", "inside", "outside")),
  yAlign: optional(
    literal("top", "center", "bottom", "inside", "outside", "inline"),
  ),
  wrap: optional(
    literal("around", "auto", "none", "notBeside", "through", "tight"),
  ),
  preservedAttributes: optional(preservedAttributes),
} satisfies ModelFields<NonNullable<ParagraphFormatting["frame"]>>);

/** Paragraph properties, each field checked to its leaves. */
export const paragraphPropertyFields = {
  alignment: optional(literal(...PARAGRAPH_ALIGNMENTS)),
  bidi: optional(boolean),
  kinsoku: optional(boolean),
  autoSpaceDE: optional(boolean),
  autoSpaceDN: optional(boolean),
  overflowPunctuation: optional(boolean),
  spaceBefore: optional(number),
  spaceAfter: optional(number),
  lineSpacing: optional(number),
  lineSpacingRule: optional(
    literal("auto", "exact", "atLeast") satisfies Check<LineSpacingRule>,
  ),
  snapToGrid: optional(boolean),
  beforeAutospacing: optional(boolean),
  afterAutospacing: optional(boolean),
  spacingExplicit: optional(
    object({
      before: optional(boolean),
      after: optional(boolean),
    } satisfies ModelFields<SpacingExplicit>),
  ),
  spacingPreservedAttributes: optional(preservedAttributes),
  indentLeft: optional(number),
  indentRight: optional(number),
  indentFirstLine: optional(number),
  hangingIndent: optional(boolean),
  indentPreservedAttributes: optional(preservedAttributes),
  borders: optional(paragraphBorders),
  shading: optional(shading),
  tabs: optional(array(tabStop)),
  keepNext: optional(boolean),
  keepLines: optional(boolean),
  widowControl: optional(boolean),
  pageBreakBefore: optional(boolean),
  contextualSpacing: optional(boolean),
  numPr: optional(numberingOverride),
  numPrFromStyle: optional(numberingOverride),
  numberingStyleIndentOverrides: optional(
    object({
      left: boolean,
      firstLine: boolean,
    } satisfies ModelFields<
      NonNullable<ParagraphFormatting["numberingStyleIndentOverrides"]>
    >),
  ),
  numberingChangeXml: optional(string),
  numberingInsertionXml: optional(string),
  outlineLevel: optional(outlineLevel),
  styleId: optional(string),
  frame: optional(paragraphFrame),
  suppressLineNumbers: optional(boolean),
  suppressAutoHyphens: optional(boolean),
  runProperties: optional(runProperties),
  runInWithNext: optional(boolean),
  preserved: optional(preservedMarkup),
} satisfies ModelFields<ParagraphFormatting>;

export const paragraphProperties = properties(
  paragraphPropertyFields,
) satisfies Check<ParagraphFormatting>;

const trackedChangeInfoFields = {
  id: isRevisionId,
  author: string,
  date: optional(string),
  initials: optional(string),
  utcDate: optional(object({ attribute: string, value: string })),
  suggestionId: optional(string),
} satisfies ModelFields<TrackedChangeInfo>;

export const trackedChangeInfo = object(trackedChangeInfoFields);

const propertyChangeInfo = object({
  ...trackedChangeInfoFields,
  rsid: optional(string),
} satisfies ModelFields<PropertyChangeInfo>);

const paragraphMarkRecordList = array(
  object({
    kind: literal("moveFrom", "moveTo", "ins", "del"),
    info: trackedChangeInfo,
  } satisfies RecordFields<ParagraphMarkRecord>),
);

const paragraphMarkChangeShape = object({
  kind: literal("moveFrom", "moveTo", "ins", "del"),
  info: trackedChangeInfo,
  alsoRecorded: optional(paragraphMarkRecordList),
  resolutionJoin: optional(natural),
  survivor: optional(literal("first")),
  takenOverMark: optional(natural),
  splitDate: optional(string),
  handsOverProperties: optional(literal(true)),
  joinsPastTables: optional(literal(true, "awaitingTables")),
  awaitsFollower: optional(literal(true)),
  emptiedCutPiece: optional(literal("before", "after")),
  deletion: optional(
    object({
      info: trackedChangeInfo,
      kind: optional(literal("moveFrom")),
      alsoRecorded: optional(paragraphMarkRecordList),
      takenFrom: optional(
        object({
          blockId: string,
          resolutionJoin: optional(natural),
          splitDate: optional(string),
        } satisfies ModelFields<TakenBreakSource>),
      ),
    } satisfies RecordFields<ParagraphMarkDeletion>),
  ),
} satisfies RecordFields<ParagraphMarkChange>);

export const paragraphMarkChange: Validator = (value) =>
  isRecord(value) &&
  (value["handsOverProperties"] === undefined || value["kind"] === "del") &&
  (value["joinsPastTables"] === undefined || value["kind"] === "del") &&
  (value["awaitsFollower"] === undefined ||
    value["kind"] === "del" ||
    value["kind"] === "moveFrom") &&
  (value["emptiedCutPiece"] === undefined ||
    value["kind"] === "ins" ||
    value["kind"] === "moveTo") &&
  paragraphMarkChangeShape(value);

export const paragraphPropertyChange: Validator = object({
  type: literal("paragraphPropertyChange"),
  info: propertyChangeInfo,
  resolvesWith: optional(natural),
  previousFormatting: optional(paragraphProperties),
  currentFormatting: optional(paragraphProperties),
} satisfies RecordFields<ParagraphPropertyChange>);

const paragraphMarkPropertyChange: Validator = object({
  type: literal("paragraphMarkPropertyChange"),
  info: propertyChangeInfo,
  previousFormatting: optional(
    properties({ runProperties, runInWithNext: boolean }),
  ),
  previousMarkRecords: optional(paragraphMarkRecordList),
} satisfies RecordFields<ParagraphMarkPropertyChange>);

const runContentKinds = {
  text: { type: string, text: string },
  tab: { type: string, positional: boundedJson },
  break: {
    type: string,
    sourceElement: optional(literal("br", "cr")),
    breakType: optional(literal("page", "column", "textWrapping")),
    clear: optional(literal("none", "left", "right", "all")),
  },
  symbol: { type: string, font: string, char: string },
  footnoteRef: { type: string, id: natural, customMarkFollows: boundedJson },
  endnoteRef: { type: string, id: natural, customMarkFollows: boundedJson },
  noteMarker: { type: string, kind: literal("footnote", "endnote") },
  fieldChar: {
    type: string,
    charType: literal("begin", "separate", "end"),
    fldLock: optional(boolean),
    dirty: optional(boolean),
    originalValue: optional(string),
    numberingChangeXml: optional(string),
  },
  instrText: { type: string, text: string },
  softHyphen: { type: string },
  noBreakHyphen: { type: string },
  renderedPageBreak: { type: string },
  preservedXml: { type: string, xml: string, text: string },
  shape: { type: string, shape: present, alternateContent: boundedJson },
} satisfies Kinds<Exclude<RunContent, DrawingContent>>;

/** The drawing branch a raw XML mode selects; an unclassified drawing states none. */
type DrawingBranch<Mode extends DrawingRawXmlMode | undefined> =
  Mode extends DrawingRawXmlMode
    ? Extract<DrawingContent, { rawXmlMode: Mode }>
    : Extract<DrawingContent, { rawXmlMode?: undefined }>;

const nonEmptyArray =
  (check: Validator): Validator =>
  (value) =>
    Array.isArray(value) && value.length > 0 && value.every(check);

const liftedTextBox = object({
  path: nonEmptyArray(natural),
  text: string,
} satisfies RecordFields<LiftedGroupTextBox>);

const liftedTextBoxes = nonEmptyArray(liftedTextBox);

// A drawing's image, checked whole. Each table is a `ModelFields` of its model
// record, so the image's check proves `Image` down to every leaf.

const relationshipId: Check<RelationshipId> = (
  value,
): value is RelationshipId =>
  typeof value === "string" && isRelationshipId(value);

const imageSize = object({
  width: number,
  height: number,
} satisfies ModelFields<ImageSize>);

const point = object({
  x: number,
  y: number,
} satisfies ModelFields<WrapPolygonPoint>);

const wrapDistances = object({
  distT: optional(number),
  distB: optional(number),
  distL: optional(number),
  distR: optional(number),
} satisfies ModelFields<WrapDistances>);

const imagePadding = object({
  top: optional(number),
  bottom: optional(number),
  left: optional(number),
  right: optional(number),
} satisfies ModelFields<ImagePadding>);

const imageWrap = object({
  type: literal(
    "inline",
    "square",
    "tight",
    "through",
    "topAndBottom",
    "behind",
    "inFront",
  ),
  wrapText: optional(literal("bothSides", "left", "right", "largest")),
  distT: optional(number),
  distB: optional(number),
  distL: optional(number),
  distR: optional(number),
  distanceSlots: optional(
    object({
      drawing: optional(wrapDistances),
      wrapChild: optional(wrapDistances),
    } satisfies ModelFields<WrapDistanceSlots>),
  ),
  effectExtentSlots: optional(
    object({
      drawing: optional(imagePadding),
      wrapChild: optional(imagePadding),
    } satisfies ModelFields<EffectExtentSlots>),
  ),
  polygon: optional(
    object({
      edited: optional(boolean),
      start: point,
      lineTo: array(point),
    } satisfies ModelFields<ImageWrapPolygon>),
  ),
} satisfies ModelFields<ImageWrap>);

const imagePosition = object({
  horizontal: object({
    relativeTo: literal(
      "character",
      "column",
      "insideMargin",
      "leftMargin",
      "margin",
      "outsideMargin",
      "page",
      "rightMargin",
    ),
    alignment: optional(
      literal("left", "right", "center", "inside", "outside"),
    ),
    posOffset: optional(number),
  } satisfies ModelFields<ImagePosition["horizontal"]>),
  vertical: object({
    relativeTo: literal(
      "insideMargin",
      "line",
      "margin",
      "outsideMargin",
      "page",
      "paragraph",
      "topMargin",
      "bottomMargin",
    ),
    alignment: optional(
      literal("top", "bottom", "center", "inside", "outside"),
    ),
    posOffset: optional(number),
  } satisfies ModelFields<ImagePosition["vertical"]>),
} satisfies ModelFields<ImagePosition>);

const lineEnd = object({
  type: optional(
    literal("none", "triangle", "stealth", "diamond", "oval", "arrow"),
  ),
  width: optional(literal("sm", "med", "lg")),
  length: optional(literal("sm", "med", "lg")),
} satisfies ModelFields<NonNullable<ShapeOutline["headEnd"]>>);

const shapeOutline = object({
  rawXml: optional(string),
  width: optional(number),
  color: optional(drawingColorValue),
  dash: optional(
    oneOf(
      literal(...PRESET_LINE_DASH_VALS),
      unrecognisedToken,
    ) satisfies Check<PresetLineDashValue>,
  ),
  cap: optional(literal("flat", "round", "square")),
  join: optional(literal("bevel", "miter", "round")),
  headEnd: optional(lineEnd),
  tailEnd: optional(lineEnd),
} satisfies ModelFields<ShapeOutline>);

const previewPoints = readonlyArray(point);

const linePreview = object({
  kind: literal("line"),
  outline: optional(shapeOutline),
  styleLine: optional(
    object({
      index: number,
      color: optional(drawingColorValue),
    } satisfies ModelFields<ShapeStyleLine>),
  ),
} satisfies ModelFields<LinePreview>);

const drawnPreview = object({
  kind: literal("chart", "diagram"),
  extent: object({ width: number, height: number }),
  shapes: readonlyArray(
    oneOf(
      object({
        type: optional(literal("rect")),
        x: number,
        y: number,
        width: number,
        height: number,
        color: string,
      }),
      object({
        type: literal("polygon"),
        points: previewPoints,
        color: string,
      }),
      object({
        type: literal("polyline"),
        points: previewPoints,
        color: string,
        strokeWidth: number,
      }),
    ),
  ),
} satisfies ModelFields<PreviewDescriptor>);

/** A drawing's image: whatever states it, a drawing's content or `setDrawing`. */
export const image = object({
  type: literal("image"),
  id: optional(string),
  rId: optional(relationshipId),
  src: optional(string),
  preview: optional(oneOf(drawnPreview, linePreview)),
  mimeType: optional(string),
  filename: optional(string),
  docPrName: optional(string),
  alt: optional(string),
  title: optional(string),
  pictureNames: optional(
    object({
      name: optional(string),
      alt: optional(string),
      title: optional(string),
    } satisfies ModelFields<NonVisualDrawingNames>),
  ),
  size: imageSize,
  originalSize: optional(imageSize),
  wrap: imageWrap,
  position: optional(imagePosition),
  transform: optional(
    object({
      rotation: optional(number),
      flipH: optional(boolean),
      flipV: optional(boolean),
    } satisfies ModelFields<ImageTransform>),
  ),
  padding: optional(imagePadding),
  crop: optional(
    object({
      left: optional(number),
      top: optional(number),
      right: optional(number),
      bottom: optional(number),
    } satisfies ModelFields<ImageCrop>),
  ),
  frameLocks: optional(
    object({
      noGrp: optional(boolean),
      noDrilldown: optional(boolean),
      noSelect: optional(boolean),
      noChangeAspect: optional(boolean),
      noMove: optional(boolean),
      noResize: optional(boolean),
    } satisfies ModelFields<ImageFrameLocks>),
  ),
  opacity: optional(number),
  anchor: optional(
    object({
      useSimplePosition: optional(boolean),
      simplePosition: optional(point),
      relativeHeight: optional(number),
      locked: optional(boolean),
      layoutInCell: optional(boolean),
      allowOverlap: optional(boolean),
      hidden: optional(boolean),
    } satisfies ModelFields<DrawingAnchor>),
  ),
  decorative: optional(boolean),
  hidden: optional(boolean),
  docPrExtensions: optional(array(string)),
  hlinkHref: optional(string),
  hlinkRId: optional(string),
  hlinkClickSource: optional(
    object({
      xml: string,
      rId: optional(string),
    } satisfies ModelFields<ImageDocPrLink>),
  ),
  hlinkHoverXml: optional(string),
  outline: optional(shapeOutline),
  effects: optional(
    object({
      brightness: optional(number),
      contrast: optional(number),
      saturation: optional(number),
    } satisfies ModelFields<NonNullable<Image["effects"]>>),
  ),
} satisfies ModelFields<Image>) satisfies Check<Image>;

/**
 * A drawing's fields by its raw XML mode, each exhaustive over the model's
 * branch for that mode: a field only one branch declares, such as the text
 * boxes a preview lifted, decodes only beside that branch's mode.
 */
const drawingBranches: {
  readonly unclassified: RecordFields<DrawingBranch<undefined>>;
} & {
  readonly [Mode in DrawingRawXmlMode]: RecordFields<DrawingBranch<Mode>>;
} = {
  unclassified: {
    type: string,
    image,
    rawXml: optional(string),
    rawImageFingerprint: optional(string),
    rawXmlMode: absent,
    liftedTextBoxes: absent,
  },
  [DRAWING_RAW_XML_MODES.PRESERVE_ONLY]: {
    type: string,
    image,
    rawXml: string,
    rawXmlMode: literal(DRAWING_RAW_XML_MODES.PRESERVE_ONLY),
    liftedTextBoxes: absent,
  },
  [DRAWING_RAW_XML_MODES.PREVIEW_ONLY]: {
    type: string,
    image,
    rawXml: string,
    rawImageFingerprint: string,
    rawXmlMode: literal(DRAWING_RAW_XML_MODES.PREVIEW_ONLY),
    liftedTextBoxes: optional(liftedTextBoxes),
  },
};

const drawing: Validator = (value) => {
  if (!isRecord(value)) return false;
  const mode = value["rawXmlMode"];
  if (mode === undefined) return object(drawingBranches.unclassified)(value);
  const branch = Object.entries(drawingBranches).find(
    ([key]) => key !== "unclassified" && key === mode,
  )?.[1];
  return branch !== undefined && object(branch)(value);
};

const otherRunContent = kinded(runContentKinds);
const runContent: Validator = (value) =>
  isRecord(value) && value["type"] === "drawing"
    ? drawing(value)
    : otherRunContent(value);

/** Review state on a kept range marker: the model's own check of `KeptCut`. */
const keptCut = optional(isKeptCut);
const marker = {
  id: natural,
  displacedByCustomXml: boundedJson,
  copyOriginAncestors: boundedJson,
  keptCut,
} as const;
const moveRangeStart = {
  type: string,
  ...marker,
  name: string,
  colFirst: optional(natural),
  colLast: optional(natural),
  author: string,
  date: optional(string),
};
const trackedRun = {
  type: string,
  resolutionJoins: boundedJson,
  info: trackedChangeInfo,
  content: inlines,
};

const run = {
  type: string,
  formatting: optional(runProperties),
  propertyChanges: boundedJson,
  content: array(runContent),
  preservedAttributes: boundedJson,
};

const inlineContentKinds = {
  run,
  hyperlink: {
    type: string,
    rId: optional(string),
    href: optional(string),
    anchor: optional(string),
    tooltip: optional(string),
    target: optional(string),
    history: optional(boolean),
    docLocation: optional(string),
    children: inlines,
  },
  bookmarkStart: {
    type: string,
    ...marker,
    name: string,
    colFirst: optional(natural),
    colLast: optional(natural),
  },
  bookmarkEnd: { type: string, ...marker },
  simpleField: {
    type: string,
    instruction: string,
    fieldType: boundedJson,
    content: inlines,
    fldLock: optional(boolean),
    dirty: optional(boolean),
  },
  complexField: {
    type: string,
    instruction: string,
    fieldType: boundedJson,
    fieldCode: inlines,
    fieldResult: inlines,
    formatting: optional(runProperties),
    fldLock: optional(boolean),
    dirty: optional(boolean),
    formFieldDataXml: optional(string),
    numberingChangeXml: optional(string),
    fieldResultIsFallback: optional(boolean),
  },
  inlineSdt: { type: string, properties: present, content: inlines },
  commentRangeStart: {
    type: string,
    id: natural,
    displacedByCustomXml: boundedJson,
    keptCut,
  },
  commentRangeEnd: {
    type: string,
    id: natural,
    displacedByCustomXml: boundedJson,
    keptCut,
  },
  commentReference: { type: string, id: natural },
  insertion: trackedRun,
  deletion: trackedRun,
  moveFrom: trackedRun,
  moveTo: trackedRun,
  moveFromRangeStart: moveRangeStart,
  moveFromRangeEnd: { type: string, ...marker },
  moveToRangeStart: moveRangeStart,
  moveToRangeEnd: { type: string, ...marker },
  inlineWrapper: {
    type: string,
    kind: literal("bidi", "smartTag", "customXml"),
    control: boundedJson,
    direction: optional(literal("ltr", "rtl")),
    element: optional(string),
    uri: optional(string),
    propertiesXml: optional(string),
    content: inlines,
  },
  mathEquation: {
    type: string,
    display: literal("inline", "block"),
    ommlXml: string,
    plainText: optional(string),
  },
  preservedInline: {
    type: string,
    xml: string,
    text: string,
    foldedListNumber: boundedJson,
  },
} satisfies Kinds<ParagraphContent>;

/** One paragraph content record, its nested content checked as well. */
export const inlineContent: Validator = kinded(inlineContentKinds);

const paragraphFields = {
  type: literal("paragraph"),
  paraId: optional(blockId),
  textId: optional(blockId),
  formatting: optional(paragraphProperties),
  propertyChanges: optional(array(paragraphPropertyChange)),
  markPropertyChange: optional(paragraphMarkPropertyChange),
  pPrMark: optional(paragraphMarkChange),
  reviewCarrier: boundedJson,
  content: inlines,
  listRendering: boundedJson,
  instructionContinues: optional(boolean),
  renderedPageBreakBefore: optional(boolean),
  sectionProperties: boundedJson,
  preservedAttributes: boundedJson,
} satisfies RecordFields<Paragraph>;

/** A paragraph record carrying a well-formed identity. */
export const paragraph: Validator = object({
  ...paragraphFields,
  paraId: blockId,
});

/** A paragraph record whose identity, when it has one, is well formed. */
export const paragraphRecord: Validator = object(paragraphFields);

/** The fields a split gives its new paragraph, or a join retires. */
export const splitParagraphFields: Validator = object(
  Object.fromEntries(
    Object.entries(paragraphFields).filter(
      ([key]) =>
        key !== "type" &&
        key !== "paraId" &&
        key !== "content" &&
        key !== "sectionProperties" &&
        key !== "pPrMark",
    ),
  ),
);

/** A paragraph's review fields: its properties, their changes and its mark. */
export const paragraphReviewFields: Validator = object({
  formatting: optional(paragraphProperties),
  propertyChanges: optional(array(paragraphPropertyChange)),
  markPropertyChange: optional(paragraphMarkPropertyChange),
  pPrMark: optional(paragraphMarkChange),
});

/** A property element's verbatim capture, in the form the reader captures. */
const capturedXml =
  (expected: TableCapture): Check<string> =>
  (value): value is string =>
    typeof value === "string" &&
    isCapturedElementForm({ xml: value, expected });

const tableMeasurement = object({
  value: number,
  type: literal("auto", "dxa", "nil", "pct") satisfies Check<TableWidthType>,
} satisfies ModelFields<TableMeasurement>);

const tableBorderFields = {
  top: optional(borderSpec),
  bottom: optional(borderSpec),
  left: optional(borderSpec),
  right: optional(borderSpec),
  insideH: optional(borderSpec),
  insideV: optional(borderSpec),
} satisfies ModelFields<TableBorders>;

const cellMargins = object({
  top: optional(tableMeasurement),
  bottom: optional(tableMeasurement),
  left: optional(tableMeasurement),
  right: optional(tableMeasurement),
} satisfies ModelFields<CellMargins>);

const conditionalFormat = object({
  firstRow: optional(boolean),
  lastRow: optional(boolean),
  firstColumn: optional(boolean),
  lastColumn: optional(boolean),
  oddHBand: optional(boolean),
  evenHBand: optional(boolean),
  oddVBand: optional(boolean),
  evenVBand: optional(boolean),
  nwCell: optional(boolean),
  neCell: optional(boolean),
  swCell: optional(boolean),
  seCell: optional(boolean),
} satisfies ModelFields<ConditionalFormatStyle>);

const tableAnchor = literal("margin", "page", "text");
const floatingTable = object({
  horzAnchor: optional(tableAnchor),
  vertAnchor: optional(tableAnchor),
  tblpX: optional(number),
  tblpXSpec: optional(literal("left", "center", "right", "inside", "outside")),
  tblpY: optional(number),
  tblpYSpec: optional(
    literal("top", "center", "bottom", "inside", "outside", "inline"),
  ),
  topFromText: optional(number),
  bottomFromText: optional(number),
  leftFromText: optional(number),
  rightFromText: optional(number),
} satisfies ModelFields<FloatingTableProperties>);

const gridColumn = oneOf(
  object({
    kind: literal(GRID_COLUMN_KINDS.STATED),
    width: number,
  }),
  object({ kind: literal(GRID_COLUMN_KINDS.UNSTATED) }),
) satisfies Check<GridColumn>;

const tableGeometryChange: Check<
  NonNullable<TableGridChange["geometryChange"]>
> = isTableGeometryChange;

/** A grid change, its snapshot columns and geometry history checked whole. */
const tableGridChange = object({
  id: isRevisionId,
  columns: readonlyArray(gridColumn),
  geometryChange: optional(tableGeometryChange),
} satisfies ModelFields<TableGridChange>);

const tableAlignment = literal(...TABLE_ALIGNMENTS);

/** Table properties, each field checked to its leaves. */
const tableFormattingFields = {
  width: optional(tableMeasurement),
  justification: optional(tableAlignment),
  cellSpacing: optional(tableMeasurement),
  indent: optional(tableMeasurement),
  borders: optional(object(tableBorderFields)),
  cellMargins: optional(cellMargins),
  layout: optional(literal("fixed", "autofit")),
  styleId: optional(string),
  look: optional(
    object({
      val: optional(string),
      firstColumn: optional(boolean),
      firstRow: optional(boolean),
      lastColumn: optional(boolean),
      lastRow: optional(boolean),
      noHBand: optional(boolean),
      noVBand: optional(boolean),
    } satisfies ModelFields<TableLook>),
  ),
  shading: optional(shading),
  overlap: optional(literal("never", "overlap")),
  floating: optional(floatingTable),
  bidi: optional(boolean),
  caption: optional(string),
  description: optional(string),
  rowBandSize: optional(integer),
  columnBandSize: optional(integer),
  preserved: optional(preservedMarkup),
  gridSourceXml: optional(capturedXml("tblGrid")),
  gridChange: optional(tableGridChange),
  sourceXml: optional(capturedXml("tblPr")),
} satisfies ModelFields<TableFormatting>;
const tableFormatting = object(tableFormattingFields);
/** The table properties a `setTableProps` patch may set. */
export const tablePropertyEditFields = {
  width: tableFormattingFields.width,
  justification: tableFormattingFields.justification,
  cellSpacing: tableFormattingFields.cellSpacing,
  indent: tableFormattingFields.indent,
  borders: tableFormattingFields.borders,
  cellMargins: tableFormattingFields.cellMargins,
  layout: tableFormattingFields.layout,
  styleId: tableFormattingFields.styleId,
  look: tableFormattingFields.look,
  shading: tableFormattingFields.shading,
  overlap: tableFormattingFields.overlap,
  floating: tableFormattingFields.floating,
  bidi: tableFormattingFields.bidi,
  caption: tableFormattingFields.caption,
  description: tableFormattingFields.description,
  rowBandSize: tableFormattingFields.rowBandSize,
  columnBandSize: tableFormattingFields.columnBandSize,
} satisfies ModelFields<
  Pick<TableFormatting, TablePropertyEditFields["table"]>
>;

/** A row's table property exceptions: the table properties a row may override. */
const tablePropertyExceptions = object({
  width: tableFormattingFields.width,
  justification: tableFormattingFields.justification,
  cellSpacing: tableFormattingFields.cellSpacing,
  indent: tableFormattingFields.indent,
  borders: tableFormattingFields.borders,
  shading: tableFormattingFields.shading,
  layout: tableFormattingFields.layout,
  cellMargins: tableFormattingFields.cellMargins,
  look: tableFormattingFields.look,
  preserved: tableFormattingFields.preserved,
  sourceXml: optional(capturedXml("tblPrEx")),
} satisfies ModelFields<TablePropertyExceptionFormatting>);

/** Table cell properties, each field checked to its leaves. */
const tableCellFormattingFields = {
  width: optional(tableMeasurement),
  borders: optional(
    object({
      ...tableBorderFields,
      topLeftToBottomRight: optional(borderSpec),
      topRightToBottomLeft: optional(borderSpec),
    } satisfies ModelFields<TableCellBorders>),
  ),
  margins: optional(cellMargins),
  shading: optional(shading),
  verticalAlign: optional(literal("top", "center", "bottom")),
  textDirection: optional(literal(...TEXT_DIRECTIONS)),
  gridSpan: optional(natural),
  vMerge: optional(literal("restart", "continue")),
  fitText: optional(boolean),
  noWrap: optional(boolean),
  hideMark: optional(boolean),
  conditionalFormat: optional(conditionalFormat),
  preserved: optional(preservedMarkup),
  preservedAttributes: optional(preservedAttributes),
  sourceXml: optional(capturedXml("tcPr")),
} satisfies ModelFields<TableCellFormatting>;
const tableCellFormatting = object(tableCellFormattingFields);
/** The cell properties a `setCellProps` patch may set. */
export const cellPropertyEditFields = {
  width: tableCellFormattingFields.width,
  borders: tableCellFormattingFields.borders,
  margins: tableCellFormattingFields.margins,
  shading: tableCellFormattingFields.shading,
  verticalAlign: tableCellFormattingFields.verticalAlign,
  textDirection: tableCellFormattingFields.textDirection,
  fitText: tableCellFormattingFields.fitText,
  noWrap: tableCellFormattingFields.noWrap,
  hideMark: tableCellFormattingFields.hideMark,
  conditionalFormat: tableCellFormattingFields.conditionalFormat,
} satisfies ModelFields<
  Pick<TableCellFormatting, TablePropertyEditFields["cell"]>
>;

/** Table row properties, each field checked to its leaves. */
const tableRowFormattingFields = {
  gridBefore: optional(natural),
  widthBefore: optional(tableMeasurement),
  gridAfter: optional(natural),
  widthAfter: optional(tableMeasurement),
  height: optional(tableMeasurement),
  heightRule: optional(literal("auto", "atLeast", "exact")),
  header: optional(boolean),
  cantSplit: optional(boolean),
  justification: optional(tableAlignment),
  hidden: optional(boolean),
  conditionalFormat: optional(conditionalFormat),
  preserved: optional(preservedMarkup),
  preservedAttributes: optional(preservedAttributes),
  sourceXml: optional(capturedXml("trPr")),
} satisfies ModelFields<TableRowFormatting>;
const tableRowFormatting = object(tableRowFormattingFields);
/** The row properties a `setRowProps` patch may set. */
export const rowPropertyEditFields = {
  widthBefore: tableRowFormattingFields.widthBefore,
  widthAfter: tableRowFormattingFields.widthAfter,
  height: tableRowFormattingFields.height,
  heightRule: tableRowFormattingFields.heightRule,
  header: tableRowFormattingFields.header,
  cantSplit: tableRowFormattingFields.cantSplit,
  justification: tableRowFormattingFields.justification,
  hidden: tableRowFormattingFields.hidden,
  conditionalFormat: tableRowFormattingFields.conditionalFormat,
} satisfies ModelFields<
  Pick<TableRowFormatting, TablePropertyEditFields["row"]>
>;

const tableCustomXmlWrapper: Validator = object({
  id: natural,
  openingXml: string,
  closingXml: string,
} satisfies RecordFields<TableCustomXmlWrapper>);

/** Control properties stay bounded JSON; each entry is still one record. */
const contentControlList: Validator = optional(array(isRecord));

const carrierStack: Validator = optional(
  array(
    kinded({
      customXml: { type: literal("customXml"), wrapper: tableCustomXmlWrapper },
      sdt: { type: literal("sdt"), properties: isRecord },
    } satisfies Kinds<TableContentCarrier>),
  ),
);

const tableRowStructuralChange = object({
  type: literal("tableRowInsertion", "tableRowDeletion"),
  info: trackedChangeInfo,
} satisfies ModelFields<TableRowStructuralChange>);

const tableCellStructuralChange = oneOf(
  object({
    type: literal("tableCellInsertion", "tableCellDeletion"),
    info: trackedChangeInfo,
  }),
  object({
    type: literal("tableCellMerge"),
    info: trackedChangeInfo,
    verticalMerge: optional(literal("continue", "rest")),
    verticalMergeOriginal: optional(literal("continue", "rest")),
  }),
) satisfies Check<TableCellStructuralChange>;

// Rejecting a property revision writes its snapshot back as the live
// formatting, so each snapshot is checked as the formatting it would become.
const tablePropertyChange = object({
  type: literal("tablePropertyChange"),
  info: propertyChangeInfo,
  previousFormatting: optional(tableFormatting),
  currentFormatting: optional(tableFormatting),
} satisfies ModelFields<TablePropertyChange>);

const tablePropertyExceptionChange = object({
  type: literal("tablePropertyExceptionChange"),
  info: propertyChangeInfo,
  previousFormatting: optional(tablePropertyExceptions),
  currentFormatting: optional(tablePropertyExceptions),
} satisfies ModelFields<TablePropertyExceptionChange>);

const tableRowPropertyChange = object({
  type: literal("tableRowPropertyChange"),
  info: propertyChangeInfo,
  previousFormatting: optional(tableRowFormatting),
  currentFormatting: optional(tableRowFormatting),
} satisfies ModelFields<TableRowPropertyChange>);

const tableCellPropertyChange = object({
  type: literal("tableCellPropertyChange"),
  info: propertyChangeInfo,
  previousFormatting: optional(tableCellFormatting),
  currentFormatting: optional(tableCellFormatting),
  previousStructuralChange: optional(tableCellStructuralChange),
} satisfies ModelFields<TableCellPropertyChange>);

// A table child also carries the transparent wrappers around its position.
const tablePreservedShape = object({
  children: optional(
    array(
      object({
        index: natural,
        xml: string,
        sourceOrder: optional(natural),
        contentControls: contentControlList,
        carrierStack,
      } satisfies RecordFields<
        NonNullable<TablePreservedMarkup["children"]>[number]
      >),
    ),
  ),
} satisfies RecordFields<TablePreservedMarkup>);
const tablePreserved: Validator = (value) =>
  tablePreservedShape(value) &&
  isRecord(value) &&
  validPreservedChildren(value);

const positionedBookmarks = optional(
  array(
    object({
      index: natural,
      sourceOrder: optional(natural),
      marker: kinded({
        bookmarkStart: inlineContentKinds.bookmarkStart,
        bookmarkEnd: inlineContentKinds.bookmarkEnd,
      }),
      contentControls: contentControlList,
      carrierStack,
    } satisfies RecordFields<NonNullable<TableRow["bookmarks"]>[number]>),
  ),
);

const tableCellFields = {
  type: literal("tableCell"),
  id: optional(string),
  formatting: optional(tableCellFormatting),
  propertyChanges: optional(array(tableCellPropertyChange)),
  structuralChange: optional(tableCellStructuralChange),
  content: blocks,
  contentControls: contentControlList,
  carrierStack,
} satisfies RecordFields<TableCell>;

const tableRowFields = {
  type: literal("tableRow"),
  formatting: optional(tableRowFormatting),
  tablePropertyExceptions: optional(tablePropertyExceptions),
  propertyChanges: optional(array(tableRowPropertyChange)),
  tablePropertyExceptionChanges: optional(array(tablePropertyExceptionChange)),
  structuralChange: optional(tableRowStructuralChange),
  cells: array(object(tableCellFields)),
  preserved: optional(tablePreserved),
  preservedAttributes: optional(preservedAttributes),
  bookmarks: positionedBookmarks,
  moveRangeMarkers: optional(
    array(
      object({
        index: natural,
        sourceOrder: optional(natural),
        marker: kinded({
          moveFromRangeStart: inlineContentKinds.moveFromRangeStart,
          moveFromRangeEnd: inlineContentKinds.moveFromRangeEnd,
          moveToRangeStart: inlineContentKinds.moveToRangeStart,
          moveToRangeEnd: inlineContentKinds.moveToRangeEnd,
        }),
        contentControls: contentControlList,
        carrierStack,
      } satisfies RecordFields<
        NonNullable<TableRow["moveRangeMarkers"]>[number]
      >),
    ),
  ),
  contentControls: contentControlList,
  carrierStack,
} satisfies RecordFields<TableRow>;

export const tableRow: Validator = object(tableRowFields);

const tableFields = {
  type: string,
  formatting: optional(tableFormatting),
  propertyChanges: optional(array(tablePropertyChange)),
  columnWidths: optional(array(number)),
  omittedColumnWidthIndices: optional(array(natural)),
  unmeasuredColumnCount: optional(
    (value) =>
      typeof value === "number" &&
      declaredUnmeasuredColumnCount(value) !== undefined,
  ),
  rows: array(tableRow),
  preserved: optional(tablePreserved),
  bookmarks: positionedBookmarks,
  carrierStack,
} satisfies RecordFields<Table>;

const blockContentKinds = {
  paragraph: paragraphFields,
  table: tableFields,
  blockSdt: { type: string, properties: present, content: blocks },
  blockCustomXml: {
    type: string,
    openingXml: string,
    closingXml: string,
    content: blocks,
    insertion: optional(object({ info: trackedChangeInfo })),
    deletion: optional(object({ info: trackedChangeInfo })),
  },
  preservedBlock: { type: string, xml: string, readerText: optional(string) },
  bookmarkStart: inlineContentKinds.bookmarkStart,
  bookmarkEnd: inlineContentKinds.bookmarkEnd,
  commentRangeStart: inlineContentKinds.commentRangeStart,
  commentRangeEnd: inlineContentKinds.commentRangeEnd,
  moveFromRangeStart: moveRangeStart,
  moveFromRangeEnd: inlineContentKinds.moveFromRangeEnd,
  moveToRangeStart: moveRangeStart,
  moveToRangeEnd: inlineContentKinds.moveToRangeEnd,
} satisfies Kinds<BlockContent>;

/** One block record, its nested blocks and paragraphs checked as well. */
export const blockContent: Validator = kinded(blockContentKinds);
export const table: Validator = kinded({ table: tableFields });

export const sectionPropertyFields = {
  pageWidth: number,
  pageHeight: number,
  orientation: boundedJson,
  marginTop: number,
  marginBottom: number,
  marginLeft: number,
  marginRight: number,
  headerDistance: number,
  footerDistance: number,
  gutter: number,
  columnCount: number,
  columnSpace: number,
  equalWidth: boolean,
  separator: boolean,
  columns: boundedJson,
  sectionStart: boundedJson,
  verticalAlign: boundedJson,
  textDirection: boundedJson,
  bidi: boolean,
  headerReferences: boundedJson,
  footerReferences: boundedJson,
  titlePg: boolean,
  evenAndOddHeaders: boolean,
  lineNumbers: boundedJson,
  pageNumbering: boundedJson,
  pageBorders: boundedJson,
  background: boundedJson,
  footnotePr: boundedJson,
  footnoteColumns: boundedJson,
  endnotePr: boundedJson,
  docGrid: boundedJson,
  paperSrcFirst: boundedJson,
  paperSrcOther: boundedJson,
  formProtection: boundedJson,
  noEndnote: boundedJson,
  rtlGutter: boundedJson,
  printerSettingsRelationshipId: optional(string),
  propertyChanges: boundedJson,
  preserved: boundedJson,
  preservedAttributes: boundedJson,
} satisfies RecordFields<SectionProperties>;

export const sectionProperties: Validator = properties(sectionPropertyFields);

const headerFooterType = literal("default", "first", "even");

export const headerFooter: Validator = object({
  type: literal("header", "footer"),
  hdrFtrType: headerFooterType,
  content: blocks,
  watermark: boundedJson,
  rawWatermarkXml: optional(string),
  verbatimXml: optional(string),
  verbatimFingerprint: optional(string),
  watermarkBlockIndex: optional(natural),
} satisfies RecordFields<HeaderFooter>);

const noteType = optional(
  literal("normal", "separator", "continuationSeparator", "continuationNotice"),
);
export const note: Validator = kinded({
  footnote: {
    type: string,
    id: integer,
    noteType,
    content: blocks,
  } satisfies RecordFields<Footnote>,
  endnote: {
    type: string,
    id: integer,
    noteType,
    content: blocks,
  } satisfies RecordFields<Endnote>,
});

/** Map entries as an operation carries them: `[key, value]` pairs. */
export const mapEntries = (key: Validator, value: Validator): Validator =>
  array(
    (entry) =>
      Array.isArray(entry) &&
      entry.length === 2 &&
      key(entry[0]) &&
      value(entry[1]),
  );

const sectionMapState = (value: unknown): boolean =>
  isRecord(value) &&
  (object({ type: literal("omitted", "undefined") })(value) ||
    object({
      type: literal("entries"),
      value: mapEntries(headerFooterType, headerFooter),
    })(value));

export const sectionViewEntry: Validator = object({
  properties: sectionProperties,
  headers: sectionMapState,
  footers: sectionMapState,
} satisfies RecordFields<SectionViewEntry>);

export const sectionViewChange: Validator = object({
  expected: array(sectionViewEntry),
  restore: array(sectionViewEntry),
});

/** A tagged presence: omitted, own undefined, or a value. */
export const presence = (tag: string, value: Validator): Validator =>
  literalOr(object({ type: literal(tag), value }));
const literalOr =
  (valued: Validator): Validator =>
  (value) =>
    object({ type: literal("omitted", "undefined") })(value) || valued(value);

export const sectionViewState: Validator = literalOr(
  object({ type: literal("sections"), value: array(sectionViewEntry) }),
);

const listLevel = object({
  ilvl: integer,
  tplc: optional(string),
  tentative: optional(boolean),
  start: optional(integer),
  numFmt: literal(...NUMBER_FORMATS),
  numFmtFormat: optional(string),
  lvlText: string,
  lvlTextNull: optional(boolean),
  lvlJc: optional(literal(...PARAGRAPH_ALIGNMENTS)),
  suffix: optional(
    literal("tab", "space", "nothing") satisfies Check<LevelSuffix>,
  ),
  pStyle: optional(string),
  lvlPicBulletId: optional(numericId),
  pPr: optional(paragraphProperties),
  rPr: optional(runProperties),
  lvlRestart: optional(integer),
  isLgl: optional(boolean),
  legacy: optional(
    object({
      legacy: optional(boolean),
      legacySpace: optional(number),
      legacyIndent: optional(number),
    } satisfies ModelFields<LevelLegacy>),
  ),
  preserved: optional(preservedMarkup),
  preservedAttributes: optional(preservedAttributes),
} satisfies ModelFields<ListLevel>);

export const numberingInstance = object({
  numId: numericId,
  abstractNumId: numericId,
  levelOverrides: optional(
    array(
      object({
        ilvl: integer,
        startOverride: optional(integer),
        lvl: optional(listLevel),
        preserved: optional(preservedMarkup),
        preservedAttributes: optional(preservedAttributes),
      } satisfies ModelFields<LevelOverride>),
    ),
  ),
  preserved: optional(preservedMarkup),
  preservedAttributes: optional(preservedAttributes),
} satisfies ModelFields<NumberingInstance>);

const schemeColorSlot = literal(...SCHEME_COLOR_SLOTS);

const clrSchemeMapping = object({
  bg1: optional(schemeColorSlot),
  t1: optional(schemeColorSlot),
  bg2: optional(schemeColorSlot),
  t2: optional(schemeColorSlot),
  accent1: optional(schemeColorSlot),
  accent2: optional(schemeColorSlot),
  accent3: optional(schemeColorSlot),
  accent4: optional(schemeColorSlot),
  accent5: optional(schemeColorSlot),
  accent6: optional(schemeColorSlot),
  hyperlink: optional(schemeColorSlot),
  followedHyperlink: optional(schemeColorSlot),
} satisfies ModelFields<ClrSchemeMapping>);

export const abstractNumbering = object({
  abstractNumId: numericId,
  nsid: optional(string),
  multiLevelType: optional(
    literal("hybridMultilevel", "multilevel", "singleLevel"),
  ),
  tmpl: optional(string),
  numStyleLink: optional(string),
  styleLink: optional(string),
  levels: array(listLevel),
  name: optional(string),
  preserved: optional(preservedMarkup),
  preservedAttributes: optional(preservedAttributes),
} satisfies ModelFields<AbstractNumbering>);

export const numberingDefinitions = object({
  abstractNums: array(abstractNumbering),
  nums: array(numberingInstance),
  preserved: optional(preservedMarkup),
  preservedAttributes: optional(preservedAttributes),
  danglingNumIds: optional(array(numericId)),
} satisfies ModelFields<NumberingDefinitions>);

export const styleDefinitions: Validator = object({
  docDefaults: boundedJson,
  latentStyles: boundedJson,
  styles: array(isRecord),
} satisfies RecordFields<StyleDefinitions>);

export const relationship: Validator = object({
  id: nonemptyString,
  type: string,
  target: string,
  targetMode: optional(literal("External", "Internal")),
} satisfies RecordFields<Relationship>);

const packageBytes: Validator = array(
  (byte) =>
    typeof byte === "number" &&
    Number.isInteger(byte) &&
    byte >= 0 &&
    byte <= 255,
);

export const packageResourceMedia: Validator = object({
  path: nonemptyString,
  filename: optional(string),
  mimeType: string,
  base64: optional(string),
  dataUrl: optional(string),
  data: packageBytes,
} satisfies RecordFields<PackageResourceMedia>);

export const packageResourceCopiedPart: Validator = object({
  path: nonemptyString,
  contentType: nonemptyString,
  data: packageBytes,
} satisfies RecordFields<PackageResourceCopiedPart>);

export const documentSettings: Validator = object({
  enforcedReview: optional(literal("trackedChanges")),
  documentProtection: optional(
    object({
      edit: optional(
        literal("none", "readOnly", "comments", "trackedChanges", "forms"),
      ),
      enforcement: optional(boolean),
    } satisfies RecordFields<
      NonNullable<DocumentSettings["documentProtection"]>
    >),
  ),
  docVars: optional(
    (value) => isRecord(value) && Object.values(value).every(string),
  ),
  compatibilityMode: boundedJson,
  overrideTableStyleFontSizeAndJustification: optional(boolean),
  noColumnBalance: optional(boolean),
  defaultTabStop: number,
  evenAndOddHeaders: optional(boolean),
  mirrorMargins: optional(boolean),
  gutterAtTop: optional(boolean),
  adjustLineHeightInTable: optional(boolean),
  doNotUseIndentAsNumberingTabStop: optional(boolean),
  doNotUseHTMLParagraphAutoSpacing: optional(boolean),
  updateFields: optional(boolean),
  themeFontLang: boundedJson,
  autoHyphenation: optional(boolean),
  doNotHyphenateCaps: optional(boolean),
  consecutiveHyphenLimit: optional(number),
  hyphenationZoneTwips: optional(number),
  lineBreakRules: boundedJson,
  clrSchemeMapping: optional(clrSchemeMapping),
  splitPageBreakAndParagraphMark: optional(boolean),
  endnotePr: boundedJson,
} satisfies RecordFields<NonNullable<StoryParts["settings"]>>);

const commentFields = {
  id: natural,
  anchorKind: optional(literal("point", "range")),
  author: string,
  initials: optional(string),
  date: optional(string),
  // A loaded comment's paragraphs may carry no identity of their own.
  content: array(paragraphRecord),
  annotationReferenceFormatting: optional(runProperties),
  parentId: optional(natural),
  done: optional(boolean),
  suggestionId: optional(string),
  preserved: boundedJson,
} satisfies RecordFields<Comment>;

/** A comment record as it stands in the comment list. */
export const comment: Validator = object(commentFields);

/**
 * A comment as a creation or a content edit carries it: every paragraph has
 * its own identity, and the thread a reply joins belongs to the anchor.
 */
export const newComment: Validator = object({
  ...Object.fromEntries(
    Object.entries(commentFields).filter(([key]) => key !== "parentId"),
  ),
  content: array(paragraph),
});

/**
 * A comment a paste carries: a whole record of its thread, every paragraph
 * with its own identity.
 */
export const carriedComment: Validator = object({
  ...commentFields,
  content: array(paragraph),
});

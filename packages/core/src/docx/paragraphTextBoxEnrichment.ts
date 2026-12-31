import { DRAWING_RAW_XML_MODES } from "@stll/docx-core/model";

import type {
  DrawingContent,
  Image,
  ImagePosition,
  LiftedGroupTextBox,
  MediaFile,
  Paragraph,
  RelationshipMap,
  Run,
  Shape,
  ShapeContent,
  ShapeTextBody,
  Theme,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { CSS_COLOR_NAMES } from "../utils/cssColorNames";
import { pixelsToEmu } from "../utils/units";
import {
  groupTextBoxText,
  groupTextContentFingerprint,
} from "./drawingGroupChildren";
import type { GroupTextBoxFrame } from "./drawingGroupChildren";
import { groupPreviewTextBoxes } from "./groupDrawingParser";
import { type LiftableContent, liftableWithin } from "./liftableContent";
import type { NumberingMap } from "./numberingParser";
import { parseParagraph } from "./paragraphParser";
import type { ParseContext } from "./parseContext";
import type { PreviewLedger } from "./previewBudget";
import { consolidateParagraphContent } from "./runConsolidator";
import {
  captureShapeAlternateContent,
  refingerprintShapeAlternateContent,
} from "./shapeAlternateContent";
import type { StyleMap } from "./styleParser";
import { parseTextBoxContent } from "./textBoxContentParser";
import {
  getTextBoxContentElement,
  parseTextBox,
  parseTextBoxFromShape,
  textBoxSources,
} from "./textBoxParser";
import type { TableParserFn } from "./textBoxParser";
import {
  captureVerbatimXml,
  inheritedNamespaceDeclarations,
} from "./verbatimCapture";
import { hasOtherVmlDrawing, vmlTextBoxParts } from "./vmlImageParser";
import {
  cloneWithXmlnsDeclarations,
  findChildByLocalName,
  findChildrenByLocalName,
  findDeep,
  getAttribute,
  getLocalName,
  type XmlElement,
} from "./xmlParser";

const VML_HORIZONTAL_RELATIVES = new Set<
  ImagePosition["horizontal"]["relativeTo"]
>([
  "character",
  "column",
  "insideMargin",
  "leftMargin",
  "margin",
  "outsideMargin",
  "page",
  "rightMargin",
]);
const VML_VERTICAL_RELATIVES = new Set<ImagePosition["vertical"]["relativeTo"]>(
  [
    "insideMargin",
    "line",
    "margin",
    "outsideMargin",
    "page",
    "paragraph",
    "topMargin",
    "bottomMargin",
  ],
);
const VML_TEXTBOX_INSET_DEFAULTS = [
  "0.1in",
  "0.05in",
  "0.1in",
  "0.05in",
] as const;
const MAX_VML_TEXTBOX_INSET_TOKEN_CHARACTERS = 64;
const MAX_VML_STYLE_CHARACTERS = 16_384;

const parseVmlStyle = (value: string | null): Record<string, string> => {
  const declarations: Record<string, string> = {};
  if (!value || value.length > MAX_VML_STYLE_CHARACTERS) {
    return declarations;
  }
  for (const declaration of value.split(";")) {
    const separator = declaration.indexOf(":");
    if (separator < 0) {
      continue;
    }
    const key = declaration.slice(0, separator).trim().toLowerCase();
    if (key) {
      declarations[key] = declaration.slice(separator + 1).trim();
    }
  }
  return declarations;
};

const vmlLengthToPixels = (value: string | undefined): number | undefined => {
  const match =
    /^(?<amount>-?(?:\d+(?:\.\d+)?|\.\d+))\s*(?<unit>pt|in|px|cm|mm|pc)?$/iu.exec(
      value?.trim() ?? "",
    );
  const amount = Number.parseFloat(match?.groups?.["amount"] ?? "");
  if (!Number.isFinite(amount)) {
    return undefined;
  }
  switch (match?.groups?.["unit"]?.toLowerCase()) {
    case "pt":
      return (amount / 72) * 96;
    case "in":
      return amount * 96;
    case "cm":
      return (amount / 2.54) * 96;
    case "mm":
      return (amount / 25.4) * 96;
    case "pc":
      return amount * 16;
    case "px":
    case undefined:
      return amount;
    default:
      return undefined;
  }
};

const horizontalRelativeTo = (
  value: string | undefined,
): ImagePosition["horizontal"]["relativeTo"] => {
  for (const relative of VML_HORIZONTAL_RELATIVES) {
    if (relative.toLowerCase() === value?.toLowerCase()) {
      return relative;
    }
  }
  return "character";
};

const verticalRelativeTo = (
  value: string | undefined,
): ImagePosition["vertical"]["relativeTo"] => {
  for (const relative of VML_VERTICAL_RELATIVES) {
    if (relative.toLowerCase() === value?.toLowerCase()) {
      return relative;
    }
  }
  return "paragraph";
};

const parseVmlInsetFields = (
  rawInset: string,
): Array<string | undefined> | undefined => {
  const fields: Array<string | undefined> = [];
  let offset = 0;
  let segmentHasField = false;

  while (offset <= rawInset.length) {
    while (/\s/u.test(rawInset.charAt(offset))) {
      offset += 1;
    }
    if (offset >= rawInset.length) {
      if (!segmentHasField) {
        fields.push(undefined);
      }
      return fields.length <= VML_TEXTBOX_INSET_DEFAULTS.length
        ? fields
        : undefined;
    }
    if (rawInset.charAt(offset) === ",") {
      if (!segmentHasField) {
        fields.push(undefined);
      }
      if (fields.length > VML_TEXTBOX_INSET_DEFAULTS.length) {
        return undefined;
      }
      segmentHasField = false;
      offset += 1;
      continue;
    }

    const tokenStart = offset;
    while (
      offset < rawInset.length &&
      !/[,\s]/u.test(rawInset.charAt(offset))
    ) {
      offset += 1;
      if (offset - tokenStart > MAX_VML_TEXTBOX_INSET_TOKEN_CHARACTERS) {
        return undefined;
      }
    }
    fields.push(rawInset.slice(tokenStart, offset));
    if (fields.length > VML_TEXTBOX_INSET_DEFAULTS.length) {
      return undefined;
    }
    segmentHasField = true;
  }

  return undefined;
};

const parseVmlInsets = (
  textBoxEl: XmlElement,
): { left: number; top: number; right: number; bottom: number } | undefined => {
  const rawInset = getAttribute(textBoxEl, null, "inset") ?? "";
  const fields = parseVmlInsetFields(rawInset);
  if (!fields) {
    return undefined;
  }
  const [left, top, right, bottom] = VML_TEXTBOX_INSET_DEFAULTS.map(
    (fallback, index) => vmlLengthToPixels(fields.at(index) ?? fallback),
  );
  if (
    left === undefined ||
    top === undefined ||
    right === undefined ||
    bottom === undefined
  ) {
    return undefined;
  }
  return {
    left: pixelsToEmu(left),
    top: pixelsToEmu(top),
    right: pixelsToEmu(right),
    bottom: pixelsToEmu(bottom),
  };
};

const VML_OFF = new Set(["0", "f", "false"]);
/** What VML draws where neither a shape nor its type states otherwise. */
const VML_PAINTS = {
  fill: { on: "filled", color: "fillcolor", initial: "FFFFFF" },
  stroke: { on: "stroked", color: "strokecolor", initial: "000000" },
} as const;
/** What a `v:fill` or `v:stroke` may state beside one plain colour. */
const PLAIN_VML_PAINT =
  /^(?:(?:on|endcap|color2|o:detectmouseclick)=|(?:type|dashstyle)=solid$|joinstyle=miter$|opacity=1$)/u;

/** `#rrggbb`, `#rgb` or a name, each with or without a `[palette index]`. */
const vmlColorToRgb = (value: string): string | undefined => {
  const name = value
    .replace(/\[[^\]]*\]\s*$/u, "")
    .trim()
    .toLowerCase();
  const hex =
    CSS_COLOR_NAMES.get(name === "window" ? "white" : name) ??
    /^#?([0-9a-f]{6}|[0-9a-f]{3})$/u.exec(name)?.at(1);
  const digits = hex?.length === 3 ? hex.replaceAll(/./gu, "$&$&") : hex;
  return digits?.toUpperCase();
};

/** The first of a shape and the type it names to state `name`. */
const statedVml = (owners: readonly XmlElement[], name: string) =>
  owners
    .map((owner) => getAttribute(owner, null, name))
    .find((value) => value !== null);

/** One colour, `none`, or undefined for a paint the model does not hold. */
const parseVmlPaint = (
  owners: readonly XmlElement[],
  kind: keyof typeof VML_PAINTS,
): "none" | { rgb: string } | undefined => {
  const { on, color, initial } = VML_PAINTS[kind];
  const children = owners.flatMap(
    (owner) => findChildByLocalName(owner, kind) ?? [],
  );
  const off = new Set(
    [statedVml(owners, on), statedVml(children, "on")]
      .filter((value) => value !== undefined)
      .map((value) => VML_OFF.has(value.trim().toLowerCase())),
  );
  if (off.has(true)) return off.has(false) ? undefined : "none";
  const isPlain = children.every((child) =>
    Object.entries(child.attributes ?? {}).every((attribute) =>
      PLAIN_VML_PAINT.test(attribute.join("=")),
    ),
  );
  const rgb = vmlColorToRgb(statedVml(owners, color) ?? initial);
  return isPlain && rgb !== undefined ? { rgb } : undefined;
};

/** The line, `none`, or undefined for one the model does not hold. */
const parseVmlOutline = (
  owners: readonly XmlElement[],
): "none" | NonNullable<Shape["outline"]> | undefined => {
  const color = parseVmlPaint(owners, "stroke");
  if (color === undefined || color === "none") return color;
  const width = vmlLengthToPixels(statedVml(owners, "strokeweight") ?? "1px");
  return width === undefined || width < 0
    ? undefined
    : { color, width: pixelsToEmu(width), join: "miter" };
};

const parseVmlTextAnchor = (
  value: string | undefined,
): ShapeTextBody["anchor"] | undefined => {
  switch (value?.toLowerCase()) {
    case "top":
      return "top";
    case "middle":
      return "middle";
    case "bottom":
      return "bottom";
    default:
      return undefined;
  }
};

/** `relativeHeight` of a drawing behind the text, less its negative `z-index`. */
const VML_BEHIND_TEXT_HEIGHT = 503_316_480;

/** `relativeHeight` is an unsigned 32-bit number. */
const MAX_RELATIVE_HEIGHT = 0xff_ff_ff_ff;

/** The anchor height a `z-index` stands for, on the side of the text it is on. */
const vmlRelativeHeight = (zIndex: number): number => {
  const height = zIndex < 0 ? zIndex + VML_BEHIND_TEXT_HEIGHT : zIndex;
  return Math.min(Math.max(0, height), MAX_RELATIVE_HEIGHT);
};

const vmlWrapType = (
  positioned: boolean,
  zIndex: number,
): NonNullable<Shape["wrap"]>["type"] => {
  if (!positioned) {
    return "inline";
  }
  if (Number.isFinite(zIndex) && zIndex < 0) {
    return "behind";
  }
  return "inFront";
};

export const enrichParagraphTextBoxes = (
  paragraph: Paragraph,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  parseTable: TableParserFn,
  previews: PreviewLedger,
  context?: ParseContext,
): void => {
  liftGroupTextBoxes(paragraph.content, {
    styles,
    theme,
    numbering,
    rels,
    media,
    parseTable,
    previews,
    context,
  });
  paragraph.content = consolidateParagraphContent(paragraph.content);
};

// ============================================================================
// TEXT BOXES INSIDE DRAWINGML GROUPS
// ============================================================================

type GroupTextBoxParsers = VmlTextBoxShapeParsers;

/** Previews whose text boxes were already lifted, so a second pass adds none. */
const liftedGroupPreviews = new WeakSet<Image>();

/** Read every value, so a box this pass leaves as markup holds it from here on. */
const writeOutTextBoxes = (value: unknown): void => {
  if (value === null || typeof value !== "object") return;
  // Boxes sit in lists and plain records; a binary value holds none.
  if (
    !Array.isArray(value) &&
    Object.getPrototypeOf(value) !== Object.prototype
  )
    return;
  for (const child of Object.values(value)) writeOutTextBoxes(child);
};

/**
 * Lift the text boxes out of every group preview in the paragraph, each into
 * a text box shape right after the group's drawing in the same run.
 *
 * The group keeps drawing its other children; a lifted text box is laid out
 * and painted like any anchored text box, placed at the group's offset plus
 * the child's frame, and it records where in the group it came from so the
 * writer can put its text back there.
 */
const liftGroupTextBoxes = (
  content: readonly LiftableContent[],
  parsers: GroupTextBoxParsers,
): void => {
  for (const item of content) {
    if (item.type === "run") {
      item.content = item.content.map((child) => {
        const box =
          child.type === "drawing" ? readTextBox(child, parsers) : null;
        if (box === null) writeOutTextBoxes(child);
        return box ?? child;
      });
      liftGroupTextBoxesInRun(item, parsers);
      continue;
    }
    const within = liftableWithin(item);
    if (within === undefined) writeOutTextBoxes(item);
    else liftGroupTextBoxes(within, parsers);
  }
};

const liftGroupTextBoxesInRun = (
  run: Run,
  parsers: GroupTextBoxParsers,
): void => {
  if (!run.content.some((item) => item.type === "drawing")) {
    return;
  }
  const lifted: Run["content"] = [];
  for (const item of run.content) {
    lifted.push(item);
    // Only a group the preview draws lifts text boxes out: one kept as it
    // was read draws them itself.
    if (
      item.type !== "drawing" ||
      item.rawXmlMode !== DRAWING_RAW_XML_MODES.PREVIEW_ONLY
    ) {
      continue;
    }
    const frames = groupPreviewTextBoxes(item.image);
    if (!frames || liftedGroupPreviews.has(item.image)) {
      continue;
    }
    liftedGroupPreviews.add(item.image);
    const liftedTextBoxes: LiftedGroupTextBox[] = [];
    for (const frame of frames) {
      const shape = groupTextBoxShape(item.image, frame, parsers);
      if (shape?.groupChild) {
        lifted.push({ type: "shape", shape });
        liftedTextBoxes.push({
          path: shape.groupChild.path,
          text: shape.groupChild.text,
        });
      }
    }
    const [first, ...rest] = liftedTextBoxes;
    if (first !== undefined) item.liftedTextBoxes = [first, ...rest];
  }
  run.content = lifted;
};

const groupTextBoxShape = (
  groupImage: Image,
  frame: GroupTextBoxFrame,
  {
    styles,
    theme,
    numbering,
    rels,
    media,
    parseTable,
    previews,
    context,
  }: GroupTextBoxParsers,
): Shape | undefined => {
  const position = groupImage.position;
  const horizontalOffset = position?.horizontal.posOffset;
  const verticalOffset = position?.vertical.posOffset;
  if (
    !position ||
    horizontalOffset === undefined ||
    verticalOffset === undefined
  ) {
    return undefined;
  }
  const size = {
    width: Math.round(frame.width),
    height: Math.round(frame.height),
  };
  const textBox = parseTextBoxFromShape(frame.wsp, size);
  const txbxContent = findChildByLocalName(
    findChildByLocalName(frame.wsp, "txbx"),
    "txbxContent",
  );
  const content = parseTextBoxContent(
    txbxContent,
    parseParagraph,
    parseTable,
    styles,
    theme,
    numbering,
    rels,
    media,
    previews,
    context,
  );
  const transform =
    frame.rotation !== 0 || frame.flipH || frame.flipV
      ? {
          ...(frame.rotation !== 0 ? { rotation: frame.rotation } : {}),
          ...(frame.flipH ? { flipH: true } : {}),
          ...(frame.flipV ? { flipV: true } : {}),
        }
      : undefined;
  const shape: Shape = {
    type: "shape",
    shapeType: "textBox",
    ...(textBox?.shapeType !== undefined
      ? { presetGeometry: textBox.shapeType }
      : {}),
    ...(textBox?.geometryAdjustments !== undefined
      ? { geometryAdjustments: textBox.geometryAdjustments }
      : {}),
    size,
    ...(textBox?.name !== undefined ? { name: textBox.name } : {}),
    ...(textBox?.alt !== undefined ? { alt: textBox.alt } : {}),
    ...(textBox?.title !== undefined ? { title: textBox.title } : {}),
    position: {
      horizontal: {
        relativeTo: position.horizontal.relativeTo,
        posOffset: Math.round(horizontalOffset + frame.x),
      },
      vertical: {
        relativeTo: position.vertical.relativeTo,
        posOffset: Math.round(verticalOffset + frame.y),
      },
    },
    // The group owns any wrapping; its children only stack in its layer.
    wrap: { type: groupImage.wrap.type === "behind" ? "behind" : "inFront" },
    ...(groupImage.anchor !== undefined
      ? { anchor: { ...groupImage.anchor } }
      : {}),
    ...(textBox?.fill !== undefined ? { fill: textBox.fill } : {}),
    ...(textBox?.outline !== undefined ? { outline: textBox.outline } : {}),
    ...(transform !== undefined ? { transform } : {}),
    textBody: {
      content,
      ...(textBox?.autoFit !== undefined ? { autoFit: textBox.autoFit } : {}),
      ...(textBox?.textWrap !== undefined
        ? { textWrap: textBox.textWrap }
        : {}),
      ...(textBox?.verticalAlign !== undefined
        ? { anchor: textBox.verticalAlign }
        : {}),
      ...(textBox?.margins !== undefined ? { margins: textBox.margins } : {}),
    },
    groupChild: {
      path: frame.path,
      text: groupTextBoxText(frame.wsp),
      content: groupTextContentFingerprint(content),
    },
  };
  if (textBox?.id) {
    shape.id = textBox.id;
  }
  return shape;
};

/** The editable shape for a text box the run parser preserved, if it can be one. */
const readTextBox = (
  carrier: DrawingContent,
  parsers: VmlTextBoxShapeParsers,
): ShapeContent | null => {
  const box = textBoxSources.get(carrier);
  if (!box) return null;
  const { drawing: runEl, alternateContent: source } = box;
  if (getLocalName(runEl.name ?? "") === "pict")
    return parseVmlTextBoxShape(runEl, parsers);
  const {
    styles,
    theme,
    numbering,
    rels,
    media,
    parseTable,
    previews,
    context,
  } = parsers;
  const textBox = parseTextBox(runEl, context);
  if (!textBox) {
    return null;
  }

  const wsp = findDeep(runEl, "wps", "wsp");
  if (wsp) {
    const txbxContentEl = getTextBoxContentElement(wsp);
    if (txbxContentEl) {
      textBox.content = parseTextBoxContent(
        txbxContentEl,
        parseParagraph,
        parseTable,
        styles,
        theme,
        numbering,
        rels,
        media,
        previews,
        context,
      );
    }
  }

  const shape: Shape = {
    type: "shape",
    shapeType: "textBox",
    ...(textBox.shapeType !== undefined
      ? { presetGeometry: textBox.shapeType }
      : {}),
    ...(textBox.geometryAdjustments !== undefined
      ? { geometryAdjustments: textBox.geometryAdjustments }
      : {}),
    size: textBox.size,
    ...(textBox.name !== undefined ? { name: textBox.name } : {}),
    ...(textBox.alt !== undefined ? { alt: textBox.alt } : {}),
    ...(textBox.title !== undefined ? { title: textBox.title } : {}),
    ...(textBox.position !== undefined ? { position: textBox.position } : {}),
    ...(textBox.wrap !== undefined ? { wrap: textBox.wrap } : {}),
    ...(textBox.anchor !== undefined ? { anchor: textBox.anchor } : {}),
    ...(textBox.fill !== undefined ? { fill: textBox.fill } : {}),
    ...(textBox.outline !== undefined ? { outline: textBox.outline } : {}),
    textBody: {
      content: textBox.content,
      ...(textBox.autoFit !== undefined ? { autoFit: textBox.autoFit } : {}),
      ...(textBox.textWrap !== undefined ? { textWrap: textBox.textWrap } : {}),
      ...(textBox.verticalAlign !== undefined
        ? { anchor: textBox.verticalAlign }
        : {}),
      ...(textBox.margins !== undefined ? { margins: textBox.margins } : {}),
      ...(textBox.wordArt !== undefined ? { wordArt: textBox.wordArt } : {}),
    },
  };
  if (textBox.id) {
    shape.id = textBox.id;
  }

  const alternateContent =
    source &&
    captureShapeAlternateContent({
      shape,
      alternateContent: source.element,
      branch: source.branch,
      drawing: runEl,
    });
  return {
    type: "shape",
    shape,
    ...(alternateContent ? { alternateContent } : {}),
  };
};

type VmlTextBoxShapeParsers = {
  styles: StyleMap | null;
  theme: DeepReadonly<Theme> | null;
  numbering: NumberingMap | null;
  rels: RelationshipMap | null;
  media: Map<string, MediaFile> | null;
  parseTable: TableParserFn;
  previews: PreviewLedger;
  context: ParseContext | undefined;
};

const parseVmlTextBoxShape = (
  pictEl: XmlElement,
  {
    styles,
    theme,
    numbering,
    rels,
    media,
    parseTable,
    previews,
    context,
  }: VmlTextBoxShapeParsers,
): ShapeContent | null => {
  const parts = vmlTextBoxParts(pictEl);
  if (!parts) {
    return null;
  }
  const { shape: shapeEl, textBox: textBoxEl, content: contentEl } = parts;

  const style = parseVmlStyle(getAttribute(shapeEl, null, "style"));
  const textBoxStyle = parseVmlStyle(getAttribute(textBoxEl, null, "style"));
  const width = vmlLengthToPixels(style["width"]);
  const height = vmlLengthToPixels(style["height"]);
  if (
    width === undefined ||
    height === undefined ||
    width <= 0 ||
    height <= 0
  ) {
    return null;
  }

  const left = vmlLengthToPixels(style["margin-left"] ?? style["left"]);
  const top = vmlLengthToPixels(style["margin-top"] ?? style["top"]);
  const positioned = style["position"]?.toLowerCase() === "absolute";
  const zIndex = Number.parseInt(style["z-index"] ?? "", 10);
  const margins = parseVmlInsets(textBoxEl);
  const anchor = parseVmlTextAnchor(textBoxStyle["v-text-anchor"]);
  const typeName = getAttribute(shapeEl, null, "type");
  const owners = [
    shapeEl,
    ...findChildrenByLocalName(pictEl, "shapetype").filter(
      (type) => `#${getAttribute(type, null, "id") ?? ""}` === typeName,
    ),
  ];
  const fill = parseVmlPaint(owners, "fill");
  const outline = parseVmlOutline(owners);
  // A paint the model does not hold keeps the box as written.
  const captured =
    fill === undefined ||
    outline === undefined ||
    hasOtherVmlDrawing(pictEl, shapeEl, contentEl);
  const shape: Shape = {
    type: "shape",
    shapeType: "textBox",
    size: { width: pixelsToEmu(width), height: pixelsToEmu(height) },
    ...(fill === undefined
      ? {}
      : {
          fill:
            fill === "none" ? { type: "none" } : { type: "solid", color: fill },
        }),
    ...(outline === undefined || outline === "none" ? {} : { outline }),
    wrap: { type: vmlWrapType(positioned, zIndex) },
    textBody: {
      content: parseTextBoxContent(
        contentEl,
        parseParagraph,
        parseTable,
        styles,
        theme,
        numbering,
        rels,
        media,
        captured
          ? previews.withinCapture(
              pictEl,
              inheritedNamespaceDeclarations(pictEl),
            )
          : previews,
        context,
      ),
      ...(margins === undefined ? {} : { margins }),
      ...(anchor === undefined ? {} : { anchor }),
    },
  };
  const id = getAttribute(shapeEl, null, "id");
  if (id) {
    shape.id = id;
  }
  if (positioned && Number.isFinite(zIndex))
    shape.anchor = { relativeHeight: vmlRelativeHeight(zIndex) };
  if (positioned) {
    shape.position = {
      horizontal: {
        relativeTo: horizontalRelativeTo(
          style["mso-position-horizontal-relative"],
        ),
        posOffset: pixelsToEmu(left ?? 0),
      },
      vertical: {
        relativeTo: verticalRelativeTo(style["mso-position-vertical-relative"]),
        posOffset: pixelsToEmu(top ?? 0),
      },
    };
  }
  const item: ShapeContent = { type: "shape", shape };
  if (captured) {
    item.alternateContent = refingerprintShapeAlternateContent(
      shape,
      captureVerbatimXml(cloneWithXmlnsDeclarations(pictEl, {})),
    );
  }
  return item;
};

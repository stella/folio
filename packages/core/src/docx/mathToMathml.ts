/**
 * OMML → MathML conversion.
 *
 * Office Math Markup Language (OMML, namespace
 * `http://schemas.openxmlformats.org/officeDocument/2006/math`) is what
 * `<m:oMath>` / `<m:oMathPara>` carry inside `.docx`. OMML and MathML cover
 * the same equation primitives, and Microsoft ships an XSLT
 * (`OMML2MML.XSL`) that maps the two for Office's "save as MathML" feature.
 *
 * This module is a focused TypeScript implementation that walks the parsed
 * XML tree produced by folio's parser (`XmlElement` from `./xmlParser`) and
 * emits a MathML XML string suitable for direct injection into the DOM via
 * `innerHTML` on a `<math>` host element. All Tier 1 desktop browsers
 * render MathML Core natively (Firefox, Safari, Chromium ≥ 24 — Igalia's
 * MathML revival shipped in Chrome 109, 2023), so the painter does not need
 * KaTeX or MathJax on top.
 *
 * Coverage targets the OMML elements that appear in legal-doc and
 * expert-report use cases: fractions, sub/superscripts, n-ary operators
 * (Σ ∫ ∏ ⋃), radicals, delimiters, matrices, accents, plus the run/text
 * primitives. Unknown OMML elements degrade to a `<mrow>` of their
 * children rather than dropping content.
 *
 * Structural mapping is informed by Microsoft's public OMML2MML.XSL
 * (BSD-style licence) — we borrow the element correspondence table but
 * implement against folio's own `XmlElement` rather than vendoring the
 * stylesheet.
 */

import { escapeXmlText } from "@stll/docx-core";
import { assertXmlResourceLimits } from "@stll/docx-core/xml/limits";

import type { MathLayoutNode } from "../types/mathLayout";
import { resolveHighlightColor } from "../utils/colorResolver";
import {
  findChildByLocalName,
  findChildByNamespaceUri,
  getAttributeByNamespaceUri,
  getLocalName,
  getNamespaceUri,
  getTextContent,
  parseXmlDocument,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

const MATH_NAMESPACE_URIS = new Set([
  "http://schemas.openxmlformats.org/officeDocument/2006/math",
  "http://purl.oclc.org/ooxml/officeDocument/math",
]);

/**
 * Return the shared run size when every OMML math run explicitly carries
 * the same `w:sz`. Mixed or partially specified equations inherit surrounding
 * text size instead.
 */
export function sharedMathRunFontSize(ommlXml: string): number | undefined {
  assertXmlResourceLimits({ xml: ommlXml });
  const root = parseXmlDocument(ommlXml);
  if (
    !root ||
    !MATH_NAMESPACE_URIS.has(getNamespaceUri(root) ?? "") ||
    (getLocalName(root.name) !== "oMath" &&
      getLocalName(root.name) !== "oMathPara")
  ) {
    return undefined;
  }

  let sharedHalfPoints: number | undefined;
  let hasRun = false;
  let hasMixedSize = false;
  const visit = (element: XmlElement): void => {
    if (hasMixedSize) {
      return;
    }
    if (
      element.type === "element" &&
      MATH_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "") &&
      getLocalName(element.name) === "r"
    ) {
      hasRun = true;
      const runProperties = findChildByNamespaceUri(
        element,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "rPr",
      );
      const size = findChildByNamespaceUri(
        runProperties,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "sz",
      );
      const halfPoints = Number(
        getAttributeByNamespaceUri(
          size,
          WORDPROCESSINGML_NAMESPACE_URIS,
          "val",
        ),
      );
      if (!Number.isFinite(halfPoints) || halfPoints <= 0) {
        hasMixedSize = true;
        return;
      }
      if (sharedHalfPoints === undefined) {
        sharedHalfPoints = halfPoints;
      } else if (sharedHalfPoints !== halfPoints) {
        hasMixedSize = true;
        return;
      }
    }
    for (const child of element.elements ?? []) {
      visit(child);
    }
  };
  visit(root);
  if (!hasRun || hasMixedSize || sharedHalfPoints === undefined) {
    return undefined;
  }
  return sharedHalfPoints / 2;
}

const MATH_VARIANTS = {
  plain: "normal",
  bold: "bold",
  italic: "italic",
  boldItalic: "bold-italic",
} as const;

const MATH_ON_VALUES = new Set(["1", "on", "true"]);

/**
 * Convert an OMML element (`<m:oMath>` or `<m:oMathPara>`) into a MathML
 * XML string.
 *
 * The returned string is the full `<math>...</math>` element including the
 * MathML namespace, ready to set via `Element.innerHTML` or
 * `Range.createContextualFragment`. Returns `null` if `omml` is not an
 * OMML root element or contains no convertible children.
 */
export function ommlToMathml(omml: XmlElement): string | null {
  const local = omml.name ? getLocalName(omml.name) : "";
  if (local !== "oMath" && local !== "oMathPara") {
    return null;
  }

  const isBlock = local === "oMathPara";

  // `<m:oMathPara>` wraps one or more `<m:oMath>` children plus
  // paragraph properties (`<m:oMathParaPr>`). Convert every contained
  // oMath child; if none exist, fall through to the generic mrow path.
  let bodyMathml: string;
  if (isBlock) {
    const oMathChildren = (omml.elements ?? []).filter(
      (child) =>
        child.type === "element" && getLocalName(child.name ?? "") === "oMath",
    );
    if (oMathChildren.length > 0) {
      bodyMathml = oMathChildren.map((child) => renderChildren(child)).join("");
    } else {
      bodyMathml = renderChildren(omml);
    }
  } else {
    bodyMathml = renderChildren(omml);
  }

  if (!bodyMathml) {
    return null;
  }

  const displayAttr = isBlock ? ' display="block"' : "";
  return `<math xmlns="http://www.w3.org/1998/Math/MathML"${displayAttr}>${bodyMathml}</math>`;
}

const layoutNodeOf = (element: XmlElement): MathLayoutNode => {
  const tag = getLocalName(element.name);
  switch (tag) {
    case "mi":
    case "mn":
    case "mo": {
      const text = getTextContent(element);
      const variant = element.attributes?.["mathvariant"];
      return {
        kind: "token",
        text,
        italic:
          variant === "italic" ||
          variant === "bold-italic" ||
          (variant === undefined && tag === "mi" && [...text].length === 1),
        bold: variant === "bold" || variant === "bold-italic",
        operator: tag === "mo",
      };
    }
    case "mspace":
      return { kind: "space" };
    default:
      return {
        kind: "group",
        tag,
        children: (element.elements ?? [])
          .filter(({ type }) => type === "element")
          .map(layoutNodeOf),
      };
  }
};

/** Use the painted tree so only visible tokens contribute to the estimate. */
export const projectMathLayout = (
  ommlXml: string,
): MathLayoutNode | undefined => {
  const omml = parseXmlDocument(ommlXml);
  const markup = omml === null ? null : ommlToMathml(omml);
  const tree = markup === null ? null : parseXmlDocument(markup);
  return tree === null ? undefined : layoutNodeOf(tree);
};

// ---------------------------------------------------------------------------
// Internals
// ---------------------------------------------------------------------------

const MATH_OPERATOR_HINT = new Set<string>([
  "+",
  "-",
  "=",
  "<",
  ">",
  "≤",
  "≥",
  "≠",
  "±",
  "×",
  "÷",
  "·",
  "∙",
  "/",
  "*",
  "(",
  ")",
  "[",
  "]",
  "{",
  "}",
  "|",
  ",",
  ";",
  ":",
  "→",
  "←",
  "↔",
  "⇒",
  "⇐",
  "∈",
  "∉",
  "⊂",
  "⊃",
  "∪",
  "∩",
  "∀",
  "∃",
  "∂",
  "∇",
  "∞",
  "…",
]);

function renderElement(el: XmlElement): string {
  if (el.type === "text") {
    return escapeXmlText(textValue(el));
  }
  if (el.type !== "element") {
    return "";
  }

  const local = el.name ? getLocalName(el.name) : "";
  switch (local) {
    case "oMath":
    case "oMathPara":
      return renderChildren(el);
    case "r":
      return renderRun(el);
    case "t":
      return escapeXmlText(extractText(el));
    case "f":
      return renderFraction(el);
    case "num":
    case "den":
      return wrapMrow(renderChildren(el));
    case "sSup":
      return renderScript(el, "msup");
    case "sSub":
      return renderScript(el, "msub");
    case "sSubSup":
      return renderSubSup(el);
    case "sPre":
      return renderPreScript(el);
    case "rad":
      return renderRadical(el);
    case "deg":
    case "e":
    case "sup":
    case "sub":
    case "fName":
    case "lim":
      return wrapMrow(renderChildren(el));
    case "nary":
      return renderNary(el);
    case "d":
      return renderDelimiter(el);
    case "m":
      return renderMatrix(el);
    case "mr":
      return renderMatrixRow(el);
    case "acc":
      return renderAccent(el);
    case "bar":
      return renderBar(el);
    case "groupChr":
      return renderGroupChr(el);
    case "limLow":
      return renderLimLow(el);
    case "limUpp":
      return renderLimUpp(el);
    case "func":
      return renderChildren(el);
    case "box":
    case "borderBox":
    case "eqArr":
      // Best-effort: render children inline; no first-class MathML for these.
      return wrapMrow(renderChildren(el));
    case "rPr":
    case "ctrlPr":
    case "fPr":
    case "naryPr":
    case "dPr":
    case "rPrChange":
    case "mPr":
    case "accPr":
    case "barPr":
    case "groupChrPr":
    case "limLowPr":
    case "limUppPr":
    case "sSupPr":
    case "sSubPr":
    case "sSubSupPr":
    case "sPrePr":
    case "radPr":
    case "boxPr":
    case "borderBoxPr":
    case "eqArrPr":
    case "oMathParaPr":
    case "funcPr":
      // Property elements carry presentation hints we ignore today.
      return "";
    default:
      // Unknown OMML elements degrade to their children so content is not
      // silently dropped.
      return renderChildren(el);
  }
}

function renderChildren(el: XmlElement): string {
  if (!el.elements) {
    return "";
  }
  let out = "";
  for (const child of el.elements) {
    out += renderElement(child);
  }
  return out;
}

/**
 * Convert an `<m:r>` run into a sequence of `<mi>` / `<mn>` / `<mo>`
 * tokens. OMML stores math text in `<m:t>`; we tokenise on
 * letter/digit/operator transitions to mirror MathML's per-token model.
 */
function renderRun(run: XmlElement): string {
  const tElems = (run.elements ?? []).filter(
    (c) => c.type === "element" && getLocalName(c.name ?? "") === "t",
  );
  if (tElems.length === 0) {
    return "";
  }
  let out = "";
  for (const tEl of tElems) {
    out += tokenizeMathText(extractText(tEl));
  }
  const properties = findChildByNamespaceUri(run, MATH_NAMESPACE_URIS, "rPr");
  const normal = findChildByNamespaceUri(
    properties,
    MATH_NAMESPACE_URIS,
    "nor",
  );
  const normalValue = normal
    ? (getAttributeByNamespaceUri(
        normal,
        MATH_NAMESPACE_URIS,
        "val",
      )?.toLowerCase() ?? "1")
    : undefined;
  const enablesMathStyle =
    normalValue !== undefined && MATH_ON_VALUES.has(normalValue);
  const style = findChildByNamespaceUri(properties, MATH_NAMESPACE_URIS, "sty");
  const styleValue = getAttributeByNamespaceUri(
    style,
    MATH_NAMESPACE_URIS,
    "val",
  );
  const wordProperties = findChildByNamespaceUri(
    run,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "rPr",
  );
  let mathVariant: string | undefined;
  if (enablesMathStyle) {
    // `m:nor` (22.1.2.73) lays the run out as normal text, so the run's own
    // `w:b` and `w:i` choose its face rather than `m:sty`.
    mathVariant = normalTextVariant(wordProperties);
  } else {
    switch (styleValue) {
      case "p":
        mathVariant = MATH_VARIANTS.plain;
        break;
      case "b":
        mathVariant = MATH_VARIANTS.bold;
        break;
      case "i":
        mathVariant = MATH_VARIANTS.italic;
        break;
      case "bi":
        mathVariant = MATH_VARIANTS.boldItalic;
        break;
    }
  }
  const color = runColor(wordProperties);
  const background = runBackground(wordProperties);
  const tokenAttributes =
    (mathVariant === undefined ? "" : ` mathvariant="${mathVariant}"`) +
    (color === undefined ? "" : ` mathcolor="${color}"`) +
    (background === undefined ? "" : ` mathbackground="${background}"`);
  if (!tokenAttributes) {
    return out;
  }
  const styled = out.replaceAll(/<(mi|mn|mo)>/gu, `<$1${tokenAttributes}>`);
  return background === undefined
    ? styled
    : styled.replaceAll(
        MATH_SPACE,
        `<mspace width="0.2em" mathbackground="${background}"/>`,
      );
}

/**
 * The face of a normal-text run from its `w:b` and `w:i` toggles
 * (17.3.2.1, 17.3.2.16). A run that sets neither is upright.
 */
function normalTextVariant(wordProperties: XmlElement | null): string {
  const bold = wordToggle(wordProperties, "b");
  const italic = wordToggle(wordProperties, "i");
  if (bold && italic) {
    return MATH_VARIANTS.boldItalic;
  }
  if (bold) {
    return MATH_VARIANTS.bold;
  }
  return italic ? MATH_VARIANTS.italic : MATH_VARIANTS.plain;
}

/**
 * An `ST_OnOff` toggle in a run's `w:rPr`: present with no `w:val`, or with
 * an on value, turns it on. An off value or an unknown value leaves it off.
 */
function wordToggle(
  wordProperties: XmlElement | null,
  localName: string,
): boolean {
  const toggle = findChildByNamespaceUri(
    wordProperties,
    WORDPROCESSINGML_NAMESPACE_URIS,
    localName,
  );
  if (!toggle) {
    return false;
  }
  const value = getAttributeByNamespaceUri(
    toggle,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "val",
  );
  if (value === null) {
    return true;
  }
  return MATH_ON_VALUES.has(value.toLowerCase());
}

const HEX_COLOR = /^[0-9A-Fa-f]{6}$/u;

/** `#RRGGBB` for an `ST_HexColor` value; `auto` and malformed values give none. */
function hexColor(value: string | null): string | undefined {
  return value !== null && HEX_COLOR.test(value)
    ? `#${value.toUpperCase()}`
    : undefined;
}

/** The text color a run's `w:color` (17.3.2.6) names, or none for `auto`. */
function runColor(wordProperties: XmlElement | null): string | undefined {
  const color = findChildByNamespaceUri(
    wordProperties,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "color",
  );
  return hexColor(
    getAttributeByNamespaceUri(color, WORDPROCESSINGML_NAMESPACE_URIS, "val"),
  );
}

/** Which `w:shd` attribute shows as the background for each plain pattern. */
const SHADING_BACKGROUND_ATTRIBUTE: ReadonlyMap<string, "color" | "fill"> =
  new Map([
    ["clear", "fill"],
    ["solid", "color"],
  ]);

/**
 * The background a run paints behind its glyphs. A `w:highlight`
 * (17.3.2.15) draws over the run shading, so it wins; otherwise a `w:shd`
 * (17.3.2.32) with no pattern shows its `w:fill`, and a solid one its
 * `w:color`. Percentage patterns, `nil` and automatic colors paint nothing
 * here.
 */
function runBackground(wordProperties: XmlElement | null): string | undefined {
  const highlight = findChildByNamespaceUri(
    wordProperties,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "highlight",
  );
  const highlightColor = resolveHighlightColor(
    getAttributeByNamespaceUri(
      highlight,
      WORDPROCESSINGML_NAMESPACE_URIS,
      "val",
    ) ?? undefined,
  );
  if (highlightColor) {
    return highlightColor;
  }
  const shading = findChildByNamespaceUri(
    wordProperties,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "shd",
  );
  if (!shading) {
    return undefined;
  }
  const pattern = getAttributeByNamespaceUri(
    shading,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "val",
  );
  const attribute = SHADING_BACKGROUND_ATTRIBUTE.get(pattern ?? "");
  if (attribute === undefined) {
    return undefined;
  }
  const background = hexColor(
    getAttributeByNamespaceUri(
      shading,
      WORDPROCESSINGML_NAMESPACE_URIS,
      attribute,
    ),
  );
  return background === "#FFFFFF" && attribute === "fill"
    ? undefined
    : background;
}

/**
 * The color of a structure's own characters (an n-ary operator, delimiter
 * brackets and separators) from the `w:color` in the `m:ctrlPr` (22.1.2.23)
 * of its property element.
 */
function controlColor(
  properties: XmlElement | null | undefined,
): string | undefined {
  const control = findChildByNamespaceUri(
    properties,
    MATH_NAMESPACE_URIS,
    "ctrlPr",
  );
  return runColor(
    findChildByNamespaceUri(control, WORDPROCESSINGML_NAMESPACE_URIS, "rPr"),
  );
}

/** `<mo>` for a structure character, colored by its control properties. */
function controlOperator(character: string, color: string | undefined): string {
  const colorAttribute = color === undefined ? "" : ` mathcolor="${color}"`;
  return `<mo${colorAttribute}>${escapeXmlText(character)}</mo>`;
}

/**
 * Whether an n-ary `m:subHide` (22.1.2.112) or `m:supHide` (22.1.2.114)
 * hides that limit. Present with no `m:val` means on.
 */
function naryLimitHidden(
  naryProperties: XmlElement | null | undefined,
  localName: "subHide" | "supHide",
): boolean {
  const flag = findChildByNamespaceUri(
    naryProperties,
    MATH_NAMESPACE_URIS,
    localName,
  );
  if (!flag) {
    return false;
  }
  const value = getAttributeByNamespaceUri(flag, MATH_NAMESPACE_URIS, "val");
  return value === null || MATH_ON_VALUES.has(value.toLowerCase());
}

const MATH_SPACE = '<mspace width="0.2em"/>';

function tokenizeMathText(text: string): string {
  if (!text) {
    return "";
  }
  let out = "";
  let buf = "";
  let bufKind: "letter" | "digit" | null = null;
  const flush = () => {
    if (!buf) {
      return;
    }
    if (bufKind === "digit") {
      out += `<mn>${escapeXmlText(buf)}</mn>`;
    } else {
      out += `<mi>${escapeXmlText(buf)}</mi>`;
    }
    buf = "";
    bufKind = null;
  };
  for (const ch of text) {
    if (ch === " " || ch === "\t" || ch === "\n") {
      flush();
      out += MATH_SPACE;
      continue;
    }
    const kind = classifyChar(ch);
    if (kind === "operator") {
      flush();
      out += `<mo>${escapeXmlText(ch)}</mo>`;
      continue;
    }
    if (kind === "digit") {
      // No mixed letter/digit buffer to flush — letters are emitted
      // immediately below, so when we get here bufKind is either null
      // or already "digit".
      bufKind = "digit";
      buf += ch;
      continue;
    }
    // letter / identifier: each letter is its own <mi> token per MathML
    // convention (variables are single-letter).
    flush();
    out += `<mi>${escapeXmlText(ch)}</mi>`;
  }
  flush();
  return out;
}

function classifyChar(ch: string): "letter" | "digit" | "operator" {
  if (ch >= "0" && ch <= "9") {
    return "digit";
  }
  if (ch === ".") {
    // Decimal point — sticks to surrounding numerals so "3.14" stays one <mn>.
    return "digit";
  }
  if (MATH_OPERATOR_HINT.has(ch)) {
    return "operator";
  }
  // Letter (Latin + Greek + Hebrew + other identifier-ish Unicode).
  const code = ch.codePointAt(0) ?? 0;
  if (
    (code >= 0x00_41 && code <= 0x00_5a) || // A-Z
    (code >= 0x00_61 && code <= 0x00_7a) || // a-z
    (code >= 0x03_91 && code <= 0x03_a9) || // Greek capital
    (code >= 0x03_b1 && code <= 0x03_c9) || // Greek small
    (code >= 0x05_d0 && code <= 0x05_ea) || // Hebrew letters
    (code >= 0x21_00 && code <= 0x21_4f) || // Letterlike Symbols
    (code >= 0x01_d4_00 && code <= 0x01_d7_ff) // Mathematical Alphanumeric Symbols
  ) {
    return "letter";
  }
  // Default: treat as operator (covers punctuation, arrows, set symbols).
  return "operator";
}

function renderFraction(el: XmlElement): string {
  const num = findChildByLocalName(el, "num");
  const den = findChildByLocalName(el, "den");
  const numMml = num ? wrapMrow(renderChildren(num)) : "<mrow/>";
  const denMml = den ? wrapMrow(renderChildren(den)) : "<mrow/>";
  const fPr = findChildByLocalName(el, "fPr");
  const typeEl = fPr ? findChildByLocalName(fPr, "type") : null;
  const type = typeEl ? getAttrValue(typeEl, "val") : null;
  const attrs = type === "noBar" ? ' linethickness="0"' : "";
  return `<mfrac${attrs}>${numMml}${denMml}</mfrac>`;
}

function renderScript(el: XmlElement, tag: "msup" | "msub"): string {
  const base = findChildByLocalName(el, "e");
  const script = findChildByLocalName(el, tag === "msup" ? "sup" : "sub");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  const scriptMml = script ? wrapMrow(renderChildren(script)) : "<mrow/>";
  return `<${tag}>${baseMml}${scriptMml}</${tag}>`;
}

function renderSubSup(el: XmlElement): string {
  const base = findChildByLocalName(el, "e");
  const sub = findChildByLocalName(el, "sub");
  const sup = findChildByLocalName(el, "sup");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  const subMml = sub ? wrapMrow(renderChildren(sub)) : "<mrow/>";
  const supMml = sup ? wrapMrow(renderChildren(sup)) : "<mrow/>";
  return `<msubsup>${baseMml}${subMml}${supMml}</msubsup>`;
}

function renderPreScript(el: XmlElement): string {
  const base = findChildByLocalName(el, "e");
  const sub = findChildByLocalName(el, "sub");
  const sup = findChildByLocalName(el, "sup");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  const subMml = sub ? wrapMrow(renderChildren(sub)) : "<none/>";
  const supMml = sup ? wrapMrow(renderChildren(sup)) : "<none/>";
  return `<mmultiscripts>${baseMml}<mprescripts/>${subMml}${supMml}</mmultiscripts>`;
}

function renderRadical(el: XmlElement): string {
  const deg = findChildByLocalName(el, "deg");
  const radicand = findChildByLocalName(el, "e");
  const radMml = radicand ? wrapMrow(renderChildren(radicand)) : "<mrow/>";
  // OMML uses `<m:radPr><m:degHide m:val="1"/></m:radPr>` or an empty
  // `<m:deg/>` to mean "no degree" — render `<msqrt>` in that case.
  const degText = deg ? renderChildren(deg) : "";
  if (!deg || !degText) {
    return `<msqrt>${radMml}</msqrt>`;
  }
  return `<mroot>${radMml}${wrapMrow(degText)}</mroot>`;
}

function renderNary(el: XmlElement): string {
  const naryPr = findChildByLocalName(el, "naryPr");
  // A hidden limit keeps its source content but does not appear.
  const sub = naryLimitHidden(naryPr, "subHide")
    ? null
    : findChildByLocalName(el, "sub");
  const sup = naryLimitHidden(naryPr, "supHide")
    ? null
    : findChildByLocalName(el, "sup");
  const body = findChildByLocalName(el, "e");

  // The operator character lives in `<m:naryPr><m:chr m:val="∑"/>`. Default
  // to ∫ per OMML spec (the implicit char when chr is absent).
  const chrEl = naryPr ? findChildByLocalName(naryPr, "chr") : null;
  const chr = (chrEl ? getAttrValue(chrEl, "val") : null) || "∫";
  const limLocEl = naryPr ? findChildByLocalName(naryPr, "limLoc") : null;
  const limLoc = (limLocEl ? getAttrValue(limLocEl, "val") : null) || "subSup";

  const opMml = controlOperator(chr, controlColor(naryPr));
  const subMml = sub ? wrapMrow(renderChildren(sub)) : "";
  const supMml = sup ? wrapMrow(renderChildren(sup)) : "";
  const bodyMml = body ? wrapMrow(renderChildren(body)) : "<mrow/>";

  let nary: string;
  if (subMml && supMml) {
    nary =
      limLoc === "undOvr"
        ? `<munderover>${opMml}${subMml}${supMml}</munderover>`
        : `<msubsup>${opMml}${subMml}${supMml}</msubsup>`;
  } else if (subMml) {
    nary =
      limLoc === "undOvr"
        ? `<munder>${opMml}${subMml}</munder>`
        : `<msub>${opMml}${subMml}</msub>`;
  } else if (supMml) {
    nary =
      limLoc === "undOvr"
        ? `<mover>${opMml}${supMml}</mover>`
        : `<msup>${opMml}${supMml}</msup>`;
  } else {
    nary = opMml;
  }

  return `<mrow>${nary}${bodyMml}</mrow>`;
}

function renderDelimiter(el: XmlElement): string {
  const dPr = findChildByLocalName(el, "dPr");
  const begChrEl = dPr ? findChildByLocalName(dPr, "begChr") : null;
  const endChrEl = dPr ? findChildByLocalName(dPr, "endChr") : null;
  const sepChrEl = dPr ? findChildByLocalName(dPr, "sepChr") : null;
  const begChr = begChrEl ? (getAttrValue(begChrEl, "val") ?? "(") : "(";
  const endChr = endChrEl ? (getAttrValue(endChrEl, "val") ?? ")") : ")";
  const sepChr = sepChrEl ? (getAttrValue(sepChrEl, "val") ?? "|") : "|";

  const children = (el.elements ?? []).filter(
    (c) => c.type === "element" && getLocalName(c.name ?? "") === "e",
  );
  const parts = children.map((c) => wrapMrow(renderChildren(c)));
  const color = controlColor(dPr);
  const inner = parts.join(controlOperator(sepChr, color));

  return `<mrow>${controlOperator(begChr, color)}${inner}${controlOperator(endChr, color)}</mrow>`;
}

function renderMatrix(el: XmlElement): string {
  const rows = (el.elements ?? []).filter(
    (c) => c.type === "element" && getLocalName(c.name ?? "") === "mr",
  );
  const body = rows.map(renderMatrixRow).join("");
  return `<mtable>${body}</mtable>`;
}

function renderMatrixRow(row: XmlElement): string {
  const cells = (row.elements ?? []).filter(
    (c) => c.type === "element" && getLocalName(c.name ?? "") === "e",
  );
  const body = cells.map((c) => `<mtd>${renderChildren(c)}</mtd>`).join("");
  return `<mtr>${body}</mtr>`;
}

function renderAccent(el: XmlElement): string {
  const accPr = findChildByLocalName(el, "accPr");
  const chrEl = accPr ? findChildByLocalName(accPr, "chr") : null;
  const chr = chrEl ? (getAttrValue(chrEl, "val") ?? "̂") : "̂";
  const base = findChildByLocalName(el, "e");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  return `<mover accent="true">${baseMml}<mo>${escapeXmlText(chr)}</mo></mover>`;
}

function renderBar(el: XmlElement): string {
  const barPr = findChildByLocalName(el, "barPr");
  const posEl = barPr ? findChildByLocalName(barPr, "pos") : null;
  const pos = posEl ? (getAttrValue(posEl, "val") ?? "bot") : "bot";
  const base = findChildByLocalName(el, "e");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  const bar = '<mo stretchy="true">¯</mo>';
  return pos === "bot"
    ? `<munder>${baseMml}${bar}</munder>`
    : `<mover>${baseMml}${bar}</mover>`;
}

function renderGroupChr(el: XmlElement): string {
  const groupChrPr = findChildByLocalName(el, "groupChrPr");
  const posEl = groupChrPr ? findChildByLocalName(groupChrPr, "pos") : null;
  const pos = posEl ? (getAttrValue(posEl, "val") ?? "bot") : "bot";
  const chrEl = groupChrPr ? findChildByLocalName(groupChrPr, "chr") : null;
  const defaultChr = pos === "top" ? "⏞" : "⏟";
  const chr = chrEl ? (getAttrValue(chrEl, "val") ?? defaultChr) : defaultChr;
  const base = findChildByLocalName(el, "e");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  const grouper = `<mo stretchy="true">${escapeXmlText(chr)}</mo>`;
  return pos === "top"
    ? `<mover>${baseMml}${grouper}</mover>`
    : `<munder>${baseMml}${grouper}</munder>`;
}

function renderLimLow(el: XmlElement): string {
  const base = findChildByLocalName(el, "e");
  const lim = findChildByLocalName(el, "lim");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  const limMml = lim ? wrapMrow(renderChildren(lim)) : "<mrow/>";
  return `<munder>${baseMml}${limMml}</munder>`;
}

function renderLimUpp(el: XmlElement): string {
  const base = findChildByLocalName(el, "e");
  const lim = findChildByLocalName(el, "lim");
  const baseMml = base ? wrapMrow(renderChildren(base)) : "<mrow/>";
  const limMml = lim ? wrapMrow(renderChildren(lim)) : "<mrow/>";
  return `<mover>${baseMml}${limMml}</mover>`;
}

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------

function wrapMrow(body: string): string {
  if (!body) {
    return "<mrow/>";
  }
  return `<mrow>${body}</mrow>`;
}

function extractText(el: XmlElement): string {
  if (el.type === "text") {
    return textValue(el);
  }
  if (!el.elements) {
    return "";
  }
  let out = "";
  for (const child of el.elements) {
    if (child.type === "text") {
      out += textValue(child);
    } else {
      out += extractText(child);
    }
  }
  return out;
}

function textValue(el: XmlElement): string {
  const v = el.text;
  if (typeof v === "string") {
    return v;
  }
  if (typeof v === "number" || typeof v === "boolean") {
    return String(v);
  }
  return "";
}

function getAttrValue(el: XmlElement, localAttr: string): string | undefined {
  if (!el.attributes) {
    return undefined;
  }
  for (const [k, v] of Object.entries(el.attributes)) {
    if (k === localAttr || k.endsWith(`:${localAttr}`)) {
      if (typeof v === "string") {
        return v;
      }
      if (v === undefined) {
        return undefined;
      }
      return String(v);
    }
  }
  return undefined;
}

import { captureVerbatimXml } from "../verbatimCapture";
import {
  cloneElement,
  getLocalName,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "../xmlParser";

/**
 * How a run inside a revision spells its text: `w:t` and `w:instrText`, or
 * `w:delText` and `w:delInstrText`.
 *
 * The answer holds however deeply a transparent wrapper (`w:bdo`, `w:dir`,
 * `w:sdt`) nests the run inside the revision, so it travels with the recursion
 * rather than being decided again at each level.
 */
export type RunTextSpelling = "text" | "deletedText";

/** Each spelling's name for the elements the other one writes. */
export const RESPELLED_NAMES: Record<
  RunTextSpelling,
  ReadonlyMap<string, string>
> = {
  text: new Map([
    ["delText", "t"],
    ["delInstrText", "instrText"],
  ]),
  deletedText: new Map([
    ["t", "delText"],
    ["instrText", "delInstrText"],
  ]),
};

/** Whether markup may hold an element to respell, under any prefix. */
const MAY_NEED_RESPELLING: Record<RunTextSpelling, RegExp> = {
  text: /[:<]del(?:Text|InstrText)?[\s/>]/u,
  deletedText: /[:<](?:t|instrText|p)[\s/>]/u,
};

/**
 * The spelling an element's content takes. A deletion spells its content as
 * deleted text wherever it stands; a paragraph, as a text box holds, has
 * revisions of its own.
 */
const spellingWithin = (
  name: string,
  spelling: RunTextSpelling,
): RunTextSpelling => {
  if (name === "del") return "deletedText";
  return name === "p" ? "text" : spelling;
};

/** An element with its run text spelled for the place it stands in. */
export const respelledElement = (
  node: XmlElement,
  spelling: RunTextSpelling,
): XmlElement => {
  if (node.type !== "element") return node;
  const name = getLocalName(node.name);
  const wordprocessing = WORDPROCESSINGML_NAMESPACE_URIS.has(
    node.namespaceUri ?? "",
  );
  const target = wordprocessing
    ? RESPELLED_NAMES[spelling].get(name)
    : undefined;
  const within = wordprocessing ? spellingWithin(name, spelling) : spelling;
  const elements = node.elements?.map((child) =>
    respelledElement(child, within),
  );
  const sameContent =
    elements === undefined ||
    elements.every((child, index) => child === node.elements?.[index]);
  if (target === undefined && sameContent) return node;
  return cloneElement(node, {
    ...(target !== undefined && {
      name: node.name?.replace(/[^:]+$/u, target) ?? target,
    }),
    ...(elements && { elements }),
  });
};

/**
 * Captured markup with its run text spelled for the place it is written to.
 *
 * A capture keeps the spelling it was read with, while a revision may be put
 * around it or resolved afterwards. The place it is written to therefore
 * decides, in both directions; markup that already agrees is returned
 * unchanged.
 */
export const respellCapturedText = (
  xml: string,
  spelling: RunTextSpelling,
): string => {
  if (!MAY_NEED_RESPELLING[spelling].test(xml)) return xml;
  const roots = parseXml(xml, OOXML_NAMESPACE_SCOPE).elements ?? [];
  const respelled = roots.map((root) => respelledElement(root, spelling));
  return respelled.every((root, index) => root === roots[index])
    ? xml
    : respelled.map((root) => captureVerbatimXml(root)).join("");
};

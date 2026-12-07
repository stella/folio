/**
 * `folio properties`: the document properties a package states. Reports the
 * core properties (`docProps/core.xml`) and the Company and Manager extended
 * properties (`docProps/app.xml`) and, given values, writes them: a string
 * sets a property, `null` removes it. A part a value needs is created with
 * its content-type override and package relationship. Elements and namespace
 * declarations the command does not set stay as they are; `dcterms:created`
 * and `dcterms:modified` are reported and never written. OOXML has no
 * revision markup for properties, so every write is direct.
 */

import { panic, Result } from "better-result";

import { hasIllegalXmlCharacters } from "@stll/docx-core";

import { cliError, FOLIO_CLI_ERROR_CODES, type FolioCliError } from "./errors";
import {
  childElements,
  isElement,
  mainDocumentPart,
  type OoxmlPackage,
  RELATIONSHIP_TYPES,
  type XmlElement,
} from "./ooxml-package";

const DUBLIN_CORE = "http://purl.org/dc/elements/1.1/";
const DCMI_TERMS = "http://purl.org/dc/terms/";
const CORE_PROPERTIES =
  "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const EXTENDED_TRANSITIONAL =
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const EXTENDED_STRICT =
  "http://purl.oclc.org/ooxml/officeDocument/extendedProperties";
const EXTENDED_PROPERTIES: ReadonlySet<string> = new Set([
  EXTENDED_TRANSITIONAL,
  EXTENDED_STRICT,
]);
const WORDPROCESSINGML_STRICT =
  "http://purl.oclc.org/ooxml/wordprocessingml/main";

type PropertyPartKind = "core" | "extended";

/** Where each properties part lives and how a new one is spelled. */
const PROPERTY_PARTS = {
  core: {
    relationship: RELATIONSHIP_TYPES.coreProperties,
    name: "docProps/core.xml",
    contentType: "application/vnd.openxmlformats-package.core-properties+xml",
    rootName: "coreProperties",
    rootNamespaces: new Set([CORE_PROPERTIES]),
  },
  extended: {
    relationship: RELATIONSHIP_TYPES.extendedProperties,
    name: "docProps/app.xml",
    contentType:
      "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    rootName: "Properties",
    rootNamespaces: EXTENDED_PROPERTIES,
  },
} as const satisfies Record<
  PropertyPartKind,
  {
    relationship: string;
    name: string;
    contentType: string;
    rootName: string;
    /** The namespaces the root may be in: one per profile that differs. */
    rootNamespaces: ReadonlySet<string>;
  }
>;

export const DOCUMENT_PROPERTY_NAMES: readonly [
  "creator",
  "lastModifiedBy",
  "title",
  "subject",
  "keywords",
  "description",
  "company",
  "manager",
] = [
  "creator",
  "lastModifiedBy",
  "title",
  "subject",
  "keywords",
  "description",
  "company",
  "manager",
] as const;

export type DocumentPropertyName = (typeof DOCUMENT_PROPERTY_NAMES)[number];

/**
 * A core property is one element of a fixed namespace, declared with
 * `prefix` when the part binds none; an extended property is in the
 * namespace of its part's root, Transitional or Strict.
 */
type PropertySpec =
  | {
      part: "core";
      namespace: string;
      prefix: string;
      localName: string;
    }
  | { part: "extended"; localName: string };

const dublinCore = (localName: string): PropertySpec => ({
  part: "core",
  namespace: DUBLIN_CORE,
  prefix: "dc",
  localName,
});

const coreProperty = (localName: string): PropertySpec => ({
  part: "core",
  namespace: CORE_PROPERTIES,
  prefix: "cp",
  localName,
});

const PROPERTY_SPECS = {
  creator: dublinCore("creator"),
  lastModifiedBy: coreProperty("lastModifiedBy"),
  title: dublinCore("title"),
  subject: dublinCore("subject"),
  keywords: coreProperty("keywords"),
  description: dublinCore("description"),
  company: { part: "extended", localName: "Company" },
  manager: { part: "extended", localName: "Manager" },
} as const satisfies Record<DocumentPropertyName, PropertySpec>;

export type DocumentPropertyValues = Record<
  DocumentPropertyName,
  string | null
>;

/** One property a write changes, with its value before and after. */
export type DocumentPropertyChange = {
  property: DocumentPropertyName;
  part: string;
  from: string | null;
  to: string | null;
};

export type DocumentPropertiesReport = {
  /** Every property's value before any change; `null` when none is stated. */
  properties: DocumentPropertyValues;
  /** The dates the core part states; reported, never written. */
  created: string | null;
  modified: string | null;
  /** What the given values change, in property order; absent for a read. */
  changes?: DocumentPropertyChange[];
};

type PropertySetting = Partial<DocumentPropertyValues>;

const invalidInput = (message: string): FolioCliError =>
  cliError({ code: FOLIO_CLI_ERROR_CODES.invalidInput, message });

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isPropertyName = (value: string): value is DocumentPropertyName =>
  DOCUMENT_PROPERTY_NAMES.some((name) => name === value);

const settingFrom = (
  value: unknown,
): Result<PropertySetting | null, FolioCliError> => {
  if (value === undefined) return Result.ok(null);
  const expected = `set must map one or more of ${DOCUMENT_PROPERTY_NAMES.join(", ")} to a string or null.`;
  if (!isRecord(value) || Object.keys(value).length === 0) {
    return Result.err(invalidInput(expected));
  }
  const setting: PropertySetting = {};
  for (const [key, entry] of Object.entries(value)) {
    if (!isPropertyName(key)) {
      return Result.err(
        invalidInput(`set names ${JSON.stringify(key)}; ${expected}`),
      );
    }
    if (entry !== null && typeof entry !== "string") {
      return Result.err(
        invalidInput(`set.${key} must be a string or null; ${expected}`),
      );
    }
    if (entry !== null && hasIllegalXmlCharacters(entry)) {
      return Result.err(
        invalidInput(`set.${key} holds a character XML cannot represent.`),
      );
    }
    setting[key] = entry;
  }
  return Result.ok(setting);
};

/** The text an element holds. */
const textOf = (element: XmlElement): string =>
  (element.elements ?? [])
    .map((node) => {
      if (node.type === "text") return String(node.text ?? "");
      if (node.type === "cdata") return node.cdata ?? "";
      return "";
    })
    .join("");

/** A properties part: its name, and its root once it exists. */
type PropertyPart = { name: string; root: XmlElement | null };

const malformedPart = (part: string, detail: string): FolioCliError =>
  cliError({
    code: FOLIO_CLI_ERROR_CODES.invalidDocument,
    message: `The package part ${part} could not be read: ${detail}`,
  });

/** The part the package relates for `kind`, with its root when present. */
const relatedPart = (
  pkg: OoxmlPackage,
  kind: PropertyPartKind,
): Result<PropertyPart | null, FolioCliError> => {
  const relationships = pkg.relationships("");
  if (relationships.isErr()) return Result.err(relationships.error);
  const { relationship, rootName, rootNamespaces } = PROPERTY_PARTS[kind];
  const name = relationships.value.find(
    ({ type, part }) => type === relationship && part !== null,
  )?.part;
  if (name === undefined || name === null) return Result.ok(null);
  const root = pkg.root(name);
  if (root.isErr()) return Result.err(root.error);
  if (root.value !== null && !isElement(root.value, rootNamespaces, rootName)) {
    return Result.err(
      malformedPart(
        name,
        `its root is not ${rootName} in ${[...rootNamespaces].join(" or ")}`,
      ),
    );
  }
  return Result.ok({ name, root: root.value });
};

/** Whether `element` is the element `spec` names, in the part `root` heads. */
const matches = (
  element: XmlElement,
  spec: PropertySpec,
  root: XmlElement,
): boolean => {
  switch (spec.part) {
    case "core":
      return isElement(element, new Set([spec.namespace]), spec.localName);
    case "extended":
      return (
        isElement(element, EXTENDED_PROPERTIES, spec.localName) &&
        element.namespaceUri === root.namespaceUri
      );
    default: {
      const unreachable: never = spec;
      return panic("Unhandled property part", { unreachable });
    }
  }
};

/** The value of the first child of `root` that `matcher` selects. */
const valueIn = (
  root: XmlElement | null,
  matcher: (element: XmlElement) => boolean,
): string | null => {
  if (root === null) return null;
  const element = childElements(root).find(matcher);
  return element === undefined ? null : textOf(element);
};

const XMLNS_PREFIX = "xmlns:";

/**
 * The qualified name of `localName` in `namespace` under `root`: spelled
 * with the prefix the root binds to the namespace, or with a new
 * declaration on the root (`preferred`, or the first free variant of it).
 */
const qualifiedName = (
  root: XmlElement,
  namespace: string,
  preferred: string,
  localName: string,
): string => {
  const attributes = root.attributes ?? {};
  for (const [attribute, value] of Object.entries(attributes)) {
    if (value !== namespace) continue;
    if (attribute === "xmlns") return localName;
    if (attribute.startsWith(XMLNS_PREFIX)) {
      return `${attribute.slice(XMLNS_PREFIX.length)}:${localName}`;
    }
  }
  let prefix = preferred;
  for (
    let index = 1;
    Object.hasOwn(attributes, `${XMLNS_PREFIX}${prefix}`);
    index += 1
  ) {
    prefix = `${preferred}${String(index)}`;
  }
  root.attributes = { ...attributes, [`${XMLNS_PREFIX}${prefix}`]: namespace };
  return `${prefix}:${localName}`;
};

/** A new empty element in `namespace`, resolving like a parsed one. */
const createElement = (
  root: XmlElement,
  name: string,
  namespace: string,
): XmlElement => {
  const element: XmlElement = { type: "element", name, elements: [] };
  Object.defineProperty(element, "namespaceUri", {
    value: namespace,
    enumerable: false,
  });
  Object.defineProperty(element, "namespaceScope", {
    value: root.namespaceScope,
    enumerable: false,
  });
  return element;
};

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** Whether the main document is spelled in the Strict profile. */
const isStrict = (pkg: OoxmlPackage): Result<boolean, FolioCliError> => {
  const main = mainDocumentPart(pkg);
  if (main.isErr()) return Result.err(main.error);
  if (main.value === null) return Result.ok(false);
  return pkg
    .root(main.value)
    .map((root) => root?.namespaceUri === WORDPROCESSINGML_STRICT);
};

const emptyPartXml = (kind: PropertyPartKind, strict: boolean): string => {
  switch (kind) {
    case "core":
      return `${XML_DECLARATION}<cp:coreProperties xmlns:cp="${CORE_PROPERTIES}" xmlns:dc="${DUBLIN_CORE}"></cp:coreProperties>`;
    case "extended":
      return `${XML_DECLARATION}<Properties xmlns="${strict ? EXTENDED_STRICT : EXTENDED_TRANSITIONAL}"></Properties>`;
    default: {
      const unreachable: never = kind;
      return panic("Unhandled property part", { unreachable });
    }
  }
};

/**
 * The root of the `kind` part, created when the package has none: at the
 * part a dangling relationship names, or at the conventional name with a
 * new package relationship. An entry already at the conventional name that
 * no relationship names is refused rather than adopted: it is not a
 * properties part, and writing over it would hide what it held.
 */
const ensurePart = (
  pkg: OoxmlPackage,
  kind: PropertyPartKind,
  existing: PropertyPart | null,
): Result<{ name: string; root: XmlElement }, FolioCliError> => {
  if (existing !== null && existing.root !== null) {
    return Result.ok({ name: existing.name, root: existing.root });
  }
  const {
    name: conventional,
    relationship,
    contentType,
  } = PROPERTY_PARTS[kind];
  const name = existing?.name ?? conventional;
  const unrelated = existing === null ? pkg.find(name) : undefined;
  if (unrelated !== undefined) {
    return Result.err(
      cliError({
        code: FOLIO_CLI_ERROR_CODES.invalidDocument,
        message: `The package holds ${unrelated}, but no package relationship names it as the ${kind} properties part.`,
        hint: "Relate the part or remove it, then set the properties again.",
      }),
    );
  }
  const strict = isStrict(pkg);
  if (strict.isErr()) return Result.err(strict.error);
  const created = pkg.create(
    name,
    emptyPartXml(kind, strict.value),
    contentType,
  );
  if (created.isErr()) return Result.err(created.error);
  if (existing === null) {
    const related = pkg.relate("", relationship, name);
    if (related.isErr()) return Result.err(related.error);
  }
  const root = pkg.root(name);
  if (root.isErr()) return Result.err(root.error);
  return root.value === null
    ? Result.err(malformedPart(name, "it could not be created"))
    : Result.ok({ name, root: root.value });
};

/** Set (or, with `null`, remove) one property in its part's root. */
const writeProperty = (
  root: XmlElement,
  spec: PropertySpec,
  value: string | null,
): void => {
  const matcher = (element: XmlElement): boolean =>
    matches(element, spec, root);
  const children = root.elements ?? [];
  const first = children.find(
    (node) => node.type === "element" && matcher(node),
  );
  // Later duplicates go with a set as with a removal: one value remains.
  root.elements = children.filter(
    (node) =>
      node.type !== "element" ||
      !matcher(node) ||
      (value !== null && node === first),
  );
  if (value === null) return;
  const text: XmlElement[] =
    value === "" ? [] : [{ type: "text", text: value }];
  if (first !== undefined) {
    first.elements = text;
    return;
  }
  const namespace =
    spec.part === "core"
      ? spec.namespace
      : (root.namespaceUri ?? EXTENDED_TRANSITIONAL);
  const element = createElement(
    root,
    qualifiedName(
      root,
      namespace,
      spec.part === "core" ? spec.prefix : "ep",
      spec.localName,
    ),
    namespace,
  );
  element.elements = text;
  root.elements.push(element);
};

const dcterms = (root: XmlElement | null, localName: string): string | null =>
  valueIn(root, (element) =>
    isElement(element, new Set([DCMI_TERMS]), localName),
  );

/** Report the document properties and, given `set`, write it. */
export const setDocumentProperties = (
  pkg: OoxmlPackage,
  args: Readonly<Record<string, unknown>>,
): Result<DocumentPropertiesReport, FolioCliError> => {
  const setting = settingFrom(args["set"]);
  if (setting.isErr()) return Result.err(setting.error);
  const core = relatedPart(pkg, "core");
  if (core.isErr()) return Result.err(core.error);
  const extended = relatedPart(pkg, "extended");
  if (extended.isErr()) return Result.err(extended.error);
  const parts: Record<PropertyPartKind, PropertyPart | null> = {
    core: core.value,
    extended: extended.value,
  };

  const read = (property: DocumentPropertyName): string | null => {
    const spec: PropertySpec = PROPERTY_SPECS[property];
    const root = parts[spec.part]?.root ?? null;
    return valueIn(root, (element) =>
      root === null ? false : matches(element, spec, root),
    );
  };
  const coreRoot = core.value?.root ?? null;
  const report: DocumentPropertiesReport = {
    properties: {
      creator: read("creator"),
      lastModifiedBy: read("lastModifiedBy"),
      title: read("title"),
      subject: read("subject"),
      keywords: read("keywords"),
      description: read("description"),
      company: read("company"),
      manager: read("manager"),
    },
    created: dcterms(coreRoot, "created"),
    modified: dcterms(coreRoot, "modified"),
  };
  if (setting.value === null) return Result.ok(report);

  const changes: DocumentPropertyChange[] = [];
  for (const property of DOCUMENT_PROPERTY_NAMES) {
    const to = setting.value[property];
    if (to === undefined) continue;
    const from = report.properties[property];
    if (from === to) continue;
    const spec: PropertySpec = PROPERTY_SPECS[property];
    const part = ensurePart(pkg, spec.part, parts[spec.part]);
    if (part.isErr()) return Result.err(part.error);
    parts[spec.part] = part.value;
    writeProperty(part.value.root, spec, to);
    pkg.touch(part.value.name);
    changes.push({ property, part: part.value.name, from, to });
  }
  return Result.ok({ ...report, changes });
};

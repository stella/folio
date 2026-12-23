import { panic } from "better-result";

import {
  IMPORTED_ID_COLLISION_KINDS,
  type ImportedIdCollisionKind,
  PARSE_WARNING_CODES,
} from "@stll/docx-core/model";
import type { scanStreamingXmlElements } from "@stll/docx-core/xml";
import { resolveNamespaceUri } from "@stll/docx-core/xml/namespaces";

import { canonicalHexId } from "../utils/hexId";
import type { PackageXmlScan } from "./packageXmlScan";
import {
  commentParaIdAttribute,
  paraIdAttribute,
  textIdAttribute,
} from "./paraIdAttribute";
import type { ParseContext } from "./parseContext";
import { REVISION_ELEMENT_NAMES } from "./revisionIdNormalization";
import { OOXML_NAMESPACES } from "./serializer/partNamespaces";
import { toTransitionalNamespaceUri } from "./transitionalSpelling";
import {
  getLocalName,
  getNamespaceUri,
  NAMESPACES,
  type XmlElement,
} from "./xmlParser";

const WORD_2010_NAMESPACE =
  "http://schemas.microsoft.com/office/word/2010/wordml";
const PACKAGE_RELATIONSHIP_NAMESPACE =
  "http://schemas.openxmlformats.org/package/2006/relationships";

type CollisionRule = {
  kind: ImportedIdCollisionKind;
  scope: "part" | "package";
  sites: readonly { namespace: string; elements: ReadonlySet<string> }[];
  attribute: string;
  attributeNamespace: string | null;
  encoding: "decimal" | "hex" | "string";
};

const paragraphIdentityForKind = (
  kind: ImportedIdCollisionKind,
  element: XmlElement,
) => {
  switch (kind) {
    case IMPORTED_ID_COLLISION_KINDS.paraId:
      return element.name !== undefined && getLocalName(element.name) === "p"
        ? paraIdAttribute(element)
        : commentParaIdAttribute(element);
    case IMPORTED_ID_COLLISION_KINDS.textId:
      return textIdAttribute(element);
    default:
      return undefined;
  }
};

/** Definition sites only: paired markers and references never claim an identity. */
export const IMPORTED_ID_COLLISION_REGISTRY: {
  readonly bookmark: {
    readonly kind: "bookmark";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "id";
    readonly attributeNamespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly encoding: "decimal";
  };
  readonly comment: {
    readonly kind: "comment";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "id";
    readonly attributeNamespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly encoding: "decimal";
  };
  readonly footnote: {
    readonly kind: "footnote";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "id";
    readonly attributeNamespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly encoding: "decimal";
  };
  readonly endnote: {
    readonly kind: "endnote";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "id";
    readonly attributeNamespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly encoding: "decimal";
  };
  readonly revision: {
    readonly kind: "revision";
    readonly scope: "package";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "id";
    readonly attributeNamespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly encoding: "decimal";
  };
  readonly paraId: {
    readonly kind: "paraId";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
      {
        readonly namespace: "http://schemas.microsoft.com/office/word/2012/wordml";
        readonly elements: Set<string>;
      },
      {
        readonly namespace: string;
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "paraId";
    readonly attributeNamespace: "http://schemas.microsoft.com/office/word/2010/wordml";
    readonly encoding: "hex";
  };
  readonly textId: {
    readonly kind: "textId";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "textId";
    readonly attributeNamespace: "http://schemas.microsoft.com/office/word/2010/wordml";
    readonly encoding: "hex";
  };
  readonly numId: {
    readonly kind: "numId";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "numId";
    readonly attributeNamespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly encoding: "decimal";
  };
  readonly abstractNumId: {
    readonly kind: "abstractNumId";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "abstractNumId";
    readonly attributeNamespace: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    readonly encoding: "decimal";
  };
  readonly drawing: {
    readonly kind: "drawing";
    readonly scope: "package";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "id";
    readonly attributeNamespace: null;
    readonly encoding: "decimal";
  };
  readonly relationship: {
    readonly kind: "relationship";
    readonly scope: "part";
    readonly sites: readonly [
      {
        readonly namespace: "http://schemas.openxmlformats.org/package/2006/relationships";
        readonly elements: Set<string>;
      },
    ];
    readonly attribute: "Id";
    readonly attributeNamespace: null;
    readonly encoding: "string";
  };
} = {
  bookmark: {
    kind: IMPORTED_ID_COLLISION_KINDS.bookmark,
    scope: "part",
    sites: [{ namespace: NAMESPACES.w, elements: new Set(["bookmarkStart"]) }],
    attribute: "id",
    attributeNamespace: NAMESPACES.w,
    encoding: "decimal",
  },
  comment: {
    kind: IMPORTED_ID_COLLISION_KINDS.comment,
    scope: "part",
    sites: [{ namespace: NAMESPACES.w, elements: new Set(["comment"]) }],
    attribute: "id",
    attributeNamespace: NAMESPACES.w,
    encoding: "decimal",
  },
  footnote: {
    kind: IMPORTED_ID_COLLISION_KINDS.footnote,
    scope: "part",
    sites: [{ namespace: NAMESPACES.w, elements: new Set(["footnote"]) }],
    attribute: "id",
    attributeNamespace: NAMESPACES.w,
    encoding: "decimal",
  },
  endnote: {
    kind: IMPORTED_ID_COLLISION_KINDS.endnote,
    scope: "part",
    sites: [{ namespace: NAMESPACES.w, elements: new Set(["endnote"]) }],
    attribute: "id",
    attributeNamespace: NAMESPACES.w,
    encoding: "decimal",
  },
  revision: {
    kind: IMPORTED_ID_COLLISION_KINDS.revision,
    scope: "package",
    sites: [{ namespace: NAMESPACES.w, elements: REVISION_ELEMENT_NAMES }],
    attribute: "id",
    attributeNamespace: NAMESPACES.w,
    encoding: "decimal",
  },
  paraId: {
    kind: IMPORTED_ID_COLLISION_KINDS.paraId,
    scope: "part",
    sites: [
      { namespace: NAMESPACES.w, elements: new Set(["p"]) },
      { namespace: NAMESPACES.w15, elements: new Set(["commentEx"]) },
      {
        namespace: OOXML_NAMESPACES.w16cex.uri,
        elements: new Set(["comment"]),
      },
    ],
    attribute: "paraId",
    attributeNamespace: WORD_2010_NAMESPACE,
    encoding: "hex",
  },
  textId: {
    kind: IMPORTED_ID_COLLISION_KINDS.textId,
    scope: "part",
    sites: [{ namespace: NAMESPACES.w, elements: new Set(["p"]) }],
    attribute: "textId",
    attributeNamespace: WORD_2010_NAMESPACE,
    encoding: "hex",
  },
  numId: {
    kind: IMPORTED_ID_COLLISION_KINDS.numId,
    scope: "part",
    sites: [{ namespace: NAMESPACES.w, elements: new Set(["num"]) }],
    attribute: "numId",
    attributeNamespace: NAMESPACES.w,
    encoding: "decimal",
  },
  abstractNumId: {
    kind: IMPORTED_ID_COLLISION_KINDS.abstractNumId,
    scope: "part",
    sites: [{ namespace: NAMESPACES.w, elements: new Set(["abstractNum"]) }],
    attribute: "abstractNumId",
    attributeNamespace: NAMESPACES.w,
    encoding: "decimal",
  },
  drawing: {
    kind: IMPORTED_ID_COLLISION_KINDS.drawing,
    scope: "package",
    sites: [{ namespace: NAMESPACES.wp, elements: new Set(["docPr"]) }],
    attribute: "id",
    attributeNamespace: null,
    encoding: "decimal",
  },
  relationship: {
    kind: IMPORTED_ID_COLLISION_KINDS.relationship,
    scope: "part",
    sites: [
      {
        namespace: PACKAGE_RELATIONSHIP_NAMESPACE,
        elements: new Set(["Relationship"]),
      },
    ],
    attribute: "Id",
    attributeNamespace: null,
    encoding: "string",
  },
} as const satisfies Record<ImportedIdCollisionKind, CollisionRule>;

const COLLISION_RULES = Object.values(IMPORTED_ID_COLLISION_REGISTRY);
const IDENTITY_NAMES = new Set(COLLISION_RULES.map((rule) => rule.attribute));

// XML names are literal even when values contain references. A match only
// admits a part to the namespace-aware scan, including any false positives.
const IDENTITY_ASSIGNMENT = new RegExp(
  `(?:${[...IDENTITY_NAMES].map((name) => name.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")).join("|")})\\s*=`,
  "u",
);

/**
 * The rules naming each element local name, in registry order, each with the
 * namespaces it names that local name in: most elements of a part are named by
 * no rule, and are passed over without resolving their namespace.
 */
const RULES_BY_LOCAL_NAME: ReadonlyMap<
  string,
  readonly { rule: CollisionRule; namespaces: ReadonlySet<string> }[]
> = (() => {
  const index = new Map<
    string,
    { rule: CollisionRule; namespaces: Set<string> }[]
  >();
  for (const rule of COLLISION_RULES) {
    for (const site of rule.sites) {
      for (const localName of site.elements) {
        let rules = index.get(localName);
        if (rules === undefined) {
          rules = [];
          index.set(localName, rules);
        }
        let entry = rules.find((candidate) => candidate.rule === rule);
        if (entry === undefined) {
          entry = { rule, namespaces: new Set() };
          rules.push(entry);
        }
        entry.namespaces.add(site.namespace);
      }
    }
  }
  return index;
})();

const normalizedIdentity = (
  value: string,
  encoding: CollisionRule["encoding"],
): string | undefined => {
  if (encoding === "string") return value;
  if (encoding === "hex")
    return /^[0-9a-f]{8}$/iu.test(value) ? value.toUpperCase() : undefined;
  const spelling = value.trim();
  if (!/^[+-]?\d+$/u.test(spelling)) return undefined;
  const digits = spelling.replace(/^[+-]?0*/u, "");
  return digits === ""
    ? "0"
    : `${spelling.startsWith("-") ? "-" : ""}${digits}`;
};

/** A start tag as the readers of its identities take it. */
export type IdentityTag = Pick<
  Parameters<Parameters<typeof scanStreamingXmlElements>[1]>[0],
  "element" | "attributeValueSpans"
> & {
  /** The element's local name, resolved once for all of them. */
  localName: string;
};

/** One definition a rule reads, with where its value stands in the part. */
export type ImportedIdDefinition = {
  readonly kind: ImportedIdCollisionKind;
  readonly scope: CollisionRule["scope"];
  readonly element: string;
  readonly identity: string;
  readonly value: string;
  readonly offset: number;
};

/** Whether a part may define an identity; one that may not needs no reading. */
export const mayDefineImportedIds = (xml: string): boolean =>
  IDENTITY_ASSIGNMENT.test(xml);

/** Whether {@link importedIdDefinitions} reads where this attribute stands. */
export const isImportedIdAttribute = ({
  elementLocalName,
  attributeName,
}: {
  elementLocalName: string;
  attributeName: string;
}): boolean =>
  RULES_BY_LOCAL_NAME.get(elementLocalName)?.some(
    ({ rule }) => rule.attribute === getLocalName(attributeName),
  ) ?? false;

const NO_DEFINITIONS: readonly ImportedIdDefinition[] = [];

/** The identities an element defines, one at most by each rule. */
export const importedIdDefinitions = ({
  element,
  localName,
  attributeValueSpans,
}: IdentityTag): readonly ImportedIdDefinition[] => {
  const candidates = RULES_BY_LOCAL_NAME.get(localName);
  if (candidates === undefined || element.name === undefined)
    return NO_DEFINITIONS;
  const namespace = toTransitionalNamespaceUri(getNamespaceUri(element) ?? "");
  const definitions: ImportedIdDefinition[] = [];
  for (const { rule, namespaces } of candidates) {
    const kind = rule.kind;
    if (!namespaces.has(namespace)) continue;
    const paragraphIdentity = paragraphIdentityForKind(kind, element);
    for (const [name, rawValue] of Object.entries(element.attributes ?? {})) {
      if (getLocalName(name) !== rule.attribute || rawValue === undefined)
        continue;
      const colon = name.indexOf(":");
      const attributeNamespace =
        colon < 0
          ? null
          : toTransitionalNamespaceUri(
              resolveNamespaceUri(
                element.namespaceScope,
                name.slice(0, colon),
              ) ?? "",
            );
      const value = String(rawValue);
      if (rule.encoding === "hex") {
        if (canonicalHexId(value) !== paragraphIdentity) continue;
      } else if (attributeNamespace !== rule.attributeNamespace) continue;
      const identity = normalizedIdentity(value, rule.encoding);
      if (identity === undefined) continue;
      const span = attributeValueSpans.get(name);
      if (span === undefined) panic("Missing imported identity source span");
      definitions.push({
        kind,
        scope: rule.scope,
        element: element.name,
        identity,
        value,
        offset: span.start,
      });
      break;
    }
  }
  return definitions;
};

/** Reports repeated source definitions without changing the package or choosing a winner. */
export const diagnoseImportedIdCollisions = (
  { parts }: Pick<PackageXmlScan, "parts">,
  context: ParseContext,
): void => {
  const packageSeen = new Map<string, { part: string; offset: number }>();
  for (const [part, { idDefinitions }] of parts) {
    if (idDefinitions.length === 0) continue;
    const partSeen = new Map<string, { part: string; offset: number }>();
    const scoped = context.scoped({ part });
    for (const definition of idDefinitions) {
      const { kind, offset } = definition;
      const seen = definition.scope === "package" ? packageSeen : partSeen;
      const key = `${kind}:${definition.identity}`;
      const first = seen.get(key);
      if (first === undefined) {
        seen.set(key, { part, offset });
        continue;
      }
      scoped.warn({
        code: PARSE_WARNING_CODES.duplicateImportedId,
        identityKind: kind,
        element: definition.element,
        at: `offset ${offset}`,
        value: definition.value,
        detail: `${kind} identity repeats the definition at offset ${first.offset} in ${first.part}.`,
      });
    }
  }
};

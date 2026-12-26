/**
 * One rule for what an attribute may be named: a record admission accepts is
 * one a save writes and the save's output check passes, and a record a read
 * keeps is one admission accepts, so an op that carries it back (an undo)
 * applies.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  isWritablePreservedAttribute,
  type PreservedAttribute,
} from "@stll/docx-core/model";
import { wellFormedXmlIssue, wellFormedXmlIssues } from "@stll/docx-core/xml";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  attributeRemainder,
  serializePreservedAttributes,
} from "./attributeRemainder";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import { parseXmlDocument, resolveAttributeNamespaceUri } from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const VENDOR = "urn:vendor";
const ROOT_BINDINGS = `xmlns:w="${W}" xmlns:x="${VENDOR}"`;

/** Characters from each class the XML name rules tell apart. */
const NAME_UNITS = [
  "a",
  "Z",
  "_",
  "1",
  "-",
  ".",
  ":",
  "\u00b7",
  "\u0300",
  "\u0660",
  "\u0e01",
  "\u037e",
  "\u2000",
  "\u2160",
  "\u3000",
  "\u4e00",
  "\u{1f600}",
  "\u{10000}",
] as const;

const nameArbitrary = fc.oneof(
  fc.string({
    unit: fc.constantFrom(...NAME_UNITS),
    minLength: 1,
    maxLength: 4,
  }),
  fc.constantFrom(
    "constructor",
    "__proto__",
    "toString",
    "valueOf",
    "xmlns",
    "\u2160",
  ),
);

const NAMESPACES = {
  none: "none",
  canonical: "canonical",
  foreign: "foreign",
  unbound: "unbound",
} as const;

const recordFor = (
  namespace: (typeof NAMESPACES)[keyof typeof NAMESPACES],
  name: string,
): PreservedAttribute => {
  switch (namespace) {
    case NAMESPACES.none:
    case NAMESPACES.unbound:
      return { name, value: "1" };
    case NAMESPACES.canonical:
      return { namespace: W, name, value: "1" };
    case NAMESPACES.foreign:
      return {
        namespace: VENDOR,
        name,
        value: "1",
        foreignNamespace: { preferredPrefix: "x", compatibility: "required" },
      };
    default:
      return namespace satisfies never;
  }
};

const spellingFor = (
  namespace: (typeof NAMESPACES)[keyof typeof NAMESPACES],
  name: string,
): string => {
  switch (namespace) {
    case NAMESPACES.none:
      return name;
    case NAMESPACES.canonical:
      return `w:${name}`;
    case NAMESPACES.foreign:
      return `x:${name}`;
    case NAMESPACES.unbound:
      return `y:${name}`;
    default:
      return namespace satisfies never;
  }
};

test("whatever admission accepts, a save writes and the output check passes", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom(...Object.values(NAMESPACES)),
      nameArbitrary,
      (namespace, name) => {
        const record = recordFor(namespace, name);
        if (!isWritablePreservedAttribute(record)) return;
        const written = serializePreservedAttributes([], [record]).join(" ");
        const xml = `<w:p ${ROOT_BINDINGS} ${written}/>`;
        const issue = wellFormedXmlIssue(xml, {
          namespaces: "require-bound-prefixes",
        });
        if (issue !== null)
          throw new Error(`Admitted ${JSON.stringify(record)}; ${issue}`);
      },
    ),
    {
      id: "attribute-names-admitted-are-written",
      numRuns: 300,
      examples: [[NAMESPACES.none, "constructor"]],
    },
  );
});

test("resolved attributes satisfy admission and unresolved ones retain their local name", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom(...Object.values(NAMESPACES)),
      nameArbitrary,
      (namespace, name) => {
        // The reader's own read: what it refuses, it keeps nothing of.
        const element = parseXmlDocument(
          `<w:p ${ROOT_BINDINGS} ${spellingFor(namespace, name)}="1"/>`,
        );
        if (element === null) return;
        const spelling = spellingFor(namespace, name);
        const records =
          attributeRemainder({ element, modelled: new Set() }) ?? [];
        const qualified = /^[^:]+:[^:]+$/u.test(spelling);
        if (
          qualified &&
          !spelling.startsWith("xmlns:") &&
          resolveAttributeNamespaceUri(element, spelling) === undefined
        ) {
          const local = {
            name: spelling.slice(spelling.indexOf(":") + 1),
            value: "1",
          };
          expect(records).toEqual(
            isWritablePreservedAttribute(local) ? [local] : [],
          );
        }
        for (const record of records) {
          expect(record.name).not.toBe("");
          expect(isWritablePreservedAttribute(record)).toBe(true);
          const written = serializePreservedAttributes([], [record]).join(" ");
          expect(
            wellFormedXmlIssue(`<w:p ${ROOT_BINDINGS} ${written}/>`, {
              namespaces: "require-bound-prefixes",
            }),
          ).toBeNull();
        }
      },
    ),
    {
      id: "attribute-names-read-are-admitted",
      numRuns: 300,
      // A letter number XML takes as a name start.
      examples: [
        [NAMESPACES.foreign, "\u2160"],
        [NAMESPACES.none, "::"],
      ],
    },
  );
});

test("inherited scopes and explicit declarations give identical namespace issues", async () => {
  const branch = fc.record({
    depth: fc.integer({ min: 1, max: 5 }),
    element: fc.constantFrom("a:item", "b:item", "missing:item", "item"),
    list: fc.constantFrom("Ignorable", "MustUnderstand"),
    value: fc.constantFrom("a b", "a&#x20;missing", "unknown", "b"),
    rebind: fc.boolean(),
  });
  await assertProperty(
    fc.property(
      fc.array(branch, { minLength: 1, maxLength: 6 }),
      (branches) => {
        const render = (declaration: string) => {
          const children = branches
            .map(
              ({ depth, element, list, value, rebind }) =>
                `<node${rebind ? ' xmlns:b="urn:other"' : declaration}>${`<level${declaration}>`.repeat(depth)}<${element}${declaration} mc:${list}="${value}" a:k="1" b:k="2"/>${"</level>".repeat(depth)}</node>`,
            )
            .join("");
          return `<root xmlns:a="urn:x" xmlns:b="urn:x" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">${children}<leaf${declaration} a:k="1" b:k="2" mc:MustUnderstand="unbound"/></root>`;
        };
        const options = { namespaces: "require-bound-prefixes" } as const;
        const inherited = wellFormedXmlIssues(render(""), options);
        // An unused local declaration forces the full namespace path at every level.
        expect(inherited).toEqual(
          wellFormedXmlIssues(render(' xmlns:extra="urn:unused"'), options),
        );
        expect(inherited).toContain("an unbound namespace prefix unbound");
        expect(inherited).toContain("the repeated expanded attribute b:k");
      },
    ),
    { id: "inherited-namespace-verdict", numRuns: 100 },
  );
});

test.each(["::", "y:1a", "y:a:b"])(
  "a source attribute named %s stays only on a replayed paragraph",
  async (spelling) => {
    const part = "word/document.xml";
    const zip = await ZipArchive.read(await createEmptyDocx());
    const first = `<w:p  ${spelling}="1"><w:r><w:t>first</w:t></w:r></w:p>`;
    zip.set(
      part,
      `<w:document ${ROOT_BINDINGS}><w:body>${first}<w:p><w:r><w:t>second</w:t></w:r></w:p></w:body></w:document>`,
    );
    const bytes = await zip.generate();
    for (const index of [1, 0]) {
      const doc = await parseDocx(bytes.buffer, { preloadFonts: false });
      const p = doc.package.document.content.at(index);
      if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
      p.formatting = { spaceAfter: 120 };
      const saved = await ZipArchive.read(
        await repackDocx(doc, { bodyAuthority: "canonical" }),
      );
      const xml = await saved.entry(part)?.text();
      if (!xml) throw new TypeError("Expected document");
      expect(xml).toContain('w:after="120"');
      if (index === 1) expect(xml).toContain(first);
      else {
        expect(xml).not.toContain(`${spelling}="1"`);
        expect(
          wellFormedXmlIssue(xml, { namespaces: "require-bound-prefixes" }),
        ).toBeNull();
      }
    }
  },
);

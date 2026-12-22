import { describe, expect, test } from "bun:test";

import {
  attributeRemainder,
  InvalidPreservedAttributeError,
  NO_MODELLED_ATTRIBUTES,
  serializePreservedAttributes,
} from "./attributeRemainder";
import { OOXML_NAMESPACES } from "./serializer/partNamespaces";
import { TRANSITIONAL_NAMESPACE_BY_STRICT_URI } from "./strictValueEncodings.gen";
import { parseXmlDocument } from "./xmlParser";

test("namespace binding projections stay outside every element's attribute remainder", () => {
  for (const name of ["p", "r", "tr", "sectPr"]) {
    for (const prefix of ["mc", "alias"]) {
      const node = parseXmlDocument(
        `<w:${name} xmlns:w="${OOXML_NAMESPACES.w.uri}" xmlns:${prefix}="${OOXML_NAMESPACES.mc.uri}" ${prefix}:Ignorable="w14" w:rsidR="00112233"/>`,
      );
      if (!node) throw new Error("Expected element");
      expect(
        attributeRemainder({ element: node, modelled: NO_MODELLED_ATTRIBUTES }),
      ).toEqual([
        { namespace: OOXML_NAMESPACES.w.uri, name: "rsidR", value: "00112233" },
      ]);
    }
  }
});

describe("preserved attribute serialization", () => {
  test("escapes a valid resolved attribute", () => {
    expect(
      serializePreservedAttributes([], [{ name: "vendorFlag", value: 'a&"b' }]),
    ).toEqual(['vendorFlag="a&amp;&quot;b"']);
  });

  test.each([
    { name: 'x="1"/><w:sectPr', value: "1" },
    { name: "xmlns", value: "urn:hostile" },
    { namespace: "urn:unbound", name: "flag", value: "1" },
  ])("rejects an attribute whose name cannot be emitted: %o", (attribute) => {
    expect(() => serializePreservedAttributes([], [attribute])).toThrow(
      InvalidPreservedAttributeError,
    );
  });
});

test("only writable local names survive an unresolved prefix", () => {
  const element = parseXmlDocument(
    '<p ext:flag="value" ext:mode="on" ext:constructor="1" ext:1="two"/>',
  );
  if (!element) throw new TypeError("Expected paragraph");
  // Unprefixed, the reader reserves constructor and 1 is no XML name.
  const records = attributeRemainder({ element, modelled: new Set(["mode"]) });
  expect(records).toEqual([{ name: "flag", value: "value" }]);
  expect(serializePreservedAttributes([], records)).toEqual(['flag="value"']);
});

test("every Strict namespace uses its Transitional attribute spelling", () => {
  for (const [strict, transitional] of TRANSITIONAL_NAMESPACE_BY_STRICT_URI) {
    const read = (uri: string) => {
      const element = parseXmlDocument(
        '<p xmlns:alias="' + uri + '" alias:flag="on"/>',
      );
      if (!element) throw new TypeError("Expected paragraph");
      return attributeRemainder({ element, modelled: NO_MODELLED_ATTRIBUTES });
    };
    const attributes = read(strict);
    expect(attributes?.at(0)?.namespace).toBe(transitional);
    expect(attributes).toEqual(read(transitional));
  }
});

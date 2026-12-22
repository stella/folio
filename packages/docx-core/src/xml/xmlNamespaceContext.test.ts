import { expect, test } from "bun:test";

import type { XmlElement } from "./xmlElement";
import {
  attachXmlNamespaceContext,
  resolveNamespaceUri,
} from "./xmlNamespaceContext";

test("an Ignorable attribute of another namespace leaves the compatibility one in force", () => {
  const compatibility = {
    "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "xmlns:foo": "urn:foo",
    "xmlns:x": "urn:x",
  };
  for (const attributes of [
    { ...compatibility, "mc:Ignorable": "x", "foo:Ignorable": "1" },
    { ...compatibility, "foo:Ignorable": "1", "mc:Ignorable": "x" },
  ])
    expect([
      ...(attachXmlNamespaceContext({ attributes }).ignorableUris ?? []),
    ]).toEqual(["urn:x"]);
});

test("only own namespace declarations contribute bindings", () => {
  const parent = attachXmlNamespaceContext({
    attributes: { xmlns: "urn:default", "xmlns:p": "urn:outer" },
  });
  let ordinaryReads = 0;
  const attributes = {
    get "p:id"() {
      ordinaryReads += 1;
      return "1";
    },
    "xmlns:q": "urn:local",
    xmlns: "",
  };
  Object.setPrototypeOf(attributes, { "xmlns:p": "urn:inherited" });
  const child: XmlElement = { name: "p:child", attributes };
  const scope = attachXmlNamespaceContext(child, parent);

  expect(ordinaryReads).toBe(0);
  expect(child.namespaceUri).toBe("urn:outer");
  expect(resolveNamespaceUri(scope, "")).toBe("");
  expect(resolveNamespaceUri(scope, "q")).toBe("urn:local");
  expect(resolveNamespaceUri(parent, "q")).toBeUndefined();
  expect(resolveNamespaceUri(parent, "")).toBe("urn:default");
});

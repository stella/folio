import { expect, test } from "bun:test";

import { patchNumberingDefinitions } from "./selectiveXmlPatch";
import {
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  parseXmlDocument,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const baseline = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
const current = baseline
  .replace("singleLevel", "multilevel")
  .replace(
    "</w:numbering>",
    '<w:abstractNum w:abstractNumId="2"/><w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>',
  );

test("unchanged definitions keep an aliased markup-compatibility part byte-exact", () => {
  const original = baseline
    .replace(
      "<w:numbering ",
      `<w:numbering xmlns:ve="http://schemas.openxmlformats.org/markup-compatibility/2006" `,
    )
    .replace("<w:abstractNum", "<!-- retained -->\n<w:abstractNum");
  expect(
    patchNumberingDefinitions({
      originalXml: original,
      baselineXml: baseline,
      currentXml: baseline,
    }),
  ).toBe(original);
});

for (const prefix of ["w", "n", ""] as const) {
  test(`numbering changes preserve bindings and definition order with prefix '${prefix}'`, () => {
    const original =
      prefix === ""
        ? baseline
            .replaceAll("w:", "")
            .replace("xmlns:w=", "xmlns=")
            .replaceAll('abstractNumId="', 'a:abstractNumId="')
            .replaceAll('numId="', 'a:numId="')
            .replaceAll('val="', 'a:val="')
            .replace("<numbering ", `<numbering xmlns:a="${W}" `)
        : baseline
            .replaceAll("w:", `${prefix}:`)
            .replace("xmlns:w=", `xmlns:${prefix}=`);
    const patched = patchNumberingDefinitions({
      originalXml: original,
      baselineXml: baseline,
      currentXml: current,
    });
    expect(patched).not.toBeNull();
    const root = parseXmlDocument(patched ?? "");
    if (!root) throw new Error("Expected numbering root");
    const definitions = getChildElements(root);
    expect(definitions.map((child) => getNamespaceUri(child))).toEqual([
      W,
      W,
      W,
      W,
    ]);
    expect(definitions.map((child) => getLocalName(child.name))).toEqual([
      "abstractNum",
      "abstractNum",
      "num",
      "num",
    ]);
    expect(
      definitions.map((child) =>
        getAttributeByNamespaceUri(
          child,
          WORDPROCESSINGML_NAMESPACE_URIS,
          getLocalName(child.name) === "num" ? "numId" : "abstractNumId",
        ),
      ),
    ).toEqual(["0", "2", "1", "3"]);
    expect(patched).toContain('val="multilevel"');
  });
}

const STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main";

test("a root attribute change replaces the kept one, matched by namespace and not by spelling", () => {
  const rooted = (attributes: string) =>
    baseline.replace("<w:numbering ", `<w:numbering ${attributes} `);
  const patchedRoot = (original: string, currentAttributes: string) => {
    const patched = patchNumberingDefinitions({
      originalXml: original,
      baselineXml: rooted('w:zq="1" w:zr="1"'),
      currentXml: rooted(currentAttributes),
    });
    return parseXmlDocument(patched ?? "")?.attributes;
  };
  for (const original of [
    rooted('w:zq="1" w:zr="1"')
      .replaceAll("w:", "n:")
      .replace(`xmlns:w="${W}"`, `xmlns:n="${W}"`),
    rooted('w:zq="1" w:zr="1"')
      .replaceAll("w:", "n:")
      .replace(`xmlns:w="${W}"`, `xmlns:n="${STRICT_W}"`),
  ]) {
    expect(patchedRoot(original, 'w:zq="2"')).toMatchObject({ "n:zq": "2" });
    const attributes = patchedRoot(original, 'w:zq="2"') ?? {};
    expect(
      Object.keys(attributes).filter((name) => name.endsWith(":zq")),
    ).toEqual(["n:zq"]);
    expect(Object.keys(attributes).some((name) => name.endsWith(":zr"))).toBe(
      false,
    );
  }
});

test("a new root attribute takes the kept root's prefix for its namespace, never one bound elsewhere", () => {
  const VENDOR = "urn:vendor";
  const withNewAttribute = baseline.replace(
    "<w:numbering ",
    '<w:numbering w:zq="new" ',
  );
  const originals = [
    // The kept root spells the namespace `n` and binds `w` to another.
    baseline
      .replaceAll("w:", "n:")
      .replace(
        `xmlns:w="${W}"`,
        `xmlns:n="${W}" xmlns:w="${VENDOR}" w:zq="old"`,
      ),
    // No prefix binds it: the root is in the default namespace.
    baseline
      .replaceAll("w:", "")
      .replace(`xmlns:w="${W}"`, `xmlns="${W}" xmlns:w="${VENDOR}" w:zq="old"`)
      .replaceAll(' abstractNumId="', ` xmlns:a="${W}" a:abstractNumId="`)
      .replaceAll(' numId="', ` xmlns:a="${W}" a:numId="`)
      .replaceAll(' val="', ` xmlns:a="${W}" a:val="`),
  ];
  for (const original of originals) {
    const patched = patchNumberingDefinitions({
      originalXml: original,
      baselineXml: baseline,
      currentXml: withNewAttribute,
    });
    const root = parseXmlDocument(patched ?? "");
    expect(getAttributeByNamespaceUri(root, new Set([VENDOR]), "zq")).toBe(
      "old",
    );
    expect(getAttributeByNamespaceUri(root, new Set([W]), "zq")).toBe("new");
  }
});

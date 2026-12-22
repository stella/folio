/**
 * A new document claims the foreign namespaces its style set carries.
 *
 * A style set is model records, so it can carry attributes in namespaces of
 * its own, under prefixes that collide across its parts. The new document
 * gives each namespace one prefix, as a read would, so its save keeps both.
 */
import { describe, expect, test } from "bun:test";

import { foreignAttributesOf } from "@stll/docx-core/model";

import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { createStellaStyleDocumentPreset } from "../style-sets/stellaStyle";
import { createEmptyDocument } from "./createDocument";

const FONTS_NAMESPACE = "urn:example:fonts";
const FONT_NAMESPACE = "urn:example:font";

describe("a new document's foreign namespaces", () => {
  test("one prefix per namespace across the style set's parts, its input untouched", async () => {
    const { styleSet } = createStellaStyleDocumentPreset();
    const fonts = structuredClone(styleSet.fontTable?.fonts ?? []);
    const first = fonts.at(0);
    if (first === undefined) throw new Error("the preset declares no font");
    first.preservedAttributes = [
      {
        namespace: FONT_NAMESPACE,
        name: "a",
        value: "font",
        foreignNamespace: { preferredPrefix: "x", compatibility: "ignorable" },
      },
    ];
    const supplied = {
      ...styleSet,
      fontTable: {
        fonts,
        preservedAttributes: [
          {
            namespace: FONTS_NAMESPACE,
            name: "a",
            value: "fonts",
            foreignNamespace: {
              preferredPrefix: "x",
              compatibility: "ignorable" as const,
            },
          },
        ],
      },
    };
    const before = structuredClone(supplied);
    const document = createEmptyDocument({ styleSet: supplied });
    expect(supplied).toEqual(before);
    const prefixes = [...(document.package.foreignNamespaces?.prefixes ?? [])];
    expect(prefixes.map(([, { uri }]) => uri).toSorted()).toEqual([
      FONT_NAMESPACE,
      FONTS_NAMESPACE,
    ]);
    expect(new Set(prefixes.map(([prefix]) => prefix)).size).toBe(2);

    const reread = await parseDocx(await createDocx(document), {
      preloadFonts: false,
    });
    expect(
      foreignAttributesOf(reread.package.fontTable)
        .map(({ namespace, value }) => `${namespace} ${value}`)
        .toSorted(),
    ).toEqual(
      [`${FONTS_NAMESPACE} fonts`, `${FONT_NAMESPACE} font`].toSorted(),
    );
  });
});

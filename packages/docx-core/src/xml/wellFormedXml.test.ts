import { describe, expect, spyOn, test } from "bun:test";

import {
  readXml,
  wellFormedXmlIssue,
  wellFormedXmlIssues,
} from "./streamingXmlParser";
import { FOLIO_XML_RESOURCE_LIMITS } from "./xmlResourceLimits";

const DECLARATION = '<?xml version="1.0" encoding="UTF-8"?>';

describe("wellFormedXmlIssue", () => {
  test("namespace checks compare expanded attribute names within each element", () => {
    const options = { namespaces: "require-bound-prefixes" } as const;
    for (const binding of ["urn:x", "urn:&#120;"]) {
      const root = `<root xmlns="urn:x" xmlns:a="urn:x" xmlns:b="${binding}">`;
      const repeated = `${root}<item a:k="1" b:k="2"/></root>`;
      expect(wellFormedXmlIssue(repeated)).toBeNull();
      expect(wellFormedXmlIssues(repeated, options)).toEqual([
        "the repeated expanded attribute b:k",
      ]);
      expect(
        wellFormedXmlIssues(
          `${root}<item a:k="1" k="2" b:j="3"/><item b:k="4"/><item a:k="5" b:k="6" xmlns:b="urn:y"/></root>`,
          options,
        ),
      ).toEqual([]);
    }
  });

  test("checks in-scope namespace prefixes when requested", () => {
    const options = { namespaces: "require-bound-prefixes" } as const;
    expect(
      wellFormedXmlIssue(
        '<root xmlns:p="urn:outer"><p:child xmlns:q="urn:inner" q:item="1" xml:space="preserve"/><p:next/></root>',
        options,
      ),
    ).toBeNull();
    expect(
      wellFormedXmlIssue('<p:root xmlns:p="urn:root" p:attr="1"/>', options),
    ).toBeNull();
    expect(wellFormedXmlIssue("<root><p:child/></root>")).toBeNull();
    expect(wellFormedXmlIssue("<root><p:child/></root>", options)).toBe(
      "an unbound namespace prefix p",
    );
    expect(
      wellFormedXmlIssue(
        '<root xmlns="urn:default"><child xmlns:p="urn:local"/><next p:item="1"/></root>',
        options,
      ),
    ).toBe("an unbound namespace prefix p");
  });

  test("checks each prefix a markup-compatibility list names", () => {
    const options = { namespaces: "require-bound-prefixes" } as const;
    const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    expect(
      wellFormedXmlIssue(
        `<root xmlns:c="${MC}" xmlns:p="urn:p" c:Ignorable="p" c:MustUnderstand=" p "/>`,
        options,
      ),
    ).toBeNull();
    expect(
      wellFormedXmlIssue(
        `<root xmlns:mc="${MC}" mc:Ignorable="p q" xmlns:p="urn:p"/>`,
        options,
      ),
    ).toBe("an unbound namespace prefix q");
    expect(
      wellFormedXmlIssue(
        `<root xmlns:mc="${MC}"><child mc:MustUnderstand="p"/><p:next xmlns:p="urn:p"/></root>`,
        options,
      ),
    ).toBe("an unbound namespace prefix p");
    // Only the compatibility namespace's attribute lists prefixes.
    expect(
      wellFormedXmlIssue(
        '<root xmlns:mc="urn:other" mc:Ignorable="q"/>',
        options,
      ),
    ).toBeNull();
    expect(
      wellFormedXmlIssue(`<root xmlns:mc="${MC}" mc:Ignorable="q"/>`),
    ).toBeNull();
  });

  test("reads a markup-compatibility list as XML decodes it, split on XML whitespace", () => {
    const options = { namespaces: "require-bound-prefixes" } as const;
    const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    const root = (list: string) =>
      `<root xmlns:mc="${MC}" xmlns:p="urn:p" xmlns:q="urn:q" mc:Ignorable="${list}"/>`;
    for (const list of ["p&#x20;q", "p&#9;q", "p&#xA;q", "p&#13;&#10;q"])
      expect(wellFormedXmlIssue(root(list), options)).toBeNull();
    expect(wellFormedXmlIssue(root("p&#x20;z"), options)).toBe(
      "an unbound namespace prefix z",
    );
    // A no-break space is no XML whitespace: the list names one prefix.
    expect(wellFormedXmlIssue(root("p\u00a0q"), options)).toBe(
      "an unbound namespace prefix p\u00a0q",
    );
  });

  test("lists every namespace issue, the first one included", () => {
    const options = { namespaces: "require-bound-prefixes" } as const;
    expect(
      wellFormedXmlIssues("<root><x:a/><y:b/><x:c/></root>", options),
    ).toEqual([
      "an unbound namespace prefix x",
      "an unbound namespace prefix y",
    ]);
    expect(wellFormedXmlIssues("<root><x:a/></root><more/>", options)).toEqual([
      "an unbound namespace prefix x",
      "more than one root element",
    ]);
    expect(wellFormedXmlIssues("<root/>", options)).toEqual([]);
  });

  test("admits only XML whitespace beside the root", () => {
    expect(wellFormedXmlIssue(`${DECLARATION}\n<a/>\r\n\t `)).toBeNull();
    expect(wellFormedXmlIssue(`\ufeff${DECLARATION}<a/>`)).toBeNull();
    for (const space of [" ", " ", "﻿"]) {
      expect(wellFormedXmlIssue(`<a/>${space}`)).not.toBeNull();
    }
  });

  test("refuses CDATA outside the root element, even when it holds nothing", () => {
    expect(wellFormedXmlIssue("<a><![CDATA[ ]]></a>")).toBeNull();
    expect(wellFormedXmlIssue("<![CDATA[ ]]><a/>")).not.toBeNull();
    expect(wellFormedXmlIssue("<a/><![CDATA[]]>")).not.toBeNull();
  });

  test("requires the declaration to carry a version", () => {
    expect(wellFormedXmlIssue("<?xml version='1.0'?><a/>")).toBeNull();
    expect(
      wellFormedXmlIssue('<?xml version="1.1" standalone="yes"?><a/>'),
    ).toBeNull();
    for (const declaration of [
      "<?xml?>",
      '<?xml encoding="UTF-8"?>',
      '<?xml version="2.0"?>',
      "<?xml version=\"1.0'?>",
      '<?xml versionx="1.0"?>',
    ]) {
      expect(wellFormedXmlIssue(`${declaration}<a/>`)).not.toBeNull();
    }
  });
});

describe("the nesting limit", () => {
  const nested = (depth: number, innermost: string): string => {
    const ancestors = depth - 1;
    return `${"<a>".repeat(ancestors)}${innermost}${"</a>".repeat(ancestors)}`;
  };
  const { maxDepth } = FOLIO_XML_RESOURCE_LIMITS;

  test("counts a self-closing element like an open one", () => {
    for (const innermost of ["<b/>", "<b></b>"]) {
      expect(
        readXml(nested(maxDepth, innermost), { conformance: "ooxml" }).status,
      ).toBe("parsed");
      expect(
        readXml(nested(maxDepth + 1, innermost), { conformance: "ooxml" })
          .status,
      ).toBe("rejected");
    }
  });
});

test("quoted attribute width does not add JavaScript character probes", () => {
  const read = (width: number) => {
    const left = 'text>"'.repeat(width);
    const right = "text>'".repeat(width);
    const xml = `<p left='${left}' right="${right}"><t/></p>`;
    const probes = spyOn(String.prototype, "charCodeAt");
    try {
      const parsed = readXml(xml, { conformance: "ooxml" });
      const work = probes.mock.calls.length;
      expect(parsed.status).toBe("parsed");
      if (parsed.status === "parsed") {
        const root = parsed.value.elements?.at(0);
        expect(root?.attributes).toEqual({ left, right });
        expect(root?.elements?.at(0)?.name).toBe("t");
      }
      return work;
    } finally {
      probes.mockRestore();
    }
  };
  expect(read(1024)).toBe(read(1));
  for (const xml of ['<p a="unclosed>text</p>', "<p a='unclosed>text</p>"]) {
    expect(readXml(xml, { conformance: "ooxml" }).status).toBe("rejected");
  }
});

test("verdict events expose decoded attributes and balanced namespace-resolved elements without changing issues", () => {
  const options = { namespaces: "require-bound-prefixes" } as const;
  const xml =
    '<r xmlns:t="urn:&#120;"><t:p t:key="&amp;lt;"><t:leaf/></t:p></r>';
  for (const input of [
    xml,
    xml + "<extra/>",
    "<x:a><y:b/></x:a>",
    "<a>&bad;</a>",
    "&#32;<a/>",
    '<x a="1" a="2"/>',
    '<x a="&lt;"/>',
  ]) {
    const events: string[] = [];
    const issues = wellFormedXmlIssues(input, {
      ...options,
      observe: {
        open: (element) =>
          events.push(
            `+${element.name} ${element.namespaceUri ?? ""} ${element.attributes?.["t:key"] ?? ""}`,
          ),
        close: (element) => events.push("-" + element.name),
      },
    });
    expect(issues).toEqual(wellFormedXmlIssues(input, options));
    if (input === xml)
      expect(events).toEqual([
        "+r  ",
        "+t:p urn:x &lt;",
        "+t:leaf urn:x ",
        "-t:leaf",
        "-t:p",
        "-r",
      ]);
  }
});

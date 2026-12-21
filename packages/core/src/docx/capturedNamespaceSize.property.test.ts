/**
 * Captured markup stays proportional to its input.
 *
 * A capture carries the namespace bindings it inherits so it replays on its
 * own. A declaration inherited by many captured children is copied into each,
 * so its width must not multiply without bound: a read either keeps what its
 * captures hold within a fixed multiple of its source, or refuses by naming the
 * bound. A read of ordinary declarations is never refused.
 */
import { Result } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { XmlResourceLimitError } from "@stll/docx-core/xml/limits";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { DocxParseError, parseDocx } from "./parser";
import { createEmptyDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W_NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const V_NAMESPACE = "urn:schemas-microsoft-com:vml";

/**
 * What a read may keep, stated here rather than read from the implementation:
 * every capture's own markup once, plus inherited declarations up to 32 times
 * the source and a 64 KiB floor, with room to spare.
 */
const retainedBound = (sourceCharacters: number): number =>
  40 * sourceCharacters + 128 * 1024;

const FOREIGN = "<x:a/>";

/**
 * Where the captured markup sits: each repeats its `unit` inside one
 * container of one part. The dispatched containers capture a foreign child
 * directly; a picture with a shape is kept whole, with the bindings it
 * inherits declared on its copy before the capture.
 */
const CONTAINERS = {
  body: { part: "document", unit: FOREIGN, wrap: (units: string) => units },
  paragraph: {
    part: "document",
    unit: FOREIGN,
    wrap: (units: string) => `<w:p>${units}</w:p>`,
  },
  run: {
    part: "document",
    unit: FOREIGN,
    wrap: (units: string) => `<w:p><w:r>${units}</w:r></w:p>`,
  },
  hyperlink: {
    part: "document",
    unit: FOREIGN,
    wrap: (units: string) =>
      `<w:p><w:hyperlink w:anchor="a">${units}</w:hyperlink></w:p>`,
  },
  row: {
    part: "document",
    unit: FOREIGN,
    wrap: (units: string) =>
      `<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr>${units}<w:tc><w:p/></w:tc></w:tr></w:tbl>`,
  },
  cell: {
    part: "document",
    unit: FOREIGN,
    wrap: (units: string) =>
      `<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>${units}<w:p/></w:tc></w:tr></w:tbl>`,
  },
  picture: {
    part: "document",
    unit: `<w:r><w:pict><v:rect>${FOREIGN}</v:rect></w:pict></w:r>`,
    wrap: (units: string) => `<w:p>${units}</w:p>`,
  },
  commentList: {
    part: "comments",
    unit: FOREIGN,
    wrap: (units: string) =>
      `${units}<w:comment w:id="1" w:author="Author"><w:p/></w:comment>`,
  },
} as const;
type Container = keyof typeof CONTAINERS;
const isContainer = (name: string): name is Container =>
  Object.hasOwn(CONTAINERS, name);
const containerArbitrary = fc.constantFrom(
  ...Object.keys(CONTAINERS).filter(isContainer),
);

type Shape = {
  container: Container;
  /** Characters of the declared namespace after its fixed prefix. */
  width: number;
  children: number;
  /** Where the declaration sits: the part's root or the container's ancestors. */
  declaredOn: "root" | "body";
};

/** The parts a shape writes over the empty package, by path. */
const partsOf = ({
  container,
  width,
  children,
  declaredOn,
}: Shape): Record<string, string> => {
  const declaration = ` xmlns:x="urn:example:${"n".repeat(width)}"`;
  const { part, unit, wrap } = CONTAINERS[container];
  const units = wrap(unit.repeat(children));
  const body = part === "document" ? units : "";
  const parts: Record<string, string> = {
    "word/document.xml":
      `${XML_DECLARATION}<w:document xmlns:w="${W_NAMESPACE}" xmlns:v="${V_NAMESPACE}"${declaredOn === "root" ? declaration : ""}>` +
      `<w:body${declaredOn === "body" ? declaration : ""}>${body}<w:sectPr/></w:body></w:document>`,
  };
  // The comment list is its part's root, so its declaration sits there.
  if (part === "comments")
    parts["word/comments.xml"] =
      `${XML_DECLARATION}<w:comments xmlns:w="${W_NAMESPACE}"${declaration}>${units}</w:comments>`;
  return parts;
};

/**
 * Every string the model holds, in characters, so a capture counts whatever
 * field it is kept in. The source part held once for replay counts too, which
 * the bound's multiple covers.
 */
const retainedCaptureSize = (
  value: unknown,
  seen = new Set<object>(),
): number => {
  if (typeof value === "string") return value.length;
  if (typeof value !== "object" || value === null || seen.has(value)) return 0;
  seen.add(value);
  let size = 0;
  for (const child of Object.values(value))
    size += retainedCaptureSize(child, seen);
  return size;
};

type Read =
  | { type: "read"; retained: number; source: number }
  | { type: "refused"; limit: string | undefined };

const read = async (shape: Shape): Promise<Read> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  for (const [path, xml] of Object.entries(partsOf(shape))) zip.set(path, xml);
  let source = 0;
  for (const entry of zip.entries()) source += (await entry.text()).length;
  const parsed = await Result.tryPromise(async () =>
    parseDocx((await zip.generate()).buffer, { preloadFonts: false }),
  );
  if (parsed.isOk())
    return {
      type: "read",
      retained: retainedCaptureSize(parsed.value.package),
      source,
    };
  const parseError = parsed.error.cause;
  const refusal =
    parseError instanceof DocxParseError ? parseError.cause : parseError;
  if (!(refusal instanceof XmlResourceLimitError)) throw parsed.error;
  return { type: "refused", limit: refusal.limit };
};

describe("captured markup stays proportional to its input", () => {
  test.each(["body", "commentList"] as const)(
    "one 1 MiB declaration inherited by 2,000 captured children of the %s is refused",
    async (container) => {
      const outcome = await read({
        container,
        width: 1024 * 1024,
        children: 2000,
        declaredOn: "root",
      });
      expect(outcome).toEqual({
        type: "refused",
        limit: "captured-namespaces",
      });
    },
  );

  test("any declaration width over many captured children keeps captures within a multiple of the source, or refuses", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.record({
          container: containerArbitrary,
          width: fc.integer({ min: 1, max: 16 * 1024 }),
          children: fc.integer({ min: 1, max: 600 }),
          declaredOn: fc.constantFrom("root", "body"),
        }),
        async (shape) => {
          const outcome = await read(shape);
          switch (outcome.type) {
            case "read":
              expect(outcome.retained).toBeLessThanOrEqual(
                retainedBound(outcome.source),
              );
              break;
            case "refused":
              expect(outcome.limit).toBe("captured-namespaces");
              break;
            default:
              outcome satisfies never;
          }
        },
      ),
      {
        id: "any declaration width over many captured children keeps captures within a multiple of the source, or refuses",
        numRuns: 30,
        // Every container at the widest shape, whatever the draws favour.
        examples: Object.keys(CONTAINERS)
          .filter(isContainer)
          .map((container): [Shape] => [
            { container, width: 16 * 1024, children: 600, declaredOn: "root" },
          ]),
      },
    );
  });

  test("an ordinary declaration over many captured children is read, not refused", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.record({
          container: containerArbitrary,
          // Real namespace names run to a few dozen characters.
          width: fc.integer({ min: 1, max: 100 }),
          children: fc.integer({ min: 1, max: 2000 }),
          declaredOn: fc.constantFrom("root", "body"),
        }),
        async (shape) => {
          const outcome = await read(shape);
          expect(outcome.type).toBe("read");
        },
      ),
      {
        id: "an ordinary declaration over many captured children is read, not refused",
        numRuns: 30,
      },
    );
  });
});

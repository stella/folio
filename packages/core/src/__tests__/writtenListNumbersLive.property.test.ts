/**
 * A list number a language writes follows an edit at once: a paragraph a
 * command numbers, one whose mark or style changes its language, and each of
 * those undone and redone. The page, the model a save reads, Markdown and a
 * cross-reference all show the same number, and no attribute stores the
 * language beside the paragraph it belongs to.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import { closeHistory, redo, undo } from "prosemirror-history";
import { TextSelection } from "prosemirror-state";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { normalizeListModelRendering } from "../docx/listModelNormalization";
import { parseDocx } from "../docx/parser";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { toMarkdown } from "../markdown";
import { expectParagraphAttrs } from "../prosemirror/attrs";
import {
  applyStyle,
  toggleNumberedList,
} from "../prosemirror/commands/paragraph";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { clearFormatting } from "../prosemirror/extensions/marks/markUtils";
import { numberedReferencesByParagraph } from "../prosemirror/numberedRefFields";
import { getDocumentStyleResolver } from "../prosemirror/plugins/documentStyles";
import type { Document } from "../types/document";
import { buildRawPackage } from "./documentShapes";
import {
  createHarnessState,
  findTextblock,
  HeadlessEditorView,
  textblocks,
} from "./editorHarness";

setDefaultTimeout(propertyTestTimeout(60_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const COUNT = 3;
const TEXTS = ["alpha", "bravo", "charlie"] as const;

const WORDS = {
  cardinalText: ["One", "Two", "Three"],
  ordinalText: ["First", "Second", "Third"],
} as const;
type Format = keyof typeof WORDS;

const language = fc.option(fc.constantFrom("en-US", "en-GB", "cs-CZ"), {
  nil: undefined,
});
const place = fc.integer({ min: 0, max: COUNT - 1 });
const step = fc.oneof(
  fc.constant({ kind: "number" as const }),
  fc.record({ kind: fc.constant("mark" as const), place, language }),
  fc.record({
    kind: fc.constant("style" as const),
    place,
    styleId: fc.constantFrom("Normal", "Article"),
  }),
);
type Step = typeof step extends fc.Arbitrary<infer T> ? T : never;

type Item = {
  numbered: boolean;
  mark: string | undefined;
  styleId: string;
  text?: string;
};

const after = (items: readonly Item[], edit: Step): Item[] =>
  items.map((item, index) => {
    // Only the middle paragraph is numbered and cleared: it stands next to
    // both items of the list, which it then joins.
    if (edit.kind === "number")
      return index === 1 ? { ...item, numbered: !item.numbered } : item;
    if (index !== edit.place) return item;
    return edit.kind === "mark"
      ? { ...item, mark: edit.language }
      : { ...item, styleId: edit.styleId };
  });

const lang = (value: string | undefined): string =>
  value === undefined ? "" : `<w:lang w:val="${value}"/>`;

type PackageOptions = {
  format: Format;
  defaults: string | undefined;
  style: string | undefined;
  items: readonly Item[];
};

const packageOf = ({ format, defaults, style, items }: PackageOptions) =>
  buildRawPackage({
    body: `${items
      .map(
        ({ numbered, mark, styleId, text }, index) =>
          `<w:p><w:pPr><w:pStyle w:val="${styleId}"/>${
            numbered
              ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
              : ""
          }<w:rPr>${lang(mark)}</w:rPr></w:pPr>` +
          `<w:bookmarkStart w:id="${index}" w:name="_Item${index}"/>${text === "" ? "" : `<w:r><w:t>${text ?? TEXTS[index]}</w:t></w:r>`}<w:bookmarkEnd w:id="${index}"/></w:p>`,
      )
      .join("")}<w:p>${items
      .map(
        (_item, index) =>
          `<w:fldSimple w:instr=" REF _Item${index} \\n "><w:r><w:t>kept</w:t></w:r></w:fldSimple>`,
      )
      .join("")}</w:p><w:sectPr/>`,
    styles:
      `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>${lang(defaults)}</w:rPr></w:rPrDefault></w:docDefaults>` +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      `<w:style w:type="paragraph" w:styleId="Article"><w:name w:val="Article"/><w:basedOn w:val="Normal"/><w:rPr>${lang(style)}</w:rPr></w:style></w:styles>`,
    parts: [
      {
        path: "word/numbering.xml",
        contentType: `${CONTENT_TYPE}.numbering+xml`,
        relationshipType: "numbering",
        relationshipId: "rIdNumbering",
        body:
          `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>` +
          `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="Article %1"/></w:lvl>` +
          '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
      },
    ],
  });

const placed = (view: HeadlessEditorView, index: number) => {
  const text = TEXTS[index] ?? "";
  const found = findTextblock(view.state.doc, text);
  if (found === null) throw new Error(`Expected the paragraph ${text}`);
  return found;
};

const run = (view: HeadlessEditorView, edit: Step): void => {
  view.dispatch(closeHistory(view.state.tr));
  const { node, pos } = placed(view, edit.kind === "number" ? 1 : edit.place);
  if (edit.kind === "mark") {
    const original = expectParagraphAttrs(node)._originalFormatting;
    const { language: _former, ...mark } = original?.runProperties ?? {};
    view.dispatch(
      view.state.tr.setNodeAttribute(pos, "_originalFormatting", {
        ...original,
        runProperties:
          edit.language === undefined
            ? mark
            : { ...mark, language: { val: edit.language } },
      }),
    );
    return;
  }
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(view.state.doc, pos + 1)),
  );
  if (edit.kind === "number") {
    expect(view.execute(toggleNumberedList)).toBe(true);
    return;
  }
  const resolved = getDocumentStyleResolver(view.state)?.resolveParagraphStyle(
    edit.styleId,
  );
  expect(view.execute(applyStyle(edit.styleId, resolved ?? {}))).toBe(true);
};

/** The number each paragraph shows, in every place that shows one. */
const shown = (view: HeadlessEditorView, base: Document) => {
  const { doc } = view.state;
  const { styles } = base.package;
  const model = normalizeListModelRendering(
    fromProseDoc(doc, base, { stylesheetSource: { type: "package" } }),
  ).document;
  const markdown = toMarkdown(model);
  return {
    page: toFlowBlocks(doc, styles === undefined ? {} : { styles })
      .filter((block) => block.kind === "paragraph")
      .slice(0, COUNT)
      .map((block) => block.attrs?.listMarker ?? undefined),
    model: model.package.document.content
      .slice(0, COUNT)
      .map((block) =>
        block.type === "paragraph" ? block.listRendering?.marker : undefined,
      ),
    markdown: TEXTS.map((text) =>
      new RegExp(`Article \\S+(?= ${text})`, "u").exec(markdown)?.at(0),
    ),
    references: [...numberedReferencesByParagraph(doc).values()]
      .flat()
      .map(({ number }) => number),
  };
};

test("a list number a language writes follows a list command, its mark and its style at once", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.record({
        format: fc.constantFrom<Format>("cardinalText", "ordinalText"),
        defaults: language,
        style: language,
        marks: fc.tuple(language, language, language),
        steps: fc.array(step, { minLength: 1, maxLength: 4 }),
      }),
      async ({ format, defaults, style, marks, steps }) => {
        const start = marks.map((mark, index) => ({
          numbered: index !== 1,
          mark,
          styleId: "Normal",
        }));
        const expected = (items: readonly Item[]) => {
          let count = 0;
          const numbers = items.map(({ numbered, mark, styleId }) => {
            if (!numbered) return { text: undefined, spelled: undefined };
            count += 1;
            const read =
              mark ?? (styleId === "Article" ? style : undefined) ?? defaults;
            const word = WORDS[format][count - 1];
            const isEnglish = read?.startsWith("en") === true;
            const text = `Article ${isEnglish ? word : String(count)}`;
            // Digits stand in for words not known: a reference keeps its own.
            return { text, spelled: isEnglish ? text : undefined };
          });
          const texts = numbers.map(({ text }) => text);
          return {
            page: texts,
            model: texts,
            markdown: texts,
            references: numbers.map(({ spelled }) => spelled),
          };
        };
        const bytes = await packageOf({
          format,
          defaults,
          style,
          items: start,
        });
        const base = await parseDocx(new Uint8Array(bytes).buffer);
        const view = new HeadlessEditorView(
          createHarnessState(base, "editing"),
        );
        expect(shown(view, base)).toEqual(expected(start));

        const states: Item[][] = [start];
        for (const edit of steps) {
          const before = states.at(-1) ?? start;
          const next = after(before, edit);
          const doc = view.state.doc;
          run(view, edit);
          expect(shown(view, base)).toEqual(expected(next));
          if (view.state.doc.eq(doc)) continue;
          expect(view.execute(undo)).toBe(true);
          expect(shown(view, base)).toEqual(expected(before));
          expect(view.execute(redo)).toBe(true);
          expect(shown(view, base)).toEqual(expected(next));
          states.push(next);
        }
      },
    ),
    {
      id: "a list number a language writes follows a list command, its mark and its style at once",
    },
  );
});

test("an empty list paragraph keeps the number its style's language writes when its formatting is cleared", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.record({
        format: fc.constantFrom<Format>("cardinalText", "ordinalText"),
        defaults: language,
        style: language,
        mark: language,
        styleId: fc.constantFrom("Normal", "Article"),
      }),
      async ({ format, defaults, style, mark, styleId }) => {
        const bytes = await packageOf({
          format,
          defaults,
          style,
          items: [
            { numbered: true, mark: undefined, styleId: "Normal" },
            { numbered: true, mark, styleId, text: "" },
            { numbered: true, mark: undefined, styleId: "Normal" },
          ],
        });
        const base = await parseDocx(new Uint8Array(bytes).buffer);
        const view = new HeadlessEditorView(
          createHarnessState(base, "editing"),
        );
        const empty = textblocks(view.state.doc).at(1);
        if (empty === undefined) throw new Error("Expected three paragraphs");
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, empty.pos + 1),
          ),
        );
        expect(view.execute(clearFormatting)).toBe(true);

        const read = (styleId === "Article" ? style : undefined) ?? defaults;
        const text = `Article ${read?.startsWith("en") === true ? WORDS[format][1] : "2"}`;
        const { page, model } = shown(view, base);
        expect({ page: page.at(1), model: model.at(1) }).toEqual({
          page: text,
          model: text,
        });
      },
    ),
    {
      id: "an empty list paragraph keeps the number its style's language writes when its formatting is cleared",
    },
  );
});

import type { Node as PMNode } from "prosemirror-model";

import type { Layout } from "../layout-engine";
import type { MarkupViewProjection } from "../prosemirror/markupViewProjection";

type PageTextOptions = {
  layout: Layout | null;
  doc: PMNode;
  page: number;
  projection?: MarkupViewProjection;
};

type FragmentTextOptions = Pick<PageTextOptions, "doc"> & {
  projection: PageTextOptions["projection"];
  fragment: Layout["pages"][number]["fragments"][number];
  pmStart: number;
  pmEnd: number;
};

/**
 * A fragment's text; of a field that other pages show too, its own part. A
 * field the view leaves out has no text on any of them.
 */
const fragmentText = ({
  doc,
  projection,
  fragment,
  pmStart,
  pmEnd,
}: FragmentTextOptions): string => {
  const view = projection?.type === "resolved" ? projection : undefined;
  const toView = (position: number, side: 1 | -1) =>
    view?.toView(position, side) ?? position;
  let from = toView(pmStart, 1);
  let to = toView(pmEnd, -1);
  let { openingFieldText = "", closingFieldText = "" } =
    fragment.kind === "paragraph" ? fragment : {};
  if (openingFieldText !== "") {
    const fieldEnd = toView(pmStart + (doc.nodeAt(pmStart)?.nodeSize ?? 0), -1);
    if (fieldEnd > from) from = fieldEnd;
    else openingFieldText = "";
  }
  if (closingFieldText !== "") {
    const size = doc.resolve(pmEnd).nodeBefore?.nodeSize ?? 0;
    const fieldStart = toView(pmEnd - size, 1);
    if (fieldStart < to) to = fieldStart;
    else closingFieldText = "";
  }
  const between =
    from < to ? (view?.doc ?? doc).textBetween(from, to, "\n") : "";
  return openingFieldText + between + closingFieldText;
};

/**
 * The plain text of a single rendered page (1-based), read by joining each of
 * the page's layout fragments' `[pmStart, pmEnd)` document text with a
 * newline. A review projection maps those authored ranges to the displayed
 * document, excluding text the view hides. Fragments with no `pmStart`/`pmEnd`
 * (e.g. a page-shell placeholder)
 * are skipped. Returns `null` when the layout hasn't been computed yet or the
 * page number is out of range.
 */
export const getPageTextFromLayout = ({
  layout,
  doc,
  page,
  projection,
}: PageTextOptions): string | null => {
  if (!layout || !Number.isInteger(page) || page < 1) {
    return null;
  }
  const layoutPage = layout.pages[page - 1];
  if (!layoutPage) {
    return null;
  }
  const fragmentTexts: string[] = [];
  for (const fragment of layoutPage.fragments) {
    if (
      typeof fragment.pmStart !== "number" ||
      typeof fragment.pmEnd !== "number"
    ) {
      continue;
    }
    const { pmStart, pmEnd } = fragment;
    fragmentTexts.push(
      fragmentText({ doc, projection, fragment, pmStart, pmEnd }),
    );
  }
  return fragmentTexts.join("\n");
};

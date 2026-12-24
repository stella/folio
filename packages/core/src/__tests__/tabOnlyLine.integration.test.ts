import { beforeEach, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import { renderLine } from "../layout-painter/renderParagraph";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { TextFormatting } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";

beforeEach(() => {
  installFixedWidthProvider();
});

const paintTabOnlyLine = async (
  mark: TextFormatting,
  tab: TextFormatting,
): Promise<HTMLElement> => {
  const source = createEmptyDocument({ initialText: "x" });
  const first = source.package.document.content.at(0);
  if (first?.type !== "paragraph") throw new TypeError("Expected a paragraph");
  source.package.document.content = [
    {
      ...first,
      formatting: {
        tabs: [{ position: 3000, alignment: "left", leader: "underscore" }],
        runProperties: mark,
      },
      content: [{ type: "run", formatting: tab, content: [{ type: "tab" }] }],
    },
  ];
  const parsed = await parseDocx(await createDocx(source));
  const { styles } = parsed.package;
  const options = styles === undefined ? {} : { styles };
  const block = toFlowBlocks(toProseDoc(parsed, options), options).at(0);
  if (block?.kind !== "paragraph") throw new TypeError("Expected a paragraph");
  const line = measureParagraph(block, 600, {
    fieldValues: NO_FIELD_VALUES,
  }).lines.at(0);
  if (line === undefined) throw new TypeError("Missing the line");
  return renderLine(block, line, undefined, document);
};

test("a line whose only tab is larger is seated by its paragraph mark", async () => {
  const releaseDom = acquireHarnessDom();
  try {
    const arial = { ascii: "Arial", hAnsi: "Arial" };
    const larger = await paintTabOnlyLine(
      { fontFamily: arial, fontSize: 24 },
      { fontFamily: arial, fontSize: 40 },
    );
    const [seat, tab] = larger.querySelectorAll<HTMLElement>(":scope > span");
    expect(seat?.className).toBe("");
    expect(seat?.style.fontSize).toBe("16px");
    expect(tab?.style.verticalAlign).toBe("-1em");

    const alike = await paintTabOnlyLine(
      { fontFamily: arial, fontSize: 24 },
      { fontFamily: arial, fontSize: 24 },
    );
    expect(alike.firstElementChild?.className).toContain("layout-run-tab");
  } finally {
    releaseDom();
  }
});

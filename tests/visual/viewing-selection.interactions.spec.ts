import { expect, test } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import { PLAYGROUND_HOSTS } from "../parity/playgroundHosts";
import type {} from "./interleavingBridge";

async function fixture(scenario: string) {
  const zip = new ZipArchive();
  const rel =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  zip.set(
    "[Content_Types].xml",
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
  const rows = ["Amber", "Blue", "Coral"]
    .map((word, i) => {
      const text =
        i === 1 && scenario !== "ordinary merge"
          ? `<w:ins w:id="25" w:author="Guest">${run(word)}</w:ins>`
          : run(word);
      const merge = i ? "cont" : "rest";
      return `<w:tr><w:tc><w:tcPr><w:vMerge w:val="${i ? "continue" : "restart"}"/>${scenario === "ordinary merge" ? "" : `<w:cellMerge w:id="${10 + i}" w:author="Reviewer" w:vMerge="${merge}"/>`}</w:tcPr><w:p>${text}</w:p></w:tc><w:tc><w:p>${run("Other")}</w:p></w:tc></w:tr>`;
    })
    .join("");
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${scenario === "plain word" ? `<w:p>${run("Here ")}<w:ins w:id="25" w:author="Guest">${run("Blue")}</w:ins></w:p>` : `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`}<w:sectPr/></w:body></w:document>`,
  );
  return Buffer.from(await zip.generate());
}

for (const scenario of [
  "Accept",
  "Reject",
  "no decision",
  "plain word",
  "ordinary merge",
  "leaving the cell",
  "View Only button",
  "only text",
  "whole merge",
  "both records",
  "Vue",
]) {
  test(`viewing settles after ${scenario}`, async ({ page }) => {
    const vue = scenario === "Vue";
    const body = await fixture(scenario);
    await page.route("**/fixtures/viewing.docx", (route) =>
      route.fulfill({ body }),
    );
    await page.goto(
      `${vue ? PLAYGROUND_HOSTS.vue : PLAYGROUND_HOSTS.react}/?file=viewing.docx`,
    );
    if (!vue)
      await page.addStyleTag({
        content: "[data-folio-toolbar]{width:760px!important}",
      });
    const word = (text: string) =>
      page.locator(".layout-run-text").filter({ hasText: text }).first();
    await word("Blue").click();
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true }).first();
    if (
      [
        "whole merge",
        "only text",
        "both records",
        "View Only button",
        "Vue",
      ].includes(scenario)
    ) {
      // Ask for the two records explicitly as well as trying the toolbar.
      // The test of a replaced cell must survive changes in caret policy.
      const accepted = await page.evaluate((scenario) => {
        const ref = globalThis.__folioPlayground?.getEditorRef();
        const editor = ref?.getEditorRef();
        const view = editor?.getView();
        if (!ref || !editor || !view) throw Error("missing editor");
        if (scenario === "whole merge") {
          const cells: { from: number; to: number }[] = [];
          view.state.doc.descendants((node, pos) => {
            if (node.type.spec["tableRole"] === "cell")
              cells.push({ from: pos + 2, to: pos + node.nodeSize - 2 });
          });
          const first = cells.at(0),
            last = cells.at(-2);
          if (!first || !last) throw Error("missing merge endpoints");
          editor.setSelection(first.from, last.to);
        }
        const action = document.createElement("button");
        document.body.append(action);
        action.focus();
        return ref.acceptAIEditOperation(
          scenario === "only text"
            ? [25]
            : scenario === "whole merge"
              ? [10, 11, 12]
              : [11, 25],
        );
      }, scenario);
      expect(accepted).toBe(true);
    } else if (scenario !== "ordinary merge" && scenario !== "no decision") {
      const tool = button(
        scenario === "Reject" ? "Reject Change" : "Accept Change",
      );
      if (!(await tool.isVisible())) await button("More formatting").click();
      await tool.click();
      await page.keyboard.press("Escape");
      if (scenario === "leaving the cell") await word("Amber").click();
    }
    if (vue) await page.locator(".editing-mode__trigger").click();
    const toggle = vue
      ? page.locator(".editing-mode__option").filter({ hasText: "Viewing" })
      : button("View Only");
    const counter = await page.evaluateHandle(() => {
      const view = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditorRef()
        ?.getView();
      if (!view) throw Error("missing view");
      const dispatch = view.dispatch;
      let count = 0;
      view.dispatch = (tr) => {
        count++;
        dispatch.call(view, tr);
      };
      return () => ({ count, viewing: !view.editable });
    });
    if (scenario === "both records" || scenario === "View Only button") {
      const boundary = await page.evaluate(() => {
        const caret = document.getSelection();
        return [
          document.activeElement?.tagName,
          caret?.anchorNode?.nodeName,
          caret?.anchorOffset,
        ];
      });
      expect(boundary).toEqual(["BUTTON", "TR", 1]);
    }
    // Programmatic activation preserves the native selection like a host
    // switching modes while closing. A physical click can move it elsewhere.
    if (scenario === "View Only button") await toggle.click();
    else
      await toggle.evaluate((element) => {
        if (!(element instanceof HTMLElement))
          throw Error("missing mode control");
        element.click();
      });
    const counts = await counter.evaluate(async (read) => {
      const second = () => new Promise((resolve) => setTimeout(resolve, 1000));
      await second();
      const first = read().count;
      await second();
      const { count, viewing } = read();
      return { first, last: count - first, viewing };
    });
    expect(counts.viewing).toBe(true);
    expect(counts.last).toBe(0);
    expect(counts.first).toBeLessThan(5);
  });
}

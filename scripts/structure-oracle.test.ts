/**
 * The structure oracle on hand-written, editor-shaped packages: the expected
 * side is the input read by `structure-signature.ts` (raw XML, its own view
 * rules), an endpoint written out by hand or one a mutator wrote by
 * construction; never folio's model or resolver. The actual side is the
 * bytes the CLI writes.
 */

import { describe, expect, test } from "bun:test";

import {
  FINDING_SYMPTOMS,
  settleExpectedFailure,
} from "../test/consumer-scenarios/support/known-issues.ts";
import { createRandom } from "../test/consumer-scenarios/support/random.ts";
import {
  bookmarkEnd,
  bookmarkStart,
  cell,
  deletedRun,
  documentXml,
  footnote,
  footnoteReference,
  freshId,
  insertedRun,
  paragraph,
  reformattedRun,
  row,
  run,
  table,
  textParagraph,
  wordPackage,
} from "../test/consumer-scenarios/support/structure-fixtures.ts";
import { mutateStories } from "../test/consumer-scenarios/support/structure-mutators.ts";
import {
  checkRedline,
  checkResolution,
  readStories,
  signatureOfPackage,
} from "../test/consumer-scenarios/support/structure-package.ts";
import {
  describeMismatches,
  diffStructure,
  structureOf,
  type StructureSignature,
  type StructureView,
  tableShape,
} from "../test/consumer-scenarios/support/structure-signature.ts";
import {
  checkMutatedDocument,
  cliCompare,
  cliResolve,
} from "./lib/structure-oracle-cli";

const bodySignature = (body: string, view: StructureView) =>
  structureOf({ document: documentXml(body) }, view);

const written = async (
  output: Awaited<ReturnType<typeof cliResolve>>,
): Promise<Uint8Array> => {
  if (output.kind === "refused")
    throw new Error(`folio refused: ${output.run.stdout}${output.run.stderr}`);
  return output.bytes;
};

const expectSame = (
  expected: StructureSignature,
  actual: StructureSignature,
): void => {
  expect(describeMismatches(diffStructure(expected, actual))).toBe("");
};

// ------------------------------------------------------------ reader ----

describe("structure signature", () => {
  const twoByTwo = table([
    row({
      cells: [
        cell({ paragraphs: [textParagraph("a")] }),
        cell({ paragraphs: [textParagraph("b")] }),
      ],
    }),
    row({
      cells: [
        cell({ paragraphs: [textParagraph("c")] }),
        cell({ paragraphs: [textParagraph("d")] }),
      ],
    }),
  ]);

  test("a table flattened into body paragraphs keeps its text but not its structure", () => {
    const source = bodySignature(
      textParagraph("Intro") + twoByTwo + textParagraph("End"),
      "accept",
    );
    const flattened = bodySignature(
      ["Intro", "a", "b", "c", "d", "End"]
        .map((text) => textParagraph(text))
        .join(""),
      "accept",
    );
    expect(tableShape(source.main)).toBe("[2]");
    expect(tableShape(flattened.main)).toBe("[]");
    expect(describeMismatches(diffStructure(source, flattened))).toContain(
      "blocks pTp",
    );
  });

  test("text moved to another cell is a mismatch", () => {
    const swapped = table([
      row({
        cells: [
          cell({ paragraphs: [textParagraph("b")] }),
          cell({ paragraphs: [textParagraph("a")] }),
        ],
      }),
      row({
        cells: [
          cell({ paragraphs: [textParagraph("c")] }),
          cell({ paragraphs: [textParagraph("d")] }),
        ],
      }),
    ]);
    const mismatches = diffStructure(
      bodySignature(twoByTwo, "accept"),
      bodySignature(swapped, "accept"),
    );
    expect(mismatches[0]?.path).toBe("main/t0/r0/c0");
  });

  test("a tracked row goes in the view that removes it, and a table left without rows goes", () => {
    const body =
      textParagraph("Before") +
      table([
        row({ cells: [cell({ paragraphs: [textParagraph("kept")] })] }),
        row({
          tracked: "inserted",
          cells: [
            cell({ paragraphs: [paragraph({ content: insertedRun("new") })] }),
          ],
        }),
        row({
          tracked: "deleted",
          cells: [
            cell({ paragraphs: [paragraph({ content: deletedRun("old") })] }),
          ],
        }),
      ]) +
      table([
        row({
          tracked: "inserted",
          cells: [
            cell({ paragraphs: [paragraph({ content: insertedRun("only") })] }),
          ],
        }),
      ]) +
      textParagraph("After");
    expect(tableShape(bodySignature(body, "accept").main)).toBe("[2,1]");
    expect(tableShape(bodySignature(body, "reject").main)).toBe("[2]");
    expect(
      bodySignature(body, "reject").main.map((segment) => segment.kind),
    ).toEqual(["flow", "table", "flow"]);
  });

  test("an omitted table consumes neither paragraph boundaries nor anchor paths", () => {
    const id = freshId();
    const removed = table(
      [
        row({
          tracked: "deleted",
          cells: [cell({ paragraphs: [textParagraph("removed")] })],
        }),
      ],
      1,
    );
    const visible = table(
      [
        row({
          cells: [
            cell({
              paragraphs: [
                paragraph({
                  content:
                    bookmarkStart("Stays", id) +
                    run("Visible") +
                    bookmarkEnd(id),
                }),
              ],
            }),
          ],
        }),
      ],
      1,
    );
    const before = textParagraph("Before") + textParagraph("");
    const after = textParagraph("") + textParagraph("After") + visible;
    const expected = bodySignature(before + after, "accept");
    expect(expected.anchors.get("B:Stays")?.start?.path).toBe("main/t0/r0/c0");
    expectSame(expected, bodySignature(before + removed + after, "accept"));
  });

  test("a continuation whose origin row goes starts the merge", () => {
    const merged = (originTracked: boolean) =>
      table([
        row({
          tracked: originTracked ? "deleted" : undefined,
          cells: [
            cell({ paragraphs: [textParagraph("x")], merge: "restart" }),
            cell({ paragraphs: [textParagraph("1")] }),
          ],
        }),
        row({
          cells: [
            cell({ paragraphs: [textParagraph("")], merge: "continue" }),
            cell({ paragraphs: [textParagraph("2")] }),
          ],
        }),
        row({
          cells: [
            cell({ paragraphs: [textParagraph("")], merge: "continue" }),
            cell({ paragraphs: [textParagraph("3")] }),
          ],
        }),
      ]);
    const accepted = bodySignature(merged(true), "accept").main[0];
    expect(
      accepted?.kind === "table" && accepted.rows.map((r) => r.cells[0]?.merge),
    ).toEqual(["start", "continue"]);
  });

  test("a field reduced to its cached result is a mismatch", () => {
    const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("1.2")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const live = bodySignature(
      paragraph({ content: run("See ") + field }),
      "accept",
    );
    const flat = bodySignature(
      paragraph({ content: run("See ") + run("1.2") }),
      "accept",
    );
    expect(describeMismatches(diffStructure(live, flat))).toContain("⟦F:REF⟧");
  });

  test("a section break, a content control and a text box are structure", () => {
    const section = (text: string) =>
      `<w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr>${run(text)}</w:p>`;
    const control = (inner: string) =>
      `<w:sdt><w:sdtPr><w:tag w:val="x"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    const box = (text: string) =>
      `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>${textParagraph(text)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const source = bodySignature(
      section("One") +
        control(textParagraph("Two")) +
        paragraph({ content: run("Anchor") + box("Boxed") }) +
        textParagraph("Three"),
      "accept",
    );
    const lost = bodySignature(
      textParagraph("One") +
        textParagraph("Two") +
        paragraph({ content: run("Anchor") }) +
        textParagraph("Boxed") +
        textParagraph("Three"),
      "accept",
    );
    const text = describeMismatches(diffStructure(source, lost));
    expect(text).toContain("§");
    expect(source.main[0]?.kind === "flow" && source.main[0].text).toBe(
      'One¶§⟦S⟧Two¶⟦/S⟧Anchor⟦D⟧⟦TB:"Boxed"⟧¶Three',
    );
  });

  test("a bookmark that spans cells is anchored by cell and offset", () => {
    const id = freshId();
    const spanning = table([
      row({
        cells: [
          cell({
            paragraphs: [
              paragraph({
                content: run("ab") + bookmarkStart("_Ref9", id) + run("cd"),
              }),
            ],
          }),
          cell({
            paragraphs: [paragraph({ content: run("ef") + bookmarkEnd(id) })],
          }),
        ],
      }),
    ]);
    const signature = bodySignature(spanning, "accept");
    expect(signature.anchors.get("B:_Ref9")).toEqual({
      start: { path: "main/t0/r0/c0", offset: 2, removed: false },
      end: { path: "main/t0/r0/c1", offset: 2, removed: false },
    });
  });
});

// ------------------------------------------- editor-shaped accept/reject ----

/**
 * A long two-column table as a desktop editor writes a marked-up one: rows inserted and
 * deleted, edits and recorded formatting inside cells, a bookmark across
 * cells, a footnote reference in a cell, a merged cell, a nested table;
 * with both endpoints written out by hand.
 */
const wordShapedMarkup = () => {
  const bookmark = freshId();
  const term = (text: string) => paragraph({ content: run(text, "<w:b/>") });
  const keptRow = (index: number, definition: string[]) =>
    row({
      cells: [
        cell({ paragraphs: [term(`Term ${index}`)] }),
        cell({ paragraphs: definition }),
      ],
    });
  const rows = (view: "markup" | "accept" | "reject"): string[] => {
    const out: string[] = [];
    for (let index = 0; index < 24; index += 1) {
      if (index === 3) {
        // An edit inside a cell, with recorded formatting.
        const content =
          view === "markup"
            ? run("The ") +
              deletedRun("old") +
              insertedRun("new") +
              run(" meaning ") +
              reformattedRun("here")
            : run(`The ${view === "accept" ? "new" : "old"} meaning `) +
              run("here", view === "accept" ? "<w:b/>" : "");
        out.push(
          keptRow(index, [
            paragraph({ content, reformatted: view === "markup" }),
          ]),
        );
      } else if (index === 6 || index === 15) {
        if (view !== "reject")
          out.push(
            row({
              tracked: view === "markup" ? "inserted" : undefined,
              cells: [
                cell({
                  paragraphs: [
                    paragraph({
                      content:
                        view === "markup"
                          ? insertedRun(`Added ${index}`, "<w:b/>")
                          : run(`Added ${index}`, "<w:b/>"),
                    }),
                  ],
                }),
                cell({
                  paragraphs: [
                    paragraph({
                      content:
                        view === "markup"
                          ? insertedRun("(a) first limb;")
                          : run("(a) first limb;"),
                    }),
                    paragraph({
                      content:
                        view === "markup"
                          ? insertedRun("(b) second limb.")
                          : run("(b) second limb."),
                    }),
                  ],
                }),
              ],
            }),
          );
        out.push(keptRow(index, [textParagraph(`Definition ${index}`)]));
      } else if (index === 9 || index === 20) {
        if (view !== "accept")
          out.push(
            row({
              tracked: view === "markup" ? "deleted" : undefined,
              cells: [
                cell({
                  paragraphs: [
                    paragraph({
                      content:
                        view === "markup"
                          ? deletedRun(`Term ${index}`, "<w:b/>")
                          : run(`Term ${index}`, "<w:b/>"),
                    }),
                  ],
                }),
                cell({
                  paragraphs: [
                    paragraph({
                      content:
                        view === "markup"
                          ? deletedRun(`Definition ${index}`)
                          : run(`Definition ${index}`),
                    }),
                  ],
                }),
              ],
            }),
          );
      } else if (index === 11) {
        out.push(
          keptRow(index, [
            paragraph({
              content:
                run("Spans ") +
                bookmarkStart("_Ref11", bookmark) +
                run("from here"),
            }),
          ]),
        );
      } else if (index === 12) {
        out.push(
          row({
            cells: [
              cell({ paragraphs: [term("Term 12")] }),
              cell({
                paragraphs: [
                  paragraph({
                    content:
                      run("to here") +
                      bookmarkEnd(bookmark) +
                      run(", noted") +
                      footnoteReference(1),
                  }),
                ],
              }),
            ],
          }),
        );
      } else if (index === 17) {
        out.push(
          row({
            cells: [
              cell({ paragraphs: [term("Term 17")], merge: "restart" }),
              cell({
                paragraphs: [
                  table(
                    [
                      row({
                        cells: [cell({ paragraphs: [textParagraph("inner")] })],
                      }),
                    ],
                    1,
                  ),
                  textParagraph(""),
                ],
              }),
            ],
          }),
          row({
            cells: [
              cell({ paragraphs: [textParagraph("")], merge: "continue" }),
              cell({ paragraphs: [textParagraph("Continued 17")] }),
            ],
          }),
        );
      } else out.push(keptRow(index, [textParagraph(`Definition ${index}`)]));
    }
    return out;
  };
  const body = (view: "markup" | "accept" | "reject") =>
    textParagraph("Schedule") +
    table(rows(view)) +
    textParagraph("After the table");
  return { body, footnotes: footnote(1, "A note in a cell.") };
};

test("accepting a deleted paragraph keeps its bookmark before a surviving content control", async () => {
  const id = freshId();
  const start = bookmarkStart("Covered", id);
  const end = bookmarkEnd(id);
  const control = `<w:sdt><w:sdtPr><w:tag w:val="covered"/></w:sdtPr><w:sdtContent>${textParagraph("Covered text")}</w:sdtContent></w:sdt>`;
  const following = paragraph({ content: run("Following") + end });
  const input = await wordPackage({
    body:
      paragraph({ mark: "deleted", content: start + deletedRun("Deleted") }) +
      control +
      following,
  });
  const expected = await wordPackage({ body: start + control + following });
  const output = await written(await cliResolve(input, "accept"));
  expectSame(
    await signatureOfPackage(expected, "accept"),
    await signatureOfPackage(output, "accept"),
  );
});

test("accepting a deleted paragraph keeps its bookmark after the preceding section break", async () => {
  const id = freshId();
  const start = bookmarkStart("Covered", id);
  const end = bookmarkEnd(id);
  const section =
    '<w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr>' +
    run("Previous section") +
    "</w:p>";
  const covered = table(
    [row({ cells: [cell({ paragraphs: [textParagraph("Covered")] })] })],
    1,
  );
  const following = paragraph({ content: run("Following") + end });
  const input = await wordPackage({
    body:
      section +
      paragraph({ mark: "deleted", content: start + deletedRun("Deleted") }) +
      covered +
      following,
  });
  const expected = await wordPackage({
    body: section + start + covered + following,
  });
  const output = await written(await cliResolve(input, "accept"));
  expectSame(
    await signatureOfPackage(expected, "accept"),
    await signatureOfPackage(output, "accept"),
  );
});

test("rejecting tracked changes preserves a nested inline sdt without sdtContent", async () => {
  const nestedEmptySdt =
    '<w:sdt><w:sdtPr><w:id w:val="136"/></w:sdtPr><w:sdtContent>' +
    '<w:sdt><w:sdtPr><w:id w:val="137"/></w:sdtPr></w:sdt>' +
    "</w:sdtContent></w:sdt>";
  const markedCell = cell({
    paragraphs: [
      paragraph({
        mark: "deleted",
        content: nestedEmptySdt + deletedRun("x"),
      }),
    ],
  });
  const plainCell = cell({
    paragraphs: [
      paragraph({
        content: nestedEmptySdt + run("x"),
      }),
    ],
  });
  const input = await wordPackage({
    body: table([row({ cells: [markedCell] })], 1) + textParagraph("after"),
  });
  const expected = await wordPackage({
    body: table([row({ cells: [plainCell] })], 1) + textParagraph("after"),
  });
  const output = await written(await cliResolve(input, "reject"));
  expectSame(
    await signatureOfPackage(expected, "reject"),
    await signatureOfPackage(output, "reject"),
  );
});

describe("accept and reject through the CLI keep the structure", () => {
  for (const action of ["accept", "reject"] as const) {
    test(`${action} --all matches the hand-written endpoint and the input read in that view`, async () => {
      const shape = wordShapedMarkup();
      const input = await wordPackage({
        body: shape.body("markup"),
        footnotes: shape.footnotes,
      });
      const endpoint = await wordPackage({
        body: shape.body(action),
        footnotes: shape.footnotes,
      });
      const output = await written(await cliResolve(input, action));
      // The independent view rules agree with the hand-written endpoint.
      expectSame(
        await signatureOfPackage(endpoint, "accept"),
        await signatureOfPackage(input, action),
      );
      const check = await checkResolution({
        input,
        output,
        view: action,
        expected: endpoint,
      });
      expect(describeMismatches(check.mismatches)).toBe("");
      expect(check.pending).toBe(false);
    }, 60_000);
  }

  test("an output that flattened the table into body paragraphs is refused by the oracle", async () => {
    const shape = wordShapedMarkup();
    const input = await wordPackage({
      body: shape.body("markup"),
      footnotes: shape.footnotes,
    });
    const flattened = await wordPackage({
      body:
        textParagraph("Schedule") +
        textParagraph("Term 0") +
        textParagraph("Definition 0") +
        textParagraph("After the table"),
      footnotes: shape.footnotes,
    });
    const check = await checkResolution({
      input,
      output: flattened,
      view: "accept",
    });
    expect(describeMismatches(check.mismatches)).toContain("blocks pTp ≠ p");
  });
});

// ----------------------------------------------------- compare round trip ----

/**
 * Two clean versions of a long definitions table: the revision removes some
 * rows, adds others (the same number, so the row count alone cannot tell),
 * and edits text inside cells, including multi-paragraph cells with
 * lettered limbs.
 */
export const revisedTablePair = () => {
  const term = (text: string) => paragraph({ content: run(text, "<w:b/>") });
  const limbs = (index: number, edited: boolean) => [
    textParagraph(`Definition ${index} means:`),
    textParagraph(`(a) the ${edited ? "revised" : "first"} limb of ${index};`),
    textParagraph(`(b) the second limb of ${index}.`),
  ];
  const original: string[] = [];
  const revised: string[] = [];
  for (let index = 0; index < 30; index += 1) {
    const multi = index % 4 === 1;
    const edited = index % 5 === 3;
    const definition = (revision: boolean) =>
      multi
        ? limbs(index, revision && edited)
        : [
            textParagraph(
              `Definition ${index} ${revision && edited ? "as amended" : "as drafted"}.`,
            ),
          ];
    const make = (revision: boolean) =>
      row({
        cells: [
          cell({ paragraphs: [term(`Term ${index}`)] }),
          cell({ paragraphs: definition(revision) }),
        ],
      });
    original.push(make(false));
    if (![4, 13, 22].includes(index)) revised.push(make(true));
    if ([8, 17, 26].includes(index))
      revised.push(
        row({
          cells: [
            cell({ paragraphs: [term(`New term ${index}`)] }),
            cell({ paragraphs: limbs(index + 100, false) }),
          ],
        }),
      );
  }
  const body = (rows: string[]) =>
    textParagraph("1. Definitions") +
    table(rows) +
    textParagraph("2. Next clause");
  return { original: body(original), revised: body(revised) };
};

const redlineOf = async (original: Uint8Array, revised: Uint8Array) =>
  written(await cliCompare(original, revised));

const describeRedline = (
  check: Awaited<ReturnType<typeof checkRedline>>,
): string =>
  [
    check.accept.length > 0
      ? `redline accepted: ${describeMismatches(check.accept)}`
      : "",
    check.reject.length > 0
      ? `redline rejected: ${describeMismatches(check.reject)}`
      : "",
  ]
    .filter((part) => part !== "")
    .join(" || ");

describe("compare through the CLI", () => {
  test("the redline of a table with rows removed and added is the revised table accepted", async () => {
    const pair = revisedTablePair();
    const original = await wordPackage({ body: pair.original });
    const revised = await wordPackage({ body: pair.revised });
    const check = await checkRedline({
      original,
      revised,
      redline: await redlineOf(original, revised),
    });
    expect(describeRedline(check)).toBe("");
  }, 60_000);

  const insertedInlineRedline = async (inline: string): Promise<string> => {
    const original = await wordPackage({
      body: textParagraph("Alpha.") + textParagraph("Beta."),
    });
    const revised = await wordPackage({
      body:
        textParagraph("Alpha.") +
        paragraph({ content: run("New ") + inline }) +
        textParagraph("Beta."),
    });
    const check = await checkRedline({
      original,
      revised,
      redline: await redlineOf(original, revised),
    });
    return describeRedline(check);
  };

  for (const [name, inline] of [
    ["hyperlink", `<w:hyperlink w:anchor="_Top">${run("link")}</w:hyperlink>`],
    [
      "field",
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("2026")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
    ],
  ] as const) {
    test(`the redline of an inserted paragraph keeps its ${name}`, async () => {
      expect(await insertedInlineRedline(inline)).toBe("");
    }, 60_000);
  }

  test(
    "the redline of an inserted paragraph keeps its content control [expected failure: COMPARE_REDLINE_FLATTENS_INSERTED_INLINES]",
    () =>
      settleExpectedFailure(
        "COMPARE_REDLINE_FLATTENS_INSERTED_INLINES",
        "compare round trip over an inserted paragraph with a content control",
        FINDING_SYMPTOMS.COMPARE_REDLINE_FLATTENS_INSERTED_INLINES,
        async () => {
          expect(
            await insertedInlineRedline(
              `<w:sdt><w:sdtPr><w:tag w:val="x"/></w:sdtPr><w:sdtContent>${run("control")}</w:sdtContent></w:sdt>`,
            ),
          ).toBe("");
        },
      ),
    60_000,
  );

  test("the redline of a paragraph edit round-trips both ways", async () => {
    const original = await wordPackage({
      body: textParagraph("One two three.") + textParagraph("Kept."),
    });
    const revised = await wordPackage({
      body: textParagraph("One four three.") + textParagraph("Kept."),
    });
    const check = await checkRedline({
      original,
      revised,
      redline: await redlineOf(original, revised),
    });
    expect(describeRedline(check)).toBe("");
  }, 60_000);
});

// ---------------------------------------------------------- mutators ----

/**
 * A clean document with the shapes the mutator marks up: a long table with
 * a merged column and a spanning row, a nested table, notes, and body
 * paragraphs around them.
 */
const mutationSource = async (): Promise<Uint8Array> => {
  const rows: string[] = [];
  for (let index = 0; index < 14; index += 1) {
    if (index === 5)
      rows.push(
        row({
          cells: [
            cell({ paragraphs: [textParagraph(`Spanning ${index}`)], span: 2 }),
          ],
        }),
      );
    else if (index === 8 || index === 9)
      rows.push(
        row({
          cells: [
            cell({
              paragraphs: [textParagraph(index === 8 ? "Merged" : "")],
              merge: index === 8 ? "restart" : "continue",
            }),
            cell({
              paragraphs: [
                textParagraph(`Definition ${index}`),
                textParagraph(`(a) limb of ${index}`),
              ],
            }),
          ],
        }),
      );
    else if (index === 11)
      rows.push(
        row({
          cells: [
            cell({ paragraphs: [textParagraph(`Term ${index}`)] }),
            cell({
              paragraphs: [
                table(
                  [
                    row({
                      cells: [cell({ paragraphs: [textParagraph("inner a")] })],
                    }),
                    row({
                      cells: [cell({ paragraphs: [textParagraph("inner b")] })],
                    }),
                  ],
                  1,
                ),
                textParagraph(""),
              ],
            }),
          ],
        }),
      );
    else
      rows.push(
        row({
          cells: [
            cell({
              paragraphs: [
                paragraph({ content: run(`Term ${index}`, "<w:b/>") }),
              ],
            }),
            cell({ paragraphs: [textParagraph(`Definition ${index}.`)] }),
          ],
        }),
      );
  }
  const body =
    textParagraph("Heading") +
    textParagraph("First clause.") +
    paragraph({ content: run("Second clause") + footnoteReference(1) }) +
    textParagraph("Third clause.") +
    table(rows) +
    textParagraph("Fourth clause.") +
    textParagraph("Fifth clause.") +
    textParagraph("Sixth clause.") +
    textParagraph("End.");
  return wordPackage({ body, footnotes: footnote(1, "A body note.") });
};

describe("editor-shaped mutations", () => {
  test("the reader's view rules agree with the endpoints every mutation writes", async () => {
    const source = await mutationSource();
    const stories = await readStories(source);
    const seen = new Set<string>();
    for (let seed = 0; seed < 60; seed += 1) {
      const mutated = mutateStories(stories, createRandom(seed), {
        tables: { table: 1 },
      });
      for (const feature of Object.keys(mutated.features))
        seen.add(feature.split(":")[0] ?? feature);
      for (const view of ["accept", "reject"] as const) {
        const endpoint =
          view === "accept" ? mutated.accepted : mutated.rejected;
        const mismatches = diffStructure(
          structureOf(endpoint, view),
          structureOf(mutated.markup, view),
        );
        expect(`${seed} ${view}: ${describeMismatches(mismatches)}`).toBe(
          `${seed} ${view}: `,
        );
      }
    }
    // Every feature is drawn somewhere in the range.
    expect([...seen].sort()).toEqual(
      [
        "allRowsRemoved",
        "bookmarkFromDeleted",
        "combinedMarks",
        "crossCellBookmark",
        "deleteParagraph",
        "deleteRow",
        "insertParagraph",
        "insertRow",
        "mergedRowRemoved",
        "nestedRowRemoved",
        "nestedTable",
        "noteInCell",
        "noteInRemovedRow",
        "pPrChange",
        "rPrChange",
        "rowOnlyMarks",
        "rowWrapper",
        "sectionBreak",
        "textBox",
      ].sort(),
    );
  });

  for (const seed of [3, 7, 11, 19]) {
    test(`accept and reject --all of mutation ${seed} reach the endpoints it wrote`, async () => {
      const result = await checkMutatedDocument(await mutationSource(), seed, {
        tables: { table: 1 },
        transforms: ["accept", "reject"],
      });
      const failures = result.findings.filter(
        (finding) => finding.verdict !== "match",
      );
      expect(failures).toEqual([]);
    }, 60_000);
  }

  test("the compare round trip over mutated tables reaches both endpoints", async () => {
    const source = await mutationSource();
    for (let seed = 0; seed < 6; seed += 1) {
      // oxlint-disable-next-line no-await-in-loop -- one CLI run at a time
      const result = await checkMutatedDocument(source, seed, {
        tables: {
          table: 1,
          deleteRow: 0.3,
          insertRow: 0.3,
          allRowsRemoved: 0,
        },
        body: false,
        transforms: ["compare"],
      });
      const broken = result.findings.find(
        (finding) => finding.verdict === "mismatch",
      );
      if (broken !== undefined)
        throw new Error(
          `seed ${seed}: redline ${broken.transform === "compare-accept" ? "accepted" : "rejected"}: ${broken.detail}`,
        );
    }
  }, 120_000);
});

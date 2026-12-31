import { expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { CanonicalPublicOperations } from "../canonical/canonicalPublicOperations";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import {
  type CanonicalCommit,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createEmptyDocx } from "../docx/rezip";
import { prepareCanonicalCommands } from "./canonicalStructure";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable="w14"';

const box = '<w:p w14:paraId="20000001"><w:r><w:t>Box</w:t></w:r></w:p>';
const shapes = {
  drawing: `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${box}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`,
  vml: `<w:pict><v:shape style="width:2in;height:1in"><v:textbox><w:txbxContent>${box}</w:txbxContent></v:textbox></v:shape></w:pict>`,
};
const orders = [
  "Enter then type",
  "type then Enter",
  "Enter then replace",
  "Enter then Replace All",
  "add row then type",
  "accept paragraph then type",
  "save between edits",
  "save between edits with an untouched header",
  "full then small save",
  "overlapping saves",
] as const;
for (const ids of [false, true])
  for (const [kind, shape] of Object.entries(shapes))
    for (const beside of [false, true])
      for (const name of orders) {
        test(
          kind +
            (ids ? " with ids " : " without ids ") +
            (beside ? "beside text" : "alone") +
            ": " +
            name,
          async () => {
            const zip = await ZipArchive.read(await createEmptyDocx());
            const part = "word/document.xml";
            const neighbor = beside ? "<w:r><w:t>Beside</w:t></w:r>" : "";
            const header =
              name === "save between edits with an untouched header";
            const rel =
              "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            const section = header
              ? '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>'
              : "<w:sectPr/>";
            if (header) {
              const path = "word/_rels/document.xml.rels";
              const rels = await zip.entry(path)!.text();
              zip.set(
                path,
                rels.replace(
                  "</Relationships>",
                  `<Relationship Id="rIdHeader" Type="${rel}/header" Target="header1.xml"/></Relationships>`,
                ),
              );
              const types = await zip.entry("[Content_Types].xml")!.text();
              zip.set(
                "[Content_Types].xml",
                types.replace(
                  "</Types>",
                  '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
                ),
              );
              zip.set(
                "word/header1.xml",
                `<w:hdr ${NS}><w:p${ids ? ' w14:paraId="30000001"' : ""}><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>`,
              );
            }
            const row = name === "add row then type";
            const suggestion = name === "accept paragraph then type";
            const all = name === "Enter then Replace All";
            let other = "";
            if (row)
              other =
                '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="40000001"><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
            else if (all)
              other =
                '<w:p w14:paraId="40000001"><w:r><w:t>Box</w:t></w:r></w:p>';
            const source = `<w:document ${NS} xmlns:r="${rel}"><w:body><w:p w14:paraId="10000001"><w:r><w:t>Tail</w:t></w:r></w:p><w:p w14:paraId="20000000"><w:r>${shape}</w:r>${neighbor}</w:p>${other}${section}</w:body></w:document>`;
            zip.set(
              part,
              ids ? source : source.replaceAll(/ w14:paraId="[^"]+"/gu, ""),
            );
            const { session } = (
              await openCanonicalDocxSession(
                (await zip.generate()).slice().buffer,
              )
            ).unwrap();
            let state = EditorState.create({ doc: session.projection.doc });
            const select = (word: string, offset: number) => {
              let at = -1;
              state.doc.descendants((node, pos) => {
                if (node.text === word) at = pos + offset;
              });
              expect(at).toBeGreaterThan(0);
              state = state.apply(
                state.tr.setSelection(TextSelection.create(state.doc, at)),
              );
              return at;
            };
            const publish = (commit: CanonicalCommit) => {
              state = publishCanonicalProjection({
                session,
                state,
                commit,
              }).unwrap().state;
            };
            const enter = () => {
              select("Tail", 2);
              publish(session.prepareSplit(state).unwrap());
            };
            const first = name !== "type then Enter";
            const save = header || name === "save between edits";
            // An untouched header keeps its original bytes. Without an id
            // there the saved package cannot become the next baseline.
            const adopted = save && (!header || ids);
            const replace = name === "Enter then replace";
            if (row || suggestion) {
              const at = select(row ? "Cell" : "Tail", 1);
              const { blockId } = session.projection
                .inputAddressAt(at)
                .unwrap();
              const executor = new CanonicalPublicOperations({
                snapshotState: ({ doc }) => createFolioAIEditSnapshot(doc),
                undoLimit: 10,
                session,
                getState: () => state,
                publish: (commit) => {
                  publish(commit);
                  return true;
                },
              });
              const result = executor.apply({
                snapshot: createFolioAIEditSnapshot(state.doc),
                undefinedReferences: "refuse",
                batch: {
                  version: 1,
                  mode: row ? "direct" : "suggested",
                  operations: [
                    row
                      ? {
                          id: "edit",
                          type: "insertTableRow",
                          blockId,
                          position: "after",
                          cellTexts: ["Row"],
                        }
                      : {
                          id: "edit",
                          type: "insertAfterBlock",
                          blockId,
                          text: "Inserted",
                        },
                  ],
                },
              });
              expect(result.skipped).toEqual([]);
              if (suggestion)
                publish(
                  session
                    .prepareSuggestion(state, {
                      suggestionId: "edit",
                      resolution: "accept",
                      author: "Reviewer",
                      date: "2026-02-02T00:00:00Z",
                    })
                    .unwrap(),
                );
            } else if (first) enter();
            if (save) {
              const snapshot = session.captureSaveSnapshot();
              const { buffer } = await serializeCanonicalSave({ snapshot });
              expect(session.beginSaveBaseline(snapshot.version)).toBe(true);
              expect(
                session.completeSaveBaseline(
                  snapshot.version,
                  await parseDocx(buffer, { preloadFonts: false }),
                ),
              ).toBe(adopted);
            }
            if (all) {
              const ranges: {
                type: "replaceText";
                from: number;
                to: number;
                text: string;
              }[] = [];
              state.doc.descendants((node, pos) => {
                if (node.text === "Box")
                  ranges.unshift({
                    type: "replaceText",
                    from: pos,
                    to: pos + 3,
                    text: "New",
                  });
              });
              expect(ranges).toHaveLength(2);
              publish(
                prepareCanonicalCommands(session, state, ranges).unwrap(),
              );
            } else {
              const from = select("Box", 0);
              publish(
                session
                  .prepareReplace(state, {
                    from,
                    to: from + (replace ? 3 : 0),
                    text: "New",
                    semantic: replace ? "replacement" : "typing",
                  })
                  .unwrap(),
              );
            }
            if (!first) enter();
            const write = (selectiveSave = true) =>
              serializeCanonicalSave({
                snapshot: session.captureSaveSnapshot(),
                featureFlags: { selectiveSave },
              });
            const expected = replace || all ? "New" : "NewBox";
            const check = async ({
              buffer,
              path,
            }: Awaited<ReturnType<typeof write>>) => {
              expect(path).toBe(adopted ? "selective" : "full-repack");
              const xml = await (
                await ZipArchive.read(buffer)
              )
                .entry(part)
                ?.text();

              expect(
                xml
                  ?.split("<w:txbxContent>")[1]
                  ?.split("</w:txbxContent>")[0]
                  ?.replaceAll(/<[^>]*>/gu, ""),
              ).toBe(expected);
              const reopened = (
                await openCanonicalDocxSession(buffer)
              ).unwrap();
              if (all)
                expect(
                  reopened.session.projection.doc.textContent.match(/New/gu),
                ).toHaveLength(2);
              expect(reopened.session.projection.doc.textContent).toContain(
                expected,
              );
            };
            if (name === "full then small save")
              await check(await write(false));
            if (name === "overlapping saves") {
              const [one, two] = await Promise.all([write(), write()]);
              await check(one);
              await check(two);
            } else await check(await write());
          },
        );
      }

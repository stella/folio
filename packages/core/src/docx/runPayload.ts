/**
 * What a run must hold to exist, asked in one place.
 *
 * A run is text plus marks: `w:rPr` says how the run's payload looks, and a
 * run that holds no payload states nothing a reader can show. The parser has
 * said so since it began normalising syntactically empty runs, and that answer
 * is only safe while every other site gives the same one. Three sites ask:
 * the parser's keep rule decides whether a parsed run reaches the model, the
 * consolidator decides whether a run it did not merge reaches the result, and
 * the serializer decides whether a run reaches the file.
 *
 * A site that answers differently does not lose a run outright; it makes the
 * saves oscillate, which is worse because the first save looks right. A writer
 * that emits `<w:r><w:rPr…/></w:r>` hands the next parse a run that parse
 * drops, so save 2 differs from save 1 and no single save can be compared
 * against anything. Every run child folio does not model therefore lives in
 * `content` as preserved markup, and a text box does too until
 * `enrichParagraphTextBoxes` exchanges it for a shape, so the model alone
 * answers for every run.
 */

import type { Run } from "../types/document";

export const runHoldsPayload = (run: Run): boolean => run.content.length > 0;

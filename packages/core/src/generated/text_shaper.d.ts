/* tslint:disable */
/* eslint-disable */

/**
 * Resolve the bidirectional levels and visual order of one line.
 *
 * `right_to_left` is the paragraph direction, or `None` for rules P2 and P3.
 * Returns `[paragraphLevel, charCount, level * charCount, visualIndex *
 * charCount]`, counting characters as Unicode scalar values.
 */
export function resolveBidi(text: string, right_to_left?: boolean | null): Int32Array;

/**
 * Shape one run of text with one face.
 *
 * Returns `[unitsPerEm, glyphCount, (glyphId, cluster, xAdvance, yAdvance,
 * xOffset, yOffset) * glyphCount]` in font units.
 *
 * # Errors
 *
 * A string describing why the run could not be shaped: bytes that are not a
 * readable face, or a feature tag that is not four characters. The caller gets
 * a rejection rather than a run of no glyphs, which would paint as nothing.
 */
export function shapeRun(font: Uint8Array | number[], face_index: number, text: string, right_to_left: boolean, script: string, language: string, features_on: string[], features_off: string[], weight?: number | null): Int32Array;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly resolveBidi: (a: number, b: number, c: number, d: number) => void;
    readonly shapeRun: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number, i: number, j: number, k: number, l: number, m: number, n: number, o: number, p: number) => void;
    readonly __wbindgen_export: (a: number, b: number) => number;
    readonly __wbindgen_export2: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_export3: (a: number, b: number, c: number) => void;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_add_to_stack_pointer: (a: number) => number;
    readonly __wbindgen_export4: () => number;
    readonly __wbindgen_export5: (a: number, b: number) => void;
    readonly __wbindgen_export6: (a: number) => void;
    readonly __wbindgen_start: () => void;
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;

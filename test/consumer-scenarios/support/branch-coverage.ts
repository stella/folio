/**
 * Engine branch coverage as a corpus signal. The packed @stll/docx-core
 * bundle keeps a marker comment where each source module starts
 * (`// src/ops/resolve.ts`, or a `//#region src/ops/resolve.ts` ...
 * `//#endregion` pair); V8 precise block coverage, taken per case so the
 * counters reset, is restricted to the regions of the modules that resolve
 * and apply review operations and mapped to block keys that name the nearest
 * named enclosing function and offsets relative to it, so a change elsewhere
 * in the bundle (or elsewhere in the module) leaves the keys alone. The fuzz
 * loop adds the keys to a flow's signature, so a flow that runs a block no
 * corpus flow ran is admitted. Imports nothing from folio.
 */

import { readFileSync } from "node:fs";
import { Session } from "node:inspector/promises";
import { fileURLToPath } from "node:url";

/** The engine modules whose blocks count. */
export const BRANCH_COVERAGE_MODULES: readonly string[] = [
  "src/ops/resolve.ts",
  "src/ops/apply.ts",
];

/** The signature prefix of a block key. */
export const BLOCK_PREFIX = "block ";

export const isBlockElement = (element: string): boolean =>
  element.startsWith(BLOCK_PREFIX);

/** A module's span of a bundle, in string offsets (what V8 reports). */
export type Region = { module: string; start: number; end: number };

const REGION_START = /^\/\/#region (\S+)$/;
const REGION_END = /^\/\/#endregion\b/;
const MODULE_MARKER = /^\/\/ (\S+\.(?:[cm]?[jt]sx?|json))$/;

/** The regions of `modules` in a bundle's source, in source order. */
export const bundleRegions = (
  source: string,
  modules: readonly string[] = BRANCH_COVERAGE_MODULES,
): Region[] => {
  const wanted = new Set(modules);
  const regions: Region[] = [];
  let open: { module: string; start: number } | null = null;
  const close = (end: number): void => {
    if (open !== null && wanted.has(open.module))
      regions.push({ module: open.module, start: open.start, end });
    open = null;
  };
  let offset = 0;
  while (offset <= source.length) {
    const newline = source.indexOf("\n", offset);
    const lineEnd = newline === -1 ? source.length : newline;
    const line = source.slice(offset, lineEnd).replace(/\r$/, "");
    const next = newline === -1 ? source.length + 1 : newline + 1;
    if (line.startsWith("//")) {
      const region = REGION_START.exec(line) ?? MODULE_MARKER.exec(line);
      if (region !== null) {
        close(offset);
        open = {
          module: region[1] ?? "",
          start: Math.min(next, source.length),
        };
      } else if (REGION_END.test(line)) {
        close(offset);
      }
    }
    offset = next;
  }
  close(source.length);
  return regions;
};

/** One function's entry in a V8 precise coverage report. */
export type FunctionCoverage = {
  functionName: string;
  ranges: { startOffset: number; endOffset: number; count: number }[];
};

export type ScriptCoverage = { url: string; functions: FunctionCoverage[] };

type KnownFunction = {
  name: string;
  start: number;
  end: number;
  /**
   * The named functions around it (itself included), outermost first, and
   * the innermost one's start; null at module level; undefined until known.
   */
  anchor: { path: string; start: number } | null | undefined;
  /** Every block range this function has reported, by "start:end". */
  blocks: Map<string, [number, number]>;
};

type KnownRegion = Region & { functions: Map<string, KnownFunction> };

const moduleLabel = (module: string): string =>
  module.slice(module.lastIndexOf("/") + 1);

/**
 * The covered block keys of one report, given every block its functions
 * have reported so far. V8 leaves out a block whose count equals its
 * parent's, so a block is covered when the innermost range of this report
 * that contains it ran, whether or not this report names the block itself.
 */
export type BlockTracker = {
  /** The covered keys of `scripts` (one report); the tracker learns its blocks. */
  observe: (scripts: readonly ScriptCoverage[]) => string[];
};

/**
 * A tracker over the scripts whose regions `regionsOf(url)` gives ([] for a
 * script that does not count; asked once per url).
 */
export const createBlockTracker = (
  regionsOf: (url: string) => readonly Region[],
): BlockTracker => {
  const regionsByUrl = new Map<string, KnownRegion[]>();
  const regionsFor = (url: string): KnownRegion[] => {
    let regions = regionsByUrl.get(url);
    if (regions === undefined) {
      regions = regionsOf(url).map(({ module, start, end }) => ({
        module,
        start,
        end,
        functions: new Map(),
      }));
      regionsByUrl.set(url, regions);
    }
    return regions;
  };

  const anchorOf = (
    region: KnownRegion,
    fn: KnownFunction,
  ): { path: string; start: number } | null => {
    const named = [...region.functions.values()]
      .filter(
        (other) =>
          other.name !== "" && other.start <= fn.start && fn.end <= other.end,
      )
      .sort((a, b) => a.start - b.start || b.end - a.end);
    const innermost = named.at(-1);
    return innermost === undefined
      ? null
      : {
          path: named.map((other) => other.name).join("/"),
          start: innermost.start,
        };
  };

  const keyOf = (
    region: KnownRegion,
    fn: KnownFunction,
    [start, end]: [number, number],
  ): string => {
    const anchor = fn.anchor ?? { path: "", start: region.start };
    return `${BLOCK_PREFIX}${moduleLabel(region.module)} ${anchor.path}+${start - anchor.start}:${end - anchor.start}`;
  };

  return {
    observe: (scripts) => {
      const keys = new Set<string>();
      for (const script of scripts) {
        const regions = regionsFor(script.url);
        if (regions.length === 0) continue;
        const reported: [KnownRegion, KnownFunction, FunctionCoverage][] = [];
        // Learn every function and block first, so anchors see the whole report.
        for (const coverage of script.functions) {
          const [own] = coverage.ranges;
          if (own === undefined) continue;
          const region = regions.find(
            (candidate) =>
              candidate.start <= own.startOffset &&
              own.startOffset < candidate.end,
          );
          if (region === undefined) continue;
          const id = `${own.startOffset}:${own.endOffset}`;
          let fn = region.functions.get(id);
          if (fn === undefined) {
            fn = {
              name: coverage.functionName,
              start: own.startOffset,
              end: own.endOffset,
              anchor: undefined,
              blocks: new Map(),
            };
            region.functions.set(id, fn);
          }
          for (const range of coverage.ranges)
            fn.blocks.set(`${range.startOffset}:${range.endOffset}`, [
              range.startOffset,
              range.endOffset,
            ]);
          reported.push([region, fn, coverage]);
        }
        for (const [region, fn, coverage] of reported) {
          if (fn.anchor === undefined) fn.anchor = anchorOf(region, fn);
          if ((coverage.ranges[0]?.count ?? 0) === 0) continue;
          for (const block of fn.blocks.values()) {
            // Ranges come in pre-order: the last that contains a block is innermost.
            let count = 0;
            for (const range of coverage.ranges) {
              if (range.startOffset <= block[0] && block[1] <= range.endOffset)
                count = range.count;
            }
            if (count > 0) keys.add(keyOf(region, fn, block));
          }
        }
      }
      return [...keys].sort();
    },
  };
};

/** The regions of the script at `url` when it is a packed docx-core file. */
export const docxCoreRegions = (url: string): Region[] => {
  if (!url.startsWith("file:") || !url.includes("/@stll/docx-core/")) return [];
  try {
    return bundleRegions(readFileSync(fileURLToPath(url), "utf8"));
  } catch {
    return [];
  }
};

export type BranchCoverage = {
  /** Reset the counters: what runs from here on is the next case. */
  reset: () => Promise<void>;
  /** The block keys the case since the last reset covered. */
  take: () => Promise<string[]>;
  stop: () => Promise<void>;
};

/** Precise block coverage of this process, restricted to the engine regions. */
export const startBranchCoverage = async (
  regionsOf: (url: string) => readonly Region[] = docxCoreRegions,
): Promise<BranchCoverage> => {
  const session = new Session();
  session.connect();
  await session.post("Profiler.enable");
  await session.post("Profiler.startPreciseCoverage", {
    callCount: true,
    detailed: true,
  });
  const tracker = createBlockTracker(regionsOf);
  return {
    reset: async () => {
      await session.post("Profiler.takePreciseCoverage");
    },
    take: async () => {
      const { result } = await session.post("Profiler.takePreciseCoverage");
      return tracker.observe(result);
    },
    stop: async () => {
      await session.post("Profiler.stopPreciseCoverage");
      await session.post("Profiler.disable");
      session.disconnect();
    },
  };
};

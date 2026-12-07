import type {
  AbstractNumbering,
  NumberingDefinitions,
  NumberingInstance,
} from "../types/document";

/**
 * A style a numbering definition names, detached while the definition crosses
 * into a package that does not define the style yet.
 *
 * Numbering and styles name each other: a style's `w:numPr` names a numbering
 * instance, and a level's `w:pStyle`, an abstract's `w:styleLink` and
 * `w:numStyleLink`, and an override level's `w:pStyle` name styles. Importing
 * one before the other leaves a dangling reference either way, so the numbering
 * lands first without these links, and they come back with the styles.
 */
export type NumberingStyleLink =
  | { slot: "styleLink"; abstractNumId: number; styleId: string }
  | { slot: "numStyleLink"; abstractNumId: number; styleId: string }
  | { slot: "level"; abstractNumId: number; ilvl: number; styleId: string }
  | { slot: "override"; numId: number; ilvl: number; styleId: string };

type DetachedAbstract = {
  abstract: AbstractNumbering;
  links: NumberingStyleLink[];
};

/** The abstract without the style links `isDefined` rejects, and those links. */
export const detachAbstractStyleLinks = (
  abstract: AbstractNumbering,
  isDefined: (styleId: string) => boolean,
): DetachedAbstract => {
  const { abstractNumId } = abstract;
  const links: NumberingStyleLink[] = [];
  const { styleLink, numStyleLink, ...rest } = abstract;
  const levels = abstract.levels.map((level) => {
    if (level.pStyle === undefined || isDefined(level.pStyle)) return level;
    links.push({
      slot: "level",
      abstractNumId,
      ilvl: level.ilvl,
      styleId: level.pStyle,
    });
    const { pStyle: _pStyle, ...detached } = level;
    return detached;
  });
  const keepStyleLink = styleLink === undefined || isDefined(styleLink);
  const keepNumStyleLink =
    numStyleLink === undefined || isDefined(numStyleLink);
  if (!keepStyleLink)
    links.push({ slot: "styleLink", abstractNumId, styleId: styleLink });
  if (!keepNumStyleLink)
    links.push({ slot: "numStyleLink", abstractNumId, styleId: numStyleLink });
  return {
    abstract: {
      ...rest,
      ...(keepStyleLink && styleLink !== undefined && { styleLink }),
      ...(keepNumStyleLink && numStyleLink !== undefined && { numStyleLink }),
      levels,
    },
    links,
  };
};

type DetachedInstance = {
  instance: NumberingInstance;
  links: NumberingStyleLink[];
};

/** The instance without the override styles `isDefined` rejects, and those links. */
export const detachInstanceStyleLinks = (
  instance: NumberingInstance,
  isDefined: (styleId: string) => boolean,
): DetachedInstance => {
  const links: NumberingStyleLink[] = [];
  if (instance.levelOverrides === undefined) return { instance, links };
  const levelOverrides = instance.levelOverrides.map((override) => {
    const pStyle = override.lvl?.pStyle;
    if (override.lvl === undefined || pStyle === undefined || isDefined(pStyle))
      return override;
    links.push({
      slot: "override",
      numId: instance.numId,
      ilvl: override.ilvl,
      styleId: pStyle,
    });
    const { pStyle: _pStyle, ...lvl } = override.lvl;
    return { ...override, lvl };
  });
  return { instance: { ...instance, levelOverrides }, links };
};

/**
 * `numbering` with each detached link restored under the id `resolve` gives
 * its style in the package now. A style that still has no id there stays
 * detached: the link would name nothing.
 */
export const reattachNumberingStyleLinks = (
  numbering: NumberingDefinitions,
  links: readonly NumberingStyleLink[],
  resolve: (styleId: string) => string | undefined,
): NumberingDefinitions => {
  const abstractLinks = new Map<number, Partial<AbstractNumbering>>();
  const levelLinks = new Map<string, string>();
  const overrideLinks = new Map<string, string>();
  for (const link of links) {
    const styleId = resolve(link.styleId);
    if (styleId === undefined) continue;
    switch (link.slot) {
      case "styleLink":
      case "numStyleLink": {
        const entry = abstractLinks.get(link.abstractNumId) ?? {};
        entry[link.slot] = styleId;
        abstractLinks.set(link.abstractNumId, entry);
        break;
      }
      case "level":
        levelLinks.set(`${link.abstractNumId}:${link.ilvl}`, styleId);
        break;
      case "override":
        overrideLinks.set(`${link.numId}:${link.ilvl}`, styleId);
        break;
      default: {
        const unreachable: never = link;
        return unreachable;
      }
    }
  }
  if (
    abstractLinks.size === 0 &&
    levelLinks.size === 0 &&
    overrideLinks.size === 0
  )
    return numbering;
  return {
    ...numbering,
    abstractNums: numbering.abstractNums.map((abstract) => ({
      ...abstract,
      ...abstractLinks.get(abstract.abstractNumId),
      levels: abstract.levels.map((level) => {
        const pStyle = levelLinks.get(
          `${abstract.abstractNumId}:${level.ilvl}`,
        );
        return pStyle === undefined ? level : { ...level, pStyle };
      }),
    })),
    nums: numbering.nums.map((instance) =>
      instance.levelOverrides === undefined
        ? instance
        : {
            ...instance,
            levelOverrides: instance.levelOverrides.map((override) => {
              const pStyle = overrideLinks.get(
                `${instance.numId}:${override.ilvl}`,
              );
              return pStyle === undefined || override.lvl === undefined
                ? override
                : { ...override, lvl: { ...override.lvl, pStyle } };
            }),
          },
    ),
  };
};

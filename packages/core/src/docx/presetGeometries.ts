/**
 * Outlines of preset shapes (`ST_ShapeType`), after the preset definitions of
 * ECMA-376 part 1, annex D.
 *
 * Path data names guides: `M x y`, `L x y`, `A wR hR stAng swAng`,
 * `C x1 y1 x2 y2 x y` and `Z`. Angles are in 60,000ths of a degree.
 */

export type PresetGeometry = {
  /** Default adjustments, which a shape's `a:avLst` overrides by name. */
  adjustments?: Readonly<Record<string, number>>;
  /** Guides in the order they are worked out. */
  guides?: Readonly<Record<string, string>>;
  /** The path coordinates' own width and height; the shape's size if absent. */
  space?: readonly [width: number, height: number];
  paths: readonly { d: string; paints?: "fill" | "stroke" }[];
};

const ELLIPSE =
  "M l vc A wd2 hd2 cd2 cd4 A wd2 hd2 3cd4 cd4 A wd2 hd2 0 cd4 A wd2 hd2 cd4 cd4 Z";

const ROUND_RECT =
  "M l x1 A x1 x1 cd2 cd4 L x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4 L x1 b A x1 x1 cd4 cd4 Z";

const HORIZONTAL_ARROW = {
  a1: "pin 0 adj1 100000",
  dy: "*/ h a1 200000",
  y1: "+- vc 0 dy",
  y2: "+- vc dy 0",
} as const;

const VERTICAL_ARROW = {
  a1: "pin 0 adj1 100000",
  dx: "*/ w a1 200000",
  x1: "+- hc 0 dx",
  x2: "+- hc dx 0",
} as const;

const ARROW_ADJUSTMENTS = { adj1: 50_000, adj2: 50_000 } as const;

const polygon = (d: string, space?: PresetGeometry["space"]) =>
  ({ ...(space ? { space } : {}), paths: [{ d }] }) satisfies PresetGeometry;

const outline = (d: string, rest: Omit<PresetGeometry, "paths"> = {}) =>
  ({ ...rest, paths: [{ d, paints: "stroke" }] }) satisfies PresetGeometry;

const roundedCorner = {
  x2: "+- r 0 x1",
  y2: "+- b 0 x1",
} as const;

/** Where an ellipse meets the angle `angle`, as `x1` and `y1`. */
const pointAtAngle = (angle: string) => ({
  wt1: `sin wd2 ${angle}`,
  ht1: `cos hd2 ${angle}`,
  dx1: "cat2 wd2 ht1 wt1",
  dy1: "sat2 hd2 ht1 wt1",
  x1: "+- hc dx1 0",
  y1: "+- vc dy1 0",
});

const SWEEP = {
  stAng: "pin 0 adj1 21599999",
  enAng: "pin 0 adj2 21599999",
  sw1: "+- enAng 0 stAng",
  sw2: "+- sw1 21600000 0",
  swAng: "?: sw1 sw1 sw2",
  ...pointAtAngle("stAng"),
} as const;

const PENTAGON_GUIDES = {
  swd2: "*/ wd2 hf 100000",
  shd2: "*/ hd2 vf 100000",
  svc: "*/ vc vf 100000",
  dx1: "cos swd2 1080000",
  dx2: "cos swd2 18360000",
  dy1: "sin shd2 1080000",
  dy2: "sin shd2 18360000",
  x1: "+- hc 0 dx1",
  x2: "+- hc 0 dx2",
  x3: "+- hc dx2 0",
  x4: "+- hc dx1 0",
  y1: "+- svc 0 dy1",
  y2: "+- svc 0 dy2",
} as const;

const PRESETS = {
  // Lines and connectors
  line: outline("M l t L r b"),
  straightConnector1: outline("M l t L r b"),
  lineInv: outline("M l b L r t"),
  bentConnector2: outline("M l t L r t L r b"),
  bentConnector3: outline("M l t L x1 t L x1 b L r b", {
    adjustments: { adj1: 50_000 },
    guides: { x1: "*/ w adj1 100000" },
  }),
  curvedConnector2: outline("M l t C wd2 t r hd2 r b"),
  curvedConnector3: outline("M l t C x1 t x2 hd4 x2 vc C x2 y3 x3 b r b", {
    adjustments: { adj1: 50_000 },
    guides: {
      x2: "*/ w adj1 100000",
      x1: "+/ l x2 2",
      x3: "+/ r x2 2",
      y3: "*/ h 3 4",
    },
  }),

  // Basic shapes
  ellipse: polygon(ELLIPSE),
  roundRect: {
    adjustments: { adj: 16_667 },
    guides: {
      a: "pin 0 adj 50000",
      x1: "*/ ss a 100000",
      ...roundedCorner,
    },
    paths: [{ d: ROUND_RECT }],
  },
  round1Rect: {
    adjustments: { adj: 16_667 },
    guides: {
      a: "pin 0 adj 50000",
      x1: "*/ ss a 100000",
      x2: "+- r 0 x1",
    },
    paths: [{ d: "M l t L x2 t A x1 x1 3cd4 cd4 L r b L l b Z" }],
  },
  round2SameRect: {
    adjustments: { adj1: 16_667, adj2: 0 },
    guides: {
      a1: "pin 0 adj1 50000",
      a2: "pin 0 adj2 50000",
      x1: "*/ ss a1 100000",
      x2: "+- r 0 x1",
      x3: "*/ ss a2 100000",
      y3: "+- b 0 x3",
    },
    paths: [
      {
        d: "M x1 t L x2 t A x1 x1 3cd4 cd4 L r y3 A x3 x3 0 cd4 L x3 b A x3 x3 cd4 cd4 L l x1 A x1 x1 cd2 cd4 Z",
      },
    ],
  },
  snip1Rect: {
    adjustments: { adj: 16_667 },
    guides: {
      a: "pin 0 adj 50000",
      x1: "*/ ss a 100000",
      x2: "+- r 0 x1",
    },
    paths: [{ d: "M l t L x2 t L r x1 L r b L l b Z" }],
  },
  triangle: {
    adjustments: { adj: 50_000 },
    guides: { a: "pin 0 adj 100000", x2: "*/ w a 100000" },
    paths: [{ d: "M l b L x2 t L r b Z" }],
  },
  rtTriangle: polygon("M l b L l t L r b Z"),
  diamond: polygon("M l vc L hc t L r vc L hc b Z"),
  parallelogram: {
    adjustments: { adj: 25_000 },
    guides: {
      maxAdj: "*/ 100000 w ss",
      a: "pin 0 adj maxAdj",
      x2: "*/ ss a 100000",
      x5: "+- r 0 x2",
    },
    paths: [{ d: "M l b L x2 t L r t L x5 b Z" }],
  },
  trapezoid: {
    adjustments: { adj: 25_000 },
    guides: {
      maxAdj: "*/ 50000 w ss",
      a: "pin 0 adj maxAdj",
      x2: "*/ ss a 100000",
      x3: "+- r 0 x2",
    },
    paths: [{ d: "M l b L x2 t L x3 t L r b Z" }],
  },
  pentagon: {
    adjustments: { hf: 105_146, vf: 110_557 },
    guides: PENTAGON_GUIDES,
    paths: [{ d: "M x1 y1 L hc t L x4 y1 L x3 y2 L x2 y2 Z" }],
  },
  hexagon: {
    adjustments: { adj: 25_000, vf: 115_470 },
    guides: {
      maxAdj: "*/ 50000 w ss",
      a: "pin 0 adj maxAdj",
      shd2: "*/ hd2 vf 100000",
      x1: "*/ ss a 100000",
      x2: "+- r 0 x1",
      dy1: "sin shd2 3600000",
      y1: "+- vc 0 dy1",
      y2: "+- vc dy1 0",
    },
    paths: [{ d: "M l vc L x1 y1 L x2 y1 L r vc L x2 y2 L x1 y2 Z" }],
  },
  octagon: {
    adjustments: { adj: 29_289 },
    guides: {
      a: "pin 0 adj 50000",
      x1: "*/ ss a 100000",
      ...roundedCorner,
    },
    paths: [{ d: "M l x1 L x1 t L x2 t L r x1 L r y2 L x2 b L x1 b L l y2 Z" }],
  },
  star5: {
    adjustments: { adj: 19_098, hf: 105_146, vf: 110_557 },
    guides: {
      a: "pin 0 adj 50000",
      ...PENTAGON_GUIDES,
      iwd2: "*/ swd2 a 50000",
      ihd2: "*/ shd2 a 50000",
      sdx1: "cos iwd2 20520000",
      sdx2: "cos iwd2 3240000",
      sdy1: "sin ihd2 3240000",
      sdy2: "sin ihd2 20520000",
      sx1: "+- hc 0 sdx1",
      sx2: "+- hc 0 sdx2",
      sx3: "+- hc sdx2 0",
      sx4: "+- hc sdx1 0",
      sy1: "+- svc 0 sdy1",
      sy2: "+- svc 0 sdy2",
      sy3: "+- svc ihd2 0",
    },
    paths: [
      {
        d: "M x1 y1 L sx2 sy1 L hc t L sx3 sy1 L x4 y1 L sx4 sy2 L x3 y2 L hc sy3 L x2 y2 L sx1 sy2 Z",
      },
    ],
  },
  plus: {
    adjustments: { adj: 25_000 },
    guides: {
      a: "pin 0 adj 50000",
      x1: "*/ ss a 100000",
      ...roundedCorner,
    },
    paths: [
      {
        d: "M l x1 L x1 x1 L x1 t L x2 t L x2 x1 L r x1 L r y2 L x2 y2 L x2 b L x1 b L x1 y2 L l y2 Z",
      },
    ],
  },
  donut: {
    adjustments: { adj: 25_000 },
    guides: {
      a: "pin 0 adj 50000",
      dr: "*/ ss a 100000",
      iwd2: "+- wd2 0 dr",
      ihd2: "+- hd2 0 dr",
    },
    paths: [
      {
        // The inner ring runs the other way, which leaves the hole unfilled.
        d: `${ELLIPSE} M dr vc A iwd2 ihd2 cd2 -5400000 A iwd2 ihd2 cd4 -5400000 A iwd2 ihd2 0 -5400000 A iwd2 ihd2 3cd4 -5400000 Z`,
      },
    ],
  },
  can: {
    adjustments: { adj: 25_000 },
    guides: {
      maxAdj: "*/ 50000 h ss",
      a: "pin 0 adj maxAdj",
      y1: "*/ ss a 200000",
      y3: "+- b 0 y1",
    },
    paths: [
      { d: "M l y1 A wd2 y1 cd2 -10800000 L r y3 A wd2 y1 0 cd2 Z" },
      { d: "M l y1 A wd2 y1 cd2 cd2 A wd2 y1 0 cd2 Z" },
    ],
  },
  cube: {
    adjustments: { adj: 25_000 },
    guides: {
      a: "pin 0 adj 100000",
      y1: "*/ ss a 100000",
      y4: "+- b 0 y1",
      x4: "+- r 0 y1",
    },
    paths: [
      { d: "M l y1 L x4 y1 L x4 b L l b Z" },
      { d: "M x4 y1 L r t L r y4 L x4 b Z" },
      { d: "M l y1 L y1 t L r t L x4 y1 Z" },
    ],
  },

  // Arcs
  arc: {
    adjustments: { adj1: 16_200_000, adj2: 0 },
    guides: SWEEP,
    paths: [
      { d: "M x1 y1 A wd2 hd2 stAng swAng L hc vc Z", paints: "fill" },
      { d: "M x1 y1 A wd2 hd2 stAng swAng", paints: "stroke" },
    ],
  },
  chord: {
    adjustments: { adj1: 2_700_000, adj2: 16_200_000 },
    guides: SWEEP,
    paths: [{ d: "M x1 y1 A wd2 hd2 stAng swAng Z" }],
  },
  pie: {
    adjustments: { adj1: 0, adj2: 16_200_000 },
    guides: SWEEP,
    paths: [{ d: "M x1 y1 A wd2 hd2 stAng swAng L hc vc Z" }],
  },

  // Brackets and braces
  leftBracket: {
    adjustments: { adj: 8333 },
    guides: {
      maxAdj: "*/ 50000 h ss",
      a: "pin 0 adj maxAdj",
      y1: "*/ ss a 100000",
    },
    paths: [
      { d: "M r b A w y1 cd4 cd4 L l y1 A w y1 cd2 cd4 Z", paints: "fill" },
      { d: "M r b A w y1 cd4 cd4 L l y1 A w y1 cd2 cd4", paints: "stroke" },
    ],
  },
  rightBracket: {
    adjustments: { adj: 8333 },
    guides: {
      maxAdj: "*/ 50000 h ss",
      a: "pin 0 adj maxAdj",
      y1: "*/ ss a 100000",
      y2: "+- b 0 y1",
    },
    paths: [
      { d: "M l t A w y1 3cd4 cd4 L r y2 A w y1 0 cd4 Z", paints: "fill" },
      { d: "M l t A w y1 3cd4 cd4 L r y2 A w y1 0 cd4", paints: "stroke" },
    ],
  },
  bracketPair: {
    adjustments: { adj: 16_667 },
    guides: {
      a: "pin 0 adj 50000",
      x1: "*/ ss a 100000",
      ...roundedCorner,
    },
    paths: [
      { d: ROUND_RECT, paints: "fill" },
      {
        d: "M x1 b A x1 x1 cd4 cd4 L l x1 A x1 x1 cd2 cd4 M x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4",
        paints: "stroke",
      },
    ],
  },
  leftBrace: {
    adjustments: { adj1: 8333, adj2: 50_000 },
    guides: {
      a2: "pin 0 adj2 100000",
      q1: "+- 100000 0 a2",
      q2: "min q1 a2",
      q3: "*/ q2 1 2",
      maxAdj1: "*/ q3 h ss",
      a1: "pin 0 adj1 maxAdj1",
      y1: "*/ ss a1 100000",
      y3: "*/ h a2 100000",
      y4: "+- y3 y1 0",
    },
    paths: [
      {
        d: "M r b A wd2 y1 cd4 cd4 L hc y4 A wd2 y1 0 -5400000 A wd2 y1 cd4 -5400000 L hc y1 A wd2 y1 cd2 cd4 Z",
        paints: "fill",
      },
      {
        d: "M r b A wd2 y1 cd4 cd4 L hc y4 A wd2 y1 0 -5400000 A wd2 y1 cd4 -5400000 L hc y1 A wd2 y1 cd2 cd4",
        paints: "stroke",
      },
    ],
  },
  rightBrace: {
    adjustments: { adj1: 8333, adj2: 50_000 },
    guides: {
      a2: "pin 0 adj2 100000",
      q1: "+- 100000 0 a2",
      q2: "min q1 a2",
      q3: "*/ q2 1 2",
      maxAdj1: "*/ q3 h ss",
      a1: "pin 0 adj1 maxAdj1",
      y1: "*/ ss a1 100000",
      y3: "*/ h a2 100000",
      y2: "+- y3 0 y1",
      y4: "+- b 0 y1",
    },
    paths: [
      {
        d: "M l t A wd2 y1 3cd4 cd4 L hc y2 A wd2 y1 cd2 -5400000 A wd2 y1 3cd4 -5400000 L hc y4 A wd2 y1 0 cd4 Z",
        paints: "fill",
      },
      {
        d: "M l t A wd2 y1 3cd4 cd4 L hc y2 A wd2 y1 cd2 -5400000 A wd2 y1 3cd4 -5400000 L hc y4 A wd2 y1 0 cd4",
        paints: "stroke",
      },
    ],
  },

  // Block arrows
  rightArrow: {
    adjustments: ARROW_ADJUSTMENTS,
    guides: {
      ...HORIZONTAL_ARROW,
      maxAdj2: "*/ 100000 w ss",
      a2: "pin 0 adj2 maxAdj2",
      dx: "*/ ss a2 100000",
      x1: "+- r 0 dx",
    },
    paths: [{ d: "M l y1 L x1 y1 L x1 t L r vc L x1 b L x1 y2 L l y2 Z" }],
  },
  leftArrow: {
    adjustments: ARROW_ADJUSTMENTS,
    guides: {
      ...HORIZONTAL_ARROW,
      maxAdj2: "*/ 100000 w ss",
      a2: "pin 0 adj2 maxAdj2",
      x2: "*/ ss a2 100000",
    },
    paths: [{ d: "M l vc L x2 t L x2 y1 L r y1 L r y2 L x2 y2 L x2 b Z" }],
  },
  upArrow: {
    adjustments: ARROW_ADJUSTMENTS,
    guides: {
      ...VERTICAL_ARROW,
      maxAdj2: "*/ 100000 h ss",
      a2: "pin 0 adj2 maxAdj2",
      y2: "*/ ss a2 100000",
    },
    paths: [{ d: "M l y2 L hc t L r y2 L x2 y2 L x2 b L x1 b L x1 y2 Z" }],
  },
  downArrow: {
    adjustments: ARROW_ADJUSTMENTS,
    guides: {
      ...VERTICAL_ARROW,
      maxAdj2: "*/ 100000 h ss",
      a2: "pin 0 adj2 maxAdj2",
      dy: "*/ ss a2 100000",
      y1: "+- b 0 dy",
    },
    paths: [{ d: "M l y1 L x1 y1 L x1 t L x2 t L x2 y1 L r y1 L hc b Z" }],
  },
  leftRightArrow: {
    adjustments: ARROW_ADJUSTMENTS,
    guides: {
      ...HORIZONTAL_ARROW,
      maxAdj2: "*/ 50000 w ss",
      a2: "pin 0 adj2 maxAdj2",
      x2: "*/ ss a2 100000",
      x3: "+- r 0 x2",
    },
    paths: [
      {
        d: "M l vc L x2 t L x2 y1 L x3 y1 L x3 t L r vc L x3 b L x3 y2 L x2 y2 L x2 b Z",
      },
    ],
  },
  upDownArrow: {
    adjustments: ARROW_ADJUSTMENTS,
    guides: {
      ...VERTICAL_ARROW,
      maxAdj2: "*/ 50000 h ss",
      a2: "pin 0 adj2 maxAdj2",
      y2: "*/ ss a2 100000",
      y3: "+- b 0 y2",
    },
    paths: [
      {
        d: "M l y2 L hc t L r y2 L x2 y2 L x2 y3 L r y3 L hc b L l y3 L x1 y3 L x1 y2 Z",
      },
    ],
  },
  homePlate: {
    adjustments: { adj: 50_000 },
    guides: {
      maxAdj: "*/ 100000 w ss",
      a: "pin 0 adj maxAdj",
      dx: "*/ ss a 100000",
      x1: "+- r 0 dx",
    },
    paths: [{ d: "M l t L x1 t L r vc L x1 b L l b Z" }],
  },
  chevron: {
    adjustments: { adj: 50_000 },
    guides: {
      maxAdj: "*/ 100000 w ss",
      a: "pin 0 adj maxAdj",
      x1: "*/ ss a 100000",
      x2: "+- r 0 x1",
    },
    paths: [{ d: "M l t L x2 t L r vc L x2 b L l b L x1 vc Z" }],
  },

  // Flowchart
  flowChartAlternateProcess: {
    guides: { x1: "*/ ss 1 6", ...roundedCorner },
    paths: [{ d: ROUND_RECT }],
  },
  flowChartConnector: polygon(ELLIPSE),
  flowChartDecision: polygon("M l vc L hc t L r vc L hc b Z"),
  flowChartDelay: polygon("M l t L hc t A wd2 hd2 3cd4 cd2 L l b Z"),
  flowChartDocument: polygon(
    "M 0 0 L 21600 0 L 21600 17322 C 10800 17322 10800 23922 0 20172 Z",
    [21_600, 21_600],
  ),
  flowChartExtract: polygon("M l b L hc t L r b Z"),
  flowChartInputOutput: polygon("M 0 5 L 1 0 L 5 0 L 4 5 Z", [5, 5]),
  flowChartManualInput: polygon("M 0 1 L 5 0 L 5 5 L 0 5 Z", [5, 5]),
  flowChartManualOperation: polygon("M 0 0 L 5 0 L 4 5 L 1 5 Z", [5, 5]),
  flowChartMerge: polygon("M l t L r t L hc b Z"),
  flowChartOffpageConnector: polygon(
    "M 0 0 L 10 0 L 10 8 L 5 10 L 0 8 Z",
    [10, 10],
  ),
  flowChartPredefinedProcess: {
    guides: { x2: "*/ w 7 8" },
    paths: [
      { d: "M l t L r t L r b L l b Z" },
      { d: "M wd8 t L wd8 b M x2 t L x2 b", paints: "stroke" },
    ],
  },
  flowChartPreparation: polygon(
    "M 0 5 L 2 0 L 8 0 L 10 5 L 8 10 L 2 10 Z",
    [10, 10],
  ),
  flowChartPunchedCard: polygon("M 0 1 L 1 0 L 5 0 L 5 5 L 0 5 Z", [5, 5]),
  flowChartTerminator: polygon(
    "M 3475 0 L 18125 0 A 3475 10800 3cd4 cd2 L 3475 21600 A 3475 10800 cd4 cd2 Z",
    [21_600, 21_600],
  ),
} as const satisfies Readonly<Record<string, PresetGeometry>>;

export const PRESET_GEOMETRIES: ReadonlyMap<string, PresetGeometry> = new Map(
  Object.entries(PRESETS),
);

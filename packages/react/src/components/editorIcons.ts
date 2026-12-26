// Geometry from lucide-react 1.88.0. See NOTICE.md for the Lucide and Feather licenses.
import { createElement, type SVGProps } from "react";

type Shape = readonly [
  "path" | "line" | "rect" | "circle",
  Record<string, string>,
];
type IconProps = Omit<SVGProps<SVGSVGElement>, "size"> & {
  size?: number | string;
};

function icon(classes: string, shapes: readonly Shape[]) {
  return function EditorIcon({ size = 24, className, ...props }: IconProps) {
    return createElement(
      "svg",
      {
        xmlns: "http://www.w3.org/2000/svg",
        width: size,
        height: size,
        viewBox: "0 0 24 24",
        fill: "none",
        stroke: "currentColor",
        strokeWidth: 2,
        strokeLinecap: "round",
        strokeLinejoin: "round",
        className: className ? classes + " " + className : classes,
        "aria-hidden": true,
        ...props,
      },
      ...shapes.map(([tag, attributes]) => createElement(tag, attributes)),
    );
  };
}

export const AlertCircleIcon = /* @__PURE__ */ icon(
  "lucide lucide-circle-exclamation-point lucide-alert-circle lucide-circle-alert",
  [
    ["circle", { cx: "12", cy: "12", r: "10" }],
    ["line", { x1: "12", x2: "12", y1: "8", y2: "12" }],
    ["line", { x1: "12", x2: "12.01", y1: "16", y2: "16" }],
  ],
);

export const AlertTriangleIcon = /* @__PURE__ */ icon(
  "lucide lucide-triangle-exclamation-point lucide-alert-triangle lucide-triangle-alert",
  [
    [
      "path",
      {
        d: "m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3",
      },
    ],
    ["path", { d: "M12 9v4" }],
    ["path", { d: "M12 17h.01" }],
  ],
);

export const AlignCenterIcon = /* @__PURE__ */ icon(
  "lucide lucide-text-align-center lucide-align-center",
  [
    ["path", { d: "M21 5H3" }],
    ["path", { d: "M17 12H7" }],
    ["path", { d: "M19 19H5" }],
  ],
);

export const AlignJustifyIcon = /* @__PURE__ */ icon(
  "lucide lucide-text-align-justify lucide-align-justify",
  [
    ["path", { d: "M3 5h18" }],
    ["path", { d: "M3 12h18" }],
    ["path", { d: "M3 19h18" }],
  ],
);

export const AlignLeftIcon = /* @__PURE__ */ icon(
  "lucide lucide-text-align-start lucide-text lucide-align-left",
  [
    ["path", { d: "M21 5H3" }],
    ["path", { d: "M15 12H3" }],
    ["path", { d: "M17 19H3" }],
  ],
);

export const AlignRightIcon = /* @__PURE__ */ icon(
  "lucide lucide-text-align-end lucide-align-right",
  [
    ["path", { d: "M21 5H3" }],
    ["path", { d: "M21 12H9" }],
    ["path", { d: "M21 19H7" }],
  ],
);

export const ArrowDownToLine = /* @__PURE__ */ icon(
  "lucide lucide-arrow-down-to-line",
  [
    ["path", { d: "M12 17V3" }],
    ["path", { d: "m6 11 6 6 6-6" }],
    ["path", { d: "M19 21H5" }],
  ],
);

export const ArrowLeftToLine = /* @__PURE__ */ icon(
  "lucide lucide-arrow-left-to-line",
  [
    ["path", { d: "M3 19V5" }],
    ["path", { d: "m13 6-6 6 6 6" }],
    ["path", { d: "M7 12h14" }],
  ],
);

export const ArrowRightToLine = /* @__PURE__ */ icon(
  "lucide lucide-arrow-right-to-line",
  [
    ["path", { d: "M17 12H3" }],
    ["path", { d: "m11 18 6-6-6-6" }],
    ["path", { d: "M21 5v14" }],
  ],
);

export const ArrowUpToLine = /* @__PURE__ */ icon(
  "lucide lucide-arrow-up-to-line",
  [
    ["path", { d: "M5 3h14" }],
    ["path", { d: "m18 13-6-6-6 6" }],
    ["path", { d: "M12 7v14" }],
  ],
);

export const ALargeSmallIcon = /* @__PURE__ */ icon(
  "lucide lucide-a-large-small",
  [
    ["path", { d: "m15 16 2.536-7.328a1.02 1.02 1 0 1 1.928 0L22 16" }],
    ["path", { d: "M15.697 14h5.606" }],
    ["path", { d: "m2 16 4.039-9.69a.5.5 0 0 1 .923 0L11 16" }],
    ["path", { d: "M3.304 13h6.392" }],
  ],
);

export const BaselineIcon = /* @__PURE__ */ icon("lucide lucide-baseline", [
  ["path", { d: "M4 20h16" }],
  ["path", { d: "m6 16 6-12 6 12" }],
  ["path", { d: "M8 12h8" }],
]);

export const BoldIcon = /* @__PURE__ */ icon(
  "lucide lucide-letter-b lucide-bold",
  [
    [
      "path",
      {
        d: "M6 12h9a4 4 0 0 1 0 8H7a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h7a4 4 0 0 1 0 8",
      },
    ],
  ],
);

export const CheckIcon = /* @__PURE__ */ icon("lucide lucide-check", [
  ["path", { d: "M20 6 9 17l-5-5" }],
]);

export const ChevronDownIcon = /* @__PURE__ */ icon(
  "lucide lucide-chevron-down",
  [["path", { d: "m6 9 6 6 6-6" }]],
);

export const ChevronLeftIcon = /* @__PURE__ */ icon(
  "lucide lucide-chevron-left",
  [["path", { d: "m15 18-6-6 6-6" }]],
);

export const ChevronRightIcon = /* @__PURE__ */ icon(
  "lucide lucide-chevron-right",
  [["path", { d: "m9 18 6-6-6-6" }]],
);

export const ChevronUpIcon = /* @__PURE__ */ icon("lucide lucide-chevron-up", [
  ["path", { d: "m18 15-6-6-6 6" }],
]);

export const ClipboardCopyIcon = /* @__PURE__ */ icon(
  "lucide lucide-clipboard-copy",
  [
    ["path", { d: "m15 11-3 3 3 3" }],
    ["path", { d: "M16 4h2a2 2 0 0 1 2 2v4" }],
    ["path", { d: "M20 14h-8" }],
    [
      "path",
      { d: "M8 4H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2" },
    ],
    ["rect", { x: "8", y: "2", width: "8", height: "4", rx: "1" }],
  ],
);

export const ClipboardPaste = /* @__PURE__ */ icon(
  "lucide lucide-clipboard-paste",
  [
    ["path", { d: "M12 14h8" }],
    ["path", { d: "M16 4h2a2 2 0 0 1 2 2v2.37" }],
    ["path", { d: "m17 17 3-3-3-3" }],
    [
      "path",
      { d: "M8 4H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-.37" },
    ],
    ["rect", { x: "8", y: "2", width: "8", height: "4", rx: "1" }],
  ],
);

export const Copy = /* @__PURE__ */ icon("lucide lucide-copy", [
  ["rect", { width: "14", height: "14", x: "8", y: "8", rx: "2", ry: "2" }],
  ["path", { d: "M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2" }],
]);

export const EyeIcon = /* @__PURE__ */ icon("lucide lucide-eye", [
  [
    "path",
    {
      d: "M2.062 12.348a1 1 0 0 1 0-.696 10.75 10.75 0 0 1 19.876 0 1 1 0 0 1 0 .696 10.75 10.75 0 0 1-19.876 0",
    },
  ],
  ["circle", { cx: "12", cy: "12", r: "3" }],
]);

export const FileIcon = /* @__PURE__ */ icon("lucide lucide-file", [
  [
    "path",
    {
      d: "M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z",
    },
  ],
  ["path", { d: "M14 2v5a1 1 0 0 0 1 1h5" }],
]);

export const FileDiffIcon = /* @__PURE__ */ icon("lucide lucide-file-diff", [
  [
    "path",
    {
      d: "M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z",
    },
  ],
  ["path", { d: "M9 10h6" }],
  ["path", { d: "M12 13V7" }],
  ["path", { d: "M9 17h6" }],
]);

export const FileWarningIcon = /* @__PURE__ */ icon(
  "lucide lucide-file-exclamation-point lucide-file-warning",
  [
    [
      "path",
      {
        d: "M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z",
      },
    ],
    ["path", { d: "M12 9v4" }],
    ["path", { d: "M12 17h.01" }],
  ],
);

export const GlobeIcon = /* @__PURE__ */ icon("lucide lucide-globe", [
  ["circle", { cx: "12", cy: "12", r: "10" }],
  ["path", { d: "M12 2a14.5 14.5 0 0 0 0 20 14.5 14.5 0 0 0 0-20" }],
  ["path", { d: "M2 12h20" }],
]);

export const Grid3x3 = /* @__PURE__ */ icon(
  "lucide lucide-grid-3x3 lucide-grid lucide-grid-3-x-3",
  [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M3 9h18" }],
    ["path", { d: "M3 15h18" }],
    ["path", { d: "M9 3v18" }],
    ["path", { d: "M15 3v18" }],
  ],
);

export const HighlighterIcon = /* @__PURE__ */ icon(
  "lucide lucide-highlighter",
  [
    ["path", { d: "m9 11-6 6v3h9l3-3" }],
    [
      "path",
      {
        d: "m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4",
      },
    ],
  ],
);

export const ImageIcon = /* @__PURE__ */ icon("lucide lucide-image", [
  ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2", ry: "2" }],
  ["circle", { cx: "9", cy: "9", r: "2" }],
  ["path", { d: "m21 15-3.086-3.086a2 2 0 0 0-2.828 0L6 21" }],
]);

export const IndentDecreaseIcon = /* @__PURE__ */ icon(
  "lucide lucide-list-indent-decrease lucide-outdent lucide-indent-decrease",
  [
    ["path", { d: "M21 5H11" }],
    ["path", { d: "M21 12H11" }],
    ["path", { d: "M21 19H11" }],
    ["path", { d: "m7 8-4 4 4 4" }],
  ],
);

export const IndentIncreaseIcon = /* @__PURE__ */ icon(
  "lucide lucide-list-indent-increase lucide-indent lucide-indent-increase",
  [
    ["path", { d: "M21 5H11" }],
    ["path", { d: "M21 12H11" }],
    ["path", { d: "M21 19H11" }],
    ["path", { d: "m3 8 4 4-4 4" }],
  ],
);

export const InfoIcon = /* @__PURE__ */ icon("lucide lucide-info", [
  ["circle", { cx: "12", cy: "12", r: "10" }],
  ["path", { d: "M12 16v-4" }],
  ["path", { d: "M12 8h.01" }],
]);

export const ItalicIcon = /* @__PURE__ */ icon("lucide lucide-italic", [
  ["line", { x1: "19", x2: "10", y1: "4", y2: "4" }],
  ["line", { x1: "14", x2: "5", y1: "20", y2: "20" }],
  ["line", { x1: "15", x2: "9", y1: "4", y2: "20" }],
]);

export const LinkIcon = /* @__PURE__ */ icon("lucide lucide-link", [
  [
    "path",
    { d: "m11 6 1.5-1.5a5 5 0 0 1 8.415 3.51A5 5 0 0 1 19.5 11.5L18 13" },
  ],
  [
    "path",
    { d: "m13 18-1.5 1.5a5 5 0 0 1-8.415-3.51A5 5 0 0 1 4.5 12.5L6 11" },
  ],
  ["path", { d: "m9 15 6-6" }],
]);

export const ListIcon = /* @__PURE__ */ icon("lucide lucide-list", [
  ["path", { d: "M3 5h.01" }],
  ["path", { d: "M3 12h.01" }],
  ["path", { d: "M3 19h.01" }],
  ["path", { d: "M8 5h13" }],
  ["path", { d: "M8 12h13" }],
  ["path", { d: "M8 19h13" }],
]);

export const ListOrderedIcon = /* @__PURE__ */ icon(
  "lucide lucide-list-ordered",
  [
    ["path", { d: "M11 5h10" }],
    ["path", { d: "M11 12h10" }],
    ["path", { d: "M11 19h10" }],
    ["path", { d: "M4 4h1v5" }],
    ["path", { d: "M4 9h2" }],
    ["path", { d: "M6.5 20H3.4c0-1 2.6-1.925 2.6-3.5a1.5 1.5 0 0 0-2.6-1.02" }],
  ],
);

export const ListTreeIcon = /* @__PURE__ */ icon("lucide lucide-list-tree", [
  ["path", { d: "M8 5h13" }],
  ["path", { d: "M13 12h8" }],
  ["path", { d: "M13 19h8" }],
  ["path", { d: "M3 10a2 2 0 0 0 2 2h3" }],
  ["path", { d: "M3 5v12a2 2 0 0 0 2 2h3" }],
]);

export const MessageSquarePlusIcon = /* @__PURE__ */ icon(
  "lucide lucide-message-square-plus",
  [
    [
      "path",
      {
        d: "M22 17a2 2 0 0 1-2 2H6.828a2 2 0 0 0-1.414.586l-2.202 2.202A.71.71 0 0 1 2 21.286V5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2z",
      },
    ],
    ["path", { d: "M12 8v6" }],
    ["path", { d: "M9 11h6" }],
  ],
);

export const MessageSquareTextIcon = /* @__PURE__ */ icon(
  "lucide lucide-message-square-text",
  [
    [
      "path",
      {
        d: "M22 17a2 2 0 0 1-2 2H6.828a2 2 0 0 0-1.414.586l-2.202 2.202A.71.71 0 0 1 2 21.286V5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2z",
      },
    ],
    ["path", { d: "M7 11h10" }],
    ["path", { d: "M7 15h6" }],
    ["path", { d: "M7 7h8" }],
  ],
);

export const MinusIcon = /* @__PURE__ */ icon("lucide lucide-minus", [
  ["path", { d: "M5 12h14" }],
]);

export const MoreHorizontalIcon = /* @__PURE__ */ icon(
  "lucide lucide-ellipsis lucide-more-horizontal",
  [
    ["circle", { cx: "12", cy: "12", r: "1" }],
    ["circle", { cx: "19", cy: "12", r: "1" }],
    ["circle", { cx: "5", cy: "12", r: "1" }],
  ],
);

export const MoreVerticalIcon = /* @__PURE__ */ icon(
  "lucide lucide-ellipsis-vertical lucide-more-vertical",
  [
    ["circle", { cx: "12", cy: "12", r: "1" }],
    ["circle", { cx: "12", cy: "5", r: "1" }],
    ["circle", { cx: "12", cy: "19", r: "1" }],
  ],
);

export const OmegaIcon = /* @__PURE__ */ icon("lucide lucide-omega", [
  [
    "path",
    {
      d: "M3 20h4.5a.5.5 0 0 0 .5-.5v-.282a.52.52 0 0 0-.247-.437 8 8 0 1 1 8.494-.001.52.52 0 0 0-.247.438v.282a.5.5 0 0 0 .5.5H21",
    },
  ],
]);

export const PaintbrushIcon = /* @__PURE__ */ icon("lucide lucide-paintbrush", [
  ["path", { d: "m14.622 17.897-10.68-2.913" }],
  [
    "path",
    {
      d: "M18.376 2.622a1 1 0 1 1 3.002 3.002L17.36 9.643a.5.5 0 0 0 0 .707l.944.944a2.41 2.41 0 0 1 0 3.408l-.944.944a.5.5 0 0 1-.707 0L8.354 7.348a.5.5 0 0 1 0-.707l.944-.944a2.41 2.41 0 0 1 3.408 0l.944.944a.5.5 0 0 0 .707 0z",
    },
  ],
  [
    "path",
    {
      d: "M9 8c-1.804 2.71-3.97 3.46-6.583 3.948a.507.507 0 0 0-.302.819l7.32 8.883a1 1 0 0 0 1.185.204C12.735 20.405 16 16.792 16 15",
    },
  ],
]);

export const PanelLeftOpenIcon = /* @__PURE__ */ icon(
  "lucide lucide-panel-left-open lucide-sidebar-open",
  [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M9 3v18" }],
    ["path", { d: "m14 9 3 3-3 3" }],
  ],
);

export const PenLineIcon = /* @__PURE__ */ icon(
  "lucide lucide-pen-line lucide-edit-3",
  [
    ["path", { d: "M13 21h8" }],
    [
      "path",
      {
        d: "M21.174 6.812a1 1 0 0 0-3.986-3.987L3.842 16.174a2 2 0 0 0-.5.83l-1.321 4.352a.5.5 0 0 0 .623.622l4.353-1.32a2 2 0 0 0 .83-.497z",
      },
    ],
  ],
);

export const PencilIcon = /* @__PURE__ */ icon("lucide lucide-pencil", [
  [
    "path",
    {
      d: "M21.174 6.812a1 1 0 0 0-3.986-3.987L3.842 16.174a2 2 0 0 0-.5.83l-1.321 4.352a.5.5 0 0 0 .623.622l4.353-1.32a2 2 0 0 0 .83-.497z",
    },
  ],
  ["path", { d: "m15 5 4 4" }],
]);

export const PilcrowIcon = /* @__PURE__ */ icon("lucide lucide-pilcrow", [
  ["path", { d: "M13 4v16" }],
  ["path", { d: "M17 4v16" }],
  ["path", { d: "M19 4H9.5a4.5 4.5 0 0 0 0 9H13" }],
]);

export const PlusIcon = /* @__PURE__ */ icon("lucide lucide-plus", [
  ["path", { d: "M5 12h14" }],
  ["path", { d: "M12 5v14" }],
]);

export const Redo2Icon = /* @__PURE__ */ icon("lucide lucide-redo-2", [
  ["path", { d: "m15 14 5-5-5-5" }],
  ["path", { d: "M20 9H9.5A5.5 5.5 0 0 0 4 14.5 5.5 5.5 0 0 0 9.5 20H13" }],
]);

export const RulerIcon = /* @__PURE__ */ icon("lucide lucide-ruler", [
  [
    "path",
    {
      d: "M21.3 15.3a2.4 2.4 0 0 1 0 3.4l-2.6 2.6a2.4 2.4 0 0 1-3.4 0L2.7 8.7a2.41 2.41 0 0 1 0-3.4l2.6-2.6a2.41 2.41 0 0 1 3.4 0Z",
    },
  ],
  ["path", { d: "m14.5 12.5 2-2" }],
  ["path", { d: "m11.5 9.5 2-2" }],
  ["path", { d: "m8.5 6.5 2-2" }],
  ["path", { d: "m17.5 15.5 2-2" }],
]);

export const Scissors = /* @__PURE__ */ icon("lucide lucide-scissors", [
  ["circle", { cx: "6", cy: "6", r: "3" }],
  ["path", { d: "M8.12 8.12 12 12" }],
  ["path", { d: "M20 4 8.12 15.88" }],
  ["circle", { cx: "6", cy: "18", r: "3" }],
  ["path", { d: "M14.8 14.8 20 20" }],
]);

export const SearchIcon = /* @__PURE__ */ icon("lucide lucide-search", [
  ["path", { d: "m21 21-4.34-4.34" }],
  ["circle", { cx: "11", cy: "11", r: "8" }],
]);

export const SeparatorHorizontalIcon = /* @__PURE__ */ icon(
  "lucide lucide-separator-horizontal",
  [
    ["path", { d: "m16 16-4 4-4-4" }],
    ["path", { d: "M3 12h18" }],
    ["path", { d: "m8 8 4-4 4 4" }],
  ],
);

export const SquareDashed = /* @__PURE__ */ icon(
  "lucide lucide-square-dashed lucide-box-select",
  [
    ["path", { d: "M5 3a2 2 0 0 0-2 2" }],
    ["path", { d: "M19 3a2 2 0 0 1 2 2" }],
    ["path", { d: "M21 19a2 2 0 0 1-2 2" }],
    ["path", { d: "M5 21a2 2 0 0 1-2-2" }],
    ["path", { d: "M9 3h1" }],
    ["path", { d: "M9 21h1" }],
    ["path", { d: "M14 3h1" }],
    ["path", { d: "M14 21h1" }],
    ["path", { d: "M3 9v1" }],
    ["path", { d: "M21 9v1" }],
    ["path", { d: "M3 14v1" }],
    ["path", { d: "M21 14v1" }],
  ],
);

export const SquarePenIcon = /* @__PURE__ */ icon(
  "lucide lucide-square-pen lucide-pen-box lucide-edit lucide-pen-square",
  [
    [
      "path",
      { d: "M12 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7" },
    ],
    [
      "path",
      {
        d: "M18.375 2.625a1 1 0 0 1 3 3l-9.013 9.014a2 2 0 0 1-.853.505l-2.873.84a.5.5 0 0 1-.62-.62l.84-2.873a2 2 0 0 1 .506-.852z",
      },
    ],
  ],
);

export const StickyNoteIcon = /* @__PURE__ */ icon(
  "lucide lucide-sticky-note",
  [
    [
      "path",
      {
        d: "M21 9a2.4 2.4 0 0 0-.706-1.706l-3.588-3.588A2.4 2.4 0 0 0 15 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2z",
      },
    ],
    ["path", { d: "M15 3v5a1 1 0 0 0 1 1h5" }],
  ],
);

export const TableIcon = /* @__PURE__ */ icon("lucide lucide-table", [
  ["path", { d: "M12 3v18" }],
  ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
  ["path", { d: "M3 9h18" }],
  ["path", { d: "M3 15h18" }],
]);

export const TableOfContentsIcon = /* @__PURE__ */ icon(
  "lucide lucide-table-of-contents",
  [
    ["path", { d: "M16 5H3" }],
    ["path", { d: "M16 12H3" }],
    ["path", { d: "M16 19H3" }],
    ["path", { d: "M21 5h.01" }],
    ["path", { d: "M21 12h.01" }],
    ["path", { d: "M21 19h.01" }],
  ],
);

export const TextSelect = /* @__PURE__ */ icon(
  "lucide lucide-square-dashed-text lucide-text-selection lucide-text-select",
  [
    ["path", { d: "M14 21h1" }],
    ["path", { d: "M14 3h1" }],
    ["path", { d: "M19 3a2 2 0 0 1 2 2" }],
    ["path", { d: "M21 14v1" }],
    ["path", { d: "M21 19a2 2 0 0 1-2 2" }],
    ["path", { d: "M21 9v1" }],
    ["path", { d: "M3 14v1" }],
    ["path", { d: "M3 9v1" }],
    ["path", { d: "M5 21a2 2 0 0 1-2-2" }],
    ["path", { d: "M5 3a2 2 0 0 0-2 2" }],
    ["path", { d: "M7 12h10" }],
    ["path", { d: "M7 16h6" }],
    ["path", { d: "M7 8h8" }],
    ["path", { d: "M9 21h1" }],
    ["path", { d: "M9 3h1" }],
  ],
);

export const Trash2 = /* @__PURE__ */ icon(
  "lucide lucide-trash lucide-trash-2",
  [
    ["path", { d: "M10 11v6" }],
    ["path", { d: "M14 11v6" }],
    ["path", { d: "M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6" }],
    ["path", { d: "M3 6h18" }],
    ["path", { d: "M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2" }],
  ],
);

export const TypeIcon = /* @__PURE__ */ icon("lucide lucide-type", [
  ["path", { d: "M12 4v16" }],
  ["path", { d: "M4 7V5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v2" }],
  ["path", { d: "M9 20h6" }],
]);

export const UnderlineIcon = /* @__PURE__ */ icon("lucide lucide-underline", [
  ["path", { d: "M6 4v6a6 6 0 0 0 12 0V4" }],
  ["line", { x1: "4", x2: "20", y1: "20", y2: "20" }],
]);

export const Undo2Icon = /* @__PURE__ */ icon("lucide lucide-undo-2", [
  ["path", { d: "M9 14 4 9l5-5" }],
  ["path", { d: "M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5 5.5 5.5 0 0 1-5.5 5.5H11" }],
]);

export const UnlinkIcon = /* @__PURE__ */ icon(
  "lucide lucide-link-broken lucide-unlink",
  [
    [
      "path",
      { d: "m11 6 1.5-1.5a5 5 0 0 1 8.415 3.51A5 5 0 0 1 19.5 11.5L18 13" },
    ],
    [
      "path",
      { d: "m13 18-1.5 1.5a5 5 0 0 1-8.415-3.51A5 5 0 0 1 4.5 12.5L6 11" },
    ],
    ["path", { d: "M17 20v2" }],
    ["path", { d: "M2 7h2" }],
    ["path", { d: "M20 17h2" }],
    ["path", { d: "M7 2v2" }],
  ],
);

export const XIcon = /* @__PURE__ */ icon("lucide lucide-x", [
  ["path", { d: "M18 6 6 18" }],
  ["path", { d: "m6 6 12 12" }],
]);

export const ZoomInIcon = /* @__PURE__ */ icon("lucide lucide-zoom-in", [
  ["circle", { cx: "11", cy: "11", r: "8" }],
  ["line", { x1: "21", x2: "16.65", y1: "21", y2: "16.65" }],
  ["line", { x1: "11", x2: "11", y1: "8", y2: "14" }],
  ["line", { x1: "8", x2: "14", y1: "11", y2: "11" }],
]);

/**
 * Image Extension — inline/floating image node
 */

import { imageLuminanceFilter } from "../../../utils/imageLuminance";
import { sanitizeImageSrc } from "../../../utils/sanitizeImageSrc";
import { expectImageAttrs } from "../../attrs";
import {
  pictureNamesDomAttrs,
  pictureNamesFromDom,
} from "../../imagePictureNames";
import type { ImageAttrs } from "../../schema/nodes";
import { createNodeExtension } from "../create";
import type { NodeExtension } from "../types";

/**
 * A source the DOM must not load (anything `sanitizeImageSrc` rejects, such
 * as a linked `https:` image) is kept under this attribute instead of `src`,
 * so the node still round-trips through the clipboard without a request.
 */
const UNLOADED_SRC_ATTRIBUTE = "data-folio-src";

export const ImageExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => NodeExtension = createNodeExtension({
  name: "image",
  schemaNodeName: "image",
  nodeSpec: {
    inline: true,
    group: "inline",
    marks: "_",
    draggable: true,
    attrs: {
      src: {},
      preview: { default: null },
      docPrName: { default: null },
      pictureNames: { default: null },
      alt: { default: null },
      title: { default: null },
      width: { default: null },
      height: { default: null },
      rId: { default: null },
      wrapType: { default: "inline" },
      displayMode: { default: "inline" },
      cssFloat: { default: null },
      transform: { default: null },
      // The authored `a:xfrm`, tri-state: `null` is "the drawing states
      // none", which the CSS string above cannot tell from `rot="0"`.
      docxRotation: { default: null },
      docxFlipH: { default: null },
      docxFlipV: { default: null },
      opacity: { default: null },
      brightness: { default: null },
      contrast: { default: null },
      distTop: { default: null },
      distBottom: { default: null },
      distLeft: { default: null },
      distRight: { default: null },
      cropTop: { default: null },
      cropRight: { default: null },
      cropBottom: { default: null },
      cropLeft: { default: null },
      paddingTop: { default: null },
      paddingRight: { default: null },
      paddingBottom: { default: null },
      paddingLeft: { default: null },
      position: { default: null },
      anchor: { default: null },
      wrapDistanceSlots: { default: null },
      wrapEffectExtentSlots: { default: null },
      wrapPolygon: { default: null },
      decorative: { default: null },
      hidden: { default: null },
      docPrExtensions: { default: null },
      frameLocks: { default: null },
      borderWidth: { default: null },
      _docxAuthoredEmu: { default: null },
      borderColor: { default: null },
      borderStyle: { default: null },
      wrapText: { default: null },
      hlinkHref: { default: null },
      hlinkRId: { default: null },
      hlinkClickSource: { default: null },
      hlinkHoverXml: { default: null },
      docPrId: { default: null },
      _docxRawXml: { default: null },
      _docxRawXmlMode: { default: null },
      _docxRawImageFingerprint: { default: null },
      _docxLiftedTextBoxes: { default: null },
      _docxObjectPreview: { default: null },
      _docxRunFormatting: { default: null },
    },
    parseDOM: [
      {
        tag: `img[src], img[${UNLOADED_SRC_ATTRIBUTE}]`,
        getAttrs(dom): ImageAttrs {
          const element = dom as HTMLImageElement;
          const src =
            element.getAttribute("src") ||
            element.getAttribute(UNLOADED_SRC_ATTRIBUTE) ||
            "";
          const pictureNames = pictureNamesFromDom(element);
          const alt = element.getAttribute("alt");
          const title = element.getAttribute("title");
          const cssFloat = element.dataset["cssFloat"] as
            NonNullable<ImageAttrs["cssFloat"]> | undefined;
          const borderWidthRaw = element.dataset["borderWidth"];
          const opacityRaw = element.dataset["opacity"];
          const opacityParsed =
            opacityRaw === undefined ? Number.NaN : Number(opacityRaw);
          const brightnessRaw = element.dataset["brightness"];
          const brightness =
            brightnessRaw === undefined ? Number.NaN : Number(brightnessRaw);
          const contrastRaw = element.dataset["contrast"];
          const contrast =
            contrastRaw === undefined ? Number.NaN : Number(contrastRaw);
          return {
            src,
            ...(element.dataset["docPrName"] === undefined
              ? {}
              : { docPrName: element.dataset["docPrName"] }),
            ...(Object.keys(pictureNames).length > 0 ? { pictureNames } : {}),
            ...(alt ? { alt } : {}),
            ...(title ? { title } : {}),
            ...(element.width ? { width: element.width } : {}),
            ...(element.height ? { height: element.height } : {}),
            ...(element.dataset["rid"] ? { rId: element.dataset["rid"] } : {}),
            wrapType:
              (element.dataset["wrapType"] as ImageAttrs["wrapType"]) ||
              "inline",
            displayMode:
              (element.dataset["displayMode"] as ImageAttrs["displayMode"]) ||
              "inline",
            ...(cssFloat ? { cssFloat } : {}),
            ...(element.dataset["transform"]
              ? { transform: element.dataset["transform"] }
              : {}),
            ...(Number.isFinite(opacityParsed)
              ? { opacity: opacityParsed }
              : {}),
            ...(Number.isFinite(brightness) ? { brightness } : {}),
            ...(Number.isFinite(contrast) ? { contrast } : {}),
            ...(borderWidthRaw ? { borderWidth: Number(borderWidthRaw) } : {}),
            ...(element.dataset["borderColor"]
              ? { borderColor: element.dataset["borderColor"] }
              : {}),
            ...(element.dataset["borderStyle"]
              ? { borderStyle: element.dataset["borderStyle"] }
              : {}),
          };
        },
      },
    ],
    toDOM(node) {
      const attrs = expectImageAttrs(node);
      const loadable = sanitizeImageSrc(attrs.src);
      const domAttrs: Record<string, string> = {
        ...(loadable === undefined
          ? { [UNLOADED_SRC_ATTRIBUTE]: attrs.src }
          : { src: loadable }),
        class: "docx-image",
        ...pictureNamesDomAttrs(attrs.pictureNames),
      };

      if (attrs.docPrName != null)
        domAttrs["data-doc-pr-name"] = attrs.docPrName;
      if (attrs.alt) {
        domAttrs["alt"] = attrs.alt;
      }
      if (attrs.title) {
        domAttrs["title"] = attrs.title;
      }
      if (attrs.rId) {
        domAttrs["data-rid"] = attrs.rId;
      }
      if (attrs.wrapType) {
        domAttrs["data-wrap-type"] = attrs.wrapType;
      }
      if (attrs.displayMode) {
        domAttrs["data-display-mode"] = attrs.displayMode;
      }
      if (attrs.cssFloat) {
        domAttrs["data-css-float"] = attrs.cssFloat;
      }
      if (attrs.transform) {
        domAttrs["data-transform"] = attrs.transform;
      }
      // eigenpal #424 (opacity render pipeline). Use `!= null` so a PM
      // schema default of `null` is treated like undefined and not
      // serialized as the string "null".
      if (attrs.opacity != null) {
        domAttrs["data-opacity"] = String(attrs.opacity);
      }
      if (attrs.brightness != null) {
        domAttrs["data-brightness"] = String(attrs.brightness);
      }
      if (attrs.contrast != null) {
        domAttrs["data-contrast"] = String(attrs.contrast);
      }
      if (attrs.borderWidth) {
        domAttrs["data-border-width"] = String(attrs.borderWidth);
      }
      if (attrs.borderColor) {
        domAttrs["data-border-color"] = attrs.borderColor;
      }
      if (attrs.borderStyle) {
        domAttrs["data-border-style"] = attrs.borderStyle;
      }

      const styles: string[] = [];

      if (attrs.width) {
        domAttrs["width"] = String(attrs.width);
        styles.push(`width: ${attrs.width}px`);
      }
      if (attrs.height) {
        domAttrs["height"] = String(attrs.height);
        styles.push(`height: ${attrs.height}px`);
      }

      styles.push("max-width: 100%");

      if (attrs.width && attrs.height) {
        styles.push("object-fit: contain");
      } else {
        styles.push("height: auto");
      }

      if (
        attrs.displayMode === "float" &&
        attrs.cssFloat &&
        attrs.cssFloat !== "none"
      ) {
        styles.push(`float: ${attrs.cssFloat}`);
        domAttrs["class"] +=
          ` docx-image-float docx-image-float-${attrs.cssFloat}`;

        const marginTop = attrs.distTop ?? 0;
        const marginBottom = attrs.distBottom ?? 0;
        const marginLeft = attrs.distLeft ?? 0;
        const marginRight = attrs.distRight ?? 0;

        if (attrs.cssFloat === "left") {
          styles.push(
            `margin: ${marginTop}px ${marginRight || 12}px ${marginBottom}px ${marginLeft}px`,
          );
        } else {
          styles.push(
            `margin: ${marginTop}px ${marginRight}px ${marginBottom}px ${marginLeft || 12}px`,
          );
        }
      } else if (attrs.displayMode === "block") {
        styles.push("display: block");
        styles.push("margin-left: auto");
        styles.push("margin-right: auto");
        domAttrs["class"] += " docx-image-block";

        const marginTop = attrs.distTop ?? 0;
        const marginBottom = attrs.distBottom ?? 0;
        if (marginTop > 0) {
          styles.push(`margin-top: ${marginTop}px`);
        }
        if (marginBottom > 0) {
          styles.push(`margin-bottom: ${marginBottom}px`);
        }
      }

      if (attrs.transform) {
        styles.push(`transform: ${attrs.transform}`);
      }

      // eigenpal #424 (opacity render pipeline). `!= null` so a PM null
      // default doesn't paint as `opacity: 0`.
      if (attrs.opacity != null && attrs.opacity < 1) {
        styles.push(`opacity: ${Math.max(0, attrs.opacity)}`);
      }

      const luminanceFilter = imageLuminanceFilter(attrs);
      if (luminanceFilter !== undefined) {
        styles.push(`filter: ${luminanceFilter}`);
      }

      if (attrs.borderWidth && attrs.borderWidth > 0) {
        const bStyle = attrs.borderStyle || "solid";
        const bColor = attrs.borderColor || "#000000";
        styles.push(`border: ${attrs.borderWidth}px ${bStyle} ${bColor}`);
      }

      domAttrs["style"] = styles.join("; ");

      return ["img", domAttrs];
    },
  },
});

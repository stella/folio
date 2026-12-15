/**
 * Rotated block-layout image footprints.
 */

import type { ImageRun } from "../types";

// Local copies of the painter's rotation helpers (eigenpal #424). Kept in
// sync with `renderParagraph.parseRotationDegrees` /
// `rotatedBoundingBox`; will dedupe once PR #518 + PR #521 land.
function parseRotationDegrees(transform: string | undefined): number {
  if (!transform) {
    return 0;
  }
  const match = /rotate\(\s*(?<degrees>[-\d.]+)\s*deg\s*\)/u.exec(transform);
  if (!match) {
    return 0;
  }
  const raw = Number.parseFloat(match.groups!["degrees"]!);
  if (!Number.isFinite(raw)) {
    return 0;
  }
  return ((raw % 360) + 360) % 360;
}

export function rotatedBlockImageHeight(run: ImageRun): number {
  const deg = parseRotationDegrees(run.transform);
  if (deg === 0 || deg === 180) {
    return run.height;
  }
  if (deg === 90 || deg === 270) {
    return run.width;
  }
  const rad = (deg * Math.PI) / 180;
  const sinA = Math.abs(Math.sin(rad));
  const cosA = Math.abs(Math.cos(rad));
  return run.width * sinA + run.height * cosA;
}

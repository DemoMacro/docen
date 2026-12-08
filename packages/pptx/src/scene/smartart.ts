import { projectSmartArt, type SmartArtData, type ThemeColors } from "@docen/core/geometry";
import type { LayoutDrawingMember } from "@docen/layout";
import type { UniversalMeasure } from "@office-open/core";
import type { FormatSchemeOptions } from "@office-open/core/theme";

import { emuOf, type Xform } from "./geometry";

export interface SmartArtProjectionOptions extends SmartArtData {
  x?: number | UniversalMeasure;
  y?: number | UniversalMeasure;
  width?: number | UniversalMeasure;
  height?: number | UniversalMeasure;
}

export function smartArtMember(
  smartArt: SmartArtProjectionOptions,
  transform: Xform,
  childPath: readonly number[] | undefined,
  themeColors?: ThemeColors,
  formatScheme?: FormatSchemeOptions,
): Extract<LayoutDrawingMember, { kind: "smartArt" }> {
  return projectSmartArt(
    smartArt,
    {
      x: transform.sx * emuOf(smartArt.x) + transform.dx,
      y: transform.sy * emuOf(smartArt.y) + transform.dy,
      width: transform.sx * emuOf(smartArt.width),
      height: transform.sy * emuOf(smartArt.height),
      ...(childPath ? { childPath } : {}),
    },
    themeColors,
    transform,
    formatScheme,
  );
}

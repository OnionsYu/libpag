import type { Layer } from "ag-psd";
export const blendModes: Record<string, string> = {
  multiply: "multiply",
  screen: "screen",
  darken: "darken",
  lighten: "lighten",
  overlay: "overlay",
  hardLight: "hard-light",
  softLight: "soft-light",
  difference: "difference",
  exclusion: "exclusion",
  colorBurn: "color-burn",
  colorDodge: "color-dodge",
  saturation: "saturation",
  color: "color",
  luminosity: "luminosity",
};
export function hasBlendRanges(layer: Layer | undefined): boolean {
  const r = layer?.blendingRanges;
  if (!r) return false;
  return [
    r.compositeGrayBlendSource,
    r.compositeGraphBlendDestinationRange,
    ...r.ranges.flatMap((c) => [c.sourceRange, c.destRange]),
  ].some((s) => s?.some((v, i) => v !== (i < 2 ? 0 : 255)));
}

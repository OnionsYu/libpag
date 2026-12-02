import { Descriptor, number, rgb } from "./descriptors";
import { Bounds, Paint, PathContent } from "./model";
import { readPaint, PaintResources } from "./shape";
export function activeEffects(fx: Descriptor): Descriptor[] {
  return Object.values(fx)
    .flatMap((v) => (Array.isArray(v) ? v : [v]))
    .filter((v) => v?.enabled === true);
}
export function overlayDescriptor(fx: Descriptor): Descriptor {
  return {
    ...fx,
    _obj: "gradientLayer",
    gradientsInterpolationMethod: fx.gradientsInterpolationMethod || fx["$gs99"],
  };
}
export function shapeEffects(
  content: PathContent,
  fx: Descriptor,
  box: Bounds,
  aligned: Bounds,
  extent: Bounds,
  resources: PaintResources,
  fillOpacity: number,
  globalAngle: number,
): PathContent | undefined {
  // Geometry with its own translucent paint/stroke supplies a different Photoshop style matte.
  if (content.stroke || typeof content.fill !== "string" || !content.fill.startsWith("#")) return;
  const effects: NonNullable<PathContent["effects"]> = { fillOpacity, overlays: [], shadows: [] };
  const scale = number(fx.scale ?? 100) / 100;
  for (const item of activeEffects(fx)) {
    const type = item._obj,
      mode = item.mode?._value ?? "normal",
      alpha = number(item.opacity ?? 100) / 100;
    if (type === "solidFill" || type === "gradientFill") {
      const color: Paint | undefined =
        type === "solidFill"
          ? rgb(item.color)
          : readPaint(overlayDescriptor(item), box, aligned, extent, resources);
      if (!color || mode !== "normal") return;
      effects.overlays.push({ color, alpha });
    } else if (type === "frameFX") {
      const align = (
        { outsetFrame: "outside", insetFrame: "inside", centeredFrame: "center" } as const
      )[item.style?._value as "outsetFrame"];
      const color = rgb(item.color),
        width = number(item.size) * scale;
      if (
        !color ||
        !align ||
        item.paintType?._value !== "solidColor" ||
        mode !== "normal" ||
        !(width > 0) ||
        effects.frame
      )
        return;
      effects.frame = {
        align,
        width,
        color,
        alpha,
        cap: "round",
        join: "round",
        miter: 4,
        offset: 0,
        dashes: [],
      };
    } else if (type === "dropShadow" || type === "innerShadow") {
      if (
        !["normal", "multiply"].includes(mode) ||
        number(item.noise ?? 0) !== 0 ||
        number(item.chokeMatte ?? 0) !== 0 ||
        item.transferSpec?.curve?.length
      )
        return;
      const color = rgb(item.color);
      if (!color) return;
      const angle =
          ((item.useGlobalAngle ? globalAngle : number(item.localLightingAngle ?? 120)) * Math.PI) /
          180,
        distance = number(item.distance ?? 0) * scale;
      effects.shadows.push({
        inner: type === "innerShadow",
        color,
        alpha,
        blend: mode,
        dx: Math.round(-Math.cos(angle) * distance),
        dy: Math.round(Math.sin(angle) * distance),
        sigma: (number(item.blur ?? 0) * scale) / 2,
        knockout: item.layerConceals !== false,
      });
    } else return;
  }
  return { ...content, effects };
}

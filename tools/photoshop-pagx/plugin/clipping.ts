import type { Layer } from "ag-psd";
import type { Addon } from "./host";
import type { PsLayer } from "../core/ps-layers/model";
declare function require(name: string): any;
export function readClipBase(base: PsLayer, source: Layer, addon: Addon): PsLayer["clipBase"] {
  if (
    base.effects ||
    base.masks?.length ||
    (base.content.kind === "path" && base.content.effects) ||
    base.userMask ||
    base.fillOpacity !== 1 ||
    base.backdropDependent
  )
    return;
  const b = base.bounds;
  if (base.content.kind === "path" && !base.content.stroke) {
    const shape = base.content;
    if (
      (typeof shape.fill === "string" && shape.fill !== "none") ||
      (typeof shape.fill !== "string" &&
        shape.fill.kind !== "pattern" &&
        shape.fill.stops.every((s) => s.alpha === 1))
    ) {
      const bounds = { left: 0, top: 0, right: b.right - b.left, bottom: b.bottom - b.top };
      return {
        mask: { geometry: shape, origin: { x: b.left, y: b.top }, density: 1, feather: 0 },
        opaque: {
          kind: "path",
          d: "",
          rule: "nonzero",
          primitive: { type: "rect", bounds },
          fill: shape.fill,
        },
      };
    }
  }
  if (base.content.kind !== "pixels" || base.vectorMask) return;
  const data = require("../vendor/ag-psd.js").getLayerImageData(source);
  if (!data || !data.width || !data.height) return;
  const bounds = {
    left: source.left!,
    top: source.top!,
    right: source.right!,
    bottom: source.bottom!,
  };
  const rgba = new Uint8Array(data.data),
    mask = new Uint8Array(rgba.length).fill(255);
  for (let i = 3; i < rgba.length; i += 4) {
    mask[i] = rgba[i];
    rgba[i] = 255;
  }
  const png = (d: Uint8Array) =>
    addon.pixelsToDataURI(d.buffer as ArrayBuffer, data.width, data.height, 4);
  return {
    opaque: { kind: "image", src: png(rgba), bounds },
    mask: { src: png(mask), bounds, background: 0, density: 1, feather: 0 },
  };
}

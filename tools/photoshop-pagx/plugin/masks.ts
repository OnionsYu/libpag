import type { Layer } from "ag-psd";
import type { Descriptor } from "../core/ps-layers/descriptors";
import { number } from "../core/ps-layers/descriptors";
import { Bounds, Content, LayerMask, nonempty } from "../core/ps-layers/model";
import { readGeometry } from "../core/ps-layers/shape";
import type { Addon } from "./host";
declare function require(name: string): any;
export function independentMasks(
  layer: Layer,
  desc: Descriptor,
  path: Descriptor | undefined,
  raw: Content,
  extent: Bounds,
  resolution: number,
  addon: Addon,
): { content: Content; masks: LayerMask[] } | undefined {
  const reader = require("../vendor/ag-psd.js"),
    masks: LayerMask[] = [];
  let content = raw;
  if (desc.hasVectorMask && desc.vectorMaskEnabled !== false && content.kind !== "path") {
    const geometry = readGeometry(
      path,
      extent,
      resolution,
      extent,
      (s) => addon.combinePaths(s),
      layer.vectorMask,
    );
    if (!geometry || !layer.vectorMask) return;
    masks.push({
      geometry,
      density: number(desc.vectorMaskDensity ?? 255) / 255,
      feather: number(desc.vectorMaskFeather ?? 0),
    });
  }
  if (desc.hasUserMask && desc.userMaskEnabled !== false) {
    const user = layer.realMask || layer.mask;
    if (!user || user.fromVectorData) return;
    const data = layer.realMask
      ? reader.getLayerRealMaskImageData(layer)
      : reader.getLayerMaskImageData(layer);
    if (!data || data.data.length !== 4 * data.width * data.height) return;
    const pixels = new Uint8Array(data.data.length).fill(255);
    for (let i = 0; i < pixels.length; i += 4) pixels[i + 3] = data.data[i];
    const left = user.left ?? 0,
      top = user.top ?? 0;
    masks.push({
      src: addon.pixelsToDataURI(pixels.buffer, data.width, data.height, 4),
      bounds: { left, top, right: left + data.width, bottom: top + data.height },
      background: user.defaultColor ?? 0,
      density: layer.mask?.userMaskDensity ?? 1,
      feather: layer.mask?.userMaskFeather ?? 0,
    });
  }
  if (!masks.length) return;
  if (content.kind === "pixels") {
    const data = reader.getLayerImageData(layer);
    const bounds = {
      left: layer.left!,
      top: layer.top!,
      right: layer.right!,
      bottom: layer.bottom!,
    };
    if (
      !nonempty(bounds) ||
      !data ||
      data.width !== bounds.right - bounds.left ||
      data.height !== bounds.bottom - bounds.top
    )
      return;
    content = {
      kind: "image",
      bounds,
      src: addon.pixelsToDataURI(data.data.buffer, data.width, data.height, 4),
    };
  }
  if (
    content.kind !== "image" &&
    content.kind !== "instance" &&
    content.kind !== "path" &&
    content.kind !== "text" &&
    content.kind !== "group"
  )
    return;
  return { content, masks };
}

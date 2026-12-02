import type { FilterEffectsMask, Layer, LinkedFile, PlacedLayer } from "ag-psd";
import type { Asset } from "../core/converter/emit";
import { emitScene } from "../core/converter/emit";
import { el } from "../core/subhtml/document";
import { planDocument } from "../core/converter/plan";
import { vectorColorCopy } from "./color";
import type { Descriptor } from "../core/ps-layers/descriptors";
import type { InstanceContent } from "../core/ps-layers/model";
import {
  activate,
  capture,
  check,
  readDocument,
  ps,
  storage,
  Addon,
  Job,
} from "./host";
declare function require(name: string): any;
const binary = require("uxp").storage.formats.binary;
type Master = InstanceContent["source"] & {
  pixelSamples?: Map<string, InstanceContent["source"]>;
};
export interface SmartLibrary {
  sources: Map<string, Master>;
  opening: Set<string>;
  notes: string[];
}

function placement(q: number[], w: number, h: number) {
  if (q.length !== 8 || !q.every(Number.isFinite) || !(w > 0 && h > 0))
    throw Error("缺少有效的源尺寸或四角坐标");
  const [x, y, x1, y1, x2, y2, x3, y3] = q;
  const dx = x - x1 + x2 - x3,
    dy = y - y1 + y2 - y3;
  if (Math.abs(dx) + Math.abs(dy) < 1e-4)
    return [(x1 - x) / w, (y1 - y) / w, (x3 - x) / h, (y3 - y) / h, x, y];
  const a = x1 - x2,
    b = x3 - x2,
    c = y1 - y2,
    d = y3 - y2,
    det = a * d - b * c;
  if (Math.abs(det) < 1e-8) throw Error("变换四边形退化");
  const g = (dx * d - b * dy) / det,
    k = (a * dy - dx * c) / det;
  if (Math.min(1 + g, 1 + k, 1 + g + k) <= 0)
    throw Error("投影变换穿过相机平面");
  return [
    (x1 - x + g * x1) / w,
    (y1 - y + g * y1) / w,
    0,
    g / w,
    (x3 - x + k * x3) / h,
    (y3 - y + k * y3) / h,
    0,
    k / h,
    0,
    0,
    1,
    0,
    x,
    y,
    0,
    1,
  ];
}
function extension(b: Uint8Array) {
  if (b[0] === 56 && b[1] === 66 && b[2] === 80 && b[3] === 83)
    return b[5] === 2 ? "psb" : "psd";
  if (b[0] === 137 && b[1] === 80 && b[2] === 78 && b[3] === 71) return "png";
  if (b[0] === 255 && b[1] === 216) return "jpg";
  if (b[0] === 71 && b[1] === 73 && b[2] === 70) return "gif";
  throw Error("智能对象源格式不能作为分层文档读取");
}
// Photoshop stores its own resampling of an embedded photograph in the placed layer's
// color channels. Masks are separate PSD channels. Use those samples only when they cover
// the entire transformed master on the document pixel grid, before masks or layer effects.
function sampledMaster(
  source: Master,
  layer: Layer,
  matrix: number[],
  addon: Addon,
): Master {
  const samples = source.pixelSamples;
  if (
    !samples ||
    layer.placedLayer?.external ||
    layer.placedLayer?.filter ||
    matrix.length !== 6
  )
    return source;
  const [sx, skewY, skewX, sy, x, y] = matrix;
  if (
    skewX !== 0 ||
    skewY !== 0 ||
    sx <= 0 ||
    sy <= 0 ||
    sx > 1 ||
    sy > 1 ||
    (sx === 1 && sy === 1) ||
    layer.left !== x ||
    layer.top !== y ||
    layer.right === undefined ||
    layer.bottom === undefined
  )
    return source;
  const width = layer.right - x,
    height = layer.bottom - y;
  if (
    Math.abs(source.width * sx - width) > 1e-6 ||
    Math.abs(source.height * sy - height) > 1e-6
  )
    return source;
  let pixels;
  try {
    pixels = require("../vendor/ag-psd.js").getLayerImageData(layer);
  } catch {
    return source;
  }
  if (
    !pixels ||
    pixels.width !== width ||
    pixels.height !== height ||
    pixels.data.length !== width * height * 4
  )
    return source;
  const src = addon.pixelsToDataURI(pixels.data.buffer, width, height, 4);
  let sampled = samples.get(src);
  if (!sampled) {
    const original = source.elements[0];
    sampled = {
      id: source.id + "-sample-" + samples.size,
      width: source.width,
      height: source.height,
      elements: [
        el("img", {
          id: original.attributes.id,
          name: original.attributes.name,
          src,
          style: `position:absolute;left:0;top:0;width:${source.width}px;height:${source.height}px;`,
        }),
      ],
    };
    samples.set(src, sampled);
  }
  return sampled;
}
function readFilters(
  placed: PlacedLayer,
  mask: FilterEffectsMask | undefined,
  hasFilterMask: boolean,
  width: number,
  height: number,
  addon: Addon,
): Pick<InstanceContent, "blurs" | "filterMasks"> {
  const fx = placed.filter;
  if (!fx) {
    if (hasFilterMask) throw Error("实例滤镜描述缺失");
    return {};
  }
  if (!fx.enabled) return {};
  if (!fx.validAtPosition) throw Error("智能滤镜当前放置位置无效");
  const blurs: number[] = [];
  for (const item of fx.list.filter((f) => f.enabled)) {
    if (
      item.type !== "gaussian blur" ||
      item.blendMode !== "normal" ||
      item.opacity !== 1 ||
      item.filter.radius.units !== "Pixels" ||
      !Number.isFinite(item.filter.radius.value) ||
      item.filter.radius.value < 0
    )
      throw Error("实例的智能滤镜组合需要 Photoshop 合成");
    if (item.filter.radius.value > 0) blurs.push(item.filter.radius.value);
  }
  if (!blurs.length || !hasFilterMask || !fx.maskEnabled) return { blurs };
  const extra = mask?.extra;
  if (!mask || !extra || mask.depth !== 8) throw Error("未能读取智能滤镜蒙版");
  const pixels =
    require("../vendor/ag-psd.js").getFilterEffectsMaskExtraImageData(mask);
  if (
    !pixels ||
    pixels.width !== extra.right - extra.left ||
    pixels.height !== extra.bottom - extra.top ||
    pixels.data.length !== pixels.width * pixels.height * 4
  )
    throw Error("滤镜蒙版坐标与采样不符");
  const bounds = {
    left: extra.left,
    top: extra.top,
    right: extra.right,
    bottom: extra.bottom,
  };
  const full =
    bounds.left <= 0 &&
    bounds.top <= 0 &&
    bounds.right >= width &&
    bounds.bottom >= height;
  const outside = fx.maskExtendWithWhite ? 255 : 0;
  let white = full || outside === 255,
    black = full || outside === 0;
  for (let i = 0; (white || black) && i < pixels.data.length; i += 4) {
    white = white && pixels.data[i] === 255;
    black = black && pixels.data[i] === 0;
  }
  if (white) return { blurs };
  if (black) return {};
  function alphaMask(inverse: boolean) {
    const rgba = new Uint8Array(pixels.data.length).fill(255);
    for (let i = 0; i < rgba.length; i += 4)
      rgba[i + 3] = inverse ? 255 - pixels.data[i] : pixels.data[i];
    return {
      bounds,
      density: 1,
      feather: 0,
      background: inverse ? 255 - outside : outside,
      src: addon.pixelsToDataURI(rgba.buffer, pixels.width, pixels.height, 4),
    };
  }
  return {
    blurs,
    filterMasks: { original: alphaMask(true), filtered: alphaMask(false) },
  };
}
export async function readInstance(
  parent: any,
  layer: Layer,
  file: LinkedFile | undefined,
  mask: FilterEffectsMask | undefined,
  d: Descriptor,
  addon: Addon,
  job: Job,
  ctx: any,
  library: SmartLibrary,
): Promise<InstanceContent> {
  const placed = layer.placedLayer;
  if (!placed || !file || d.smartObject?.linkMissing)
    throw Error("找不到智能对象源文件");
  const filters = readFilters(
    placed,
    mask,
    !!d.hasFilterMask,
    parent.width,
    parent.height,
    addon,
  );
  if (placed.warp?.style && placed.warp.style !== "none")
    throw Error("实例使用非投影网格变形");
  if (placed.comp !== undefined && placed.comp !== -1)
    throw Error("实例选择了不同的图层复合");
  const id = file.id,
    matrix = placement(
      placed.nonAffineTransform || placed.transform,
      placed.width!,
      placed.height!,
    );
  let source = library.sources.get(id);
  if (!source) {
    if (library.opening.has(id)) throw Error("检测到循环智能对象引用");
    library.opening.add(id);
    let copy: any, entry: any, normalized: any;
    try {
      let bytes = file.data;
      if (placed.external) {
        const absolute = d.smartObject?.link?._path;
        if (!absolute) throw Error("链接目标不可读取");
        const local = await storage.getEntryWithUrl("file:" + absolute);
        bytes = new Uint8Array(await local.read({ format: binary }));
      }
      if (!bytes?.length) throw Error("智能对象没有可读取的源数据");
      if (
        file.type?.trim().toLowerCase() === "svg" ||
        /\.svg$/i.test(file.name)
      ) {
        if (!addon.supportsSVG(bytes.slice().buffer as ArrayBuffer))
          throw Error("置入 SVG 含导入器无法独立表达的内容");
        const width = placed.width!,
          height = placed.height!;
        const src =
          "data:image/svg+xml;base64," +
          require("../vendor/ag-psd.js").encodeBase64(bytes);
        source = {
          id,
          width,
          height,
          elements: [
            el("img", {
              src,
              style: `position:absolute;left:0;top:0;width:${width}px;height:${height}px;`,
            }),
          ],
        };
        library.sources.set(id, source);
        return { kind: "instance", matrix, source, ...filters };
      }
      const ext = extension(bytes),
        folder = await storage.getTemporaryFolder();
      entry = await folder.createFile(
        "pagx-object-" +
          Date.now() +
          "-" +
          Math.random().toString(36).slice(2) +
          "." +
          ext,
      );
      await entry.write(bytes, { format: binary });
      copy = await ps.app.open(entry);
      await ctx.hostControl.registerAutoCloseDocument(copy.id);
      normalized = await vectorColorCopy(copy, ctx);
      const input = normalized || copy;
      await activate(input.id);
      const doc = await readDocument(
        input,
        addon,
        job,
        ctx,
        !normalized && (ext === "psd" || ext === "psb") ? entry : undefined,
        library,
      );
      if (doc.width !== placed.width || doc.height !== placed.height)
        throw Error("对象固有尺寸与置入尺寸不符");
      const plan = planDocument(doc),
        assets = new Map<string, Asset | null>();
      for (const raster of plan.rasters) {
        check(job, ctx);
        assets.set(
          raster.id,
          await capture(input, doc, raster, undefined, addon, ctx),
        );
        if (raster.reason)
          library.notes.push(
            layer.name + " / " + raster.name + " · " + raster.reason,
          );
      }
      source = {
        id,
        width: doc.width,
        height: doc.height,
        elements: emitScene(plan, assets),
      };
      const only = plan.nodes.length === 1 ? plan.nodes[0] : undefined;
      if (
        only?.kind === "raster" &&
        only.read === "pixels" &&
        only.opacity === 1 &&
        source.elements.length === 1 &&
        source.elements[0].tag === "img"
      )
        source.pixelSamples = new Map();
      library.sources.set(id, source);
    } finally {
      library.opening.delete(id);
      try {
        try {
          if (normalized && !ctx.isCancelled)
            await normalized.closeWithoutSaving();
        } finally {
          if (copy && !ctx.isCancelled) await copy.closeWithoutSaving();
        }
      } finally {
        try {
          if (entry) await entry.delete();
        } finally {
          if (!ctx.isCancelled) await activate(parent.id);
        }
      }
    }
  }
  return {
    kind: "instance",
    matrix,
    source: sampledMaster(source, layer, matrix, addon),
    ...filters,
  };
}

import {
  canvas,
  Content,
  Bounds,
  intersection,
  nonempty,
  PsDocument,
  PsLayer,
} from "../core/ps-layers/model";
import { Descriptor, readText, rect, rgb } from "../core/ps-layers/descriptors";
import { ColorStop, readShape } from "../core/ps-layers/shape";
import { readMetadata } from "./metadata";
import { readInstance, SmartLibrary } from "./smart";
import { convertedComposite } from "./color";
import { readClipBase } from "./clipping";
import { hasBlendRanges } from "../core/ps-layers/blend";
import { independentMasks } from "./masks";
import { activeEffects, overlayDescriptor, shapeEffects } from "../core/ps-layers/effects";
import { positionedText } from "../core/ps-layers/typesetting";
import { printOutline } from "./outline";
import { sampleGradient } from "./gradient";
import { Raster } from "../core/converter/plan";
import { Asset } from "../core/converter/emit";

declare function require(module: string): any;
export const ps = require("photoshop");
export const uxp = require("uxp");
export const storage = uxp.storage.localFileSystem;

export interface Addon {
  combinePaths(operands: string): string;
  supportsSVG(bytes: ArrayBuffer): boolean;
  exportSubset(input: string, destination: string): string[];
  writeSubHTML(destination: string, html: string): void;
  pixelsToDataURI(data: ArrayBuffer, width: number, height: number, channels: number): string;
  savePixels(
    file: string,
    data: ArrayBuffer,
    width: number,
    height: number,
    channels: number,
  ): void;
  hasFont(family: string, style: string): boolean;
  sameFile(a: string, b: string): boolean;
}
export async function getAddon(): Promise<Addon> {
  return await require("pagx-export.uxpaddon");
}
export interface Job {
  cancelled: boolean;
  progress: (message: string, value: number) => void;
}
export function check(job: Job, ctx?: any) {
  if (ctx?.isCancelled) job.cancelled = true;
  if (job.cancelled || ctx?.isCancelled) throw new Error("已取消导出");
}

function layerRef(documentID: number, layerID: number) {
  return [
    { _ref: "layer", _id: layerID },
    { _ref: "document", _id: documentID },
  ];
}
async function play(command: Descriptor): Promise<Descriptor> {
  const [result] = await ps.action.batchPlay([command], {});
  if (!result || result._obj === "error")
    throw new Error(result?.message ?? "Photoshop 未返回图层数据");
  return result;
}
export async function activate(id: number) {
  if (ps.app.documents.length && ps.app.activeDocument.id !== id) {
    await play({ _obj: "select", _target: [{ _ref: "document", _id: id }] });
  }
}

// Read only the properties used by the exporter. Optional keys are absent on many layer kinds.
const commonKeys = [
  "layerKind",
  "mode",
  "group",
  "hasUserMask",
  "userMaskEnabled",
  "hasVectorMask",
  "vectorMaskEnabled",
  "vectorMaskDensity",
  "vectorMaskFeather",
  "hasFilterMask",
  "layerFXVisible",
  "layerEffects",
  "channelRestrictions",
  "blendRange",
  "knockout",
  "artboardEnabled",
  "artboard",
  "blendClipped",
  "blendInterior",
  "transparencyShapesLayer",
];
async function properties(documentID: number, layer: any) {
  const keys = [...commonKeys];
  if (layer.kind === "text") keys.push("textKey");
  if (layer.kind === "smartObject") keys.push("smartObject");
  if (["solidColor", "gradientFill", "pattern"].includes(layer.kind))
    keys.push("adjustment", "AGMStrokeStyleInfo", "fillEnabled", "pathBounds", "keyOriginType");
  return play({
    _obj: "multiGet",
    _target: layerRef(documentID, layer.id),
    extendedReference: [keys],
    options: { failOnMissingProperty: false, failOnMissingElement: false },
  });
}
function advancedBlend(d: Descriptor): boolean {
  const channels = d.channelRestrictions;
  if (Array.isArray(channels) && channels.length !== 3) return true;
  if (
    (d.knockout?._value ?? "none") !== "none" ||
    d.blendClipped === false ||
    d.blendInterior === true ||
    d.transparencyShapesLayer === false
  )
    return true;
  return (d.blendRange ?? []).some((r: Descriptor) =>
    Object.keys(r).some((k) =>
      /Black(Min|Max)$/.test(k) ? r[k] !== 0 : /White(Min|Max)$/.test(k) && r[k] !== 255,
    ),
  );
}
export async function readDocument(
  source: any,
  addon: Addon,
  job: Job,
  ctx: any,
  original?: any,
  library: SmartLibrary = { sources: new Map(), opening: new Set(), notes: [] },
): Promise<PsDocument> {
  const doc: PsDocument = {
    width: source.width,
    height: source.height,
    resolution: source.resolution,
    layers: [],
  };
  // Photoshop exposes no profile name for an untagged document.
  let profile = "";
  try {
    profile = source.colorProfileName ?? "";
  } catch {
    /* Use the Photoshop composite. */
  }
  if (
    source.mode !== ps.constants.DocumentMode.RGB ||
    source.bitsPerChannel !== ps.constants.BitsPerChannelType.EIGHT ||
    !/^sRGB(?:\b|$)/i.test(profile)
  ) {
    doc.compositeReason = "由 Photoshop 将源色彩配置或位深转换为 sRGB 8 位";
    return doc;
  }
  const fonts = new Map<string, boolean>();
  const gradients = new Map<string, ColorStop[]>();
  let metadata: ReturnType<typeof readMetadata> | undefined;
  function getMetadata() {
    return (metadata ??= readMetadata(source, ctx, original));
  }
  async function walk(layers: any): Promise<PsLayer[]> {
    const nodes: PsLayer[] = [];
    for (const layer of Array.from(layers).reverse() as any[]) {
      check(job, ctx);
      const d = await properties(source.id, layer);
      const bounds = rect(layer.bounds);
      let content: Content;
      let path: Descriptor | undefined;
      if (d.hasVectorMask && d.vectorMaskEnabled !== false) {
        const [v] = await ps.action.batchPlay(
          [
            {
              _obj: "get",
              _target: [
                { _property: "pathContents" },
                { _ref: "path", _enum: "path", _value: "vectorMask" },
                ...layerRef(source.id, layer.id),
              ],
            },
          ],
          {},
        );
        if (v?._obj !== "error") path = v;
      }
      if (layer.kind === "group") {
        let artboard;
        if (d.artboardEnabled && d.artboard) {
          const a = d.artboard;
          Object.assign(bounds, rect(a.artboardRect));
          const colors: Record<number, string> = { 1: "#ffffff", 2: "#000000", 3: "transparent" };
          artboard = {
            background: colors[a.artboardBackgroundType] ?? rgb(a.color) ?? "transparent",
          };
        }
        content = { kind: "group", children: await walk(layer.layers), artboard };
      } else if (layer.kind === "text" && d.textKey) {
        content = readText(d.textKey, bounds, doc);
        if (content.kind === "text") {
          for (const run of content.runs) {
            const key = JSON.stringify([run.family, run.face]);
            if (!fonts.has(key)) fonts.set(key, addon.hasFont(run.family, run.face));
            if (!fonts.get(key)) {
              content = {
                kind: "appearance",
                reason: "转换器无法使用字体 " + run.family + " " + run.face,
              };
              break;
            }
          }
        }
        if (content.kind === "text" && !content.baseline && !content.vertical) {
          const meta = await getMetadata();
          const index = meta.layers.get(layer.id)?.text?.index;
          if (index !== undefined) content.positions = positionedText(content, meta.editors[index]);
        }
        if (content.kind === "appearance") {
          const colors = (d.textKey.textStyleRange || []).map((r: Descriptor) =>
            rgb({ ...r.textStyle?.baseParentStyle, ...r.textStyle }.color),
          );
          if (colors[0] && colors.every((c: string) => c === colors[0])) {
            try {
              content = {
                kind: "path",
                fill: colors[0],
                ...(await printOutline(source, layer, bounds, 1, ctx)),
              };
            } catch {
              check(job, ctx);
            }
          }
        }
      } else if (["solidColor", "gradientFill", "pattern"].includes(layer.kind)) {
        try {
          const meta = await getMetadata();
          const sourceLayer = meta.layers.get(layer.id);
          if (d.hasVectorMask && !sourceLayer?.vectorMask) throw Error("缺少矢量蒙版标志");
          for (const paint of [d.adjustment?.[0], d.AGMStrokeStyleInfo?.strokeStyleContent]) {
            if (paint?._obj === "gradientLayer") {
              const key = JSON.stringify([paint.gradient, paint.gradientsInterpolationMethod]);
              if (!gradients.has(key)) gradients.set(key, await sampleGradient(paint, ctx));
            }
          }
          content = readShape(
            d,
            path,
            bounds,
            source.resolution,
            canvas(doc),
            (s) => addon.combinePaths(s),
            {
              gradient: (p) =>
                gradients.get(JSON.stringify([p.gradient, p.gradientsInterpolationMethod])),
              pattern: (id) => {
                const tile = meta.patterns.get(id);
                if (!tile) return;
                const { w, h } = tile.bounds;
                return {
                  kind: "pattern",
                  width: w,
                  height: h,
                  src: addon.pixelsToDataURI(tile.data.slice().buffer as ArrayBuffer, w, h, 4),
                };
              },
            },
            sourceLayer?.vectorMask,
          );
          if (content.kind === "path" && !content.shapeMask && d.layerFXVisible && d.layerEffects) {
            for (const effect of activeEffects(d.layerEffects).filter(
              (e) => e._obj === "gradientFill",
            )) {
              const p = overlayDescriptor(effect),
                key = JSON.stringify([p.gradient, p.gradientsInterpolationMethod]);
              if (!gradients.has(key)) gradients.set(key, await sampleGradient(p, ctx));
            }
            const styled = shapeEffects(
              content,
              d.layerEffects,
              bounds,
              rect(d.keyOriginType?.[0]?.keyOriginShapeBBox || d.pathBounds?.pathBounds),
              canvas(doc),
              {
                gradient: (p) =>
                  gradients.get(JSON.stringify([p.gradient, p.gradientsInterpolationMethod])),
              },
              layer.fillOpacity / 100,
              meta.globalAngle,
            );
            if (styled) content = styled;
          }
          if (
            content.kind === "path" &&
            content.stroke?.dashes.length &&
            content.stroke.align !== "center"
          ) {
            content.stroke.outline = await printOutline(
              source,
              layer,
              bounds,
              content.fill === "none" ? 1 : 2,
              ctx,
            );
          }
        } catch (e) {
          check(job, ctx);
          content = { kind: "appearance", reason: "形状源数据不可用 · " + String(e) };
        }
      } else if (layer.kind === "smartObject") {
        try {
          const meta = await getMetadata(),
            sourceLayer = meta.layers.get(layer.id);
          if (!sourceLayer?.placedLayer) throw Error("缺少置入描述");
          content = await readInstance(
            source,
            sourceLayer,
            meta.files.get(sourceLayer.placedLayer.id),
            meta.filterMasks.get(sourceLayer.placedLayer.placed || ""),
            d,
            addon,
            job,
            ctx,
            library,
          );
        } catch (error) {
          check(job, ctx);
          content = { kind: "appearance", reason: String(error) };
        }
      } else if (d.layerKind === 2) {
        content = { kind: "adjustment" };
        if (
          layer.kind === "inversion" &&
          d.mode?._value === "normal" &&
          !d.group &&
          !d.hasFilterMask &&
          !d.layerFXVisible &&
          (!d.hasVectorMask || d.vectorMaskEnabled === false)
        ) {
          try {
            const meta = (await getMetadata()).layers.get(layer.id);
            const mask = meta?.mask;
            // Photoshop creates an empty, opaque default user mask on new adjustments.
            const unrestricted =
              !d.hasUserMask ||
              d.userMaskEnabled === false ||
              (mask?.defaultColor === 255 && mask.top === mask.bottom && mask.left === mask.right);
            content.invert = !!(unrestricted && meta?.adjustment?.type === "invert");
          } catch {
            check(job, ctx);
          }
        }
      } else if (layer.kind === "pixel" || layer.isBackgroundLayer) content = { kind: "pixels" };
      else content = { kind: "appearance", reason: "保留 Photoshop 的 " + layer.kind + " 外观" };
      let masks;
      if (
        (d.hasUserMask && d.userMaskEnabled !== false && content.kind !== "adjustment") ||
        (d.hasVectorMask && d.vectorMaskEnabled !== false && content.kind !== "path")
      ) {
        try {
          const meta = (await getMetadata()).layers.get(layer.id);
          const masked =
            meta && independentMasks(meta, d, path, content, canvas(doc), doc.resolution, addon);
          if (masked) {
            content = masked.content;
            masks = masked.masks;
            if (content.kind === "image") Object.assign(bounds, content.bounds);
          }
        } catch {
          check(job, ctx);
        }
      }
      if (
        content.kind === "path" &&
        content.shapeMask &&
        (!d.hasUserMask || d.userMaskEnabled === false || masks)
      ) {
        masks = [content.shapeMask, ...(masks || [])];
      }
      const blend = d.mode?._value ?? String(layer.blendMode);
      let ranges = false;
      try {
        ranges = hasBlendRanges((await getMetadata()).layers.get(layer.id));
      } catch {
        check(job, ctx);
      }

      nodes.push({
        id: layer.id,
        name: layer.name,
        visible: layer.visible,
        bounds,
        contentBounds: rect(layer.boundsNoEffects),
        masks,
        opacity: layer.opacity / 100,
        fillOpacity: content.kind === "path" && content.effects ? 1 : layer.fillOpacity / 100,
        blend,
        clipped: !!d.group,
        userMask: !!d.hasUserMask && d.userMaskEnabled !== false,
        vectorMask: !!d.hasVectorMask && d.vectorMaskEnabled !== false,
        effects:
          (!!d.layerFXVisible &&
            !!d.layerEffects &&
            !(content.kind === "path" && content.effects)) ||
          (!!d.hasFilterMask && content.kind !== "instance"),
        backdropDependent: advancedBlend(d) || ranges,
        content,
      });
    }
    for (let i = 0; i < nodes.length - 1; i++) {
      const base = nodes[i];
      if (base.visible && !base.clipped && nodes[i + 1].clipped) {
        try {
          const meta = (await getMetadata()).layers.get(base.id);
          if (meta) base.clipBase = readClipBase(base, meta, addon);
        } catch {
          check(job, ctx);
        }
      }
    }
    return nodes;
  }
  doc.layers = await walk(source.layers);
  return doc;
}

async function pixels(
  documentID: number,
  layerID: number | undefined,
  bounds: Bounds,
  assetFolder: any,
  id: string,
  addon: Addon,
): Promise<Asset | null> {
  if (!nonempty(bounds)) return null;
  const sourceBounds = {
    left: Math.floor(bounds.left),
    top: Math.floor(bounds.top),
    right: Math.ceil(bounds.right),
    bottom: Math.ceil(bounds.bottom),
  };
  const result = await ps.imaging.getPixels({
    documentID,
    ...(layerID === undefined ? {} : { layerID }),
    sourceBounds,
    colorSpace: "RGB",
    colorProfile: "sRGB IEC61966-2.1",
    componentSize: 8,
    applyAlpha: false,
  });
  const image = result.imageData;
  try {
    if (!image || !image.width || !image.height) return null;
    const { left, top } = result.sourceBounds;
    const bytes: Uint8Array = await image.getData({ chunky: true });
    const buffer =
      bytes.byteLength === bytes.buffer.byteLength ? bytes.buffer : bytes.slice().buffer;
    const pixels: [ArrayBuffer, number, number, number] = [
      buffer as ArrayBuffer,
      image.width,
      image.height,
      image.components,
    ];
    let src: string;
    if (assetFolder) {
      const name = id + ".png";
      const output = await assetFolder.createFile(name, { overwrite: true });
      addon.savePixels(output.nativePath, ...pixels);
      src = "assets/" + name;
    } else {
      src = addon.pixelsToDataURI(...pixels);
    }
    return {
      src,
      bounds: { left, top, right: left + image.width, bottom: top + image.height },
    };
  } finally {
    if (image) image.dispose();
  }
}

function indexAncestors(layers: PsLayer[], selected: Set<number>, ancestors: Set<number>): boolean {
  let found = false;
  for (const l of layers) {
    if (selected.has(l.id)) found = true;
    else if (
      l.content.kind === "group" &&
      indexAncestors(l.content.children, selected, ancestors)
    ) {
      ancestors.add(l.id);
      found = true;
    }
  }
  return found;
}
async function isolate(
  originals: PsLayer[],
  copies: any,
  selected: Set<number>,
  ancestors: Set<number>,
) {
  const stack = Array.from(copies).reverse() as any[];
  if (originals.length !== stack.length) throw new Error("副本图层树与源文档不一致");
  for (let i = 0; i < stack.length; i++) {
    const l = originals[i],
      copy = stack[i];
    if (selected.has(l.id)) continue;
    if (ancestors.has(l.id) && l.content.kind === "group") {
      if (l.opacity !== 1) copy.opacity = 100;
      await isolate(l.content.children, copy.layers, selected, ancestors);
    } else if (copy.visible) copy.visible = false;
  }
}
export async function capture(
  source: any,
  doc: PsDocument,
  request: Raster,
  assetFolder: any,
  addon: Addon,
  ctx: any,
): Promise<Asset | null> {
  const bounds = intersection(request.bounds, canvas(doc));
  if (!nonempty(bounds)) return null;
  if (
    request.read === "composite" &&
    doc.compositeReason &&
    (source.bitsPerChannel !== ps.constants.BitsPerChannelType.EIGHT ||
      source.mode === ps.constants.DocumentMode.INDEXEDCOLOR)
  )
    return convertedComposite(source, bounds, assetFolder, request.id, ctx);
  if (request.read !== "isolated") {
    return pixels(
      source.id,
      request.read === "pixels" ? request.sourceIds[0] : undefined,
      bounds,
      assetFolder,
      request.id,
      addon,
    );
  }
  const copy = await source.duplicate("PAGX export", false);
  await ctx.hostControl.registerAutoCloseDocument(copy.id);
  try {
    const selected = new Set(request.sourceIds),
      ancestors = new Set<number>();
    indexAncestors(doc.layers, selected, ancestors);
    await isolate(doc.layers, copy.layers, selected, ancestors);
    return await pixels(copy.id, undefined, bounds, assetFolder, request.id, addon);
  } finally {
    if (!ctx.isCancelled) await copy.closeWithoutSaving();
  }
}

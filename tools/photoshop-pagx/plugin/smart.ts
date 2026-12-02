import type { Layer, LinkedFile } from "ag-psd";
import type { Asset } from "../core/converter/emit";
import { emitScene } from "../core/converter/emit";
import { planDocument } from "../core/converter/plan";
import type { Descriptor } from "../core/ps-layers/descriptors";
import type { InstanceContent } from "../core/ps-layers/model";
import { activate, capture, check, readDocument, ps, storage, Addon, Job } from "./host";
declare function require(name: string): any;
const binary = require("uxp").storage.formats.binary;
type Master = InstanceContent["source"];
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
  if (Math.min(1 + g, 1 + k, 1 + g + k) <= 0) throw Error("投影变换穿过相机平面");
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
  if (b[0] === 56 && b[1] === 66 && b[2] === 80 && b[3] === 83) return b[5] === 2 ? "psb" : "psd";
  if (b[0] === 137 && b[1] === 80 && b[2] === 78 && b[3] === 71) return "png";
  if (b[0] === 255 && b[1] === 216) return "jpg";
  if (b[0] === 71 && b[1] === 73 && b[2] === 70) return "gif";
  throw Error("智能对象源格式不能作为分层文档读取");
}
export async function readInstance(
  parent: any,
  layer: Layer,
  file: LinkedFile | undefined,
  d: Descriptor,
  addon: Addon,
  job: Job,
  ctx: any,
  library: SmartLibrary,
): Promise<InstanceContent> {
  const placed = layer.placedLayer;
  if (!placed || !file || d.smartObject?.linkMissing) throw Error("找不到智能对象源文件");
  if (placed.filter?.enabled && placed.filter.list.some((f) => f.enabled))
    throw Error("实例的智能滤镜组合需要 Photoshop 合成");
  if (placed.warp?.style && placed.warp.style !== "none") throw Error("实例使用非投影网格变形");
  if (placed.comp !== undefined && placed.comp !== -1) throw Error("实例选择了不同的图层复合");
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
    let copy: any, entry: any;
    try {
      let bytes = file.data;
      if (placed.external) {
        const absolute = d.smartObject?.link?._path;
        if (!absolute) throw Error("链接目标不可读取");
        const local = await storage.getEntryWithUrl("file:" + absolute);
        bytes = new Uint8Array(await local.read({ format: binary }));
      }
      if (!bytes?.length) throw Error("智能对象没有可读取的源数据");
      const ext = extension(bytes),
        folder = await storage.getTemporaryFolder();
      entry = await folder.createFile(
        "pagx-object-" + Date.now() + "-" + Math.random().toString(36).slice(2) + "." + ext,
      );
      await entry.write(bytes, { format: binary });
      copy = await ps.app.open(entry);
      await ctx.hostControl.registerAutoCloseDocument(copy.id);
      const doc = await readDocument(
        copy,
        addon,
        job,
        ctx,
        ext === "psd" || ext === "psb" ? entry : undefined,
        library,
      );
      if (doc.width !== placed.width || doc.height !== placed.height)
        throw Error("对象固有尺寸与置入尺寸不符");
      const plan = planDocument(doc),
        assets = new Map<string, Asset | null>();
      for (const raster of plan.rasters) {
        check(job, ctx);
        assets.set(raster.id, await capture(copy, doc, raster, undefined, addon, ctx));
        if (raster.reason)
          library.notes.push(layer.name + " / " + raster.name + " · " + raster.reason);
      }
      source = { id, width: doc.width, height: doc.height, elements: emitScene(plan, assets) };
      library.sources.set(id, source);
    } finally {
      library.opening.delete(id);
      try {
        if (copy && !ctx.isCancelled) await copy.closeWithoutSaving();
      } finally {
        try {
          if (entry) await entry.delete();
        } finally {
          if (!ctx.isCancelled) await activate(parent.id);
        }
      }
    }
  }
  return { kind: "instance", matrix, source };
}

import type { Layer, PatternInfo, Psd } from "ag-psd";
import { activate } from "./host";
declare function require(name: string): any;
const { storage } = require("uxp");
const { action } = require("photoshop");

function copyLayerIds(live: any, copy: any, ids: Map<number, number>) {
  if (live.length !== copy.length) throw Error("临时文档的图层结构不匹配");
  for (let i = 0; i < live.length; i++) {
    const from = live[i],
      to = copy[i];
    if (from.name !== to.name || from.kind !== to.kind) throw Error("临时文档的图层顺序不匹配");
    ids.set(to.id, from.id);
    if (from.kind === "group") copyLayerIds(from.layers, to.layers, ids);
  }
}

// Saving an artboard document can translate every document-space coordinate. Shapes and text
// anchors come from the live descriptors. Rebase the absolute bounds and placement quads read
// from the temporary PSD into that same coordinate system.
function translateMetadata(layer: Layer, x: number, y: number) {
  for (const box of [layer, layer.mask, layer.realMask]) {
    if (!box) continue;
    if (box.left !== undefined) box.left += x;
    if (box.right !== undefined) box.right += x;
    if (box.top !== undefined) box.top += y;
    if (box.bottom !== undefined) box.bottom += y;
  }
  for (const quad of [layer.placedLayer?.transform, layer.placedLayer?.nonAffineTransform])
    if (quad)
      for (let i = 0; i < quad.length; i += 2) {
        quad[i] += x;
        quad[i + 1] += y;
      }
}

export async function readMetadata(doc: any, ctx: any, original?: any) {
  let temporary: any, copy: any;
  const ids = new Map<number, number>();
  try {
    if (!original) {
      const folder = await storage.localFileSystem.getTemporaryFolder();
      temporary = await folder.createFile(
        "pagx-source-" + Date.now() + "-" + Math.random().toString(36).slice(2) + ".psd",
      );
      // Even saveAsCopy may change an unsaved artboard canvas or move its origin in Photoshop.
      copy = await doc.duplicate("PAGX metadata", false);
      await ctx.hostControl.registerAutoCloseDocument(copy.id);
      copyLayerIds(doc.layers, copy.layers, ids);
      await copy.saveAs.psd(temporary, { layers: true, embedColorProfile: true }, true);
    }
    const data = await (original || temporary).read({ format: storage.formats.binary });
    const reader = require("../vendor/ag-psd.js");
    const psd: Psd = reader.readPsd(data, {
      useRawData: true,
      skipCompositeImageData: true,
      skipThumbnail: true,
      skipLinkedFilesData: false,
      useImageData: true,
    });
    const layers = new Map<number, Layer>();
    function index(items: Layer[]) {
      for (const layer of items) {
        const id = original ? layer.id : ids.get(layer.id!);
        if (id !== undefined) layers.set(id, layer);
        if (layer.children) index(layer.children);
      }
    }
    index(psd.children || []);
    if (copy && doc.artboards.length) {
      let origin: { x: number; y: number } | undefined;
      for (const board of Array.from(doc.artboards) as any[]) {
        const saved = layers.get(board.id)?.artboard?.rect;
        if (!saved) throw Error("缺少画板坐标");
        const [result] = await action.batchPlay(
          [
            {
              _obj: "get",
              _target: [
                { _property: "artboard" },
                { _ref: "layer", _id: board.id },
                { _ref: "document", _id: doc.id },
              ],
            },
          ],
          {},
        );
        const live = result.artboard?.artboardRect;
        if (!live) throw Error("无法定位原画板");
        const x = live.left - saved.left,
          y = live.top - saved.top;
        if (
          !Number.isFinite(x) ||
          !Number.isFinite(y) ||
          live.right - saved.right !== x ||
          live.bottom - saved.bottom !== y ||
          (origin && (origin.x !== x || origin.y !== y))
        )
          throw Error("临时文档的画板变换不一致");
        origin = { x, y };
      }
      if (origin && (origin.x || origin.y)) {
        for (const layer of layers.values()) translateMetadata(layer, origin.x, origin.y);
        for (const mask of psd.filterEffectsMasks || []) {
          for (const box of [mask, mask.extra]) {
            if (!box) continue;
            box.left += origin.x;
            box.right += origin.x;
            box.top += origin.y;
            box.bottom += origin.y;
          }
        }
      }
    }
    const patterns = new Map<string, PatternInfo>((psd.patterns || []).map((p) => [p.id, p]));
    let editors;
    try {
      editors = reader.textEditors(psd.engineData);
    } catch {
      editors = [];
    }
    return {
      layers,
      patterns,
      editors,
      globalAngle: psd.imageResources?.globalAngle ?? 120,
      filterMasks: new Map((psd.filterEffectsMasks || []).map((m) => [m.id, m])),
      files: new Map((psd.linkedFiles || []).map((f) => [f.id, f])),
    };
  } finally {
    try {
      if (copy && !ctx.isCancelled) await copy.closeWithoutSaving();
    } finally {
      try {
        if (temporary) await temporary.delete();
      } finally {
        if (copy && !ctx.isCancelled) await activate(doc.id);
      }
    }
  }
}

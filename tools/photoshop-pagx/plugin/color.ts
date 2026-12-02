import type { Asset } from "../core/converter/emit";
import type { Bounds } from "../core/ps-layers/model";
declare function require(name: string): any;
const { constants: C } = require("photoshop"),
  { storage } = require("uxp");
export async function convertedComposite(
  doc: any,
  bounds: Bounds,
  assetFolder: any,
  id: string,
  ctx: any,
): Promise<Asset> {
  const fs = storage.localFileSystem;
  const dest = assetFolder || (await fs.getTemporaryFolder());
  const name = assetFolder
    ? id + ".png"
    : "pagx-color-" + Date.now() + "-" + Math.random().toString(36).slice(2) + ".png";
  const file = await dest.createFile(name, { overwrite: true });
  let copy: any;
  try {
    if (doc.mode === C.DocumentMode.BITMAP) await doc.saveAs.png(file, {}, true);
    else {
      copy = await doc.duplicate("PAGX color composite", true);
      await ctx.hostControl.registerAutoCloseDocument(copy.id);
      if (copy.mode !== C.DocumentMode.RGB) await copy.changeMode(C.ChangeMode.RGB);
      if (copy.bitsPerChannel !== C.BitsPerChannelType.EIGHT)
        copy.bitsPerChannel = C.BitsPerChannelType.EIGHT;
      await copy.convertProfile("sRGB IEC61966-2.1", C.Intent.RELATIVECOLORIMETRIC, true, false);
      await copy.saveAs.png(file, {}, true);
    }
    const src = assetFolder
      ? "assets/" + name
      : "data:image/png;base64," +
        require("../vendor/ag-psd.js").encodeBase64(
          new Uint8Array(await file.read({ format: storage.formats.binary })),
        );
    return { src, bounds };
  } finally {
    try {
      if (copy && !ctx.isCancelled) await copy.closeWithoutSaving();
    } finally {
      if (!assetFolder) await file.delete();
    }
  }
}

const { imaging } = require("photoshop");
function hasVector(layers: any): boolean {
  return Array.from(layers).some(
    (l: any) =>
      l.visible &&
      (l.kind === "group"
        ? hasVector(l.layers)
        : ["text", "solidColor", "pattern", "gradientFill", "smartObject"].includes(l.kind) ||
          l.hasVectorMask),
  );
}
function signature(layers: any): string {
  return JSON.stringify(
    Array.from(layers, (l: any) => [
      l.name,
      l.kind,
      l.kind === "group" ? signature(l.layers) : undefined,
    ]),
  );
}
async function normalize(copy: any) {
  if (copy.mode !== C.DocumentMode.RGB) await copy.changeMode(C.ChangeMode.RGB);
  if (copy.bitsPerChannel !== C.BitsPerChannelType.EIGHT)
    copy.bitsPerChannel = C.BitsPerChannelType.EIGHT;
  await copy.convertProfile("sRGB IEC61966-2.1", C.Intent.RELATIVECOLORIMETRIC, true, false);
}
async function sample(doc: any, box: Bounds) {
  const result = await imaging.getPixels({
    documentID: doc.id,
    sourceBounds: box,
    componentSize: 8,
    colorSpace: "RGB",
    colorProfile: "sRGB IEC61966-2.1",
    applyAlpha: false,
  });
  const image = result.imageData,
    w = box.right - box.left;
  try {
    const bytes = await image.getData({ chunky: true }),
      out = new Uint8Array(w * (box.bottom - box.top) * 4);
    for (let y = 0; y < image.height; y++)
      for (let x = 0; x < image.width; x++) {
        const i = (y * image.width + x) * image.components,
          j =
            4 *
            ((y + result.sourceBounds.top - box.top) * w + x + result.sourceBounds.left - box.left);
        const a = image.components === 4 ? bytes[i + 3] : 255;
        for (let k = 0; k < 3; k++) out[j + k] = Math.round((bytes[i + k] * a) / 255);
        out[j + 3] = a;
      }
    return out;
  } finally {
    image.dispose();
  }
}
// Color conversion and blending need not commute. Compare Photoshop's two possible operation
// orders before exporting the converted layer tree. The copies never alter the source document.
export async function vectorColorCopy(doc: any, ctx: any): Promise<any | undefined> {
  let profile = "";
  try {
    profile = doc.colorProfileName || "";
  } catch {
    /* Untagged source. */
  }
  if (
    (doc.mode === C.DocumentMode.RGB &&
      doc.bitsPerChannel === C.BitsPerChannelType.EIGHT &&
      /^sRGB(?:\b|$)/i.test(profile)) ||
    !hasVector(doc.layers)
  )
    return;
  let copy: any,
    reference: any,
    retained = false;
  try {
    copy = await doc.duplicate("PAGX sRGB layers", false);
    await ctx.hostControl.registerAutoCloseDocument(copy.id);
    await normalize(copy);
    if (signature(copy.layers) !== signature(doc.layers)) return;
    reference = await doc.duplicate("PAGX color proof", true);
    await ctx.hostControl.registerAutoCloseDocument(reference.id);
    await normalize(reference);
    for (let top = 0; top < doc.height; top += 128) {
      const box = { left: 0, right: doc.width, top, bottom: Math.min(doc.height, top + 128) };
      const a = await sample(copy, box),
        b = await sample(reference, box);
      if (a.some((v, i) => Math.abs(v - b[i]) > 2)) return;
    }
    retained = true;
    return copy;
  } catch (e) {
    if (ctx.isCancelled) throw e;
    return;
  } finally {
    if (reference && !ctx.isCancelled) await reference.closeWithoutSaving();
    if (copy && !retained && !ctx.isCancelled) await copy.closeWithoutSaving();
  }
}

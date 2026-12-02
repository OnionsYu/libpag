import type { Layer, PatternInfo, Psd } from "ag-psd";
declare function require(name: string): any;
const { storage } = require("uxp");

// A newly opened file can be read directly. For an open or unsaved document Photoshop writes a
// copy so layer IDs, vector-mask flags and pattern definitions describe the live document.
export async function readMetadata(doc: any, original?: any) {
  let temporary: any;
  try {
    if (!original) {
      const folder = await storage.localFileSystem.getTemporaryFolder();
      temporary = await folder.createFile(
        "pagx-source-" + Date.now() + "-" + Math.random().toString(36).slice(2) + ".psd",
      );
      await doc.saveAs.psd(temporary, { layers: true, embedColorProfile: true }, true);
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
        if (layer.id !== undefined) layers.set(layer.id, layer);
        if (layer.children) index(layer.children);
      }
    }
    index(psd.children || []);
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
      files: new Map((psd.linkedFiles || []).map((f) => [f.id, f])),
    };
  } finally {
    if (temporary) await temporary.delete();
  }
}

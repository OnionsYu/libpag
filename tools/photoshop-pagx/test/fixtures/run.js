// Runs in a staged test plugin. The public exporter always reads a saved PSD.
const { entrypoints, storage, host } = require("uxp");
const { app, core, imaging, action, constants: C } = require("photoshop");
const { exportDocument } = require("./plugin/export.js");
const { activate, getAddon } = require("./plugin/host.js");
const { recipes, makeDocument } = require("./recipes.js");
const fs = storage.localFileSystem;
const modal = (fn) => core.executeAsModal(fn, { commandName: "PAGX PSD fixtures" });

async function reference(doc, destination, addon) {
  if (doc.bitsPerChannel === C.BitsPerChannelType.ONE || doc.mode === C.DocumentMode.BITMAP) {
    await doc.saveAs.png(destination, {}, true);
    return;
  }
  if (doc.bitsPerChannel !== C.BitsPerChannelType.EIGHT || doc.mode === C.DocumentMode.INDEXEDCOLOR) {
    // Convert only a merged copy. The negative tests must have an oracle even if the exporter
    // cannot request 8-bit pixels with transparency directly from the original document.
    const copy = await doc.duplicate("PAGX reference", true);
    try {
      if (copy.mode !== C.DocumentMode.RGB) await copy.changeMode(C.ChangeMode.RGB);
      if (copy.bitsPerChannel !== C.BitsPerChannelType.EIGHT) copy.bitsPerChannel = C.BitsPerChannelType.EIGHT;
      await copy.convertProfile("sRGB IEC61966-2.1", C.Intent.RELATIVECOLORIMETRIC, true, false);
      await copy.saveAs.png(destination, {}, true);
    } finally {
      await copy.closeWithoutSaving();
    }
    return;
  }
  if (doc.mode === C.DocumentMode.RGB && doc.colorProfileName === "sRGB IEC61966-2.1" && !doc.artboards.length) {
    await doc.saveAs.png(destination, {}, true);
    return;
  }
  // Read the visible composite directly from Photoshop, including empty canvas margins.
  const width = doc.width, height = doc.height;
  const { imageData, sourceBounds } = await imaging.getPixels({
    documentID: doc.id, sourceBounds: { left: 0, top: 0, right: width, bottom: height },
    colorSpace: "RGB", colorProfile: "sRGB IEC61966-2.1", componentSize: 8, applyAlpha: false,
  });
  try {
    const bytes = await imageData.getData({ chunky: true });
    const rgba = new Uint8Array(width * height * 4);
    const n = imageData.components;
    if (n !== 3 && n !== 4) throw Error("Unexpected composite channel count: " + n);
    for (let y = 0; y < imageData.height; y++) {
      for (let x = 0; x < imageData.width; x++) {
        const from = (y * imageData.width + x) * n;
        const to = ((sourceBounds.top + y) * width + sourceBounds.left + x) * 4;
        rgba[to] = bytes[from];
        rgba[to + 1] = bytes[from + 1];
        rgba[to + 2] = bytes[from + 2];
        rgba[to + 3] = n === 4 ? bytes[from + 3] : 255;
      }
    }
    addon.savePixels(destination.nativePath, rgba.buffer, width, height, 4);
  } finally {
    imageData.dispose();
  }
}

async function run() {
  const packed = await fs.getPluginFolder();
  const options = JSON.parse(await (await packed.getEntry("options.json")).read());
  const data = await fs.getDataFolder();
  const runFolder = await data.createFolder("run-" + Date.now());
  const psds = options.generate ? await runFolder.createFolder("psd") : await packed.getEntry("psd");
  const refs = await runFolder.createFolder("reference");
  const exports = await runFolder.createFolder("exports");
  const enlarged = options.scale > 1 ? await runFolder.createFolder("reference-" + options.scale + "x") : null;
  const log = await runFolder.createFile("report.json");
  const inputs = options.cases || Object.keys(recipes);
  const before = Array.from(app.documents, (doc) => doc.id);
  const active = before.length ? app.activeDocument.id : undefined;
  const report = { host: host.version, state: "running", cases: {} };
  const save = () => log.write(JSON.stringify(report, null, 2));
  try {
    await save();
    const addon = await getAddon();
    for (const id of inputs) {
      const result = report.cases[id] = {};
      try {
        let entry;
        if (options.generate) {
          await modal(async () => {
            const doc = await makeDocument(id);
            try {
              entry = await psds.createFile(id + ".psd");
              await recipes[id](doc, psds, entry);
              await doc.saveAs.psd(entry, { layers: true, embedColorProfile: id !== "untagged" });
            } finally {
              await doc.closeWithoutSaving();
            }
          });
        } else {
          entry = await psds.getEntry(id + ".psd");
        }
        await modal(async () => {
          const doc = await app.open(entry);
          if (before.includes(doc.id)) throw Error("Fixture is already open in the user's session");
          try {
            result.canvas = [doc.width, doc.height];
            result.mode = doc.mode;
            result.depth = doc.bitsPerChannel;
            result.ppi = doc.resolution;
            result.profile = doc.colorProfileName;
            result.artboards = doc.artboards.length;
            result.layerComps = doc.layerComps.length;
            result.channels = doc.channels.length;
            if (id === "linked-object") {
              const links = [];
              const tile = await (await psds.getEntry("links")).getEntry("tile.png");
              for (const layer of Array.from(doc.layers).filter((l) => l.kind === "smartObject")) {
                const [d] = await action.batchPlay([{ _obj: "get", _target: [
                  { _property: "smartObject" }, { _ref: "layer", _id: layer.id },
                ] }], {});
                const source = d.smartObject;
                links.push({ file: source.fileReference, linked: source.linked, missing: !!source.linkMissing,
                  besidePSD: !!source.link?._path && addon.sameFile(source.link._path, tile.nativePath) });
              }
              result.links = links;
            }
            try {
              await reference(doc, await refs.createFile(id + ".png"), addon);
              if (enlarged) {
                const copy = await doc.duplicate("PAGX scaled reference", false);
                try {
                  await copy.resizeImage(doc.width * options.scale, doc.height * options.scale);
                  await reference(copy, await enlarged.createFile(id + ".png"), addon);
                } finally { await copy.closeWithoutSaving(); }
              }
            } catch (error) {
              result.referenceError = String(error);
            }
          } finally {
            await doc.closeWithoutSaving();
          }
        });
        const output = await exports.createFile(id + ".pagx");
        result.export = await exportDocument({ kind: "file", entry }, output,
                                              { cancelled: false, progress() {} });
        if (options.roundtrip) {
          result.subHTML = await exportDocument({kind:"file", entry},
            await exports.createFile(id + ".subset.html"), {cancelled:false, progress() {}}, "subhtml");
        }
      } catch (error) {
        result.error = String(error);
        result.stack = error.stack;
      }
      await save();
    }
    report.state = Object.values(report.cases).some((r) => r.error || r.referenceError) ? "failed" : "complete";
  } catch (error) {
    report.state = "failed";
    report.error = String(error);
  } finally {
    if (active !== undefined && Array.from(app.documents).some((d) => d.id === active)) {
      await modal(() => activate(active));
    }
    report.restored = JSON.stringify(before) === JSON.stringify(Array.from(app.documents, (d) => d.id))
      && (active === undefined || app.activeDocument.id === active);
    await save();
  }
}

let running;
function start() {
  if (!running) running = run().finally(() => { running = undefined; });
  return running;
}
entrypoints.setup({ commands: { run: start } });
start();

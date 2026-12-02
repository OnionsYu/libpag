// Developer-only entry point. Stage this alongside the built plugin with prepare_host_test.py.
const { entrypoints, storage } = require("uxp");
const { app, core, imaging, action, constants } = require("photoshop");
const { exportDocument, currentSource } = require("./plugin/export.js");
const fs = storage.localFileSystem;
const modal = (fn) => core.executeAsModal(fn, { commandName: "PAGX 导出回归" });
const { reference } = require("./reference.js");
async function colorLayer(doc, name, color, left, top) {
  const layer = await doc.createPixelLayer({ name });
  const bytes = new Uint8Array(40 * 24 * 4);
  for (let i = 0; i < bytes.length; i += 4) bytes.set(color, i);
  const image = await imaging.createImageDataFromBuffer(bytes, {
    width: 40,
    height: 24,
    components: 4,
    chunky: true,
    colorSpace: "RGB",
    colorProfile: "sRGB IEC61966-2.1",
  });
  try {
    await imaging.putPixels({
      documentID: doc.id,
      layerID: layer.id,
      imageData: image,
      targetBounds: { left, top },
    });
  } finally {
    image.dispose();
  }
  return layer;
}
async function run() {
  const dir = await fs.getDataFolder(),
    report = await dir.createFile("report.json", { overwrite: true });
  const state = { state: "running", cases: {} };
  const save = () => report.write(JSON.stringify(state, null, 2));
  const file = (name) => dir.createFile(name, { overwrite: true });
  const job = { cancelled: false, progress() {} };
  let owned, scratch, entry;
  const before = Array.from(app.documents, (d) => d.id);
  const previous = before.length ? app.activeDocument.id : undefined;
  try {
    await save();
    const addon = await require("pagx-export.uxpaddon");
    const supports = (body) => addon.supportsSVG(Uint8Array.from(
      '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10">' + body + '</svg>',
      ch => ch.charCodeAt(0)).buffer);
    const rect = '<rect class="paint" width="10" height="10"/>';
    if (!supports('<style>.paint {fill:red}</style>' + rect) ||
        supports('<style>rect:hover {fill:red}</style>' + rect) ||
        supports('<style>.paint {fill:url(other.svg#paint)}</style>' + rect) ||
        supports('<image href="other.png"/>') || supports('<foreignObject/>'))
      throw Error("置入 SVG 的静态支持判定错误");
    async function subHTML(source, name) {
      const html = await file(name + ".subset.html");
      const result = await exportDocument(source, html, job, "subhtml");
      const roundtrip = await file(name + "-roundtrip.pagx");
      const warnings = addon.exportSubset(html.nativePath, roundtrip.nativePath);
      if (warnings.length) throw Error(warnings.join("\n"));
      return result;
    }
    const packed = await (await fs.getPluginFolder()).getEntry("test-fixture.psd");
    scratch = await (await fs.getTemporaryFolder()).createFolder("host-test-" + Date.now());
    entry = await packed.copyTo(scratch);
    state.cases.fromFile = await exportDocument(
      { kind: "file", entry },
      await file("file.pagx"),
      job,
    );
    state.cases.fileSubHTML = await subHTML({ kind: "file", entry }, "file");
    state.afterFile = Array.from(app.documents, (d) => d.id);
    if (JSON.stringify(before) !== JSON.stringify(state.afterFile))
      throw Error("File export left a document open");
    await save();
    await modal(async () => {
      owned = await app.open(entry);
    });
    state.cases.current = await exportDocument(currentSource(), await file("current.pagx"), job);
    await modal(async () => reference(owned, await file("reference.png"), addon));
    await modal(async () => {
      owned.layers[0].visible = false;
    });
    state.cases.modified = await exportDocument(
      { kind: "file", entry },
      await file("modified.pagx"),
      job,
    );
    if (!state.cases.modified.reused || owned.layers[0].visible)
      throw Error("Did not reuse modified document");
    state.cases.modifiedSubHTML = await subHTML({ kind: "file", entry }, "modified");
    await modal(async () => reference(owned, await file("modified-reference.png"), addon));
    await modal(async () => {
      await owned.closeWithoutSaving();
      owned = undefined;
    });
    await modal(async () => {
      owned = await app.createDocument({
        width: 260,
        height: 110,
        resolution: 72,
        mode: constants.NewDocumentMode.RGB,
        depth: 8,
        profile: "sRGB IEC61966-2.1",
        fill: "transparent",
        name: "PAGX test",
      });
      await owned.createTextLayer({
        name: "可编辑标题",
        contents: "PAGX Title",
        fontName: "ArialMT",
        fontSize: 24,
        position: { x: 24, y: 50 },
      });
    });
    state.cases.unsaved = await exportDocument(currentSource(), await file("unsaved.pagx"), job);
    state.cases.unsavedSubHTML = await subHTML(currentSource(), "unsaved");
    await modal(async () => reference(owned, await file("unsaved-reference.png"), addon));
    const cancelled = await file("cancel.pagx");
    await cancelled.write("previous");
    // Cancel after opening the selected PSD so that restoration and temporary-document cleanup run.
    const cancelOnRead = {
      cancelled: false,
      progress() {
        this.cancelled = true;
      },
    };
    let interrupted = false;
    try {
      await exportDocument({ kind: "file", entry }, cancelled, cancelOnRead);
    } catch (error) {
      interrupted = String(error).includes("已取消导出");
    }
    if (
      !interrupted ||
      app.activeDocument.id !== owned.id ||
      app.documents.length !== before.length + 1
    )
      throw Error("Cancellation did not restore the open documents");
    if ((await cancelled.read()) !== "previous")
      throw Error("Cancelled task replaced existing file");
    const cancelledHTML = await file("cancel.subset.html");
    await cancelledHTML.write("previous HTML");
    const cancelOnWrite = {
      cancelled: false,
      progress(message) { this.cancelled = message === "正在写入 subHTML"; },
    };
    try {
      await exportDocument(currentSource(), cancelledHTML, cancelOnWrite, "subhtml");
      throw Error("Expected cancellation before writing subHTML");
    } catch (error) {
      if (!String(error).includes("已取消导出")) throw error;
    }
    if ((await cancelledHTML.read()) !== "previous HTML")
      throw Error("Cancelled task replaced existing subHTML");
    await modal(async () => {
      await owned.closeWithoutSaving();
      owned = undefined;
    });
    await modal(async () => {
      owned = await app.createDocument({
        width: 240,
        height: 100,
        resolution: 72,
        mode: constants.NewDocumentMode.RGB,
        depth: 8,
        profile: "sRGB IEC61966-2.1",
        fill: "transparent",
        name: "PAGX artboards",
      });
      for (const [name, left, top] of [
        ["画板 A", -60, 15],
        ["画板 B", 120, -25],
      ]) {
        const [result] = await action.batchPlay(
          [
            {
              _obj: "make",
              _target: [{ _ref: "artboardSection" }],
              name,
              artboardRect: {
                _obj: "classFloatRect",
                left,
                top,
                right: left + 100,
                bottom: top + 70,
              },
              _options: { dialogOptions: "dontDisplay" },
            },
          ],
          {},
        );
        if (result._obj === "error") throw Error(result.message);
      }
      if (owned.artboards.length !== 2) throw Error("Expected two Photoshop artboards");
    });
    const artboardCanvas = [owned.width, owned.height];
    await modal(async () => reference(owned, await file("artboards-reference.png"), addon));
    state.cases.artboards = await exportDocument(
      currentSource(),
      await file("artboards.pagx"),
      job,
    );
    if (owned.width !== artboardCanvas[0] || owned.height !== artboardCanvas[1])
      throw Error("Export changed the unsaved artboard canvas dimensions");
    await modal(async () => {
      await owned.closeWithoutSaving();
      owned = undefined;
    });
    await modal(async () => {
      owned = await app.createDocument({
        width: 80,
        height: 50,
        resolution: 72,
        mode: constants.NewDocumentMode.RGB,
        depth: 8,
        profile: "sRGB IEC61966-2.1",
        fill: "transparent",
        name: "PAGX alpha",
      });
      await colorLayer(owned, "基底", [197, 7, 24, 156], -6, 4);
      const top = await colorLayer(owned, "剪贴层", [8, 50, 233, 180], 16, 14);
      top.isClippingMask = true;
      top.opacity = 75;
    });
    state.cases.clipped = await exportDocument(currentSource(), await file("clipped.pagx"), job);
    state.cases.clippedSubHTML = await subHTML(currentSource(), "clipped");
    await modal(async () => reference(owned, await file("clipped-reference.png"), addon));
    await modal(async () => {
      await owned.closeWithoutSaving();
      owned = undefined;
      owned = await app.createDocument({
        width: 140,
        height: 60,
        resolution: 72,
        mode: constants.NewDocumentMode.RGB,
        profile: "sRGB IEC61966-2.1",
        depth: 16,
        fill: "white",
        name: "PAGX 16 bit",
      });
      if (owned.bitsPerChannel !== constants.BitsPerChannelType.SIXTEEN)
        throw Error("Expected 16 bit");
      // A native 16-bit white document exercises the sRGB composite path.
    });
    state.cases.sixteen = await exportDocument(currentSource(), await file("sixteen.pagx"), job);
    await modal(async () => reference(owned, await file("sixteen-reference.png"), addon));
    state.state = "passed";
  } catch (e) {
    state.state = "failed";
    state.error = String(e);
    state.stack = e.stack;
  } finally {
    if (owned)
      await modal(async () => {
        await owned.closeWithoutSaving();
      });
    if (entry) await entry.delete();
    if (scratch) await scratch.delete();
    state.finalDocuments = Array.from(app.documents, (d) => d.id);
    state.restored =
      previous === undefined ? !app.documents.length : app.activeDocument.id === previous;
    if (JSON.stringify(before) !== JSON.stringify(state.finalDocuments) || !state.restored)
      state.state = "failed";
    await save();
  }
}
entrypoints.setup({ commands: { check: run } });
run();

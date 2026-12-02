const bounds = { left: 0, top: 0, right: 8, bottom: 6 };
const original = { id: 1, title: "Original" };
const selected = { id: 2, title: "Design", path: "/design.psd" };
const destination = { name: "design.PAGX", nativePath: "/design.PAGX" };

function setup() {
  jest.resetModules();
  const ctx = {
    hostControl: { registerAutoCloseDocument: jest.fn() },
    reportProgress: jest.fn(),
  };
  const app = { documents: [original], activeDocument: original, open: jest.fn(async () => {
    app.documents.push(selected);
    return selected;
  }) };
  const addon = {
    exportSubset: jest.fn(() => ["font fallback"]),
    writeSubHTML: jest.fn(),
    sameFile: (a, b) => a === b,
  };
  const file = { nativePath: "/temp/scene.subset.html", write: jest.fn(), delete: jest.fn() };
  const asset = { delete: jest.fn() };
  const assets = { isFolder: true, getEntries: () => [asset], delete: jest.fn() };
  const temp = {
    isFolder: true, getEntries: () => [assets, file], delete: jest.fn(),
    createFolder: jest.fn(async () => assets), createFile: jest.fn(async () => file),
  };
  const storage = { getTemporaryFolder: jest.fn(async () => ({ createFolder: async () => temp })) };
  const job = { cancelled: false, progress: jest.fn() };
  const host = {
    ps: { app, core: { executeAsModal: jest.fn(async callback => callback(ctx)) } },
    storage, getAddon: jest.fn(async () => addon),
    activate: jest.fn(async id => { app.activeDocument = app.documents.find(doc => doc.id === id); }),
    check: job => { if (job.cancelled) throw new Error("已取消导出"); },
    readDocument: jest.fn(async () => ({
      width: 8, height: 6, resolution: 72,
      layers: [{ id: 4, name: "A & B", bounds, contentBounds: bounds, visible: true,
        opacity: 1, fillOpacity: 1, blend: "normal", content: { kind: "appearance", reason: "filter" } }],
    })),
    capture: jest.fn(async (_doc, _snapshot, _layer, folder) => ({
      src: folder ? "assets/4.png" : "data:image/png;base64,AAAA", bounds,
    })),
  };
  const color = { vectorColorCopy: jest.fn() };
  jest.doMock("../dist/plugin/host", () => host);
  jest.doMock("../dist/plugin/color", () => color);
  const api = require("../dist/plugin/export");
  return { ...api, host, ctx, app, addon, file, asset, assets, temp, storage, job, color };
}

test("a newly opened PSD exports escaped layer names and relative assets, then restores the original", async () => {
  const { exportDocument, host, ctx, app, addon, file, asset, assets, temp, job } = setup();
  const entry = { nativePath: selected.path };
  const result = await exportDocument({ kind: "file", entry }, destination, job);
  expect(result).toEqual({ layers: ["A & B · filter"], warnings: ["font fallback"], reused: false });
  expect(ctx.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(2);
  expect(host.readDocument.mock.calls[0][4]).toBe(entry);
  expect(host.capture.mock.calls[0][3]).toBe(assets);
  expect(file.write.mock.calls[0][0]).toContain('src="assets/4.png"');
  expect(file.write.mock.calls[0][0]).toContain('name="A &amp; B"');
  expect(addon.exportSubset).toHaveBeenCalledWith(file.nativePath, destination.nativePath);
  expect(app.activeDocument).toBe(original);
  for (const item of [file, asset, assets, temp]) expect(item.delete).toHaveBeenCalledTimes(1);
});

test("subHTML reuses the edited open PSD and embeds raster data from its normalized copy", async () => {
  const { exportDocument, app, host, addon, color, ctx, storage, job } = setup();
  const cloud = { get path() { throw new Error("cloud document"); } };
  const copy = { id: 3 };
  app.documents.push(cloud, selected, copy);
  color.vectorColorCopy.mockResolvedValue(copy);
  const target = { name: "Saved.HTML", nativePath: "/Saved.HTML" };
  const result = await exportDocument({ kind: "file", entry: { nativePath: selected.path } }, target, job, "subhtml");
  expect(result.reused).toBe(true);
  expect(app.open).not.toHaveBeenCalled();
  expect(ctx.hostControl.registerAutoCloseDocument).not.toHaveBeenCalled();
  expect(host.readDocument.mock.calls[0][0]).toBe(copy);
  expect(host.readDocument.mock.calls[0][4]).toBeUndefined();
  expect(addon.writeSubHTML).toHaveBeenCalledWith(target.nativePath, expect.stringContaining("data:image/png;base64,AAAA"));
  expect(storage.getTemporaryFolder).not.toHaveBeenCalled();
});

test("source selection and extension validation report invalid or closed documents", async () => {
  const { currentSource, exportDocument, app, host, job } = setup();
  expect(currentSource()).toEqual({ kind: "current", id: 1 });
  app.documents = [];
  expect(currentSource()).toBeUndefined();
  const source = { kind: "current", id: 9 };
  await expect(exportDocument(source, { name: "wrong.txt" }, job)).rejects.toThrow(".pagx");
  expect(host.getAddon).not.toHaveBeenCalled();
  await expect(exportDocument(source, destination, job)).rejects.toThrow("源文档已关闭");
  expect(host.capture).not.toHaveBeenCalled();
});

test("cancelled modal restores the active document in a fresh scope before releasing temporary assets", async () => {
  const { exportDocument, app, host, ctx, job, temp, addon } = setup();
  app.documents.push(selected);
  host.capture.mockImplementation(async () => { ctx.isCancelled = true; ctx.onCancel(); });
  await expect(exportDocument({ kind: "current", id: 2 }, destination, job)).rejects.toThrow("已取消");
  expect(app.activeDocument).toBe(original);
  expect(host.ps.core.executeAsModal).toHaveBeenCalledTimes(2);
  expect(temp.delete).toHaveBeenCalledTimes(1);
  expect(addon.exportSubset).not.toHaveBeenCalled();
});

test("a cleanup failure is reported alongside successful export warnings", async () => {
  const { exportDocument, job, temp } = setup();
  temp.delete.mockRejectedValue(new Error("busy"));
  const warn = jest.spyOn(console, "warn").mockImplementation(() => {});
  try {
    const result = await exportDocument({ kind: "current", id: 1 }, destination, job);
    expect(result.warnings).toEqual(["font fallback", expect.stringContaining("busy")]);
    expect(warn).toHaveBeenCalledWith(result.warnings[1]);
  } finally {
    warn.mockRestore();
  }
});

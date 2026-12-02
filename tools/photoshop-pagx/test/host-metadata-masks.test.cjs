const { writePsdBuffer } = require("ag-psd");
const reader = require("../vendor/psd.cjs");
jest.mock("../dist/vendor/ag-psd.js", () => require("../vendor/psd.cjs"), { virtual: true });
jest.mock("photoshop", () => ({ action: { batchPlay: jest.fn() } }), { virtual: true });
jest.mock("uxp", () => ({ storage: {
  formats: { binary: "binary" }, localFileSystem: { getTemporaryFolder: jest.fn() },
} }), { virtual: true });
jest.mock("../dist/plugin/host", () => ({ activate: jest.fn() }));

const { action } = require("photoshop");
const { storage } = require("uxp");
const { activate } = require("../dist/plugin/host");
const { readMetadata } = require("../dist/plugin/metadata");
const { independentMasks } = require("../dist/plugin/masks");
const { readClipBase } = require("../dist/plugin/clipping");

const bounds = { left: 0, top: 0, right: 2, bottom: 1 };
const rgba = [10, 20, 30, 128, 90, 100, 110, 255];
const image = (bytes) => ({ width: 2, height: 1, data: Uint8ClampedArray.from(bytes) });
const addon = {
  pixelsToDataURI: (buffer, w, h, channels) => {
    expect(buffer.byteLength).toBe(w * h * channels);
    return Buffer.from(buffer).toString("hex");
  },
  combinePaths: jest.fn(),
};
const ctx = () => ({ hostControl: { registerAutoCloseDocument: jest.fn() } });
const raw = { kind: "pixels" };
const base = { bounds, fillOpacity: 1, content: raw };
const maskDesc = { hasUserMask: true };
const readMask = (layer, desc, content, path) =>
  independentMasks(layer, desc, path, content, bounds, 72, addon);
const singlePath = { pathContents: { pathComponents: [{
  shapeOperation: { _value: "add" },
  subpathListKey: [{ points: [
    { anchor: { horizontal: 0, vertical: 0 } }, { anchor: { horizontal: 2, vertical: 1 } },
  ] }],
}] } };

afterEach(() => { jest.restoreAllMocks(); jest.clearAllMocks(); });

test("original PSD retains nested layer IDs and separates mask intensity, source RGB and alpha", async () => {
  const bytes = writePsdBuffer({ width: 2, height: 1, children: [{
    id: 5, name: "group", children: [{
      id: 7, name: "strip", imageData: image(rgba),
      mask: { defaultColor: 0, imageData: image([64, 64, 64, 255, 200, 200, 200, 255]) },
    }],
  }] });
  const original = { read: jest.fn().mockResolvedValue(bytes) };
  const meta = await readMetadata({}, ctx(), original);
  expect(original.read).toHaveBeenCalledWith({ format: "binary" });
  expect([...meta.layers.keys()]).toEqual([5, 7]);
  const layer = meta.layers.get(7);
  expect(readMask(layer, maskDesc, raw)).toEqual({
    content: { kind: "image", src: "0a141e805a646eff", bounds },
    masks: [{ src: "ffffff40ffffffc8", bounds, background: 0, density: 1, feather: 0 }],
  });
  expect(readClipBase(base, layer, addon)).toEqual({
    opaque: { kind: "image", src: "0a141eff5a646eff", bounds },
    mask: { src: "ffffff80ffffffff", bounds, background: 0, density: 1, feather: 0 },
  });
  expect(Array.from(reader.getLayerImageData(layer).data)).toEqual(rgba);
});

function metadataCopy() {
  const temporary = { read: jest.fn(), delete: jest.fn() };
  storage.localFileSystem.getTemporaryFolder.mockResolvedValue({
    createFile: jest.fn().mockResolvedValue(temporary),
  });
  const makeStack = (id) => [{
    id, kind: "group", name: "board",
    layers: [{ id: id + 1, kind: "pixel", name: "child" }],
  }];
  const copy = {
    id: 10, layers: makeStack(40), saveAs: { psd: jest.fn() }, closeWithoutSaving: jest.fn(),
  };
  const doc = {
    id: 1, artboards: [{ id: 4 }], layers: makeStack(4), duplicate: jest.fn().mockResolvedValue(copy),
  };
  const rect = { left: 2, top: 1, right: 4, bottom: 2 };
  const child = {
    id: 41, ...rect, mask: { ...rect }, realMask: { ...rect },
    placedLayer: { transform: [2, 1, 4, 2], nonAffineTransform: [2, 1, 4, 2] },
  };
  const filter = { id: "f", ...rect, extra: { ...rect } };
  const psd = {
    children: [{ id: 40, artboard: { rect }, children: [child] }],
    patterns: [{ id: "p" }], linkedFiles: [{ id: "l" }], filterEffectsMasks: [filter],
    imageResources: { globalAngle: 73 },
  };
  jest.spyOn(reader, "readPsd").mockReturnValue(psd);
  const translated = { left: -3, top: 11, right: -1, bottom: 12 };
  action.batchPlay.mockResolvedValue([{ artboard: { artboardRect: translated } }]);
  return { temporary, copy, doc, translated, psd };
}

test("temporary PSD metadata is rebased from saved artboard space into the live document", async () => {
  const { temporary, copy, doc, translated } = metadataCopy();
  jest.spyOn(reader, "textEditors").mockImplementation(() => { throw Error("no engine data"); });
  const context = ctx();
  const meta = await readMetadata(doc, context);
  expect([...meta.layers.keys()]).toEqual([4, 5]);
  expect(meta.layers.get(5)).toMatchObject({
    ...translated, mask: translated, realMask: translated,
    placedLayer: { transform: [-3, 11, -1, 12], nonAffineTransform: [-3, 11, -1, 12] },
  });
  expect(meta.filterMasks.get("f")).toMatchObject({ ...translated, extra: translated });
  expect(meta.patterns.get("p")).toEqual({ id: "p" });
  expect(meta.files.get("l")).toEqual({ id: "l" });
  expect(meta.globalAngle).toBe(73);
  expect(meta.editors).toEqual([]);
  expect(copy.saveAs.psd).toHaveBeenCalledWith(temporary, { layers: true, embedColorProfile: true }, true);
  expect(context.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(copy.id);
  expect(copy.closeWithoutSaving).toHaveBeenCalledTimes(1);
  expect(temporary.delete).toHaveBeenCalledTimes(1);
  expect(activate).toHaveBeenCalledWith(doc.id);
});

test.each([
  ["missing copied layer", ({ copy }) => { copy.layers[0].layers = []; }, /结构不匹配/],
  ["reordered copy", ({ copy }) => { copy.layers[0].name = "other"; }, /顺序不匹配/],
  ["missing saved artboard", ({ psd }) => { delete psd.children[0].artboard; }, /缺少画板坐标/],
  ["missing live artboard", () => action.batchPlay.mockResolvedValue([{}]), /无法定位/],
  ["resized artboard", () => action.batchPlay.mockResolvedValue([{ artboard: { artboardRect: { ...bounds, right: 3 } } }]), /变换不一致/],
])("%s rejects metadata and cleans up the temporary document", async (_, arrange, error) => {
  const state = metadataCopy();
  arrange(state);
  await expect(readMetadata(state.doc, ctx())).rejects.toThrow(error);
  expect(state.copy.closeWithoutSaving).toHaveBeenCalled();
  expect(state.temporary.delete).toHaveBeenCalled();
  expect(activate).toHaveBeenCalledWith(1);
});

test("metadata cleanup restores the active document even if closing the duplicate fails", async () => {
  const { doc, copy, temporary } = metadataCopy();
  copy.closeWithoutSaving.mockRejectedValue(Error("close"));
  await expect(readMetadata(doc, ctx())).rejects.toThrow("close");
  expect(temporary.delete).toHaveBeenCalledTimes(1);
  expect(activate).toHaveBeenCalledWith(doc.id);
});

test("real mask and vector path keep independent densities, feathers and bounds", () => {
  const raster = jest.spyOn(reader, "getLayerRealMaskImageData").mockReturnValue(image(rgba));
  const layer = {
    mask: { userMaskDensity: 0.3, userMaskFeather: 2 },
    realMask: { left: 6, top: 2, defaultColor: 255 }, vectorMask: {},
  };
  const text = { kind: "text" };
  const masked = readMask(layer, { ...maskDesc, hasVectorMask: true, vectorMaskDensity: 51,
    vectorMaskFeather: 1 }, text, singlePath);
  expect(masked.content).toBe(text);
  expect(masked.masks).toEqual([
    { geometry: expect.objectContaining({ d: "M0 0 L2 1" }), density: 0.2, feather: 1 },
    { src: "ffffff0affffff5a", bounds: { left: 6, top: 2, right: 8, bottom: 3 },
      background: 255, density: 0.3, feather: 2 },
  ]);
  expect(raster).toHaveBeenCalledWith(layer);
});

test("invalid or disabled mask channels and inconsistent source bounds fall back to Photoshop", () => {
  const layer = { ...bounds, mask: {} };
  expect(readMask(layer, { hasVectorMask: true }, raw)).toBeUndefined();
  expect(readMask(layer, { hasVectorMask: true }, raw, singlePath)).toBeUndefined();
  expect(readMask(layer, { ...maskDesc, userMaskEnabled: false }, raw)).toBeUndefined();
  expect(readMask({}, maskDesc, raw)).toBeUndefined();
  expect(readMask({ mask: { fromVectorData: true } }, maskDesc, raw)).toBeUndefined();
  const channel = jest.spyOn(reader, "getLayerMaskImageData").mockReturnValue(image([0]));
  expect(readMask(layer, maskDesc, raw)).toBeUndefined();
  channel.mockReturnValue(image(rgba));
  jest.spyOn(reader, "getLayerImageData").mockReturnValue({ ...image(rgba), height: 2 });
  expect(readMask(layer, maskDesc, raw)).toBeUndefined();
  expect(readMask(layer, maskDesc, { kind: "appearance" })).toBeUndefined();
});

test("a solid or opaque gradient clipping base preserves geometry and local paint extent", () => {
  const path = { kind: "path", d: "M0 0 L2 1", fill: "#aabbcc" };
  for (const fill of [path.fill, { kind: "radial", stops: [{ alpha: 1 }] }]) {
    const content = { ...path, fill };
    const clipped = readClipBase({ ...base, content }, {}, addon);
    expect(clipped.mask.geometry).toBe(content);
    expect(clipped.mask.origin).toEqual({ x: 0, y: 0 });
    expect(clipped.opaque).toMatchObject({ primitive: { type: "rect", bounds }, fill });
  }
  for (const fill of ["none", { kind: "pattern" }, { kind: "linear", stops: [{ alpha: 0.5 }] }])
    expect(readClipBase({ ...base, content: { ...path, fill } }, {}, addon)).toBeUndefined();
});

test.each([
  { effects: true }, { masks: [{}] }, { content: { kind: "path", effects: {} } },
  { userMask: true }, { fillOpacity: 0.5 }, { backdropDependent: true }, { vectorMask: true },
])("clipping retains Photoshop compositing when the base has %j", (override) => {
  expect(readClipBase({ ...base, ...override }, {}, addon)).toBeUndefined();
});

test("inverted vector mask combines its contour with the full canvas", () => {
  addon.combinePaths.mockReturnValueOnce("M0 0H2V1Z");
  const group = { kind: "group", children: [] };
  const mask = readMask({ vectorMask: { invert: true } }, { hasVectorMask: true }, group, singlePath);
  expect(addon.combinePaths).toHaveBeenCalledWith("union evenodd M0 0 L2 1\nxor nonzero M0 0H2V1H0Z");
  expect(mask).toMatchObject({ content: group, masks: [{ density: 1, feather: 0,
    geometry: { d: "M0 0H2V1Z", rule: "nonzero" } }] });
});

test("an empty clipping base cannot supply an image matte", () => {
  jest.spyOn(reader, "getLayerImageData").mockReturnValue({ width: 0, height: 0 });
  expect(readClipBase(base, {}, addon)).toBeUndefined();
});

test("a second artboard with a different live offset invalidates the copied coordinate space", async () => {
  const { doc, copy, psd } = metadataCopy();
  doc.artboards.push({ id: 6 });
  doc.layers.push({ id: 6, kind: "group", name: "another", layers: [] });
  copy.layers.push({ id: 42, kind: "group", name: "another", layers: [] });
  psd.children.push({ id: 42, artboard: { rect: bounds } });
  action.batchPlay.mockResolvedValueOnce([{ artboard: { artboardRect: { left: 2, top: 1, right: 4, bottom: 2 } } }])
    .mockResolvedValueOnce([{ artboard: { artboardRect: { ...bounds, top: 2, bottom: 3 } } }]);
  await expect(readMetadata(doc, ctx())).rejects.toThrow(/变换不一致/);
});

test("cancelled metadata reads leave the registered document to host autoclose and delete their temporary file", async () => {
  const { doc, copy, temporary, psd } = metadataCopy();
  delete psd.filterEffectsMasks[0].extra;
  psd.children.push({ id: 999, name: "extra" });
  const meta = await readMetadata(doc, { ...ctx(), isCancelled: true });
  expect(meta.layers.has(999)).toBe(false);
  expect(copy.closeWithoutSaving).not.toHaveBeenCalled();
  expect(activate).not.toHaveBeenCalled();
  expect(temporary.delete).toHaveBeenCalledTimes(1);
});

test("saved artboards at the live origin preserve pixel bounds and placement quads", async () => {
  const { doc, psd } = metadataCopy();
  const rect = psd.children[0].artboard.rect;
  action.batchPlay.mockResolvedValue([{ artboard: { artboardRect: rect } }]);
  const meta = await readMetadata(doc, ctx());
  expect(meta.layers.get(5)).toMatchObject({ ...rect, placedLayer: { transform: [2, 1, 4, 2] } });
});

test("empty PSDs have no indexed layers and use Photoshop's default lighting angle", async () => {
  jest.spyOn(reader, "readPsd").mockReturnValue({});
  const meta = await readMetadata({}, ctx(), { read: jest.fn() });
  expect(meta.layers.size).toBe(0);
  expect(meta.globalAngle).toBe(120);
});

test("translated documents without filter masks still rebase saved layer bounds", async () => {
  const { doc, psd, translated } = metadataCopy();
  delete psd.filterEffectsMasks;
  const meta = await readMetadata(doc, ctx());
  expect(meta.filterMasks.size).toBe(0);
  expect(meta.layers.get(5)).toMatchObject(translated);
});

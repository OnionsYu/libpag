jest.mock("photoshop", () => ({
  action: { batchPlay: jest.fn() }, imaging: { getPixels: jest.fn() }, app: { documents: [] },
  constants: { DocumentMode: { RGB: "RGB", INDEXEDCOLOR: "Index" }, BitsPerChannelType: { EIGHT: 8 } },
}), { virtual: true });
jest.mock("uxp", () => ({ storage: { formats: { binary: "binary" }, localFileSystem: {} } }), { virtual: true });
jest.mock("pagx-export.uxpaddon", () => ({ hasFont: jest.fn() }), { virtual: true });
jest.mock("../dist/plugin/metadata", () => ({ readMetadata: jest.fn() }));
jest.mock("../dist/plugin/smart", () => ({ readInstance: jest.fn() }));
jest.mock("../dist/plugin/color", () => ({ convertedComposite: jest.fn() }));
jest.mock("../dist/plugin/outline", () => ({ printOutline: jest.fn() }));
jest.mock("../dist/plugin/gradient", () => ({ sampleGradient: jest.fn() }));
jest.mock("../dist/vendor/ag-psd.js", () => require("../vendor/psd.cjs"), { virtual: true });

const { capture, check, getAddon, readDocument, activate, ps } = require("../dist/plugin/host");
const { readMetadata } = require("../dist/plugin/metadata");
const { readInstance } = require("../dist/plugin/smart");
const { printOutline } = require("../dist/plugin/outline");
const { sampleGradient } = require("../dist/plugin/gradient");
const { convertedComposite } = require("../dist/plugin/color");
const reader = require("../vendor/psd.cjs");
const bounds = { left: 0, top: 1, right: 2, bottom: 3 };
const extent = { left: 0, top: 0, right: 10, bottom: 10 };
const doc = layers => ({ id: 10, width: 10, height: 10, resolution: 72, layers, mode: "RGB",
  bitsPerChannel: 8, colorProfileName: "sRGB IEC61966-2.1" });
const job = () => ({ cancelled: false });
const context = () => ({ hostControl: { registerAutoCloseDocument: jest.fn() } });
function layer(id, kind, descriptor = {}, overrides = {}) {
  return { id, name: "layer " + id, kind, visible: true, opacity: 100, fillOpacity: 100, blendMode: "normal",
    bounds, boundsNoEffects: bounds, descriptor, ...overrides };
}
function documentReader(layers) {
  const flat = layers.flatMap(l => [l, ...(l.layers || [])]);
  ps.action.batchPlay.mockImplementation(async ([command]) => {
    const id = command._target.find(ref => ref._ref === "layer")._id;
    const l = flat.find(item => item.id === id);
    return [command._obj === "get" ? l.path || { _obj: "error" } : l.descriptor];
  });
  const meta = { layers: new Map(flat.map(l => [l.id, l.metadata || {}])), files: new Map(),
    filterMasks: new Map(), patterns: new Map(), editors: [], globalAngle: 120 };
  readMetadata.mockResolvedValue(meta);
  const addon = { hasFont: jest.fn().mockReturnValue(true), combinePaths: jest.fn(),
    pixelsToDataURI: (b) => Buffer.from(b).toString("hex") };
  const source = doc(layers);
  return { source, meta, addon, read: () => readDocument(source, addon, job(), context()) };
}
afterEach(() => {
  jest.restoreAllMocks();
  jest.resetAllMocks();
  ps.app.documents = [];
  delete ps.app.activeDocument;
});

test("activation selects only a different open document and propagates action errors", async () => {
  expect(await getAddon()).toBe(require("pagx-export.uxpaddon"));
  await activate(3);
  ps.app.documents = [{ id: 1 }, { id: 3 }];
  ps.app.activeDocument = ps.app.documents[0];
  await activate(1);
  expect(ps.action.batchPlay).not.toHaveBeenCalled();
  ps.action.batchPlay.mockResolvedValueOnce([{}]).mockResolvedValueOnce([{ _obj: "error", message: "closed" }])
    .mockResolvedValueOnce([]);
  await activate(3);
  expect(ps.action.batchPlay).toHaveBeenCalledWith([{ _obj: "select", _target: [{ _ref: "document", _id: 3 }] }], {});
  await expect(activate(3)).rejects.toThrow("closed");
  await expect(activate(3)).rejects.toThrow(/未返回/);
});

test("host cancellation latches the export job before layer reads", async () => {
  const current = job();
  await expect(readDocument(doc([layer(1, "pixel")]), {}, current, { isCancelled: true })).rejects.toThrow(/取消/);
  expect(current.cancelled).toBe(true);
  expect(() => check(current)).toThrow(/取消/);
  expect(ps.action.batchPlay).not.toHaveBeenCalled();
});

test.each([
  { mode: "CMYK" }, { bitsPerChannel: 16 }, { colorProfileName: "Adobe RGB" }, { colorProfileName: "" },
])("source %j uses the color-managed composite before reading layer descriptors", async (settings) => {
  const source = Object.assign(doc([layer(1, "pixel")]), settings);
  const result = await readDocument(source, {}, job(), context());
  expect(result).toMatchObject({ layers: [], compositeReason: expect.stringMatching(/sRGB 8/) });
  expect(ps.action.batchPlay).not.toHaveBeenCalled();
});

test("artboard nodes retain paint order, background bounds and cross-layer blend dependencies", async () => {
  const base = layer(1, "pixel", {}, { opacity: 75, metadata: { ...bounds } });
  const clipped = layer(2, "pixel", { group: true, blendRange: [{ destBlackMin: 1 }] });
  const board = layer(3, "group", { artboardEnabled: true,
    artboard: { artboardRect: extent, artboardBackgroundType: 4, color: { red: 18, grain: 52, blue: 86 } } },
    { layers: [clipped, base] });
  const adjustment = layer(4, "inversion", { layerKind: 2, hasUserMask: true, mode: { _value: "normal" } },
    { metadata: { mask: { defaultColor: 255, left: 0, right: 0, top: 0, bottom: 0 }, adjustment: { type: "invert" } } });
  const unknown = layer(5, "custom", { channelRestrictions: ["red"] });
  jest.spyOn(reader, "getLayerImageData").mockReturnValue({ width: 2, height: 2,
    data: new Uint8Array(16).fill(100) });
  const s = documentReader([unknown, adjustment, board]);
  const result = await s.read();
  expect(result.layers.map(l => l.id)).toEqual([3, 4, 5]);
  const [group, invert, custom] = result.layers;
  expect(group).toMatchObject({ bounds: extent, content: { artboard: { background: "#123456" } } });
  expect(group.content.children).toMatchObject([
    { id: 1, opacity: 0.75, clipBase: { opaque: { kind: "image" }, mask: { density: 1 } } },
    { id: 2, clipped: true, backdropDependent: true },
  ]);
  expect(invert.content).toEqual({ kind: "adjustment", invert: true });
  expect(custom).toMatchObject({ backdropDependent: true, content: { kind: "appearance", reason: expect.stringContaining("custom") } });
  expect(readMetadata).toHaveBeenCalledTimes(1);
});

const color = { red: 1, grain: 2, blue: 3 };
const shape = { _obj: "solidColorLayer", color };
const gradient = { _obj: "gradientLayer", gradient: { name: "G" }, type: { _value: "linear" } };
const stops = [{ offset: 0, color: "#fff", alpha: 1 }, { offset: 1, color: "#000", alpha: 1 }];
const path = { pathContents: { pathComponents: [{ shapeOperation: { _value: "add" }, subpathListKey: [{
  points: [{ anchor: { horizontal: 0, vertical: 1 } }, { anchor: { horizontal: 2, vertical: 3 } }],
}] }] } };
test.each([true, false])("shape fill visibility %s controls the number of printable dashed outlines", async fillEnabled => {
  const filled = layer(1, "solidColor", { adjustment: [shape], pathBounds: { pathBounds: bounds },
    layerFXVisible: true, layerEffects: { overlay: { ...gradient, _obj: "gradientFill", enabled: true } } },
    { fillOpacity: 70 });
  const ramp = layer(2, "gradientFill", { adjustment: [gradient] });
  const tile = layer(3, "pattern", { adjustment: [{ _obj: "patternLayer", pattern: { ID: "tile" } }] });
  const dashed = layer(4, "solidColor", { fillEnabled, adjustment: [shape], AGMStrokeStyleInfo: {
    strokeEnabled: true, strokeStyleContent: shape, strokeStyleLineWidth: 2,
    strokeStyleLineAlignment: { _value: "strokeStyleAlignInside" }, strokeStyleLineCapType: { _value: "strokeStyleButtCap" },
    strokeStyleLineJoinType: { _value: "strokeStyleRoundJoin" }, strokeStyleLineDashSet: [2, 3],
  } });
  const soft = layer(5, "solidColor", { adjustment: [shape], hasVectorMask: true, vectorMaskDensity: 153 },
    { metadata: { vectorMask: {} }, path });
  const s = documentReader([soft, dashed, tile, ramp, filled]);
  s.meta.patterns.set("tile", { bounds: { w: 1, h: 1 }, data: Uint8Array.from([1, 2, 3, 4]) });
  sampleGradient.mockResolvedValue(stops);
  printOutline.mockResolvedValue({ d: "M1 2 L3 4", rule: "evenodd" });
  const result = await s.read();
  expect(result.layers).toMatchObject([
    { effects: false, fillOpacity: 1, content: { fill: "#010203", effects: { fillOpacity: 0.7,
      overlays: [{ color: { kind: "linear", stops } }] } } },
    { content: { fill: { kind: "linear", stops } } },
    { content: { fill: { kind: "pattern", src: "01020304" } } },
    { content: { stroke: { align: "inside", outline: { d: "M1 2 L3 4" } } } },
    { masks: [{ density: 0.6, geometry: { d: "M0 0 L2 2" } }] },
  ]);
  expect(sampleGradient).toHaveBeenCalledTimes(1);
  expect(printOutline.mock.calls[0][3]).toBe(fillEnabled ? 2 : 1);
});

function textDescriptor(type) {
  const percent = { _unit: "percentUnit", _value: 20 };
  return { textKey: "ok", textShape: [{ char: { _value: type } }],
    textClickPoint: { horizontal: percent, vertical: percent },
    textStyleRange: [{ from: 0, to: 2, textStyle: { fontName: "Arial", size: 12, color } }],
  };
}
test("point and paragraph text reuse the font lookup and retain glyph placement", async () => {
  const point = layer(1, "text", { textKey: textDescriptor("paint") });
  const para = layer(2, "text", { textKey: textDescriptor("box") }, { metadata: { text: { index: 0 } } });
  const s = documentReader([point, para]);
  s.meta.editors.push({ Editor: { Text: "ok\r" }, "FontVectorData ???": { 2: [{
    _type: "/L", 0: [[0, 3]], 6: [{ _type: "/S", 20: 0,
      6: [{ _type: "/G", 10: { 1: [1, 1] }, 8: [4] }] }],
  }] } });
  const result = await s.read();
  expect(result.layers[0].content.positions).toMatchObject([{ x: 6, y: 5, run: { text: "ok" } }]);
  expect(result.layers[1].content.baseline).toEqual({ x: 2, y: 2 });
  expect(s.addon.hasFont).toHaveBeenCalledTimes(1);
});

test("missing fonts prefer printer outlines and preserve the fallback reason if printing fails", async () => {
  const s = documentReader([layer(1, "text", { textKey: textDescriptor("paint") }),
    layer(2, "text", { textKey: textDescriptor("paint") })]);
  s.addon.hasFont.mockReturnValue(false);
  printOutline.mockResolvedValueOnce({ d: "M1 0 L3 4", rule: "evenodd" }).mockRejectedValueOnce(Error("print"));
  const result = await s.read();
  expect(result.layers[0].content).toMatchObject({ kind: "path", d: "M1 0 L3 4", fill: "#010203" });
  expect(result.layers[1].content).toMatchObject({ kind: "appearance", reason: expect.stringMatching(/Arial/) });
});

test("smart object files and filter masks are paired by ID, and missing metadata falls back per layer", async () => {
  const good = layer(1, "smartObject", { hasFilterMask: true }, { metadata: { placedLayer: { id: "file", placed: "mask" } } });
  const bad = layer(2, "smartObject");
  const unfiltered = layer(4, "smartObject", {}, { metadata: { placedLayer: { id: "file" } } });
  const shape = layer(3, "solidColor", { hasVectorMask: true });
  const s = documentReader([unfiltered, shape, bad, good]);
  s.meta.files.set("file", { name: "linked.png" });
  s.meta.filterMasks.set("mask", { depth: 8 });
  readInstance.mockResolvedValue({ kind: "instance" });
  const result = await s.read();
  expect(readInstance.mock.calls[1][3]).toBeUndefined();
  expect(readInstance.mock.calls[0].slice(1, 4)).toEqual([good.metadata, { name: "linked.png" }, { depth: 8 }]);
  expect(result.layers).toMatchObject([
    { effects: false, content: { kind: "instance" } },
    { content: { kind: "appearance", reason: expect.stringMatching(/缺少置入/) } },
    { content: { kind: "appearance", reason: expect.stringMatching(/缺少矢量蒙版/) } },
    { content: { kind: "instance" }, effects: false },
  ]);
});

test("independent pixel masks carry untrimmed image bounds and real mask coverage", async () => {
  const metadata = { left: 2, top: 3, right: 3, bottom: 4, mask: { left: 4, top: 4 } };
  const s = documentReader([layer(1, "pixel", { hasUserMask: true }, { metadata })]);
  jest.spyOn(reader, "getLayerImageData").mockReturnValue({ width: 1, height: 1, data: Uint8Array.of(1, 2, 3, 4) });
  jest.spyOn(reader, "getLayerMaskImageData").mockReturnValue({ width: 1, height: 1, data: Uint8Array.of(128, 128, 128, 255) });
  const [masked] = (await s.read()).layers;
  expect(masked).toMatchObject({ content: { kind: "image", src: "01020304" },
    bounds: { left: 2, top: 3, right: 3, bottom: 4 }, masks: [{ src: "ffffff80" }] });
});

test("unreadable metadata preserves live adjustment and clipping flags", async () => {
  const s = documentReader([layer(3, "pixel", { group: true }),
    layer(2, "pixel", { hasUserMask: true, knockout: { _value: "deep" } }),
    layer(1, "inversion", { layerKind: 2, mode: { _value: "normal" } })]);
  readMetadata.mockRejectedValue(Error("disk unavailable"));
  const result = await s.read();
  expect(result.layers).toMatchObject([
    { content: { kind: "adjustment" } },
    { content: { kind: "pixels" }, backdropDependent: true, userMask: true },
    { clipped: true },
  ]);
  expect(result.layers[1].clipBase).toBeUndefined();
});

function raster(read, sourceIds = []) {
  return { id: "raster", bounds: { left: -3, top: 1.2, right: 8.2, bottom: 9.9 }, read, sourceIds };
}
function pixelResult(bytes) {
  const imageData = { width: 1, height: 1, components: 4, getData: jest.fn().mockResolvedValue(bytes),
    dispose: jest.fn() };
  ps.imaging.getPixels.mockResolvedValue({ sourceBounds: { left: 6, top: 5 }, imageData });
  return imageData;
}
test("capture clips and rounds requested bounds, writes the sliced RGBA buffer and disposes it", async () => {
  const source = doc([]);
  const image = pixelResult(Uint8Array.of(100, 1, 2, 3, 4, 200).subarray(1, 5));
  const folder = { createFile: jest.fn().mockResolvedValue({ nativePath: "/export/raster.png" }) };
  const addon = { savePixels: jest.fn() };
  const result = await capture(source, source, raster("pixels", [14]), folder, addon, context());
  expect(ps.imaging.getPixels).toHaveBeenCalledWith(expect.objectContaining({
    documentID: 10, layerID: 14, sourceBounds: { left: 0, top: 1, right: 9, bottom: 10 }, applyAlpha: false,
  }));
  expect(addon.savePixels).toHaveBeenCalledWith("/export/raster.png", Uint8Array.of(1, 2, 3, 4).buffer, 1, 1, 4);
  expect(result).toEqual({ src: "assets/raster.png", bounds: { left: 6, top: 5, right: 7, bottom: 6 } });
  expect(image.dispose).toHaveBeenCalledTimes(1);
});

test.each([0.25, 1])("isolated capture normalizes ancestor opacity %s only in the duplicate", async opacity => {
  const source = doc([]);
  const model = doc([{ id: 1, opacity, content: { kind: "group", children: [
    { id: 2, content: { kind: "pixels" } }, { id: 3, content: { kind: "pixels" } },
  ] } }, { id: 4, content: { kind: "pixels" } }]);
  const group = { visible: true, opacity: opacity * 100, layers: [{ visible: true }, { visible: true }] };
  const copy = { id: 20, layers: [{ visible: opacity !== 1 }, group], closeWithoutSaving: jest.fn() };
  source.duplicate = jest.fn().mockResolvedValue(copy);
  const ctx = context();
  pixelResult(Uint8Array.of(1, 2, 3, 4));
  const addon = { pixelsToDataURI: jest.fn().mockReturnValue("data:image/png;test") };
  const result = await capture(source, model, raster("isolated", [2]), undefined, addon, ctx);
  expect(result.src).toBe("data:image/png;test");
  expect(ctx.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(20);
  expect(copy.layers).toEqual([{ visible: false }, { visible: true, opacity: 100, layers: [{ visible: false }, { visible: true }] }]);
  expect(model.layers[0].opacity).toBe(opacity);
  expect(copy.closeWithoutSaving).toHaveBeenCalledTimes(1);
  expect(ps.imaging.getPixels.mock.calls[0][0]).not.toHaveProperty("layerID");
});
test("tree mismatch closes the isolated copy and skips pixel access", async () => {
  const source = doc([]);
  const copy = { id: 11, layers: [], closeWithoutSaving: jest.fn() };
  source.duplicate = jest.fn().mockResolvedValue(copy);
  const model = doc([{ id: 1, content: { kind: "pixels" } }]);
  await expect(capture(source, model, raster("isolated", [1]), null, {}, context())).rejects.toThrow(/图层树/);
  expect(copy.closeWithoutSaving).toHaveBeenCalled();
  expect(ps.imaging.getPixels).not.toHaveBeenCalled();
});

test("composite capture handles off-canvas, zero-size and failed image reads", async () => {
  const source = doc([]);
  const req = raster("composite");
  const screenshot = request => capture(source, source, request, null, {}, context());
  await expect(screenshot({ ...req, bounds: { ...extent, left: 11, right: 15 } })).resolves.toBeNull();
  expect(ps.imaging.getPixels).not.toHaveBeenCalled();
  ps.imaging.getPixels.mockResolvedValueOnce({});
  await expect(screenshot(req)).resolves.toBeNull();
  const image = pixelResult(new Uint8Array());
  image.width = 0;
  await expect(screenshot(req)).resolves.toBeNull();
  image.width = 1;
  image.getData.mockRejectedValue(Error("read pixels"));
  await expect(screenshot(req)).rejects.toThrow("read pixels");
  expect(image.dispose).toHaveBeenCalledTimes(2);
});
test.each([{ mode: "Index" }, { bitsPerChannel: 16 }])("composite capture converts %j into sRGB", async (change) => {
  const source = Object.assign(doc([]), change);
  const model = { ...source, compositeReason: "color" };
  convertedComposite.mockResolvedValue({ src: "data:converted", bounds: extent });
  await expect(capture(source, model, raster("composite"), null, {}, context())).resolves.toMatchObject({ src: "data:converted" });
  expect(ps.imaging.getPixels).not.toHaveBeenCalled();
});

test("compound shapes use native path operations and shared gradient samples", async () => {
  const compound = layer(1, "gradientFill", { adjustment: [gradient], hasVectorMask: true },
    { metadata: { vectorMask: { invert: true } }, path });
  const second = layer(2, "gradientFill", { adjustment: [gradient] });
  const missingTile = layer(3, "pattern", { adjustment: [{ _obj: "patternLayer", pattern: { ID: "missing" } }] });
  const s = documentReader([missingTile, second, compound]);
  s.addon.combinePaths.mockReturnValue("M0 0H2V2Z");
  sampleGradient.mockResolvedValue(stops);
  const result = await s.read();
  expect(s.addon.combinePaths).toHaveBeenCalledWith(expect.stringMatching(/^union evenodd .*\nxor nonzero /));
  expect(result.layers[0].content).toMatchObject({ d: "M0 0H2V2Z", fill: { kind: "linear", stops } });
  expect(result.layers[1].content.fill).toMatchObject({ kind: "linear", stops });
  expect(result.layers[2].content).toMatchObject({ kind: "appearance", reason: expect.stringMatching(/填充/) });
  expect(sampleGradient).toHaveBeenCalledTimes(1);
});

test("profiles omitted by Photoshop select the composite path", async () => {
  for (const descriptor of [
    { value: undefined }, { get() { throw Error("untagged document"); } },
  ]) {
    const source = Object.defineProperty(doc([]), "colorProfileName", descriptor);
    expect((await readDocument(source, {}, job(), context())).compositeReason).toMatch(/sRGB/);
  }
});

test("non-default white blend range endpoints require backdrop compositing", async () => {
  const plain = layer(1, "pixel", { blendRange: [{ destWhiteMax: 255, unrelated: 2 }] });
  const ranged = layer(2, "pixel", { blendRange: [{ srcWhiteMin: 17 }] });
  const result = await documentReader([ranged, plain]).read();
  expect(result.layers.map(l => l.backdropDependent)).toEqual([false, true]);
});

test("group and artboard backgrounds follow Photoshop's built-in and absent color settings", async () => {
  const ordinary = layer(1, "group", {}, { layers: [] });
  const groups = [1, 2, 3, 4].map(n => layer(n + 1, "group", { artboardEnabled: true,
    artboard: { artboardRect: bounds, artboardBackgroundType: n } }, { layers: [] }));
  const result = await documentReader([...groups.reverse(), ordinary]).read();
  expect(result.layers.map(l => l.content.artboard?.background)).toEqual([
    undefined, "#ffffff", "#000000", "transparent", "transparent",
  ]);
});

test("complex uncolored text uses the live appearance and unindexed box text retains editable runs", async () => {
  const complex = layer(1, "text", { textKey: { textKey: "on a path" } });
  const simple = layer(2, "text", { textKey: textDescriptor("box") });
  const result = await documentReader([simple, complex]).read();
  expect(result.layers[0].content).toMatchObject({ kind: "appearance", reason: expect.stringMatching(/文字/) });
  expect(result.layers[1].content).toMatchObject({ kind: "text", runs: [{ text: "ok" }] });
  expect(result.layers[1].content.positions).toBeUndefined();
  expect(printOutline).not.toHaveBeenCalled();
});

test("native fill overlays share sampled gradient stops, and unsupported styles keep the Photoshop effects flag", async () => {
  const descriptor = { adjustment: [shape], pathBounds: { pathBounds: bounds }, layerFXVisible: true,
    layerEffects: { overlay: { ...gradient, _obj: "gradientFill", enabled: true } } };
  const unsupported = { ...descriptor, layerEffects: { glint: { enabled: true, _obj: "chromeFX" } } };
  const s = documentReader([layer(3, "solidColor", unsupported), layer(2, "solidColor", descriptor),
    layer(1, "solidColor", descriptor)]);
  sampleGradient.mockResolvedValue(stops);
  const result = await s.read();
  expect(sampleGradient).toHaveBeenCalledTimes(1);
  expect(result.layers.map(l => l.effects)).toEqual([false, false, true]);
  expect(result.layers[2].content.effects).toBeUndefined();
});

test("combined shape and user masks retain vector-first order and preserve both density settings", async () => {
  const desc = { adjustment: [shape], hasVectorMask: true, hasUserMask: true, vectorMaskDensity: 102 };
  const metadata = { vectorMask: {}, mask: { userMaskDensity: 0.6 } };
  const layers = [
    layer(2, "solidColor", { ...desc, userMaskEnabled: false }, { metadata, path }),
    layer(1, "solidColor", desc, { metadata, path }),
  ];
  const s = documentReader(layers);
  jest.spyOn(reader, "getLayerMaskImageData").mockReturnValue({ width: 1, height: 1, data: Uint8Array.of(70, 70, 70, 255) });
  const result = await s.read();
  expect(result.layers[0].masks).toMatchObject([{ density: 0.4, geometry: { d: "M0 0 L2 2" } },
    { density: 0.6, src: "ffffff46" }]);
  expect(result.layers[1].masks).toMatchObject([{ density: 0.4 }]);
});

test("disabled vector masks permit editable inversion while clipped adjustments remain composite-dependent", async () => {
  const inversion = { layerKind: 2, mode: { _value: "normal" }, hasVectorMask: true, vectorMaskEnabled: false };
  const s = documentReader([layer(2, "inversion", { ...inversion, group: true }),
    layer(1, "inversion", inversion, { metadata: { adjustment: { type: "invert" } } })]);
  const [base, clipped] = (await s.read()).layers;
  expect(base.clipBase).toBeUndefined();
  expect(base.content).toEqual({ kind: "adjustment", invert: true });
  expect(clipped.content).toEqual({ kind: "adjustment" });
  expect(clipped.clipped).toBe(true);
});

test("cancellation during isolated capture releases image data and defers document close to Photoshop", async () => {
  const source = doc([]);
  const ctx = context();
  const model = doc([{ id: 1, content: { kind: "pixels" } }]);
  const copy = { id: 11, layers: [{ visible: true }], closeWithoutSaving: jest.fn() };
  source.duplicate = jest.fn().mockResolvedValue(copy);
  const image = pixelResult(Uint8Array.of(1, 2, 3, 4));
  image.getData.mockImplementation(() => { ctx.isCancelled = true; throw Error("cancelled"); });
  await expect(capture(source, model, raster("isolated", [1]), null, {}, ctx)).rejects.toThrow("cancelled");
  expect(image.dispose).toHaveBeenCalledTimes(1);
  expect(ctx.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(copy.id);
  expect(copy.closeWithoutSaving).not.toHaveBeenCalled();
});

test("a clipping base missing from the saved PSD retains its live descriptor", async () => {
  const s = documentReader([layer(2, "pixel", { group: true }), layer(1, "pixel")]);
  s.meta.layers.delete(1);
  const [base, clipped] = (await s.read()).layers;
  expect(base.content.kind).toBe("pixels");
  expect(base.clipBase).toBeUndefined();
  expect(clipped.clipped).toBe(true);
});

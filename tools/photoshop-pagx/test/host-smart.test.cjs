jest.mock("uxp", () => ({ storage: { formats: { binary: "binary" } } }), { virtual: true });
jest.mock("../dist/vendor/ag-psd.js", () => require("../vendor/psd.cjs"), { virtual: true });
jest.mock("../dist/plugin/host", () => ({
  storage: { getTemporaryFolder: jest.fn(), getEntryWithUrl: jest.fn() }, ps: { app: { open: jest.fn() } },
  activate: jest.fn(), capture: jest.fn(), readDocument: jest.fn(), check: jest.fn(),
}));
jest.mock("../dist/plugin/color", () => ({ vectorColorCopy: jest.fn() }));

const host = require("../dist/plugin/host");
const color = require("../dist/plugin/color");
const reader = require("../vendor/psd.cjs");
const { readInstance } = require("../dist/plugin/smart");
const quad = [0, 0, 2, 0, 2, 2, 0, 2];
const full = { left: 0, top: 0, right: 2, bottom: 2 };
const master = { id: "shared", width: 2, height: 2, elements: [] };
function scene() {
  const parent = { id: 3, width: 2, height: 2 };
  const placed = { width: 2, height: 2, transform: quad };
  const layer = { ...full, name: "Label", placedLayer: placed };
  const file = { id: "shared", name: "embedded.psd", data: Uint8Array.from([56, 66, 80, 83, 0, 1]) };
  const library = { sources: new Map(), opening: new Set(), notes: [] };
  const addon = {
    supportsSVG: jest.fn().mockReturnValue(true),
    pixelsToDataURI: (data) => Buffer.from(data).toString("hex"),
  };
  const ctx = { hostControl: { registerAutoCloseDocument: jest.fn() } };
  const job = { cancelled: false };
  const state = { layer, placed, file, desc: {}, ctx, addon, library };
  state.read = () => readInstance(parent, layer, state.file, state.mask, state.desc, addon, job, ctx, library);
  return state;
}
afterEach(() => { jest.restoreAllMocks(); jest.resetAllMocks(); });

test("two linked SVG placements share the imported master and keep their own transforms", async () => {
  const s = scene();
  Object.assign(s.file, { name: "tile.SVG" });
  s.placed.external = {};
  s.desc = { smartObject: { link: { _path: "/linked/tile.SVG" } } };
  const bytes = Buffer.from("<svg/>");
  const entry = { read: jest.fn().mockResolvedValue(Uint8Array.from(bytes).buffer) };
  host.storage.getEntryWithUrl.mockResolvedValue(entry);
  const first = await s.read();
  expect(first.matrix).toEqual([1, 0, 0, 1, 0, 0]);
  expect(first.source.elements[0].attributes.src).toBe("data:image/svg+xml;base64," + bytes.toString("base64"));
  expect(host.storage.getEntryWithUrl).toHaveBeenCalledWith("file:/linked/tile.SVG");
  s.placed.nonAffineTransform = [2, 0, 0, 0, 0, 2, 2, 2];
  const next = await s.read();
  expect(next.matrix).toEqual([-1, 0, 0, 1, 2, 0]);
  expect(next.source).toBe(first.source);
  expect(entry.read).toHaveBeenCalledTimes(1);
  expect(s.library.opening.size).toBe(0);
});

test("projective placement maps all four corners to the Photoshop quad", async () => {
  const s = scene();
  s.library.sources.set("shared", master);
  const target = [2, 3, 5, 4, 6, 8, 1, 7];
  s.placed.nonAffineTransform = target;
  const m = (await s.read()).matrix;
  expect(m).toHaveLength(16);
  [[0, 0], [2, 0], [2, 2], [0, 2]].forEach(([x, y], i) => {
    const w = m[3] * x + m[7] * y + m[15];
    expect((m[0] * x + m[4] * y + m[12]) / w).toBeCloseTo(target[i * 2]);
    expect((m[1] * x + m[5] * y + m[13]) / w).toBeCloseTo(target[i * 2 + 1]);
  });
});

test.each([
  ["absent layer", s => { delete s.layer.placedLayer; }, /找不到/],
  ["missing link", s => { s.desc.smartObject = { linkMissing: true }; }, /找不到/],
  ["warp", s => { s.placed.warp = { style: "arc" }; }, /网格变形/],
  ["layer comp", s => { s.placed.comp = 2; }, /图层复合/],
  ["invalid dimensions", s => { s.placed.width = 0; }, /源尺寸/],
  ["singular quad", s => { s.placed.transform = [1, 0, 0, 0, 1, 1, 2, 2]; }, /退化/],
  ["crossed quad", s => { s.placed.transform = [0, 0, 2, 2, 2, 0, 0, 2]; }, /相机平面/],
  ["cyclic reference", s => { s.library.opening.add("shared"); }, /循环/],
  ["unreadable link", s => { s.placed.external = {}; }, /链接目标/],
  ["missing bytes", s => { delete s.file.data; }, /源数据/],
  ["unknown format", s => { s.file.data = Uint8Array.of(0); }, /源格式/],
  ["unsupported SVG", s => { s.file.type = "SVG "; s.addon.supportsSVG.mockReturnValue(false); }, /置入 SVG/],
])("%s rejects the smart object and leaves the source cache empty", async (_, arrange, reason) => {
  const s = scene();
  arrange(s);
  const opening = new Set(s.library.opening);
  await expect(s.read()).rejects.toThrow(reason);
  expect(s.library.sources.size).toBe(0);
  expect(s.library.opening).toEqual(opening);
});

const gaussian = { type: "gaussian blur", enabled: true, blendMode: "normal", opacity: 1,
  filter: { radius: { units: "Pixels", value: 1.25 } } };
function filtered() {
  const s = scene();
  s.library.sources.set("shared", master);
  s.placed.filter = { enabled: true, validAtPosition: true, maskEnabled: true, list: [gaussian] };
  s.desc.hasFilterMask = true;
  s.mask = { depth: 8, extra: { ...full } };
  return s;
}
function maskSamples(values) {
  return { width: 2, height: 2, data: Uint8ClampedArray.from(values.flatMap(v => [v, v, v, 255])) };
}
test.each([
  [[255, 255, 255, 255], [1.25]],
  [[0, 0, 0, 0], undefined],
])("uniform filter matte %j selects the appropriate composite", async (values, expectedBlurs) => {
  const s = filtered();
  jest.spyOn(reader, "getFilterEffectsMaskExtraImageData").mockReturnValue(maskSamples(values));
  const instance = await s.read();
  expect(instance.blurs).toEqual(expectedBlurs);
  expect(instance.filterMasks).toBeUndefined();
});

test("partial filter matte yields complementary alpha masks, including the outside region", async () => {
  const s = filtered();
  s.placed.filter.maskExtendWithWhite = true;
  s.mask.extra = { left: 1, top: 2, right: 3, bottom: 4 };
  jest.spyOn(reader, "getFilterEffectsMaskExtraImageData").mockReturnValue(maskSamples([0, 80, 140, 255]));
  const instance = await s.read();
  expect(instance.blurs).toEqual([1.25]);
  expect(instance.filterMasks.original).toMatchObject({
    src: "ffffffffffffffafffffff73ffffff00", bounds: s.mask.extra, background: 0,
  });
  expect(instance.filterMasks.filtered).toMatchObject({
    src: "ffffff00ffffff50ffffff8cffffffff", bounds: s.mask.extra, background: 255,
  });
});
test.each([
  ["absent descriptor", s => { delete s.placed.filter; }, /描述缺失/],
  ["invalid position", s => { s.placed.filter.validAtPosition = false; }, /放置位置/],
  ["unsupported blend", s => { s.placed.filter.list = [{ ...gaussian, blendMode: "multiply" }]; }, /智能滤镜组合/],
  ["16-bit mask", s => { s.mask.depth = 16; }, /读取智能滤镜蒙版/],
  ["misaligned samples", () => {
    jest.spyOn(reader, "getFilterEffectsMaskExtraImageData").mockReturnValue({ width: 1, height: 1 });
  }, /坐标与采样/],
])("%s cannot be represented as an editable smart filter", async (_, setup, reason) => {
  const s = filtered();
  setup(s);
  await expect(s.read()).rejects.toThrow(reason);
});
test("disabled filters, zero radius and disabled masks preserve the appropriate blur list", async () => {
  const s = filtered();
  s.placed.filter.enabled = false;
  expect((await s.read()).blurs).toBeUndefined();
  s.placed.filter.enabled = true;
  s.placed.filter.list = [{ enabled: false }, { ...gaussian, filter: { radius: { units: "Pixels", value: 0 } } }];
  expect((await s.read()).blurs).toEqual([]);
  s.placed.filter.list = [gaussian];
  s.placed.filter.maskEnabled = false;
  expect((await s.read()).blurs).toEqual([1.25]);
});

function embedded() {
  const s = scene();
  const entry = { write: jest.fn(), delete: jest.fn() };
  const createFile = jest.fn().mockResolvedValue(entry);
  host.storage.getTemporaryFolder.mockResolvedValue({ createFile });
  const copy = { id: 4, closeWithoutSaving: jest.fn() };
  host.ps.app.open.mockResolvedValue(copy);
  const pixel = { id: 1, name: "Photo", visible: true, opacity: 1, fillOpacity: 1, blend: "normal",
    content: { kind: "pixels" }, bounds: full };
  const doc = { width: 2, height: 2, resolution: 72, layers: [pixel] };
  host.readDocument.mockResolvedValue(doc);
  host.capture.mockResolvedValue({ src: "data:photo", bounds: full });
  return { s, entry, copy, createFile, doc, pixel };
}
test.each([
  ["psd", [56, 66, 80, 83, 0, 1]],
  ["psb", [56, 66, 80, 83, 0, 2]],
  ["png", [137, 80, 78, 71]],
  ["jpg", [255, 216]],
  ["gif", [71, 73, 70]],
])("embedded %s is opened, exported into a master, and removed", async (format, bytes) => {
  const { s, entry, copy, createFile } = embedded();
  s.file.data = Uint8Array.from(bytes);
  const result = await s.read();
  expect(createFile.mock.calls[0][0].endsWith("." + format)).toBe(true);
  expect(entry.write).toHaveBeenCalledWith(s.file.data, { format: "binary" });
  expect(host.readDocument.mock.calls[0][4]).toBe(["psd", "psb"].includes(format) ? entry : undefined);
  expect(s.ctx.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(copy.id);
  expect(result.source.elements[0]).toMatchObject({ tag: "img", attributes: { src: "data:photo" } });
  expect(copy.closeWithoutSaving).toHaveBeenCalledTimes(1);
  expect(entry.delete).toHaveBeenCalledTimes(1);
  expect(host.activate).toHaveBeenLastCalledWith(3);
});

test("embedded resampling reuses equal samples and rejects samples with inconsistent bounds", async () => {
  const { s } = embedded();
  s.layer.right = 1;
  s.layer.bottom = 1;
  s.placed.transform = [0, 0, 1, 0, 1, 1, 0, 1];
  const samples = jest.spyOn(reader, "getLayerImageData").mockReturnValue({
    width: 1, height: 1, data: Uint8ClampedArray.from([1, 2, 3, 255]),
  });
  const first = await s.read();
  expect(first.source).toMatchObject({ id: "shared-sample-0", width: 2, height: 2,
    elements: [{ attributes: { src: "010203ff", name: "Photo" } }] });
  expect((await s.read()).source).toBe(first.source);
  const original = s.library.sources.get("shared");
  samples.mockReturnValue(null);
  expect((await s.read()).source).toBe(original);
  samples.mockImplementation(() => { throw Error("unreadable"); });
  expect((await s.read()).source).toBe(original);
  s.layer.right = 2;
  expect((await s.read()).source).toBe(original);
  expect(host.ps.app.open).toHaveBeenCalledTimes(1);
});

test("normalized smart-document fallback records the reason on the parent", async () => {
  const { s, copy, pixel } = embedded();
  const normalized = { id: 5, closeWithoutSaving: jest.fn() };
  color.vectorColorCopy.mockResolvedValue(normalized);
  pixel.content = { kind: "appearance", reason: "unsupported nested layer" };
  const result = await s.read();
  expect(host.readDocument.mock.calls[0][0]).toBe(normalized);
  expect(host.readDocument.mock.calls[0][4]).toBeUndefined();
  expect(s.library.notes).toEqual(["Label / Photo · unsupported nested layer"]);
  expect(result.source.pixelSamples).toBeUndefined();
  expect(normalized.closeWithoutSaving).toHaveBeenCalledTimes(1);
  expect(copy.closeWithoutSaving).toHaveBeenCalledTimes(1);
});
test("size mismatch discards the partial master and allows a corrected retry", async () => {
  const { s, doc, entry, copy } = embedded();
  doc.width = 3;
  await expect(s.read()).rejects.toThrow(/尺寸/);
  expect(s.library.opening.size).toBe(0);
  expect(s.library.sources.size).toBe(0);
  expect(copy.closeWithoutSaving).toHaveBeenCalled();
  expect(entry.delete).toHaveBeenCalled();
  doc.width = 2;
  await expect(s.read()).resolves.toMatchObject({ kind: "instance" });
});

test("cancellation during a nested capture leaves registered documents to Photoshop while releasing the file", async () => {
  const { s, entry, copy } = embedded();
  const normalized = { id: 5, closeWithoutSaving: jest.fn() };
  color.vectorColorCopy.mockResolvedValue(normalized);
  host.capture.mockImplementation(() => { s.ctx.isCancelled = true; throw Error("cancelled"); });
  await expect(s.read()).rejects.toThrow("cancelled");
  expect(entry.delete).toHaveBeenCalled();
  expect(copy.closeWithoutSaving).not.toHaveBeenCalled();
  expect(normalized.closeWithoutSaving).not.toHaveBeenCalled();
  expect(host.activate).not.toHaveBeenCalledWith(3);
  expect(s.library.opening.size).toBe(0);
  expect(s.library.sources.size).toBe(0);
});

test("an empty embedded document exports an empty master", async () => {
  const { s, doc } = embedded();
  doc.layers.length = 0;
  const instance = await s.read();
  expect(instance.source.elements).toEqual([]);
  expect(instance.source.pixelSamples).toBeUndefined();
  expect(host.capture).not.toHaveBeenCalled();
});

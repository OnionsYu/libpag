const fs = require("node:fs");
const path = require("node:path");
const { writePsdBuffer } = require("ag-psd");
const { serializeEngineData } = require("ag-psd/dist/engineData");
const reader = require("../vendor/psd.cjs");

const rawOptions = {
  useRawData: true,
  useImageData: true,
  skipThumbnail: true,
  skipCompositeImageData: true,
};

test("readPsd preserves independent pixel, mask and real-mask channels without a canvas", () => {
  const pixel = (...rgba) => ({ width: 1, height: 1, data: Uint8ClampedArray.from(rgba) });
  const bytes = writePsdBuffer({
    width: 1,
    height: 1,
    children: [{
      name: "Masked ink",
      imageData: pixel(12, 34, 56, 78),
      mask: { defaultColor: 0, imageData: pixel(32, 32, 32, 255) },
      realMask: { defaultColor: 255, imageData: pixel(224, 224, 224, 255) },
    }],
  });
  const [layer] = reader.readPsd(bytes, rawOptions).children;
  expect(reader.getLayerImageData(layer)).toEqual(pixel(12, 34, 56, 78));
  expect(reader.getLayerMaskImageData(layer)).toEqual(pixel(32, 32, 32, 255));
  expect(reader.getLayerRealMaskImageData(layer)).toEqual(pixel(224, 224, 224, 255));
  expect(() => reader.readPsd(bytes, { skipThumbnail: true })).toThrow("Expected raw PSD samples");
});

test("document-level text engine data decodes Unicode editors in stored order", () => {
  const texts = ["中文 PAGX\r", "Cafe\u0301\r"];
  // Txt2 uses numeric dictionary keys for EngineDict, its editor array and the string field.
  const engine = serializeEngineData({ 1: { 1: texts.map(text => ({ 0: { 0: text } })) } });
  const base64 = reader.encodeBase64(engine);
  expect(base64).toBe(Buffer.from(engine).toString("base64"));
  const bytes = writePsdBuffer({ width: 1, height: 1, engineData: base64 });
  const psd = reader.readPsd(bytes, rawOptions);
  expect(reader.textEditors(psd.engineData).map(entry => entry.Editor.Text)).toEqual(texts);
  expect(reader.textEditors(undefined)).toEqual([]);
  expect(reader.textEditors(reader.encodeBase64(serializeEngineData({ 1: {} })))).toEqual([]);
});

function photoshopFixture(name, description, verify) {
  const bytes = fs.readFileSync(path.join(__dirname, "fixtures", "psd", name + ".psd"));
  const marker = "version https://git-lfs.github.com/spec/v1";
  const isLFSPointer = bytes.toString("ascii", 0, marker.length) === marker;
  (isLFSPointer ? test.skip : test)(description, () => verify(reader.readPsd(bytes, rawOptions)));
}

photoshopFixture("international-type", "Photoshop text indexes resolve to the matching editor and style run", psd => {
  const editors = reader.textEditors(psd.engineData);
  expect(psd.children.map(layer => layer.text.text)).toEqual(["中文 PAGX 07", "Cafe\u0301  &  <01>"]);
  for (const layer of psd.children) {
    const editor = editors[layer.text.index].Editor;
    expect(editor.Text).toBe(layer.text.text + "\r");
    expect(editor.StyleRun.RunArray.reduce((total, run) => total + run.RunLength, 0)).toBe(editor.Text.length);
  }
});

photoshopFixture("smart-filter-mask", "Photoshop filter mask extra data decodes both ends of the mask", psd => {
  expect(psd.filterEffectsMasks).toHaveLength(1);
  const mask = reader.getFilterEffectsMaskExtraImageData(psd.filterEffectsMasks[0]);
  expect([mask.width, mask.height]).toEqual([257, 173]);
  expect(Array.from(mask.data.subarray(0, 4))).toEqual([0, 0, 0, 255]);
  expect(Array.from(mask.data.subarray(-4))).toEqual([255, 255, 255, 255]);
});

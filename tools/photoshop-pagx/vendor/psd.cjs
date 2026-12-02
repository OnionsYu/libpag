// Expose the PSD reader and its text-engine decoder in a single UXP-compatible module.
const {
  readPsd,
  initializeCanvas,
  getLayerImageData,
  getLayerMaskImageData,
  getLayerRealMaskImageData,
  getFilterEffectsMaskExtraImageData,
} = require("ag-psd");
initializeCanvas(
  () => {
    throw Error("Expected raw PSD samples");
  },
  (width, height) => ({ width, height, data: new Uint8ClampedArray(width * height * 4) }),
);
Object.assign(exports, {
  getLayerImageData,
  getLayerMaskImageData,
  getLayerRealMaskImageData,
  getFilterEffectsMaskExtraImageData,
});
const { parseEngineData } = require("ag-psd/dist/engineData");
const { decodeEngineData2 } = require("ag-psd/dist/engineData2");
const { toByteArray } = require("base64-js");
exports.readPsd = readPsd;
exports.textEditors = (data) => {
  if (!data) return [];
  const decoded = decodeEngineData2(parseEngineData(toByteArray(data), {}));
  return decoded.EngineDict["Editors?"] || [];
};

exports.encodeBase64 = require("base64-js").fromByteArray;

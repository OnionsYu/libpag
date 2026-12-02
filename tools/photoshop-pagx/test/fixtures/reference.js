// Capture the complete Photoshop canvas, including trimmed transparent borders.
const {imaging, constants: C} = require("photoshop");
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

module.exports = {reference};

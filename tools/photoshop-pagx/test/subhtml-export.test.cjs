const { writePsdBuffer } = require("ag-psd");
jest.mock("../dist/vendor/ag-psd.js", () => require("../vendor/psd.cjs"), { virtual: true });

test("a masked pixel layer in a newly opened PSD stays independently masked in standalone subHTML", async () => {
  const pixel = (values) => ({ width: 1, height: 1, data: Uint8ClampedArray.from(values) });
  const imageData = pixel([16, 32, 64, 128]);
  const bytes = writePsdBuffer({ width: 4, height: 4, children: [{
    id: 7, name: "Ink & wash", left: 1, top: 2, imageData,
    mask: { left: 1, top: 2, defaultColor: 0, imageData: pixel([96, 96, 96, 255]) },
  }, { id: 8, name: "Highlight", imageData }] });
  const entry = { nativePath: "/art.psd", read: jest.fn(async () => bytes) };
  const bounds = { left: 1, top: 2, right: 2, bottom: 3 };
  const source = {
    id: 2, title: "art.psd", mode: "RGB", bitsPerChannel: 8, colorProfileName: "sRGB",
    width: 4, height: 4, resolution: 72, layers: [{
      id: 7, name: "Ink & wash", kind: "pixel", visible: true, opacity: 50, fillOpacity: 100,
      bounds, boundsNoEffects: bounds, blendMode: "normal",
    }],
  };
  const ctx = { hostControl: { registerAutoCloseDocument: jest.fn() }, reportProgress: jest.fn() };
  const highlightBounds = { left: 0, top: 0, right: 1, bottom: 1 };
  source.layers.unshift({
    ...source.layers[0], id: 8, name: "Highlight", bounds: highlightBounds, boundsNoEffects: highlightBounds,
  });
  const app = { documents: [], open: async () => {
    app.documents.push(source);
    app.activeDocument = source;
    return source;
  } };
  const ps = {
    app, core: { executeAsModal: callback => callback(ctx) },
    constants: { DocumentMode: { RGB: "RGB" }, BitsPerChannelType: { EIGHT: 8 } },
    imaging: { getPixels: jest.fn(async () => ({
      sourceBounds: highlightBounds,
      imageData: { width: 1, height: 1, components: 4, getData: () => Uint8Array.of(23, 45, 67, 255), dispose: jest.fn() },
    })) },
    action: { batchPlay: async ([command]) => {
      expect(command._obj).toBe("multiGet");
      const [layer, document] = command._target;
      expect(document).toEqual({ _ref: "document", _id: 2 });
      return [{ layerKind: 1, hasUserMask: layer._id === 7 }];
    } },
  };
  // Record the pixel buffers passed across the native PNG boundary and give each a distinct URI.
  const encoded = new Map();
  const addon = {
    pixelsToDataURI(buffer, width, height, channels) {
      expect([width, height, channels]).toEqual([1, 1, 4]);
      const uri = "data:image/png;base64," + encoded.size;
      encoded.set(Buffer.from(buffer).toString("hex"), uri);
      return uri;
    },
    writeSubHTML: jest.fn(),
  };
  jest.doMock("photoshop", () => ps, { virtual: true });
  jest.doMock("uxp", () => ({ storage: { localFileSystem: {}, formats: { binary: "binary" } } }), { virtual: true });
  jest.doMock("pagx-export.uxpaddon", () => addon, { virtual: true });
  const { exportDocument } = require("../dist/plugin/export");
  const target = { name: "art.html", nativePath: "/out/art.html" };
  const job = { cancelled: false, progress: jest.fn() };
  const result = await exportDocument({ kind: "file", entry }, target, job, "subhtml");
  expect(result).toEqual({ layers: [], warnings: [], reused: false });
  expect(entry.read).toHaveBeenCalledTimes(1);
  expect(ctx.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(source.id);
  const [[destination, html]] = addon.writeSubHTML.mock.calls;
  expect(destination).toBe(target.nativePath);
  expect(html).toContain('name="Ink &amp; wash"');
  expect(html).toContain("left:1px;top:2px;width:1px;height:1px;");
  expect(html).toContain("opacity:0.5;");
  expect(html).toContain('src="' + encoded.get("10204080") + '"');
  expect(html).toContain(encodeURIComponent('href="' + encoded.get("ffffff60") + '"'));
  expect(ps.imaging.getPixels).toHaveBeenCalledTimes(1);
  expect(ps.imaging.getPixels).toHaveBeenCalledWith(expect.objectContaining({ documentID: 2, layerID: 8 }));
  expect(html).toContain('src="' + encoded.get("172d43ff") + '"');
  expect(html.indexOf('name="Highlight"')).toBeGreaterThan(html.indexOf('name="Ink &amp; wash"'));
});

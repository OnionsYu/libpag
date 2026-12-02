const constants = {
  DocumentMode: { RGB: "RGB", BITMAP: "bitmap" }, ChangeMode: { RGB: "RGB" },
  BitsPerChannelType: { EIGHT: 8 }, Intent: { RELATIVECOLORIMETRIC: "relative" },
};
const bounds = { left: 4, right: 6, top: 4, bottom: 5 };

function setup() {
  jest.resetModules();
  const imaging = { getPixels: jest.fn() };
  const file = { delete: jest.fn(), read: jest.fn(async () => Uint8Array.from([1, 2, 3])) };
  const folder = { createFile: jest.fn(async () => file) };
  const fs = { getTemporaryFolder: jest.fn(async () => folder) };
  const ctx = { hostControl: { registerAutoCloseDocument: jest.fn() } };
  jest.doMock("photoshop", () => ({ constants, imaging }), { virtual: true });
  jest.doMock("uxp", () => ({ storage: { localFileSystem: fs, formats: { binary: "binary" } } }), { virtual: true });
  jest.doMock("../dist/vendor/ag-psd.js", () => require("../vendor/psd.cjs"), { virtual: true });
  return { ...require("../dist/plugin/color"), imaging, file, folder, ctx };
}

function documentWithCopies() {
  const layers = [{ kind: "group", visible: true, name: "Group", layers: [
    { kind: "text", visible: true, name: "Title" },
  ] }];
  const document = {
    mode: "CMYK", bitsPerChannel: 16, colorProfileName: "other", width: 2, height: 130, layers,
  };
  const makeCopy = id => ({
    ...document, id, changeMode: jest.fn(), convertProfile: jest.fn(), closeWithoutSaving: jest.fn(),
    saveAs: { png: jest.fn() },
  });
  const copy = makeCopy(2), proof = makeCopy(3);
  document.duplicate = jest.fn().mockResolvedValueOnce(copy).mockResolvedValueOnce(proof);
  return { document, copy, proof };
}

test("composite capture converts a duplicate to 8-bit sRGB and saves a relative PNG", async () => {
  const { convertedComposite, folder, ctx, file } = setup();
  const { document, copy } = documentWithCopies();
  await expect(convertedComposite(document, bounds, folder, "tile", ctx))
    .resolves.toEqual({ src: "assets/tile.png", bounds });
  expect(copy.changeMode).toHaveBeenCalledWith("RGB");
  expect(copy.bitsPerChannel).toBe(8);
  expect(copy.convertProfile).toHaveBeenCalledWith("sRGB IEC61966-2.1", "relative", true, false);
  expect(copy.saveAs.png).toHaveBeenCalledWith(file, {}, true);
  expect(copy.closeWithoutSaving).toHaveBeenCalledTimes(1);
  expect(file.delete).not.toHaveBeenCalled();
  expect(document.bitsPerChannel).toBe(16);
});

test("bitmap capture embeds the original PNG bytes and deletes the temporary file", async () => {
  const { convertedComposite, ctx, file } = setup();
  const doc = { mode: "bitmap", saveAs: { png: jest.fn() } };
  await expect(convertedComposite(doc, bounds, undefined, "tile", ctx))
    .resolves.toEqual({ src: "data:image/png;base64,AQID", bounds });
  expect(doc.saveAs.png).toHaveBeenCalledWith(file, {}, true);
  expect(file.delete).toHaveBeenCalledTimes(1);
});

test("a failed temporary PNG save closes the duplicate and deletes the file", async () => {
  const { convertedComposite, ctx, file } = setup();
  const { document, copy } = documentWithCopies();
  copy.mode = "RGB";
  copy.bitsPerChannel = 8;
  copy.saveAs.png.mockRejectedValue(new Error("write failed"));
  await expect(convertedComposite(document, bounds, undefined, "tile", ctx)).rejects.toThrow("write failed");
  expect(copy.changeMode).not.toHaveBeenCalled();
  expect(copy.closeWithoutSaving).toHaveBeenCalled();
  expect(file.delete).toHaveBeenCalled();
});

test.each(["srgb", "pixels"])("vector conversion skips a %s document that needs no proof", async kind => {
  const { vectorColorCopy, ctx } = setup();
  const { document } = documentWithCopies();
  if (kind === "srgb") Object.assign(document, { mode: "RGB", bitsPerChannel: 8, colorProfileName: "sRGB IEC61966" });
  else {
    document.colorProfileName = undefined;
    document.layers = [{ kind: "text", visible: false }, { kind: "pixel", visible: true }];
  }
  await expect(vectorColorCopy(document, ctx)).resolves.toBeUndefined();
  expect(document.duplicate).not.toHaveBeenCalled();
});

test("color proof compares offset pixel stripes in premultiplied RGBA and retains only the editable copy", async () => {
  const { vectorColorCopy, ctx, imaging } = setup();
  const { document, copy, proof } = documentWithCopies();
  Object.defineProperty(document, "colorProfileName", { get() { throw new Error("untagged"); } });
  for (const doc of [document, copy, proof]) Object.assign(doc, { mode: "RGB", bitsPerChannel: 8 });
  const dispose = jest.fn();
  imaging.getPixels.mockImplementation(async ({ documentID, sourceBounds }) => ({
    sourceBounds: { ...sourceBounds, left: 1 },
    imageData: { width: 1, height: 1, components: documentID === 2 ? 3 : 4, dispose,
      getData: () => Uint8Array.from(documentID === 2 ? [31, 77, 19] : [33, 77, 19, 255]) },
  }));
  await expect(vectorColorCopy(document, ctx)).resolves.toBe(copy);
  expect(imaging.getPixels.mock.calls.map(([request]) => request.sourceBounds.top)).toEqual([0, 0, 128, 128]);
  expect(dispose).toHaveBeenCalledTimes(4);
  expect(proof.closeWithoutSaving).toHaveBeenCalled();
  expect(proof.changeMode).not.toHaveBeenCalled();
  expect(copy.closeWithoutSaving).not.toHaveBeenCalled();
});

test.each(["hierarchy", "pixels", "host error"])("incompatible %s falls back and closes the unused copies", async reason => {
  const { vectorColorCopy, ctx, imaging } = setup();
  const { document, copy, proof } = documentWithCopies();
  if (reason === "hierarchy") copy.layers = [];
  else if (reason === "host error") imaging.getPixels.mockRejectedValue(new Error("unavailable"));
  else imaging.getPixels.mockImplementation(async ({ documentID, sourceBounds }) => ({
    sourceBounds, imageData: { width: 1, height: 1, components: 4, dispose: jest.fn(),
      getData: () => Uint8Array.from([255, 0, 0, documentID === 2 ? 128 : 0]) },
  }));
  await expect(vectorColorCopy(document, ctx)).resolves.toBeUndefined();
  expect(copy.closeWithoutSaving).toHaveBeenCalled();
  expect(proof.closeWithoutSaving).toHaveBeenCalledTimes(reason === "hierarchy" ? 0 : 1);
});

test("cancelled conversion propagates the host exception and leaves auto-close to Photoshop", async () => {
  const { vectorColorCopy, ctx } = setup();
  const { document, copy } = documentWithCopies();
  ctx.isCancelled = true;
  copy.convertProfile.mockRejectedValue(new Error("cancelled"));
  await expect(vectorColorCopy(document, ctx)).rejects.toThrow("cancelled");
  expect(ctx.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(copy.id);
  expect(copy.closeWithoutSaving).not.toHaveBeenCalled();
});

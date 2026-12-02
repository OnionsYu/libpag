function setup(raw, components, left = 0) {
  jest.resetModules();
  const doc = { id: 9, closeWithoutSaving: jest.fn() };
  const action = { batchPlay: jest.fn(async () => [{}]) };
  const imageData = { getData: jest.fn(async () => raw), width: raw.length / components, components, dispose: jest.fn() };
  const imaging = { getPixels: jest.fn(async () => ({ sourceBounds: { left }, imageData })) };
  jest.doMock("photoshop", () => ({
    app: { createDocument: async () => doc }, action, imaging, constants: { NewDocumentMode: { RGB: "rgb" } },
  }), { virtual: true });
  const ctx = { hostControl: { registerAutoCloseDocument: jest.fn() } };
  return { ...require("../dist/plugin/gradient"), doc, action, imageData, imaging, ctx };
}

test("Photoshop gradient samples preserve explicit stops and normalize geometry without changing the source", async () => {
  const raw = new Uint8Array(1024 * 3);
  for (let i = 0; i < 1024; i++) raw[3 * i] = Math.round(255 * i / 1023);
  const { sampleGradient, doc, action, imageData, ctx } = setup(raw, 3);
  const source = { gradient: { colors: [{ location: 2048 }], transparency: [{ location: 4096 }] },
    offset: { horizontal: 17 }, reverse: true };
  const stops = await sampleGradient(source, ctx);
  expect(stops).toEqual([
    { offset: 0, color: "#000000", alpha: 1 },
    { offset: 512 / 1023, color: "#800000", alpha: 1 },
    { offset: 1, color: "#ff0000", alpha: 1 },
  ]);
  const gradient = action.batchPlay.mock.calls[0][0][0].using.type;
  expect(gradient).toMatchObject({ type: { _value: "linear" }, reverse: false, dither: false });
  expect(gradient.offset).toBeUndefined();
  expect(source.offset.horizontal).toBe(17);
  expect(ctx.hostControl.registerAutoCloseDocument).toHaveBeenCalledWith(doc.id);
  expect(imageData.dispose).toHaveBeenCalledTimes(1);
  expect(doc.closeWithoutSaving).toHaveBeenCalledTimes(1);
});

test("partial RGBA samples preserve a narrow alpha peak and ignore invisible color fluctuations", async () => {
  const { sampleGradient, ctx } = setup(Uint8Array.from([220,0,30,0, 0,255,0,128, 80,5,0,0]), 4, 50);
  const stops = await sampleGradient({}, ctx);
  expect(stops.map(stop => stop.offset)).toEqual([0, 50, 51, 52, 1023].map(i => i / 1023));
  expect(stops[2]).toEqual({ offset: 51 / 1023, color: "#00ff00", alpha: 128 / 255 });
  expect(stops[0].alpha).toBe(0);
});

test("sampling failure disposes pixels and closes the temporary document", async () => {
  const { sampleGradient, doc, imageData, ctx } = setup(new Uint8Array(3), 3);
  imageData.getData.mockRejectedValue(new Error("no pixels"));
  await expect(sampleGradient({}, ctx)).rejects.toThrow("no pixels");
  expect(imageData.dispose).toHaveBeenCalled();
  expect(doc.closeWithoutSaving).toHaveBeenCalled();
});

test("cancelled make operation reports the host error before reading pixels", async () => {
  const { sampleGradient, doc, action, imaging, ctx } = setup(new Uint8Array(0), 4);
  action.batchPlay.mockResolvedValue([{ _obj: "error", message: "cancelled" }]);
  ctx.isCancelled = true;
  await expect(sampleGradient({}, ctx)).rejects.toThrow("cancelled");
  expect(imaging.getPixels).not.toHaveBeenCalled();
  expect(doc.closeWithoutSaving).not.toHaveBeenCalled();
});

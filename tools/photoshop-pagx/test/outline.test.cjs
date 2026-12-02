const pdf = require("pdf-lib");

async function printFile(contents, pages) {
  const document = await pdf.PDFDocument.create();
  for (let i = 0; i < pages; i++) {
    const page = document.addPage([100, 100]);
    if (contents !== undefined) {
      const register = part => document.context.register(document.context.flateStream(part));
      const streams = Array.isArray(contents)
        ? document.context.obj(contents.map(register))
        : register(contents);
      page.node.set(pdf.PDFName.of("Contents"), streams);
    }
  }
  return document.save();
}

function setup() {
  jest.resetModules();
  const file = { read: jest.fn(), delete: jest.fn() };
  const fs = {
    getTemporaryFolder: async () => ({ createFile: async () => file }), createSessionToken: () => "token",
  };
  const copy = { id: 3, closeWithoutSaving: jest.fn() };
  const action = { batchPlay: jest.fn(async () => [{}, {}]) };
  jest.doMock("photoshop", () => ({
    action, constants: { NewDocumentMode: { RGB: "RGB" } }, app: { createDocument: async () => copy },
  }), { virtual: true });
  jest.doMock("uxp", () => ({ storage: { localFileSystem: fs, formats: { binary: "binary" } } }), { virtual: true });
  jest.doMock("../dist/vendor/pdf-lib.js", () => pdf, { virtual: true });
  const { printOutline } = require("../dist/plugin/outline");
  const doc = { id: 2, width: 100, height: 100, resolution: 144 };
  const layer = { duplicate: jest.fn() };
  const ctx = { hostControl: { registerAutoCloseDocument: jest.fn() } };
  async function read(content, paints = 1, pages = 1) {
    file.read.mockResolvedValue(await printFile(content, pages));
    return printOutline(doc, layer, { left: 10, top: 20, right: 50, bottom: 80 }, paints, ctx);
  }
  return { copy, ctx, action, file, read, layer };
}

test("recovers the last independent image clip with the PDF transform, resolution and Photoshop origin", async () => {
  const { read, file, copy, layer, action } = setup();
  const content = [
    "q 0 0 5 6 re W n /Im0 Do Q",
    "q 1 0 0 1 2 3 cm 0 0 m 2 1 l 1 2 3 4 5 6 c h W* n /Im1 Do Q",
  ].join("\n");
  await expect(read(content, 2)).resolves.toEqual({ d: "M-6 74 L-2 72 C-4 70 0 66 4 62 Z", rule: "evenodd" });
  expect(action.batchPlay.mock.calls[1][0][1].as.vectorData).toBe(true);
  expect(layer.duplicate).toHaveBeenCalledWith(copy);
  expect(file.delete).toHaveBeenCalled();
  expect(copy.closeWithoutSaving).toHaveBeenCalled();
});

test("preserves a clipping path across separate PDF content streams", async () => {
  const { read } = setup();
  await expect(read(["q 0 0 3 2 re W", "n /Im0 Do Q"])).resolves.toEqual({
    d: "M-10 80L-4 80L-4 76L-10 76Z", rule: "nonzero",
  });
});

test.each([
  ["0 0 2 4 re W n /Im2 Do", 2, 1, "绘制数量"],
  ["Q", 1, 1, "状态不匹配"], ["q 0 0 m W n /Im1 Do", 1, 1, "完整印刷轮廓"],
  ["1 m", 1, 1, "轮廓坐标"], ["W", 1, 1, "复合印刷裁切"],
  ["0 0 m W n 1 2 m W", 1, 1, "复合印刷裁切"], ["/Im0 Do", 1, 1, "缺少矢量裁切"],
  ["0 0 m W n /Form1 Do", 1, 1, "缺少矢量裁切"], ["S", 1, 1, "不支持"],
  [undefined, 1, 1, "内容流"], ["", 1, 2, "多个页面"],
])("rejects unsupported print content (%s, %i paints, %i pages)", async (content, paints, pages, message) => {
  const { read, file, copy } = setup();
  await expect(read(content, paints, pages)).rejects.toThrow(message);
  expect(file.delete).toHaveBeenCalled();
  expect(copy.closeWithoutSaving).toHaveBeenCalled();
});

test("a cancelled Photoshop save releases the file and defers document closure to the host", async () => {
  const { read, file, copy, action, ctx } = setup();
  ctx.isCancelled = true;
  action.batchPlay.mockResolvedValueOnce([{}]).mockResolvedValueOnce([{}, { _obj: "error", message: "cancelled" }]);
  await expect(read("")).rejects.toThrow("cancelled");
  expect(copy.closeWithoutSaving).not.toHaveBeenCalled();
  expect(file.delete).toHaveBeenCalled();
});

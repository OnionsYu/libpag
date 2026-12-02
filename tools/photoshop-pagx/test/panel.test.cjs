const fs = require("node:fs");
const path = require("node:path");

function setup() {
  jest.resetModules();
  const nodes = {};
  const html = fs.readFileSync(path.join(__dirname, "../index.html"), "utf8");
  for (const [, id] of html.matchAll(/id="([^"]+)"/g)) {
    nodes[id] = { addEventListener(event, handler) { this[event] = handler; } };
  }
  global.document = { getElementById: id => nodes[id] };
  const app = { documents: [{}], activeDocument: { id: 1, title: "work.psd" }, showAlert: jest.fn() };
  const action = { addNotificationListener: jest.fn(), removeNotificationListener: jest.fn() };
  const entrypoints = { setup: jest.fn() };
  const target = { name: "out.pagx" };
  const storage = {
    getFileForOpening: jest.fn(async () => ({ name: "selected.psd" })),
    getFileForSaving: jest.fn(async () => target),
  };
  const exporter = {
    exportFormats: { pagx: { extension: "pagx" }, subhtml: { extension: "html" } },
    currentSource: () => app.documents.length ? { kind: "current", id: 1 } : undefined,
    exportDocument: jest.fn(async (_source, _target, job) => {
      job.progress("exporting");
      return { layers: ["filter"], warnings: ["font"], reused: false };
    }),
  };
  jest.doMock("../dist/plugin/export", () => exporter);
  jest.doMock("../dist/plugin/host", () => ({ ps: { app, action }, uxp: { entrypoints }, storage }));
  // build.py stages main.js next to the compiled plugin directory.
  jest.doMock("../plugin/panel.js", () => require("../dist/plugin/panel"), { virtual: true });
  require("../main");
  const { commands, panels } = entrypoints.setup.mock.calls[0][0];
  return { nodes, action, app, commands, panel: panels.pagxExport, storage, exporter };
}
afterEach(() => { delete global.document; });

test("panel subscribes once while visible and updates document selection on host events", async () => {
  const { nodes, panel, app, action } = setup();
  expect(nodes.source.textContent).toBe("work.psd");
  await panel.show();
  await panel.show();
  const [events, changed] = action.addNotificationListener.mock.calls[0];
  expect(events).toEqual(expect.arrayContaining(["open", "close"]));
  expect(action.addNotificationListener).toHaveBeenCalledTimes(1);
  app.documents = [];
  changed();
  expect(nodes.current.disabled).toBe(true);
  expect(nodes.source.textContent).toBe("尚未打开文档");
  await panel.hide();
  await panel.hide();
  expect(action.removeNotificationListener.mock.calls).toEqual([[events, changed]]);
});

test.each([
  ["exportCurrent", "pagx", "work", "current"], ["exportFile", "pagx", "selected", "file"],
  ["exportCurrentSubHTML", "subhtml", "work.subset", "current"],
  ["exportFileSubHTML", "subhtml", "selected.subset", "file"],
])("%s chooses the source, filename and export format", async (command, format, name, kind) => {
  const { commands, exporter, storage, app, nodes } = setup();
  exporter.exportDocument.mockResolvedValue({ reused: true, warnings: ["warn"], layers: ["mask"] });
  await commands[command]();
  expect(storage.getFileForSaving).toHaveBeenCalledWith(name, { types: [format === "pagx" ? "pagx" : "html"] });
  expect(exporter.exportDocument.mock.calls[0][0].kind).toBe(kind);
  expect(exporter.exportDocument.mock.calls[0][3]).toBe(format);
  expect(app.showAlert.mock.calls[0][0]).toContain("包含未保存修改");
  expect(nodes.details.textContent).toBe("栅格化 · mask\nwarn");
});

test("panel buttons respect the format toggle and report errors or dismissed dialogs", async () => {
  const { nodes, storage, exporter, app, commands } = setup();
  nodes.cancel.click();
  nodes.subhtml.checked = true;
  await nodes.choose.click();
  expect(exporter.exportDocument.mock.calls[0][3]).toBe("subhtml");
  expect(nodes.status.textContent).toBe("已导出 out.pagx");
  nodes.subhtml.checked = false;
  storage.getFileForSaving.mockResolvedValueOnce(null);
  await nodes.current.click();
  storage.getFileForOpening.mockResolvedValueOnce(null);
  await nodes.choose.click();
  expect(nodes.status.textContent).toBe("已取消");
  expect(exporter.exportDocument).toHaveBeenCalledTimes(1);
  exporter.exportDocument.mockRejectedValueOnce("disk full");
  await nodes.current.click();
  expect(nodes.status.textContent).toContain("disk full");
  expect(app.showAlert).not.toHaveBeenCalled();
  app.documents = [];
  await commands.exportCurrent();
  expect(app.showAlert).toHaveBeenCalledWith(expect.stringContaining("请打开或选择"));
});

test("cancel during an active export disables concurrent starts and suppresses the menu error alert", async () => {
  const { commands, nodes, exporter, app, panel, action } = setup();
  await panel.show();
  let rejectExport;
  let signalStarted;
  const started = new Promise(resolve => { signalStarted = resolve; });
  exporter.exportDocument.mockImplementation((_source, _target, job) => {
    job.progress("working");
    signalStarted();
    return new Promise((_resolve, reject) => { rejectExport = reject; });
  });
  const pending = commands.exportCurrent();
  await started;
  expect(nodes.status.textContent).toBe("working");
  expect(nodes.choose.disabled).toBe(true);
  app.activeDocument = { id: 2, title: "Temporary copy" };
  action.addNotificationListener.mock.calls[0][1]();
  expect(nodes.source.textContent).toBe("work.psd");
  await nodes.choose.click();
  nodes.cancel.click();
  expect(nodes.status.textContent).toBe("正在取消…");
  rejectExport(new Error("cancelled"));
  await pending;
  expect(exporter.exportDocument).toHaveBeenCalledTimes(1);
  expect(nodes.status.textContent).toBe("已取消导出");
  expect(app.showAlert).not.toHaveBeenCalled();
  expect(nodes.choose.disabled).toBe(false);
  expect(nodes.cancel.hidden).toBe(true);
});

test("a dot-prefixed PSD filename still has a nonempty suggested save name", async () => {
  const { commands, storage } = setup();
  storage.getFileForOpening.mockResolvedValue({ name: ".psd" });
  await commands.exportFileSubHTML();
  expect(storage.getFileForSaving).toHaveBeenCalledWith(".psd.subset", { types: ["html"] });
});

import { currentSource, exportDocument, ExportFormat, exportFormats, Source } from "./export";
import { Job, ps, storage, uxp } from "./host";

const find = (id: string) => document.getElementById(id)!;
const current = find("current") as HTMLButtonElement;
const choose = find("choose") as HTMLButtonElement;
const cancel = find("cancel") as HTMLButtonElement;
const subHTML = find("subhtml") as HTMLInputElement;
let job: Job | undefined;

function refresh() {
  const hasDocument = ps.app.documents.length > 0;
  current.disabled = !!job || !hasDocument;
  choose.disabled = !!job;
  cancel.hidden = !job;
  find("source").textContent = hasDocument ? ps.app.activeDocument.title : "尚未打开文档";
}
async function start(fromFile: boolean, format: ExportFormat, fromMenu = false) {
  if (job) return;
  let source: Source | undefined = currentSource();
  const activeName: string = ps.app.documents.length ? ps.app.activeDocument.title : "document";
  job = {
    cancelled: false,
    progress: (message) => {
      find("status").textContent = message;
    },
  };
  refresh();
  find("details").textContent = "";
  try {
    let name = activeName;
    if (fromFile) {
      const entry = await storage.getFileForOpening({ types: ["psd"] });
      if (!entry || job.cancelled) {
        find("status").textContent = "已取消";
        return;
      }
      source = { kind: "file", entry };
      name = entry.name;
    }
    if (!source) throw new Error("请打开或选择一份 PSD");
    // The native save dialog appends the selected type to the suggested base name.
    const stem = name.replace(/\.[^./\\]+$/, "") || name;
    const suggested = format === "subhtml" ? stem + ".subset" : stem;
    const target = await storage.getFileForSaving(suggested, {
      types: [exportFormats[format].extension],
    });
    if (!target || job.cancelled) {
      find("status").textContent = "已取消";
      return;
    }
    const result = await exportDocument(source, target, job, format);
    find("status").textContent =
      "已导出 " + target.name + (result.reused ? "（已打开版本，包含未保存修改）" : "");
    const lines = result.layers.map((s) => "栅格化 · " + s).concat(result.warnings);
    find("details").textContent = lines.join("\n");
    if (fromMenu) await ps.app.showAlert([find("status").textContent, ...lines].join("\n"));
  } catch (error) {
    find("status").textContent = job.cancelled
      ? "已取消导出"
      : "导出未完成 · " + (error instanceof Error ? error.message : String(error));
    if (fromMenu && !job.cancelled) await ps.app.showAlert(find("status").textContent);
  } finally {
    job = undefined;
    refresh();
  }
}
function panelFormat(): ExportFormat {
  return subHTML.checked ? "subhtml" : "pagx";
}
current.addEventListener("click", () => start(false, panelFormat()));
choose.addEventListener("click", () => start(true, panelFormat()));
cancel.addEventListener("click", () => {
  if (job) {
    job.cancelled = true;
    find("status").textContent = "正在取消…";
  }
});
const events = ["open", "close", "select", "make"];
function changed() {
  if (!job) refresh();
}
let listening = false;
uxp.entrypoints.setup({
  commands: {
    exportCurrent: () => start(false, "pagx", true),
    exportFile: () => start(true, "pagx", true),
    exportCurrentSubHTML: () => start(false, "subhtml", true),
    exportFileSubHTML: () => start(true, "subhtml", true),
  },
  panels: {
    pagxExport: {
      async show() {
        if (!listening) {
          await ps.action.addNotificationListener(events, changed);
          listening = true;
        }
        refresh();
      },
      async hide() {
        if (listening) {
          await ps.action.removeNotificationListener(events, changed);
          listening = false;
        }
      },
    },
  },
});
refresh();

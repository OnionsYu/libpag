import { emitSubset, Assets } from "../core/converter/emit";
import { planDocument } from "../core/converter/plan";
import { activate, Addon, capture, check, getAddon, Job, ps, readDocument, storage } from "./host";

import { vectorColorCopy } from "./color";

export type Source = { kind: "current"; id: number } | { kind: "file"; entry: any };
export const exportFormats = {
  pagx: { label: "PAGX", extension: "pagx" },
  subhtml: { label: "subHTML", extension: "html" },
} as const;
export type ExportFormat = keyof typeof exportFormats;
export interface ExportResult {
  layers: string[];
  warnings: string[];
  reused: boolean;
}
export function currentSource(): Source | undefined {
  if (ps.app.documents.length) return { kind: "current", id: ps.app.activeDocument.id };
}
async function clean(entry: any) {
  if (entry.isFolder) for (const child of await entry.getEntries()) await clean(child);
  await entry.delete();
}
function documents(): any[] {
  return Array.from(ps.app.documents);
}
function matchesFile(document: any, entry: any, addon: Addon): boolean {
  try {
    return (
      typeof document.path === "string" &&
      !!document.path &&
      addon.sameFile(document.path, entry.nativePath)
    );
  } catch {
    return false;
  } // An unsaved or cloud document may have no local path.
}

export async function exportDocument(
  source: Source,
  destination: any,
  job: Job,
  format: ExportFormat = "pagx",
): Promise<ExportResult> {
  const { label, extension } = exportFormats[format];
  if (!destination.name.toLowerCase().endsWith("." + extension))
    throw new Error("请选择扩展名为 ." + extension + " 的目标文件");
  const addon = await getAddon();
  let temp: any;
  const notes: string[] = [];
  let reused = false;
  let restore: number | undefined;
  let activated: number | undefined;
  const warnings: string[] = [];
  try {
    if (format === "pagx") {
      const folder = await storage.getTemporaryFolder();
      temp = await folder.createFolder(
        "pagx-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2),
      );
    }
    const assetsFolder = temp ? await temp.createFolder("assets") : undefined;
    const html = await ps.core.executeAsModal(
      async (ctx: any) => {
        const open = documents(),
          initial = ps.app.documents.length ? ps.app.activeDocument.id : undefined;
        restore = initial;
        ctx.onCancel = () => {
          job.cancelled = true;
        };
        let document: any;
        try {
          check(job, ctx);
          if (source.kind === "current") {
            document = open.find((d) => d.id === source.id);
            if (!document) throw new Error("选择的源文档已关闭");
          } else {
            document = open.find((d) => matchesFile(d, source.entry, addon));
            if (!document) document = await ps.app.open(source.entry);
            reused = open.some((d) => d.id === document.id);
            if (!reused) await ctx.hostControl.registerAutoCloseDocument(document.id);
          }
          activated = document.id;
          await activate(document.id);
          job.progress("正在读取 " + document.title, 0);
          const normalized = await vectorColorCopy(document, ctx);
          const inputDocument = normalized || document;
          await activate(inputDocument.id);
          const snapshot = await readDocument(
            inputDocument,
            addon,
            job,
            ctx,
            source.kind === "file" && !reused && !normalized ? source.entry : undefined,
            { sources: new Map(), opening: new Set(), notes },
          );
          const plan = planDocument(snapshot);
          const assets: Assets = new Map();
          for (let i = 0; i < plan.rasters.length; i++) {
            check(job, ctx);
            const layer = plan.rasters[i];
            const fraction = i / plan.rasters.length;
            job.progress("正在导出 " + layer.name, fraction);
            ctx.reportProgress({ value: fraction, commandName: "导出 " + layer.name });
            assets.set(
              layer.id,
              await capture(inputDocument, snapshot, layer, assetsFolder, addon, ctx),
            );
            if (layer.reason) notes.push(layer.name + " · " + layer.reason);
          }
          check(job, ctx);
          return emitSubset(snapshot, plan, assets, format === "subhtml");
        } finally {
          if (
            !ctx.isCancelled &&
            initial !== undefined &&
            documents().some((d) => d.id === initial)
          )
            await activate(initial);
        }
      },
      { commandName: "导出 " + label },
    );
    check(job);
    job.progress("正在写入 " + label, 1);
    check(job);
    if (format === "subhtml") {
      addon.writeSubHTML(destination.nativePath, html);
    } else {
      const input = await temp.createFile("scene.subset.html", { overwrite: true });
      await input.write(html);
      check(job);
      warnings.push(...addon.exportSubset(input.nativePath, destination.nativePath));
    }
    return { layers: notes, warnings, reused };
  } finally {
    // A cancelled Photoshop modal no longer accepts action commands. A fresh scope can restore
    // a previously open file after the host has automatically closed temporary documents.
    try {
      if (
        job.cancelled &&
        restore !== undefined &&
        restore !== activated &&
        ps.app.documents.length &&
        ps.app.activeDocument.id === activated &&
        documents().some((d) => d.id === restore)
      ) {
        const id = restore;
        await ps.core.executeAsModal(() => activate(id), { commandName: "恢复原文档" });
      }
    } finally {
      try {
        if (temp) await clean(temp);
      } catch (error) {
        warnings.push("未能清理临时文件 · " + String(error));
        console.warn(warnings[warnings.length - 1]);
      }
    }
  }
}

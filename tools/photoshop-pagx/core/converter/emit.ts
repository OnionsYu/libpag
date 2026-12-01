import { Bounds, PsDocument, TextRun } from "../ps-layers/model";
import { cssFamily, el, Element, serialize } from "../subhtml/document";
import { Node, Plan } from "./plan";

export interface Asset {
  src: string;
  bounds: Bounds;
}
export type Assets = Map<string, Asset | null>;
function geometry(box: Bounds, x: number, y: number): string {
  return `position:absolute;left:${box.left - x}px;top:${box.top - y}px;width:${box.right - box.left}px;height:${box.bottom - box.top}px;`;
}
function textStyle(run: TextRun): string {
  return `font-family:${cssFamily(run.family)};font-size:${run.size}px;font-weight:${run.weight};font-style:${run.italic ? "italic" : "normal"};color:${run.color};letter-spacing:${run.tracking}px;`;
}
export function emitSubset(doc: PsDocument, plan: Plan, assets: Assets, standalone = false): string {
  function emit(node: Node, x: number, y: number): Element[] {
    const attrs = { id: node.id, name: node.name };
    const b = node.bounds;
    const w = b.right - b.left,
      h = b.bottom - b.top;
    if (node.kind === "raster") {
      if (!assets.has(node.id)) throw new Error("Missing capture for " + node.name);
      const asset = assets.get(node.id);
      if (!asset) return [];
      return [el("img", { ...attrs, src: asset.src, style: geometry(asset.bounds, x, y) })];
    }
    let style = geometry(b, x, y);
    if (node.opacity !== 1) style += `opacity:${node.opacity};`;
    if (node.kind === "group") {
      if (node.isolated) style += "isolation:isolate;";
      if (node.background !== undefined)
        style += `overflow:hidden;background-color:${node.background};`;
      return [
        el(
          "div",
          { ...attrs, style, "data-pagx-paint-order": "fixed" },
          node.children.flatMap((child) => emit(child, b.left, b.top)),
        ),
      ];
    }
    const svg = (child: Element) =>
      el("svg", { ...attrs, style, width: w, height: h, viewBox: `0 0 ${w} ${h}` }, [child]);
    if (node.kind === "path") {
      const { d, fill, rule, stroke } = node.content;
      return [
        svg(
          el("path", {
            d,
            fill,
            "fill-rule": rule,
            ...(stroke ? { stroke: stroke.color, "stroke-width": stroke.width } : {}),
          }),
        ),
      ];
    }
    const t = node.content;
    if (t.baseline) {
      const run = t.runs[0];
      const anchor = t.align === "right" ? "end" : t.align === "center" ? "middle" : "start";
      return [
        svg(
          el(
            "text",
            {
              x: t.baseline.x - b.left,
              y: t.baseline.y - b.top,
              "text-anchor": anchor,
              "xml:space": "preserve",
              "font-family": run.family,
              "font-size": run.size,
              "font-weight": run.weight,
              "font-style": run.italic ? "italic" : "normal",
              "letter-spacing": run.tracking,
              fill: run.color,
            },
            [run.text],
          ),
        ),
      ];
    }
    const children: Element[] = [];
    for (const run of t.runs) {
      run.text.split(/\r\n|\r|\n/).forEach((line, i) => {
        if (i) children.push(el("br"));
        if (line) children.push(el("span", { style: textStyle(run) }, [line]));
      });
    }
    const paragraph =
      textStyle(t.runs[0]) +
      `margin:0;width:${w}px;text-align:${t.align};line-height:${t.lineHeight}px;white-space:${t.wrap ? "pre-wrap" : "pre"};`;
    return [el("div", { ...attrs, style }, [el("p", { style: paragraph }, children)])];
  }
  const body = el(
    "body",
    { style: `width:${doc.width}px;height:${doc.height}px;`, "data-pagx-paint-order": "fixed" },
    plan.nodes.flatMap((node) => emit(node, 0, 0)),
  );
  if (!standalone) return serialize(el("html", {}, [body]));
  // In a browser the Photoshop canvas can be smaller or larger than the viewport.
  body.attributes.style += "position:relative;margin:0;overflow:hidden;";
  const head = el("head", {}, [el("meta", { charset: "utf-8" })]);
  return "<!DOCTYPE html>\n" + serialize(el("html", { style: "overflow:auto;" }, [head, body]));
}

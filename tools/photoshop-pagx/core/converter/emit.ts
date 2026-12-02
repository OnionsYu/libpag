import { Bounds, PsDocument, TextRun } from "../ps-layers/model";
import { cssFamily, el, Element, serialize } from "../subhtml/document";
import { maskStyle } from "./mask";
import { styledShape } from "./effects";
import { shapeElements } from "./shape";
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
export function emitScene(plan: Plan, assets: Assets): Element[] {
  function emit(node: Node, x: number, y: number): Element[] {
    const filter =
      node.kind === "instance" ? node.content.blurs?.map((r) => `blur(${r}px)`).join(" ") : "";
    if (!node.masks?.length && !filter) return emitContent(node, x, y);
    const box = node.bounds,
      children = emitContent({ ...node, blendMode: undefined, opacity: 1 }, box.left, box.top);
    if (!children.length) return [];
    children[0].attributes.id = node.id + "-content";
    delete children[0].attributes.name;
    let result = children;
    const masks = node.masks || [];
    if (filter) {
      const sole = !masks.length;
      const pair = node.kind === "instance" && node.content.filterMasks;
      const local = geometry(box, box.left, box.top);
      if (pair) {
        const unfiltered = emitContent(
          { ...node, id: node.id + "-original", blendMode: undefined, opacity: 1 },
          box.left,
          box.top,
        );
        delete unfiltered[0].attributes.name;
        // A filter mask interpolates premultiplied colors AND alpha. Complementary
        // coverage followed by addition handles translucent pixels and soft mask edges.
        result = [
          el("div", { style: local + maskStyle(pair.original, box) }, unfiltered),
          el(
            "div",
            { style: local + maskStyle(pair.filtered, box) + "mix-blend-mode:plus-lighter;" },
            [el("div", { style: local + `filter:${filter};` }, result)],
          ),
        ];
      }
      result = [
        el(
          "div",
          {
            ...(sole ? { id: node.id, name: node.name } : {}),
            style:
              geometry(box, sole ? x : box.left, sole ? y : box.top) +
              (pair ? "isolation:isolate;" : `filter:${filter};`) +
              (sole ? compositing(node) : ""),
          },
          result,
        ),
      ];
    }
    for (let i = masks.length - 1; i >= 0; i--) {
      result = [
        el(
          "div",
          {
            ...(i === 0 ? { id: node.id, name: node.name } : {}),
            style:
              geometry(box, i === 0 ? x : box.left, i === 0 ? y : box.top) +
              maskStyle(masks[i], box) +
              (i === 0 ? compositing(node) : ""),
          },
          result,
        ),
      ];
    }
    return result;
  }
  function compositing(node: Node): string {
    return (
      (node.blendMode ? `mix-blend-mode:${node.blendMode};` : "") +
      (node.opacity !== undefined && node.opacity !== 1 ? `opacity:${node.opacity};` : "")
    );
  }
  function emitContent(node: Node, x: number, y: number): Element[] {
    const attrs = { id: node.id, name: node.name };
    const b = node.bounds;
    const w = b.right - b.left,
      h = b.bottom - b.top;
    if (node.kind === "raster") {
      if (!assets.has(node.id)) throw new Error("Missing capture for " + node.name);
      const asset = assets.get(node.id);
      if (!asset) return [];
      return [
        el("img", {
          ...attrs,
          src: asset.src,
          style: geometry(asset.bounds, x, y) + compositing(node),
        }),
      ];
    }
    let style = geometry(b, x, y) + compositing(node);
    if (node.kind === "instance") {
      const { source, matrix } = node.content;
      const m = matrix.slice(),
        pos = m.length === 6 ? 4 : 12;
      // A projective translation is applied after perspective division.
      if (m.length === 16) {
        m[0] -= x * m[3];
        m[1] -= y * m[3];
        m[4] -= x * m[7];
        m[5] -= y * m[7];
      }
      m[pos] -= x;
      m[pos + 1] -= y;
      const style =
        `position:absolute;left:0;top:0;width:${source.width}px;height:${source.height}px;transform-origin:0 0;transform:${m.length === 6 ? "matrix" : "matrix3d"}(${m.join(",")});` +
        compositing(node);
      return [
        el(
          "div",
          { ...attrs, style, "data-pagx-composition": source.id, "data-pagx-paint-order": "fixed" },
          source.elements.map((e) => scopeElement(e, node.id + "-")),
        ),
      ];
    }
    if (node.kind === "image")
      return [
        el("img", {
          ...attrs,
          src: node.content.src,
          style: geometry(node.content.bounds, x, y) + compositing(node),
        }),
      ];
    if (node.kind === "group") {
      if (node.isolated) style += "isolation:isolate;";
      if (node.invert !== undefined) style += `filter:invert(${node.invert});`;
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
    if (node.kind === "path") {
      return [
        el(
          "svg",
          { ...attrs, style, width: w, height: h, viewBox: `0 0 ${w} ${h}` },
          node.content.effects
            ? styledShape(node.content, node.id, w, h)
            : shapeElements(node.content, node.id, w, h),
        ),
      ];
    }
    const t = node.content;
    if (t.matrix && t.anchor)
      style += `transform-origin:${t.anchor.x - b.left}px ${t.anchor.y - b.top}px;transform:matrix(${t.matrix.join(",")});`;
    if (t.positions || t.baseline) {
      const anchor = t.positions
        ? "start"
        : t.align === "right"
          ? "end"
          : t.align === "center"
            ? "middle"
            : "start";
      const positions = t.positions || [{ ...t.baseline!, run: t.runs[0] }];
      return [
        el(
          "svg",
          { ...attrs, style, width: w, height: h, viewBox: `0 0 ${w} ${h}` },
          positions.map(({ x: bx, y: by, run }) =>
            el(
              "text",
              {
                x: bx - b.left,
                y: by - b.top,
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
      (t.vertical ? `writing-mode:vertical-rl;height:${h}px;` : "") +
      `margin:0;width:${w}px;text-align:${t.align};line-height:${t.vertical && !t.wrap ? w : t.lineHeight}px;white-space:${t.wrap ? "pre-wrap" : "pre"};`;
    return [el("div", { ...attrs, style }, [el("p", { style: paragraph }, children)])];
  }
  return plan.nodes.flatMap((node) => emit(node, 0, 0));
}
function scopeElement(src: Element, prefix: string): Element {
  const attrs = { ...src.attributes };
  for (const [key, value] of Object.entries(attrs)) {
    if (typeof value !== "string") continue;
    if (key === "id" || key === "data-pagx-stops") attrs[key] = prefix + value;
    else if (key === "data-pagx-path-ops")
      attrs[key] = value.replace(/:(\S+)/g, ":" + prefix + "$1");
    else if (key === "href" && value.startsWith("#")) attrs[key] = "#" + prefix + value.slice(1);
    else if (!value.includes("data:"))
      attrs[key] = value.replace(/url\(#([^)]+)\)/g, "url(#" + prefix + "$1)");
  }
  return el(
    src.tag,
    attrs,
    src.children.map((c) => (typeof c === "string" ? c : scopeElement(c, prefix))),
  );
}
export function emitSubset(
  doc: PsDocument,
  plan: Plan,
  assets: Assets,
  standalone = false,
): string {
  const body = el(
    "body",
    { style: `width:${doc.width}px;height:${doc.height}px;`, "data-pagx-paint-order": "fixed" },
    emitScene(plan, assets),
  );
  if (!standalone) return serialize(el("html", {}, [body]));
  // In a browser the Photoshop canvas can be smaller or larger than the viewport.
  body.attributes.style += "position:relative;margin:0;overflow:hidden;";
  const head = el("head", {}, [el("meta", { charset: "utf-8" })]);
  return "<!DOCTYPE html>\n" + serialize(el("html", { style: "overflow:auto;" }, [head, body]));
}

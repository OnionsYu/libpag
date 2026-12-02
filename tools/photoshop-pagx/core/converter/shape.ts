import { extendedGradient } from "./gradient";
import { Geometry, Paint, PathContent } from "../ps-layers/model";
import { Attributes, el, Element } from "../subhtml/document";

export function geometryElement(shape: Geometry, attrs: Attributes): Element {
  if (shape.primitive) {
    const { type, bounds: b } = shape.primitive;
    const width = b.right - b.left,
      height = b.bottom - b.top;
    if (type === "rect")
      return el("rect", {
        x: b.left,
        y: b.top,
        width,
        height,
        ...(shape.primitive.radius
          ? { rx: shape.primitive.radius, ry: shape.primitive.radius }
          : {}),
        ...attrs,
      });
    return el("ellipse", {
      cx: b.left + width / 2,
      cy: b.top + height / 2,
      rx: width / 2,
      ry: height / 2,
      ...attrs,
    });
  }
  return el("path", { d: shape.d, ...attrs });
}
export function shapeElements(
  content: PathContent,
  id: string,
  width: number,
  height: number,
): Element[] {
  const defs: Element[] = [],
    result: Element[] = [];
  function paint(value: Paint, name: string) {
    if (typeof value === "string") return value;
    const key = id + "-" + name;
    if (value.kind === "conic" || value.kind === "diamond") {
      defs.push(...extendedGradient(value, key, width, height));
      return "url(#" + key + ")";
    }
    if (value.kind === "pattern") {
      defs.push(
        el(
          "pattern",
          {
            id: key,
            patternUnits: "userSpaceOnUse",
            "data-pagx-image-tile": "repeat",
            width: value.width,
            height: value.height,
            patternTransform: "matrix(" + value.matrix.join(" ") + ")",
          },
          [el("image", { href: value.src, width: value.width, height: value.height })],
        ),
      );
    } else {
      const attrs: Attributes = { id: key, gradientUnits: "userSpaceOnUse" };
      if (value.kind === "linear")
        Object.assign(attrs, {
          x1: value.x,
          y1: value.y,
          x2: value.x + value.dx,
          y2: value.y + value.dy,
        });
      else Object.assign(attrs, { cx: value.x, cy: value.y, r: Math.hypot(value.dx, value.dy) });
      defs.push(
        el(
          value.kind === "linear" ? "linearGradient" : "radialGradient",
          attrs,
          value.stops.map((s) =>
            el("stop", { offset: s.offset, "stop-color": s.color, "stop-opacity": s.alpha }),
          ),
        ),
      );
    }
    return "url(#" + key + ")";
  }
  const geometry: Attributes = { "fill-rule": content.rule };
  if (content.components) {
    geometry["data-pagx-path-ops"] = content.components
      .map((c, i) => {
        const key = id + "-operand-" + i;
        defs.push(el("path", { id: key, d: c.d }));
        return c.operation + ":" + key;
      })
      .join(" ");
  }
  const fill = paint(content.fill, "fill");
  const stroke = content.stroke;
  if (!stroke) result.push(geometryElement(content, { ...geometry, fill }));
  else if (stroke.outline) {
    if (fill !== "none") result.push(geometryElement(content, { ...geometry, fill }));
    result.push(
      geometryElement(stroke.outline, {
        "fill-rule": stroke.outline.rule,
        fill: paint(stroke.color, "stroke"),
        "fill-opacity": stroke.alpha,
      }),
    );
  } else {
    const a: Attributes = {
      ...geometry,
      fill,
      stroke: paint(stroke.color, "stroke"),
      "stroke-width": stroke.width,
      "stroke-opacity": stroke.alpha,
      "stroke-linecap": stroke.cap,
      "stroke-linejoin": stroke.join,
      "stroke-miterlimit": stroke.miter,
    };
    if (stroke.dashes.length)
      Object.assign(a, {
        "stroke-dasharray": stroke.dashes.join(" "),
        "stroke-dashoffset": stroke.offset,
      });
    if (stroke.align !== "center") {
      if (fill !== "none") result.push(geometryElement(content, { ...geometry, fill }));
      const key = id + "-stroke-limit";
      if (stroke.align === "inside") {
        defs.push(
          el("clipPath", { id: key }, [geometryElement(content, { "clip-rule": content.rule })]),
        );
        a["clip-path"] = "url(#" + key + ")";
      } else {
        defs.push(
          el("mask", { id: key, maskUnits: "userSpaceOnUse", x: 0, y: 0, width, height }, [
            el("rect", { width, height, fill: "white" }),
            geometryElement(content, { fill: "black", "fill-rule": content.rule }),
          ]),
        );
        a.mask = "url(#" + key + ")";
      }
      a.fill = "none";
      a["stroke-width"] = 2 * stroke.width;
      a["data-pagx-stroke-align"] = stroke.align;
    }
    result.push(geometryElement(content, a));
  }
  return defs.length ? [el("defs", {}, defs), ...result] : result;
}

import type { GradientPaint } from "../ps-layers/model";
import { el, Element } from "../subhtml/document";

type Stop = GradientPaint["stops"][number];
function premultiplied(stop: Stop): number[] {
  return [1, 3, 5]
    .map((i) => parseInt(stop.color.slice(i, i + 2), 16) * stop.alpha)
    .concat(stop.alpha * 255);
}

export function extendedGradient(
  p: GradientPaint,
  key: string,
  width: number,
  height: number,
): Element[] {
  const stops = key + "-stops",
    radius = Math.hypot(p.dx, p.dy),
    angle = Math.atan2(p.dy, p.dx);
  const defs: Element[] = [
    el(
      "linearGradient",
      { id: stops, gradientUnits: "userSpaceOnUse" },
      p.stops.map((s) =>
        el("stop", { offset: s.offset, "stop-color": s.color, "stop-opacity": s.alpha }),
      ),
    ),
  ];
  const children: Element[] = [];
  const extent = 2 * (Math.hypot(width, height) + Math.hypot(p.x, p.y)) + 1;
  if (p.kind === "conic") {
    // SVG patterns cannot display CSS conic-gradient through foreignObject in Chromium.
    // Subdivide by premultiplied colour change, not output resolution. Shared edges are
    // un-antialiased inside the paint server; the painted shape keeps its own antialiasing.
    function ray(offset: number): string {
      const a = angle + 2 * Math.PI * offset;
      return p.x + extent * Math.cos(a) + " " + (p.y + extent * Math.sin(a));
    }
    for (let j = 1; j < p.stops.length; j++) {
      const left = p.stops[j - 1],
        right = p.stops[j],
        span = right.offset - left.offset;
      if (span <= 0) continue;
      const a = premultiplied(left),
        b = premultiplied(right);
      const count = Math.ceil(Math.max(span * 4, ...a.map((v, i) => Math.abs(b[i] - v) / 2)));
      for (let k = 0; k < count; k++) {
        const t = (k + 0.5) / count,
          rgba = a.map((v, i) => v + (b[i] - v) * t);
        const color =
          "#" +
          rgba
            .slice(0, 3)
            .map((v) =>
              Math.round(rgba[3] ? (v * 255) / rgba[3] : 0)
                .toString(16)
                .padStart(2, "0"),
            )
            .join("");
        children.push(
          el("path", {
            d: `M${p.x} ${p.y}L${ray(left.offset + (span * k) / count)}L${ray(left.offset + (span * (k + 1)) / count)}Z`,
            fill: color,
            "fill-opacity": rgba[3] / 255,
            "shape-rendering": "crispEdges",
          }),
        );
      }
    }
  } else {
    const ux = p.dx / radius,
      uy = p.dy / radius;
    for (const i of [-1, 1])
      for (const j of [-1, 1]) {
        const ax = i * ux,
          ay = i * uy,
          bx = -j * uy,
          by = j * ux,
          id = key + "-face-" + children.length;
        defs.push(
          el("linearGradient", {
            id,
            href: "#" + stops,
            gradientUnits: "userSpaceOnUse",
            x1: p.x,
            y1: p.y,
            x2: p.x + ((ax + bx) * radius) / 2,
            y2: p.y + ((ay + by) * radius) / 2,
          }),
        );
        children.push(
          el("path", {
            fill: "url(#" + id + ")",
            "shape-rendering": "crispEdges",
            d: `M${p.x} ${p.y}l${ax * extent} ${ay * extent}l${(bx - ax) * extent} ${(by - ay) * extent}Z`,
          }),
        );
      }
  }
  defs.push(
    el(
      "pattern",
      {
        id: key,
        width,
        height,
        patternUnits: "userSpaceOnUse",
        "data-pagx-gradient": p.kind,
        "data-pagx-stops": stops,
        "data-pagx-center": [p.x, p.y].join(" "),
        "data-pagx-axis": [p.dx, p.dy].join(" "),
      },
      children,
    ),
  );
  return defs;
}

import {
  Bounds,
  Content,
  Geometry,
  GradientPaint,
  Paint,
  PathComponent,
  PathContent,
  TilePaint,
  nonempty,
} from "./model";
import { Descriptor, length, number, rect, rgb } from "./descriptors";

export type Combine = (operands: string) => string;
const operations: Record<string, PathComponent["operation"]> = {
  add: "union",
  subtract: "difference",
  intersect: "intersect",
  xor: "xor",
};
function rectangle(b: Bounds): string {
  return `M${b.left} ${b.top}H${b.right}V${b.bottom}H${b.left}Z`;
}
function local(b: Bounds, origin: Bounds): Bounds {
  return {
    left: b.left - origin.left,
    right: b.right - origin.left,
    top: b.top - origin.top,
    bottom: b.bottom - origin.top,
  };
}
export function readGeometry(
  path: Descriptor | undefined,
  box: Bounds,
  ppi: number,
  extent: Bounds,
  combine: Combine,
  flags?: { invert?: boolean; fillStartsWithAllPixels?: boolean },
): Geometry | undefined {
  const inputs: Descriptor[] = path?.pathContents?.pathComponents || [];
  if (!inputs.length) return;
  const canvas = rectangle(local(extent, box));
  const components: PathComponent[] = [];
  if (flags?.fillStartsWithAllPixels)
    components.push({ operation: "union", rule: "nonzero", d: canvas });
  for (const c of inputs) {
    const operation = operations[c.shapeOperation?._value];
    if (!operation || !Array.isArray(c.subpathListKey)) return;
    const commands: string[] = [];
    for (const sub of c.subpathListKey) {
      const points: Descriptor[] = sub.points || [];
      if (!points.length) continue;
      function xy(p: Descriptor): string {
        const x = length(p?.horizontal, ppi) - box.left,
          y = length(p?.vertical, ppi) - box.top;
        if (!Number.isFinite(x) || !Number.isFinite(y)) throw Error("无效的路径坐标");
        return x + " " + y;
      }
      commands.push("M" + xy(points[0].anchor));
      for (let i = 1; i < points.length + (sub.closedSubpath ? 1 : 0); i++) {
        const from = points[i - 1],
          to = points[i % points.length];
        const a = xy(from.forward || from.anchor),
          b = xy(to.backward || to.anchor),
          end = xy(to.anchor);
        commands.push(a === xy(from.anchor) && b === end ? "L" + end : "C" + [a, b, end].join(" "));
      }
      if (sub.closedSubpath) commands.push("Z");
    }
    if (commands.length)
      components.push({
        operation,
        rule: c.windingFill ? "nonzero" : "evenodd",
        d: commands.join(" "),
      });
  }
  if (flags?.invert) components.push({ operation: "xor", rule: "nonzero", d: canvas });
  if (!components.length) return;
  if (components.length === 1 && components[0].operation === "union") return components[0];
  if (components[0].operation !== "union")
    components.unshift({ operation: "union", rule: "nonzero", d: "M0 0" });
  const d = combine(components.map((c) => [c.operation, c.rule, c.d].join(" ")).join("\n"));
  // MergePath operands have winding geometry. Normalize a multi-contour even-odd operand
  // before attaching it to a modifier; independent Bézier contours remain editable.
  for (const c of components) {
    if (c.rule === "evenodd" && c.d.indexOf("M", 1) >= 0) c.d = combine("union evenodd " + c.d);
  }
  return { d, rule: "nonzero", components };
}
export type ColorStop = GradientPaint["stops"][number];
export interface PaintResources {
  gradient?: (paint: Descriptor) => ColorStop[] | undefined;
  pattern?: (id: string) => Omit<TilePaint, "matrix"> | undefined;
}
export function readPaint(
  value: Descriptor | undefined,
  box: Bounds,
  aligned: Bounds,
  extent: Bounds,
  resources: PaintResources,
): Paint | undefined {
  if (!value) return;
  if (value._obj === "solidColorLayer") return rgb(value.color);
  const b = local(value.align === false ? extent : aligned, box);
  const w = b.right - b.left,
    h = b.bottom - b.top;
  const scale = number(value.scale ?? 100) / 100;
  const angle = (number(value.angle ?? 0) * Math.PI) / 180,
    cos = Math.cos(angle),
    sin = -Math.sin(angle);
  if (!(scale > 0) || !Number.isFinite(angle) || !nonempty(b)) return;
  if (value._obj === "patternLayer") {
    const tile = resources.pattern?.(value.pattern?.ID);
    if (!tile) return;
    // Photoshop samples at integer pixel centres. SVG samples at (i + 0.5, j + 0.5).
    const tx = number(value.phase?.horizontal ?? 0) - box.left + (1 - scale * (cos - sin)) / 2;
    const ty = number(value.phase?.vertical ?? 0) - box.top + (1 - scale * (cos + sin)) / 2;
    return { ...tile, matrix: [scale * cos, scale * sin, -scale * sin, scale * cos, tx, ty] };
  }
  const type = value.type?._value;
  if (
    value._obj !== "gradientLayer" ||
    !["linear", "radial", "reflected", "angle", "diamond"].includes(type)
  )
    return;
  const stops = resources.gradient?.(value);
  if (!stops?.length) return;
  const cx = b.left + w * (0.5 + number(value.offset?.horizontal ?? 0) / 100);
  const cy = b.top + h * (0.5 + number(value.offset?.vertical ?? 0) / 100);
  const size = (scale * Math.min(w / Math.abs(cos || 1e-20), h / Math.abs(sin || 1e-20))) / 2;
  const dx = cos * size,
    dy = sin * size;
  let colors = value.reverse ? stops.map((s) => ({ ...s, offset: 1 - s.offset })).reverse() : stops;
  if (type === "reflected")
    colors = [
      ...colors.map((s) => ({ ...s, offset: (1 - s.offset) / 2 })).reverse(),
      ...colors.map((s) => ({ ...s, offset: (1 + s.offset) / 2 })),
    ];
  if (type === "angle" || type === "diamond") {
    // Angle and diamond fills use Photoshop's integer-centred raster coordinate system.
    // The half-pixel adjustment places the editable shader on the same sample grid as SVG.
    return {
      kind: type === "angle" ? "conic" : "diamond",
      x: Math.floor(cx) + 0.5,
      y: Math.floor(cy) + 0.5,
      dx,
      dy,
      stops: colors,
    };
  }
  return type === "radial"
    ? { kind: "radial", x: cx, y: cy, dx, dy, stops: colors }
    : { kind: "linear", x: cx - dx, y: cy - dy, dx: 2 * dx, dy: 2 * dy, stops: colors };
}
export function readShape(
  desc: Descriptor,
  path: Descriptor | undefined,
  box: Bounds,
  ppi: number,
  extent: Bounds,
  combine: Combine,
  resources: PaintResources,
  flags?: { invert?: boolean; fillStartsWithAllPixels?: boolean },
): Content {
  const fallback = (reason: string): Content => ({ kind: "appearance", reason });
  const hasMask = desc.hasVectorMask && desc.vectorMaskEnabled !== false;
  const geometry: Geometry | undefined = hasMask
    ? readGeometry(path, box, ppi, extent, combine, flags)
    : {
        d: rectangle(local(extent, box)),
        rule: "nonzero",
        primitive: { type: "rect", bounds: local(extent, box) },
      };
  if (!geometry) return fallback("未能读取形状的贝塞尔路径");
  const origin = desc.keyOriginType?.[0],
    transform = origin?.transform;
  const simple =
    hasMask &&
    !flags?.invert &&
    !flags?.fillStartsWithAllPixels &&
    path?.pathContents?.pathComponents?.length === 1 &&
    !geometry.components &&
    path.pathContents.pathComponents[0].subpathListKey.length === 1;
  const basis = rect(origin?.keyOriginShapeBBox, ppi);
  const stroke = desc.AGMStrokeStyleInfo;
  if (
    simple &&
    nonempty(basis) &&
    !origin.keyOriginShapeInvalidated &&
    !origin.keyShapeInvalidated &&
    !transform?.xy &&
    !transform?.yx &&
    path!.pathContents.pathComponents[0].subpathListKey[0].points.length <= 8 &&
    !stroke?.strokeStyleLineDashSet?.length
  ) {
    // Photoshop can store an already translated live-shape box and a nonzero origin transform
    // when it crops a smart object's PSB. Verify the current anchors before using the live box.
    const points = path!.pathContents.pathComponents[0].subpathListKey[0].points as Descriptor[];
    const xs = points.map((p) => length(p.anchor.horizontal, ppi)),
      ys = points.map((p) => length(p.anchor.vertical, ppi));
    const epsilon = Math.max(
      0.001,
      (extent.right - extent.left + extent.bottom - extent.top) / 0x1000000,
    );
    const matches =
      Math.abs(Math.min(...xs) - basis.left) <= epsilon &&
      Math.abs(Math.max(...xs) - basis.right) <= epsilon &&
      Math.abs(Math.min(...ys) - basis.top) <= epsilon &&
      Math.abs(Math.max(...ys) - basis.bottom) <= epsilon;
    if (matches && origin.keyOriginType === 5)
      geometry.primitive = { type: "ellipse", bounds: local(basis, box) };
    else if (matches && (origin.keyOriginType === 1 || origin.keyOriginType === 2)) {
      const radii = origin.keyOriginRRectRadii;
      const corners = radii
        ? ["topLeft", "topRight", "bottomLeft", "bottomRight"].map((k) => length(radii[k], ppi))
        : origin.keyOriginType === 1
          ? [0]
          : [];
      if (
        corners.length &&
        corners.every((v) => Number.isFinite(v) && v === corners[0] && v >= 0) &&
        (!corners[0] || !transform || (transform.xx === 1 && transform.yy === 1))
      )
        geometry.primitive = { type: "rect", bounds: local(basis, box), radius: corners[0] };
    }
  }
  const aligned =
    hasMask && nonempty(basis) && simple
      ? basis
      : hasMask && desc.pathBounds?.pathBounds
        ? rect(desc.pathBounds.pathBounds)
        : extent;
  const fill =
    desc.fillEnabled === false || stroke?.fillEnabled === false
      ? "none"
      : readPaint(desc.adjustment?.[0], box, aligned, extent, resources);
  if (!fill) return fallback("填充的颜色来源或插值无法读取");
  let outline: PathContent["stroke"];
  if (stroke?.strokeEnabled) {
    const color = readPaint(stroke.strokeStyleContent, box, aligned, extent, resources);
    const width = length(stroke.strokeStyleLineWidth, ppi);
    const align = (
      {
        strokeStyleAlignInside: "inside",
        strokeStyleAlignCenter: "center",
        strokeStyleAlignOutside: "outside",
      } as const
    )[stroke.strokeStyleLineAlignment?._value as "strokeStyleAlignCenter"];
    const cap = (
      {
        strokeStyleRoundCap: "round",
        strokeStyleSquareCap: "square",
        strokeStyleButtCap: "butt",
      } as const
    )[stroke.strokeStyleLineCapType?._value as "strokeStyleButtCap"];
    const join = (
      {
        strokeStyleMiterJoin: "miter",
        strokeStyleRoundJoin: "round",
        strokeStyleBevelJoin: "bevel",
      } as const
    )[stroke.strokeStyleLineJoinType?._value as "strokeStyleMiterJoin"];
    const resolution = number(stroke.strokeStyleResolution ?? ppi);
    const dashes: number[] = (stroke.strokeStyleLineDashSet ?? []).map((v: Descriptor) =>
      length(v, resolution),
    );
    if (
      !color ||
      !(width > 0) ||
      !align ||
      !cap ||
      !join ||
      dashes.some((v) => !Number.isFinite(v) || v < 0) ||
      (stroke.strokeStyleBlendMode?._value ?? "normal") !== "normal"
    )
      return fallback("描边绘制参数无法表达");
    outline = {
      color,
      width,
      align,
      cap,
      join,
      dashes,
      miter: number(stroke.strokeStyleMiterLimit ?? 4),
      alpha: number(stroke.strokeStyleOpacity ?? 100) / 100,
      offset: length(stroke.strokeStyleLineDashOffset ?? 0, resolution),
    };
  }
  if (
    hasMask &&
    (number(desc.vectorMaskDensity ?? 255) !== 255 || number(desc.vectorMaskFeather ?? 0) !== 0)
  ) {
    if (outline) return fallback("带描边的形状同时使用了蒙版羽化或浓度");
    // The fill layer spans the canvas, including outside the original contour when density < 1.
    const bounds = local(extent, box);
    return {
      kind: "path",
      d: rectangle(bounds),
      rule: "nonzero",
      primitive: { type: "rect", bounds },
      fill,
      shapeMask: {
        geometry,
        origin: { x: box.left, y: box.top },
        density: number(desc.vectorMaskDensity ?? 255) / 255,
        feather: number(desc.vectorMaskFeather ?? 0),
      },
    };
  }
  return { kind: "path", ...geometry, fill, stroke: outline };
}

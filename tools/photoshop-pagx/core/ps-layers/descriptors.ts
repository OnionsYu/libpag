import { Bounds, Content, nonempty, PathContent, PsDocument, TextContent, TextRun } from "./model";

// Action Manager descriptors have optional, kind-specific keys; normalize them only at this boundary.
export type Descriptor = Record<string, any>;
export function number(value: any): number {
  return typeof value === "number" ? value : typeof value?._value === "number" ? value._value : NaN;
}
function length(value: any, ppi: number): number {
  return number(value) * (value?._unit === "pointsUnit" ? ppi / 72 : 1);
}
export function rect(value: Descriptor | undefined, ppi = 72): Bounds {
  return {
    left: length(value?.left, ppi),
    top: length(value?.top, ppi),
    right: length(value?.right, ppi),
    bottom: length(value?.bottom, ppi),
  };
}
export function rgb(color: Descriptor | undefined): string | undefined {
  const rgb = [number(color?.red), number(color?.green ?? color?.grain), number(color?.blue)];
  if (!rgb.every(Number.isFinite)) return;
  return (
    "#" +
    rgb
      .map((c) =>
        Math.min(255, Math.max(0, Math.round(c)))
          .toString(16)
          .padStart(2, "0"),
      )
      .join("")
  );
}
function identity(m?: Descriptor): boolean {
  return !m || ((m.xx ?? 1) === 1 && (m.yy ?? 1) === 1 && !(m.xy || m.yx || m.tx || m.ty));
}
function appearance(reason: string): Content {
  return { kind: "appearance", reason };
}

export function readText(
  t: Descriptor,
  bounds: Bounds,
  doc: Pick<PsDocument, "width" | "height" | "resolution">,
): Content {
  const shapes = t.textShape ?? [];
  const shape = shapes[0];
  const type = shape?.char?._value;
  const content: string = t.textKey ?? "";
  const paragraphs: Descriptor[] = t.paragraphStyleRange ?? [];
  const paragraph = paragraphs[0]?.paragraphStyle ?? {};
  if (
    !content ||
    shapes.length !== 1 ||
    !["box", "paint"].includes(type) ||
    (t.warp?.warpStyle?._value ?? "warpNone") !== "warpNone" ||
    !identity(t.transform) ||
    !identity(shape.transform) ||
    (t.orientation?._value ?? "horizontal") !== "horizontal" ||
    (shape.columnCount ?? 1) !== 1 ||
    (shape.rowCount ?? 1) !== 1 ||
    (t.kerningRange?.length ?? 0) > 0
  )
    return appearance("路径、变形或复杂文字排版");
  const alignments: Record<string, TextContent["align"]> = {
    left: "left",
    center: "center",
    right: "right",
    justifyAll: "justify",
  };
  const align = alignments[paragraph.align?._value ?? "left"];
  if (
    !align ||
    paragraphs.some((p) => {
      const s = p.paragraphStyle ?? {};
      return (
        (s.align?._value ?? "left") !== (paragraph.align?._value ?? "left") ||
        (s.directionType?._value ?? "dirLeftToRight") !== "dirLeftToRight" ||
        ["startIndent", "endIndent", "firstLineIndent", "spaceBefore", "spaceAfter"].some(
          (k) => number(s[k] ?? 0) !== 0,
        )
      );
    })
  )
    return appearance("段落方向、对齐或缩进");
  const sourceRanges: Descriptor[] = t.textStyleRange ?? [];
  const runs: TextRun[] = [];
  let last = 0,
    lineHeight = 0;
  for (const range of sourceRanges) {
    const end = Math.min(range.to, content.length);
    if (end <= last) continue; // Photoshop includes a virtual paragraph terminator.
    if (range.from !== last) return appearance("文字样式范围不连续");
    const own = range.textStyle ?? {};
    const para = paragraphs.find((p) => range.from >= p.from && range.from < p.to);
    const style = { ...(para?.paragraphStyle?.defaultStyle ?? {}), ...own.baseParentStyle, ...own };
    const size = length(style.size, doc.resolution);
    const color = rgb(style.color);
    const family = style.fontName;
    const face = String(style.fontStyleName ?? "Regular");
    if (
      !family ||
      !color ||
      !(size > 0) ||
      style.fontAvailable === false ||
      (style.horizontalScale ?? 100) !== 100 ||
      (style.verticalScale ?? 100) !== 100 ||
      number(style.baselineShift ?? 0) !== 0 ||
      style.syntheticBold ||
      style.syntheticItalic ||
      (style.fontCaps?._value ?? "normal") !== "normal" ||
      (style.baseline?._value ?? "normal") !== "normal" ||
      (style.underline?._value ?? "underlineOff") !== "underlineOff" ||
      (style.strikethrough?._value ?? "strikethroughOff") !== "strikethroughOff"
    ) {
      return appearance("字体或文字样式需要 Photoshop 排版");
    }
    const weight = /black|heavy/i.test(face)
      ? 900
      : /semibold|demi/i.test(face)
        ? 600
        : /bold/i.test(face)
          ? 700
          : /medium/i.test(face)
            ? 500
            : /light/i.test(face)
              ? 300
              : 400;
    runs.push({
      text: content.slice(last, end),
      family,
      face,
      size,
      color,
      weight,
      italic: /italic|oblique/i.test(face),
      tracking: (number(style.tracking ?? 0) / 1000) * size,
    });
    const leading =
      style.autoLeading !== false
        ? size * (paragraph.autoLeadingPercentage ?? 1.2)
        : length(style.leading, doc.resolution);
    lineHeight = Math.max(
      lineHeight,
      Number.isFinite(leading) && leading > 0 ? leading : size * 1.2,
    );
    last = end;
  }
  if (!runs.length || last !== content.length) return appearance("缺少文字样式");
  const click = t.textClickPoint;
  if (
    !click ||
    click.horizontal?._unit !== "percentUnit" ||
    click.vertical?._unit !== "percentUnit"
  ) {
    return appearance("缺少文字定位点");
  }
  const x = (number(click.horizontal) * doc.width) / 100,
    y = (number(click.vertical) * doc.height) / 100;
  const baseline =
    type === "paint" && runs.length === 1 && !/[\r\n]/.test(content) ? { x, y } : undefined;
  let box = bounds;
  const local = rect(type === "box" ? shape.bounds : t.bounds, doc.resolution);
  if (nonempty(local))
    box = {
      left: x + local.left,
      top: y + local.top,
      right: x + local.right,
      bottom: y + local.bottom,
    };
  if (!nonempty(box)) return appearance("文字边界无效");
  return { kind: "text", box, align, runs, lineHeight, wrap: type === "box", baseline };
}

export function readShape(
  desc: Descriptor,
  path: Descriptor | undefined,
  box: Bounds,
  ppi: number,
): Content {
  const fallback = appearance("复杂填充、描边或矢量路径");
  const fill = rgb(desc.adjustment?.[0]?.color);
  const stroke = desc.AGMStrokeStyleInfo;
  if (
    !fill ||
    desc.vectorMaskEnabled === false ||
    number(desc.vectorMaskDensity ?? 255) !== 255 ||
    number(desc.vectorMaskFeather ?? 0) !== 0
  )
    return fallback;
  let outline: PathContent["stroke"];
  if (stroke?.strokeEnabled) {
    const color = rgb(stroke.strokeStyleContent?.color);
    const width = length(stroke.strokeStyleLineWidth, ppi);
    if (
      !color ||
      !(width > 0) ||
      stroke.strokeStyleLineAlignment?._value !== "strokeStyleAlignCenter" ||
      stroke.strokeStyleLineDashSet?.length ||
      number(stroke.strokeStyleOpacity ?? 100) !== 100
    )
      return fallback;
    outline = { color, width };
  }
  const components: Descriptor[] = path?.pathContents?.pathComponents ?? [];
  const parts = components[0]?.subpathListKey;
  if (
    components.length !== 1 ||
    parts?.length !== 1 ||
    components[0].shapeOperation?._value !== "add"
  )
    return fallback;
  const sub = parts[0];
  const points: Descriptor[] = sub.points ?? [];
  if (!sub.closedSubpath || points.length < 2) return fallback;
  const xy = (p: Descriptor | undefined) => [
    length(p?.horizontal, ppi) - box.left,
    length(p?.vertical, ppi) - box.top,
  ];
  const coords = points.map((p) => ({
    a: xy(p.anchor),
    f: xy(p.forward ?? p.anchor),
    b: xy(p.backward ?? p.anchor),
  }));
  if (coords.some((p) => [...p.a, ...p.f, ...p.b].some((v) => !Number.isFinite(v))))
    return fallback;
  const commands = ["M " + coords[0].a.join(" ")];
  for (let i = 0; i < coords.length; i++) {
    const p = coords[i],
      next = coords[(i + 1) % coords.length];
    commands.push("C " + [...p.f, ...next.b, ...next.a].join(" "));
  }
  commands.push("Z");
  return {
    kind: "path",
    d: commands.join(" "),
    fill: desc.fillEnabled === false || stroke?.fillEnabled === false ? "none" : fill,
    rule: "nonzero",
    stroke: outline,
  };
}

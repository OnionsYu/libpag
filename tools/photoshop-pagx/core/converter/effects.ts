import { PathContent } from "../ps-layers/model";
import { el, Element } from "../subhtml/document";
import { geometryElement, shapeElements } from "./shape";
export function styledShape(shape: PathContent, id: string, w: number, h: number): Element[] {
  const fx = shape.effects!,
    defs: Element[] = [],
    out: Element[] = [];
  const original = { ...shape, effects: undefined },
    silhouette = { ...original, fill: "#ffffff" };
  const mask = id + "-ink";
  defs.push(el("clipPath", { id: mask }, [geometryElement(shape, { "clip-rule": shape.rule })]));
  function shadow(s: (typeof fx.shadows)[number], i: number) {
    const key = id + "-shadow-" + i,
      children: Element[] = [
        el("feGaussianBlur", { in: "SourceAlpha", stdDeviation: s.sigma, result: "blur" }),
        el("feOffset", { in: "blur", dx: s.dx, dy: s.dy, result: "shift" }),
      ];
    if (s.inner)
      children.push(
        el("feComposite", {
          in: "shift",
          in2: "SourceAlpha",
          operator: "arithmetic",
          k2: -1,
          k3: 1,
          result: "inner",
        }),
      );
    const rgb = [1, 3, 5].map((i) => parseInt(s.color.slice(i, i + 2), 16) / 255);
    children.push(
      el("feColorMatrix", {
        in: s.inner ? "inner" : "shift",
        type: "matrix",
        values: rgb.map((v) => "0 0 0 0 " + v).join(" ") + " 0 0 0 " + s.alpha + " 0",
      }),
    );
    defs.push(
      el(
        "filter",
        {
          id: key,
          filterUnits: "userSpaceOnUse",
          x: 0,
          y: 0,
          width: w,
          height: h,
          "color-interpolation-filters": "sRGB",
        },
        children,
      ),
    );
    const elem = el(
      "g",
      { filter: "url(#" + key + ")", style: "mix-blend-mode:" + s.blend },
      shapeElements(silhouette, key, w, h),
    );
    if (!s.inner && s.knockout) {
      const cut = key + "-cut";
      defs.push(
        el("mask", { id: cut, maskUnits: "userSpaceOnUse", x: 0, y: 0, width: w, height: h }, [
          el("rect", { width: w, height: h, fill: "white" }),
          geometryElement(shape, { fill: "black", "fill-rule": shape.rule }),
        ]),
      );
      return el("g", { mask: "url(#" + cut + ")" }, [elem]);
    }
    return elem;
  }
  fx.shadows.forEach((s, i) => {
    if (!s.inner) out.push(shadow(s, i));
  });
  // Compose paint within one silhouette so the anti-aliased edge is covered exactly once.
  const rect: PathContent = {
    kind: "path",
    d: "",
    rule: "nonzero",
    primitive: { type: "rect", bounds: { left: 0, top: 0, right: w, bottom: h } },
    fill: shape.fill,
  };
  const inside: Element[] = [];
  if (fx.fillOpacity > 0)
    inside.push(el("g", { opacity: fx.fillOpacity }, shapeElements(rect, id + "-base", w, h)));
  for (const [i, overlay] of fx.overlays.entries())
    inside.push(
      el(
        "g",
        { opacity: overlay.alpha },
        shapeElements({ ...rect, fill: overlay.color }, id + "-overlay-" + i, w, h),
      ),
    );
  if (!fx.overlays.length && fx.fillOpacity > 0) {
    out.push(el("g", { opacity: fx.fillOpacity }, shapeElements(original, id + "-source", w, h)));
  } else if (inside.length) {
    out.push(el("g", { "clip-path": "url(#" + mask + ")", style: "isolation:isolate" }, inside));
  }
  fx.shadows.forEach((s, i) => {
    if (s.inner) out.push(shadow(s, i));
  });
  if (fx.frame)
    out.push(
      ...shapeElements({ ...original, fill: "none", stroke: fx.frame }, id + "-frame", w, h),
    );
  return [el("defs", {}, defs), ...out];
}

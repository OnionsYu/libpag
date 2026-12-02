import { Bounds, LayerMask } from "../ps-layers/model";
import { el, Element, serialize } from "../subhtml/document";
import { shapeElements } from "./shape";

// The mask has a document-space viewBox. Content and masks can therefore have independent origins.
export function maskStyle(mask: LayerMask, box: Bounds): string {
  const width = box.right - box.left,
    height = box.bottom - box.top;
  const attrs = { x: box.left, y: box.top, width, height };
  const body: Element[] = [];
  if (mask.density < 1)
    body.push(el("rect", { ...attrs, fill: "white", "fill-opacity": 1 - mask.density }));
  let ink: Element[];
  if ("geometry" in mask) {
    ink = shapeElements(
      { ...mask.geometry, kind: "path", fill: "white" },
      "operand",
      width,
      height,
    );
    if (mask.origin)
      ink = [el("g", { transform: `translate(${mask.origin.x} ${mask.origin.y})` }, ink)];
  } else {
    const b = mask.bounds,
      w = b.right - b.left,
      h = b.bottom - b.top;
    ink = [];
    if (mask.background) {
      // Paint only the exterior; transparent samples inside the image must stay transparent.
      const pad = Math.max(1, Math.ceil(mask.feather * 5));
      const left = Math.min(box.left, b.left) - pad,
        top = Math.min(box.top, b.top) - pad;
      const right = Math.max(box.right, b.right) + pad,
        bottom = Math.max(box.bottom, b.bottom) + pad;
      ink.push(
        el("path", {
          d: `M${left} ${top}H${right}V${bottom}H${left}Z M${b.left} ${b.top}H${b.right}V${b.bottom}H${b.left}Z`,
          fill: "white",
          "fill-rule": "evenodd",
        }),
      );
    }
    ink.push(el("image", { x: b.left, y: b.top, width: w, height: h, href: mask.src }));
  }
  if (mask.feather > 0) {
    const pad = Math.ceil(mask.feather * 5);
    body.push(
      el("defs", {}, [
        el(
          "filter",
          {
            id: "soft",
            filterUnits: "userSpaceOnUse",
            x: box.left - pad,
            y: box.top - pad,
            width: width + pad * 2,
            height: height + pad * 2,
          },
          [el("feGaussianBlur", { stdDeviation: mask.feather })],
        ),
      ]),
    );
    body.push(el("g", { filter: "url(#soft)" }, ink));
  } else body.push(...ink);
  const svg = serialize(
    el(
      "svg",
      {
        xmlns: "http://www.w3.org/2000/svg",
        width,
        height,
        viewBox: [box.left, box.top, width, height].join(" "),
      },
      body,
    ),
  );
  return `mask-image:url("data:image/svg+xml,${encodeURIComponent(svg).replace(/'/g, "%27")}");mask-mode:alpha;mask-size:100% 100%;mask-repeat:no-repeat;`;
}

import type { ColorStop } from "../core/ps-layers/shape";
import type { Descriptor } from "../core/ps-layers/descriptors";
declare function require(name: string): any;
const { app, action, imaging, constants: C } = require("photoshop");

// Photoshop's Classic, Linear and Perceptual evaluators handle midpoint, smoothness and alpha
// differently. Read a one-dimensional transfer function; the exported geometry is a gradient.
export async function sampleGradient(source: Descriptor, ctx: any): Promise<ColorStop[]> {
  const width = 1024;
  const doc = await app.createDocument({
    name: "PAGX gradient",
    width,
    height: 1,
    resolution: 72,
    mode: C.NewDocumentMode.RGB,
    depth: 8,
    profile: "sRGB IEC61966-2.1",
    fill: "transparent",
  });
  try {
    await ctx.hostControl.registerAutoCloseDocument(doc.id);
    const gradient: Descriptor = {
      ...source,
      type: { _enum: "gradientType", _value: "linear" },
      angle: { _unit: "angleUnit", _value: 0 },
      scale: { _unit: "percentUnit", _value: 100 },
      align: true,
      reverse: false,
      dither: false,
    };
    delete gradient.offset;
    const [reply] = await action.batchPlay(
      [
        {
          _obj: "make",
          _target: [{ _ref: "contentLayer" }],
          using: { _obj: "contentLayer", type: gradient },
        },
      ],
      {},
    );
    if (reply?._obj === "error") throw Error(reply.message);
    const { imageData, sourceBounds } = await imaging.getPixels({
      documentID: doc.id,
      sourceBounds: { left: 0, top: 0, right: width, bottom: 1 },
      componentSize: 8,
      colorSpace: "RGB",
      colorProfile: "sRGB IEC61966-2.1",
      applyAlpha: false,
    });
    try {
      const raw: Uint8Array = await imageData.getData({ chunky: true });
      const rgba = new Uint8Array(width * 4);
      for (let i = 0; i < imageData.width; i++) {
        const start = i * imageData.components,
          out = (sourceBounds.left + i) * 4;
        rgba.set(raw.subarray(start, start + 3), out);
        rgba[out + 3] = imageData.components === 4 ? raw[start + 3] : 255;
      }
      const marks = new Set<number>([0, width - 1]);
      for (const stop of [
        ...(source.gradient?.colors || []),
        ...(source.gradient?.transparency || []),
      ])
        marks.add(
          Math.max(0, Math.min(width - 1, Math.round((stop.location * (width - 1)) / 4096))),
        );
      // Bound the approximation in premultiplied colors. Invisible RGB must not force extra stops.
      function split(a: number, b: number) {
        let largest = 1.5,
          at = -1;
        for (let i = a + 1; i < b; i++) {
          const t = (i - a) / (b - a);
          for (let c = 0; c < 4; c++) {
            const sample = (j: number) => rgba[4 * j + c] * (c === 3 ? 1 : rgba[4 * j + 3] / 255);
            const e = Math.abs(sample(i) - (sample(a) * (1 - t) + sample(b) * t));
            if (e > largest) {
              largest = e;
              at = i;
            }
          }
        }
        if (at >= 0) {
          marks.add(at);
          split(a, at);
          split(at, b);
        }
      }
      const ordered = [...marks].sort((a, b) => a - b);
      for (let i = 1; i < ordered.length; i++) split(ordered[i - 1], ordered[i]);
      return [...marks]
        .sort((a, b) => a - b)
        .map((i) => ({
          offset: i / (width - 1),
          color:
            "#" +
            [...rgba.subarray(4 * i, 4 * i + 3)]
              .map((x) => x.toString(16).padStart(2, "0"))
              .join(""),
          alpha: rgba[4 * i + 3] / 255,
        }));
    } finally {
      imageData.dispose();
    }
  } finally {
    if (!ctx.isCancelled) await doc.closeWithoutSaving();
  }
}

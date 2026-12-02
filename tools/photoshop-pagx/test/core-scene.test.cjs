const { planDocument } = require("../dist/core/converter/plan");
const { emitScene, emitSubset } = require("../dist/core/converter/emit");
const { el } = require("../dist/core/subhtml/document");
const { hasBlendRanges } = require("../dist/core/ps-layers/blend");
const { intersection, nonempty } = require("../dist/core/ps-layers/model");

const box = { left: 4, top: 8, right: 24, bottom: 28 };
const path = { kind: "path", fill: "#402010", d: "M0 0H10V10Z", rule: "nonzero" };
const mask = { density: 1, feather: 0, geometry: path };
const image = { kind: "image", src: "sample.png", bounds: box };
function layer(id, content, extra = {}) {
  return { id, name: "layer " + id, content, bounds: box, contentBounds: box, opacity: 1,
    fillOpacity: 1, visible: true, blend: "normal", clipped: false, ...extra };
}
function doc(...layers) {
  return { width: 100, height: 80, resolution: 72, layers };
}
const localBox = { left: 0, top: 0, right: 20, bottom: 20 };

test("decoded clipping masks preserve the base opacity and clip all nonempty siblings together", () => {
  const base = layer(1, image, { opacity: 0.3, blend: "multiply", clipBase: { opaque: image, mask } });
  const group = planDocument(doc(base, layer(2, path, { clipped: true }),
    layer(3, path, { clipped: true, bounds: { ...box, right: box.left } }))).nodes[0];
  expect(group).toMatchObject({
    kind: "group", masks: [mask], blendMode: "multiply", opacity: 0.3, isolated: true,
  });
  expect(group.children.map((n) => [n.id, n.opacity])).toEqual([["ps-1", 1], ["ps-2", 1]]);
  expect(group.children[0].blendMode).toBeUndefined();
  const empty = layer(1, image, { clipBase: { opaque: image, mask }, bounds: { ...box, left: 24 } });
  expect(planDocument(doc(empty, layer(2, path, { clipped: true }))).rasters[0].sourceIds)
    .toEqual([1, 2]);
});

test.each([
  ["mask channels", path, { userMask: true }, "图层蒙版的源数据无法独立读取"],
  ["unsupported effect", { kind: "appearance", reason: "blur" }, {}, "blur"],
  ["group fill", { kind: "group", children: [] }, { fillOpacity: 0.5 }, "组填充不透明度"],
])("%s falls back to an isolated capture of only that layer", (_, content, overrides, reason) => {
  const p = planDocument(doc(layer(1, path), layer(2, content, overrides)));
  expect(p.rasters).toHaveLength(1);
  expect(p.rasters[0]).toMatchObject({ sourceIds: [2], reason, read: "isolated" });
});

test("document compositing decisions retain canvas coordinates and reject empty canvases", () => {
  const scene = doc(layer(1, image));
  expect(planDocument({ ...scene, compositeReason: "16 bit" }).rasters[0]).toMatchObject({
    id: "composite", read: "composite", sourceIds: [], reason: "16 bit",
    bounds: { left: 0, top: 0, right: 100, bottom: 80 },
  });
  expect(() => planDocument({ ...scene, width: NaN })).toThrow("Invalid Photoshop canvas size");
  expect(planDocument(doc(layer(1, path, { blend: "dissolve" }))).rasters[0].read).toBe("composite");
  expect(planDocument(doc(layer(1, path, { blend: "screen", fillOpacity: 0.5 }))).rasters[0].read)
    .toBe("composite");
  expect(planDocument(doc(layer(1, { kind: "adjustment", invert: true }))).nodes).toEqual([]);
});

test("multiple Blend If channels distinguish default and split sliders", () => {
  const neutral = [0, 0, 255, 255];
  const ranges = { compositeGrayBlendSource: neutral, compositeGraphBlendDestinationRange: neutral,
    ranges: [{ sourceRange: neutral, destRange: neutral }] };
  expect(hasBlendRanges(undefined)).toBe(false);
  expect(hasBlendRanges({ blendingRanges: ranges })).toBe(false);
  expect(hasBlendRanges({ blendingRanges: { ...ranges, ranges: [
    { sourceRange: neutral, destRange: [0, 18, 255, 255] },
  ] } })).toBe(true);
  expect(intersection(box, localBox)).toEqual({ left: 4, top: 8, right: 20, bottom: 20 });
  expect(nonempty(intersection(box, { ...box, left: 24 }))).toBe(false);
});

const source = {
  id: "smart", width: 10, height: 20, elements: [
    el("svg", { id: "source", width: 10 }, [
      el("defs", {}, [el("path", { id: "operand" }), el("linearGradient", { id: "gradient" })]),
      el("use", { href: "#operand", fill: "url(#gradient)", "data-pagx-stops": "gradient",
        "data-pagx-path-ops": "union:operand" }),
      el("image", { href: "data:image/png;base64,AA==" }), el("text", {}, ["hi"]),
    ]),
  ],
};

test("affine and perspective instances rebase the transform and scope each shared SVG reference", () => {
  const affine = { kind: "instance", matrix: [1, 0, 0, 1, 7, 15], source };
  const projective = { ...affine, matrix: [1, 0, 0, 0.25, 0, 1, 0, 0.5, 0, 0, 1, 0, 8, 10, 0, 1] };
  const input = doc(layer(9, { kind: "group", artboard: { background: "#ffffff" },
    children: [layer(2, affine), layer(3, projective)] }));
  const html = emitSubset(input, planDocument(input), new Map());
  expect(html).toContain("background-color:#ffffff;");
  expect(html).toContain("transform:matrix(1,0,0,1,3,7)");
  expect(html).toContain("transform:matrix3d(0,-2,0,0.25,-2,-3,0,0.5,0,0,1,0,4,2,0,1)");
  for (const prefix of ["ps-2-", "ps-3-"]) {
    expect(html).toContain('href="#' + prefix + 'operand"');
    expect(html).toContain('fill="url(#' + prefix + 'gradient)"');
    expect(html).toContain('data-pagx-stops="' + prefix + 'gradient"');
    expect(html).toContain('data-pagx-path-ops="union:' + prefix + 'operand"');
  }
  expect(affine.matrix[4]).toBe(7);
  expect(source.elements[0].attributes.id).toBe("source");
});

test("filter masks add complementary smart-object instances and opacity applies at the boundary", () => {
  const simple = { kind: "instance", matrix: [1, 0, 0, 1, 4, 8], source, blurs: [2, 3] };
  const filtered = { ...simple, filterMasks: { original: mask, filtered: mask } };
  const input = doc(layer(3, filtered, { masks: [mask, mask], opacity: 0.5 }), layer(4, simple));
  const [masked, direct] = emitScene(planDocument(input), new Map());
  expect(masked.attributes.id).toBe("ps-3");
  expect(masked.attributes.style).toContain("opacity:0.5;");
  const pair = masked.children[0].children[0];
  expect(pair.attributes.style).toContain("isolation:isolate;");
  const [original, blurred] = pair.children;
  expect(original.children[0].attributes.id).toBe("ps-3-original");
  expect(blurred.attributes.style).toContain("mix-blend-mode:plus-lighter;");
  expect(blurred.children[0].attributes.style).toContain("filter:blur(2px) blur(3px);");
  expect(blurred.children[0].children[0].attributes.id).toBe("ps-3-content");
  expect(direct.attributes).toMatchObject({ id: "ps-4", name: "layer 4" });
  expect(direct.attributes.style).toContain("filter:blur(2px) blur(3px);");
});

test("a fully transparent capture yields no element, including under a mask", () => {
  const raster = { kind: "raster", id: "r", name: "empty", bounds: box, masks: [mask] };
  expect(emitScene({ nodes: [raster] }, new Map([["r", null]]))).toEqual([]);
});

test("pass-through groups keep their layered paint order and omit zero-area children", () => {
  const styled = { ...path, effects: { fillOpacity: 0.25, shadows: [], overlays: [] } };
  const group = layer(10, { kind: "group", children: [
    layer(1, styled, { vectorMask: true }), layer(2, path, { bounds: { ...box, bottom: 8 } }),
  ] }, { blend: "passThrough" });
  const [scene] = emitScene(planDocument(doc(group)), new Map());
  expect(scene.attributes.style).not.toContain("isolation");
  expect(scene.children).toHaveLength(1);
  expect(scene.children[0].children.at(-1).attributes.opacity).toBe(0.25);
  expect(planDocument(doc(layer(2, image, { vectorMask: true }))).rasters[0].read).toBe("isolated");
});

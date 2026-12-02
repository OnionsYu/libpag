const { shapeEffects, overlayDescriptor } = require("../dist/core/ps-layers/effects");
const { readPaint, readGeometry, readShape } = require("../dist/core/ps-layers/shape");
const { shapeElements } = require("../dist/core/converter/shape");
const { styledShape } = require("../dist/core/converter/effects");
const { maskStyle } = require("../dist/core/converter/mask");

const bounds = { left: 2, top: 4, right: 22, bottom: 14 };
const extent = { left: 0, top: 0, right: 60, bottom: 50 };
const shape = { kind: "path", d: "M0 0H20V10Z", rule: "evenodd", fill: "#204060" };
const color = { red: 32, green: 64, blue: 96 };
const stops = [
  { offset: 0, color: "#ff0000", alpha: 1 },
  { offset: 1, color: "#0000ff", alpha: 0 },
];
const resources = { gradient: () => stops };
const solid = { _obj: "solidColorLayer", color };
const frame = {
  _obj: "frameFX", enabled: true, color, size: 4,
  paintType: { _value: "solidColor" }, style: { _value: "insetFrame" },
};

function applyEffects(fx, content = shape, fillOpacity = 0.7) {
  return shapeEffects(content, fx, bounds, bounds, extent, resources, fillOpacity, 0);
}

test("scaled shadows, clipped overlays and a frame are painted in Photoshop order", () => {
  const shadow = { _obj: "dropShadow", enabled: true, opacity: 50, color,
    blur: 8, distance: 6, useGlobalAngle: true, mode: { _value: "multiply" } };
  const result = applyEffects({
    scale: 50,
    shadows: [shadow, { ...shadow, _obj: "innerShadow", useGlobalAngle: false,
      localLightingAngle: 90, layerConceals: false }],
    paint: [{ _obj: "solidFill", enabled: true, color, opacity: 20 },
      { _obj: "gradientFill", enabled: true, type: { _value: "radial" } }],
    frame,
    disabled: { _obj: "outerGlow", enabled: false },
  });
  expect(result.effects).toMatchObject({
    fillOpacity: 0.7, overlays: [{ color: "#204060", alpha: 0.2 }, { color: { kind: "radial" } }],
    shadows: [{ inner: false, dx: -3, dy: 0, sigma: 2, knockout: true },
      { inner: true, dy: 3, knockout: false }],
    frame: { width: 2, align: "inside" },
  });
  const [defs, outer, painted, inner, strokeDefs, stroke] = styledShape(result, "layer", 20, 10);
  const filters = defs.children.filter((node) => node.tag === "filter");
  expect(filters.map((node) => node.children.map((child) => child.tag))).toEqual([
    ["feGaussianBlur", "feOffset", "feColorMatrix"],
    ["feGaussianBlur", "feOffset", "feComposite", "feColorMatrix"],
  ]);
  expect(outer.attributes.mask).toBe("url(#layer-shadow-0-cut)");
  expect(painted.attributes["clip-path"]).toBe("url(#layer-ink)");
  expect(painted.children.map((node) => node.attributes.opacity)).toEqual([0.7, 0.2, 1]);
  expect(inner.attributes.filter).toBe("url(#layer-shadow-1)");
  expect(strokeDefs.children[0].tag).toBe("clipPath");
  expect(stroke.attributes["stroke-width"]).toBe(4);
});

test("source-only styles preserve fill opacity, including a completely hidden fill", () => {
  expect(styledShape(applyEffects({}), "s", 10, 8)[1].attributes.opacity).toBe(0.7);
  expect(styledShape(applyEffects({}, shape, 0), "s", 10, 8)).toHaveLength(1);
  expect(overlayDescriptor({ $gs99: "smooth" }).gradientsInterpolationMethod).toBe("smooth");
});

test.each([
  ["unsupported glow", { fx: { _obj: "outerGlow", enabled: true } }],
  ["non-normal overlay", { fx: { _obj: "solidFill", enabled: true, color, mode: { _value: "screen" } } }],
  ["duplicate frames", { frames: [frame, frame] }],
  ["non-solid frame", { fx: { ...frame, paintType: { _value: "pattern" } } }],
  ["noisy shadow", { fx: { _obj: "innerShadow", enabled: true, color, noise: 10 } }],
  ["missing shadow color", { fx: { _obj: "dropShadow", enabled: true } }],
])("%s defers to Photoshop compositing", (_, fx) => {
  expect(applyEffects(fx)).toBeUndefined();
});

test("translucent material and pre-stroked geometry require Photoshop's style matte", () => {
  expect(applyEffects({}, { ...shape, fill: "none" })).toBeUndefined();
  expect(applyEffects({}, { ...shape, fill: { kind: "pattern" } })).toBeUndefined();
  expect(applyEffects({}, { ...shape, stroke: frame })).toBeUndefined();
});

function gradient(type, options) {
  return readPaint({ _obj: "gradientLayer", type: { _value: type }, ...options },
    bounds, bounds, extent, resources);
}

test("reflected paints mirror stops and radial paints use the extent when unaligned", () => {
  const reflected = gradient("reflected");
  expect(reflected.stops.map((s) => [s.color, s.offset])).toEqual([
    ["#0000ff", 0], ["#ff0000", 0.5], ["#ff0000", 0.5], ["#0000ff", 1],
  ]);
  const linear = shapeElements({ ...shape, fill: reflected }, "s", 20, 10)[0].children[0];
  expect(linear.attributes).toMatchObject({ x1: 0, y1: 5, x2: 20, y2: 5 });
  const radial = gradient("radial", { align: false, offset: { horizontal: 10, vertical: -10 } });
  const radialDef = shapeElements({ ...shape, fill: radial }, "s", 20, 10)[0].children[0];
  expect(radialDef.attributes).toMatchObject({ cx: 34, cy: 16, r: 30 });
});

test("angled color wedges interpolate premultiplied RGBA and ignore zero-length spans", () => {
  const paint = { ...gradient("angle"), stops: [stops[0], ...stops] };
  const defs = shapeElements({ ...shape, fill: paint }, "s", 20, 10)[0].children;
  const pattern = defs.find((node) => node.tag === "pattern");
  expect(pattern.attributes).toMatchObject({
    "data-pagx-gradient": "conic", "data-pagx-center": "10.5 5.5", "data-pagx-axis": "10 0",
  });
  const wedges = pattern.children;
  expect(wedges.length).toBeGreaterThan(4);
  expect(wedges.every((node) => node.attributes.fill === "#ff0000")).toBe(true);
  expect(wedges.at(0).attributes["fill-opacity"]).toBeGreaterThan(0.99);
  expect(wedges.at(-1).attributes["fill-opacity"]).toBeLessThan(0.01);
  const allClear = { ...paint, stops: stops.map((s) => ({ ...s, alpha: 0 })) };
  const clear = shapeElements({ ...shape, fill: allClear }, "s", 20, 10)[0].children.at(-1);
  expect(clear.children.every((node) => node.attributes["fill-opacity"] === 0)).toBe(true);
});

test("the four diamond faces reference the same stop ramp", () => {
  const defs = shapeElements({ ...shape, fill: gradient("diamond") }, "s", 20, 10)[0].children;
  const [ramp, ...rest] = defs;
  const pattern = rest.pop();
  expect(rest.map((face) => [face.attributes.x2, face.attributes.y2])).toEqual([
    [5.5, 0.5], [5.5, 10.5], [15.5, 0.5], [15.5, 10.5],
  ]);
  for (const [index, face] of rest.entries()) {
    expect(face.attributes.href).toBe("#" + ramp.attributes.id);
    expect(pattern.children[index].attributes.fill).toBe("url(#" + face.attributes.id + ")");
  }
});

test("repeating tile coordinates retain phase and pixel-center correction after scaling", () => {
  const tile = { kind: "pattern", width: 4, height: 3, src: "tile.png" };
  const fetchTile = jest.fn().mockReturnValue(tile);
  const desc = { _obj: "patternLayer", pattern: { ID: "weave" }, scale: 200,
    phase: { horizontal: 5, vertical: 8 } };
  const paint = readPaint(desc, bounds, bounds, extent, { pattern: fetchTile });
  const [pattern] = shapeElements({ ...shape, fill: paint }, "s", 20, 10)[0].children;
  expect(fetchTile).toHaveBeenCalledWith("weave");
  expect(pattern.attributes.patternTransform).toBe("matrix(2 0 0 2 2.5 3.5)");
  expect(pattern.children[0].attributes).toEqual({ href: "tile.png", width: 4, height: 3 });
  expect(readPaint(desc, bounds, bounds, extent, {})).toBeUndefined();
  expect(gradient("unsupported")).toBeUndefined();
  expect(gradient("linear", { scale: 0 })).toBeUndefined();
  expect(readPaint({ _obj: "gradientLayer", type: { _value: "radial" } },
    bounds, bounds, extent, {})).toBeUndefined();
});

const stroke = { strokeEnabled: true, strokeStyleContent: solid, strokeStyleLineWidth: 2,
  strokeStyleLineAlignment: { _value: "strokeStyleAlignOutside" },
  strokeStyleLineCapType: { _value: "strokeStyleRoundCap" },
  strokeStyleLineJoinType: { _value: "strokeStyleBevelJoin" }, strokeStyleOpacity: 75,
  strokeStyleResolution: 144, strokeStyleLineDashSet: [{ _unit: "pointsUnit", _value: 2 }, 3] };

test("outside dashes are scaled by stroke resolution and clipped to the shape exterior", () => {
  const result = readShape({ adjustment: [solid], AGMStrokeStyleInfo: stroke },
    undefined, bounds, 72, extent, undefined, {});
  const [defs, fill, edge] = shapeElements(result, "tile", 60, 50);
  expect(fill.tag).toBe("rect");
  expect(defs.children[0].children.map((node) => node.attributes.fill)).toEqual(["white", "black"]);
  expect(edge.attributes).toMatchObject({
    fill: "none", mask: "url(#tile-stroke-limit)", "stroke-width": 4,
    "stroke-dasharray": "4 3", "stroke-linecap": "round", "stroke-linejoin": "bevel", "stroke-opacity": 0.75,
  });
  const outline = { d: "M0 1H3V4Z", rule: "evenodd" };
  const strokes = shapeElements({ ...result, fill: "none", stroke: { ...result.stroke, outline } }, "tile", 60, 50);
  expect(strokes).toHaveLength(1);
  expect(strokes[0].attributes).toMatchObject({ d: outline.d, fill: "#204060", "fill-opacity": 0.75 });
});

const pathComponent = { shapeOperation: { _value: "add" }, subpathListKey: [{ closedSubpath: true,
  points: [[2, 4], [22, 4], [22, 14], [2, 14]].map(([horizontal, vertical]) => ({ anchor: { horizontal, vertical } })) }] };
const path = { pathContents: { pathComponents: [pathComponent] } };

// Four cubic arcs approximate an ellipse inside the live shape's bounds.
const point = (horizontal, vertical) => ({ horizontal, vertical });
const cubicKappa = 4 * (Math.sqrt(2) - 1) / 3;
const handleX = 10 * cubicKappa, handleY = 5 * cubicKappa;
function closedPath(points) {
  return { pathContents: { pathComponents: [{ shapeOperation: { _value: "add" },
    subpathListKey: [{ closedSubpath: true, points }] }] } };
}
const ellipsePath = closedPath([
  { anchor: point(12, 4), backward: point(12 - handleX, 4), forward: point(12 + handleX, 4) },
  { anchor: point(22, 9), backward: point(22, 9 - handleY), forward: point(22, 9 + handleY) },
  { anchor: point(12, 14), backward: point(12 + handleX, 14), forward: point(12 - handleX, 14) },
  { anchor: point(2, 9), backward: point(2, 9 + handleY), forward: point(2, 9 - handleY) },
]);

function maskSVG(mask, box) {
  return decodeURIComponent(maskStyle(mask, box).match(/data:image\/svg\+xml,([^"]+)/)[1]);
}

test("soft vector masks cover the whole canvas and retain their translated local contour", () => {
  const desc = { hasVectorMask: true, adjustment: [solid], vectorMaskDensity: 153, vectorMaskFeather: 2,
    keyOriginType: [{ keyOriginType: 5, keyOriginShapeBBox: bounds }] };
  const soft = readShape(desc, ellipsePath, bounds, 72, extent, undefined, {});
  const svg = maskSVG(soft.shapeMask, bounds);
  expect(soft.primitive.bounds).toEqual({ left: -2, top: -4, right: 58, bottom: 46 });
  expect(svg).toContain('fill-opacity="0.4"');
  expect(svg).toContain('x="-8" y="-6" width="40" height="30"');
  expect(svg).toContain('translate(2 4)');
  expect(svg).toContain('<ellipse cx="10" cy="5" rx="10" ry="5"');
  expect(svg).toContain('stdDeviation="2"');
  expect(readShape({ ...desc, AGMStrokeStyleInfo: stroke }, ellipsePath, bounds, 72, extent, undefined, {}).kind)
    .toBe("appearance");
});

test("bitmap masks paint the default background only around the sampled rectangle", () => {
  const mask = { density: 1, feather: 0, bounds, src: "mask.png", background: 255 };
  const svg = maskSVG(mask, extent);
  expect(svg).toContain('d="M-1 -1H61V51H-1Z M2 4H22V14H2Z" fill="white" fill-rule="evenodd"');
  expect(svg).toContain('<image x="2" y="4" width="20" height="10" href="mask.png"');
  expect(maskSVG({ ...mask, background: 0 }, extent)).not.toContain("<path");
});

test("invalid shape data and unsupported strokes request a raster fallback", () => {
  const read = (desc, sourcePath) => readShape(desc, sourcePath, bounds, 72, extent, undefined, {});
  expect(read({ hasVectorMask: true, adjustment: [solid] }).kind).toBe("appearance");
  expect(read({}).kind).toBe("appearance");
  expect(read({ fillEnabled: false }).fill).toBe("none");
  expect(read({ fillEnabled: false, AGMStrokeStyleInfo: { ...stroke, strokeStyleLineWidth: -1 } }).kind)
    .toBe("appearance");
});

test("compound contours retain a neutral starting operand and normalize nested even-odd geometry", () => {
  const sub = pathComponent.subpathListKey[0];
  const source = { pathContents: { pathComponents: [
    { shapeOperation: { _value: "subtract" }, subpathListKey: [sub, sub] },
  ] } };
  const combine = jest.fn().mockReturnValueOnce("whole").mockReturnValueOnce("normalized");
  const d = readGeometry(source, bounds, 72, extent, combine, { invert: true });
  expect(d.components.map((part) => [part.operation, part.d])).toEqual([
    ["union", "M0 0"], ["difference", "normalized"], ["xor", "M-2 -4H58V46H-2Z"],
  ]);
  expect(combine.mock.calls[1][0]).toMatch(/^union evenodd M/);
  expect(readGeometry(path, bounds, 72, extent, () => "union", { fillStartsWithAllPixels: true })
    .components[0].d).toBe("M-2 -4H58V46H-2Z");
});

test("open cubic subpaths preserve control points and invalid paths are rejected", () => {
  const geometry = (components) => readGeometry({ pathContents: { pathComponents: components } },
    bounds, 72, extent, undefined);
  const point = (x, y) => ({ horizontal: x, vertical: y });
  const component = { shapeOperation: { _value: "add" }, windingFill: true, subpathListKey: [
    { points: [{ anchor: point(2, 4), forward: point(2, 6) },
      { anchor: point(6, 8), backward: point(4, 8) }] },
  ] };
  expect(geometry([component])).toMatchObject({ rule: "nonzero", d: "M0 0 C0 2 2 4 4 4" });
  expect(geometry([{}])).toBeUndefined();
  expect(geometry([{ ...component, subpathListKey: [{}] }])).toBeUndefined();
  expect(() => geometry([{ ...component, subpathListKey: [{ points: [{ anchor: point(1, NaN) }] }] }]))
    .toThrow("无效的路径坐标");
});

test("live rectangles validate radii and transforms before emitting an SVG primitive", () => {
  const read = (origin, sourcePath = path) => readShape({ hasVectorMask: true, adjustment: [solid], keyOriginType: [
    { keyOriginShapeBBox: bounds, ...origin },
  ] }, sourcePath, bounds, 72, extent, undefined, {});
  expect(read({ keyOriginType: 1 }).primitive.radius).toBe(0);
  expect(read({ keyOriginType: 2 }).primitive).toBeUndefined();
  const round = { keyOriginType: 2, transform: { xx: 1, yy: 1 },
    keyOriginRRectRadii: { topLeft: 2, topRight: 2, bottomLeft: 2, bottomRight: 2 } };
  const h = 2 * cubicKappa;
  const roundedPath = closedPath([
    { anchor: point(4, 4), backward: point(4 - h, 4) },
    { anchor: point(20, 4), forward: point(20 + h, 4) },
    { anchor: point(22, 6), backward: point(22, 6 - h) },
    { anchor: point(22, 12), forward: point(22, 12 + h) },
    { anchor: point(20, 14), backward: point(20 + h, 14) },
    { anchor: point(4, 14), forward: point(4 - h, 14) },
    { anchor: point(2, 12), backward: point(2, 12 + h) },
    { anchor: point(2, 6), forward: point(2, 6 - h) },
  ]);
  const converted = shapeElements(read(round, roundedPath), "shape", 20, 10);
  expect(converted[0].attributes).toMatchObject({ rx: 2, ry: 2 });
  expect(read({ ...round, transform: { xx: 1, yy: 2 } }, roundedPath).primitive).toBeUndefined();
  expect(read({ keyOriginType: 4 }).primitive).toBeUndefined();
});

test("centered vector strokes and expanded stroke outlines retain the original fill", () => {
  const centered = { ...stroke, strokeStyleOpacity: undefined, strokeStyleResolution: undefined,
    strokeStyleLineDashSet: undefined, strokeStyleLineAlignment: { _value: "strokeStyleAlignCenter" } };
  const desc = { hasVectorMask: true, adjustment: [solid], pathBounds: { pathBounds: bounds },
    AGMStrokeStyleInfo: centered };
  const read = (d) => readShape(d, path, bounds, 72, extent, undefined, {});
  const result = read(desc);
  expect(shapeElements(result, "edge", 20, 10)).toEqual([
    expect.objectContaining({ attributes: expect.objectContaining({
      fill: "#204060", stroke: "#204060", "stroke-width": 2, "stroke-opacity": 1,
    }) }),
  ]);
  const outline = { d: "M1 1H5Z", rule: "evenodd" };
  const pair = shapeElements({ ...result, stroke: { ...result.stroke, outline } },
    "edge", 20, 10);
  expect(pair.map((el) => el.attributes.fill)).toEqual(["#204060", "#204060"]);
  expect(pair[1].attributes.d).toBe("M1 1H5Z");
  expect(read({ ...desc, AGMStrokeStyleInfo: undefined, vectorMaskFeather: 2 }).shapeMask.density).toBe(1);
  expect(read({ ...desc, AGMStrokeStyleInfo: undefined, vectorMaskDensity: 0 }).shapeMask.feather).toBe(0);
});

test("zero-offset patterns and default shadows preserve source alignment without an artificial shift", () => {
  const tile = { kind: "pattern", src: "texture.png", width: 1, height: 1 };
  const paint = readPaint({ _obj: "patternLayer", pattern: { ID: "a" } }, bounds, bounds, extent,
    { pattern: () => tile });
  expect(paint.matrix.slice(4)).toEqual([-2, -4]);
  const fx = applyEffects({ dropShadow: { _obj: "dropShadow", enabled: true, color } });
  expect(fx.effects.shadows[0]).toMatchObject({ sigma: 0, dx: 0, dy: 0 });
});

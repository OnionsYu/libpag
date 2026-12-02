const { test } = require("node:test");
const assert = require("node:assert/strict");
const { planDocument } = require("../dist/core/converter/plan");
const { emitSubset } = require("../dist/core/converter/emit");
const bounds = { left: -3, top: 4, right: 20, bottom: 24 };
function layer(id, content = { kind: "pixels" }, overrides = {}) {
  return {
    id,
    name: "A & B",
    bounds,
    contentBounds: bounds,
    opacity: 1,
    fillOpacity: 1,
    visible: true,
    effects: false,
    vectorMask: false,
    userMask: false,
    blend: "normal",
    clipped: false,
    backdropDependent: false,
    content,
    ...overrides,
  };
}
function doc(layers) {
  return { width: 100, height: 80, resolution: 72, layers };
}

test("a pass-through adjustment consumes the contributing lower stack once", () => {
  const adjust = layer(3, { kind: "adjustment" });
  const top = layer(4);
  const group = layer(2, { kind: "group", children: [adjust] }, { blend: "passThrough" });
  const plan = planDocument(doc([layer(1), group, top]));
  assert.deepEqual(
    plan.rasters.map((r) => r.sourceIds),
    [[1, 2], [4]],
  );
  const isolated = planDocument(doc([layer(1), { ...group, blend: "normal" }, top]));
  assert.deepEqual(
    isolated.rasters.map((r) => r.sourceIds),
    [[1], [3], [4]],
  );
});
test("a hidden clipping base and its clipped layers disappear together", () => {
  const plan = planDocument(
    doc([
      layer(1),
      layer(2, undefined, { visible: false }),
      layer(3, undefined, { clipped: true }),
    ]),
  );
  assert.deepEqual(
    plan.rasters.map((r) => r.sourceIds),
    [[1]],
  );
});
test("a clipped adjustment uses its independent base", () => {
  const plan = planDocument(
    doc([layer(1), layer(2), layer(3, { kind: "adjustment" }, { clipped: true })]),
  );
  assert.deepEqual(
    plan.rasters.map((r) => r.sourceIds),
    [[1], [2, 3]],
  );
});
test("XHTML uses parent-local positions, escaped names, actual trimmed image bounds", () => {
  const input = doc([layer(1, { kind: "group", children: [layer(2)] })]);
  const plan = planDocument(input);
  const xml = emitSubset(
    input,
    plan,
    new Map([
      ["ps-2", { src: "assets/2.png", bounds: { left: 0, top: 6, right: 9, bottom: 20 } }],
    ]),
  );
  assert.match(xml, /left:3px;top:2px;width:9px;height:14px/);
  assert.match(xml, /name="A &amp; B"/);
  assert.match(xml, /data-pagx-paint-order="fixed"/);
  assert.throws(() => emitSubset(input, plan, new Map()), /Missing capture/);
});

test("Photoshop point text uses its baseline, UTF-16 range, document resolution and raw name", () => {
  const { readText } = require("../dist/core/ps-layers/descriptors");
  const content = readText(
    {
      textKey: "A & B",
      textShape: [{ char: { _value: "paint" } }],
      textClickPoint: {
        horizontal: { _unit: "percentUnit", _value: 15 },
        vertical: { _unit: "percentUnit", _value: 40 },
      },
      textStyleRange: [
        {
          from: 0,
          to: 6,
          textStyle: {
            fontName: "Arial",
            size: { _unit: "pointsUnit", _value: 12 },
            color: { red: 0, grain: 128, blue: 0 },
          },
        },
      ],
    },
    bounds,
    { width: 100, height: 80, resolution: 144 },
  );
  assert.equal(content.runs[0].size, 24);
  const input = doc([layer(1, content)]);
  const xml = emitSubset(input, planDocument(input), new Map());
  assert.match(xml, /font-size="24"/);
  assert.match(xml, /fill="#008000"/);
  assert.match(xml, /A &amp; B<\/text>/);
  assert.deepEqual(content.baseline, { x: 15, y: 32 });
});

test("standalone HTML declares UTF-8 and keeps siblings outside empty HTML groups", () => {
  const group = layer(1, { kind: "group", children: [] }, { name: '空组 <&">' });
  const input = doc([group, layer(2)]);
  const src = "data:image/png;base64," +
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGPQTT7ZAAAD9AHaA1bMHgAAAABJRU5ErkJggg==";
  const html = emitSubset(input, planDocument(input), new Map([["ps-2", { src, bounds }]]), true);
  assert.ok(html.startsWith("<!DOCTYPE html>\n<html"));
  assert.match(html, /<meta charset="utf-8"\/>/);
  assert.match(html, /name="空组 &lt;&amp;&quot;&gt;"/);
  assert.match(html, /<\/div><img id="ps-2"/);
  assert.ok(html.includes('src="' + src + '"'));
});
test("an effect uses the expanded Photoshop bounds even on a text layer", () => {
  const input = doc([
    layer(1, { kind: "text", box: { left: 1, top: 2, right: 3, bottom: 4 } }, { effects: true }),
  ]);
  assert.deepEqual(planDocument(input).rasters[0].bounds, bounds);
});

test("opaque artboards composite isolated effects with their background only once", () => {
  const group = (background) =>
    layer(1, {
      kind: "group",
      artboard: { background },
      children: [layer(2), layer(3, undefined, { effects: true })],
    });
  const opaque = planDocument(doc([group("#ffffff"), layer(4)]));
  assert.deepEqual(
    opaque.rasters.map((node) => node.sourceIds),
    [[1], [4]],
  );
  const clear = planDocument(doc([group("transparent"), layer(4)]));
  assert.deepEqual(
    clear.rasters.map((node) => node.sourceIds),
    [[2], [3], [4]],
  );
});

test("paragraph runs preserve UTF-16 boundaries, explicit line breaks and color changes", () => {
  const { readText } = require("../dist/core/ps-layers/descriptors");
  const text = "中文😀\rA";
  const common = { fontName: "Test CJK", size: { _unit: "pointsUnit", _value: 18 } };
  const content = readText(
    {
      textKey: text,
      textShape: [{ char: { _value: "box" }, bounds: { left: 0, top: 0, right: 80, bottom: 50 } }],
      textClickPoint: {
        horizontal: { _unit: "percentUnit", _value: 10 },
        vertical: { _unit: "percentUnit", _value: 10 },
      },
      textStyleRange: [
        { from: 0, to: 4, textStyle: { ...common, color: { red: 32, green: 0, blue: 0 } } },
        { from: 4, to: 7, textStyle: { ...common, color: { red: 0, green: 0, blue: 100 } } },
      ],
    },
    bounds,
    doc([]),
  );
  assert.deepEqual(
    content.runs.map((run) => run.text),
    ["中文😀", "\rA"],
  );
  const input = doc([layer(1, content)]);
  const html = emitSubset(input, planDocument(input), new Map());
  assert.match(html, /中文😀<\/span><br\/><span/);
  assert.match(html, /color:#000064/);
});

test("compound operands preserve their order and the browser receives the resolved silhouette", () => {
  const { readGeometry } = require("../dist/core/ps-layers/shape");
  const origin = {left:0,top:0,right:40,bottom:40};
  const contour = (op, left) => ({shapeOperation:{_value:op},subpathListKey:[{closedSubpath:true,
    points:[[left,2],[left+4,2],[left+2,9]].map(([horizontal,vertical])=>({anchor:{horizontal,vertical}}))}]});
  let combined;
  const geom = readGeometry({pathContents:{pathComponents:[contour("add",2),contour("intersect",3),
    contour("subtract",5),contour("xor",6)]}},origin,72,origin,(data)=>{combined=data;return "M3 2L5 2L4 9Z";});
  assert.deepEqual(combined.split("\n").map(line=>line.split(" ")[0]),["union","intersect","difference","xor"]);
  const input = doc([layer(7,{kind:"path",fill:"#123456",...geom})]);
  const html = emitSubset(input,planDocument(input),new Map());
  assert.match(html,/data-pagx-path-ops="union:ps-7-operand-0 intersect:ps-7-operand-1 difference:ps-7-operand-2 xor:ps-7-operand-3"/);
  assert.ok(html.includes('d="M3 2L5 2L4 9Z"'));
});

test("masked images apply blend and opacity once at their outer compositing boundary", () => {
  const image = {kind: "image", src: "assets/near.png", bounds};
  const mask = {density: 1, feather: 0, geometry: {d: "M0 0H10V10Z", rule: "nonzero"}};
  const input = doc([layer(21, image, {masks:[mask], opacity:0.4, blend:"multiply"})]);
  const xml = emitSubset(input, planDocument(input), new Map());
  assert.match(xml, /<div id="ps-21"[^>]+mix-blend-mode:multiply;opacity:0.4;/);
  assert.equal(xml.match(/mix-blend-mode:/g).length, 1);
  assert.doesNotMatch(xml.match(/<img[^>]+>/)[0], /mix-blend-mode:|opacity:/);
});

test("gradient paint kinds preserve the same color order and reverse flag", () => {
  const {readPaint} = require("../dist/core/ps-layers/shape");
  const a = {offset:0,color:"#3c174e",alpha:1}, b = {offset:1,color:"#95ac42",alpha:0.5};
  for (const [name,kind] of [["angle","conic"],["diamond","diamond"]]) {
    for (const reverse of [false,true]) {
      const paint = readPaint({_obj:"gradientLayer",type:{_value:name},reverse},bounds,bounds,bounds,
        {gradient:() => [a,b]});
      assert.equal(paint.kind,kind);
      assert.deepEqual(paint.stops.map(s => s.color), reverse ? [b.color,a.color] : [a.color,b.color]);
    }
  }
});

test("a native invert consumes just the lower siblings in its compositing scope", () => {
  const shape = {kind: "path", d: "M0 0H4V4Z", rule: "nonzero", fill: "#682338"};
  const invert = layer(2, {kind: "adjustment", invert: true}, {opacity: 0.5});
  const group = layer(3, {kind: "group", children: [layer(1, shape), invert]});
  const input = doc([layer(4, shape), group, layer(5, shape)]);
  const plan = planDocument(input);
  assert.equal(plan.rasters.length, 0);
  const filtered = plan.nodes[1].children[0];
  assert.equal(filtered.invert, 0.5);
  assert.deepEqual(filtered.children.map(node => node.id), ["ps-1"]);
  assert.match(emitSubset(input, plan, new Map()), /filter:invert\(0\.5\)/);
  group.blend = "passThrough";
  assert.deepEqual(planDocument(input).rasters.map(r => r.sourceIds), [[4, 3]]);
});

test("live rounded rectangles retain equal radii only when the path matches the primitive", () => {
  const {readShape} = require("../dist/core/ps-layers/shape");
  const box = {left: 0, top: 0, right: 10, bottom: 10};
  const origin = {keyOriginType: 2, keyOriginShapeBBox: box,
    keyOriginRRectRadii: {topLeft: 2, topRight: 2, bottomLeft: 2, bottomRight: 2}};
  const desc = {hasVectorMask: true, keyOriginType: [origin],
    adjustment: [{_obj: "solidColorLayer", color: {red: 16, green: 32, blue: 48}}]};
  const points = [[2,0], [8,0], [10,2], [10,8], [8,10], [2,10], [0,8], [0,2]]
    .map(([horizontal, vertical]) => ({anchor: {horizontal, vertical}}));
  const path = {pathContents: {pathComponents: [{shapeOperation: {_value: "add"},
    subpathListKey: [{closedSubpath: true, points}]}]}};
  const read = () => readShape(desc, path, box, 72, box, () => "", {});
  assert.equal(read().primitive.radius, 2);
  origin.keyOriginRRectRadii.bottomLeft = 3;
  assert.equal(read().primitive, undefined);
  assert.equal(read().kind, "path");
  origin.keyOriginRRectRadii.bottomLeft = 2;
  origin.keyOriginShapeBBox = {...box, right: 12};
  assert.equal(read().primitive, undefined);
});

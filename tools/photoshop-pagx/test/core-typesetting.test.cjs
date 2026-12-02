const { readText } = require("../dist/core/ps-layers/descriptors");
const { positionedText } = require("../dist/core/ps-layers/typesetting");
const { emitScene } = require("../dist/core/converter/emit");
const { el, serialize, cssFamily } = require("../dist/core/subhtml/document");

const bounds = { left: 5, top: 10, right: 45, bottom: 60 };
const document = { width: 80, height: 100, resolution: 144 };
const style = { fontName: "Arial", size: { _unit: "pointsUnit", _value: 9 },
  color: { red: 0, green: 100, blue: 200 } };
const point = {
  textKey: "A", textShape: [{ char: { _value: "paint" } }],
  textClickPoint: { horizontal: { _unit: "percentUnit", _value: 25 },
    vertical: { _unit: "percentUnit", _value: 40 } },
  textStyleRange: [{ from: 0, to: 1, textStyle: style }],
};
const glyph = (lengths, x) => ({ _type: "/G", 8: [x], 10: [[], lengths] });
const segment = (offset, ...groups) => ({ _type: "/S", 20: offset, 6: groups });
const line = (y, ...segments) => ({ _type: "/L", 0: [[0, y]], 6: segments });
const editor = (str, ...lines) => ({
  Editor: { Text: str + "\r" }, "FontVectorData ???": [null, null, [{ 6: lines }]],
});
function renderedText(content) {
  return emitScene({ nodes: [{ kind: "text", id: "t", name: "text",
    bounds: content.box, opacity: 1, content }] }, new Map())[0];
}

test("positioned glyphs preserve UTF-16 spans and style across composed lines", () => {
  const str = "f😀\rAz";
  const descriptor = { ...point, textKey: str, textStyleRange: [
    { from: 0, to: 4, textStyle: style },
    { from: 4, to: 6, textStyle: { ...style, fontStyleName: "Semibold Oblique" } },
  ] };
  const content = readText(descriptor, bounds, document);
  const positions = positionedText(content, editor(str,
    line(2, segment(0, glyph([1, 2, 1], 3))),
    line(20, segment(4, glyph([1, 1], 6), glyph([1], 25))),
  ));
  expect(positions.map(({ x, y, run }) => [x, y, run.text, run.weight])).toEqual([
    [23, 42, "f😀", 400], [26, 60, "Az", 600],
  ]);
  const texts = renderedText({ ...content, positions }).children;
  expect(texts.map((t) => [t.attributes.x, t.attributes.y, t.attributes["text-anchor"]]))
    .toEqual([[18, 32, "start"], [21, 50, "start"]]);
  expect(texts[1].attributes["font-style"]).toBe("italic");
});

test.each([
  ["stale editor text", {}, editor("AA", line(0, segment(0, glyph([1], 0))))],
  ["missing frames", {}, { Editor: { Text: "A\r" } }],
  ["invalid frame", {}, { Editor: { Text: "A\r" }, "FontVectorData ???": [0, 0, [{}]] }],
  ["a segment referring to another offset", {}, editor("A", line(0, segment(1, glyph([1], 0))))],
  ["noninteger UTF-16 length", {}, editor("A", line(0, segment(0, glyph([0.5], 0))))],
  ["invalid glyph position", {}, editor("A", line(0, segment(0, glyph([1], Infinity))))],
  ["excess terminators", {}, editor("A", line(0, segment(0, glyph([3], 0))))],
  ["vertical text", { vertical: true }, editor("A", line(0, segment(0, glyph([1], 0))))],
])("%s falls back to unpositioned text", (_, overrides, cached) => {
  const content = { ...readText(point, bounds, document), ...overrides };
  expect(positionedText(content, cached)).toBeUndefined();
});

test("a shared glyph run spanning style boundaries is unsuitable for positioned output", () => {
  const content = readText(point, bounds, document);
  content.runs = [content.runs[0], { ...content.runs[0], text: "B", color: "#ffffff" }];
  expect(positionedText(content, editor("AB", line(0, segment(0, glyph([1, 1], 0))))))
    .toBeUndefined();
});

test.each([
  ["unavailable font", { textStyleRange: [{ from: 0, to: 1, textStyle: { ...style, fontAvailable: false } }] }],
  ["empty text", { textKey: "" }],
  ["special kerning", { kerningRange: [{}] }],
  ["vertical paragraph indents", { paragraphStyleRange: [{ paragraphStyle: { firstLineIndent: 1 } }] }],
  ["incomplete styles", { textStyleRange: [] }],
  ["discontinuous styles", { textStyleRange: [{ from: 1, to: 2, textStyle: style }] }],
  ["missing click point", { textClickPoint: null }],
  ["invalid transform", { transform: { xx: NaN, xy: 0, yx: 0, yy: 1 } }],
])("the %s descriptor requests Photoshop text appearance", (_, override) => {
  expect(readText({ ...point, ...override }, bounds, document).kind).toBe("appearance");
});

test.each([["Black", 900], ["Demi", 600], ["Bold", 700], ["Medium", 500], ["Light", 300]])(
  "the %s face inherits paragraph attributes and retains its weight", (face, weight) => {
    const out = readText({ ...point, paragraphStyleRange: [
      { from: 0, to: 1, paragraphStyle: { defaultStyle: style, align: { _value: "right" } } },
    ], textStyleRange: [{ from: 0, to: 1, textStyle: {
      baseParentStyle: { fontStyleName: face }, autoLeading: false, leading: 24, tracking: 100,
    } }, { from: 1, to: 2 }] }, bounds, document);
    expect(out.runs).toHaveLength(1);
    expect(out.runs[0]).toMatchObject({ weight, tracking: 1.8, size: 18 });
    expect(out.lineHeight).toBe(24);
    expect(renderedText(out).children[0].attributes["text-anchor"]).toBe("end");
  },
);

test("transformed vertical point text retains the origin and uses the column width as leading", () => {
  const content = readText({
    ...point, orientation: { _value: "vertical" }, transform: { xx: 0, xy: 1, yx: -1, yy: 0, tx: 2 },
  }, bounds, document);
  const group = renderedText(content);
  expect(group.attributes.style).toContain("transform-origin:15px 30px;transform:matrix(0,1,-1,0,2,0)");
  expect(group.children[0].attributes.style).toContain("writing-mode:vertical-rl;height:50px;");
  expect(group.children[0].attributes.style).toContain("line-height:40px;white-space:pre;");
  expect(readText(point, { ...bounds, bottom: bounds.top }, document).kind).toBe("appearance");
});

test("serialization handles CSS quotes and XML text and rejects ambiguous IDs or coordinates", () => {
  expect(cssFamily('Type"\nA\\B')).toBe('"Type\\" A\\\\B"');
  expect(serialize(el("span", {}, ["A\0B <&'"]))).toBe("<span>A�B &lt;&amp;&apos;</span>");
  expect(() => serialize(el("svg", {}, [el("g", { id: "a" }), el("g", { id: "a" })])))
    .toThrow("Duplicate subHTML id: a");
  expect(() => serialize(el("rect", { x: NaN }))).toThrow("Invalid x");
});

test("default paragraph metrics survive missing leading and identity transform components", () => {
  const descriptor = { ...point, textShape: [{ ...point.textShape[0], transform: {} }],
    transform: { xx: 1, yy: 1, xy: 0, yx: 0, ty: 5 }, paragraphStyleRange: [
      { from: 0, to: 1, paragraphStyle: { align: { _value: "center" }, defaultStyle: style } },
    ], textStyleRange: [{ from: 0, to: 1, textStyle: { autoLeading: false } }] };
  const t = readText(descriptor, bounds, document);
  expect(t.matrix).toEqual([1, 0, 0, 1, 0, 5]);
  expect(t.lineHeight).toBeCloseTo(21.6);
  expect(renderedText(t).children[0].attributes["text-anchor"]).toBe("middle");
  const plain = readText({ ...point, textShape: [{ char: { _value: "box" } }],
    paragraphStyleRange: [{}], textStyleRange: [{ from: 0, to: 1,
      textStyle: { ...style, fontStyleName: "Italic" } }] }, bounds, document);
  expect(renderedText(plain).children[0].attributes.style).toContain("font-style:italic;");
  for (const invalid of [{}, { ...point, textStyleRange: undefined },
    { ...point, textStyleRange: [{ from: 0, to: 1 }] }]) {
    expect(readText(invalid, bounds, document).kind).toBe("appearance");
  }
});

test("empty cache lines and a dedicated paragraph separator leave no visible glyphs", () => {
  const content = { ...readText(point, bounds, document), runs: [{ text: "A\r" }] };
  const cache = editor("A\r", { _type: "/L" }, line(0, { _type: "/S", 20: 0 }),
    { _type: "/L", 6: [segment(0, glyph([1], 2), glyph([1], 5))] });
  expect(positionedText(content, cache)).toEqual([{ x: 22, y: 40, run: { text: "A" } }]);
});

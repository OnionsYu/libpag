// Original Photoshop documents. Coordinates below are document pixels, including at 300 ppi.
const { app, action, constants: C, imaging } = require("photoshop");
const { storage } = require("uxp");
const sRGB = "sRGB IEC61966-2.1";
const px = (_value) => ({ _unit: "pixelsUnit", _value });
const pct = (_value) => ({ _unit: "percentUnit", _value });
const deg = (_value) => ({ _unit: "angleUnit", _value });
const en = (_enum, _value) => ({ _enum, _value });
const rgb = (red, grain, blue) => ({ _obj: "RGBColor", red, grain, blue });
const solid = (red, green, blue) => ({ _obj: "solidColorLayer", color: rgb(red, green, blue) });
const rect = (left, top, right, bottom, _obj = "rectangle") =>
  ({ _obj, left: px(left), top: px(top), right: px(right), bottom: px(bottom) });
const target = (layer) => [{ _ref: "layer", _id: layer.id }];

async function play(descriptor) {
  const [answer] = await action.batchPlay([
    { ...descriptor, _options: { dialogOptions: "silent" } },
  ], {});
  if (!answer || answer._obj === "error") {
    throw Error(descriptor._obj + " " + JSON.stringify(descriptor._target || "") + ": " + answer?.message);
  }
  return answer;
}

async function makeDocument(id) {
  return app.createDocument({
    name: id, width: 257, height: 173, resolution: id === "type-300" ? 300 : 72,
    mode: C.NewDocumentMode.RGB, depth: 8, profile: sRGB, fill: "transparent",
  });
}

async function atRoot(doc, layer) {
  if (layer.parent) await layer.move(doc.layers[0], C.ElementPlacement.PLACEBEFORE);
  return layer;
}

function ramp(x, y) {
  return [(17 + x * 3) % 256, (53 + y * 6) % 256, (199 + x + y * 2) % 256, 255];
}

async function paint(doc, name, left, top, width, height, sample) {
  const layer = await atRoot(doc, await doc.createPixelLayer({ name }));
  const data = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      data.set(typeof sample === "function" ? sample(x, y) : sample, (y * width + x) * 4);
    }
  }
  const image = await imaging.createImageDataFromBuffer(data, {
    width, height, colorSpace: "RGB", colorProfile: sRGB, components: 4, chunky: true,
  });
  try {
    await imaging.putPixels({ documentID: doc.id, layerID: layer.id, imageData: image,
                              targetBounds: { left, top } });
  } finally {
    image.dispose();
  }
  return layer;
}

async function group(doc, name, layers, mode = C.BlendMode.NORMAL) {
  return atRoot(doc, await doc.createLayerGroup({ name, fromLayers: layers, blendMode: mode }));
}

async function shape(doc, name, geometry, fill = solid(16, 144, 172), stroke = {}) {
  await play({ _obj: "make", _target: [{ _ref: "contentLayer" }], using: {
    _obj: "contentLayer", type: fill, shape: geometry,
    strokeStyle: { _obj: "strokeStyle", strokeStyleVersion: 2, strokeEnabled: false,
                   fillEnabled: true, ...stroke },
  } });
  const layer = await atRoot(doc, doc.activeLayers[0]);
  layer.name = name;
  return layer;
}

function pen(align = "Center", dash = []) {
  return {
    strokeEnabled: true, strokeStyleLineWidth: px(5),
    strokeStyleLineAlignment: en("strokeStyleLineAlignment", "strokeStyleAlign" + align),
    strokeStyleLineDashSet: dash.map((n) => ({ _unit: "pointsUnit", _value: n })),
    strokeStyleLineCapType: en("strokeStyleLineCapType", "strokeStyleRoundCap"),
    strokeStyleOpacity: pct(100), strokeStyleContent: solid(33, 38, 83),
  };
}

async function textLayer(doc, name, contents, x, y, size = 21, fontName = "ArialMT") {
  const layer = await atRoot(doc, await doc.createTextLayer({
    name, contents, position: { x, y }, fontSize: size, fontName,
  }));
  const ink = new app.SolidColor();
  ink.rgb.hexValue = "285B85";
  layer.textItem.characterStyle.color = ink;
  layer.name = name;
  return layer;
}

function gradient(kind) {
  const stops = [[0, rgb(14, 107, 164)], [1450, rgb(63, 211, 140)], [4096, rgb(245, 81, 68)]];
  return { _obj: "gradientLayer", type: en("gradientType", kind), angle: deg(28), dither: false,
    gradientsInterpolationMethod: en("gradientInterpolationMethodType", "classic"),
    gradient: {
      _obj: "gradientClassEvent", name: "Three stops", gradientForm: en("gradientForm", "customStops"),
      interfaceIconFrameDimmed: 4096,
      colors: stops.map(([location, color]) => ({ _obj: "colorStop", color, location,
        midpoint: 50, type: en("colorStopType", "userStop") })),
      transparency: [[0, 100], [4096, 20]].map(([location, value]) => ({
        _obj: "transferSpec", opacity: pct(value), location, midpoint: 50,
      })),
    },
  };
}

async function adjustment(doc, name, type) {
  await play({ _obj: "make", _target: [{ _ref: "adjustmentLayer" }],
    using: { _obj: "adjustmentLayer", type, name } });
  return atRoot(doc, doc.activeLayers[0]);
}

async function userMask(doc, layer, left, top, right, bottom) {
  doc.activeLayers = [layer];
  await doc.selection.selectEllipse({ left, top, right, bottom });
  await play({ _obj: "make", new: { _class: "channel" },
    at: { _ref: "channel", _enum: "channel", _value: "mask" }, using: en("userMaskEnabled", "revealSelection") });
  await doc.selection.deselect();
}

async function vectorMask(doc, layer, contours) {
  doc.activeLayers = [layer];
  const ref = { _ref: "path", _enum: "path", _value: "vectorMask" };
  const { hasVectorMask } = await play({ _obj: "get", _target: [{ _property: "hasVectorMask" }, ...target(layer)] });
  if (hasVectorMask) await play({ _obj: "delete", _target: [ref, ...target(layer)] });
  const paths = contours.map(([operation, coords]) => {
    const sub = new app.SubPathInfo();
    sub.closed = true;
    sub.operation = operation;
    sub.entireSubPath = coords.map((xy) => {
      const p = new app.PathPointInfo();
      p.kind = C.PointKind.CORNERPOINT;
      p.anchor = p.leftDirection = p.rightDirection = xy;
      return p;
    });
    return sub;
  });
  const name = "Fixture contour";
  await doc.pathItems.add(name, paths);
  try {
    await play({ _obj: "select", _target: [{ _ref: "path", _name: name }] });
    await play({ _obj: "make", _target: [{ _ref: "path" }, ...target(layer)], at: ref,
      using: { _ref: "path", _enum: "ordinal", _value: "targetEnum" } });
  } finally {
    await play({ _obj: "delete", _target: [{ _ref: "path", _name: name }] });
  }
  const { pathContents } = await play({ _obj: "get", _target: [{ _property: "pathContents" }, ref, ...target(layer)] });
  if (pathContents.pathComponents.length !== contours.length) throw Error("Vector mask lost contours");
}

async function effects(layer) {
  await play({ _obj: "set", _target: [{ _property: "layerEffects" }, ...target(layer)],
    to: { _obj: "layerEffects", scale: pct(100),
      dropShadow: { _obj: "dropShadow", enabled: true, color: rgb(28, 27, 71),
        mode: en("blendMode", "multiply"), opacity: pct(82), useGlobalAngle: false,
        localLightingAngle: deg(125), distance: px(8), chokeMatte: px(0), blur: px(7) },
      frameFX: { _obj: "frameFX", enabled: true, style: en("frameStyle", "outsetFrame"),
        paintType: en("frameFill", "solidColor"), mode: en("blendMode", "normal"),
        opacity: pct(100), size: px(3), color: rgb(236, 93, 54) },
      innerShadow: { _obj: "innerShadow", enabled: true, mode: en("blendMode", "multiply"),
        color: rgb(20, 39, 87), opacity: pct(60), useGlobalAngle: false,
        localLightingAngle: deg(55), distance: px(4), blur: px(6) },
    } });
}

const recipes = {
  async "gradient-models"(doc) {
    for(const [i,kind] of ["angle","diamond","reflected"].entries()) {
      await shape(doc,kind,rect(7+i*83,24,82+i*83,146),gradient(kind));
    }
  },
  async "vector-adjustment"(doc) {
    const base = await shape(doc, "Adjusted ellipse", rect(15, 23, 188, 137, "ellipse"), solid(68, 131, 168));
    const adjustmentLayer = await adjustment(doc, "Invert 65", { _obj: "invert" });
    adjustmentLayer.opacity = 65;
    await group(doc, "Adjusted group", [base, adjustmentLayer]);
    await shape(doc, "Unaffected marker", rect(176, 99, 239, 151), solid(175, 83, 57));
  },
  async "vector-object"(doc) {
    const temp = await storage.localFileSystem.getTemporaryFolder();
    const svg = await temp.createFile("pagx-shape-" + Date.now() + ".svg");
    try {
      await svg.write('<svg xmlns="http://www.w3.org/2000/svg" width="100" height="60" viewBox="0 0 100 60"><rect width="100" height="60" fill="#41677f"/><ellipse cx="48" cy="29" rx="32" ry="21" fill="#c69871"/></svg>');
      await play({_obj:"placeEvent",null:{_path:storage.localFileSystem.createSessionToken(svg),_kind:"local"},linked:false});
      doc.activeLayers[0].name="Embedded SVG";
      const twin=await doc.activeLayers[0].duplicate();
      twin.name="Second SVG";
      await twin.translate(43,35);
    } finally {await svg.delete();}
  },
  async "vector-symbol"(doc) {
    const temp = await storage.localFileSystem.getTemporaryFolder();
    const svg = await temp.createFile("pagx-symbol-" + Date.now() + ".svg");
    try {
      await svg.write(`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="100" height="60" viewBox="0 0 100 60">
        <metadata><producer xmlns="urn:design">vector fixture</producer></metadata>
        <defs><style>.paint, .other { fill: #c69871; }</style>
          <symbol id="badge" viewBox="0 0 100 60"><ellipse class="paint" cx="45" cy="30" rx="29" ry="20"/></symbol>
        </defs><rect width="100" height="60" fill="#41677f"/><use xlink:href="#badge" width="100" height="60"/>
      </svg>`);
      await play({_obj:"placeEvent",null:{_path:storage.localFileSystem.createSessionToken(svg),_kind:"local"},linked:false});
      doc.activeLayers[0].name = "Styled symbol";
    } finally { await svg.delete(); }
  },
  async "smart-blur"(doc) {
    await shape(doc,"Filter source",rect(27,27,138,113,"ellipse"),solid(201,89,65));
    await play({_obj:"newPlacedLayer"});
    const source=doc.activeLayers[0];
    source.name="Editable master";
    const copy=await source.duplicate();
    copy.name="Blurred instance";
    await copy.translate(85,29);
    doc.activeLayers=[copy];
    await copy.applyGaussianBlur(4);
  },
  async "smart-filter-mask"(doc) {
    await recipes["smart-blur"](doc);
    const layer=doc.activeLayers[0];
    await play({_obj:"select", _target:[{_ref:"channel",_enum:"channel",_value:"filterMask"},...target(layer)]});
    await doc.selection.selectRectangle({left:0,top:0,right:169,bottom:doc.height});
    await play({_obj:"fill",using:en("fillContents","color"),color:rgb(0,0,0),opacity:pct(100),mode:en("blendMode","normal")});
    await doc.selection.deselect();
    await play({_obj:"select",_target:[{_ref:"channel",_enum:"channel",_value:"RGB"}]});
  },
  async "smart-filter-gray"(doc) {
    await recipes["smart-blur"](doc);
    const layer = doc.activeLayers[0];
    layer.opacity = 64;
    await play({_obj:"select", _target:[{_ref:"channel",_enum:"channel",_value:"filterMask"},...target(layer)]});
    await doc.selection.selectRectangle({left:0,top:0,right:170,bottom:doc.height});
    await doc.selection.feather(8);
    await play({_obj:"fill",using:en("fillContents","color"),color:rgb(96,96,96),opacity:pct(100),mode:en("blendMode","normal")});
    await doc.selection.deselect();
    await play({_obj:"select",_target:[{_ref:"channel",_enum:"channel",_value:"RGB"}]});
  },
  async "soft-shape"(doc) {
    const layer = await shape(doc, "Soft vector shape", rect(36, 29, 218, 131, "ellipse"), solid(85, 165, 103));
    layer.vectorMaskDensity = 74;
    layer.vectorMaskFeather = 4;
  },
  async "vector-profile"(doc) {
    await shape(doc,"Profile shape",rect(8,25,121,118,"ellipse"),solid(210,94,41));
    await textLayer(doc,"Profile text","Color",134,86,23);
    await doc.convertProfile("Adobe RGB (1998)",C.Intent.RELATIVECOLORIMETRIC,true,false);
  },
  async empty(doc) {
    doc.layers[0].name = "Empty placeholder";
  },
  async flattened(doc) {
    await paint(doc, "Background source", 0, 0, doc.width, doc.height, ramp);
    await doc.flatten();
  },
  async layers(doc) {
    await paint(doc, '同名 & <A> 🖌', -19, 12, 121, 97, [25, 130, 172, 255]);
    const upper = await paint(doc, '同名 & <A> 🖌', 60, 43, 106, 95,
      (x) => [232, 113, 53, Math.min(255, x * 4)]);
    upper.opacity = 64;
    const tile = await paint(doc, "Locked", 115, 80, 99, 73, ramp);
    tile.positionLocked = true;
    const inner = await group(doc, "Inner", [tile]);
    const outer = await group(doc, "Outer", [inner]);
    outer.opacity = 75;
    const hidden = await paint(doc, "Hidden magenta", 0, 0, 257, 173, [255, 0, 255, 255]);
    (await group(doc, "Hidden group", [hidden])).visible = false;
    await atRoot(doc, await doc.createLayerGroup({ name: "Empty group" }));
    await paint(doc, "Bottom right overflow", 236, 159, 51, 37, [28, 209, 126, 255]);
  },
  async paths(doc) {
    await shape(doc, "Fractional rectangle", rect(12.5, 14.25, 111.5, 77.25));
    await shape(doc, "Bezier ellipse", rect(135.5, 19.25, 242.5, 109.25, "ellipse"),
                solid(231, 98, 69));
    await shape(doc, "Center stroke", rect(27, 100, 122, 151), solid(82, 194, 140), pen());
  },
  async "compound-paths"(doc) {
    const outer = [[18, 20], [113, 20], [113, 138], [18, 138]];
    const inner = [[37, 45], [92, 37], [83, 111], [48, 122]];
    const op = C.ShapeOperation;
    const subtract = await shape(doc, "Subtracted hole", rect(18, 20, 113, 138));
    await vectorMask(doc, subtract, [[op.SHAPEADD, outer], [op.SHAPESUBTRACT, inner]]);
    const xor = await shape(doc, "XOR overlap", rect(139, 24, 210, 138), solid(241, 136, 56));
    await vectorMask(doc, xor, [
      [op.SHAPEADD, [[139, 26], [213, 26], [213, 122], [139, 122]]],
      [op.SHAPEXOR, [[177, 58], [239, 58], [239, 148], [177, 148]]],
    ]);
  },
  async fills(doc) {
    await shape(doc, "Linear translucent stops", rect(12, 14, 122, 79), gradient("linear"));
    await shape(doc, "Radial translucent stops", rect(138, 14, 243, 100, "ellipse"), gradient("radial"));
    await shape(doc, "Inside dashed stroke", rect(20, 107, 125, 155), solid(222, 168, 62), pen("Inside", [16, 12]));
    await shape(doc, "Outside stroke only", rect(155, 107, 229, 148, "ellipse"), solid(40, 75, 135),
                { ...pen("Outside"), fillEnabled: false });
  },
  async "type-72"(doc) {
    await textLayer(doc, "Editable baseline", "PAGX & <Type>", 17, 59, 24);
  },
  async "type-300"(doc) {
    await textLayer(doc, "Editable baseline", "PAGX & <Type>", 17, 59, 24);
  },
  async "international-type"(doc) {
    const faces = ["NotoSansCJKsc-Regular", "SourceHanSansSC-Regular", "PingFangSC-Regular", "MicrosoftYaHei"];
    const installed = new Set(Array.from(app.fonts, (font) => font.postScriptName));
    const font = faces.find((face) => installed.has(face));
    if (!font) throw Error("Install a Simplified Chinese font listed in recipes.js");
    await textLayer(doc, "CJK and Latin", "中文 PAGX 07", 18, 68, 25, font);
    await textLayer(doc, "Combining and punctuation", "Cafe\u0301  &  <01>", 18, 119, 21);
  },
  async typography(doc) {
    const box = await textLayer(doc, "Paragraph", "Blue  type wraps here\rNext line", 15, 35, 17);
    await box.textItem.convertToParagraphText();
    box.textItem.paragraphStyle.justification = C.Justification.CENTER;
    const { textKey } = await play({ _obj: "get", _target: [{ _property: "textKey" }, ...target(box)] });
    const shape = textKey.textShape[0];
    shape.bounds = { _obj: "bounds", top: px(0), left: px(0), right: px(140), bottom: px(104) };
    const style = textKey.textStyleRange[0].textStyle;
    textKey.textStyleRange = [
      { _obj: "textStyleRange", from: 0, to: 4, textStyle: { ...style, fontPostScriptName: "Arial-BoldMT",
        fontStyleName: "Bold", color: rgb(212, 57, 50) } },
      { _obj: "textStyleRange", from: 4, to: textKey.textKey.length, textStyle: { ...style, tracking: 35 } },
    ];
    await play({ _obj: "set", _target: target(box), to: textKey });
    const turned = await textLayer(doc, "Rotated text", "Tilt", 164, 132, 24);
    await turned.rotate(-16);
    const vertical = await textLayer(doc, "Vertical type", "ABC", 217, 37, 15);
    vertical.textItem.orientation = C.Direction.VERTICAL;
  },
  async "warp-type"(doc) {
    await textLayer(doc, "Straight control", "On a curve", 28, 55, 26);
    const curved = await textLayer(doc, "Arc warp", "On a curve", 28, 133, 26);
    const ref = [{ _property: "textKey" }, ...target(curved)];
    const { textKey } = await play({ _obj: "get", _target: ref });
    textKey.warp = { _obj: "warp", warpStyle: en("warpStyle", "warpArc"), warpValue: 42,
      warpRotate: en("orientation", "horizontal"), warpPerspective: 0, warpPerspectiveOther: 0 };
    await play({ _obj: "set", _target: target(curved), to: textKey });
    const result = await play({ _obj: "get", _target: ref });
    if (result.textKey.warp.warpStyle._value !== "warpArc") throw Error("Missing arc warp");
  },
  async clipping(doc) {
    const base = await paint(doc, "Soft base", 13, 27, 124, 109,
      (x) => [23, 136, 170, Math.min(255, 24 + x * 2)]);
    const first = await paint(doc, "Clip one", -8, 53, 110, 46, [248, 80, 62, 205]);
    const second = await paint(doc, "Clip two", 72, 8, 90, 102, [239, 190, 72, 215]);
    await group(doc, "Clipping group", [base, first, second]);
    first.isClippingMask = true;
    second.isClippingMask = true;
    second.opacity = 66;
    const invisible = await paint(doc, "Hidden base", 158, 57, 76, 86, ramp);
    const clipped = await paint(doc, "Invisible clipped magenta", 145, 12, 99, 142, [255, 0, 255, 255]);
    clipped.isClippingMask = true;
    invisible.visible = false;
    await shape(doc, "Independent marker", rect(184, 110, 231, 153));
  },
  async masks(doc) {
    const masked = await paint(doc, "Soft pixel mask", 6, 10, 110, 79, ramp);
    await userMask(doc, masked, 22, 22, 96, 74);
    masked.layerMaskDensity = 73;
    masked.layerMaskFeather = 4;
    const disabled = await paint(doc, "Disabled mask", 138, 14, 96, 68, ramp);
    await userMask(doc, disabled, 159, 27, 208, 71);
    await play({ _obj: "set", _target: target(disabled), to: { _obj: "layer", userMaskEnabled: false } });
    const both = await shape(doc, "Vector and pixel masks", rect(12, 99, 120, 161, "ellipse"));
    await userMask(doc, both, 38, 85, 116, 149);
    const child = await paint(doc, "Group mask child", 135, 92, 108, 71, [238, 133, 55, 255]);
    const g = await group(doc, "Group mask", [child]);
    await userMask(doc, g, 159, 98, 236, 157);
  },
  async "vector-mask"(doc) {
    const tile = await paint(doc, "Pixel layer with vector mask", 8, 16, 231, 137, ramp);
    await vectorMask(doc, tile, [[C.ShapeOperation.SHAPEADD, [[22, 48], [106, 22], [224, 90], [92, 141]]]]);
    tile.vectorMaskFeather = 3.5;
    tile.vectorMaskDensity = 77;
  },
  async "pattern-fill"(doc) {
    const x = 11, y = 17;
    const tile = await paint(doc, "Original 9 by 7 tile", x, y, 9, 7,
      (u, v) => ((u + 2 * v) % 7 < 3 ? [26, 135, 155, 255] : [250, 155, 80, 255]));
    await doc.selection.selectRectangle({ left: x, top: y, right: x + 9, bottom: y + 7 });
    const name = "PAGX fixture tile " + Date.now();
    await play({ _obj: "make", _target: [{ _ref: "pattern" }], name,
      using: { _ref: [{ _ref: "property", _property: "selection" },
                      { _ref: "document", _enum: "ordinal", _value: "targetEnum" }] } });
    try {
      await doc.selection.deselect();
      const layer = await shape(doc, "Embedded pattern", rect(24, 25, 232, 149, "ellipse"), {
        _obj: "patternLayer", pattern: { _obj: "pattern", name }, scale: pct(160), align: true,
      });
      const value = await play({ _obj: "get", _target: [{ _property: "adjustment" }, ...target(layer)] });
      if (value.adjustment[0].pattern.name !== name) throw Error("Unexpected pattern source");
      tile.visible = false;
    } finally {
      await play({ _obj: "delete", _target: [{ _ref: "pattern", _name: name }] });
    }
  },
  async effects(doc) {
    for (const [index, name] of ["Opacity 40", "Fill 40", "Fill 0"].entries()) {
      const x = 16 + index * 81;
      const layer = await shape(doc, name, rect(x, 48, x + 56, 114, "ellipse"), solid(59, 163, 157));
      await effects(layer);
      if (index === 0) layer.opacity = 40;
      else layer.fillOpacity = index === 1 ? 40 : 0;
    }
  },
  async "style-gallery"(doc) {
    const normal = en("blendMode", "normal");
    const glows = { enabled: true, mode: normal, color: rgb(250, 164, 40), opacity: pct(92), blur: px(9) };
    const styles = [
      { _obj: "outerGlow", ...glows }, { _obj: "innerGlow", ...glows },
      { _obj: "solidFill", enabled: true, mode: normal, color: rgb(230, 73, 86), opacity: pct(75) },
      { _obj: "gradientFill", enabled: true, mode: normal, opacity: pct(100), angle: deg(28),
        type: en("gradientType", "linear"), gradient: gradient("linear").gradient, scale: pct(100) },
      { _obj: "bevelEmboss", enabled: true, bevelStyle: en("bevelEmbossStyle", "innerBevel"),
        strengthRatio: pct(175), blur: px(6), useGlobalAngle: false, localLightingAngle: deg(110) },
      { _obj: "chromeFX", enabled: true, mode: en("blendMode", "multiply"),
        color: rgb(21, 41, 82), opacity: pct(80), localLightingAngle: deg(27), distance: px(5), blur: px(4) },
    ];
    for (const [i, effect] of styles.entries()) {
      const x = 18 + (i % 3) * 82, y = 15 + Math.floor(i / 3) * 82;
      const layer = await shape(doc, effect._obj, rect(x, y, x + 53, y + 50, "ellipse"));
      await play({ _obj: "set", _target: [{ _property: "layerEffects" }, ...target(layer)],
        to: { _obj: "layerEffects", scale: pct(100), [effect._obj]: effect } });
      const result = await play({ _obj: "get", _target: [{ _property: "layerEffects" }, ...target(layer)] });
      if (!result.layerEffects[effect._obj]?.enabled) throw Error("Missing style " + effect._obj);
    }
  },
  async "blend-modes"(doc) {
    const modes = [
      "NORMAL", "DISSOLVE", "DARKEN", "MULTIPLY", "COLORBURN", "LINEARBURN", "DARKERCOLOR",
      "LIGHTEN", "SCREEN", "COLORDODGE", "LINEARDODGE", "LIGHTERCOLOR", "OVERLAY", "SOFTLIGHT",
      "HARDLIGHT", "VIVIDLIGHT", "LINEARLIGHT", "PINLIGHT", "HARDMIX", "DIFFERENCE", "EXCLUSION",
      "SUBTRACT", "DIVIDE", "HUE", "SATURATION", "COLOR", "LUMINOSITY",
    ];
    for (const [i, mode] of modes.entries()) {
      const x = 4 + (i % 7) * 36, y = 6 + Math.floor(i / 7) * 41;
      const back = await paint(doc, "Backdrop", x, y, 32, 36, (u, v) => ramp(u * 3, v * 2));
      const front = await paint(doc, mode, x + 3, y + 3, 26, 30, (u, v) => [204 - v * 4, 43 + u * 6, 137, 201]);
      if (!C.BlendMode[mode]) throw Error("Unknown blend mode " + mode);
      front.blendMode = C.BlendMode[mode];
      await group(doc, "Mode " + mode, [back, front]);
    }
  },
  async "group-backdrop"(doc) {
    await paint(doc, "Backdrop", 6, 18, 245, 128, ramp);
    for (const [i, mode] of [C.BlendMode.PASSTHROUGH, C.BlendMode.NORMAL].entries()) {
      const x = 15 + i * 127;
      const tile = await paint(doc, "Partial tile", x, 39, 97, 78, [198, 119, 44, 184]);
      const adj = await adjustment(doc, "Invert", { _obj: "invert" });
      const g = await group(doc, i ? "Isolated" : "Pass through", [tile, adj], mode);
      g.opacity = 74;
    }
    await shape(doc, "Independent marker", rect(209, 126, 243, 161));
  },
  async "adjustment-stack"(doc) {
    await paint(doc, "Color ramp", 6, 10, 245, 151, ramp);
    await adjustment(doc, "Posterize", { _obj: "posterization", levels: 5 });
    await adjustment(doc, "Invert", { _obj: "invert" });
  },
  async "adjustment-gallery"(doc) {
    const channel = { _ref: "channel", _enum: "channel", _value: "composite" };
    const adjustments = [null,
      { _obj: "levels", adjustment: [{ _obj: "levelsAdjustment", channel, input: [24, 211], gamma: 1.35 }] },
      { _obj: "curves", adjustment: [{ _obj: "curvesAdjustment", channel, curve: [[0, 0], [90, 162], [255, 255]]
        .map(([horizontal, vertical]) => ({ _obj: "paint", horizontal, vertical })) }] },
      { _obj: "hueSaturation", adjustment: [{ _obj: "hueSatAdjustmentV2", hue: 55, saturation: 22, lightness: 0 }] },
      { _obj: "brightnessEvent", brightness: 44, contrast: 23, useLegacy: false },
      { _obj: "vibrance", vibrance: -82, saturation: -17 },
      { _obj: "exposure", exposure: 1.25, offset: 0.01, gammaCorrection: 1 },
      { _obj: "blackAndWhite", red: 40, yellow: 60, green: 40, cyan: 60, blue: 20, magenta: 80 },
      { _obj: "thresholdClassEvent", level: 117 },
      { _obj: "posterization", levels: 4 }, { _obj: "invert" },
      { _obj: "gradientMapClass", gradient: gradient("linear").gradient },
    ];
    for (const [index, setting] of adjustments.entries()) {
      const x = 5 + (index % 4) * 63, y = 6 + Math.floor(index / 4) * 55;
      const tile = await paint(doc, "Control", x, y, 57, 47, (u, v) => ramp(u * 2, v));
      if (setting) {
        const layer = await adjustment(doc, setting._obj, setting);
        await group(doc, "Adjust " + setting._obj, [tile, layer]);
      }
    }
  },
  async "blend-if"(doc) {
    await paint(doc, "Backdrop ramp", 7, 17, 243, 133, ramp);
    const top = await paint(doc, "Underlying gray, split sliders", 16, 29, 222, 104, [234, 84, 66, 255]);
    await play({ _obj: "set", _target: target(top), to: { _obj: "layer", blendRange: [{
      _obj: "blendRange", channel: { _ref: "channel", _enum: "channel", _value: "gray" },
      srcBlackMin: 0, srcBlackMax: 0, srcWhiteMin: 255, srcWhiteMax: 255,
      destBlackMin: 40, destBlackMax: 86, destWhiteMin: 161, destWhiteMax: 219,
    }] } });
    await shape(doc, "Independent marker", rect(184, 117, 238, 154));
  },
  async artboards(doc) {
    for (const [name, x, y, w, h, background] of [
      ["Board A", -38, 23, 106, 76, 1], ["Board B", 116, -9, 92, 105, 3],
    ]) {
      await play({ _obj: "make", _target: [{ _ref: "artboardSection" }], name,
        artboardRect: { _obj: "classFloatRect", left: x, top: y, right: x + w, bottom: y + h },
        artboardBackgroundType: background });
      const board = doc.activeLayers[0];
      board.name = name;
      const { artboard } = await play({ _obj: "get", _target: [{ _property: "artboard" }, ...target(board)] });
      await play({ _obj: "editArtboardEvent", _target: target(board),
        artboard: { ...artboard, artboardBackgroundType: background } });
    }
    if (doc.artboards.length !== 2) throw Error("Expected two artboards");
    for (const board of Array.from(doc.artboards)) {
      const { artboard } = await play({ _obj: "get", _target: [{ _property: "artboard" }, ...target(board)] });
      const r = artboard.artboardRect, x = r.left, y = r.top;
      const foreground = await doc.createPixelLayer({ name: "Spills across board edge" });
      await foreground.move(board, C.ElementPlacement.PLACEINSIDE);
      doc.activeLayers = [foreground];
      await doc.selection.selectRectangle({ left: x + 8, top: y + 19, right: r.right + 16, bottom: y + 52 });
      await play({ _obj: "fill", using: en("fillContents", "color"), color: rgb(32, 162, 172),
                   opacity: pct(100), mode: en("blendMode", "normal") });
      await doc.selection.deselect();
    }
  },
  async "smart-objects"(doc) {
    await paint(doc, "Embedded source", 18, 35, 71, 67, ramp);
    await play({ _obj: "newPlacedLayer" });
    const embedded = doc.activeLayers[0];
    embedded.name = "Embedded original";
    const shared = await embedded.duplicate();
    shared.name = "Shared, rotated, two smart filters";
    await shared.translate(119, 24);
    await shared.rotate(17);
    doc.activeLayers = [shared];
    await shared.applyGaussianBlur(2.25);
    await shared.applyHighPass(4);
    const nestedSource = await embedded.duplicate();
    doc.activeLayers = [nestedSource];
    await play({ _obj: "newPlacedLayer" });
    const nested = doc.activeLayers[0];
    nested.name = "Nested and skewed";
    await nested.translate(51, 72);
    await nested.skew(12, 0);
  },
  async "linked-object"(doc, folder, entry) {
    const links = await folder.createFolder("links");
    const source = await links.createFile("tile.png");
    const tile = await app.createDocument({ width: 49, height: 37, resolution: 72,
      mode: C.NewDocumentMode.RGB, depth: 8, profile: sRGB, fill: "transparent", name: "PAGX tile" });
    try {
      await paint(tile, "Original tile", 0, 0, 49, 37, ramp);
      await tile.saveAs.png(source, {}, true);
    } finally {
      await tile.closeWithoutSaving();
    }
    await doc.saveAs.psd(entry, { layers: true, embedColorProfile: true });
    await play({ _obj: "placeEvent", null: { _path: storage.localFileSystem.createSessionToken(source),
      _kind: "local" }, linked: true, freeTransformCenterState: en("quadCenterState", "QCSAverage") });
    const layer = doc.activeLayers[0];
    layer.name = "Relative linked tile";
    const twin = await layer.duplicate();
    twin.name = "Mirrored instance";
    doc.activeLayers = [twin];
    await play({ _obj: "flip", _target: target(twin), axis: en("orientation", "horizontal") });
    await twin.translate(61, 31);
    for (const instance of [layer, twin]) {
      const { smartObject } = await play({ _obj: "get", _target: [{ _property: "smartObject" }, ...target(instance)] });
      if (!smartObject.linked) throw Error("Expected a linked smart object");
    }
  },
  async "channels-comps"(doc) {
    await paint(doc, "Current state", 14, 20, 170, 113, ramp);
    const overlay = await paint(doc, "Alternate comp only", 35, 44, 181, 99, [240, 62, 82, 255]);
    await doc.layerComps.add({ name: "With overlay", visibility: true, position: true });
    overlay.visible = false;
    await doc.layerComps.add({ name: "Saved state", visibility: true, position: true });
    await doc.selection.selectEllipse({ left: 48, top: 22, right: 155, bottom: 105 });
    await doc.selection.save("Stored selection");
    await doc.selection.deselect();
  },
  async "deep-stack"(doc) {
    const rows = [];
    for (let y = 0; y < 8; y++) {
      const cells = [];
      for (let x = 0; x < 8; x++) {
        const layer = await paint(doc, "Tile " + (8 * y + x), 3 + x * 31, 3 + y * 20,
          33, 22, [30 + x * 27, 20 + y * 28, 161 - x * 9, 205]);
        cells.push(layer);
      }
      rows.push(await group(doc, "Row " + y, cells));
    }
    let level = rows;
    for (let depth = 1; level.length > 1; depth++) {
      const parents = [];
      for (let i = 0; i < level.length; i += 2) {
        parents.push(await group(doc, "Depth " + depth + " pair " + i / 2, level.slice(i, i + 2)));
      }
      level = parents;
    }
  },
  async "mixed-scene"(doc) {
    await paint(doc, "Card", 8, 8, 241, 157, [239, 231, 209, 255]);
    const base = await paint(doc, "Thumbnail", 20, 24, 76, 92, [48, 118, 132, 255]);
    const glaze = await paint(doc, "Clipped texture", 36, 52, 98, 90, ramp);
    glaze.isClippingMask = true;
    await group(doc, "Photo", [base, glaze]);
    await shape(doc, "Status dot", rect(111, 38, 132, 59, "ellipse"), solid(236, 106, 61));
    await textLayer(doc, "Editable title", "Plate 07", 111, 98, 24);
    const line = await paint(doc, "Styled footer", 19, 130, 210, 6, [45, 128, 138, 255]);
    await effects(line);
  },
};

for (const id of ["rgb16", "rgb32", "rgb16-opaque", "adobe-rgb", "untagged", "gray", "cmyk", "lab", "indexed", "bitmap"]) {
  recipes[id] = async (doc) => {
    await paint(doc, "Chromatic ramp", 7, 8, 188, 115, ramp);
    await paint(doc, "Translucent patch", 115, 68, 124, 86, [221, 78, 49, 137]);
    if (id.startsWith("rgb16") || id === "rgb32") {
      const hdr = id === "rgb32";
      doc.bitsPerChannel = hdr ? C.BitsPerChannelType.THIRTYTWO : C.BitsPerChannelType.SIXTEEN;
      const layer = await doc.createPixelLayer({ name: hdr ? "Linear range to 2.0" : "16 bit ramp" });
      const data = hdr ? new Float32Array(101 * 20 * 3) : new Uint16Array(101 * 20 * 3);
      for (let p = 0; p < data.length; p += 3) {
        const t = ((p / 3) % 101) / 100;
        data.set(hdr ? [t * 2, t, 0.18] : [Math.round(t * 32768), 12017, 24813], p);
      }
      const patch = await imaging.createImageDataFromBuffer(data, { width: 101, height: 20,
        components: 3, chunky: true, colorSpace: "RGB", colorProfile: sRGB });
      try {
        await imaging.putPixels({ documentID: doc.id, layerID: layer.id, imageData: patch,
          targetBounds: { left: 142, top: 18 } });
      } finally {
        patch.dispose();
      }
      if (id === "rgb16-opaque") await doc.flatten();
    }
    if (id === "adobe-rgb") await doc.convertProfile("Adobe RGB (1998)", C.Intent.RELATIVECOLORIMETRIC, true, false);
    if (id === "untagged") doc.colorProfileType = C.ColorProfileType.NONE;
    if (id === "indexed") await doc.changeMode(C.ChangeMode.INDEXEDCOLOR, {
      palette: C.Palette.LOCALADAPTIVE, colors: 32, transparency: true, dither: C.Dither.NONE,
    });
    if (id === "bitmap") {
      await doc.flatten();
      await doc.changeMode(C.ChangeMode.GRAYSCALE);
      await doc.changeMode(C.ChangeMode.BITMAP, { method: C.BitmapConversionType.HALFTHRESHOLD, resolution: 72 });
    }
    const modes = { gray: C.ChangeMode.GRAYSCALE, cmyk: C.ChangeMode.CMYK, lab: C.ChangeMode.LAB };
    if (modes[id]) await doc.changeMode(modes[id]);
  };
}

module.exports = { makeDocument, recipes };

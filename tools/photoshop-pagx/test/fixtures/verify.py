"""Verify a Photoshop corpus run against frozen references and the exporter's structure contract."""
import argparse
import base64
import collections
import json
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET

from PIL import Image, ImageChops, ImageFilter, ImageStat


def check_source(path, name, case):
    with path.open("rb") as file:
        header = struct.unpack(">4sH6xHIIHH", file.read(26))
    magic, version, _, height, width, depth, mode = header
    modes = {"bitmap": 0, "gray": 1, "indexed": 2, "cmyk": 4, "lab": 9}
    depths = {"bitmap": 1, "rgb16": 16, "rgb16-opaque": 16, "rgb32": 32}
    if (magic, version, depth, mode) != (b"8BPS", 1, depths.get(name, 8), modes.get(name, 3)):
        raise ValueError(f"unexpected PSD header {header}")
    if (width, height) != tuple(case["canvas"]) or case["ppi"] != (300 if name == "type-300" else 72):
        raise ValueError("PSD canvas or resolution differs")
    if name == "channels-comps" and (case["layerComps"] != 2 or case["channels"] != 4):
        raise ValueError("missing alpha channel or layer comp")
    if name in ("adobe-rgb", "vector-profile") and case["profile"] != "Adobe RGB (1998)":
        raise ValueError("expected Adobe RGB (1998)")
    if name == "untagged" and case["profile"] not in ("", "None"):
        raise ValueError("expected untagged RGB")
    if name == "linked-object":
        links = case["links"]
        if len(links) != 2 or any(link["file"] != "tile.png" or link["missing"] or not link["linked"] or not link["besidePSD"]
                                  for link in links) or not (path.parent / "links" / "tile.png").is_file():
            raise ValueError("two resolved linked instances and their sidecar are required")


def check_reference(image, name):
    if name == "compound-paths":
        alpha = image.getchannel("A")
        if [alpha.getpixel(p) for p in ((74, 70), (190, 70), (29, 62), (215, 120))] != [0, 0, 255, 255]:
            raise ValueError("the Photoshop reference must show the subtracted and XOR holes")
    if name == "clipping" and image.getpixel((180, 77))[3] != 0:
        raise ValueError("hidden clipping base should mask its entire chain")
    if name == "adjustment-gallery":
        control = image.crop((5, 6, 62, 53)).tobytes()
        for i in range(1, 12):
            x, y = 5 + (i % 4) * 63, 6 + (i // 4) * 55
            if image.crop((x, y, x + 57, y + 47)).tobytes() == control:
                raise ValueError(f"adjustment {i} produced an unchanged control swatch")


def similar_ink(original, rendered):
    # Compare shapes of the glyphs in both directions. A one-pixel AA shift can affect
    # nearly every sample on a thin stem, yet must not excuse a missing line of type.
    a, b = original.getchannel("A"), rendered.getchannel("A")
    left, right = a.getbbox(), b.getbbox()
    if not left or not right or any(abs(x - y) > 2 for x, y in zip(left, right)):
        return False
    a_mass, b_mass = ImageStat.Stat(a).sum[0], ImageStat.Stat(b).sum[0]
    if min(a_mass, b_mass) < 0.8 * max(a_mass, b_mass):
        return False
    masks = [i.point(lambda v: 255 if v >= 96 else 0) for i in (a, b)]
    for own, other in (masks, masks[::-1]):
        unmatched = ImageChops.subtract(own, other.filter(ImageFilter.MaxFilter(5)))
        if ImageStat.Stat(unmatched).sum[0] > 0.01 * ImageStat.Stat(own).sum[0]:
            return False
    return True


def premultiplied(path):
    with Image.open(path) as image:
        pixels = image.convert("RGBA").convert("RGBa")
        return Image.frombytes("RGBA", pixels.size, pixels.tobytes())


def compare(original, rendered):
    if original.size != rendered.size:
        raise ValueError(f"canvas {rendered.size}, expected {original.size}")
    diff = ImageChops.difference(original, rendered)
    maximum = diff.getchannel(0)
    for band in diff.split()[1:]:
        maximum = ImageChops.lighter(maximum, band)
    hist = maximum.histogram()
    ink = ImageChops.lighter(original.getchannel("A"), rendered.getchannel("A"))
    area = max(1, sum(ink.histogram()[1:]))
    return (max(ImageStat.Stat(diff).mean), maximum.getextrema()[1],
            100 * sum(hist[17:]) / area)


def check_structure(scene, name):
    if scene.tag != "pagx":
        raise ValueError("missing PAGX root")
    for image in scene.iter("Image"):
        prefix, data = image.attrib["source"].split(",", 1)
        if prefix != "data:image/png;base64" or not base64.b64decode(data, validate=True).startswith(b"\x89PNG\r\n\x1a\n"):
            raise ValueError("expected an embedded PNG")
    if any("import" in layer.attrib for layer in scene.iter("Layer")):
        raise ValueError("unexpected external layer")
    ids = [e.attrib["id"] for e in scene.iter() if "id" in e.attrib]
    if len(ids) != len(set(ids)):
        raise ValueError("duplicate PAGX id")
    for tag, attr in (("ImagePattern", "image"), ("Path", "data"), ("GlyphRun", "font"),
                      ("Layer", "mask"), ("Layer", "composition")):
        for item in scene.iter(tag):
            value = item.get(attr, "")
            if value.startswith("@") and value[1:] not in ids:
                raise ValueError(f"unresolved {tag} reference {value}")
    tags = collections.Counter(element.tag for element in scene.iter())
    names = [layer.get("name", "") for layer in scene.iter("Layer")]
    texts = [node.get("text", "") for node in scene.iter("Text")]
    if name in ("type-72", "type-300"):
        if (texts != ["PAGX & <Type>"] or not tags["Glyph"] or not tags["GlyphRun"]
                or float(next(scene.iter("Text")).get("fontSize", 0)) != 24):
            raise ValueError("missing editable title or embedded glyphs")
    if name == "typography" and ("Blue" not in texts or "Next line" not in texts or not tags["GlyphRun"]):
        raise ValueError("paragraph style ranges or line breaks lost")
    if name == "typography":
        if tags["Image"] or "Tilt" not in texts or "ABC" not in texts or not any(e.get("writingMode") == "vertical" for e in scene.iter("TextBox")):
            raise ValueError("affine or vertical type was flattened")
    if name in ("masks", "vector-mask"):
        masks = [l for l in scene.iter("Layer") if l.get("mask")]
        if len(masks) < (3 if name == "masks" else 1) or not tags["BlurFilter"]:
            raise ValueError("mask and feather must remain independent")
        if name == "masks" and not tags["Ellipse"] or name == "vector-mask" and not tags["Path"]:
            raise ValueError("source vector geometry missing")
    if name == "soft-shape" and (tags["Image"] or not tags["Ellipse"] or not tags["BlurFilter"]
                                 or not any(layer.get("mask") for layer in scene.iter("Layer"))):
        raise ValueError("expected a feathered vector silhouette and independent fill")
    if name == "gradient-models" and (tags["Image"] or any(tags[k] != 1 for k in
                                    ("ConicGradient", "DiamondGradient", "LinearGradient"))):
        raise ValueError("expected editable angle, diamond and reflected gradients")
    if name == "vector-profile" and (tags["Image"] or not tags["Ellipse"] or texts != ["Color"]):
        raise ValueError("color-managed vector geometry or editable text missing")
    if name == "effects" and (tags["Image"] or tags["DropShadowFilter"] != 3 or tags["InnerShadowFilter"] != 3
                              or len([n for n in scene.iter("Stroke") if n.get("align") == "outside"]) != 3):
        raise ValueError("each of the three distinct Fill/Opacity controls requires two shadows and an outer stroke")
    if name == "style-gallery" and (tags["Image"] != 4 or not tags["Ellipse"] or not tags["LinearGradient"]):
        raise ValueError("solid and gradient overlays must retain the underlying shape")
    if name == "international-type":
        original = ["中文 PAGX 07", "Cafe\u0301  &  <01>"]
        if texts != original:
            raise ValueError(f"original text {original!r}, exported {texts!r}")
    if name == "paths" and (tags["Rectangle"] != 2 or tags["Ellipse"] != 1 or not tags["Stroke"] or tags["Image"]):
        raise ValueError("expected three vector paths and a vector stroke")
    if name == "empty" and (tags["Image"] or tags["Path"] or tags["Text"]):
        raise ValueError("empty scene acquired visible content")
    if name == "layers":
        if names.count("同名 & <A> 🖌") != 2 or any("Hidden" in n or "Empty" in n for n in names):
            raise ValueError("duplicate names lost, or hidden/empty layer emitted")
        if scene.find(".//Layer[@name='Outer']/Layer[@name='Inner']/Layer[@name='Locked']") is None:
            raise ValueError("group hierarchy lost")
    if name in ("clipping", "group-backdrop", "blend-if") and (not tags["Image"] or not any("marker" in n.lower() for n in names)):
        raise ValueError("expected composited content and independent vector marker")
    if name == "artboards" and {l.get("name") for l in scene.iter("Layer") if
                               l.get("clipToBounds") == "true" and l.get("name")} != {"Board A", "Board B"}:
        raise ValueError("expected two clipped artboards")
    if name == "mixed-scene" and (not tags["Ellipse"] or not tags["Image"] or "Plate 07" not in texts):
        raise ValueError("mixed scene lost its text, vector or raster content")
    if name in ("adjustment-stack", "adobe-rgb", "untagged", "gray", "cmyk", "lab", "indexed",
                "bitmap", "rgb16", "rgb16-opaque", "rgb32") and (tags["Image"] != 1 or tags["Text"] or tags["Path"]):
        raise ValueError("expected one composited image")
    if name == "compound-paths":
        if tags["Image"] or [e.get("mode") for e in scene.iter("MergePath")] != ["difference", "xor"]:
            raise ValueError("expected the original subtract and XOR operands")
    if name == "fills":
        dashed = scene.find(".//Layer[@name='Inside dashed stroke']")
        if (tags["Image"] or not tags["LinearGradient"] or not tags["RadialGradient"] or
                not any(e.get("align") == "outside" for e in scene.iter("Stroke")) or
                dashed is None or dashed.find(".//Path") is None):
            raise ValueError("missing gradient, aligned stroke or Photoshop dash outline")
    if name == "pattern-fill":
        tile = scene.find(".//ImagePattern")
        if (tags["Image"] != 1 or tags["ImagePattern"] != 1 or not tags["Ellipse"] or
                tile.get("tileModeX") != "repeat" or tile.get("tileModeY") != "repeat"):
            raise ValueError("expected one embedded repeat cell and the source ellipse")
    if name == "vector-adjustment":
        adj = scene.find(".//Layer[@name='Invert 65']")
        if (tags["Image"] or adj is None or adj.find("ColorMatrixFilter") is None or
                adj.find(".//Ellipse") is None or adj.find(".//Layer[@name='Unaffected marker']") is not None):
            raise ValueError("invert must apply to the editable ellipse alone")
    if name in ("vector-object", "smart-blur"):
        instances = [l.get("composition") for l in scene.iter("Layer") if l.get("composition")]
        if (tags["Image"] or len(instances) != 2 or len(set(instances)) != 1 or
                not tags["Ellipse"] or (name == "smart-blur" and tags["BlurFilter"] != 1)):
            raise ValueError("expected two instances sharing an editable vector source")
    if name == "vector-symbol" and (tags["Image"] or not tags["Composition"] or tags["Ellipse"] != 1 or
                                   "#c69871" not in {e.get("color", "").lower() for e in scene.iter("Fill")}):
        raise ValueError("expected an editable SVG symbol with its class fill")
    if name in ("smart-filter-mask", "smart-filter-gray"):
        copies = [l.get("composition") for l in scene.iter("Layer") if l.get("composition")]
        if (tags["Image"] != 2 or tags["Ellipse"] != 1 or tags["BlurFilter"] != 1 or
                len(copies) != 3 or len(set(copies)) != 1 or
                not any(l.get("blendMode") == "plusLighter" for l in scene.iter("Layer"))):
            raise ValueError("a partial filter mask needs two complementary masks over a single vector source")
    if name == "smart-objects" and (tags["Composition"] < 2 or not any(l.get("composition") for l in scene.iter("Layer"))):
        raise ValueError("missing nested reusable smart object")
    if name == "linked-object":
        instances = [l for l in scene.iter("Layer") if l.get("composition")]
        if len(instances) != 2 or len({l.get("composition") for l in instances}) != 1:
            raise ValueError("linked instances must share a composition")
    if name == "blend-modes" and len([n for n in names if n.startswith("Mode ")]) != 27:
        raise ValueError("expected 27 blend mode groups")
    if name == "adjustment-gallery" and len([n for n in names if n.startswith("Adjust ")]) != 11:
        raise ValueError("expected control and 11 adjustment groups")
    if name == "warp-type" and ("On a curve" not in texts or not tags["Path"] or tags["Image"]):
        raise ValueError("expected editable control and vector warp outline")
    if name == "deep-stack":
        for y in range(8):
            ancestry = "/".join(f"Layer[@name='Depth {d} pair {y // (2 ** d)}']" for d in (3, 2, 1))
            row = scene.find(f".//{ancestry}/Layer[@name='Row {y}']")
            if row is None or [l.get("name") for l in row.findall("Layer")] != [f"Tile {8 * y + x}" for x in range(8)]:
                raise ValueError(f"row {y} lost its ancestry or paint order")


def verify(args, folder):
    report = json.loads((args.run / "report.json").read_text())
    if not report.get("restored") or report["state"] not in ("complete", "failed"):
        raise ValueError("incomplete run or original documents not restored")
    failures = []
    cases = report["cases"]
    source_dir = args.run / "psd" if (args.run / "psd").exists() else Path(__file__).resolve().parent / "psd"
    expected = set(args.cases or (p.stem for p in args.reference.glob("*.png")))
    if not expected or not expected.issubset(cases) or (not args.cases and expected != set(cases)):
        raise ValueError(f"fixture list differs: missing {expected - set(cases)}, extra {set(cases) - expected}")
    if not args.cases and set(p.stem for p in source_dir.glob("*.psd")) != expected:
        raise ValueError("PSD files and reference manifest differ")
    for name in sorted(expected):
        case = cases[name]
        try:
            if "canvas" not in case:
                raise ValueError(case.get("error", "missing Photoshop document"))
            if case.get("referenceError"):
                raise ValueError("Photoshop reference: " + case["referenceError"])
            check_source(source_dir / (name + ".psd"), name, case)
            reference = premultiplied(args.reference / (name + ".png"))
            check_reference(reference, name)
            fresh = premultiplied(args.run / "reference" / (name + ".png"))
            if reference.size != fresh.size or reference.tobytes() != fresh.tobytes():
                raise ValueError("reopened Photoshop appearance differs from the frozen reference")
            if case.get("error"):
                raise ValueError(case["error"])
            if case["export"]["warnings"]:
                raise ValueError(str(case["export"]["warnings"]))
            source = args.run / "exports" / (name + ".pagx")
            scene = ET.parse(source).getroot()
            if tuple(case["canvas"]) != reference.size or (int(scene.get("width")), int(scene.get("height"))) != reference.size:
                raise ValueError("reference, PSD and PAGX canvas dimensions disagree")
            output = folder / (name + ".png")
            subprocess.run([args.pagx, "render", "-o", output, source], check=True, capture_output=True)
            rendered = premultiplied(output)
            mae, peak, changed = compare(reference, rendered)
            metrics = f"MAE={mae:.3f}, peak={peak}, >16={changed:.2f}%"
            check_structure(scene, name)
            if name in ("type-72", "type-300", "typography", "international-type", "warp-type"):
                good = mae <= 4 and similar_ink(reference, rendered)
            elif name == "vector-profile":
                area = (128, 0, reference.width, reference.height)
                good = mae <= 1 and similar_ink(reference.crop(area), rendered.crop(area))
            elif name == "effects":
                # Photoshop spreads a frame on its pixel matte. Native strokes retain a smooth
                # analytic edge. Check both the edge budget and the three interior alpha values.
                centers = [rendered.getpixel((44 + 81 * i, 81))[3] for i in range(3)]
                good = centers == [102, 102, 0] and mae <= 1 and peak <= 64 and changed <= 4.5
            elif name == "gradient-models":
                # The discontinuity at the conic seam can cross one output sample.
                good = mae <= 0.75 and changed <= 0.1
            elif name in ("smart-blur", "smart-filter-gray"):
                good = mae <= 0.75 and changed <= 0.1 and peak <= 24
            elif name in ("masks", "vector-mask", "soft-shape"):
                good = mae <= 1 and peak <= 16 and changed == 0
            elif name == "blend-modes":
                good = peak <= 3 and mae <= 0.5
            elif name == "smart-objects":
                good = mae <= 0.5 and changed <= 1
            elif name == "mixed-scene":
                good = mae <= 2 and changed <= 3
            elif name in ("paths", "fills", "compound-paths", "pattern-fill", "style-gallery", "vector-object", "vector-symbol", "vector-adjustment", "smart-filter-mask", "clipping", "group-backdrop", "blend-if"):
                good = mae <= 0.5 and changed <= 2
            else:
                good = peak <= 1
            if not good:
                raise ValueError(metrics)
            if args.roundtrip:
                html = args.run / "exports" / (name + ".subset.html")
                imported = folder / (name + "-roundtrip.pagx")
                subprocess.run([args.pagx, "import", html, "--html-no-snapshot", "--images", "embed",
                                "-o", imported], capture_output=True, check=True)
                if scene.find(".//GlyphRun") is not None:
                    subprocess.run([args.pagx, "embed", imported], check=True, capture_output=True)
                imported_scene = ET.parse(imported).getroot()
                check_structure(imported_scene, name)
                for scale in (1, 4):
                    first = output if scale == 1 else folder / (name + "-4x.png")
                    second = folder / (name + f"-roundtrip-{scale}x.png")
                    if scale > 1:
                        subprocess.run([args.pagx, "render", "--scale", str(scale), "-o", first, source],
                                       check=True, capture_output=True)
                    subprocess.run([args.pagx, "render", "--scale", str(scale), "-o", second, imported],
                                   check=True, capture_output=True)
                    direct, replay = premultiplied(first), premultiplied(second)
                    delta = compare(direct, replay)
                    if scene.find(".//GlyphRun") is not None:
                        # Photoshop and the standalone CLI can resolve differently hinted system
                        # outlines. Verify the source runs and glyph placement as well as coverage.
                        def runs(root):
                            return [(t.get("text"), t.get("fontFamily"), t.get("fontStyle"), t.get("fontSize"))
                                    for t in root.iter("Text")]
                        if runs(scene) != runs(imported_scene) or delta[0] > 1.5 or not similar_ink(
                                direct.resize(reference.size, Image.Resampling.BOX),
                                replay.resize(reference.size, Image.Resampling.BOX)):
                            raise ValueError(f"subHTML {scale}x text differs: {delta}")
                    elif delta[0] > 0.5 or delta[2] > 1:
                        raise ValueError(f"subHTML {scale}x render differs: {delta}")
                    # Resizing paths in Photoshop is scale-covariant. Resizing a PSD may keep
                    # stroke widths and gradient transforms fixed, so it is a different artwork.
                    scaled = args.run / "reference-4x" / (name + ".png")
                    if name == "compound-paths" and scale == 4 and scaled.exists():
                        delta = compare(premultiplied(scaled), premultiplied(first))
                        if delta[0] > 0.2 or delta[2] > 0.5:
                            raise ValueError(f"4x Photoshop contours differ: {delta}")
            print(f"PASS {name:20} {metrics}")
        except (OSError, KeyError, ValueError, struct.error, ET.ParseError, subprocess.CalledProcessError) as exc:
            detail = exc.stderr.decode(errors="replace").strip() if isinstance(exc, subprocess.CalledProcessError) else str(exc)
            print(f"FAIL {name:20} {detail}")
            failures.append(name)
    print(f"{len(expected) - len(failures)}/{len(expected)} passed")
    return bool(failures)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("run", type=Path, help="The run-* folder inside the test plugin's PluginData")
    parser.add_argument("--roundtrip", action="store_true", help="Reimport standalone subHTML and compare at 1x and 4x")
    parser.add_argument("--reference", type=Path, default=Path(__file__).resolve().parent / "reference")
    parser.add_argument("--pagx", default="pagx")
    parser.add_argument("--render-dir", type=Path, help="Keep rendered PNGs for inspection")
    parser.add_argument("--case", dest="cases", action="append", help="Verify only the named fixture")
    args = parser.parse_args()
    if args.render_dir:
        args.render_dir.mkdir(exist_ok=True, parents=True)
        return verify(args, args.render_dir)
    with tempfile.TemporaryDirectory() as temp:
        return verify(args, Path(temp))


if __name__ == "__main__":
    sys.exit(main())

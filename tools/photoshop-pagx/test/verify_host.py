"""Compare PAGX playback with the reference pixels captured inside Photoshop."""
import argparse
import base64
import json
import re
from urllib.parse import unquote
from pathlib import Path
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET

from PIL import Image, ImageChops, ImageStat


def premultiplied(path):
    # Transparent RGB can differ without changing the output. Keep four comparable byte bands.
    with Image.open(path) as image:
        pixels = image.convert("RGBa")
        return Image.frombytes("RGBA", pixels.size, pixels.tobytes())


def compare(folder, name, renderer, temporary, tolerance):
    source = folder / f"{name}.pagx"
    output = temporary / f"{name}.png"
    subprocess.run([renderer, "render", "-o", output, source], check=True)
    reference = "reference" if name in ("file", "current") else f"{name}-reference"
    original = premultiplied(folder / f"{reference}.png")
    rendered = premultiplied(output)
    assert original.size == rendered.size, (name, original.size, rendered.size)

    difference = ImageChops.difference(original, rendered)
    averages = ImageStat.Stat(difference).mean
    assert max(averages) <= tolerance, (name, averages)
    if name == "clipped":
        assert max(upper for _, upper in difference.getextrema()) <= 1
    if name == "unsaved":
        # Font rasterizers can differ at the edges. Check the ink position independently.
        assert all(abs(a - b) <= 2 for a, b in zip(original.getbbox(), rendered.getbbox()))
    print(f"{name}: RGBA mean absolute error " + ", ".join(f"{n:.3f}" for n in averages))

    xml = ET.parse(source)
    assert all(image.get("source", "").startswith("data:image/png;base64,") for image in xml.iter("Image"))
    assert all("import" not in layer.attrib for layer in xml.iter("Layer"))
    assert not any(node.tag.rsplit("}", 1)[-1] == "svg" for node in xml.iter())
    if name == "unsaved":
        assert any(text.get("text") == "PAGX Title" for text in xml.iter("Text"))
        assert xml.find(".//GlyphRun") is not None and xml.find(".//Glyph") is not None
    elif name == "modified":
        assert any(l.get("id", "").startswith("ps-") and l.find(".//ImagePattern") is None
                   and any(e.tag in ("Rectangle", "Ellipse", "Path") for e in l.iter())
                   for l in xml.iter("Layer")) and xml.find(".//Image") is not None
        photo = xml.find(".//Layer[@name='vector mask layer']")
        assert photo is not None and photo.get("mask")
        assert any(l.get("composition") and l.get("matrix") for l in photo.iter("Layer"))
    elif name == "artboards":
        assert sum(layer.get("clipToBounds") == "true" for layer in xml.iter("Layer")) == 2


def verify_subset(folder, name, renderer, temporary):
    # Move only the HTML into a new directory before opening it with the public importer.
    html = temporary / f"副本 {name}.subset.html"
    shutil.copyfile(folder / f"{name}.subset.html", html)
    root = ET.parse(html).getroot()
    assert root.tag == "html" and root.find("head/meta").get("charset") == "utf-8"
    sources = {image.attrib["src"] for image in root.iter("img")}
    # An independently sampled mask embeds its own PNG inside a percent-encoded SVG.
    for node in root.iter():
        for payload in re.findall(r'data:image/svg\+xml,([^")]+)', node.get("style", "")):
            mask = ET.fromstring(unquote(payload))
            sources.update(image.attrib["href"] for image in mask.iter()
                           if image.tag.rsplit("}", 1)[-1] == "image")
    for src in sources:
        prefix, encoded = src.split(",", 1)
        assert prefix == "data:image/png;base64"
        assert base64.b64decode(encoded, validate=True).startswith(b"\x89PNG\r\n\x1a\n")
    original = ET.parse(folder / f"{name}.pagx")
    assert set(sources) == {image.attrib["source"] for image in original.iter("Image")}
    if name == "modified":
        assert sources and any(e.tag in ("path", "rect", "ellipse") for svg in root.iter("svg") for e in svg)
    if name == "unsaved":
        assert root.find(".//svg/text").text == "PAGX Title"
    converted = temporary / f"{name}-imported.pagx"
    subprocess.run([renderer, "import", html, "--html-no-snapshot", "--images", "embed", "-o", converted], check=True)
    imported = ET.parse(converted)
    assert set(sources) == {image.attrib["source"] for image in imported.iter("Image")}
    assert not any("import" in layer.attrib for layer in imported.iter("Layer"))
    if name == "unsaved":
        assert any(node.get("text") == "PAGX Title" for node in imported.iter("Text"))
    # The CLI optimizes paths and uses local fonts. Compare pixels with the same native
    # importer and glyph embedding settings as the direct Photoshop export.
    output = temporary / f"{name}-roundtrip.png"
    subprocess.run([renderer, "render", "-o", output, folder / f"{name}-roundtrip.pagx"], check=True)
    direct = premultiplied(temporary / f"{name}.png")
    roundtrip = premultiplied(output)
    assert roundtrip.size == direct.size and roundtrip.tobytes() == direct.tobytes(), name
    print(f"{name}: standalone subHTML render matches the direct PAGX")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("results", type=Path, help="Integration test plugin's PluginData directory")
    parser.add_argument("--pagx", default="pagx", help="PAGX CLI executable")
    args = parser.parse_args()
    report = json.loads((args.results / "report.json").read_text())
    assert report["state"] == "passed" and report["restored"], report
    assert report["cases"]["modified"]["reused"] and not report["cases"]["fromFile"]["reused"]
    assert report["cases"]["modifiedSubHTML"]["reused"] and not report["cases"]["fileSubHTML"]["reused"]
    assert all(not case["warnings"] for case in report["cases"].values()), report
    assert (args.results / "cancel.pagx").read_text() == "previous"
    assert (args.results / "cancel.subset.html").read_text() == "previous HTML"
    with tempfile.TemporaryDirectory() as temp:
        # The clip keeps its source alpha separately: integer compositing can round by one.
        # Native geometry and system glyphs have their own antialiasing at the edge.
        for name, tolerance in {"file": 0, "current": 0, "artboards": 0, "clipped": 0.1,
                                "sixteen": 0, "modified": 0.5, "unsaved": 4}.items():
            compare(args.results, name, args.pagx, Path(temp), tolerance)
        for name in ("file", "modified", "unsaved", "clipped"):
            verify_subset(args.results, name, args.pagx, Path(temp))


if __name__ == "__main__":
    main()

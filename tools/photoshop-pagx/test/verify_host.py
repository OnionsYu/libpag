"""Compare PAGX playback with the reference pixels captured inside Photoshop."""
import argparse
import json
from pathlib import Path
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
        assert xml.find(".//Path") is not None and xml.find(".//Image") is not None
    elif name == "artboards":
        assert sum(layer.get("clipToBounds") == "true" for layer in xml.iter("Layer")) == 2


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("results", type=Path, help="Integration test plugin's PluginData directory")
    parser.add_argument("--pagx", default="pagx", help="PAGX CLI executable")
    args = parser.parse_args()
    report = json.loads((args.results / "report.json").read_text())
    assert report["state"] == "passed" and report["restored"], report
    assert report["cases"]["modified"]["reused"] and not report["cases"]["fromFile"]["reused"]
    assert all(not case["warnings"] for case in report["cases"].values()), report
    assert (args.results / "cancel.pagx").read_text() == "previous"
    with tempfile.TemporaryDirectory() as temp:
        # A composite and the controlled raster/artboard cases match Photoshop exactly.
        # The remaining fixtures preserve editable paths or glyphs with different antialiasing.
        for name, tolerance in {"file": 0, "current": 0, "artboards": 0, "clipped": 0,
                                "sixteen": 0, "modified": 0.5, "unsaved": 4}.items():
            compare(args.results, name, args.pagx, Path(temp), tolerance)


if __name__ == "__main__":
    main()

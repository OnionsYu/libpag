"""Run against the native core linked into the shipped Photoshop addon."""
import binascii
import pathlib
import struct
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zlib


def png_chunk(kind, data):
    return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", binascii.crc32(kind + data))


def check(binary):
    with tempfile.TemporaryDirectory() as directory:
        root = pathlib.Path(directory)
        subprocess.run([binary, "--check-core", root], check=True)
        assets = root / "assets"
        assets.mkdir()
        image = assets / "layer.png"
        image.write_bytes(b"\x89PNG\r\n\x1a\n" +
                          png_chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 6, 0, 0, 0)) +
                          png_chunk(b"IDAT", zlib.compress(bytes([0, 45, 99, 201, 128]))) +
                          png_chunk(b"IEND", b""))
        html = root / "scene.subset.html"
        html.write_text("""<html><body style="width:64px;height:48px">
          <div id="title" name="同名"><p style="font-family:Arial;font-size:12px">A &amp; B</p></div>
          <svg id="vector" name="同名" width="8" height="8"><path d="M0 7 Q2 0 8 7 Z" fill="red"/></svg>
          <img id="photo" src="assets/layer.png" style="width:1px;height:1px"/>
          <div id="first" data-pagx-composition="shape" style="width:5px;height:6px"><svg width="5" height="6"><ellipse cx="2" cy="3" rx="2" ry="3"/></svg></div>
          <div id="second" data-pagx-composition="shape" style="width:5px;height:6px"><svg width="5" height="6"><ellipse cx="2" cy="3" rx="2" ry="3"/></svg></div>
          </body></html>""", encoding="utf-8")
        output = root / "out.pagx"
        subprocess.run([binary, html, output], check=True)
        data = output.read_bytes()
        doc = ET.fromstring(data)
        assert {e.get("id") for e in doc.iter("Layer") if e.get("name") == "同名"} == {"title", "vector"}
        assert doc.find(".//Text").get("text") == "A & B"
        assert doc.find(".//GlyphRun") is not None
        assert doc.find(".//Path") is not None and doc.find(".//svg") is None
        assert doc.find(".//Image").get("source").startswith("data:image/png;base64,")
        copies = [doc.find(f".//Layer[@id='{key}']").get("composition") for key in ("first", "second")]
        assert copies[0] and copies[0] == copies[1] and len(list(doc.iter("Ellipse"))) == 1

        # Re-exporting to the same destination replaces the complete document. When the
        # requested face is missing, the text remains editable with embedded fallback glyphs.
        missing_font = "PAGXMissingFontF43DE5A0"
        fallback = root / "fallback.html"
        fallback.write_text('<html><body style="width:48px;height:18px">'
                            f'<p id="fallback" style="font-family:{missing_font};font-size:14px">'
                            'Missing font</p></body></html>', encoding="utf-8")
        before = set(root.iterdir())
        replaced = subprocess.run([binary, fallback, output], check=True, capture_output=True, text=True)
        assert f"Font unavailable: {missing_font}" in replaced.stderr
        assert set(root.iterdir()) == before
        data = output.read_bytes()
        doc = ET.fromstring(data)
        assert doc.find(".//Layer[@id='title']") is None
        text = doc.find(".//Layer[@id='fallback']/Text")
        assert text.get("fontFamily") == missing_font and text.get("text") == "Missing font"
        run = text.find("GlyphRun")
        assert run.get("glyphs") and run.get("font").startswith("@")
        assert doc.find(f".//Font[@id='{run.get('font')[1:]}']/Glyph") is not None

        def expect_failure(source, destination, error):
            before = set(root.iterdir())
            result = subprocess.run([binary, source, destination], capture_output=True, text=True)
            assert result.returncode == 1, result.stderr
            assert result.stderr.strip()
            if error:
                assert error in result.stderr, result.stderr
            assert output.read_bytes() == data, "Failed export replaced the previous document"
            assert before == set(root.iterdir()), "Failed export left a temporary file"

        expect_failure(root / "missing.html", output, "Invalid subHTML document")
        expect_failure(html, root / "missing" / "out.pagx", "Could not create a temporary output file")

        # Replacing an existing directory fails after the temporary document has been written.
        occupied = root / "occupied"
        occupied.mkdir()
        expect_failure(html, occupied, None)
        assert occupied.is_dir()

        image.unlink()
        expect_failure(html, output, "Missing image")
        image.write_bytes(b"invalid PNG")
        expect_failure(html, output, "Invalid PNG")

        html.write_text('<html><body style="width:8px;height:8px"><img '
                        'src="data:image/svg+xml,%3Cinvalid" style="width:8px;height:8px"/>'
                        '</body></html>', encoding="utf-8")
        expect_failure(html, output, "Could not expand vector")

        for reference, error in [("layer.png", "Unexpected image reference"),
                                 ("assets/layer.jpg", "Unexpected image reference"),
                                 ("assets/vector.svg", "Expected an inline vector")]:
            html.write_text(f'<html><body style="width:8px;height:8px"><img src="{reference}" '
                            'style="width:8px;height:8px"/></body></html>', encoding="utf-8")
            expect_failure(html, output, error)


if __name__ == "__main__":
    check(str(pathlib.Path(sys.argv[1]).resolve()))

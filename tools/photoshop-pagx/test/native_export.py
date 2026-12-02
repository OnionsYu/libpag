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
        image.unlink()
        assert subprocess.run([binary, html, output], capture_output=True).returncode != 0
        assert output.read_bytes() == data


if __name__ == "__main__":
    check(str(pathlib.Path(sys.argv[1]).resolve()))

"""Create a separate development plugin that tests the two real export paths inside Photoshop."""
import argparse
import json
from pathlib import Path
import shutil

parser = argparse.ArgumentParser()
parser.add_argument("fixture", type=Path, help="Adobe all-layer-types.psd")
parser.add_argument("destination", type=Path, help="An empty test-only directory")
args = parser.parse_args()
root = Path(__file__).resolve().parents[1]
target = args.destination
if target.exists() and any(target.iterdir()):
    parser.error("Choose an empty destination")
shutil.copytree(root / "dist", target, dirs_exist_ok=True,
                ignore=shutil.ignore_patterns(".uxprc", ".DS_Store"))
shutil.copy2(args.fixture, target / "test-fixture.psd")
shutil.copy2(root / "test/host.js", target / "test-runner.js")
shutil.copy2(root / "test/fixtures/reference.js", target / "reference.js")
manifest = json.loads((target / "manifest.json").read_text())
manifest.update(id="org.libpag.photoshop.exporttest", name="PAGX Export Integration Test",
                main="test-runner.js", entrypoints=[dict(type="command", id="check", label="Verify PAGX export")])
manifest["host"]["data"]["loadEvent"] = "startup"
(target / "manifest.json").write_text(json.dumps(manifest))
print(target / "manifest.json")

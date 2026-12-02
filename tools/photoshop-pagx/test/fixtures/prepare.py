"""Stage a development plugin to replay the PSD corpus, or to regenerate it in Photoshop."""
import argparse
import json
from pathlib import Path
import shutil


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("destination", type=Path, help="Empty directory for the test plugin")
    parser.add_argument("--generate", action="store_true", help="Create new PSDs before replay")
    parser.add_argument("--case", dest="cases", action="append", help="Select a fixture by stem")
    parser.add_argument("--roundtrip", action="store_true", help="Also export standalone subHTML")
    parser.add_argument("--reference-scale", type=int, choices=(1, 4), default=1,
                        help="Capture another reference from a resized layered Photoshop copy")
    args = parser.parse_args()
    here = Path(__file__).resolve().parent
    target = args.destination.resolve()
    if target.exists() and any(target.iterdir()):
        parser.error("Choose an empty destination")
    if not (here.parent.parent / "dist" / "manifest.json").is_file():
        parser.error("Build tools/photoshop-pagx first")
    if not args.generate and not (here / "psd").is_dir():
        parser.error("Missing PSD corpus")
    shutil.copytree(here.parent.parent / "dist", target, dirs_exist_ok=True,
                    ignore=shutil.ignore_patterns(".uxprc", ".DS_Store"))
    for script in ("recipes.js", "run.js", "reference.js"):
        shutil.copyfile(here / script, target / script)
    if not args.generate:
        shutil.copytree(here / "psd", target / "psd", ignore=shutil.ignore_patterns(".DS_Store"))
    (target / "options.json").write_text(json.dumps({"generate": args.generate, "cases": args.cases,
                                                    "roundtrip": args.roundtrip, "scale": args.reference_scale}))
    manifest = target / "manifest.json"
    data = json.loads(manifest.read_text())
    data.update(id="org.libpag.photoshop.fixturecorpus", name="PAGX PSD fixtures", main="run.js",
                entrypoints=[dict(type="command", id="run", label="Run PSD fixtures")])
    data["host"]["data"]["loadEvent"] = "startup"
    manifest.write_text(json.dumps(data))
    print(manifest)


if __name__ == "__main__":
    main()

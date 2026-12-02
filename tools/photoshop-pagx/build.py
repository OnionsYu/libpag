"""Build the native addon and stage the complete UXP plugin for Adobe Developer Tools."""
import argparse
import os
import pathlib
import platform
import shutil
import subprocess

HERE = pathlib.Path(__file__).resolve().parent
ROOT = HERE.parents[1]


def run(*command, cwd=HERE):
    subprocess.run([str(arg) for arg in command], cwd=cwd, check=True)


def build():
    parser = argparse.ArgumentParser()
    parser.add_argument("--sdk", default=os.environ.get("PHOTOSHOP_UXP_SDK"), required="PHOTOSHOP_UXP_SDK" not in os.environ)
    parser.add_argument("--build-dir", type=pathlib.Path, default=HERE / "build")
    args = parser.parse_args()
    sdk = pathlib.Path(args.sdk).resolve()
    directory = args.build_dir.resolve()
    system = platform.system()
    arch = {"arm64": "arm64", "x86_64": "x64", "amd64": "x64"}.get(platform.machine().lower())
    if system not in ("Darwin", "Windows") or not arch or (system == "Windows" and arch != "x64"):
        parser.error("Build on the Photoshop target platform (macOS arm64/x64 or Windows x64)")
    run("cmake", "-S", ROOT, "-B", directory, "-G", "Ninja", "-DCMAKE_BUILD_TYPE=Release",
        "-DPAG_BUILD_PHOTOSHOP_PLUGIN=ON", "-DPAG_BUILD_VIDEO_EXPORTER=OFF", f"-DPHOTOSHOP_UXP_SDK={sdk}")
    run("cmake", "--build", directory, "--target", "photoshop-pagx-addon", "photoshop-pagx-check")
    run("npm.cmd" if system == "Windows" else "npm", "run", "build")
    dist = HERE / "dist"
    vendor = dist / "vendor"
    vendor.mkdir(exist_ok=True)
    psd = HERE / "node_modules" / "ag-psd"
    run("npm.cmd" if system == "Windows" else "npm", "run", "build:vendor")
    shutil.copy2(psd / "LICENSE", vendor / "ag-psd-LICENSE")
    pdf = HERE / "node_modules" / "pdf-lib"
    shutil.copy2(pdf / "dist" / "pdf-lib.min.js", vendor / "pdf-lib.js")
    shutil.copy2(pdf / "LICENSE.md", vendor / "pdf-lib-LICENSE")
    for package, name, label in [
        ("base64-js", "LICENSE", "base64-js"), ("pako", "LICENSE", "pako"),
        ("pdf-lib/node_modules/pako", "LICENSE", "pako-1"),
        ("@pdf-lib/standard-fonts", "LICENSE.md", "standard-fonts"),
        ("@pdf-lib/upng", "LICENSE", "upng"), ("tslib", "LICENSE.txt", "tslib"),
        ("tslib", "CopyrightNotice.txt", "tslib-copyright"),
    ]:
        shutil.copy2(HERE / "node_modules" / package / name, vendor / (label + "-LICENSE"))
    for file in ("manifest.json", "index.html", "main.js"):
        shutil.copy2(HERE / file, dist / file)
    shutil.copytree(HERE / "icons", dist / "icons", dirs_exist_ok=True)
    dest = dist / ("mac" if system == "Darwin" else "win") / arch / "pagx-export.uxpaddon"
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(directory / "tools/photoshop-pagx/native" / dest.name, dest)
    if system == "Darwin":
        run("codesign", "--force", "--sign", os.environ.get("PAGX_CODESIGN_IDENTITY", "-"), dest)
    print(dist / "manifest.json")


if __name__ == "__main__":
    build()

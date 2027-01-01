"""Bundle notices for the embedded runtime and the packaged libraries."""
from importlib.metadata import distribution
from pathlib import Path
import sys
import sysconfig

out = Path(sys.argv[1]) / "Licenses"
out.mkdir()
project_license = Path(__file__).resolve().parents[1] / "LICENSE"
(out / "FullRes-PDF-MIT.txt").write_bytes(project_license.read_bytes())
for package in ("pillow", "pypdf", "pyinstaller"):
    dist = distribution(package)
    matches = [f for f in dist.files if f.name.lower() in ("license", "license.txt", "copying", "copying.txt")]
    if not matches:
        raise RuntimeError("Missing licence for " + package)
    for i, item in enumerate(matches):
        (out / f"{package}-{i}.txt").write_bytes(item.locate().read_bytes())
locations = (Path(sysconfig.get_path("stdlib")), Path(sys.base_prefix), Path(sys.base_prefix) / "Resources")
for root in locations:
    file = root / "LICENSE.txt"
    if file.is_file():
        (out / "Python.txt").write_bytes(file.read_bytes())
        break
else:
    # Framework layouts can carry the PSF text in the interpreter's license object.
    import builtins
    license_text = getattr(builtins.license, "_Printer__data", "")
    if len(license_text) < 500:
        raise RuntimeError("Python licence not found in this runtime")
    (out / "Python.txt").write_text(license_text, encoding="utf-8")

"""Bundle notices for the embedded runtime and the packaged libraries."""
from importlib.metadata import distribution
from pathlib import Path
import sys
import sysconfig

out = Path(sys.argv[1]) / "Licenses"
out.mkdir()
for package in ("pillow", "pypdf", "pyinstaller"):
    dist = distribution(package)
    matches = [f for f in dist.files if f.name.lower() in ("license", "license.txt", "copying")]
    if not matches:
        raise RuntimeError("Missing licence for " + package)
    for i, item in enumerate(matches):
        (out / f"{package}-{i}.txt").write_bytes(item.locate().read_bytes())
license_file = Path(sysconfig.get_path("stdlib")) / "LICENSE.txt"
(out / "Python.txt").write_bytes(license_file.read_bytes())

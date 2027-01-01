"""Check the Windows package inputs before releasing an unsigned build for review."""
import hashlib
from pathlib import Path
import re
import xml.etree.ElementTree as ET

root = Path(__file__).resolve().parents[1]
product = ET.parse(root / "Setup.wxs").find(".//{*}Product")
name, version = product.attrib["Name"], product.attrib["Version"]
assert name == "FullRes PDF Plugin for Word"
for src in ["FullRes.cs", "Remove.cs"]:
    text = (root / src).read_text(encoding="utf-8")
    for key, value in [("Product", name), ("InformationalVersion", version),
                       ("FileVersion", version + ".0")]:
        assert f'[assembly: Assembly{key}("{value}")]' in text, (src, key)
assert (root / "Readme.txt").read_text(encoding="utf-8").startswith(f"{name} {version}\n")
paths = {Path(node.attrib["Source"]) for node in product.findall(".//{*}File")}
top = {p.name for p in paths if len(p.parts) == 1}
assert top == {"LICENSE", "Readme.txt", "FullResWord.dll", "FullResUninstall.exe", "engine.py"}
assert all((root / p).is_file() and root in (root / p).resolve().parents for p in paths)
assert all(p.parent == Path(".") or p.parts[0] == "runtime" for p in paths)
assert not any(p.name.lower() in ("office.dll", "extensibility.dll") for p in paths)
assert Path("runtime/LICENSE.txt") in paths
for package in ("pillow", "pypdf"):
    assert any(re.match(rf"runtime/{package}-.+\.dist-info/licenses/", p.as_posix()) for p in paths)
assert (root / "LICENSE").read_text(encoding="utf-8").startswith("MIT License")
msi = root / "FullResPDF-Plugin-for-Word-x64.msi"
assert msi.stat().st_size > 0
print(name, version, len(paths), "files")
print("MSI SHA-256", hashlib.sha256(msi.read_bytes()).hexdigest())

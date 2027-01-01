"""Use the packaged worker, a real Quartz PDF, a link and synthetic RGB pixels."""
from pathlib import Path
import io
import subprocess
import sys
import tempfile
import zipfile

from PIL import Image
from pypdf import PdfReader

with tempfile.TemporaryDirectory(prefix="FullRes QA ") as temp:
    root = Path(temp)
    ramp = Image.linear_gradient("L").resize((640, 480))
    image = Image.merge("RGB", (ramp, ramp.transpose(Image.Transpose.FLIP_TOP_BOTTOM), ramp))
    image.resize((240, 180)).save(root / "small.png")
    buf = io.BytesIO()
    image.save(buf, "PNG")
    with zipfile.ZipFile(root / "Test 图.docx", "w") as doc:
        doc.writestr("word/media/figure.png", buf.getvalue())
    subprocess.run([sys.argv[1], temp, sys.argv[2]], check=True, timeout=120)
    profiles = []
    for file in ("Word export.pdf", "Test 图_FullRes_2.pdf"):
        page = PdfReader(root / file).pages[0]
        stream = next(iter(page["/Resources"]["/XObject"].values())).get_object()
        print("Quartz:", file, stream.get("/ColorSpace"), stream.get("/Filter"),
              stream.get("/Width"), stream.get("/Height"), stream.get("/DecodeParms"), flush=True)
        space = stream["/ColorSpace"]
        profiles.append(space[1].get_object().get_data() if isinstance(space, list) else space)
        assert page["/Annots"][0].get_object()["/A"]["/URI"] == "https://example.org/"
    assert (stream["/Width"], stream["/Height"]) == image.size
    assert stream.get_data() == image.tobytes()
    assert profiles[0] == profiles[1]
    print("Quartz RGB pixels, colour space and URL verified after restoration")

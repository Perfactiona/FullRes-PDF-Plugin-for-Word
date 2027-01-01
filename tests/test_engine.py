"""Exercise export and localisation using temporary data, without starting Word."""
import base64
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

from PIL import Image, ImageCms
from pypdf.generic import ArrayObject, DecodedStreamObject, NameObject, NumberObject
from pypdf import PdfReader, PdfWriter

ENGINE = Path(__file__).resolve().parents[1] / "engine.py"


def png(image):
    with io.BytesIO() as stream:
        image.save(stream, "PNG")
        return stream.getvalue()


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.folder = Path(self.directory.name)
        self.pdf = self.folder / "word.pdf"
        self.output = self.folder / "output.pdf"
        ramp = Image.linear_gradient("L").resize((640, 480))
        self.image = Image.merge("RGB", (ramp, ramp.transpose(Image.Transpose.FLIP_TOP_BOTTOM), ramp))
        self.image.resize((240, 180)).save(self.pdf, "PDF", quality=95)

    def run_export(self, lang=None, success=True):
        env = os.environ.copy()
        env.pop("FULLRES_LANG", None)
        if lang is not None:
            env["FULLRES_LANG"] = lang
        proc = subprocess.run(
            [sys.executable, "-I", "-B", "-X", "utf8", str(ENGINE)],
            cwd=self.folder, env=env, encoding="utf-8", capture_output=True, timeout=30,
        )
        info = json.loads((self.folder / "result.json").read_text(encoding="utf8"))
        self.assertEqual(proc.returncode, 0 if success else 1, proc.stderr or info)
        if success:
            self.assertEqual(info["Error"], "")
            self.assertEqual(info["Bytes"], self.output.stat().st_size)
        else:
            self.assertFalse(self.output.exists())
        return proc.stdout, info["Error"]

    def snapshot(self, *images):
        with zipfile.ZipFile(self.folder / "snapshot.docx", "w") as doc:
            for i, image in enumerate(images):
                doc.writestr(f"word/media/figure{i}.png", png(image))

    def check_image(self):
        reader = PdfReader(io.BytesIO(self.output.read_bytes()))
        self.assertEqual(len(reader.pages), 1)
        objects = reader.pages[0]["/Resources"]["/XObject"]
        restored = next(iter(objects.values())).get_object()
        self.assertEqual((restored["/Width"], restored["/Height"]), self.image.size)
        self.assertEqual(restored.get_data(), self.image.tobytes())

    def test_docx_english_by_default(self):
        self.snapshot(self.image)
        progress, _ = self.run_export()
        self.assertIn("Creating PDF", progress)
        self.check_image()

    def test_flat_opc_chinese(self):
        blob = base64.b64encode(png(self.image)).decode("ascii")
        (self.folder / "active.xml").write_text(
            '<p:package xmlns:p="http://schemas.microsoft.com/office/2006/xmlPackage">'
            '<p:part p:name="/word/media/image.png">'
            f'<p:binaryData>{blob}</p:binaryData></p:part></p:package>', encoding="utf8",
        )
        progress, _ = self.run_export("zh-CN")
        self.assertIn("正在生成 PDF", progress)
        self.check_image()

    def test_transparent_image_is_left_alone(self):
        transparent = self.image.convert("RGBA")
        transparent.putalpha(100)
        self.snapshot(transparent)
        self.run_export("en")
        self.assertEqual(self.output.read_bytes(), self.pdf.read_bytes())

    def test_ambiguous_match_is_left_alone(self):
        second = self.image.copy()
        second.putpixel((63, 85), (0, 0, 0))
        self.snapshot(self.image, second)
        self.run_export()
        self.assertEqual(self.output.read_bytes(), self.pdf.read_bytes())

    def icc_pdf(self, channels=3):
        profile = ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()
        writer = PdfWriter(clone_from=PdfReader(io.BytesIO(self.pdf.read_bytes())))
        stream = next(iter(writer.pages[0]["/Resources"]["/XObject"].values())).get_object()
        icc = DecodedStreamObject()
        icc.set_data(profile)
        icc[NameObject("/N")] = NumberObject(channels)
        space = ArrayObject([NameObject("/ICCBased"), writer._add_object(icc)])
        stream[NameObject("/ColorSpace")] = writer._add_object(space)
        with self.pdf.open("wb") as fp:
            writer.write(fp)
        return profile

    def test_quartz_indirect_rgb_profile(self):
        profile = self.icc_pdf()
        tagged = self.image.copy()
        tagged.info["icc_profile"] = profile
        self.snapshot(tagged)
        self.run_export()
        self.check_image()
        page = PdfReader(io.BytesIO(self.output.read_bytes())).pages[0]
        image = next(iter(page["/Resources"]["/XObject"].values())).get_object()
        self.assertEqual(image["/ColorSpace"][1].get_object().get_data(), profile)

    def test_inconsistent_profile_is_skipped(self):
        self.icc_pdf(channels=4)
        self.snapshot(self.image)
        self.run_export()
        self.assertEqual(self.output.read_bytes(), self.pdf.read_bytes())

    def test_protected_pdf_messages(self):
        writer = PdfWriter()
        writer.add_blank_page(width=200, height=200)
        writer.encrypt("synthetic-test")
        with self.pdf.open("wb") as out:
            writer.write(out)
        for language, expected in [(None, "protected PDFs"), ("zh-CN", "受保护的 PDF")]:
            with self.subTest(language=language):
                _, message = self.run_export(language, success=False)
                self.assertIn(expected, message)


if __name__ == "__main__":
    unittest.main(verbosity=2)

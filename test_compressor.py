import io
from pathlib import Path
import random
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

from PIL import Image
from word_image_compressor import Picture, inspect_document, make_backup, compress_picture, commit_document, conversion_parts


class CompressorTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.root = Path(self.directory.name)
        self.source = self.root / "example.docx"
        image = Image.frombytes("RGB", (800, 600), random.Random(42).randbytes(800 * 600 * 3))
        jpg = io.BytesIO()
        image.save(jpg, "JPEG", quality=98)
        png = io.BytesIO()
        Image.new("RGBA", (64, 48), (10, 20, 30, 97)).save(png, "PNG", compress_level=0)
        with ZipFile(self.source, "w", compression=ZIP_DEFLATED) as archive:
            archive.comment = b"test comment"
            for name, data in {"[Content_Types].xml": b"<Types/>", "word/document.xml": b"<document>Text unchanged</document>",
                               "word/media/image1.jpg": jpg.getvalue(), "word/media/image2.png": png.getvalue(),
                               "word/media/vector.svg": b"<svg/>", "word/_rels/document.xml.rels": b"<Relationships/>",
                               "docProps/custom.xml": b"<custom/>"}.items():
                archive.writestr(name, data)
        self.original = self.source.read_bytes()
        self.backup = make_backup(self.source)
        self.pictures = inspect_document(self.backup)

    def tearDown(self):
        self.directory.cleanup()

    def test_backup_and_jpeg(self):
        self.assertEqual(self.original, self.backup.read_bytes())
        self.assertNotEqual(self.backup, make_backup(self.source))
        p = self.pictures[0]
        data = compress_picture(p, 50, 400)
        with Image.open(io.BytesIO(data)) as image:
            self.assertEqual(image.format, "JPEG")
            self.assertEqual(image.size, (400, 300))
        self.assertLess(len(data), len(p.original))
        self.assertEqual(data, compress_picture(p, 50, 400))

    def test_png_transparency_and_pixels(self):
        p = self.pictures[1]
        data = compress_picture(p, 50)
        with Image.open(io.BytesIO(data)) as result, Image.open(io.BytesIO(p.original)) as original:
            self.assertEqual(result.format, "PNG")
            self.assertEqual(result.size, original.size)
            self.assertEqual(result.convert("RGBA").tobytes(), original.convert("RGBA").tobytes())

    def test_only_approved_parts_change(self):
        for p in self.pictures:
            p.result = compress_picture(p, 50)
        self.pictures[0].approved = True
        output = self.root / "result.docx"
        self.assertEqual(commit_document(self.backup, output, self.pictures, self.source), 1)
        with ZipFile(self.backup) as before, ZipFile(output) as after:
            self.assertEqual(before.namelist(), after.namelist())
            self.assertEqual(before.comment, after.comment)
            for name in before.namelist():
                if name == self.pictures[0].name:
                    self.assertEqual(after.read(name), self.pictures[0].result)
                else:
                    self.assertEqual(before.read(name), after.read(name))
        self.assertEqual(self.original, self.source.read_bytes())
        self.assertEqual(self.original, self.backup.read_bytes())

    def test_prevents_overwrites_and_empty_commit(self):
        with self.assertRaises(ValueError):
            commit_document(self.backup, self.root / "empty.docx", self.pictures, self.source)
        p = self.pictures[0]
        p.result, p.approved = compress_picture(p, 50), True
        for path in (self.source, self.backup):
            with self.assertRaises(ValueError):
                commit_document(self.backup, path, self.pictures, self.source)
        self.assertEqual(self.original, self.source.read_bytes())
        self.assertEqual(self.original, self.backup.read_bytes())

    def test_signatures_rejected(self):
        with ZipFile(self.source, "a") as archive:
            archive.writestr("_xmlsignatures/sig1.xml", b"signature")
        with self.assertRaises(ValueError):
            inspect_document(self.source)

    def test_png_levels_are_lossless(self):
        p = self.pictures[1]
        sizes = []
        with Image.open(io.BytesIO(p.original)) as source:
            expected = source.convert("RGBA").tobytes()
        for level in (0, 3, 6, 9):
            data = compress_picture(p, 75, png_level=level)
            sizes.append(len(data))
            with Image.open(io.BytesIO(data)) as result:
                self.assertEqual(result.format, "PNG")
                self.assertEqual(result.convert("RGBA").tobytes(), expected)
        self.assertLess(sizes[-1], sizes[0])

    def test_png_palette_preserves_alpha_capability_and_text(self):
        from PIL.PngImagePlugin import PngInfo
        image = Image.new("RGBA", (128, 64))
        image.putdata([(x * 2, y * 4, (x+y) % 256, 0 if x < 32 else 255) for y in range(64) for x in range(128)])
        metadata = PngInfo()
        metadata.add_text("Description", "Alpha test")
        stream = io.BytesIO()
        image.save(stream, "PNG", pnginfo=metadata)
        p = Picture("word/media/palette.png", stream.getvalue(), "PNG", 128, 64)
        for colors in (64, 128, 256):
            data = compress_picture(p, 75, png_colors=colors)
            with Image.open(io.BytesIO(data)) as result:
                self.assertEqual(result.format, "PNG")
                self.assertEqual(result.mode, "P")
                self.assertLessEqual(len(result.getcolors()), colors)
                self.assertEqual(result.info["Description"], "Alpha test")
                alpha = result.convert("RGBA").getchannel("A")
                self.assertEqual(alpha.getextrema(), (0, 255))

    def test_palette_source_transparency_is_not_old_index(self):
        image = Image.new("P", (40, 40), 0)
        image.putpalette([255, 0, 0, 0, 0, 255] + [0] * (768 - 6))
        image.paste(1, (20, 0, 40, 40))
        stream = io.BytesIO()
        image.save(stream, "PNG", transparency=0)
        p = Picture("word/media/palette.png", stream.getvalue(), "PNG", 40, 40)
        data = compress_picture(p, 75, png_colors=64)
        with Image.open(io.BytesIO(data)) as result:
            rgba = result.convert("RGBA")
            self.assertEqual(rgba.getpixel((0, 0))[3], 0)
            self.assertEqual(rgba.getpixel((39, 0))[3], 255)

    def test_jpeg_quality_range_and_parameter_validation(self):
        p = self.pictures[0]
        low = compress_picture(p, 1)
        high = compress_picture(p, 95)
        self.assertLess(len(low), len(high))
        for kwargs in ({"quality": 0}, {"quality": 96}, {"quality": 75, "png_level": 10}, {"quality": 75, "png_colors": 17}):
            with self.assertRaises(ValueError):
                compress_picture(p, **kwargs)

    def test_log_callbacks(self):
        logs = []
        pictures = inspect_document(self.backup, logs.append)
        self.assertTrue(any("vector.svg" in message for message in logs))
        self.assertTrue(any("Найдено" in message for message in logs))
        pictures[0].result = compress_picture(pictures[0], 75)
        pictures[0].approved = True
        commit_document(self.backup, self.root / "logged.docx", pictures, self.source, logs.append)
        self.assertTrue(any("Заменено одобренное" in message for message in logs))
        self.assertTrue(any("Без изменений: word/document.xml" in message for message in logs))
        self.assertTrue(any("DOCX проверен и сохранён" in message for message in logs))

    def test_conversion_background_and_format(self):
        for mode in ("RGBA", "P"):
            image = Image.new("RGBA", (64, 48), (255, 0, 0, 0))
            if mode == "P":
                image = image.quantize(method=Image.Quantize.FASTOCTREE)
            stream = io.BytesIO()
            image.save(stream, "PNG")
            p = Picture("word/media/transparent.png", stream.getvalue(), "PNG", 64, 48)
            data = compress_picture(p, 95, png_to_jpeg=True, background="#204060")
            with Image.open(io.BytesIO(data)) as result:
                self.assertEqual(result.format, "JPEG")
                self.assertEqual(result.size, (64, 48))
                self.assertEqual(result.mode, "RGB")
                pixel = result.getpixel((32, 24))
                self.assertTrue(all(abs(a-b) <= 3 for a, b in zip(pixel, (32, 64, 96))))
        # Existing JPEG is processed normally when the experimental switch is on.
        jpeg = self.pictures[0]
        self.assertEqual(compress_picture(jpeg, 75), compress_picture(jpeg, 75, png_to_jpeg=True))

    def conversion_fixture(self, has_relationships=True):
        rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        types_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
        image_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
        with ZipFile(self.backup) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        parts["[Content_Types].xml"] = f'<Types xmlns="{types_ns}"><Default Extension="png" ContentType="image/png"/><Override PartName="/word/media/image2.png" ContentType="image/png"/></Types>'.encode()
        parts["word/_rels/document.xml.rels"] = f'<Relationships xmlns="{rel_ns}"><Relationship Id="other" Type="{image_type}" Target="media/image1.jpg"/><Relationship Id="external" Type="{image_type}" Target="media/image2.png" TargetMode="External"/>' .encode() + (f'<Relationship Id="picture" Type="{image_type}" Target="media/image2.png"/>'.encode() if has_relationships else b'') + b'</Relationships>'
        if has_relationships:
            parts["word/_rels/header1.xml.rels"] = f'<Relationships xmlns="{rel_ns}"><Relationship Id="headerPicture" Type="{image_type}" Target="/word/media/image2.png"/></Relationships>'.encode()
            parts["word/charts/_rels/chart1.xml.rels"] = f'<Relationships xmlns="{rel_ns}"><Relationship Id="chartPicture" Type="{image_type}" Target="../media/image2.png"/></Relationships>'.encode()
        parts["word/media/image2_converted.jpg"] = self.pictures[0].original
        parts["word/media/unapproved.png"] = self.pictures[1].original
        parts["customXml/item1.xml"] = b'<note>image2.png stays unchanged in text</note>'
        path = self.root / "conversion_input.docx"
        with ZipFile(path, "w", ZIP_DEFLATED) as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        return path, parts

    def test_conversion_updates_all_relationships_without_global_replace(self):
        input_path, parts = self.conversion_fixture()
        original_bytes = input_path.read_bytes()
        p = self.pictures[1]
        p.result = compress_picture(p, 75, png_to_jpeg=True)
        p.approved = True
        output = self.root / "converted.docx"
        logs = []
        commit_document(input_path, output, [p], self.source, logs.append)
        new_name = "word/media/image2_converted_2.jpg"
        with ZipFile(output) as result:
            self.assertNotIn(p.name, result.namelist())
            self.assertEqual(result.read(new_name), p.result)
            modified = {"[Content_Types].xml", "word/_rels/document.xml.rels", "word/_rels/header1.xml.rels", "word/charts/_rels/chart1.xml.rels", p.name}
            for name, data in parts.items():
                if name not in modified:
                    self.assertEqual(result.read(name), data)
            relations = {r.get("Id"): r for r in ET.fromstring(result.read("word/_rels/document.xml.rels"))}
            self.assertEqual(relations["picture"].get("Target"), "media/image2_converted_2.jpg")
            self.assertEqual(relations["other"].get("Target"), "media/image1.jpg")
            self.assertEqual(relations["external"].get("Target"), "media/image2.png")
            header = ET.fromstring(result.read("word/_rels/header1.xml.rels"))[0]
            chart = ET.fromstring(result.read("word/charts/_rels/chart1.xml.rels"))[0]
            self.assertEqual(header.get("Target"), "/" + new_name)
            self.assertEqual(chart.get("Target"), "../media/image2_converted_2.jpg")
            types = ET.fromstring(result.read("[Content_Types].xml"))
            self.assertTrue(any(t.get("PartName") == "/" + new_name and t.get("ContentType") == "image/jpeg" for t in types))
            self.assertFalse(any(t.get("PartName") == "/" + p.name for t in types))
            self.assertTrue(any(t.get("Extension") == "png" for t in types))
        self.assertEqual(input_path.read_bytes(), original_bytes)
        self.assertTrue(any("ссылок: 3" in line for line in logs))

    def test_unapproved_conversion_does_not_change_package_metadata(self):
        input_path, parts = self.conversion_fixture()
        self.pictures[0].result = compress_picture(self.pictures[0], 75)
        self.pictures[0].approved = True
        self.pictures[1].result = compress_picture(self.pictures[1], 75, png_to_jpeg=True)
        output = self.root / "not_approved.docx"
        commit_document(input_path, output, self.pictures, self.source)
        with ZipFile(output) as result:
            for name in ("[Content_Types].xml", "word/_rels/document.xml.rels", "word/media/image2.png"):
                self.assertEqual(result.read(name), parts[name])

    def test_conversion_missing_relationship_refuses_output(self):
        input_path, _ = self.conversion_fixture(has_relationships=False)
        p = self.pictures[1]
        p.result = compress_picture(p, 75, png_to_jpeg=True)
        p.approved = True
        output = self.root / "should_not_exist.docx"
        with self.assertRaisesRegex(ValueError, "Не найдены внутренние связи"):
            commit_document(input_path, output, [p], self.source)
        self.assertFalse(output.exists())

    def test_conversion_uri_escaping_and_root_relationship(self):
        stream = io.BytesIO()
        with ZipFile(stream, "w") as archive:
            archive.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/media/a%20b.png" ContentType="image/png"/></Types>')
            for name, target in (("_rels/.rels", "word/media/a%20b.png"), ("word/_rels/document.xml.rels", "media/a%20b.png")):
                archive.writestr(name, f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="{target}" Type="image"/></Relationships>')
        with ZipFile(stream) as archive:
            patches = conversion_parts(archive, {"word/media/a b.png": "word/media/a b_converted.jpg"}, lambda _: None)
        self.assertEqual(ET.fromstring(patches["_rels/.rels"])[0].get("Target"), "word/media/a%20b_converted.jpg")
        self.assertEqual(ET.fromstring(patches["word/_rels/document.xml.rels"])[0].get("Target"), "media/a%20b_converted.jpg")
        types = ET.fromstring(patches["[Content_Types].xml"])
        self.assertEqual(len(types), 1)
        self.assertEqual(types[0].get("PartName"), "/word/media/a%20b_converted.jpg")


if __name__ == "__main__":
    unittest.main()

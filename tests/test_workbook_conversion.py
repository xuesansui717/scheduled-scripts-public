from __future__ import annotations

from pathlib import Path
import struct
import tempfile
import unittest
from unittest.mock import patch
import zipfile
import zlib

from size_sheet_preview.test_writer import TestWriteLarkCLI, TestWriteError
from size_sheet_preview.workbook_conversion import (
    XLSX_WORKBOOK_CONTENT_TYPE,
    WorkbookConversionError,
    convert_xlsm_to_xlsx,
)
from size_sheet_preview.xlsx_reader import read_xlsx_size_sheet


CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
</Types>
"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

WORKBOOK = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="尺寸表" sheetId="1" r:id="rId1"/></sheets>
</workbook>
"""

WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>
"""

SHEET = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>款号</t></is></c><c r="B1" t="inlineStr"><is><t>XMS2028</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>部位</t></is></c><c r="B2" t="inlineStr"><is><t>S</t></is></c><c r="C2" t="inlineStr"><is><t>M</t></is></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>胸围</t></is></c><c r="B3" t="inlineStr"><is><t>90</t></is></c><c r="C3" t="inlineStr"><is><t>94</t></is></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>裁床要求</t></is></c></row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
  <drawing r:id="rId1"/>
</worksheet>
"""

SHEET_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>
"""

DRAWING = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip/></xdr:blipFill><xdr:spPr/></xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>
"""

DRAWING_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>
"""

VBA = b"fake-vba-project-binary"


def build_xlsm(
    path: Path,
    *,
    extra_parts: dict[str, bytes] | None = None,
    compression: int = zipfile.ZIP_DEFLATED,
) -> None:
    with zipfile.ZipFile(path, "w", compression) as archive:
        archive.writestr("[Content_Types].xml", CONTENT_TYPES)
        archive.writestr("_rels/.rels", ROOT_RELS)
        archive.writestr("xl/workbook.xml", WORKBOOK)
        archive.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS)
        archive.writestr("xl/worksheets/sheet1.xml", SHEET)
        archive.writestr("xl/worksheets/_rels/sheet1.xml.rels", SHEET_RELS)
        archive.writestr("xl/drawings/drawing1.xml", DRAWING)
        archive.writestr("xl/drawings/_rels/drawing1.xml.rels", DRAWING_RELS)
        archive.writestr("xl/media/image1.png", b"\x89PNG\r\n\x1a\nfake-image")
        archive.writestr("xl/vbaProject.bin", VBA)
        archive.writestr("xl/_rels/vbaProject.bin.rels", ROOT_RELS)
        for name, payload in (extra_parts or {}).items():
            archive.writestr(name, payload)


def _mark_first_entry_encrypted(path: Path) -> None:
    data = bytearray(path.read_bytes())
    for signature, flag_offset in (
        (b"PK\x03\x04", 6),
        (b"PK\x01\x02", 8),
    ):
        offset = data.index(signature)
        flags = struct.unpack_from("<H", data, offset + flag_offset)[0]
        struct.pack_into("<H", data, offset + flag_offset, flags | 0x1)
    path.write_bytes(bytes(data))


def _corrupt_stored_entry(path: Path, name: str) -> None:
    data = bytearray(path.read_bytes())
    with zipfile.ZipFile(path) as archive:
        info = archive.getinfo(name)
    offset = info.header_offset
    name_length = struct.unpack_from("<H", data, offset + 26)[0]
    extra_length = struct.unpack_from("<H", data, offset + 28)[0]
    payload_offset = offset + 30 + name_length + extra_length
    data[payload_offset] ^= 0xFF
    path.write_bytes(bytes(data))


class XlsmConversionTests(unittest.TestCase):
    def test_converts_macro_workbook_to_readable_xlsx_without_touching_source(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "XMS2028.xlsm"
            destination = root / "XMS2028.xlsx"
            build_xlsm(source)
            original_bytes = source.read_bytes()

            returned = convert_xlsm_to_xlsx(source, destination)

            self.assertEqual(returned, destination)
            self.assertEqual(source.read_bytes(), original_bytes)
            with zipfile.ZipFile(destination) as converted:
                names = set(converted.namelist())
                self.assertNotIn("xl/vbaProject.bin", names)
                self.assertNotIn("xl/_rels/vbaProject.bin.rels", names)
                self.assertIn("xl/worksheets/sheet1.xml", names)
                self.assertIn("xl/drawings/drawing1.xml", names)
                self.assertIn("xl/media/image1.png", names)
                content_types = converted.read("[Content_Types].xml").decode("utf-8")
                self.assertIn(XLSX_WORKBOOK_CONTENT_TYPE, content_types)
                self.assertNotIn("macroEnabled", content_types)
                self.assertNotIn("vbaProject", content_types)
                self.assertNotIn('Extension="bin"', content_types)
                workbook_rels = converted.read("xl/_rels/workbook.xml.rels").decode("utf-8")
                self.assertNotIn("vbaProject", workbook_rels)
                self.assertIn("worksheets/sheet1.xml", workbook_rels)
                self.assertEqual(
                    converted.read("xl/worksheets/sheet1.xml").decode("utf-8"),
                    SHEET,
                )
                self.assertEqual(
                    converted.read("xl/media/image1.png"),
                    b"\x89PNG\r\n\x1a\nfake-image",
                )
                self.assertEqual(converted.read("xl/drawings/drawing1.xml").decode("utf-8"), DRAWING)

            extracted = read_xlsx_size_sheet(
                destination,
                "XMS2028体操服工艺单.xlsx",
                ("尺寸&工艺", "尺码表", "尺寸表"),
                "裁床要求",
                "3",
            )
            self.assertEqual(extracted.style_no, "XMS2028")
            self.assertEqual(extracted.copy_range, "A1:C3")
            self.assertEqual(extracted.boundary_row, 4)
            self.assertEqual(extracted.rows[0], ["款号", "XMS2028", ""])
            self.assertEqual(extracted.merged_cells_count, 1)
            self.assertEqual(extracted.image_count, 1)

    def test_rejects_non_zip_and_same_path(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            bad = root / "bad.xlsm"
            bad.write_bytes(b"not a zip")
            with self.assertRaises(zipfile.BadZipFile):
                convert_xlsm_to_xlsx(bad, root / "bad.xlsx")
            source = root / "same.xlsm"
            build_xlsm(source)
            with self.assertRaises(WorkbookConversionError):
                convert_xlsm_to_xlsx(source, source)


class XlsmConversionSafetyTests(unittest.TestCase):
    def test_default_bin_content_type_is_downgraded_when_other_bin_parts_remain(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "embedded.xlsm"
            destination = root / "embedded.xlsx"
            embedded = b"ole-embedded-object"
            build_xlsm(source, extra_parts={"xl/embeddings/oleObject1.bin": embedded})

            convert_xlsm_to_xlsx(source, destination)

            with zipfile.ZipFile(destination) as converted:
                self.assertEqual(
                    converted.read("xl/embeddings/oleObject1.bin"), embedded
                )
                content_types = converted.read("[Content_Types].xml").decode("utf-8")
                self.assertIn('Extension="bin"', content_types)
                self.assertIn('ContentType="application/octet-stream"', content_types)
                self.assertNotIn("vbaProject", content_types)

    def test_rejects_encrypted_zip_entries_as_conversion_error(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "encrypted.xlsm"
            build_xlsm(source)
            _mark_first_entry_encrypted(source)
            with self.assertRaisesRegex(WorkbookConversionError, "Encrypted zip part"):
                convert_xlsm_to_xlsx(source, root / "out.xlsx")

    def test_corrupt_zip_entries_are_normalized_to_conversion_error(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "corrupt.xlsm"
            build_xlsm(source, compression=zipfile.ZIP_STORED)
            _corrupt_stored_entry(source, "[Content_Types].xml")
            with self.assertRaisesRegex(
                WorkbookConversionError, "Invalid or unsupported zip part"
            ):
                convert_xlsm_to_xlsx(source, root / "out.xlsx")

    def test_low_level_zip_read_errors_are_normalized_to_conversion_error(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "source.xlsm"
            build_xlsm(source)
            for error in (
                RuntimeError("encrypted or bad stream"),
                NotImplementedError("unsupported compression"),
                zlib.error("decompression failed"),
                EOFError("truncated stream"),
            ):
                with self.subTest(error=type(error).__name__):
                    with patch.object(
                        zipfile.ZipFile,
                        "open",
                        side_effect=error,
                    ):
                        with self.assertRaisesRegex(
                            WorkbookConversionError,
                            "Invalid or unsupported zip part",
                        ):
                            convert_xlsm_to_xlsx(source, root / "out.xlsx")

    def test_rejects_part_exceeding_decompressed_size_limit(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "oversized.xlsm"
            build_xlsm(source, extra_parts={"xl/media/oversized.bin": b"A" * 2048})
            self.assertGreater(2048, 1024)
            with patch(
                "size_sheet_preview.workbook_conversion.MAX_UNCOMPRESSED_PART_BYTES",
                1024,
            ):
                with self.assertRaisesRegex(
                    WorkbookConversionError, "exceeds the decompressed size limit"
                ):
                    convert_xlsm_to_xlsx(source, root / "out.xlsx")


class XlsmImportTests(unittest.TestCase):
    def test_import_downloads_xlsm_uploads_converted_xlsx_and_leaves_original(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            original_bytes = None

            def build_bytes() -> bytes:
                path = root / "template.xlsm"
                build_xlsm(path)
                data = path.read_bytes()
                path.unlink()
                return data

            payload = build_bytes()
            original_bytes = payload
            client = TestWriteLarkCLI()
            seen: list[tuple[tuple[str, ...], list[str], Path | None]] = []

            def fake_execute(prefix, arguments, *, cwd=None):
                seen.append((prefix, list(arguments), cwd))
                if prefix == ("drive", "+download"):
                    output = arguments[arguments.index("--output") + 1]
                    (cwd / output).write_bytes(original_bytes)
                    return {"ok": True}
                if prefix == ("sheets", "+workbook-import"):
                    filename = arguments[arguments.index("--file") + 1]
                    self.assertEqual(filename, "XMS2028体操服工艺单.xlsx")
                    downloaded = cwd / "XMS2028体操服工艺单.xlsm"
                    self.assertTrue(downloaded.is_file())
                    self.assertEqual(downloaded.read_bytes(), original_bytes)
                    converted = cwd / filename
                    self.assertTrue(converted.is_file())
                    extracted = read_xlsx_size_sheet(
                        converted,
                        filename,
                        ("尺寸&工艺", "尺码表", "尺寸表"),
                        "裁床要求",
                        "1",
                    )
                    self.assertEqual(extracted.style_no, "XMS2028")
                    return {"ok": True, "data": {"token": "imported-token"}}
                raise AssertionError(f"unexpected call {prefix}")

            client.execute = fake_execute  # type: ignore[method-assign]
            result = client.import_workbook_file(
                "source-token",
                "老款/XMS2028体操服工艺单.xlsm",
                "folder-token",
                "XMS2028尺寸表20261217",
            )
            self.assertEqual(result["token"], "imported-token")
            self.assertIn("imported-token", client.owned_copy_tokens)
            self.assertEqual([entry[0] for entry in seen], [("drive", "+download"), ("sheets", "+workbook-import")])

    def test_import_bad_xlsm_reports_conversion_failure(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            client = TestWriteLarkCLI()

            def fake_execute(prefix, arguments, *, cwd=None):
                if prefix == ("drive", "+download"):
                    output = arguments[arguments.index("--output") + 1]
                    (cwd / output).write_bytes(b"not a zip")
                    return {"ok": True}
                raise AssertionError("import should not be called")

            client.execute = fake_execute  # type: ignore[method-assign]
            with self.assertRaises(TestWriteError) as caught:
                client.import_workbook_file(
                    "source-token",
                    "broken.xlsm",
                    "folder-token",
                    "目标",
                )
            self.assertIn("Failed to convert macro-enabled workbook", str(caught.exception))


if __name__ == "__main__":
    unittest.main()

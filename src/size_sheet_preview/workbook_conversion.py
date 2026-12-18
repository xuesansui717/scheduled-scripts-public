from __future__ import annotations

from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile
import zlib


CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
RELATIONSHIPS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XLSX_WORKBOOK_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
)


class WorkbookConversionError(ValueError, zipfile.BadZipFile):
    """Raised when an .xlsm workbook cannot be converted into a safe xlsx."""


# A single OOXML part should not be able to expand without bound; this also
# turns a zip bomb into an explicit conversion failure before importing.
MAX_UNCOMPRESSED_PART_BYTES = 64 * 1024 * 1024
_READ_CHUNK_BYTES = 1024 * 1024


def _read_zip_part(archive: zipfile.ZipFile, info: zipfile.ZipInfo) -> bytes:
    name = info.filename
    if info.flag_bits & 0x1:
        raise WorkbookConversionError(f"Encrypted zip part is not supported: {name}")
    if info.file_size > MAX_UNCOMPRESSED_PART_BYTES:
        raise WorkbookConversionError(
            f"Zip part {name} exceeds the decompressed size limit "
            f"({MAX_UNCOMPRESSED_PART_BYTES} bytes)"
        )
    chunks: list[bytes] = []
    total = 0
    try:
        with archive.open(info, "r") as handle:
            while True:
                chunk = handle.read(_READ_CHUNK_BYTES)
                if not chunk:
                    break
                total += len(chunk)
                if total > MAX_UNCOMPRESSED_PART_BYTES:
                    raise WorkbookConversionError(
                        f"Zip part {name} exceeds the decompressed size limit "
                        f"({MAX_UNCOMPRESSED_PART_BYTES} bytes)"
                    )
                chunks.append(chunk)
    except WorkbookConversionError:
        raise
    except (
        RuntimeError,
        NotImplementedError,
        zipfile.BadZipFile,
        zlib.error,
        EOFError,
        OSError,
    ) as exc:
        raise WorkbookConversionError(
            f"Invalid or unsupported zip part {name}: {exc}"
        ) from exc
    return b"".join(chunks)


def _is_vba_part(name: str) -> bool:
    basename = name.replace("\\", "/").rsplit("/", 1)[-1].lower()
    if basename.startswith("vbaproject"):
        return True
    # Some workbooks store binary VBA/signature payloads in vbaProject-like
    # part names under xl/. Keep the check narrow so ordinary media/bin
    # content is preserved.
    lowered = name.replace("\\", "/").lower()
    return "/vbaproject" in lowered or "/vbaprojectsignature" in lowered


def _serialize(root: ET.Element, namespace: str) -> bytes:
    ET.register_namespace("", namespace)
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body


def _rewrite_content_types(raw: bytes, remaining_names: list[str]) -> bytes:
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        raise WorkbookConversionError(f"Invalid [Content_Types].xml: {exc}") from exc
    namespace = root.tag.split("}", 1)[0].lstrip("{") if root.tag.startswith("{") else CONTENT_TYPES_NS
    for element in list(root):
        tag = element.tag.rsplit("}", 1)[-1]
        if tag == "Override":
            part_name = str(element.attrib.get("PartName", ""))
            lower_part = part_name.lower()
            content_type = str(element.attrib.get("ContentType", ""))
            lower_type = content_type.lower()
            if "/xl/workbook.xml" == lower_part and "macroenabled" in lower_type:
                element.set("ContentType", XLSX_WORKBOOK_CONTENT_TYPE)
                continue
            if "vbaproject" in lower_part or "vbaproject" in lower_type:
                root.remove(element)
                continue
        elif tag == "Default":
            extension = str(element.attrib.get("Extension", "")).lower()
            content_type = str(element.attrib.get("ContentType", ""))
            if "vbaproject" in content_type.lower():
                still_has_extension = any(
                    name.replace("\\", "/").lower().endswith(f".{extension}")
                    for name in remaining_names
                )
                if still_has_extension:
                    element.set("ContentType", "application/octet-stream")
                else:
                    root.remove(element)
    return _serialize(root, namespace)


def _rewrite_workbook_rels(raw: bytes) -> bytes:
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        raise WorkbookConversionError(
            f"Invalid xl/_rels/workbook.xml.rels: {exc}"
        ) from exc
    namespace = root.tag.split("}", 1)[0].lstrip("{") if root.tag.startswith("{") else RELATIONSHIPS_NS
    for relationship in list(root):
        tag = relationship.tag.rsplit("}", 1)[-1]
        if tag != "Relationship":
            continue
        relationship_type = str(relationship.attrib.get("Type", "")).lower()
        target = str(relationship.attrib.get("Target", "")).lower()
        if (
            relationship_type.endswith("/vbaproject")
            or relationship_type.endswith("/vbaprojectsignature")
            or "vbaproject" in target
        ):
            root.remove(relationship)
    return _serialize(root, namespace)


def convert_xlsm_to_xlsx(source_path: Path, destination_path: Path) -> Path:
    """Write a macro-free .xlsx copy of an .xlsm workbook.

    Worksheet XML, drawings, media, styles, merged cells and other workbook
    parts are copied unchanged. VBA project parts and their relationships are
    dropped, and ``[Content_Types].xml`` / ``xl/_rels/workbook.xml.rels`` are
    adjusted so the result is a standards-based macro-free workbook. The
    source file is only opened read-only and is never modified.
    """
    source = Path(source_path)
    destination = Path(destination_path)
    if source.resolve() == destination.resolve():
        raise WorkbookConversionError("Source and destination must differ")
    try:
        with zipfile.ZipFile(source, "r") as archive:
            infos = archive.infolist()
            names = [info.filename for info in infos]
            if "[Content_Types].xml" not in names or "xl/workbook.xml" not in names:
                raise WorkbookConversionError(
                    "Workbook is missing [Content_Types].xml or xl/workbook.xml"
                )
            kept: list[tuple[zipfile.ZipInfo, bytes]] = []
            remaining_names: list[str] = []
            for info in infos:
                if _is_vba_part(info.filename):
                    continue
                kept.append((info, _read_zip_part(archive, info)))
                remaining_names.append(info.filename)
    except WorkbookConversionError:
        raise
    except zipfile.BadZipFile as exc:
        raise WorkbookConversionError(
            f"Not a valid xlsm zip archive: {exc}"
        ) from exc
    destination.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(destination, "w") as output:
        for info, raw in kept:
            name = info.filename
            if name == "[Content_Types].xml":
                raw = _rewrite_content_types(raw, remaining_names)
            elif name == "xl/_rels/workbook.xml.rels":
                raw = _rewrite_workbook_rels(raw)
            output.writestr(info, raw)
    return destination

"""Check the macro policy used by native Excel captures."""

from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


_TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
_RELATIONSHIPS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_WORKBOOK_TYPES = {
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    "application/vnd.ms-excel.sheet.macroenabled.main+xml",
}


def require_xlm_free_workbook(path: Path) -> None:
    """Inspect the actual private OOXML copy before handing it to Excel."""
    try:
        if path.suffix.lower() not in {".xlsx", ".xlsm"}:
            raise ValueError("expected an .xlsx or .xlsm workbook")
        with ZipFile(path) as package:
            names = package.namelist()
            if len(set(name.lower() for name in names)) != len(names):
                raise ValueError("duplicate OOXML package entries")
            if any("/macrosheets/" in f"/{name.lower()}" for name in names):
                raise ValueError("Excel 4.0 macro sheets are unsupported")
            types = ET.fromstring(package.read("[Content_Types].xml"))
            if types.tag != _TYPES + "Types":
                raise ValueError("invalid OOXML content types")
            if any("macrosheet" in node.get("ContentType", "").lower() for node in types):
                raise ValueError("Excel 4.0 macro sheets are unsupported")
            workbooks = [node.get("PartName", "").lstrip("/") for node in types
                         if node.tag == _TYPES + "Override"
                         and node.get("ContentType", "").lower() in _WORKBOOK_TYPES]
            if len(workbooks) != 1 or workbooks[0] not in names:
                raise ValueError("missing or ambiguous OOXML workbook part")
            workbook = PurePosixPath(workbooks[0])
            required = {"_rels/.rels", str(workbook.parent / "_rels" / (workbook.name + ".rels"))}
            if not required.issubset(names):
                raise ValueError("missing OOXML workbook relationships")
            for name in names:
                if name.lower().endswith(".rels"):
                    relationships = ET.fromstring(package.read(name))
                    if relationships.tag != _RELATIONSHIPS + "Relationships":
                        raise ValueError("invalid OOXML relationships")
                    if any("macrosheet" in node.get("Type", "").lower() for node in relationships):
                        raise ValueError("Excel 4.0 macro sheets are unsupported")
    except (BadZipFile, ET.ParseError, KeyError, OSError, RuntimeError, ValueError) as exc:
        raise ValueError(f"Cannot verify native Excel workbook macro policy: {exc}") from exc


def has_native_macro_policy(record: object) -> bool:
    """Verify preflight and COM settings rather than infer macro execution."""
    if not isinstance(record, dict):
        return False
    settings = record.get("engine_settings")
    return (isinstance(settings, dict) and settings.get("xlm_preflight") == "clear"
            and type(settings.get("automation_security")) is int and settings["automation_security"] == 3
            and settings.get("events_enabled") is False
            and ("macros_executed" not in record or record["macros_executed"] is False))

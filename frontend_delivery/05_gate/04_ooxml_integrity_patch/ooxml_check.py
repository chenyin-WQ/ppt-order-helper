"""04_ooxml_integrity_patch: Verify PPTX ZIP uniqueness and XML well-formedness."""
import pathlib
import xml.etree.ElementTree as ET
import zipfile


def check_ooxml_integrity(pptx_path: pathlib.Path) -> list[str]:
    issues = []
    if not pptx_path.exists():
        return [f"Missing pptx file: {pptx_path}"]
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = zf.namelist()
            if len(names) != len(set(names)):
                issues.append("Duplicate entry names detected inside PPTX ZIP archive")
            for name in names:
                if name.endswith(".xml") or name.endswith(".rels"):
                    try:
                        ET.fromstring(zf.read(name))
                    except ET.ParseError as exc:
                        issues.append(f"Malformed XML in {name}: {exc}")
    except zipfile.BadZipFile as exc:
        issues.append(f"Corrupted PPTX ZIP archive: {exc}")
    return issues

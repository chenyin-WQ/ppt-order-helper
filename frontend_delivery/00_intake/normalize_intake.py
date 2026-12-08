"""00_intake: Normalize PDF, DOCX, XLSX, TXT, and MD files into clean Markdown."""
import pathlib
import xml.etree.ElementTree as ET
import zipfile


def _read_pdf(path: pathlib.Path) -> str:
    import pymupdf
    doc = pymupdf.open(str(path))
    parts = []
    for i, page in enumerate(doc, start=1):
        txt = page.get_text("text").strip()
        if txt:
            parts.append(f"## Page {i}\n\n{txt}")
    return "\n\n".join(parts)


def _read_docx(path: pathlib.Path) -> str:
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(path, "r") as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    paras = []
    for p in root.findall(".//w:p", ns):
        texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
        line = "".join(texts).strip()
        if line:
            paras.append(line)
    return "\n\n".join(paras)


def _read_xlsx(path: pathlib.Path) -> str:
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    with zipfile.ZipFile(path, "r") as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sroot = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sroot.findall(f".//{{{ns_main}}}si"):
                shared.append("".join(t.text or "" for t in si.findall(f".//{{{ns_main}}}t")))
        sheets = sorted(n for n in zf.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
        out = []
        for idx, sname in enumerate(sheets, start=1):
            root = ET.fromstring(zf.read(sname))
            rows_md = []
            for row in root.findall(f".//{{{ns_main}}}row"):
                vals = []
                for c in row.findall(f"{{{ns_main}}}c"):
                    t = c.get("t")
                    v_el = c.find(f"{{{ns_main}}}v")
                    val = v_el.text if v_el is not None and v_el.text is not None else ""
                    if t == "s" and val.isdigit() and int(val) < len(shared):
                        val = shared[int(val)]
                    vals.append(val.strip())
                if any(vals):
                    rows_md.append("| " + " | ".join(vals) + " |")
            if rows_md:
                out.append(f"## Sheet {idx}\n\n" + "\n".join(rows_md[:50]))
        return "\n\n".join(out)


def normalize_file(src_path: pathlib.Path) -> str:
    ext = src_path.suffix.lower()
    if ext == ".pdf":
        return _read_pdf(src_path)
    if ext == ".docx":
        return _read_docx(src_path)
    if ext == ".xlsx":
        return _read_xlsx(src_path)
    if ext in (".txt", ".md"):
        return src_path.read_text(encoding="utf-8", errors="ignore")
    raise ValueError(f"Unsupported intake format: {ext}")


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Usage: python normalize_intake.py <file_path> [out_md_path]")
        raise SystemExit(0)
    src = pathlib.Path(sys.argv[1])
    md = normalize_file(src)
    if len(sys.argv) >= 3:
        out = pathlib.Path(sys.argv[2])
        out.write_text(f"# {src.stem}\n\n{md}\n", encoding="utf-8")
        print(f"NORMALIZED_OK: {out} ({len(md)} chars)")
    else:
        print(md[:1000])

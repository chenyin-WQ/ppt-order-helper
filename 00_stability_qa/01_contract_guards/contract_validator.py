"""Contract guards: validate extractor schema compliance and profile JSON contracts."""
import json
import pathlib

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
SCHEMA_PATH = ROOT / "frontend_delivery" / "03_extractors" / "schema.json"
PROFILES_DIR = ROOT / "frontend_delivery" / "02_profiles"
STAGING_REPORT = ROOT / "backend_kb_ops" / "01_ingestor" / "staging" / "batch_a113_report.json"


def validate_profiles_contract() -> list[str]:
    errors = []
    required_keys = {
        "profile_id", "display_name", "palette_60_30_10",
        "typography", "text_limits", "layout_and_whitespace",
        "image_quantification", "aesthetics_extended"
    }
    for prof in sorted(PROFILES_DIR.iterdir()):
        if not prof.is_dir():
            continue
        mpath = prof / "metrics.json"
        if not mpath.exists():
            errors.append(f"Missing metrics.json in {prof.name}")
            continue
        data = json.loads(mpath.read_text(encoding="utf-8"))
        missing = required_keys - set(data.keys())
        if missing:
            errors.append(f"{prof.name}/metrics.json missing keys: {sorted(missing)}")
    return errors


def validate_extracted_report_contract() -> list[str]:
    errors = []
    if not STAGING_REPORT.exists():
        return [f"Missing staging report: {STAGING_REPORT}"]
    schema = json.loads(SCHEMA_PATH.read_text(encoding="utf-8"))
    report = json.loads(STAGING_REPORT.read_text(encoding="utf-8"))
    for f_entry in report.get("files", []):
        fn = f_entry.get("filename", "<unknown>")
        for s in f_entry.get("slides", []):
            for req_sec in ("geometry_and_text", "aesthetics_and_color", "image_and_visual"):
                if req_sec not in s:
                    errors.append(f"{fn} slide {s.get('slide_index')}: missing section {req_sec}")
            geo = s.get("geometry_and_text", {})
            for k in schema.get("geometry_and_text_fields", []):
                if k not in geo:
                    errors.append(f"{fn} slide {s.get('slide_index')}: missing geo field {k}")
            aes = s.get("aesthetics_and_color", {})
            for k in ("max_hsv_saturation", "multi_hue_clash", "intra_group_gap_px", "inter_group_gap_px"):
                if k not in aes:
                    errors.append(f"{fn} slide {s.get('slide_index')}: missing aes field {k}")
    return errors


if __name__ == "__main__":
    errs = validate_profiles_contract() + validate_extracted_report_contract()
    if errs:
        for e in errs[:20]:
            print("CONTRACT_FAIL:", e)
        raise SystemExit(1)
    print("CONTRACT_GUARDS_PASS")

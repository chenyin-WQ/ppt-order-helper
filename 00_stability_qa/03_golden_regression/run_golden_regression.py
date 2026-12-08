"""Golden regression runner: verify historical bug cases never regress."""
import json
import pathlib

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
GOLDEN_CFG = pathlib.Path(__file__).resolve().parent / "golden_cases.json"
REPORT_PATH = ROOT / "backend_kb_ops" / "01_ingestor" / "staging" / "batch_a113_report.json"


def run_regression():
    cases = json.loads(GOLDEN_CFG.read_text(encoding="utf-8"))["cases"]
    report = json.loads(REPORT_PATH.read_text(encoding="utf-8"))
    by_name = {f["filename"]: f for f in report["files"]}

    for c in cases:
        fn = c["filename"]
        assert fn in by_name, f"Missing golden file in report: {fn}"
        s = by_name[fn]["summary"]
        assert s["avg_chars_per_slide"] >= c["min_avg_chars_per_slide"], (
            f"{fn} regression: avg_chars={s['avg_chars_per_slide']} < {c['min_avg_chars_per_slide']}"
        )
        assert s["total_tables"] == c["exact_tables"], (
            f"{fn} regression: tables={s['total_tables']} != {c['exact_tables']}"
        )
        assert s["total_charts"] == c["exact_charts"], (
            f"{fn} regression: charts={s['total_charts']} != {c['exact_charts']}"
        )
    print(f"GOLDEN_REGRESSION_PASS ({len(cases)} cases)")


if __name__ == "__main__":
    run_regression()

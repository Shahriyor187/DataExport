#!/usr/bin/env python3
"""Isolated .NET workers; verify full output outside the timed process."""
import argparse
import json
import pathlib
import statistics
import subprocess
import tempfile
import xml.etree.ElementTree as ET

MODES = ["buffered-json", "stream-json", "stream-ndjson", "buffered-xml", "stream-xml", "rollover-json"]

def verify(path, mode, count):
    paths = sorted(path.glob("part-*.json")) if path.is_dir() else [path]
    seen = 0
    def check(row):
        nonlocal seen
        assert int(row["Id"]) == seen
        assert row["Name"] == f"Student {seen}"
        assert int(row["Score"]) == 800 + seen % 800
        assert str(row["Active"]).lower() == str(seen % 2 == 0).lower()
        seen += 1
    for part in paths:
        if mode.endswith("xml"):
            # Iterate and clear entries; no full XML document retained.
            root = None
            for event, element in ET.iterparse(part, events=("start", "end")):
                if root is None:
                    root = element
                    assert root.tag == "data"
                if event == "end" and element.tag == "entry":
                    check({child.tag: child.text for child in element})
                    root.remove(element)
        elif mode == "stream-ndjson":
            with part.open(encoding="utf-8") as f:
                for line in f:
                    check(json.loads(line))
        else:
            with part.open(encoding="utf-8") as f:
                for row in json.load(f):
                    check(row)
    assert seen == count, (mode, seen, count)
    return sum(p.stat().st_size for p in paths), len(paths)

def main():
    p = argparse.ArgumentParser()
    p.add_argument("--dll", required=True, type=pathlib.Path)
    p.add_argument("--rows", type=int, required=True, choices=[1000, 10000, 100000, 1000000])
    p.add_argument("--repeats", type=int, default=3, choices=range(1, 6))
    p.add_argument("--output", required=True, type=pathlib.Path)
    a = p.parse_args()
    modes = MODES if a.rows <= 100000 else [m for m in MODES if not m.startswith("buffered")]
    report = {"rows": a.rows, "repeats": a.repeats, "methodology": "Fresh process per trial, small 100-row warmup; timed safe export includes source creation, staging and publication. Peak RSS is lifetime worker peak. Full output validated after timing, in a separate process. Buffered modes omitted at 1M rows.", "results": {}}
    a.output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="data-phase2-") as tmp:
        for mode in modes:
            samples = []
            for trial in range(a.repeats):
                path = pathlib.Path(tmp) / f"{mode}-{trial}"
                proc = subprocess.run(["dotnet", str(a.dll.resolve()), "--phase2", mode, str(a.rows), str(path)], check=True, capture_output=True, text=True, timeout=600)
                sample = json.loads(proc.stdout.strip())
                size, parts = verify(path, mode, a.rows)
                assert sample["outputBytes"] == size and sample["parts"] == parts
                sample["verified"] = True
                samples.append(sample)
                if path.is_dir():
                    import shutil
                    shutil.rmtree(path)
                else:
                    path.unlink()
            report["results"][mode] = {"samples": samples, "medians": {k: statistics.median(x[k] for x in samples) for k in ("elapsedMs", "rowsPerSecond", "allocatedBytes", "peakWorkingSetBytes", "outputBytes")}}
            a.output.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(report, indent=2))

if __name__ == "__main__":
    main()

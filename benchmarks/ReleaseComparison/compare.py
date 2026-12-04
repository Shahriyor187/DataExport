"""Run paired isolated-process comparisons and keep every measurement."""
import json, statistics, subprocess, sys
from pathlib import Path

baseline, candidate, output = sys.argv[1:4]
report = {}
for mode in ("csv", "tsv", "xlsx"):
    rows = 50_000 if mode == "xlsx" else 100_000
    trials = {"baseline": [], "candidate": []}
    paths = {"baseline": baseline, "candidate": candidate}
    for trial in range(5):
        for variant in (("baseline", "candidate") if trial % 2 == 0 else ("candidate", "baseline")):
            raw = subprocess.check_output(["dotnet", paths[variant], mode, str(rows)], text=True, timeout=180)
            result = json.loads(raw.strip().splitlines()[-1])
            assert result["rows"] == rows and result["mode"] == mode
            trials[variant].append(result)
    assert len({r["sha256"] for group in trials.values() for r in group}) == 1, mode
    metrics = ("milliseconds", "allocatedBytes", "peakWorkingSetBytes")
    medians = {v: {m: statistics.median(r[m] for r in group) for m in metrics} for v, group in trials.items()}
    ratios = {m: medians["candidate"][m]/medians["baseline"][m] for m in metrics}
    report[mode] = {"rows": rows, "trials": trials, "medians": medians, "candidateToBaseline": ratios,
                    "review": [m for m in metrics if ratios[m] > 1.25]}
    print(mode, json.dumps({"medians": medians, "candidateToBaseline": ratios, "review": report[mode]["review"]}), flush=True)
    Path(output).write_text(json.dumps(report, indent=2), encoding="utf-8")

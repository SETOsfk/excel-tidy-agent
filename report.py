"""Print results/*.json as a markdown table."""
import json
from pathlib import Path
print("| run | exact files | mean cell acc | sec/file |\n|---|---|---|---|")
for f in sorted(Path("results").glob("*.json")):
    s = json.loads(f.read_text())["summary"]
    print(f"| {f.stem} | {s['exact']}/{s['files']} | {s['mean_cell_acc']:.3f} | {s['mean_sec']} |")

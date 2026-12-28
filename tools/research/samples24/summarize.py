"""Build aggregate results from private per-process records. No cell data is published."""
import json
from pathlib import Path
from statistics import median
import sys

from .benchmark import EDITS, ENGINES, PINS, REPEATS, kind, original, sources

VERSIONS = {"project": "0.1.0", **PINS}


def collect(out):
    samples = []
    for i, row in enumerate(sources(), 1):
        work = out / str(i)
        name = row["publication"]["title"]
        if (work / name).read_bytes() != original(row).read_bytes():
            raise ValueError("Unexpected input")
        targets = json.loads((work / "targets.json").read_bytes())
        ref = json.loads((work / "base.json").read_bytes()) if targets else {}
        cells = ref.get("cells", {})
        count = sum(kind(cells.get(k)) not in ("invalid", "missing") for k in targets)
        if len(targets) - count != {2: 1, 3: 2}.get(i, 0):
            raise ValueError("Missing reference")
        if i in EDITS:
            edit = json.loads((work / "edit.json").read_bytes())
            if not any(edit["cells"][a] != cells[a] for a in targets):
                raise ValueError("Ineffective edit")
        data = {}
        for engine in ENGINES:
            result = json.loads((work / f"{engine}.stats").read_bytes())
            if "ms" in result and (len(result["ms"]) != REPEATS
                                   or not 0 <= result["correct"] <= result["returned"] <= count):
                raise ValueError("Invalid observations")
            data[engine] = {k: result[k] for k in ("ms", "mib", "correct", "returned", "stable",
                                                  "failure", "rejection", "edit") if k in result}
        sample = dict(name=name, sample_id=row["sample_id"], targets=len(targets), checked=count,
                      reference="Excel" if "case_id" in ref else "generator" if targets else "invalid",
                      engines=data)
        if targets:
            sample["standalone"] = json.loads((work / "standalone.json").read_bytes())
        samples.append(sample)
    return samples


def report(samples):
    lines = ["# 24 份合成样本实测", "",
             "每格依次为通过公式数、首次耗时（ms）、后 5 次中位耗时（ms）、峰值工作集（MiB）。",
             "基准包含打开、建模、计算和读回。错误只列异常类型。星号表示四个工具均全部通过，可进入速度榜。",
             "外链缺少参考值的样本保留在明细中。最后一列为本项目独立 Python 包脱离原表后的验证结果。",
             "", "|文件|核对 / 目标|参考|" + "|".join(ENGINES) + "|独立包|", "|---|---|---|---|---|---|---|---|"]
    for s in samples:
        common = s["targets"] and all(v.get("correct") == s["targets"] for v in s["engines"].values())
        row = [s["name"] + (" ★" if common else ""), f'{s["checked"]} / {s["targets"]}', s["reference"]]
        for v in s["engines"].values():
            if "ms" in v:
                row.append(f'{v["correct"]} · {v["ms"][0]:.3f} · {median(v["ms"][1:]):.3f} · {v["mib"]:.1f}')
            else:
                row.append(v.get("failure") or v.get("rejection") or "未拒绝")
        row.append({True: "通过", False: "未通过", None: "—"}[s.get("standalone")])
        lines.append("|" + "|".join(row) + "|")
    return "\n".join(lines) + "\n"


if __name__ == "__main__":
    out = Path(sys.argv[1])
    samples = collect(out)
    (out / "measurements.json").write_text(json.dumps({"versions": VERSIONS, "samples": samples},
                                                      indent=2, allow_nan=False) + "\n", encoding="utf8")
    (out / "report.md").write_text(report(samples), encoding="utf8")

"""Run the generated CLI and Python package on the same WSL host, including startup."""
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter

root = Path(sys.argv[1])
python = [sys.executable, "-I", "-B", "-S", "-c",
          "import sys,json;sys.path.insert(0,'.');import model;print(json.dumps(model.run_model()['targets']))"]
with TemporaryDirectory() as tmp:
    for source in sorted(root.glob("*/rust")):
        dest = Path(tmp) / source.parent.name
        os.environ["CARGO_TARGET_DIR"] = str(dest / "target")
        rust = shutil.copytree(source, dest / "rust")
        package = shutil.copytree(source.parent / "isolated", dest / "package")
        assert not list(dest.rglob("*.xls*"))
        start = perf_counter()
        subprocess.run(["cargo", "build", "--locked", "--release", "-q"], cwd=rust, check=True, timeout=180)
        result = {"build_ms": (perf_counter() - start) * 1000, "rust_ms": [], "python_ms": []}
        exe = dest / "target/release/excel-to-act-model"
        # Both programs use the exported default inputs. Never send the reference outputs.
        for i in range(6):
            for name in (["rust", "python"] if i % 2 == 0 else ["python", "rust"]):
                cmd, cwd = ([exe, "requests/0.json"], rust) if name == "rust" else (python, package)
                start = perf_counter()
                response = subprocess.check_output(cmd, cwd=cwd, timeout=180)
                result[name + "_ms"].append((perf_counter() - start) * 1000)
                output = json.loads(response)
                if name == "rust":
                    assert output["case_id"] == "base"
                    output = output["targets"]
                if name not in result:
                    result[name] = output
                assert result[name] == output
        print(source, len(result["rust"]), "targets. Check both outputs against base.json.", flush=True)
        (source.parent / "cli.json").write_text(json.dumps(result))

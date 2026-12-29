"""Bind all 27 outputs to the same changing input in the generated Rust crate."""

from pathlib import Path
import subprocess

from trial import TARGETS, stage

home = Path("../..").resolve()
# Codcel skips formula cells without a v element. Leave the element empty.
if not Path("out").exists():
    stage(home, b"<v></v>")
    subprocess.run([home.parent / "codcel", "generate", "model.xlsx", "-p", "sampley",
                    "-o", "out", "--color", "never", "--io-config", "io.toml"], check=True)
    Path("model.xlsx").unlink()
root = Path("out/sampley").resolve()
crate = root / "sampley-calculation"
calls = []
for i in range(len(TARGETS)):
    assert "pub amount: f64" in (root / f"sampley-model/src/model_out_{i}.rs").read_text()
    calls.append(
        f"let v=sampley_calculation::codcel_out_{i}::codcel_out_{i}("
        f"&sampley_model::model_out_{i}::Out{i}Input{{amount:k as f64}}).unwrap();"
        f"values.push(v.out_{i});"
    )
(crate / "src/main.rs").write_text(
    "use std::io::{self, BufRead, Write};fn main(){let mut out=io::BufWriter::new(io::stdout().lock());"
    "for line in io::stdin().lock().lines(){let k:i32=line.unwrap().parse().unwrap();"
    "let mut values=Vec::with_capacity(27);" + "\n".join(calls) + 'writeln!(out,"{values:?}").unwrap();}}'
)
subprocess.run(["cargo", "build", "--release", "--offline", "-j1"], cwd=crate, check=True)

"""Native CPU-math experiment identity. None of these checks apply to existing selector bundles."""

import ctypes
from hashlib import sha256
import json
import os
from pathlib import Path
import platform
import re
import subprocess
import sys

from excel_to_act.steps.step4.execution_plan import constraint_digest

from tools.research.issue153.protocol import file_sha
from tools.research.issue165.math_sites import SYMBOLS


IMPLEMENTATIONS = {
    "original": (),
    "framework": (),
    "pow": ("pow",),
    "fmod": ("fmod",),
    "both": ("pow", "fmod"),
}


def _windows_library(name, symbols):
    directory = ctypes.create_unicode_buffer(32768)
    if (
        not 0
        < ctypes.windll.kernel32.GetSystemDirectoryW(directory, len(directory))
        < len(directory)
    ):
        raise OSError("cannot locate the Windows system math library")
    path = Path(directory.value) / name
    handle = ctypes.WinDLL(str(path), winmode=0x800)
    for symbol in symbols:
        if not getattr(handle, symbol, None):
            raise ValueError(f"missing {name} symbol {symbol}")
    version = ctypes.windll.version
    size = version.GetFileVersionInfoSizeW(str(path), None)
    data = ctypes.create_string_buffer(size)
    pointer, length = ctypes.POINTER(ctypes.c_uint32)(), ctypes.c_uint()
    if (
        not size
        or not version.GetFileVersionInfoW(str(path), 0, size, data)
        or not version.VerQueryValueW(data, "\\", ctypes.byref(pointer), ctypes.byref(length))
        or length.value < 16
    ):
        raise ValueError(f"cannot read the {name} version")
    digits = [str((word >> shift) & 65535) for word in pointer[2:4] for shift in (16, 0)]
    return {
        "path": str(path),
        "version": ".".join(digits),
        "sha256": file_sha(path),
        "symbols": list(symbols),
    }


def _runtime(target, symbols):
    if target.endswith("-windows-gnu") or target.endswith("-windows-msvc"):
        if os.name != "nt":
            raise ValueError("Windows CPU math requires a native Windows host")
        return {
            "crt": _windows_library(
                "msvcrt.dll" if target.endswith("-gnu") else "ucrtbase.dll", ()
            ),
            "ucrt": _windows_library("ucrtbase.dll", symbols) if symbols else None,
        }
    if target.endswith("-linux-gnu") and platform.system() == "Linux":
        if os.getenv("LD_PRELOAD") or os.getenv("LD_AUDIT"):
            raise ValueError("unverified Linux math library interposition")
        return {"libc": os.confstr("CS_GNU_LIBC_VERSION")}
    raise ValueError(f"unverified native CPU math target {target}")


def _identity(config):
    return sha256(json.dumps(config, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def prepare(plan, plan_sha, command, implementation, trace):
    if "cpu_math" not in plan or implementation not in IMPLEMENTATIONS:
        raise ValueError("use build --cpu-math and compile --cpu-math IMPLEMENTATION together")
    if type(trace) is not bool or trace and implementation == "original":
        raise ValueError("call tracing requires a CPU math framework build")
    compiler = subprocess.check_output([command[0], "-vV"], text=True).strip()
    target = next(
        line.split(": ")[1] for line in compiler.splitlines() if line.startswith("host: ")
    )
    symbols = IMPLEMENTATIONS[implementation]
    if symbols and not target.endswith("-windows-gnu"):
        raise ValueError("UCRT alternatives require a native Windows GNU target")
    active = {
        SYMBOLS[site["operation"]] for site in plan["cpu_math"]["sites"] if not site["retained"]
    }
    for symbol in symbols:
        if symbol not in active:
            raise ValueError(f"no eligible dynamic CPU math site for {symbol}")
    flags = ["selector_math_build"]
    if implementation != "original":
        flags.append("selector_math_trial")
    if trace:
        flags.append("selector_math_trace")
    flags.extend("selector_ucrt_" + symbol for symbol in symbols)
    for flag in flags:
        command.extend(("--cfg", flag))
    link_map = Path(command[command.index("-o") + 1]).with_suffix(".map")
    if link_map.exists():
        raise FileExistsError("use a fresh CPU math link map")
    link = f"/MAP:{link_map}" if target.endswith("-msvc") else f"-Wl,-Map={link_map}"
    command.extend(("--target", target, "-C", f"link-arg={link}"))
    config = {
        "implementation": implementation,
        "trace": trace,
        "compiler": compiler,
        "target": target,
        "command": command,
        "plan_sha256": plan_sha,
        "runtime": _runtime(target, symbols),
    }
    env = {
        **os.environ,
        "SELECTOR_MATH_ID": _identity(config),
        "SELECTOR_MATH_MODE": implementation,
        "SELECTOR_MATH_TARGET": target,
        "SELECTOR_MATH_RUNTIME": json.dumps(config["runtime"]),
    }
    if symbols:
        env["SELECTOR_UCRT"] = config["runtime"]["ucrt"]["path"]
    return config, env


def _link(binary, target):
    """Bind the actual link, including GNU Windows' static pow/fmod archive members."""
    link_map = binary.with_suffix(".map")
    proof = {"map_sha256": file_sha(link_map), "providers": {}}
    if target.endswith("-windows-gnu"):
        pattern = re.compile(
            r"^\s*\.text\s+0x[0-9a-f]+\s+0x[0-9a-f]+\s+(.+?\.a)\((.+?-(pow|fmod)\.o)\)"
        )
        with link_map.open(encoding="utf-8", errors="replace") as stream:
            for line in stream:
                if match := pattern.match(line):
                    archive, member, symbol = match.groups()
                    proof["providers"][symbol] = {
                        "archive": archive,
                        "member": member,
                        "sha256": file_sha(Path(archive)),
                    }
    elif target.endswith("-linux-gnu"):
        # Some rustc releases supply fmod in compiler_builtins even on glibc.
        archive_member = re.compile(r"\s(/.+?\.rlib)\(([^()]+)\):\(\.text\.(pow|fmod)\)$")
        with link_map.open(encoding="utf-8", errors="replace") as stream:
            for line in stream:
                if match := archive_member.search(line):
                    archive, member, name = match.groups()
                    proof["providers"][name] = {
                        "archive": archive,
                        "member": member,
                        "sha256": file_sha(Path(archive)),
                    }
        symbols = subprocess.check_output(["objdump", "-T", binary], text=True)
        libraries = subprocess.check_output(["ldd", binary], text=True)
        for name in ("pow", "fmod"):
            if imported := re.search(
                rf"\*UND\*\s+\w+\s+\(([^)]+)\)\s+{name}$", symbols, re.MULTILINE
            ):
                library = re.search(r"libm\.so\.\d+\s+=>\s+(\S+)", libraries)
                if not library:
                    raise ValueError(f"unverified libm provider for {name}")
                path = Path(library[1]).resolve()
                proof["providers"][name] = {
                    "path": str(path),
                    "version": imported[1],
                    "sha256": file_sha(path),
                }
    else:
        imports = subprocess.check_output(["dumpbin", "/imports", binary], text=True)
        proof["imports"] = imports.splitlines()
    return proof


def build_record(config, binary):
    return {
        "config": config,
        "identity": _identity(config),
        "link": _link(binary, config["target"]),
    }


def checked_math_environment(bundle, binary, plan):
    binary = Path(binary).resolve()
    receipt = binary.with_suffix(".build.json").read_bytes()
    build = json.loads(receipt)
    record = build.get("cpu_math")
    if "cpu_math" not in plan or not record:
        raise ValueError("missing CPU math plan or build evidence")
    config = record["config"]
    digest = file_sha(binary)
    if (
        build["binary_sha256"] != digest
        or build["plan_sha256"] != file_sha(bundle / "plan.json")
        or config["plan_sha256"] != build["plan_sha256"]
        or config["command"] != build["command"]
        or config["implementation"] not in IMPLEMENTATIONS
        or config["runtime"]
        != _runtime(config["target"], IMPLEMENTATIONS[config["implementation"]])
        or record != build_record(config, binary)
    ):
        raise ValueError("stale CPU math binary, plan or library evidence")
    return {
        **os.environ,
        "SELECTOR_MATH_ID": record["identity"],
        "SELECTOR_MATH_MODE": config["implementation"],
        "SELECTOR_MATH_TARGET": config["target"],
        "SELECTOR_MATH_BINARY": digest,
        "SELECTOR_MATH_RECEIPT": sha256(receipt).hexdigest(),
        "SELECTOR_MATH_TRACE": str(config["trace"]),
        "SELECTOR_MATH_RUNTIME": json.dumps(config["runtime"]),
    }


def math_implementation(bundle, binary, plan, build):
    """Return the live identity and any explicit environment for this verified native build."""
    target = platform.machine()
    if "cpu_math" in plan:
        env = checked_math_environment(bundle, binary, plan)
        return env["SELECTOR_MATH_ID"], env
    env = None
    if sys.platform == "win32":
        runtimes = {
            name: _windows_library(name, ())["sha256"] for name in ("msvcrt.dll", "ucrtbase.dll")
        }
    elif sys.platform == "linux":
        if os.getenv("LD_PRELOAD") or os.getenv("LD_AUDIT"):
            raise ValueError("unverified Linux math library interposition")
        # The independently pinned executable is already checked before asking the loader.
        output = subprocess.check_output(["ldd", binary], text=True)
        runtimes = {
            fields[0]: file_sha(Path(fields[2]))
            for line in output.splitlines()
            if (fields := line.split())
            and fields[0].startswith(("libm.so.", "libc.so."))
            and len(fields) >= 3
        }
        if not runtimes:
            raise ValueError("native math providers are unavailable")
    else:
        raise ValueError(
            "native research selection requires a verified Windows or Linux math provider"
        )
    return constraint_digest(
        {"target": target, "compiler": build["rustc"], "providers": runtimes}
    ), env


def check_execution(stats, env):
    evidence = stats.get("cpu_math", {})
    for name, key in (
        ("identity", "ID"),
        ("implementation", "MODE"),
        ("target", "TARGET"),
        ("binary_sha256", "BINARY"),
        ("build_sha256", "RECEIPT"),
    ):
        if evidence.get(name) != env["SELECTOR_MATH_" + key]:
            raise ValueError(f"CPU math execution differs from verified build: {name}")
    if evidence.get("runtime") != json.loads(env["SELECTOR_MATH_RUNTIME"]):
        raise ValueError("CPU math execution differs from verified runtime")
    calls = evidence.get("calls")
    if env["SELECTOR_MATH_TRACE"] == "True":
        if not isinstance(calls, dict) or any(
            type(calls.get(k)) is not int or calls[k] < 0
            for k in ("pow", "fmod", "power_edges_retained")
        ):
            raise ValueError("missing CPU math call counts")
    elif calls is not None:
        raise ValueError("unexpected CPU math call counts in timed build")
    if stats["requested"] != "cpu":
        raise ValueError("CPU math execution cannot use auto or device mode")

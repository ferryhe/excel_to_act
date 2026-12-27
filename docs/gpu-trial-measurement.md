# CUDA trial measurement

The synthetic workbook uses a CPU seed at `Model!B1`, one CUDA formula at `Model!C1`, an ascending CPU recurrence at `Model!B3:B5`, and a CPU sum at `Model!D1`. The saved scenario uses `A1=10` and the increased scenario uses `A1=15`. The approved plan runs the seed, CUDA lanes, and recurrence in prerequisite order. The two outputs are `Result` and `Model!B5`.

| Scenario | Result | Model!B5 | Formula cells checked |
| --- | ---: | ---: | ---: |
| Saved | 138.375 | 56.125 | 6 |
| Increased | 205.875 | 83.625 | 6 |

CUDA and the approved generated Python model each matched fresh Microsoft Excel 16.0 full recalculations. All 12 active formula cells and four outputs had zero absolute difference. The approved absolute and relative tolerances were both `1e-12`. The tested workbook SHA-256 was `4116fcd56f8490d606d78a73bacea1611410185792d5fea43dd4e18d80f97d5c` and the Python bundle manifest SHA-256 was `5239c46bebe2bb1e84fb94031357bc8a71a4d810293c9aa5eef628c8acde03a6`.

## Timing and memory

Measured on Windows 11 Pro 10.0.26300 with a Core Ultra 7 265KF, GeForce RTX 5080 (compute capability 12.0, 16,303 MiB), NVIDIA driver 610.88, Python 3.11.9 and PyTorch 2.14.1+cu130 with CUDA 13.0 Jiterator/NVRTC. The two frozen requests were cycled in the same order at each batch size. Both implementations recalculated every lane in binary64 and produced identical full result hashes at each size. Each size ran in fresh processes with six samples per backend and the on-disk Jiterator cache disabled. The warm figures are the median of the last five samples.

Both end-to-end timers start with the same ordered, prechecked scenarios and finish when the case IDs, all active formula cells and all outputs are assembled in memory. The timed work includes per-lane input preparation, calculation and result assembly. The hybrid path also includes packing and synchronized host/device transfers. The Python path uses the generated model's prechecked runner with a verified asset snapshot and bound modules. Its normal per-scenario variant metadata read and consistency guard remain part of that runner. Common workflow, bundle, request and receipt checks ran outside the timers and took 352–393 ms. Result verification against Excel and Python also ran outside the timers.

| Lanes | Prechecked Python first / warm (ms) | CUDA + CPU first / warm (ms) | First synchronized kernel call (ms) |
| ---: | ---: | ---: | ---: |
| 2 | 0.949 / 0.692 | 37.820 / 0.149 | 34.957 |
| 32 | 10.885 / 10.234 | 43.744 / 0.321 | 40.273 |
| 256 | 84.078 / 90.274 | 27.245 / 1.056 | 21.256 |

The first synchronized kernel call includes JIT setup, compilation and launch. Separate one-time setup took 0.28–0.31 ms for CUDA lowering and 1.83–1.90 s for PyTorch import and CUDA initialization. Python model import took 66–69 ms and its one-time asset verification, request and module binding took 12–18 ms. The warm hybrid batch was faster at all three sizes. With setup complete, the first CUDA batch took longer at 2 and 32 lanes and ran faster at 256 lanes. Device initialization alone exceeded the measured first CPU batch time at all three sizes.

The public Python API diagnostics include repeated asset checks and input binding. Their first and warm times were 13.76 / 4.54 ms, 84.98 / 80.64 ms and 635.67 / 607.42 ms at 2, 32 and 256 lanes. The separately instrumented generated CPU pricing calls took 0.064, 0.903 and 7.789 ms in an extra warm prechecked sample. These diagnostics use their own scopes.

| Lanes | Host → device first / warm (ms) | CUDA warm (ms) | Device → host first / warm (ms) | Hybrid CPU first / warm (ms) | Transfer bytes up / down |
| ---: | ---: | ---: | ---: | ---: | ---: |
| 2 | 1.292 / 0.038 | 0.020 | 0.103 / 0.047 | 0.088 / 0.010 | 32 / 16 |
| 32 | 1.203 / 0.048 | 0.026 | 0.141 / 0.049 | 0.353 / 0.127 | 512 / 256 |
| 256 | 2.312 / 0.039 | 0.024 | 0.093 / 0.046 | 1.560 / 0.675 | 4,096 / 2,048 |

Times are wall clock. The CUDA phases synchronize the device stream before advancing to the next phase. Host memory was sampled immediately after the paired samples and before the additional diagnostics or result comparisons. At 2, 32 and 256 lanes, measured CPU child process peak working sets were 24.58, 24.77 and 25.36 MiB. Hybrid process peak working sets were 669.02, 669.52 and 669.59 MiB, including the loaded workflow, PyTorch and CUDA initialization. The CUDA allocator reported peak allocated bytes of 1,536, 1,536 and 6,144, excluding the device context and allocator reserves. Live input-plus-output tensor payloads totaled 48, 768 and 6,144 bytes. Transfer bytes sum actual tensor element counts times element size.

The tested range was 2–256 lanes with two distinct approved scenarios and one tiny CUDA kernel. The first trial pays the device setup cost. The warm results describe this pre-bound scenario workload. Larger models, more CUDA formulas and the optimized CPU batch API require separate measurements.

## Replay

From an installed checkout with Microsoft Excel, CUDA PyTorch, Chromium for the UI check and `psutil` for the benchmark memory readings, run the isolated fixture in PowerShell. The fixture creates its own workbook, approvals and native Excel receipts.

```powershell
$env:EXCEL_TO_ACT_TEST_GPU = '1'
$gpuEvidence = Join-Path ([System.IO.Path]::GetTempPath()) ('excel-to-act-gpu-' + [guid]::NewGuid())
python -m pytest -q tests/test_gpu_trial.py --basetemp=$gpuEvidence
$gpuWorkflow = Join-Path $gpuEvidence 'test_gpu_trial_with_real_excel0/project/workflow'
foreach ($gpuCopies in 1,16,128) {
    python -B tools/benchmark_gpu_trial.py $gpuWorkflow "$gpuEvidence/batch-$($gpuCopies * 2).json" --copies $gpuCopies --repeats 6
}
```

The benchmark JSON records workbook, bundle and ordered request hashes, paired CPU and CUDA samples in execution order, separate public Python diagnostics, result hashes and the toolchain. `nvidia-smi --query-gpu=name,driver_version,compute_cap,memory.total --format=csv,noheader` reports the local driver and device.

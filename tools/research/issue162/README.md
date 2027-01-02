# Step 5 advice and controlled execution

The [Step 5 Agent contract](../../../src/excel_to_act/steps/step4/agent.md#recommend-an-execution-method)
defines the request, evidence and authorization boundary. Python, the CLI and
project MCP expose the same `step5.recommend_execution.v1` result. Studio uses
it with its existing project authorization and trial confirmation.

## Public request examples

Use a current approved public fixture with two or more exact cases. Send this
object with `workflow recommend-execution --workflow DIR --request JSON` or as
the `request` argument to the `recommend_execution` MCP tool.

```json
{
  "schema_version": "step5.recommend_execution.v1",
  "request_set": "approved",
  "purpose": "trial",
  "detail": "full",
  "engine": "python",
  "workers": 2,
  "memory_bytes": 1073741824
}
```

The [successful recommendation response](recommendation-example.json) was
captured from the approved public synthetic workbook with two cases and an
explicit 1 GiB limit. Use the example to inspect the versioned JSON. Query
your own workflow to obtain its current bindings and limits.

An allowed response has `status: "suggested"`, `reason_code: "estimated"` and
`decision.selected: "python.cpu.full"`. Its `binding` gives the versioned
manifest, source, design, plan, package, generated report and complete matrix
digests. `resource.environment` describes host constraints and
`resource.effective` applies the requested cap. `action` contains a
recommendation ID, plan digest and normalized request. Pass that object only
to the existing authorized trial. Settings and runtime budget are checked
again before the model runs. The advice has no execution receipt.

For a read-only follow-up, use `purpose: "explain"`. To withdraw the cap,
send `memory_bytes: null` and query again. To focus the explanation on an
already approved change, send its logical names or qualified addresses in
`changes`. The response gives the held inputs and any verified input axes.
When their classifications are unresolved, the evidence is limited to the
approved changes and held inputs.

A request with `request_set: "0000000000000000000000000000000000000000000000000000000000000000"`
against a different current matrix returns these fields:

```json
{
  "schema_version": "step5.recommend_execution.v1",
  "status": "blocked",
  "reason_code": "request_set_mismatch",
  "reason": "The reference does not match the complete approved matrix.",
  "reason_zh": "引用与完整的已批准矩阵不符。",
  "action": null
}
```

[Public execution receipt excerpt](execution-example.json) records a real
guarded Windows Python trial on a synthetic, approved workbook. It includes
the requested and enforced budgets, actual worker count and original-order
full-cell comparison. The two cases also matched a separate Microsoft Excel
16.0 readback. The excerpt contains no workbook values, local paths or
machine identifiers. The measured process-tree peak remains unknown.

## Explicit CUDA research

The [existing isolated research selection entry point](../issue165/selection.md#native-research)
ran the original and combined layouts in the same generated package on each
platform. Each layout processed all 25 public reservoir requests on an RTX
5080 and matched an independent reference in order. Each actual strategy
and device contribution was confirmed in the native receipt, with no fallback.

| Platform | Layout | Actual candidate | Device rows |
| --- | --- | --- | ---: |
| Windows GNU | original | `a6ac6177b8ec8c6c8c79e6a10c3c416a3110f68dc928e395733fe23c043bac14` | 25 |
| Windows GNU | combined | `c76cba874d2a0ed3af48e9362f07e121a36e27f17699e5d1b887692f4f368023` | 25 |
| WSL2 Linux GNU | original | `e5f9bfbe4e67d5890e4d8183c0f5727d1fe2afee3aa6f7f743455c7d8aa7966a` | 25 |
| WSL2 Linux GNU | combined | `880edb5e5be3c7cfd4d5bf5f8869c0753bf159fb7f434cb694885538c358ff3c` | 25 |

The initial WSL2 attempt with an explicit process memory limit stopped at
CUDA initialization. The runs in the table used automatic memory admission
inside an 8 GiB cgroup. Native Linux remains unverified. These are explicit
research runs with the finite numeric research output contract. The formal
project advice grants no execution option for GPU, and the research session
does not qualify any new production backend.

# Model objects and execution planning

**Step 3 analysis and proposed Steps 4–5 use.** The business view explains what each value means. The execution view describes which values might be reused and which coordinates could run at the same time. Semantic design reports now include both views. Existing artifacts, acceptance criteria and runtime interfaces stay unchanged. Keep workbook instances, benchmarks and approvals with the local run.

## Step 3 design contract

`step3 report` derives `object_analysis` from the checked semantic plan, target start cells and bound source evidence. With exact cases it combines the observed reads from each individually checked trace, keeping every observed conditional dependency. Each lookup includes its keys and the selected return cell. A table range does not make every return column an input. Static analysis uses formula tokens and declared dependencies. Ambiguous time axes, unsupported references and unresolved cycles are flagged for review. Without a semantic plan, the report states that scheduling has not been assessed.

The optional `object_model` field in the design input uses semantic variable IDs. The following fragment assumes three input objects and two derived series.

```json
{
  "object_model": {
    "profiles": {
      "discount_only": {"issue_age": "P", "rates": "P", "discount_rate": "S"},
      "rates_and_discount": {"issue_age": "P", "rates": "S", "discount_rate": "S"}
    },
    "objects": {
      "rates": {"index_axis": "attained_age", "module": "incidence"},
      "opening": {"time_origin": 10, "module": "state", "unit": "fraction"},
      "benefit": {"time_origin": 10, "module": "benefit", "coverage": "death"}
    }
  }
}
```

Each profile labels every raw and external input exactly once as `fixed`, `P`, `S` or `PS`. Keep mutable fields and direct external data variable. The default profile treats every input as `PS`. Use `time_origin` for a one-dimensional worksheet series to identify the common first projection row on its sheet. If a recurrence starts on row 11 but period one is on row 10, use 10. Use `index_axis` for a table row aligned to another key. Never declare both. Review inferred period alignment across sheets. A source row alone cannot establish a time axis.

The report stores sources, role, module, coverage, units, dependency offsets and examples, transitive input IDs, recurrence groups and variation axes per object. It separates single-series feedback, coupled state groups, table recurrences, completed-series shifts, period maps, scalar slices and range reductions. In a feedback group, removing lagged edges must break all cycles before forward execution is a candidate. A dependency offset is the referenced period minus the consumer period. Reuse counts cover derived objects including results, excluding unresolved objects. The profile's axes omit T after a reduction while its lineage retains all upstream input IDs. A period map can run across years only after its inputs are available.

Run the usual report command with `--preview-out NEW_DIR` to exercise the same checks without appending a revision. A preview cannot be approved. Generate the regular workflow report for review. Analysis does not change the compiler schedule or authorize a cache. Recheck a proposal against changed inputs, active source coordinates, branches and error behavior before applying it.

## Step 3 ontology

In the eight-step Studio workflow, the fourth step is automatic. Subsequent references to the Step 4 compiler below use its original review stage ID, displayed as Step 5. The automatic plan distinguishes formula structure from dependencies on policy (P), scenario (S) and projection period (T). A table indexed by age alone does not establish T. For v2 designs, `step4.ontology.v1` retains each source calculation and adds `classification` with its method, dimensions, optimization candidate and evidence. The original `execution` and `variation_axes` fields describe Step 3 declarations. An observed dependency applies to the tested paths. Unresolved alternatives remain visible in the static plan.

Independent requests can run on separate CPU workers. Within a batch, a worker may reuse a checked scalar formula at the same position when the program, references and typed values match. Each request retains its own branch evidence and full active cells. Mixed dependencies and recurrence order stay intact. Unproven reads follow the normal evaluator. The Step 5 CPU trial compares this batch with individual calls and has no effect on formal Excel acceptance.

The `ontology` member of a semantic design report follows [step3.ontology.v2](../../schemas/step3_ontology.schema.json). Step 4 consumes its `act.operators.v1` programs. The accompanying `object_analysis` contains dependency evidence and optimization candidates. A public result binds to its producer, so exporting a calculated object never repeats its formula.

| Section | Definition |
| --- | --- |
| Identity and scope | Workbook and semantic-plan hashes, dependency basis, support domain, ordered case IDs and exact request hashes. An enumeration of observed values does not authorize their Cartesian product. |
| `inputs[id]` | Boundary ID, module, binding, required and blank flags, default policy, range, external policy, value type, shape, axes, unit, sources and variation axes. A fixed source is resolved against the versioned evidence. Direct external series remain inputs supplied by the request. |
| `calculations[id]` | Module, responsibility, direct arguments, optional business notation, source formula templates, resulting value, initial condition, time origin, error handling, execution class and variation axes. Read an empty offsets list as no established time alignment. Offset zero reads the same period and minus one reads the preceding period. |
| `outputs[id]` | References to the owning objects, public selector, start cells, result order, shape, axes, unit and data type. Check source coordinates for the order of a multi-object result. |

An object ID is the dictionary key. Within a calculation, each input refers to an input or calculation ID, including itself for valid recurrences. Unknown identifiers fail validation. A year-dependent calculation can consume an age-indexed vector. A scalar output can depend on an entire annual series. For every calculation, inspect both the data axes and the dimensions that cause recalculation.

Provide human-readable `label`, `unit` and `business_formula` in the corresponding `object_model.objects[id]` annotations. For example, a rule that returns a charge for one policy period can be described as follows.

```yaml
object_model:
  objects:
    charge:
      module: expense
      label: Expected maintenance charge
      unit: currency
      coverage: shared
      time_origin: 10
      business_formula: opening[t] * unit_expense[t]
```

### Operator programs

The CLI reads JSON. YAML is an equivalent representation for review after safe conversion. Each formula template contains a family ID, a qualified origin, a vertical fill, the original Excel expression and one typed `program`. Step 3 starts a new template at a gap, a column change or a mismatch with Excel translation. Step 4 emits Python from the program. It uses the expression and business description only as evidence for review.

For example, Pricing uses this midyear discount for a series of in-force amounts. Its first period reads J10 and B10. Period two reads J11 and B11 with the same annual rate.

```yaml
origin: Premium!U10
fill: Premium!U10:U115
expression: '=$J10/(1+PricingIntRate)^($B10-0.5)'
program:
  op: discount
  args:
    - {op: cell, sheet: Premium, column: J, relative: true, row: 0}
    - {op: name, value: PricingIntRate}
    - op: subtract
      args:
        - {op: cell, sheet: Premium, column: B, relative: true, row: 0}
        - {op: literal, value: 0.5}
```

| Operation | Operands and behavior |
| --- | --- |
| `literal`, `error`, `name` | Typed value, Excel error code or name resolved by the bound interface. Preserve boolean, number, blank and text distinctions. |
| `cell`, `area` | Sheet and column are fixed within a vertical fill. A relative row is an offset from the current row. An absolute row is one-based. Two cell endpoints describe an inclusive rectangle. |
| `columns` | Two column endpoints on one worksheet describe a whole-column range for a conditional aggregate. Only stored or mapped positions need individual reads. |
| `previous` | Read a specified column in the preceding projection row. Resolve the initial row from the source seed or guarded branch. Never assume zero. The dependency graph distinguishes shifts and coupled recurrences. |
| `lookup`, `match` | Vertical lookup takes a key, table, one-based result column and optional approximate flag. Match takes a key, vector and optional mode. Preserve Excel defaults when the mode is omitted. |
| `indirect`, `offset`, `range`, `transpose` | Resolve a bound name, shift a reference, construct a range with a computed endpoint or transpose values. Restrict dynamic references to the reviewed bindings. |
| `if`, `iferror`, `ifna`, `and`, `or` | Preserve Excel selection and error behavior. Evaluate only the selected IF arm. An unmapped name or reference blocks a request when demanded. |
| `discount` | Compute `amount / (1 + rate) ^ periods` with that grouping. Only this exact pattern is specialized. Preserve fractional periods and separate discount operations. |
| `pv` | Three arguments give the per-period rate, number of periods and level payment. This version handles end-of-period payments and a zero final balance. At zero rate the result is the negative sum of the payments. |
| `sum`, `sumproduct`, `min`, `max` | Reduce arguments with the existing Excel-compatible helpers. Maintain range boundaries and element order. |
| `rows` | Read the height of a reference without evaluating its cells. Direct references can use whole-row spans. |
| `count` | Count numeric reference values. Whole columns visit stored cells and declared inputs only. Direct logical values and numeric text also count. |
| `countif`, `countifs`, `sumifs`, `averageifs` | Compare equally shaped worksheet ranges against criteria. Read the sum or average range only at matching positions. |
| `positive`, `negative`, `percent`, `add`, `subtract`, `multiply`, `divide`, `power`, `concat`, `eq`, `ne`, `lt`, `le`, `gt`, `ge` | Ordered unary or binary operators. Retain repeated factors and the original order of arithmetic. |
| `unsupported` | Preserve a diagnostic for review. Generation stops at the affected coordinate. |

The executable structured-reference syntax is `TableName[Column Header]`. It uses
the workbook table display name and declared header, compared case-insensitively.
The reference includes the full data column, including interior blanks, and
excludes header and totals rows. Other selectors and missing columns produce a
source-located diagnostic when evaluated.

Step 4 checks workbook and semantic-plan hashes, object IDs, shapes, family ownership and complete, non-overlapping fills before selecting active cases. The same programs supply alignment inference, preflight, the base bundle and exact-case variants. An older design without operator programs retains its original text compiler. A missing or invalid v2 node cannot fall back to text. The semantic plan still supplies coordinate mappings, names and execution order. Input data, metadata, initial states and external rate vectors remain separate from the program.

Report object counts, template counts, emitted functions, covered coordinates and selected conditional arms separately. A single function can serve many cells. Boundary cells can require their own implementations. Running every function does not exercise every branch.

### Independent compilation and branch evidence

`step3.portable.v1` packages the v2 definition, reduced coordinate plan, named bindings, table contents, initial values, age keys, input policy and default vectors. The compiler checks the canonical content digest, shape, source and plan identity, program ownership, raw bindings and conditional catalog. It reconstructs variable slots and emits functions using the operator trees. Its demand-driven schedule starts from the public outputs and resolves the selected dependencies of each request. The package contains no generated Python or case-specific results.

Each distinct operator tree of an object numbers its decisions in preorder. Identical templates in different fill spans share decision IDs. A different tree receives an origin-qualified ID. An outcome mask of 1 records true or normal, 2 records false or fallback, and 3 records both. Masks are local to a request. Only detailed results carry this evidence in the exploratory batch API. Formal exact-case results always carry it. Step 5 checks the hashes and counts selected outcomes across cases. Step 6 reconstructs the same coverage from the verified receipts.

For the Pricing extension, table selection is bounded to Level100, None and AnnuityTable. The annuity factor table uses the original keys at 40, 45, 50, 55, 60 and 65 for both sexes. The expanded API accepts a full 37-scalar request or a complete original 14-scalar request with the other fields restored to source defaults. Other partial field sets fail validation.

For a standalone copy, extract the report's `ontology` object. Validate the JSON structure with the schema, then validate cross-object references with `ModelOntology.model_validate`. Keep the full design report and evidence together. A schedule or backend must still be checked separately. An unclassified binding, an unmapped result or a calculation marked for review requires resolution before compilation.

## 1. Object identity and relationships

Give an object a stable logical ID within a model version. A definition, a value at specific coordinates and a source cell are different entities. For example, an incidence assumption has an age axis. A lookup returns a value for the age reached by one insured life in one period. Several source cells or functions can implement that one rule. Physical array offsets are an execution choice.

A small typed catalog plus directed relationships suffices. Reuse the semantic plan's `variables`, `modules`, `equation_families`, `source_mappings` and `array_mappings`. Keep the following properties as design annotations until a versioned schema exists.

| Object feature | Meaning |
| --- | --- |
| Identity and provenance | Model and product version, ID, name, source ranges, binding, formula family, variant, source and data hashes |
| Business contract | Input, calculation or result, module, responsibility, insured or holder, event, state, currency or unit, sign, probability basis, payment timing |
| Domain | Scalar, table or series, typed axes, ranges, date convention, legal keys, default, missing and error behavior |
| Dependencies | Operation, argument IDs, key mappings, conditions, relative period offsets, opening values, ordering and read-before-write rules |
| Execution | Effective varying axes, recurrence group, parallel axes, sharing key, lifetime, layout, precision and allowed reductions |
| Evidence | Required outputs, trace level, tested branches and boundaries, reference values, tolerances, open business questions |

An input can be a fixed asset, adjustable scalar, assumption table or directly supplied series. Preserve direct-input boundaries. A calculation defines a transformation. A result exposes a calculation at an agreed level of aggregation. Exposing a result does not create a second computation. Timing, module, responsibility and execution method are independent traits.

| Relationship | Example |
| --- | --- |
| Product contains coverages | A product can combine several coverages with different insured lives, eligibility, expiry and interaction rules |
| Coverage links event, state and benefit | An event may lead to payment, state change, both or neither |
| Assumption is selected by keys | Sex, age basis, table ID, rating class and version select a rate |
| Transition consumes prior state | Opening exposure at period t depends on closing exposure at t−1 |
| Cash flow belongs to a leg and date | Benefit, premium and expense flows have explicit units, sign and payment times |
| Value discounts cash flows and feeds a result | A present value reduction can feed a premium equation or a solver |
| Implementation realizes an object | One formula family can have opening, interior and boundary variants |

## 2. Business view

1. **Time / projection** maps policy dates to period, age, eligibility, coverage and payment masks. Keep attained age, policy period, calendar date and source row distinct.
2. **Mapping / lookup** resolves stable IDs and key-to-index mappings. Preserve exact and approximate matches, first occurrence, text rules, missing keys and lazy branches. Selectable table IDs can vary per path.
3. **Incidence** adjusts a selected rate. Specify probability, intensity or count, exposure basis, competing risks and applicable limits.
4. **State / decrement** carries opening exposures, entries, transitions, exits and closing exposures. An incidence can trigger a claim without ending a policy. Define simultaneous-event and overlap rules explicitly.
5. **Benefit** supplies a conditional payment or a coefficient. Link it to the right event, person, state, timing, waiting period and limits. Survival benefits can use a payment condition directly.
6. **Cash flow and cost** combine event quantities with benefits by leg and date. Charge a probability or an exposure once. Keep nominal cash flow, expected cost and discounted cost distinguishable.
7. **Premium, loading and expense** separate premium receipts, premium-related charge coefficients and actual expense amounts. A percentage applied to the unknown premium participates in the pricing equation. A charge already in a cash flow must not enter a second time.
8. **Discount** applies date- and scenario-specific factors to the relevant legs. Source formulas may already combine exposure with discount. Preserve their arithmetic until an equivalent decomposition is tested.
9. **Aggregation and solve** reduce periods or policies as requested and solve the pricing equation with the source's numerical and error behavior. Nonlinear benefits or premium-dependent feedback may require an outer iteration.

A product definition combines transitions and benefits with terms, assumptions, eligibility, fees and pricing conventions. Separate shared primitives from overrides. The module list describes responsibilities. The dependency graph determines execution order.

## 3. Execution view

Use P for policy, S for scenario, T for period. Product and assumption versions partition these axes. Event, state, table key and insured-life axes are additional dimensions when needed. A scenario is a set of changed inputs. A flat list of distinct requests does not imply a complete P × S grid.

| Varying axes | Example under independent discount shocks | Candidate reuse |
| --- | --- | --- |
| none | Fixed versioned index | Once per version |
| T | Common period numbers on the same grid | Once per grid |
| P | Issue age, payment term | Across years and unaffected scenarios |
| S | Common scalar rate shock | Across policies and years |
| P,S | Policy-specific scenario election | Once per pair |
| P,T | Eligibility or unshocked expected cash flows | Across discount-only scenarios |
| S,T | Discount factors on the same dates | Across policies on that grid |
| P,S,T | Scenario-sensitive state or discounted flow | Keep only live state and requested outputs |

Propagate axes and invalidation through **every** input, selector, guard, offset, indirect reference and error path. A reduction can remove T from a result's shape while still depending on all periods. Keep a separate dependency fingerprint for reuse. Include source version, relevant parameter values, table contents and order, grid, numerical rules and output contract. Unresolved dependencies stay path-local. An identical observed output alone never justifies sharing.

| Operator | Parallelism and precautions |
| --- | --- |
| Invariant, map, guarded map | Hoist invariants and vectorize independent axes. Preserve lazy errors, especially for inactive lookups and division |
| Gather | Build versioned indexes, batch independent reads, keep exact bounds and fallback behavior |
| Lag or shift | A shift of a completed series can be a view. Detect feedback through other objects before scheduling |
| Recurrence | Partition independent paths. Read an opening snapshot, evaluate the time-local graph, then commit the next state. Preserve initialization, resets and exit behavior |
| Reduction or contraction | Accumulate in the required order. Use a matrix product for dense separable grids only after checking precision and timing |
| Solver or coupled aggregate | Isolate iterations, convergence, cross-policy sums and barriers. Never assume independent paths when a portfolio constraint feeds back |

For each dependency record both coordinate mapping and time offset. Collapse coupled state groups, order same-period edges and validate boundary variants. An unresolved same-period cycle needs its source solver or a fallback. A lag does not by itself prove a scan is legal. Only use a parallel prefix algorithm after establishing an associative representation and acceptable numerical differences. A multirow formula or an existing `vectorized` draft label alone is insufficient evidence for independent periods. See the [draft builder](../../src/excel_to_act/steps/step3/drafts.py) and [semantic checks](../../src/excel_to_act/steps/step3/semantic.py).

## 4. Candidate execution plans

### Current portable Python plan

The Step 4 compiler uses the bound operator trees for every filled coordinate. The observed Step 3 dependency union alone cannot justify sharing data when a selector changes. The compiler computes a postorder of mandatory direct predecessors from the requested outputs. It follows IF tests, the protected side of IFERROR and unconditional aggregate ranges. Selected branches, return rows, offsets and any dependencies it cannot prove are resolved on demand. The same cycle checks apply to both paths. The generated layout records the order as indices into `calls`.

After binding the axes, the generator resolves fixed metadata labels and allocates lazy scalar slots at two lifetimes. A worker may reuse a result across policies only if its expression uses fixed inputs or metadata and contains no branch instrumentation. Expressions involving policy or scenario values but independent of projection time are evaluated on first use within each request. The next request starts with an empty cache for these expressions, even when the rate version is unchanged. Time-dependent references and recurrence steps stay in the projection. Table overlays, selected rows, errors and unresolved formula cells are never shared across requests. The manifest reports the size of this plan. The current implementation does not assume that two policies with the same age or sex share the same rate vectors.

The compiler also collects possible readers, including named table columns and candidate dynamic aliases. A branch can conflict with its callers only if all incoming reads require the opposite outcome of the same named text comparison or conjunction and the object is not a requested output. Unresolved reads prevent a proof. The claim applies to demand from those outputs, even if directly evaluating an intermediate would take the opposite branch. The Step 5 report separates conflicting guards, unobserved error handlers and unknown outcomes. Measured coverage and the review requirement remain unchanged.

### Other backends

- **CPU reference and fast path.** Retain Python for validation, source evidence and orchestration. Bind strings and references outside the numerical loop. Compare a compiled, contiguous CPU batch with the reference before choosing a language. A Rust extension can process whole batches of typed columns, partition independent output slices using [Rayon](https://docs.rs/rayon/latest/rayon/slice/trait.ParallelSliceMut.html), and run native work with safe ownership using [PyO3](https://pyo3.rs/main/parallelism). Avoid Python callbacks inside the projection and competing thread pools.
- **GPU paths.** A thread can own one policy–scenario pair and iterate through periods. If portfolios are coupled, a separate kernel per period can implement a required barrier. A block can instead cooperate over a sufficiently wide set of states or benefits. Inspect register pressure, branch divergence, memory access and the cost of transferring results. See the [CUDA programming model](https://docs.nvidia.com/cuda/cuda-programming-guide/01-introduction/programming-model.html) and [performance guidance](https://docs.nvidia.com/cuda/cuda-c-best-practices-guide/index.html).
- **Shared scenario work.** For discount-only changes compute expected flows once per policy and payment time. For each time convention multiply a policy-by-period flow matrix by the transpose of a scenario-by-period discount matrix. Add the legs and solve per pair. If mortality changes, rebuild the affected state and cash flows. If only an amount changes, prove state independence before reusing the state. Use a pair list for sparse jobs.
- **Memory.** Use immutable table pools, compact IDs, rolling state and bounded tiles of policies or scenarios. Lay out adjacent values along the execution lanes. Budget outputs and transfers as well as inputs. Summary mode may discard intermediates, while audit mode must preserve the required coordinates, precision and provenance. Never present one mode's evidence as the other's.

## 5. Adoption and checks

Step 3 should propose the object catalog, input boundary, dependency offsets, sharing rules, unsupported cases and independent reference scenarios. Step 4 can lower only verified regions, retaining the existing engine as fallback. Step 5 should compare each backend against the same frozen inputs, active formula coordinates, errors, targets and tolerances. Include changed-then-default, reversed order, repeated paths, boundary ages, term changes, assumption changes, mixed shocks and failed batches. Trace the earliest divergent object and coordinate.

Measure dispatch, validation, packing, indexing, transfers, kernels, result assembly, memory and end-to-end elapsed time separately. Include warm and cold runs, sparse and dense grids, distinct policies and shared contracts. Compare equivalent evidence levels. Adopt a backend only after correct results, reproducible whole-job improvement and acceptable operational cost. A kernel experiment does not advance workflow acceptance.

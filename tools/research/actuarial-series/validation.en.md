# Semantic Identifiability and Independent Validation in AI-Assisted Actuarial Model Translation

Research manuscript · 1 January 2027 · [Evidence and replication materials](#data-and-replication)

## Abstract

A closing balance can conceal an incorrect allocation of insurance benefits. We derive the conditions under which two monthly decrement orders are indistinguishable from closing exposure, even when every admissible input is tested. A separate comparison of spreadsheet translations illustrates the complementary problem of choosing inputs that expose a known difference. In a targeted challenge of 24 formula templates, Python and Rust shared an exponentiation error. Correcting the parser removed two discrepancies among 46 numerical returns per backend. Eight templates remained unsupported. We also examine ten expressions submitted for a single assisted repair. Desktop Excel agreed with independently calculated decimal references on all 30 observations, including a disputed negative rounding case. The repair demonstration used deliberately seeded faults and values selected after the response. We distinguish the evidence needed for business interpretation, dependency structure, numerical agreement and optimisation. We propose a paired evaluation that separates the contribution of additional observations from the contribution of an independently designed validator.

**Keywords** · semantic identifiability, life insurance, multiple decrements, spreadsheet migration, test oracles, model validation

## 1. What does a match establish?

An insurer replaces a pricing workbook with an executable model. Both systems report 60 policies in force at month end. Both reconcile opening exposure to deaths, surrenders and survivors. One system pays 28,000 currency units and the other pays 25,000. If the acceptance file contains only closing exposure and the reconciliation residual, there is no discrepancy for a reviewer to investigate.

A migration team chooses both the inputs it varies and the outputs it observes. Almasi et al. (2018) studied automated searches for inputs exposing deviations in two spreadsheet applications migrated to Java at a life and pensions company. We examine a limit to such searches. Under what conditions does the chosen output erase the very difference that a test is intended to find?

The distinction matters for automated review. In the option valuation study of Arora et al. (2026, §5.3), 18 of 40 misread questions in one model's control group yielded internally agreeing numerical checks and incorrect answers. Xie (2026, §§3.1 and 5.2) withheld solver code from a separate validation agent, but identified shared interpretation of the problem as a remaining risk. Neither study estimates an actuarial migration error rate. They motivate a comparison in which the source of an answer and the information available to the reviewer are explicit.

We first derive an observability result for two conditional decrements. We then examine three distinct bodies of evidence from Excel-to-Act. A historical workbook comparison illustrates the effect of denominators. A parser regression illustrates a shared implementation error. A repair exercise shows how a second calculation can resolve a numerical disagreement while leaving the underlying business convention open.

## 2. When changing inputs cannot help

### 2.1 Two competing specifications

Let $N$ be opening exposure. Let $q$ and $l$ lie in $[0,1]$. The contract for this example applies mortality first and surrender to the remaining exposure. The alternative applies surrender first and mortality to the remainder. We deliberately retain the same two numerical probabilities when the conditioning population changes. This models a translation error. It does not describe recalibration between competing-risk models.

With deaths $D$, surrenders $L$ and closing exposure $S$, the two schedules give

$$
(D_1,L_1,S_1)=(Nq, N(1-q)l, N(1-q)(1-l)),
$$

$$
(D_2,L_2,S_2)=(N(1-l)q, Nl, N(1-l)(1-q)).
$$

**Proposition.** Observing $S$ and the conservation residual $N-D-L-S$ cannot distinguish the schedules. An observation $aD+bL+cS$ distinguishes them exactly when $Nql(a-b)$ is non-zero.

**Proof.** The factors in the two closing exposures commute. The residual vanishes in both cases. Subtracting the second event vector from the first gives $Nql(1,-1,0)$. Taking its scalar product with the observation weights yields the stated difference. For several reported linear quantities, at least one must weight deaths and surrenders differently, and the input must have positive exposure and both decrements active. This completes the argument.

### 2.2 An acceptance test derived from the proposition

Suppose death and surrender benefits of 1,000 and 400 are paid at the same date. The benefit difference is $Nql(B_D-B_L)$. Table 1 uses $N=100$, $q=0.20$ and $l=0.25$.

**Table 1. Expected counts and payments for one month.**

| Order | Deaths | Surrenders | Closing exposure | Death payments | Surrender payments | Total |
|---|---:|---:|---:|---:|---:|---:|
| Death first | 20 | 20 | 60 | 20,000 | 8,000 | 28,000 |
| Surrender first | 15 | 25 | 60 | 15,000 | 10,000 | 25,000 |

If both events pay the same benefit, the payment total loses its diagnostic value too. A separate death count still distinguishes the schedules. Conversely, a death count observed only when surrender is zero cannot distinguish them. A useful test therefore specifies an input and an observable together.

We checked the identities using exact fractions on four exposures (0, 1, 100 and 240), 21 values for each probability from 0 to 1 in steps of 0.05, and three values for each benefit (0, 400 and 1,000). All 15,876 combinations satisfied the identities. This finite check guards against transcription errors. The algebra establishes the result over the stated domain. Rounding event counts before allocating benefits, reinstatement, new entrants and event-specific payment dates require a different specification.

If the workbook already implements the second row, an accurate translation of it can reproduce every cell and violate the intended contract. Record both findings. The workbook owner must resolve the business rule before a revised translation can be approved.

### 2.3 Identifiability depends on the alternatives

Gay et al. (2015) used mutation analysis to rank variables by their ability to reveal faults. For an actuarial contract, we can also start with competing interpretations of a clause and ask which reports would separate them. We use *semantic identifiability* in this restricted sense. It concerns a specified set of interpretations, admissible inputs and observations.

Let $x_i(u)$ be the event vector under interpretation $i$ at input $u$. Let $A(u)$ map events to the reported linear quantities, with the same reporting rule for every interpretation. For an input set $U$, the observations identify the interpretation within a finite candidate set exactly when

$$
\text{for each }i\ne j,\quad \text{there exists }u\in U
\quad\text{such that}\quad A(u)\bigl(x_i(u)-x_j(u)\bigr)\ne 0.
$$

Indeed, if a pair has identical reports for every test, either interpretation explains the same record. Conversely, when every pair differs somewhere, the combined record is unique to each candidate. A match still requires independent policy evidence to decide which candidate is correct. With rounding or tolerance bands, the comparison must use the actual acceptance rule.

In Table 1, the event difference is $(5,-5,0)$. Both closing exposure and total exits erase it. Adding the death count separates the two orders, even if benefits are equal. This one added observation is minimal for this pair given the original reports. It need not distinguish other errors, such as a payment assigned to the wrong month.

## 3. Four questions for a validator

A test oracle supplies an expected result or a rule for deciding whether an observation is acceptable (Barr et al., 2015). We distinguish four questions because the evidence for one can be inherited by both sides of another comparison. The distinction also gives operational meaning to the separate activities of testing, output validation and professional review discussed in ASOP No. 56, §3.6 (Actuarial Standards Board, 2019).

**Table 2. Evidence for a specified input domain and observation set.**

| Question | Reference | Potentially decisive observation |
|---|---|---|
| Semantic | Approved policy provisions and an event schedule derived independently of the workbook | Separate deaths and surrenders, including the population at risk |
| Structural | Source expressions, address bindings and required precedences reconstructed from the source | A missing scenario dependency or an incorrectly grouped power |
| Numerical | Fresh Excel recalculation of the same input sequence | A one-cent difference, a different branch or an unexpected error code |
| Optimisation | An ordered full calculation plus an external reference | A missing late payment, a reused stale value or misplaced duplicate output |

Structural comparison permits equivalent rewrites. It requires preservation of the dependencies that can affect observations, including error order and state carried between periods. Numerical comparison pairs policy, scenario, period and measure before applying a tolerance. Identifiers, branch choices and categorical errors require exact agreement. An unsupported expression, an explicit execution failure and a missing reference each receive a separate status. We call a normally returned value that contradicts an available reference a *silent discrepancy*.

Independence has several dimensions. A different executable can inherit a parser. A separately written calculation can inherit the wrong policy interpretation. Even two independent implementations can be indistinguishable under a poor choice of observations. Table 2 identifies the source of evidence needed to investigate each case.

## 4. What existing translations reveal

### 4.1 Coverage changes the apparent ranking

The [frozen workbook summary](../issue95/approved/cpu-workbooks.json) covers 23 synthetic workbooks and 16,478 targets. Three targets lacked a reference. The original replay removed cached formula results and ran generated programs without access to the workbook. A target had to pass all six calls. Repetitions count once. The original numerical comparison used absolute and relative tolerances of $10^{-9}$, with separate treatment of non-numerical values.

**Table 3. Reanalysis of the historical fixed-input replay.**

| Backend | Whole workbooks passed | Matching / comparable targets | Comparable targets lost at conversion | Matching / comparable targets reaching execution |
|---|---:|---:|---:|---:|
| Python | 18/23 | 16,416/16,475 | 58 | 16,416/16,417 |
| Rust | 18/23 | 15,357/16,475 | 1,118 | 15,357/15,357 |

Both backends passed the same 18 books. Workbook 11 accounts for the entire difference in matched targets. Rust stopped before execution and Python matched 1,059 of its 1,060 comparable targets. The remaining target has conflicting reference error codes in the underlying records. We retain the historical score and leave its cause unresolved. Omitting this workbook gives 15,357 matches out of 15,415 comparable targets for each backend. Conditioning on successful execution alone would favour a narrow implementation.

### 4.2 A case where changing the input works

The second study used one integer selector, one output and three inputs per formula. The 24 deliberately selected templates cover arithmetic, syntax, conditions, lookups, range operations and argument forms. They were designed to challenge implementation boundaries. They do not form a sample from a book of business.

For the Excel expression `=A1^2^3`, equal-precedence powers associate from the left. A shared parser grouped them from the right. Both backends therefore computed $x^8$ where the workbook computed $x^6$. For $x=1$ the results agree. For $x=2$ they are 256 and 64, and for $x=3$ they are 6,561 and 729. Explicit parentheses in both directions supplied controls. In contrast to Table 1, observing the same output at a second input was sufficient.

**Table 4. Challenge results per backend, compiled Rust and generated Python reported separately with identical counts.**

| Parser | Rejected templates | Requests executed | Explicit exits | Matches | Silent discrepancies / numerical returns |
|---|---:|---:|---:|---:|---:|
| Original | 8/24 | 48/72 | 2 | 44 | 2/46 |
| Corrected | 8/24 | 48/72 | 2 | 46 | 0/46 |

The [native comparison](https://github.com/ferryhe/excel_to_act/pull/167) and [correction record](https://github.com/ferryhe/excel_to_act/pull/168) supply the Excel and compiled Rust evidence. We reran the corrected Python challenge. Fourteen templates matched on all three inputs. The two explicit exits involved division by zero and an invalid lookup. A downstream formula expecting an Excel error value would need more than an exit signal. The current [operator specification](../../../docs/design/operator_semantics.md) also restricts unparenthesised chains in comparisons and selector coordinates. Counting the two backends as independent replications would double-count one parsing fault.

## 5. Separating repair from assessment

### 5.1 A bounded demonstration

Ten source expressions were paired with Python candidates. Five candidates were deliberately altered and five were correct. A single agent received the expressions and editing constraints without numerical test values or feedback. We compared unchanged candidates, a rule replacing the rounding function alone and the saved response. Three input groups exercised each expression. The groups' boundary types were planned in advance, but the numerical values were selected after the response was available.

The reference used decimal arithmetic at 50 significant digits, including rounding half-cents away from zero. Candidate calculations used floating-point arithmetic. A template failed if any absolute difference exceeded $10^{-8}$. The scripts replay reviewed expressions without executing arbitrary response text.

**Table 5. Counts on the same ten synthetic templates.**

| Candidate | Failed templates | Failed observations | Seeded faults corrected | Previously correct templates broken |
|---|---:|---:|---:|---:|
| Unchanged | 5/10 | 10/30 | 0 | 0 |
| Rounding rule | 4/10 | 8/30 | 1 | 0 |
| Saved agent response | 0/10 | 0/30 | 5 | 0 |

The five changes addressed parentheses, discount timing, half-cent rounding, an inverted benefit limit and the population exposed to surrender. In input group B alone the rounding rule and the agent would have tied. Zero exposure, zero interest and a claim equal to its cap concealed other differences. The comparison demonstrates sensitivity to case selection. The narrow rule, post-response value selection and one recorded response preclude an estimate of the benefit of assisted repair in practice.

### 5.2 Resolving a disputed half-cent

An earlier third-party spreadsheet preview returned −1.12 for the Excel formula rounding −1.125 to two places. The decimal reference returned −1.13. We generated a fresh copy, opened it read-only in an isolated Windows Microsoft Excel 16.0 instance (build 20625), disabled events, macros and link updates, and rebuilt the dependency graph before each full calculation. We checked the 36 input values, the 30 source formulas and their unformatted results.

All 30 original results agreed with the decimal reference within the specified tolerance. Excel returned −1.13 at E21. Setting group A's surrender probability to zero changed closing exposure from 60 to 80 and surrenders from 20 to zero. The workbook withheld scoring against the stale snapshots. Restoring 25% restored all 30 original values. The [three readbacks](repair-excel-2027-01-01.json) establish how this workbook behaved. They do not constitute a second agent run or an independent decision about policy wording.

## 6. A paired study of independent review

The previous examples identify two competing explanations for improved detection. Reviewers may obtain better event observations, or they may interpret the same evidence more accurately when insulated from the generator. We propose the following design to separate them. No production detection rates have been collected under this design.

1. **Freeze candidates and judgements.** Group related workbooks, revisions and near-duplicate templates by source before allocation. Keep naturally occurring faults, historical regressions, seeded faults and correct controls separate. An actuarial panel outside both review processes labels agreement with the source and agreement with the business specification separately. Disputed cases remain visible.
2. **Cross two factors.** Compare reviewers with and without the generator's explanation at each of two observation levels, closing balances alone and expanded event records. Both receive the same original specification, test inputs and corresponding candidate outputs. Use isolated sessions, the same model and an equal budget. Withhold generated code and intermediate representations from the independent arm. A separate Excel-only comparison measures fidelity to the workbook.
3. **Measure detection before editing.** Require a correct location or rule for credit. Among $N_e$ confirmed faulty candidates, let $b$ be detected only by the independent reviewer, $c$ only by the shared reviewer and $d$ by neither. Report $(b-c)/N_e$ and the fraction of shared-review misses recovered, $b/(b+d)$. Leave zero denominators undefined. Count inconclusive outcomes separately and give no detection credit. Report false alarms on correct controls, elapsed time, calls and cost.
4. **Estimate repair effects separately.** On a separate holdout, compare the unchanged translator, a frozen rule set and the same rules plus an agent permitted to propose constrained edits. Report corrected workbooks minus newly broken workbooks divided by all eligible reference-complete workbooks. A refusal on valid input is a failure to deliver. Preserve paired outcomes when resampling by source and show individual source results when clusters are few.

If expanded observations help both reviewers equally and the independent reviewer gains nothing at a fixed observation level, the evidence would support changing the acceptance file. A benefit from independent interpretation would remain unestablished.

## 7. Limitations and conclusion

The examples concern synthetic data, one historical implementation family and one repair response. Separate code paths share researchers and may share assumptions. Neither the zero observed discrepancies after the parser fix nor the zero observed regressions after repair establishes low population risk.

A useful acceptance specification names a pair of plausible implementations that it must distinguish. In the power example, changing one input suffices. In the decrement example, no choice of input can make closing exposure informative. A reviewer needs an event-specific observation and an independent basis for deciding which event should occur first.

## Data and replication

The source baseline for the January review is [a550fd5](https://github.com/ferryhe/excel_to_act/tree/a550fd520c9a8e7974d63bd86b7cb0f2d3d992ec). From the repository root with the project environment active, use a new output directory for the repair exercise.

```sh
python -m tools.research.actuarial-series.reliability --probe
python -m tools.research.actuarial-series.repair --out ./validation-demo
```

The first command reads the historical counts and executes the current Python probe. Add `--rust` with a Rust compiler to run the generated Rust programs. The second command generates the workbook, a JSON reference and manual Excel instructions. It uses the recorded [prompt](repair-prompt.txt) and [response](repair-response.txt). For the Excel check, compare E8:E37 on the first sheet to the JSON decimal values in order, change E11 on the second sheet to zero and restore it to 0.25, fully recalculating at each step. The [exact enumeration](research-2027-01-01.zh-CN.md) uses only the Python standard library. The public materials contain no policyholder records.

**Use of AI.** AI assisted with literature retrieval, drafting, example construction and the execution and analysis of checks. The historical repair response in Section 5 is a separate experimental artefact. Authorship, funding and competing-interest declarations remain for the authors to confirm before submission.

## References

- Actuarial Standards Board (2019). [Modeling, ASOP No. 56](https://www.actuarialstandardsboard.org/asops/modeling-3/), §3.6.
- Almasi, M. M., Hemmati, H., Fraser, G., McMinn, P. and Benefelds, J. (2018). [Search-Based Detection of Deviation Failures in the Migration of Legacy Spreadsheet Applications](https://doi.org/10.1145/3213846.3213861). ISSTA.
- Arora, A., Seth, N., Heo, M. and Dave, N. (2026). [What the Trading Desk Knows: Knowledge and Practice Gaps in LLM Option Valuation](https://arxiv.org/abs/2612.47398v1). arXiv preprint.
- Barr, E. T., Harman, M., McMinn, P., Shahbaz, M. and Yoo, S. (2015). [The Oracle Problem in Software Testing: A Survey](https://doi.org/10.1109/TSE.2014.2372785). IEEE Transactions on Software Engineering, 41(5), 507–525.
- Gay, G., Staats, M., Whalen, M. and Heimdahl, M. P. E. (2015). [Automated Oracle Data Selection Support](https://doi.org/10.1109/TSE.2015.2436920). IEEE Transactions on Software Engineering, 41(11), 1119–1137.
- Xie, G. (2026). [ORPilot 0.2: Improving Modeling Reliability through Solution Validation and Retrieval Augmented Generation for Intermediate Representation](https://arxiv.org/abs/2612.45556v1). arXiv preprint.

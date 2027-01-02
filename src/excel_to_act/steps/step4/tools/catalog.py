from __future__ import annotations

from typing import Any

from excel_to_act.steps.conversion_workflow import review_tool_entries


def tool_catalog() -> dict[str, Any]:
    return {
        "schema_version": "step4.tools.v1",
        "tools": [
            {
                "name": "step4.agent",
                "command": "step4 agent",
                "outputs": ["Stage 4 generation contract"],
            },
            {
                "name": "step4.tools",
                "command": "step4 tools",
                "outputs": ["Stage 4 commands and limits"],
            },
            {
                "name": "workflow.recommend_execution",
                "command": "workflow recommend-execution --workflow DIR --request JSON",
                "python": "excel_to_act.steps.calculation_execution.recommend_execution",
                "mcp": "recommend_execution",
                "read_only": True,
                "schema_version": "step5.recommend_execution.v1",
                "outputs": [
                    "bound execution advice, resource and evidence limits, or structured refusal"
                ],
            },
            {
                "name": "workflow.batch",
                "command": "workflow batch --workflow DIR --engine python --workers N [--recommendation JSON]",
                "outputs": ["ordered CPU batch comparison and a receipt for an advised trial"],
            },
            {
                "name": "step4.capture_external",
                "command": "step4 capture-external --workflow DIR [--rate-file FILE]",
                "outputs": [
                    "catalog-derived binding for confirmed external vectors and source-bound external_inputs.json/.md"
                ],
            },
            {
                "name": "step4.discover",
                "command": "step4 discover --workflow DIR",
                "outputs": ["source-bound active-trace discovery for approved targets"],
            },
            {
                "name": "step4.plan",
                "command": "step4 plan --workflow DIR --implementation INPUT.json",
                "outputs": [
                    "fresh-trace projection",
                    "ontology operator bindings for v2 designs",
                    "compiler/schedule preflight",
                    "implementation_plan.json/.md",
                ],
            },
            {
                "name": "step4.generate",
                "command": "step4 generate --workflow DIR [--trace CURRENT_PREFLIGHT_TRACE.json] [--hybrid]",
                "outputs": [
                    "modular standalone Python bundle",
                    "bounded smoke evidence",
                    "generation_report.json/.md",
                ],
            },
            {
                "name": "step4.generate_ruby",
                "command": "step4 generate-ruby --workflow DIR --out NEW_DIR",
                "outputs": [
                    "standalone Ruby and frozen JSON requests for approved scalar CPU cases"
                ],
            },
            {
                "name": "step4.compile_ontology",
                "command": "step4 compile-ontology --ontology PORTABLE.json --out NEW_DIR",
                "outputs": ["standalone exploratory Python from one portable definition"],
            },
            *review_tool_entries(4),
        ],
        "limits": [
            "External capture, discovery, implementation planning, and generation require current Stage 3 approval.",
            "Python generation emits modular bundles only and requires a passing current semantic plan/check and implementation preflight; preflight does not approve or advance Stage 4.",
            "Ruby reads the same approved plan and bindings. It supports scalar arithmetic, comparisons, concatenation, lazy IF, IFERROR and IFNA, bounded SUM, and SUMPRODUCT of scalars and bounded direct rectangles.",
            "Normally omit --trace; if supplied, it must name the exact latest passing Stage 4 discovery trace bound by the current implementation preflight. Stage 3 traces and older discovery revisions are rejected.",
            "External capture derives vector IDs, finite ranges, shapes, and the shared key axis from the confirmed catalog and semantic cut; callers cannot override ranges.",
            "For a saved scenario with no external inputs, start with step4 discover and set binding.external_capture_sha256 to null. The confirmed catalog, static candidate trace and semantic plan must agree.",
            "For declared external vectors, run step4 capture-external before discovery. Use --rate-file FILE for separately supplied age-aligned vectors. Stage 5 independently checks the selected external boundary, shared keys and downstream calculation.",
            "Use workbook-defined names with logical variable bindings for generated targets. A cell or region selected for static analysis alone does not supply a runtime name.",
            "Discovery uses formula text and literal source values; it does not call native Excel or read formula caches.",
            "The captured vectors are a separate formula-derived external input ledger, never raw source values or cache values.",
            "Only targets and scenarios in the approved Stage 3 design are discovered and emitted.",
            "Generated code uses standard-library helpers and separate raw and external input ledgers.",
            "A generated bundle exposes model.py --inputs REQUEST.json only when the current Step 3 interface has a complete approved fixed-trace support domain. REQUEST.json contains logical inputs and same-request external_data; model.py without --inputs retains the saved scenario.",
            "Unsupported active formulas, unresolved references, cycles, or unbound inputs block generation.",
            "This is not a general Excel compiler or GPU implementation.",
        ],
    }

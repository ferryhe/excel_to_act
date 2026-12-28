"""Call unmodified modelx code from the already verified private model copy."""

from time import perf_counter

import numpy as np

from .assets import FIELDS, MODEL, SIZE


class Upstream:
    def __init__(self, cluster):
        import modelx

        self.model = modelx.read_model(cluster / MODEL)
        if self.model.Projection.disc_rate_ann != 0.03:
            raise ValueError("Unexpected upstream discount rate")

    def call(self, cases):
        start = perf_counter()
        values = np.empty((len(cases), SIZE, len(FIELDS)))
        ids = np.empty((len(cases), SIZE), dtype=np.int64)
        fields, case_times = [], []
        result_time = 0.0
        for s, (_, lapse, mortality) in enumerate(cases):
            projection = self.model.Projection[lapse, mortality]
            started = perf_counter()
            cashflow, pv = projection.net_cf_annual(), projection.result_pv()
            case_times.append(perf_counter() - started)
            started = perf_counter()
            if not cashflow.index.equals(pv.index) or cashflow.index.name != "policy_id":
                raise ValueError("Upstream cashflow and PV indexes differ")
            ids[s] = cashflow.index.to_numpy()
            fields.append(tuple(cashflow.columns.tolist() + pv.columns.tolist()))
            at = len(cashflow.columns)
            values[s, :, :at] = cashflow.to_numpy(copy=False)
            values[s, :, at:] = pv.to_numpy(copy=False)
            del cashflow, pv
            result_time += perf_counter() - started
            projection.clear_cells()
        return (values, ids, cases, tuple(fields)), {
            "compute_s": sum(case_times), "compute_per_scenario_s": case_times, "result_s": result_time,
            "upstream_overhead_s": max(0, perf_counter() - start - sum(case_times) - result_time),
        }

    def cache_probe(self, cases):
        times = []
        for _, lapse, mortality in cases:
            projection = self.model.Projection[lapse, mortality]
            cashflow, pv = projection.net_cf_annual(), projection.result_pv()
            start = perf_counter()
            cached_cf, cached_pv = projection.net_cf_annual(), projection.result_pv()
            times.append(perf_counter() - start)
            if cashflow is not cached_cf or pv is not cached_pv:
                raise RuntimeError("Upstream cache did not return the existing frames")
            del cashflow, pv, cached_cf, cached_pv
            projection.clear_cells()
        return times

    def close(self):
        self.model.close()

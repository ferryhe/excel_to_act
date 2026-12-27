"""Run a checked, numeric term-life partition on a real float64 CUDA device."""

import time

from design import PERIODS, TARGETS


class CudaBatch:
    def __init__(self, device):
        t = time.perf_counter()
        from psutil import Process

        self.process = Process()
        self.observer_setup_seconds = time.perf_counter() - t
        t = time.perf_counter()
        import torch

        self.import_seconds = time.perf_counter() - t
        torch.set_num_threads(1)
        torch.set_num_interop_threads(1)
        self.torch = torch
        self.device = torch.device(device)
        t = time.perf_counter()
        if self.device.type != 'cuda' or not torch.cuda.is_available():
            raise RuntimeError('This path requires a real CUDA device. CPU fallback is disabled.')
        torch.cuda.init()
        torch.cuda.set_device(self.device)
        torch.cuda.synchronize(self.device)
        self.name = torch.cuda.get_device_name(self.device)
        self.capability = list(torch.cuda.get_device_capability(self.device))
        self.device_init_seconds = time.perf_counter() - t

    def run(self, requests, api_start):
        torch, device = self.torch, self.device
        torch.cuda.reset_peak_memory_stats(device)
        t = time.perf_counter()
        inputs = [request['inputs'] for request in requests]
        host_rates = torch.tensor([[row['mortality_rate']['values'], row['discount_rate']['values']]
                                   for row in inputs], dtype=torch.float64)
        host_policy = torch.tensor([[row['age']['values'], row['term']['values']] for row in inputs],
                                   dtype=torch.float64)
        setup_seconds = time.perf_counter() - t
        events = [torch.cuda.Event(enable_timing=True) for _ in range(4)]
        events[0].record()
        rates, policy = host_rates.to(device), host_policy.to(device)
        events[1].record()
        period = torch.arange(1, PERIODS + 1, dtype=torch.float64, device=device)
        active = period <= policy[:, 1:2]
        age_attained = (policy[:, :1] + period) - 1
        mortality = rates[:, 0, :] * active
        phase = active.to(torch.float64) + (period == policy[:, 1:2])
        opening_arm = torch.where(period == 1, torch.ones_like(period), torch.full_like(period, 2))
        opening_arm = opening_arm.expand_as(mortality).contiguous()
        discount = (1 + rates[:, 1, :]).pow(period)
        transfer = torch.stack((mortality, discount), dim=1)
        if any(tensor.device != rates.device or tensor.dtype != torch.float64
               for tensor in (age_attained, mortality, phase, opening_arm, discount, transfer)):
            raise RuntimeError('CUDA calculation left the expected device or binary64 domain')
        events[2].record()
        # Copy asynchronously into pinned memory so D2H and explicit waiting can be observed separately.
        output = torch.empty(transfer.shape, dtype=torch.float64, pin_memory=True)
        output.copy_(transfer, non_blocking=True)
        events[3].record()
        t = time.perf_counter()
        events[3].synchronize()
        sync_seconds = time.perf_counter() - t
        intervals = [left.elapsed_time(right) / 1000 for left, right in zip(events, events[1:])]
        t = time.perf_counter()
        host = output.tolist()
        unpack_seconds = time.perf_counter() - t
        t = time.perf_counter()
        memory = {'pid': self.process.pid, 'bytes': self.process.memory_info().rss,
                  'offset_seconds': t - api_start, 'seconds': time.perf_counter() - t}
        t = time.perf_counter()
        values = [host_case(policy, mortality, discount)
                  for policy, (mortality, discount) in zip(inputs, host, strict=True)]
        host_seconds = time.perf_counter() - t
        t = time.perf_counter()
        names = sorted(TARGETS)
        rows = [{'case_id': request['case_id'], 'targets': [(name, result[name]) for name in names]}
                for request, result in zip(requests, values, strict=True)]
        result_pack_seconds = time.perf_counter() - t
        return rows, {'device': str(device), 'device_name': self.name, 'capability': self.capability,
                      'torch': torch.__version__, 'cuda_runtime': torch.version.cuda, 'dtype': 'float64',
                      'lanes': len(requests) * PERIODS, 'gpu_full_formula_values': len(requests) * PERIODS * 4,
                      'gpu_recomputed_full_formulas': (len(requests) * 3 + 1) * PERIODS,
                      'gpu_discount_denominators': len(requests) * PERIODS,
                      'h2d_bytes': host_rates.nbytes + host_policy.nbytes, 'd2h_bytes': output.nbytes,
                      'host_pack_seconds': setup_seconds, 'host_unpack_seconds': unpack_seconds,
                      'h2d_event_seconds': intervals[0], 'gpu_event_seconds': intervals[1],
                      'd2h_event_seconds': intervals[2], 'host_sync_seconds': sync_seconds,
                      'host_compute_seconds': host_seconds, 'result_pack_seconds': result_pack_seconds,
                      'host_memory_sample': memory,
                      'peak_allocated_bytes': torch.cuda.max_memory_allocated(device),
                      'peak_reserved_bytes': torch.cuda.max_memory_reserved(device)}


def host_case(inputs, mortality, discount):
    term, face, initial, premium_rate, lapse_rates = (inputs[key]['values'] for key in
        ('term', 'face', 'initial', 'premium_rate', 'lapse_rate'))
    premium = face * premium_rate
    closing = total_premiums = total_claims = total_net = total_pv = 0.0
    for index, (mortality_rate, lapse_rate, denominator) in enumerate(
            zip(mortality, lapse_rates, discount, strict=True), 1):
        opening = (initial * (index == 1) + closing * (index != 1)) * (index <= term)
        deaths = opening * mortality_rate
        lapses = (opening - deaths) * lapse_rate
        maturity = (opening - deaths - lapses) * (index == term)
        closing = opening - deaths - lapses - maturity
        premiums = opening * premium
        claims = deaths * face
        net = premiums - claims
        total_premiums += premiums
        total_claims += claims
        total_net += net
        total_pv += net / denominator
    return {'final_in_force': closing, 'premium_per_policy': premium, 'total_claims': total_claims,
            'total_net_cashflow': total_net, 'total_premiums': total_premiums, 'total_pv': total_pv}

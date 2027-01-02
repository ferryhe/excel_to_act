//! #159 ordering over verified positions and independent request profiles.
use super::*;
use crate::{Profile, PROFILE_WIDTH, GROUP_ENDS};
use std::cmp::Reverse;

fn work(profiles: &[Profile], lanes: &[usize]) -> usize {
    (0..PROFILE_WIDTH).map(|i| lanes.iter().map(|&p| profiles[p].shape[i]).max().unwrap_or(0)).sum()
}

// A partially occupied warp cannot continue in the next kernel launch.
fn warps(order: &[usize], capacity: usize, warp: usize) -> impl Iterator<Item = &[usize]> {
    order.chunks(capacity).flat_map(move |part| part.chunks(warp))
}

fn neighbors(profiles: &[Profile], order: &[usize], capacity: usize, warp: usize) -> usize {
    warps(order, capacity, warp).map(|lanes| lanes.windows(2)
        .filter(|pair| profiles[pair[0]].policy == profiles[pair[1]].policy).count()).sum()
}

fn permutation(layout: &str, profiles: &[Profile], capacity: usize, warp: usize, stats: &mut Stats) -> Vec<usize> {
    let original: Vec<_> = (0..profiles.len()).collect();
    if matches!(layout, "original" | "bounded") || profiles.len() <= warp.min(capacity)
        || profiles.iter().all(|p| p.shape == profiles[0].shape) {
        return original;
    }
    let by_length = |&p: &usize| Reverse(profiles[p].shape.iter().sum::<usize>());
    let mut proposed = original.clone();
    if layout == "policy" {
        proposed.sort_by_key(|&p| profiles[p].policy);
        if neighbors(profiles, &proposed, capacity, warp) <= neighbors(profiles, &original, capacity, warp) {
            return original;
        }
    } else if layout == "combined" {
        let mut groups = BTreeMap::<u64, Vec<usize>>::new();
        for (i, p) in profiles.iter().enumerate() { groups.entry(p.policy).or_default().push(i); }
        let mut full = Vec::new();
        let mut tail = Vec::new();
        for positions in groups.values() {
            let mut chunks = positions.chunks_exact(warp);
            full.extend(chunks.by_ref());
            tail.extend_from_slice(chunks.remainder());
        }
        full.sort_by_key(|lanes| (Reverse(work(profiles, lanes)), groups[&profiles[lanes[0]].policy][0]));
        tail.sort_by_key(|&p| (by_length(&p), p));
        proposed.clear();
        for lanes in full { proposed.extend_from_slice(lanes); }
        proposed.extend(tail);
    } else {
        proposed.sort_by_key(by_length);
    }
    let total = |order: &[usize]| warps(order, capacity, warp).fold((0usize, 0usize),
        |(cost, count), lanes| (cost + work(profiles, lanes), count + 1));
    let (before, count) = total(&original);
    let (after, _) = total(&proposed);
    if before > 0 && before.saturating_sub(after) * count >= before {
        stats.add("saved_warp_periods", before - after);
        return proposed;
    }
    original
}

fn validate(order: &[usize], count: usize) -> Outcome<()> {
    let mut seen = vec![false; count];
    if order.len() != count || order.iter().any(|&i| i >= count || std::mem::replace(&mut seen[i], true)) {
        return Err("invalid CUDA request permutation".into());
    }
    Ok(())
}

#[derive(Default)]
pub(super) struct Prepared {
    inputs: Vec<[f64; INPUT_WIDTH]>,
    profiles: Vec<Profile>,
    order: Vec<usize>,
}

pub(super) fn diagnose(selectors: &[u64], first: usize, stats: &mut Stats, cut: Option<bool>) -> Outcome<()> {
    for (i, &selector) in selectors.iter().enumerate() {
        locate(stats, first, i, selector);
        let row = if cut.is_some() { calculate_segmented(selector, false, None).0 }
            else { calculate_cpu(selector) };
        finite(&row)?;
    }
    Ok(())
}

impl Prepared {
    pub fn prepare(&mut self, scope: &Optimization, selectors: &[u64], first: usize,
                   rows: &mut Vec<Row>, stats: &mut Stats, options: &Options,
                   warp: usize, capacity: usize) -> Outcome<()> {
        let tick = Instant::now();
        let layout = options.layout.as_deref();
        self.inputs.reserve_exact(selectors.len());
        if layout.is_some() { self.profiles.reserve_exact(selectors.len()); }
        let routed = catch_unwind(AssertUnwindSafe(|| {
            for (i, &selector) in selectors.iter().enumerate() {
                locate(stats, first, i, selector);
                let (row, input, profile) = scope.route(selector, layout.is_some());
                if input.iter().any(|value| !value.is_finite()) { return Err("non-finite CUDA route input"); }
                rows.push(row);
                self.inputs.push(input);
                if let Some(profile) = profile { self.profiles.push(profile); }
            }
            Ok(())
        }));
        if !matches!(routed, Ok(Ok(()))) {
            diagnose(&selectors[..=rows.len()], first, stats, options.segment_cut())?;
            match routed { Ok(result) => result?, Err(error) => std::panic::resume_unwind(error) }
        }
        stats.time("pack_ns", tick);
        if let Some(layout) = layout {
            let tick = Instant::now();
            self.order = permutation(layout, &self.profiles, capacity, warp, stats);
            validate(&self.order, selectors.len())?;
            stats.add("adjacent_same_policy", neighbors(&self.profiles, &self.order, capacity, warp));
            for (lane, &position) in self.order.iter().enumerate() {
                stats.add("reordered_rows", usize::from(lane != position));
                stats.add("cross_shard_rows", usize::from(lane / capacity != position / capacity));
            }
            stats.time("layout_ns", tick);
        } else if !cfg!(target_os = "linux") || selectors.len() > capacity {
            self.order = (0..selectors.len()).collect();
        }
        Ok(())
    }

    pub fn submit(&self, session: &mut Session, options: &Options, selectors: &[u64], first: usize,
                  capacity: usize, rows: &mut [Row], stats: &mut Stats) -> Outcome<()> {
        stats.failure_phase = "validation";
        let image = options.image();
        let cut = options.segment_cut();
        let device = session.device.as_mut().ok_or("CUDA device disconnected")?;
        let width = TARGETS.len() + 1 + 2 * usize::from(cut.is_some());
        let bounded = options.group_cut();
        let direct = options.layout.is_none() && selectors.len() <= capacity;
        let contiguous = cfg!(target_os = "linux") && direct;
        if self.inputs.len() != selectors.len() || !contiguous && self.order.len() != selectors.len() {
            return Err("invalid CUDA input dimensions or request permutation".into());
        }
        let mut restored = if direct { Vec::new() } else { vec![f64::NAN; selectors.len() * width] };
        let mut writeback = |capacity, generation, result: (u64, &[f64]), stats: &mut Stats| -> Outcome<()> {
            let tick = Instant::now();
            collect(rows, selectors, TARGETS, first, capacity, generation, result, stats, cut,
                    |selector| { let _ = if cut.is_some() { calculate_segmented(selector, false, None).0 }
                                         else { calculate_cpu(selector) }; })?;
            if cut.is_none() {
                let total = PERIOD_GROUP_MEMBERS.unwrap_or(0) * selectors.len();
                stats.add("processed_group_periods", total - stats.get("omitted_group_periods"));
            }
            stats.time("writeback_ns", tick);
            stats.add("device_rows", selectors.len());
            stats.add("writeback_rows", selectors.len());
            stats.add("writeback_cells", selectors.len() * TARGETS.len());
            Ok(())
        };
        let mut last = None;
        for start in (0..selectors.len()).step_by(capacity) {
            let part = start..(start + capacity).min(selectors.len());
            options.check_cancel()?;
            locate(stats, first, 0, selectors[0]);
            let tick = Instant::now();
            let generation = session.generation.checked_add(1).filter(|&id| id < 1 << 53)
                .ok_or("CUDA generation overflow")?;
            session.generation = generation;
            let packed = &mut session.packed;
            packed.clear();
            packed.extend_from_slice(image.constants);
            packed.push(part.len() as f64);
            if let Some(enabled) = cut { packed.push(f64::from(enabled)); }
            if options.layout.is_some() { packed.push(generation as f64); }
            if contiguous {
                packed.extend_from_slice(self.inputs.as_flattened());
            } else {
                for &i in &self.order[part.clone()] {
                    packed.extend(self.inputs[i]);
                    if options.layout.is_some() && cut.is_none() {
                        packed.extend_from_slice(if bounded { &self.profiles[i].bounds } else { GROUP_ENDS });
                    }
                }
            }
            packed.resize(image.fixed() / 8 + capacity * image.input, 0.0);
            stats.time("gather_ns", tick);
            let (ticket, data) = device.execute(packed, capacity, part.len(), generation, stats)?;
            stats.failure_phase = "validation";
            if ticket != generation || data.len() != capacity * image.output {
                return Err("incomplete or stale CUDA execution".into());
            }
            if direct {
                // The single download already has the original order and collect's lane width.
                stats.add("padded_rows", capacity - part.len());
                stats.add("shards", 1);
                return writeback(capacity, generation, (ticket, data), stats);
            }
            last = Some(ticket);
            let tick = Instant::now();
            for (&i, lane) in self.order[part.clone()].iter().zip(data.chunks_exact(image.output)) {
                let target = i * width;
                if options.layout.is_some() {
                    let stamp = if cut.is_some() { width } else { TARGETS.len() + 1 };
                    if lane[stamp] != generation as f64 { return Err("stale CUDA layout ticket".into()); }
                    if cut.is_none() {
                        let expected = if bounded {
                            GROUP_ENDS.iter().zip(self.profiles[i].bounds).map(|(end, bound)| (end - bound) as usize).sum()
                        } else { 0 };
                        if lane[stamp + 1] != expected as f64 { return Err("invalid CUDA group work".into()); }
                        stats.add("omitted_group_periods", expected);
                    }
                }
                restored[target..target + width].copy_from_slice(&lane[..width]);
            }
            stats.time("scatter_ns", tick);
            stats.add("padded_rows", capacity - part.len());
            stats.add("shards", 1);
        }
        writeback(selectors.len(), session.generation,
                  (last.ok_or("empty CUDA execution")?, &restored), stats)
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn partial_warps_end_at_the_launch_boundary() {
        let order: Vec<_> = (0..150).collect();
        let counts = |capacity| super::warps(&order, capacity, 32).map(<[usize]>::len).collect::<Vec<_>>();
        assert_eq!(counts(75), [32, 32, 11, 32, 32, 11]);
        assert_eq!(counts(128), [32, 32, 32, 32, 22]);
    }

    #[test]
    fn reject_broken_inverse() {
        assert!(super::validate(&[2, 2, 0], 3).is_err());
        assert!(super::validate(&[0, 1, 3], 3).is_err());
        assert!(super::validate(&[0, 1], 3).is_err());
        super::validate(&[2, 0, 1], 3).unwrap();
    }
}

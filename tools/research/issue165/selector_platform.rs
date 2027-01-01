//! One native process. Threads share its hard limit and the same observed peaks.
use super::*;

#[derive(Default)]
pub(super) struct Resources {
    pub parallelism: Option<usize>,
    pub affinity: Option<String>,
    pub threads: Option<usize>,
    pub rss: Option<u64>,
    pub address: Option<u64>,
    pub commit: Option<u64>,
    pub peak_commit: Option<u64>,
    pub job_peak: Option<u64>,
    pub hidden_job: bool,
    #[cfg(windows)]
    job_cpu_cap: Option<usize>,
    #[cfg(windows)]
    current_rss: Option<u64>,
    #[cfg(windows)]
    working_set_limit: Option<u64>,
    #[cfg(windows)]
    working_set_unavailable: bool,
    #[cfg(windows)]
    job_working_set_max: Option<usize>,
}

impl Resources {
    pub fn record(&self, fields: &mut String, active: Option<usize>, sample_threads: bool) {
        let mut missing = Vec::new();
        for (key, value, expected) in [
            ("effective_cpus", self.parallelism.map(|v| v as u64), true),
            ("threads", active.or(self.threads).map(|v| v as u64), true),
            ("peak_rss_bytes", self.rss, true),
            #[cfg(windows)]
            ("current_rss_bytes", self.current_rss, true),
            #[cfg(windows)]
            ("working_set_limit_bytes", self.working_set_limit, self.working_set_unavailable),
            ("peak_address_space_bytes", self.address, cfg!(target_os = "linux")),
            ("private_commit_bytes", self.commit, cfg!(windows)),
            ("peak_private_commit_bytes", self.peak_commit, cfg!(windows)),
            ("job_peak_commit_bytes", self.job_peak, false),
        ] {
            if expected && value.is_none() { missing.push(key); }
            fields.push_str(&format!(",\"{key}\":{}", optional_number(value)));
        }
        if self.affinity.is_none() { missing.push("cpu_affinity"); }
        #[cfg(windows)]
        windows::record_outer_job(fields, &mut missing);
        let reason = if missing.is_empty() { "null" }
            else if self.hidden_job && !sample_threads { r#""outer Job hidden by nested Job, default CPU threads not sampled""# }
            else if self.hidden_job { r#""outer Job hidden by nested Job""# }
            else if !sample_threads { r#""default serial CPU process threads not sampled""# }
            else { r#""platform observation unavailable""# };
        fields.push_str(&format!(
            r#","cpu_affinity":{},"unobserved":{missing:?},"observation_error":{reason},"tree_coverage":"single_process_no_children","peak_source":"os_process_lifetime_bytes""#,
            self.affinity.as_deref().map_or("null".to_owned(), quoted),
        ));
    }
}

#[cfg(not(windows))]
pub(super) fn resources(_: bool) -> Resources {
    let status = fs::read_to_string("/proc/self/status").unwrap_or_default();
    let value = |key| status.lines().filter_map(|line| line.split_once(':'))
        .find_map(|(name, value)| (name == key).then(|| value.trim()));
    let bytes = |key| value(key)?.split_whitespace().next()?.parse::<u64>().ok()?.checked_mul(1024);
    Resources {
        parallelism: std::thread::available_parallelism().ok().map(usize::from),
        affinity: value("Cpus_allowed_list").map(str::to_owned),
        threads: value("Threads").and_then(|v| v.parse().ok()),
        rss: bytes("VmHWM"), address: bytes("VmPeak"), ..Resources::default()
    }
}

#[cfg(not(windows))]
pub(super) fn enforce(bytes: u64, _: &resource_budget::Snapshot) -> io::Result<u64> {
    resource_budget::enforce_address_space(bytes)
}

#[cfg(not(windows))]
pub(super) fn snapshot(stats: &mut Stats, options: &Options) -> Outcome<resource_budget::Snapshot> {
    #[cfg(target_os = "linux")]
    if stats.get("resource_checks") > 0 && options.mode == "require-device" && options.variant == "full"
        && !options.trace_schedule() && options.memory.is_none()
    {
        return Ok(resource_budget::linux_window_snapshot());
    }
    Ok(resource_budget::snapshot())
}

#[cfg(windows)]
pub(super) use windows::{resources, enforce, snapshot, check_working_set};

#[cfg(windows)]
mod windows {
    use super::*;
    use std::ffi::c_void;
    use std::mem::{size_of, zeroed};
    use std::ptr::null_mut;
    type Handle = *mut c_void;
    #[repr(C)]
    struct Basic {
        times: [i64; 2], flags: u32, min_ws: usize, max_ws: usize, active: u32,
        affinity: usize, priority: u32, schedule: u32,
    }
    #[repr(C)]
    struct Limits {
        basic: Basic, io: [u64; 6], process: usize, job: usize, peak_process: usize, peak_job: usize,
    }
    #[repr(C)]
    struct Counters {
        size: u32, faults: u32, rss_peak: usize, rss: usize, pools: [usize; 4],
        commit: usize, peak_commit: usize, private: usize,
    }
    #[link(name = "kernel32")]
    extern "system" {
        fn GetCurrentProcess() -> Handle;
        fn GetProcessAffinityMask(process: Handle, mask: *mut usize, system: *mut usize) -> i32;
        fn K32GetProcessMemoryInfo(process: Handle, counters: *mut Counters, size: u32) -> i32;
        fn GetProcessWorkingSetSizeEx(process: Handle, min: *mut usize, max: *mut usize, flags: *mut u32) -> i32;
        fn SetProcessWorkingSetSizeEx(process: Handle, min: usize, max: usize, flags: u32) -> i32;
        fn IsProcessInJob(process: Handle, job: Handle, result: *mut i32) -> i32;
        fn CreateJobObjectW(attributes: Handle, name: *const u16) -> Handle;
        fn SetInformationJobObject(job: Handle, class: i32, data: *const Limits, size: u32) -> i32;
        fn AssignProcessToJobObject(job: Handle, process: Handle) -> i32;
        fn QueryInformationJobObject(job: Handle, class: i32, data: Handle, size: u32, len: *mut u32) -> i32;
        fn CloseHandle(handle: Handle) -> i32;
    }

    const HARD_WS_MIN: u32 = 1;
    const HARD_WS_MAX: u32 = 4;

    fn working_set() -> io::Result<(usize, usize, u32)> {
        let (mut min, mut max, mut flags) = (0, 0, 0);
        if unsafe { GetProcessWorkingSetSizeEx(GetCurrentProcess(), &mut min, &mut max, &mut flags) } == 0 {
            return Err(io::Error::last_os_error());
        }
        Ok((min, max, flags))
    }

    fn memory() -> Resources {
        let mut result = Resources::default();
        unsafe {
            let mut counters: Counters = zeroed();
            if K32GetProcessMemoryInfo(GetCurrentProcess(), &mut counters, size_of::<Counters>() as u32) != 0 {
                result.rss = Some(counters.rss_peak as u64);
                result.current_rss = Some(counters.rss as u64);
                result.commit = Some(counters.private as u64);
                result.peak_commit = Some(counters.peak_commit as u64);
            }
        }
        match working_set() {
            Ok((_, max, flags)) if flags & HARD_WS_MAX != 0 => result.working_set_limit = Some(max as u64),
            Ok(_) => (),
            Err(_) => result.working_set_unavailable = true,
        }
        result
    }

    impl Resources {
        pub fn check_working_set(&self, stats: &mut Stats, options: &Options) -> Outcome<()> {
            let Some(requested) = options.memory else { return Ok(()); };
            let Some((current, peak)) = self.current_rss.zip(self.rss).filter(|&(n, p)| n > 0 && p >= n) else {
                stats.observation_missing = true;
                return Err("selector memory budget: Windows working set counters unavailable".into());
            };
            if self.working_set_unavailable ||
                stats.hard_limit.is_some() && self.working_set_limit.is_none_or(|max| max == 0 || max > requested)
            {
                stats.observation_missing = self.working_set_limit.is_none();
                return Err("selector memory budget: Windows hard working set maximum unavailable or too high".into());
            }
            let limit = self.working_set_limit.unwrap_or(requested).min(requested);
            if current > limit || peak > limit {
                return Err(format!("selector memory budget exceeded by Windows working set: current={current} peak={peak} limit={limit}").into());
            }
            Ok(())
        }
    }

    pub fn check_working_set(stats: &mut Stats, options: &Options) -> Outcome<()> {
        if options.memory.is_some() { memory().check_working_set(stats, options)?; }
        Ok(())
    }

    #[test]
    fn checked_rss_is_independent_of_private_commit() {
        let options = Options::parse(["cpu", "full", "trial", "1", "100000", "--memory-bytes", "8192", "requests"]
            .into_iter().map(OsString::from)).unwrap();
        let mut stats = Stats { hard_limit: Some(8192), ..Stats::default() };
        let mut sample = Resources {
            current_rss: Some(4096), rss: Some(8192), working_set_limit: Some(8192),
            commit: Some(8192), ..Resources::default()
        };
        sample.check_working_set(&mut stats, &options).unwrap();
        sample.rss = Some(12288);
        assert!(sample.check_working_set(&mut stats, &options).is_err());
        sample.rss = Some(8192);
        sample.working_set_limit = Some(4096);
        assert!(sample.check_working_set(&mut stats, &options).is_err());
        sample.current_rss = Some(8192);
        assert!(sample.check_working_set(&mut stats, &options).is_err());
        sample.working_set_limit = Some(16384);
        assert!(sample.check_working_set(&mut stats, &options).is_err());
        sample.working_set_limit = Some(8192);
        sample.current_rss = None;
        assert!(sample.check_working_set(&mut stats, &options).is_err());
        assert!(stats.observation_missing);
    }

    pub fn resources(sample_threads: bool) -> Resources {
        let mut result = memory();
        unsafe {
            let process = GetCurrentProcess();
            let (mut mask, mut system) = (0usize, 0usize);
            if GetProcessAffinityMask(process, &mut mask, &mut system) != 0 && mask != 0 {
                result.affinity = Some((0..usize::BITS).filter(|i| mask & (1usize << i) != 0)
                    .map(|i| i.to_string()).collect::<Vec<_>>().join(","));
                result.parallelism = std::thread::available_parallelism().ok()
                    .map(|v| v.get().min(mask.count_ones() as usize));
            }
            let mut in_job = 0;
            if IsProcessInJob(process, null_mut(), &mut in_job) == 0 {
                result.parallelism = None;
            } else if in_job != 0 {
                let mut limits: Limits = zeroed();
                if QueryInformationJobObject(null_mut(), 9, (&mut limits as *mut Limits).cast(),
                                             size_of::<Limits>() as u32, null_mut()) != 0 {
                    result.job_peak = Some(limits.peak_job as u64);
                    if limits.basic.flags & 1 != 0 { result.job_working_set_max = Some(limits.basic.max_ws); }
                }
                let mut rate = [0u32; 2];
                if QueryInformationJobObject(null_mut(), 15, rate.as_mut_ptr().cast(), 8, null_mut()) == 0 {
                    result.parallelism = None;
                } else if rate[0] & 1 != 0 && rate[0] & (4 | 16) != 0 {
                    let max = if rate[0] & 16 != 0 { rate[1] >> 16 } else { rate[1] };
                    let cap = (system.count_ones() * max / 10000).max(1) as usize;
                    result.job_cpu_cap = Some(cap);
                    result.parallelism = result.parallelism.map(|v| v.min(cap));
                }
            }
            if let Some(outer) = OUTER_JOB.get() {
                result.hidden_job = true;
                if let Some(cap) = outer.cpu {
                    result.parallelism = result.parallelism.map(|n| n.min(cap));
                }
            }
            // ProcessBasicInformation does not expose thread count. Use the stable Toolhelp snapshot.
            if sample_threads { result.threads = threads(); }
        }
        result
    }

    unsafe fn threads() -> Option<usize> {
        #[link(name = "kernel32")]
        extern "system" {
            fn CreateToolhelp32Snapshot(flags: u32, pid: u32) -> Handle;
            fn Thread32First(snapshot: Handle, entry: *mut u32) -> i32;
            fn Thread32Next(snapshot: Handle, entry: *mut u32) -> i32;
        }
        let snapshot = CreateToolhelp32Snapshot(4, 0);
        if snapshot as isize == -1 { return None; }
        let mut entry = [28u32; 7];
        let mut ok = Thread32First(snapshot, entry.as_mut_ptr());
        let mut count = 0;
        while ok != 0 {
            count += usize::from(entry[3] == std::process::id());
            entry[0] = 28;
            ok = Thread32Next(snapshot, entry.as_mut_ptr());
        }
        CloseHandle(snapshot);
        (count > 0).then_some(count)
    }

    // QueryInformationJobObject(NULL, ...) only sees the immediate Job. Membership
    // lasts for the whole process, including every subsequent resident batch.
    struct OuterJob {
        cpu: Option<usize>,
        process: Option<(u64, u64)>,
        job: Option<(u64, u64)>,
        commit: u64,
    }
    static OUTER_JOB: std::sync::OnceLock<OuterJob> = std::sync::OnceLock::new();

    impl OuterJob {
        fn ceiling(&self) -> u64 {
            let aggregate = self.job.map_or(u64::MAX, |(used, limit)|
                self.commit.saturating_add(limit.saturating_sub(used)));
            aggregate.min(self.process.map_or(u64::MAX, |(_, limit)| limit))
        }
    }

    pub(super) fn record_outer_job(fields: &mut String, missing: &mut Vec<&'static str>) {
        let Some(outer) = OUTER_JOB.get() else { return; };
        if outer.cpu.is_some() { missing.push("outer_job_cpu_rate"); }
        if outer.process.is_some() { missing.push("outer_job_process_commit"); }
        if outer.job.is_some() { missing.push("outer_job_private_commit"); }
        let pair = |p: Option<(u64, u64)>| p.map_or("null".into(), |(used, limit)| format!("[{used},{limit}]"));
        fields.push_str(&format!(
            r#","outer_job_at_start":{{"cpu_cap":{},"accounted_bytes":{},"job_process_commit":{},"job_private_commit":{}}}"#,
            optional_number(outer.cpu.map(|v| v as u64)), outer.commit, pair(outer.process), pair(outer.job)));
    }

    fn job_limit(snapshot: &resource_budget::Snapshot) -> Option<u64> {
        ["job_process_commit", "job_private_commit"].iter()
            .filter_map(|name| snapshot.limits.get(*name).map(|&(_, limit)| limit)).min()
    }

    pub fn snapshot(stats: &mut Stats, options: &Options) -> Outcome<resource_budget::Snapshot> {
        let mut snapshot = resource_budget::snapshot();
        if stats.hard_limit.is_some() {
            check_working_set(stats, options)?;
            // A caller-owned limit can change. Never continue under a vanished or
            // loosened hard cap unless it still enforces the requested budget.
            stats.hard_limit = job_limit(&snapshot);
            if stats.hard_limit.is_none_or(|limit| Some(limit) > options.memory) {
                snapshot.unknown.push("windows_job_hard_limit");
            }
        }
        if let (Some(outer), Some(used)) = (OUTER_JOB.get(), snapshot.accounted) {
            if outer.job.is_some() || outer.process.is_some() {
                snapshot.limits.insert("outer_job_start_commit_ceiling".into(), (used, outer.ceiling()));
            }
        }
        Ok(snapshot)
    }

    pub fn enforce(bytes: u64, snapshot: &resource_budget::Snapshot) -> io::Result<u64> {
        // Job memory limits cover commit only. Bound resident pages independently,
        // retaining any stricter hard maximum and the process's existing minimum.
        let (min, max, flags) = working_set()?;
        let prior = resources(false);
        let requested = usize::try_from(bytes).map_err(io::Error::other)?
            .min(prior.job_working_set_max.unwrap_or(usize::MAX));
        let target = if flags & HARD_WS_MAX != 0 { requested.min(max) } else { requested };
        // Joining a Job can clear the process's hard flags. Check again after assignment.
        let commit = enforce_commit(bytes, snapshot, &prior)?;
        let (_, active, active_flags) = working_set()?;
        if active_flags & HARD_WS_MAX == 0 || active > target {
            let hard = HARD_WS_MAX | (flags & HARD_WS_MIN);
            if unsafe { SetProcessWorkingSetSizeEx(GetCurrentProcess(), min, target, hard) } == 0 {
                return Err(io::Error::other(format!("cannot set Windows working set maximum: {}", io::Error::last_os_error())));
            }
            let (_, actual, flags) = working_set()?;
            if flags & HARD_WS_MAX == 0 || actual > target {
                return Err(io::Error::other("Windows hard working set maximum not enforced"));
            }
        }
        Ok(commit)
    }

    fn enforce_commit(bytes: u64, snapshot: &resource_budget::Snapshot, prior: &Resources) -> io::Result<u64> {
        if let Some(limit) = job_limit(snapshot).filter(|limit| *limit <= bytes) {
            return Ok(limit); // Keep observing the tighter caller-owned Job directly.
        }
        if prior.parallelism.is_none() {
            return Err(io::Error::other("cannot determine the existing Windows Job CPU limit"));
        }
        let outer = OuterJob {
            cpu: prior.job_cpu_cap,
            process: snapshot.limits.get("job_process_commit").copied(),
            job: snapshot.limits.get("job_private_commit").copied(),
            commit: snapshot.accounted.unwrap(),
        };
        let bytes = bytes.min(outer.ceiling());
        let mut limits: Limits = unsafe { zeroed() };
        limits.basic.flags = 0x100 | 0x200;
        limits.process = usize::try_from(bytes).map_err(io::Error::other)?;
        limits.job = limits.process;
        unsafe {
            let job = CreateJobObjectW(null_mut(), std::ptr::null());
            if job.is_null() { return Err(io::Error::last_os_error()); }
            let ok = SetInformationJobObject(job, 9, &limits, size_of::<Limits>() as u32) != 0
                && AssignProcessToJobObject(job, GetCurrentProcess()) != 0;
            let error = io::Error::last_os_error();
            // The process remains assigned until exit, even after the last handle closes.
            CloseHandle(job);
            if !ok { return Err(error); }
        }
        if outer.cpu.is_some() || outer.process.is_some() || outer.job.is_some() {
            let _ = OUTER_JOB.set(outer);
        }
        Ok(bytes)
    }
}

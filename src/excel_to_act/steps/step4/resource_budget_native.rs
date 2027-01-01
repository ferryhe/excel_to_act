// Native resource measurements and the generated shared arithmetic.
use std::collections::BTreeMap;
use std::io;
use std::path::Path;

pub const VERSION: &str = "__VERSION__";

pub struct Snapshot {
    pub accounting: &'static str,
    pub available: Option<u64>,
    pub accounted: Option<u64>,
    pub granularity: Option<u64>,
    pub background_drop: Option<u64>,
    pub limits: BTreeMap<String, (u64, u64)>,
    pub unknown: Vec<&'static str>,
}

struct Rule {
    reserved_bytes: u64,
    system_remaining_bytes: u64,
    remaining_bytes: u64,
    additional_bytes: u64,
    effective_bytes: u64,
    shortfall_bytes: u64,
}

fn add(a: u64, b: u64) -> u64 { a.saturating_add(b) }
fn sub(a: u64, b: u64) -> u64 { a.saturating_sub(b) }
use std::cmp::min;

__RULE__

pub struct Budget {
    pub additional_bytes: u64,
    pub effective_bytes: u64,
    pub reason: &'static str,
    pub json: String,
}

pub fn decide(snapshot: &Snapshot, user: Option<u64>, pending: u64, minimum: u64, overhead: u64) -> Budget {
    let mut unknown = snapshot.unknown.clone();
    for (field, value) in [
        ("available_bytes", snapshot.available), ("accounted_bytes", snapshot.accounted),
        ("granularity_bytes", snapshot.granularity), ("background_drop_bytes", snapshot.background_drop),
    ] {
        if value.is_none() { unknown.push(field); }
    }
    unknown.sort_unstable();
    unknown.dedup();
    let unavailable = unknown.iter().any(|field| *field != "background_drop_bytes");
    let mut limits = snapshot.limits.clone();
    if let (Some(user), Some(used)) = (user, snapshot.accounted) {
        limits.insert("user".into(), (used, user));
    }
    let mut scopes: BTreeMap<_, _> = limits.iter()
        .map(|(name, (used, limit))| (name.as_str(), sub(*limit, *used))).collect();
    let rule = evaluate(
        if unavailable { 0 } else { snapshot.available.unwrap() },
        snapshot.accounted.unwrap_or(0), snapshot.granularity.unwrap_or(0),
        snapshot.background_drop.unwrap_or(snapshot.granularity.unwrap_or(0)), overhead,
        scopes.values().copied().min().unwrap_or(u64::MAX), pending, minimum,
    );
    let reason = if unavailable { "measurement_unavailable" }
        else if limits.values().any(|(used, limit)| used > limit) { "existing_usage_exceeds_limit" }
        else if pending > rule.remaining_bytes { "simultaneous_work_exceeds_budget" }
        else if rule.shortfall_bytes != 0 { "minimum_working_set_exceeds_budget" }
        else { "admitted" };
    scopes.insert("system", rule.system_remaining_bytes);
    let basis = scopes.iter().filter_map(|(key, value)| (*value == rule.remaining_bytes).then_some(*key))
        .collect::<Vec<_>>();
    let number = |value: Option<u64>| value.map_or("null".to_owned(), |n| n.to_string());
    let scope_limits = limits.iter().map(|(name, (used, limit))| format!("{name:?}:[{used},{limit}]"))
        .collect::<Vec<_>>().join(",");
    let json = format!(
        concat!(r#"{{"version":"{}","unit":"bytes","accounting":"{}","accounted_bytes":{},"available_bytes":{},"#,
                r#""reserved_bytes":{},"system_remaining_bytes":{},"granularity_bytes":{},"background_drop_bytes":{},"#,
                r#""scope_limits":{{{}}},"pending_bytes":{},"minimum_bytes":{},"#,
                r#""overhead_bytes":{},"additional_bytes":{},"effective_bytes":{},"shortfall_bytes":{},"#,
                r#""remaining_by_scope":{:?},"basis":{:?},"unknown":{:?},"reason":"{}"}}"#),
        VERSION, snapshot.accounting, number(snapshot.accounted), number(snapshot.available),
        rule.reserved_bytes, rule.system_remaining_bytes, number(snapshot.granularity),
        number(snapshot.background_drop), scope_limits, pending, minimum, overhead,
        rule.additional_bytes, rule.effective_bytes, rule.shortfall_bytes, scopes, basis, unknown, reason);
    Budget { additional_bytes: rule.additional_bytes, effective_bytes: rule.effective_bytes, reason, json }
}

pub fn snapshot() -> Snapshot {
    probe().and_then(|first| second_sample(first.available.unwrap())).unwrap_or_else(unavailable)
}

#[cfg(target_os = "linux")]
pub fn linux_window_snapshot() -> Snapshot {
    linux_available(Path::new("/proc")).and_then(second_sample).unwrap_or_else(unavailable)
}

fn second_sample(first_available: u64) -> io::Result<Snapshot> {
    std::thread::yield_now();
    let mut second = probe()?;
    second.background_drop = Some(sub(first_available, second.available.unwrap()));
    Ok(second)
}

fn unavailable(_: io::Error) -> Snapshot {
    Snapshot {
        accounting: "unknown", available: None, accounted: None, granularity: None,
        background_drop: None, limits: BTreeMap::new(), unknown: vec!["platform_memory_measurement"],
    }
}

#[cfg(all(target_os = "linux", any(target_arch = "x86_64", target_arch = "aarch64")))]
pub fn enforce_address_space(bytes: u64) -> io::Result<u64> {
    const RLIMIT_AS: i32 = 9;
    #[repr(C)]
    struct Limit { soft: u64, hard: u64 }
    extern "C" {
        fn getrlimit(resource: i32, limit: *mut Limit) -> i32;
        fn setrlimit(resource: i32, limit: *const Limit) -> i32;
    }
    let mut limit = Limit { soft: 0, hard: 0 };
    if unsafe { getrlimit(RLIMIT_AS, &mut limit) } != 0 {
        return Err(io::Error::last_os_error());
    }
    if bytes < limit.soft {
        limit.soft = bytes;
        if unsafe { setrlimit(RLIMIT_AS, &limit) } != 0 {
            return Err(io::Error::last_os_error());
        }
    }
    if limit.soft == u64::MAX {
        return Err(io::Error::new(io::ErrorKind::InvalidInput, "expected a finite address-space limit"));
    }
    Ok(limit.soft)
}

#[cfg(not(all(target_os = "linux", any(target_arch = "x86_64", target_arch = "aarch64"))))]
pub fn enforce_address_space(_: u64) -> io::Result<u64> {
    Err(io::Error::new(io::ErrorKind::Unsupported, "explicit address-space limit is unsupported on this platform"))
}

#[cfg(target_os = "linux")]
fn probe() -> io::Result<Snapshot> {
    probe_linux(Path::new("/proc"))
}

#[cfg(target_os = "linux")]
fn linux_number(text: Option<&str>) -> io::Result<u64> {
    text.and_then(|value| value.parse::<u64>().ok())
        .ok_or_else(|| io::Error::new(io::ErrorKind::InvalidData, "invalid memory measurement"))
}

#[cfg(target_os = "linux")]
fn linux_available(proc: &Path) -> io::Result<u64> {
    let meminfo = std::fs::read_to_string(proc.join("meminfo"))?;
    let kib = linux_number(meminfo.lines().find_map(|line| line.strip_prefix("MemAvailable:"))
        .and_then(|line| line.split_whitespace().next()))?;
    Ok(kib * 1024)
}

#[cfg(target_os = "linux")]
fn probe_linux(proc: &Path) -> io::Result<Snapshot> {
    use std::fs::read_to_string as read;
    use std::os::raw::c_long;
    extern "C" { fn sysconf(name: i32) -> c_long; }
    let available = linux_available(proc)?;
    let granularity = unsafe { sysconf(30) };
    if granularity <= 0 { return Err(io::Error::last_os_error()); }
    let granularity = granularity as u64;
    let accounted = linux_number(read(proc.join("self/statm"))?.split_whitespace().next())? * granularity;
    let mut limits = BTreeMap::new();
    let caps = read(proc.join("self/limits"))?;
    if let Some(soft) = caps.lines().find_map(|line| line.strip_prefix("Max address space"))
        .and_then(|line| line.split_whitespace().next())
    {
        if soft != "unlimited" { limits.insert("process_address_space".into(), (accounted, linux_number(Some(soft))?)); }
    }
    let mut unknown = Vec::new();
    let groups = read(proc.join("self/cgroup"))?;
    if let Some(group) = groups.lines().find_map(|line| line.strip_prefix("0::")) {
        let group = Path::new(group);
        let mounts = read(proc.join("self/mountinfo"))?;
        let member = mounts.lines().filter_map(|line| line.split_once(" - "))
            .filter(|(_, fs)| fs.starts_with("cgroup2 ")).find_map(|(fields, _)| {
                let mut fields = fields.split_whitespace().skip(3);
                let root = parse_mount(fields.next()?);
                let mount = parse_mount(fields.next()?);
                let relative = group.strip_prefix(root).ok()?;
                if relative.components().any(|part| part == std::path::Component::ParentDir) { return None; }
                let member = mount.join(relative);
                member.join("cgroup.procs").is_file().then_some((mount, member))
            });
        if let Some((mount, member)) = member {
            for (level, parent) in member.ancestors().enumerate() {
                let ceiling = parent.join("memory.max");
                if ceiling.is_file() {
                    let limit = read(ceiling)?;
                    if limit.trim() != "max" {
                        let used = read(parent.join("memory.current"))?;
                        limits.insert(format!("container_memory_{level}"),
                                      (linux_number(Some(used.trim()))?, linux_number(Some(limit.trim()))?));
                    }
                }
                if parent == mount { break; }
            }
        } else {
            unknown.push("container_memory_limit");
        }
    }
    if !unknown.contains(&"container_memory_limit")
        && groups.lines().filter_map(|line| line.split(':').nth(1))
            .any(|fields| fields.split(',').any(|controller| controller == "memory"))
    {
        unknown.push("container_memory_limit");
    }
    Ok(Snapshot { accounting: "process_address_space", available: Some(available),
        accounted: Some(accounted), granularity: Some(granularity),
        background_drop: None, limits, unknown })
}

#[cfg(target_os = "linux")]
fn parse_mount(field: &str) -> std::path::PathBuf {
    use std::os::unix::ffi::OsStringExt;
    let mut parsed = Vec::with_capacity(field.len());
    let mut bytes = field.as_bytes().iter().copied();
    while let Some(byte) = bytes.next() {
        if byte == b'\\' {
            let digits = (bytes.next(), bytes.next(), bytes.next());
            if let (Some(a @ b'0'..=b'3'), Some(b @ b'0'..=b'7'), Some(c @ b'0'..=b'7')) = digits {
                parsed.push((a - b'0') * 64 + (b - b'0') * 8 + (c - b'0'));
                continue;
            }
        }
        parsed.push(byte);
    }
    std::ffi::OsString::from_vec(parsed).into()
}

#[cfg(target_os = "windows")]
fn probe() -> io::Result<Snapshot> {
    use std::ffi::c_void;
    use std::mem::{size_of, zeroed};
    #[repr(C)]
    struct Status { size: u32, load: u32, total: u64, available: u64, commit: u64, free_commit: u64,
                    virtual_total: u64, free_virtual: u64, extended: u64 }
    #[repr(C)]
    struct Counters { size: u32, faults: u32, other: [usize; 8], private: usize }
    #[repr(C)]
    struct SystemInfo { architecture: u32, page: u32, min: usize, max: usize, mask: usize, processors: u32,
                        processor_type: u32, granularity: u32, level: u16, revision: u16 }
    #[repr(C)]
    struct BasicJob { proc_time: i64, job_time: i64, flags: u32, min_ws: usize, max_ws: usize,
                      active: u32, affinity: usize, priority: u32, schedule: u32 }
    #[repr(C)]
    struct JobLimits { basic: BasicJob, io: [u64; 6], process: usize, job: usize,
                       peak_process: usize, peak_job: usize }
    #[link(name = "kernel32")]
    extern "system" {
        fn GlobalMemoryStatusEx(status: *mut Status) -> i32;
        fn GetCurrentProcess() -> *mut c_void;
        fn K32GetProcessMemoryInfo(process: *mut c_void, counters: *mut Counters, size: u32) -> i32;
        fn GetSystemInfo(info: *mut SystemInfo);
        fn IsProcessInJob(process: *mut c_void, job: *mut c_void, in_job: *mut i32) -> i32;
        fn QueryInformationJobObject(job: *mut c_void, class: i32, info: *mut c_void,
                                     size: u32, result: *mut u32) -> i32;
    }
    let (mut status, mut counters, mut info): (Status, Counters, SystemInfo) = unsafe { zeroed() };
    status.size = size_of::<Status>() as u32;
    let mut in_job = 0;
    unsafe {
        let process = GetCurrentProcess();
        if GlobalMemoryStatusEx(&mut status) == 0
            || K32GetProcessMemoryInfo(process, &mut counters, size_of::<Counters>() as u32) == 0
            || IsProcessInJob(process, std::ptr::null_mut(), &mut in_job) == 0 {
            return Err(io::Error::last_os_error());
        }
        GetSystemInfo(&mut info);
    }
    let mut limits = BTreeMap::from([("process_commit".into(), (0, status.free_commit)),
        ("process_address_space".into(), (0, status.free_virtual))]);
    let mut unknown = Vec::new();
    if in_job != 0 {
        let mut job: JobLimits = unsafe { zeroed() };
        let query = |class, info, size| unsafe {
            QueryInformationJobObject(std::ptr::null_mut(), class, info, size, std::ptr::null_mut()) != 0
        };
        if !query(9, (&mut job as *mut JobLimits).cast(), size_of::<JobLimits>() as u32) {
            unknown.push("windows_job_memory_limit");
        } else {
            if job.basic.flags & 0x100 != 0 {
                limits.insert("job_process_commit".into(), (counters.private as u64, job.process as u64));
            }
            if job.basic.flags & 0x200 != 0 {
                let mut current = [0usize; 2];
                let charged = if query(28, current.as_mut_ptr().cast(), size_of::<[usize; 2]>() as u32) {
                    current[0]
                } else { job.peak_job };
                limits.insert("job_private_commit".into(), (charged as u64, job.job as u64));
            }
        }
    }
    Ok(Snapshot { accounting: "process_private_commit", available: Some(status.available),
        accounted: Some(counters.private as u64), granularity: Some(info.granularity as u64),
        background_drop: None, limits, unknown })
}

#[cfg(not(any(target_os = "linux", target_os = "windows")))]
fn probe() -> io::Result<Snapshot> {
    Err(io::Error::new(io::ErrorKind::Unsupported, "memory probes unavailable on this platform"))
}

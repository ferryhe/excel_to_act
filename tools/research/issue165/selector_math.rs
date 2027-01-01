//! Explicit CPU research builds only. The checked operations are generated from the shared templates.
use std::sync::atomic::{AtomicU64, Ordering::Relaxed};

static POW: AtomicU64 = AtomicU64::new(0);
static FMOD: AtomicU64 = AtomicU64::new(0);
static EDGES: AtomicU64 = AtomicU64::new(0);

#[cfg(any(selector_ucrt_pow, selector_ucrt_fmod))]
mod ucrt {
    use std::ffi::{c_char, c_void, CStr, OsStr};
    use std::os::windows::ffi::OsStrExt;
    use std::sync::OnceLock;

    type Binary = unsafe extern "C" fn(f64, f64) -> f64;
    pub static POW: OnceLock<Binary> = OnceLock::new();
    pub static FMOD: OnceLock<Binary> = OnceLock::new();

    #[link(name = "kernel32")]
    extern "system" {
        fn LoadLibraryExW(name: *const u16, file: *mut c_void, flags: u32) -> *mut c_void;
        fn GetProcAddress(module: *mut c_void, name: *const c_char) -> *mut c_void;
        fn GetModuleFileNameW(module: *mut c_void, path: *mut u16, size: u32) -> u32;
        fn GetModuleHandleExW(flags: u32, address: *const u16, module: *mut *mut c_void) -> i32;
    }

    fn resolve(name: &CStr) -> Result<Binary, &'static str> {
        let path: Vec<_> = OsStr::new(env!("SELECTOR_UCRT")).encode_wide().chain([0]).collect();
        // Keep the exact system module resident while workers share these two function pointers.
        unsafe {
            let module = LoadLibraryExW(path.as_ptr(), std::ptr::null_mut(), 0x800);
            if module.is_null() { return Err("CPU math UCRT is unavailable"); }
            let mut loaded = vec![0; path.len()];
            let n = GetModuleFileNameW(module, loaded.as_mut_ptr(), loaded.len() as u32);
            if n as usize + 1 != path.len() ||
               !String::from_utf16_lossy(&loaded[..n as usize]).eq_ignore_ascii_case(env!("SELECTOR_UCRT")) {
                return Err("CPU math loaded a different UCRT path");
            }
            let address = GetProcAddress(module, name.as_ptr());
            let mut owner = std::ptr::null_mut();
            // FROM_ADDRESS | UNCHANGED_REFCOUNT. A forwarded symbol would need its own provider proof.
            if address.is_null() || GetModuleHandleExW(6, address.cast(), &mut owner) == 0 || owner != module {
                return Err("missing or redirected CPU math symbol");
            }
            Ok(std::mem::transmute::<*mut c_void, Binary>(address))
        }
    }

    pub fn initialize() -> Result<(), &'static str> {
        #[cfg(selector_ucrt_pow)]
        if POW.get().is_none() { let _ = POW.set(resolve(c"pow")?); }
        #[cfg(selector_ucrt_fmod)]
        if FMOD.get().is_none() { let _ = FMOD.set(resolve(c"fmod")?); }
        Ok(())
    }
}

fn digest(name: &str) -> String {
    std::env::var(name).ok().filter(|s| s.len() == 64 && s.bytes().all(|c| c.is_ascii_hexdigit())).unwrap_or_default()
}

pub fn start(mode: &str) -> Result<(), &'static str> {
    if mode != "cpu" { return Err("CPU math research requires forced cpu mode"); }
    if digest("SELECTOR_MATH_ID") != env!("SELECTOR_MATH_ID")
        || digest("SELECTOR_MATH_RECEIPT").is_empty() || digest("SELECTOR_MATH_BINARY").is_empty() {
        return Err("stale or missing CPU math proof; launch with replay run");
    }
    #[cfg(any(selector_ucrt_pow, selector_ucrt_fmod))]
    ucrt::initialize()?;
    for counter in [&POW, &FMOD, &EDGES] { counter.store(0, Relaxed); }
    Ok(())
}

pub fn record(fields: &mut String) {
    let hits = if cfg!(selector_math_trace) {
        format!(r#"{{"pow":{},"fmod":{},"power_edges_retained":{}}}"#,
                POW.load(Relaxed), FMOD.load(Relaxed), EDGES.load(Relaxed))
    } else { "null".to_owned() };
    fields.push_str(&format!(
        r#","cpu_math":{{"implementation":"{}","target":"{}","identity":"{}","build_sha256":"{}","binary_sha256":"{}","runtime":{},"calls":{hits}}}"#,
        env!("SELECTOR_MATH_MODE"), env!("SELECTOR_MATH_TARGET"), env!("SELECTOR_MATH_ID"),
        digest("SELECTOR_MATH_RECEIPT"), digest("SELECTOR_MATH_BINARY"), env!("SELECTOR_MATH_RUNTIME")));
}

#[inline]
pub fn pow(base: f64, exponent: f64) -> f64 {
    #[cfg(selector_ucrt_pow)]
    {
        let value = unsafe { ucrt::POW.get().unwrap()(base, exponent) };
        // Keep exceptional results and the edges of the normal range on the original implementation.
        if !value.is_normal() || value.abs() >= f64::MAX / 2.0 {
            #[cfg(selector_math_trace)]
            EDGES.fetch_add(1, Relaxed);
            return base.powf(exponent);
        }
        #[cfg(selector_math_trace)]
        POW.fetch_add(1, Relaxed);
        value
    }
    #[cfg(not(selector_ucrt_pow))]
    {
        #[cfg(selector_math_trace)]
        POW.fetch_add(1, Relaxed);
        base.powf(exponent)
    }
}

#[inline]
pub fn fmod(left: f64, right: f64) -> f64 {
    #[cfg(selector_math_trace)]
    FMOD.fetch_add(1, Relaxed);
    #[cfg(selector_ucrt_fmod)]
    unsafe { ucrt::FMOD.get().unwrap()(left, right) }
    #[cfg(not(selector_ucrt_fmod))]
    { left % right }
}

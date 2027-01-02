//! Lazily loaded CUDA Driver and NVRTC for the existing FP64 selector kernel.


use crate::{CONSTANTS, DEFAULT_THREADS, GROUP_ENDS, INPUT_WIDTH, LAYOUT_CONSTANTS, LAYOUT_ID, LAYOUT_KERNEL,
            SEGMENT_CONSTANTS, SEGMENT_KERNEL, SEGMENT_LAYOUT_ID, SEGMENT_LAYOUT_KERNEL,
            SEGMENT_WORKSPACE_BYTES, SERIAL_FULL_TILE_SM_WIDTHS, TARGETS, TILE, WORKSPACE_BYTES};

#[derive(Clone, Copy)]
pub struct Image {
    pub kernel: &'static str,
    pub id: &'static str,
    pub constants: &'static [f64],
    pub control: usize,
    pub input: usize,
    pub output: usize,
    pub workspace: usize,
}

impl Image {
    pub fn new(segments: bool, layout: bool) -> Self {
        let (kernel, id, constants) = match (segments, layout) {
            (false, false) => (include_str!("kernel.cu"), crate::KERNEL_ID, CONSTANTS),
            (true, false) => (SEGMENT_KERNEL, crate::SEGMENT_KERNEL_ID, SEGMENT_CONSTANTS),
            (false, true) => (LAYOUT_KERNEL, LAYOUT_ID, LAYOUT_CONSTANTS),
            (true, true) => (SEGMENT_LAYOUT_KERNEL, SEGMENT_LAYOUT_ID, SEGMENT_CONSTANTS),
        };
        let groups = layout && !segments;
        Self {
            kernel, id, constants,
            control: 1 + usize::from(layout) + usize::from(segments),
            input: INPUT_WIDTH + if groups { GROUP_ENDS.len() } else { 0 },
            output: TARGETS.len() + 1 + 2 * usize::from(segments || groups)
                + usize::from(segments && layout),
            workspace: if segments { SEGMENT_WORKSPACE_BYTES } else { WORKSPACE_BYTES } / TILE,
        }
    }

    pub fn fixed(&self) -> usize { 8 * (self.constants.len() + self.control) }
    pub fn per_row(&self) -> usize { self.workspace + 8 * (self.input + self.output) }
}

// Distribute a complete serial tile only when the original grid cannot cover the SMs.
fn tile_threads(tile: usize, warp: usize, sms: usize) -> usize {
    if warp == 0 || tile.div_ceil(DEFAULT_THREADS) >= sms || tile / warp < sms {
        return DEFAULT_THREADS;
    }
    SERIAL_FULL_TILE_SM_WIDTHS.iter().copied()
        .find(|&width| width % warp == 0 && tile.div_ceil(width) >= sms)
        .unwrap_or(DEFAULT_THREADS)
}

#[test]
fn original_grid_uses_only_whole_warps_and_preserves_small_tiles() {
    assert_eq!(tile_threads(4096, 32, 84), 32);
    assert_eq!(tile_threads(4096, 32, 64), 64);
    assert_eq!(tile_threads(4096, 32, 32), 128);
    assert_eq!(tile_threads(4096, 32, 0), 128);
    assert_eq!(tile_threads(4096, 64, 84), 128);
    assert_eq!(tile_threads(4096, 24, 84), 128);
    assert_eq!(tile_threads(4096, 0, 84), 128);
    assert_eq!(tile_threads(128, 32, 84), 128);
}

#[cfg(any(target_os = "linux", windows))]
mod native {
    use crate::selector_runtime::{Outcome, Stats};
    use super::*;
    use std::ffi::{c_char, c_int, c_void, CStr, CString};
    use std::mem::size_of_val;
    use std::ptr::{null, null_mut};
    use std::time::Instant;

    type Handle = *mut c_void;
    type Status = c_int;
    type Address = u64;

    #[cfg(not(windows))]
    #[link(name = "dl")]
    extern "C" {
        fn dlopen(name: *const c_char, flags: c_int) -> Handle;
        fn dlsym(handle: Handle, symbol: *const c_char) -> Handle;
        fn dlclose(handle: Handle) -> c_int;
        fn dlerror() -> *const c_char;
    }

    #[cfg(windows)]
    #[link(name = "kernel32")]
    extern "system" {
        fn LoadLibraryA(name: *const c_char) -> Handle;
        fn GetProcAddress(library: Handle, name: *const c_char) -> Handle;
        fn FreeLibrary(library: Handle) -> c_int;
    }

    struct Library(Handle);

    impl Library {
        fn open(names: &[&CStr]) -> Outcome<Self> {
            for name in names {
                // RTLD_NOW resolves all required symbols without exporting them.
                #[cfg(not(windows))]
                let result = unsafe { dlopen(name.as_ptr(), 2) };
                #[cfg(windows)]
                let result = unsafe { LoadLibraryA(name.as_ptr()) };
                if !result.is_null() {
                    return Ok(Self(result));
                }
            }
            #[cfg(not(windows))]
            unsafe {
                let error = dlerror();
                if !error.is_null() {
                    return Err(format!("CUDA library unavailable: {}", CStr::from_ptr(error).to_string_lossy()).into());
                }
            }
            Err(format!("CUDA library unavailable: {names:?}").into())
        }

        unsafe fn symbol<T: Copy>(&self, name: &CStr) -> Outcome<T> {
            #[cfg(not(windows))]
            let symbol = dlsym(self.0, name.as_ptr());
            #[cfg(windows)]
            let symbol = GetProcAddress(self.0, name.as_ptr());
            if symbol.is_null() {
                return Err(format!("missing CUDA symbol {}", name.to_string_lossy()).into());
            }
            // The declarations below give each requested C function its Driver/NVRTC signature.
            Ok(std::mem::transmute_copy(&symbol))
        }
    }

    impl Drop for Library {
        fn drop(&mut self) {
            #[cfg(not(windows))]
            unsafe { dlclose(self.0) };
            #[cfg(windows)]
            unsafe { FreeLibrary(self.0) };
        }
    }

    macro_rules! table {
        ($name:ident {
            $($field:ident: ($symbol:literal, ($($arg:ty),*) )),+ $(,)?
        }) => {
            struct $name {
                _library: Library,
                $($field: unsafe extern "system" fn($($arg),*) -> Status),+
            }

            impl $name {
                fn open(names: &[&CStr]) -> Outcome<Self> {
                    let library = Library::open(names)?;
                    Ok(Self {
                        $($field: unsafe { library.symbol(CStr::from_bytes_with_nul(concat!($symbol, "\0").as_bytes())?)? }),+,
                        _library: library,
                    })
                }
            }
        };
    }

    table!(Driver {
        init: ("cuInit", (u32)),
        device: ("cuDeviceGet", (*mut c_int, c_int)),
        name: ("cuDeviceGetName", (*mut c_char, c_int, c_int)),
        attribute: ("cuDeviceGetAttribute", (*mut c_int, c_int, c_int)),
        retain: ("cuDevicePrimaryCtxRetain", (*mut Handle, c_int)),
        release: ("cuDevicePrimaryCtxRelease_v2", (c_int)),
        push: ("cuCtxPushCurrent_v2", (Handle)),
        pop: ("cuCtxPopCurrent_v2", (*mut Handle)),
        module: ("cuModuleLoadData", (*mut Handle, *const c_void)),
        function: ("cuModuleGetFunction", (*mut Handle, Handle, *const c_char)),
        unload: ("cuModuleUnload", (Handle)),
        info: ("cuMemGetInfo_v2", (*mut usize, *mut usize)),
        global: ("cuModuleGetGlobal_v2", (*mut Address, *mut usize, Handle, *const c_char)),
        allocate: ("cuMemAlloc_v2", (*mut Address, usize)),
        free: ("cuMemFree_v2", (Address)),
        reset: ("cuMemsetD8_v2", (Address, u8, usize)),
        upload: ("cuMemcpyHtoD_v2", (Address, *const c_void, usize)),
        download: ("cuMemcpyDtoH_v2", (*mut c_void, Address, usize)),
        launch: ("cuLaunchKernel", (Handle, u32, u32, u32, u32, u32, u32, u32, Handle, *mut Handle, *mut Handle)),
        sync: ("cuCtxSynchronize", ()),
        event_create: ("cuEventCreate", (*mut Handle, u32)),
        event_record: ("cuEventRecord", (Handle, Handle)),
        event_elapsed: ("cuEventElapsedTime", (*mut f32, Handle, Handle)),
        event_destroy: ("cuEventDestroy_v2", (Handle)),
    });

    table!(Nvrtc {
        version: ("nvrtcVersion", (*mut c_int, *mut c_int)),
        create: ("nvrtcCreateProgram", (*mut Handle, *const c_char, *const c_char, c_int, *const *const c_char, *const *const c_char)),
        compile: ("nvrtcCompileProgram", (Handle, c_int, *const *const c_char)),
        cubin_size: ("nvrtcGetCUBINSize", (Handle, *mut usize)),
        cubin: ("nvrtcGetCUBIN", (Handle, *mut c_char)),
        log_size: ("nvrtcGetProgramLogSize", (Handle, *mut usize)),
        log: ("nvrtcGetProgramLog", (Handle, *mut c_char)),
        destroy: ("nvrtcDestroyProgram", (*mut Handle)),
    });

    fn check(result: Status, operation: &str) -> Outcome<()> {
        if result != 0 {
            return Err(format!("{operation} failed with CUDA status {result}").into());
        }
        Ok(())
    }

    struct Program<'a> {
        nvrtc: &'a Nvrtc,
        handle: Handle,
    }

    impl Drop for Program<'_> {
        fn drop(&mut self) {
            unsafe { (self.nvrtc.destroy)(&mut self.handle) };
        }
    }

    impl Program<'_> {
        fn log(&self) -> String {
            let mut size = 0;
            unsafe {
                if (self.nvrtc.log_size)(self.handle, &mut size) != 0 || size > 65536 || size == 0 {
                    return String::new();
                }
                let mut log = vec![0; size];
                if (self.nvrtc.log)(self.handle, log.as_mut_ptr().cast()) == 0 {
                    return String::from_utf8_lossy(&log).trim_end_matches('\0').to_owned();
                }
            }
            String::new()
        }
    }

    struct Buffer {
        address: Address,
        download: Vec<f64>,
        uploaded: bool,
    }

    pub struct Device {
        cu: Driver,
        nv: Nvrtc,
        ordinal: c_int,
        identity: String,
        context_current: bool,
        architecture: CString,
        module: Handle,
        function: Handle,
        start: Handle,
        end: Handle,
        buffer: Option<Buffer>,
        capacity: usize,
        tile_threads: usize,
        pub warp: usize,
        reserved: usize,
        device_limit: Option<usize>,
        selection_live_limit: Option<std::ops::RangeInclusive<u64>>,
        image: Image,
    }

    impl Device {
        pub fn open(image: Image, index: i32) -> Outcome<Self> {
            #[cfg(not(windows))]
            let cu = Driver::open(&[c"libcuda.so.1"])?;
            #[cfg(not(windows))]
            let nv = Nvrtc::open(&[c"libnvrtc.so.13", c"libnvrtc.so.12", c"libnvrtc.so.11.2", c"libnvrtc.so"])?;
            #[cfg(windows)]
            let cu = Driver::open(&[c"nvcuda.dll"])?;
            #[cfg(windows)]
            let nv = Nvrtc::open(&[c"nvrtc64_130_0.dll", c"nvrtc64_120_0.dll", c"nvrtc64_112_0.dll"])?;
            let mut warp = 0;
            let (mut ordinal, mut major, mut minor, mut nv_major, mut nv_minor) = (0, 0, 0, 0, 0);
            let mut name = [0; 128];
            let mut context = null_mut();
            unsafe {
                check((cu.init)(0), "cuInit")?;
                check((cu.device)(&mut ordinal, index), "cuDeviceGet")?;
                check((cu.attribute)(&mut warp, 10, ordinal), "CUDA warp width")?;
                if warp < 1 { return Err("invalid CUDA warp width".into()); }
                check((cu.name)(name.as_mut_ptr(), name.len() as c_int, ordinal), "cuDeviceGetName")?;
                check((cu.attribute)(&mut major, 75, ordinal), "CUDA compute major")?;
                check((cu.attribute)(&mut minor, 76, ordinal), "CUDA compute minor")?;
                check((nv.version)(&mut nv_major, &mut nv_minor), "nvrtcVersion")?;
                let architecture = CString::new(format!("--gpu-architecture=sm_{major}{minor}"))?;
                let identity = format!("{} (CUDA ordinal {index}, sm_{major}{minor}, NVRTC {nv_major}.{nv_minor})",
                                       CStr::from_ptr(name.as_ptr()).to_string_lossy());
                check((cu.retain)(&mut context, ordinal), "cuDevicePrimaryCtxRetain")?;
                // Only this thread uses the context, so it can stay current between resident calls.
                let mut opened = Self {
                    cu, nv, ordinal, identity, architecture, context_current: false,
                    module: null_mut(), function: null_mut(), start: null_mut(), end: null_mut(),
                    buffer: None, reserved: 0, capacity: 0, tile_threads: DEFAULT_THREADS, device_limit: None,
                    selection_live_limit: None, image, warp: warp as usize,
                };
                check((opened.cu.push)(context), "cuCtxPushCurrent")?;
                opened.context_current = true;
                check((opened.cu.event_create)(&mut opened.start, 0), "cuEventCreate start")?;
                check((opened.cu.event_create)(&mut opened.end, 0), "cuEventCreate end")?;
                Ok(opened)
            }
        }

        pub fn identity(&self) -> &str {
            &self.identity
        }

        pub fn verification_identity(&self) -> Option<String> {
            let (mut version, mut uuid) = (0, [0; 16]);
            unsafe {
                let driver_version: unsafe extern "system" fn(*mut c_int) -> Status =
                    self.cu._library.symbol(c"cuDriverGetVersion").ok()?;
                let device_uuid: unsafe extern "system" fn(*mut [u8; 16], c_int) -> Status =
                    self.cu._library.symbol(c"cuDeviceGetUuid").ok()?;
                check(driver_version(&mut version), "cuDriverGetVersion").ok()?;
                check(device_uuid(&mut uuid, self.ordinal), "cuDeviceGetUuid").ok()?;
            }
            Some(format!("{version}:{uuid:02x?}"))
        }

        pub fn admit(&self, requested: usize, limit: Option<usize>, stats: &mut Stats)
            -> Outcome<(usize, usize, usize, usize)>
        {
            let free = self.sample(stats)?;
            let available = free.saturating_add(self.reserved).min(limit.unwrap_or(usize::MAX));
            let image = self.image;
            let capacity = requested.min(available.saturating_sub(image.fixed()) / image.per_row());
            Ok((capacity, free, available, image.fixed() + capacity.max(1) * image.per_row()))
        }

        pub fn configure(&mut self, requested: usize, limit: Option<usize>, serial_full: bool,
                         selection: Option<(std::ops::RangeInclusive<u64>, std::ops::RangeInclusive<u64>)>,
                         stats: &mut Stats) -> Outcome<usize> {
            let (capacity, free, effective, required) = self.admit(requested, limit, stats)?;
            stats.record_device_budget(free, effective, required);
            if selection.as_ref().is_some_and(|(range, _)| !range.contains(&(effective as u64))) {
                stats.failure_phase = "selection_preflight";
                return Err("selector device resources are outside the selected calibration".into());
            }
            self.device_limit = limit;
            self.selection_live_limit = selection.map(|(_, range)| range);
            let image = self.image;
            if capacity == 0 {
                return Err("CUDA device budget cannot hold the minimum workspace and buffers".into());
            }
            if self.capacity != capacity {
                unsafe {
                    if let Some(buffer) = self.buffer.take() {
                        check((self.cu.free)(buffer.address), "cuMemFree")?;
                    }
                    if !self.module.is_null() {
                        check((self.cu.unload)(self.module), "cuModuleUnload")?;
                        self.module = null_mut();
                        self.function = null_mut();
                    }
                }
                self.capacity = capacity;
                self.reserved = 0;
            }
            stats.peak("device_workspace_bytes", capacity * image.workspace);
            stats.peak("device_unscaled_bytes", image.fixed() + TILE * image.per_row());
            stats.peak("warp_width", self.warp);
            self.tile_threads = DEFAULT_THREADS;
            let mut sms = 0;
            // CU_DEVICE_ATTRIBUTE_MULTIPROCESSOR_COUNT is optional for execution.
            if serial_full && capacity == TILE
                && unsafe { (self.cu.attribute)(&mut sms, 16, self.ordinal) } == 0 && sms > 0
            {
                stats.peak("device_multiprocessors", sms as usize);
                self.tile_threads = tile_threads(TILE, self.warp, sms as usize);
                stats.peak("tile_threads", self.tile_threads);
            }
            self.load(stats)?;
            self.sample(stats)?;
            Ok(capacity)
        }

        fn sample(&self, stats: &mut Stats) -> Outcome<usize> {
            let (mut free, mut total) = (0, 0);
            unsafe { check((self.cu.info)(&mut free, &mut total), "cuMemGetInfo")?; }
            stats.peak("device_sampled_peak_used_bytes", total - free);
            stats.peak("device_total_bytes", total);
            Ok(free)
        }

        pub fn check_live_resources(&self, stats: &mut Stats) -> Outcome<()> {
            let free = self.sample(stats)?;
            let effective = free.saturating_add(self.reserved).min(self.device_limit.unwrap_or(usize::MAX));
            stats.record_live_device(effective);
            if self.selection_live_limit.as_ref().is_some_and(|range| !range.contains(&(effective as u64))) {
                return Err("live device resources are outside the selected calibration".into());
            }
            Ok(())
        }

        fn load(&mut self, stats: &mut Stats) -> Outcome<()> {
            if !self.function.is_null() {
                return Ok(());
            }
            let start = Instant::now();
            // Only the leading static device workspace declaration changes. Preserve all opcodes.
            let cells = self.image.workspace / 8;
            let declaration = format!("workspace[{cells}][{TILE}]");
            if !self.image.kernel.starts_with(&format!("extern \"C\" {{ __device__ double {declaration};")) {
                return Err("CUDA workspace does not match the generated plan".into());
            }
            let kernel = CString::new(self.image.kernel.replacen(&declaration,
                &format!("workspace[{cells}][{}]", self.capacity), 1))?;
            let mut handle = null_mut();
            let binary = unsafe {
                check((self.nv.create)(&mut handle, kernel.as_ptr(), c"hybrid.cu".as_ptr(),
                                      0, null(), null()), "nvrtcCreateProgram")?;
                let program = Program { nvrtc: &self.nv, handle };
                let options = [self.architecture.as_ptr(), c"--fmad=false".as_ptr()];
                let status = (self.nv.compile)(program.handle, options.len() as c_int, options.as_ptr());
                if status != 0 {
                    return Err(format!("nvrtcCompileProgram failed with CUDA status {status}: {}", program.log()).into());
                }
                let mut size = 0;
                check((self.nv.cubin_size)(program.handle, &mut size), "nvrtcGetCUBINSize")?;
                let mut binary = vec![0u8; size];
                check((self.nv.cubin)(program.handle, binary.as_mut_ptr().cast()), "nvrtcGetCUBIN")?;
                binary
            };
            stats.time("compile_ns", start);
            let start = Instant::now();
            unsafe {
                check((self.cu.module)(&mut self.module, binary.as_ptr().cast()), "cuModuleLoadData")?;
                let (mut ptr, mut bytes) = (0, 0);
                check((self.cu.global)(&mut ptr, &mut bytes, self.module, c"workspace".as_ptr()), "cuModuleGetGlobal")?;
                if bytes != self.image.workspace * self.capacity { return Err("CUDA workspace size mismatch".into()); }
                self.reserved = bytes;
                check((self.cu.function)(&mut self.function, self.module, c"calculate".as_ptr()),
                      "cuModuleGetFunction")?;
            }
            stats.time("module_load_ns", start);
            Ok(())
        }

        pub fn execute(
            &mut self, packed: &[f64], capacity: usize, lanes: usize, generation: u64, stats: &mut Stats,
        ) -> Outcome<(u64, &[f64])> {
            stats.failure_phase = "validation";
            let Image { constants, control, input, output: width, .. } = self.image;
            if TARGETS.is_empty() || lanes == 0 || lanes > capacity || capacity != self.capacity
                || packed.len() != constants.len() + control + capacity * input
                || packed[constants.len()] != lanes as f64
            {
                return Err("invalid CUDA buffer dimensions or lane count".into());
            }
            let input_bytes = size_of_val(packed);
            let output_bytes = capacity * width * size_of::<f64>();
            let bytes = input_bytes.checked_add(output_bytes).ok_or("CUDA buffer byte size overflow")?;
            stats.failure_phase = "device_allocation";
            if self.buffer.is_none() {
                let tick = Instant::now();
                let mut address = 0;
                unsafe { check((self.cu.allocate)(&mut address, bytes), "cuMemAlloc")? };
                self.reserved += bytes;
                self.buffer = Some(Buffer { address, download: vec![f64::NAN; capacity * width], uploaded: false });
                stats.time("allocation_ns", tick);
            }
            stats.peak("reserved_peak_bytes", self.reserved);
            stats.failure_phase = "resource_recheck";
            self.check_live_resources(stats)?;
            let buffer = self.buffer.as_mut().unwrap();
            let (mut input, mut output) = (buffer.address, buffer.address + input_bytes as u64);
            let skip_values = if buffer.uploaded { constants.len() } else { 0 };
            let upload = &packed[skip_values..];
            let upload_bytes = size_of_val(upload);
            let skip_bytes = skip_values * size_of::<f64>();
            let valid_bytes = lanes * width * size_of::<f64>();
            let threads = if lanes == TILE { self.tile_threads } else { DEFAULT_THREADS };
            let mut arguments = [(&mut input as *mut Address).cast(), (&mut output as *mut Address).cast()];
            unsafe {
                stats.failure_phase = "transfer_to_device";
                let tick = Instant::now();
                check((self.cu.upload)(input + skip_bytes as u64, upload.as_ptr().cast(), upload_bytes),
                      "cuMemcpyHtoD")?;
                stats.time("host_to_device_ns", tick);
                stats.add("host_to_device_calls", 1);
                stats.add("host_to_device_bytes", upload_bytes);
                buffer.uploaded = true;

                // Every active status and output must be overwritten, even when the allocation is reused.
                let tick = Instant::now();
                check((self.cu.reset)(output, 0xff, valid_bytes), "cuMemsetD8")?;
                stats.time("device_buffer_reset_ns", tick);
                stats.add("device_buffer_reset_bytes", valid_bytes);
                buffer.download[..lanes * width].fill(f64::NAN);

                stats.failure_phase = "kernel";
                let tick = Instant::now();
                check((self.cu.event_record)(self.start, null_mut()), "cuEventRecord start")?;
                check((self.cu.launch)(self.function, lanes.div_ceil(threads) as u32, 1, 1, threads as u32, 1, 1, 0,
                                      null_mut(), arguments.as_mut_ptr(), null_mut()), "cuLaunchKernel")?;
                stats.add("kernel_count", 1);
                if threads != DEFAULT_THREADS { stats.add("adjusted_launches", 1); }
                check((self.cu.event_record)(self.end, null_mut()), "cuEventRecord end")?;
                check((self.cu.sync)(), "cuCtxSynchronize")?;
                let synchronized = Instant::now();
                stats.time("kernel_sync_ns", tick);
                let mut milliseconds = 0.0f32;
                check((self.cu.event_elapsed)(&mut milliseconds, self.start, self.end), "cuEventElapsedTime")?;
                if !milliseconds.is_finite() || milliseconds < 0.0 {
                    return Err("invalid CUDA event duration".into());
                }
                stats.cuda_event(tick, synchronized, (f64::from(milliseconds) * 1e6).round() as u64);

                stats.failure_phase = "transfer_from_device";
                let tick = Instant::now();
                check((self.cu.download)(buffer.download.as_mut_ptr().cast(), output, output_bytes), "cuMemcpyDtoH")?;
                stats.time("device_to_host_ns", tick);
                stats.add("device_to_host_calls", 1);
                stats.add("device_to_host_bytes", output_bytes);
                stats.add("synchronized_round_trips", 1);
            }
            Ok((generation, &buffer.download))
        }
    }

    impl Drop for Device {
        fn drop(&mut self) {
            unsafe {
                if self.context_current {
                    if let Some(pointer) = &self.buffer {
                        (self.cu.free)(pointer.address);
                    }
                    for event in [self.start, self.end] {
                        if !event.is_null() {
                            (self.cu.event_destroy)(event);
                        }
                    }
                    if !self.module.is_null() {
                        (self.cu.unload)(self.module);
                    }
                    (self.cu.pop)(&mut null_mut());
                }
                (self.cu.release)(self.ordinal);
            }
        }
    }
}

#[cfg(any(target_os = "linux", windows))]
pub use native::Device;

#[cfg(not(any(target_os = "linux", windows)))]
pub struct Device { pub warp: usize }

#[cfg(not(any(target_os = "linux", windows)))]
impl Device {
    pub fn admit(&self, _: usize, _: Option<usize>, _: &mut crate::selector_runtime::Stats)
        -> crate::selector_runtime::Outcome<(usize, usize, usize, usize)> { unreachable!() }
    pub fn configure(&mut self, _: usize, _: Option<usize>, _: bool, _: Option<(std::ops::RangeInclusive<u64>, std::ops::RangeInclusive<u64>)>,
                     _: &mut crate::selector_runtime::Stats) -> crate::selector_runtime::Outcome<usize> { unreachable!() }
    pub fn open(_: Image, _: i32) -> crate::selector_runtime::Outcome<Self> {
        Err("native selector CUDA requires Linux or Windows".into())
    }

    pub fn identity(&self) -> &str {
        unreachable!("CUDA could not be opened on this platform")
    }

    pub fn verification_identity(&self) -> Option<String> { None }

    pub fn check_live_resources(&self, _: &mut crate::selector_runtime::Stats)
        -> crate::selector_runtime::Outcome<()> { unreachable!() }

    pub fn execute(
        &mut self, _: &[f64], _: usize, _: usize, _: u64, _: &mut crate::selector_runtime::Stats,
    ) -> crate::selector_runtime::Outcome<(u64, &[f64])> {
        Err("native selector CUDA requires Linux or Windows".into())
    }
}

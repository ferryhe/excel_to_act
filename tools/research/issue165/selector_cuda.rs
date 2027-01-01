//! Lazily loaded CUDA Driver and NVRTC for the existing FP64 selector kernel.

#[cfg(target_os = "linux")]
mod linux {
    use crate::selector_runtime::{Outcome, Stats};
    use crate::{CONSTANTS, INPUT_WIDTH, SEGMENT_CONSTANTS, SEGMENT_KERNEL, SEGMENT_WORKSPACE_BYTES,
                TARGETS, TILE, WORKSPACE_BYTES};
    use std::collections::BTreeMap;
    use std::ffi::{c_char, c_int, c_void, CStr, CString};
    use std::mem::size_of_val;
    use std::ptr::{null, null_mut};
    use std::time::Instant;

    type Handle = *mut c_void;
    type Status = c_int;
    type Address = u64;

    #[link(name = "dl")]
    extern "C" {
        fn dlopen(name: *const c_char, flags: c_int) -> Handle;
        fn dlsym(handle: Handle, symbol: *const c_char) -> Handle;
        fn dlclose(handle: Handle) -> c_int;
        fn dlerror() -> *const c_char;
    }

    struct Library(Handle);

    impl Library {
        fn open(names: &[&CStr]) -> Outcome<Self> {
            for name in names {
                // RTLD_NOW resolves all required symbols without exporting them.
                let result = unsafe { dlopen(name.as_ptr(), 2) };
                if !result.is_null() {
                    return Ok(Self(result));
                }
            }
            let error = unsafe { dlerror() };
            if error.is_null() {
                return Err("CUDA library unavailable".into());
            }
            Err(format!("CUDA library unavailable: {}", unsafe { CStr::from_ptr(error) }.to_string_lossy()).into())
        }

        unsafe fn symbol<T: Copy>(&self, name: &CStr) -> Outcome<T> {
            let symbol = dlsym(self.0, name.as_ptr());
            if symbol.is_null() {
                return Err(format!("missing CUDA symbol {}", name.to_string_lossy()).into());
            }
            // The declarations below give each requested C function its Driver/NVRTC signature.
            Ok(std::mem::transmute_copy(&symbol))
        }
    }

    impl Drop for Library {
        fn drop(&mut self) {
            unsafe { dlclose(self.0) };
        }
    }

    macro_rules! table {
        ($name:ident {
            $($field:ident: ($symbol:literal, ($($arg:ty),*) )),+ $(,)?
        }) => {
            struct $name {
                _library: Library,
                $($field: unsafe extern "C" fn($($arg),*) -> Status),+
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
        buffers: BTreeMap<usize, Buffer>,
        reserved: usize,
        segments: bool,
    }

    impl Device {
        pub fn open(segments: bool) -> Outcome<Self> {
            let cu = Driver::open(&[c"libcuda.so.1"])?;
            let nv = Nvrtc::open(&[c"libnvrtc.so.13", c"libnvrtc.so.12", c"libnvrtc.so.11.2", c"libnvrtc.so"])?;
            let (mut ordinal, mut major, mut minor, mut nv_major, mut nv_minor) = (0, 0, 0, 0, 0);
            let mut name = [0; 128];
            let mut context = null_mut();
            unsafe {
                check((cu.init)(0), "cuInit")?;
                check((cu.device)(&mut ordinal, 0), "cuDeviceGet")?;
                check((cu.name)(name.as_mut_ptr(), name.len() as c_int, ordinal), "cuDeviceGetName")?;
                check((cu.attribute)(&mut major, 75, ordinal), "CUDA compute major")?;
                check((cu.attribute)(&mut minor, 76, ordinal), "CUDA compute minor")?;
                check((nv.version)(&mut nv_major, &mut nv_minor), "nvrtcVersion")?;
                let architecture = CString::new(format!("--gpu-architecture=sm_{major}{minor}"))?;
                let identity = format!("{} (CUDA ordinal 0, sm_{major}{minor}, NVRTC {nv_major}.{nv_minor})",
                                       CStr::from_ptr(name.as_ptr()).to_string_lossy());
                check((cu.retain)(&mut context, ordinal), "cuDevicePrimaryCtxRetain")?;
                // Only this thread uses the context, so it can stay current between resident calls.
                let mut opened = Self {
                    cu, nv, ordinal, identity, architecture, context_current: false,
                    module: null_mut(), function: null_mut(), start: null_mut(), end: null_mut(),
                    buffers: BTreeMap::new(), reserved: 0, segments,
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

        fn load(&mut self, stats: &mut Stats) -> Outcome<()> {
            if !self.function.is_null() {
                return Ok(());
            }
            let start = Instant::now();
            let kernel = CString::new(if self.segments { SEGMENT_KERNEL } else { include_str!("kernel.cu") })?;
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
                check((self.cu.function)(&mut self.function, self.module, c"calculate".as_ptr()),
                      "cuModuleGetFunction")?;
            }
            stats.time("module_load_ns", start);
            Ok(())
        }

        pub fn execute(
            &mut self, packed: &[f64], capacity: usize, lanes: usize, generation: u64, stats: &mut Stats,
        ) -> Outcome<(u64, &[f64])> {
            let (constants, control, width, workspace) = if self.segments {
                (SEGMENT_CONSTANTS, 1, TARGETS.len() + 3, SEGMENT_WORKSPACE_BYTES)
            } else {
                (CONSTANTS, 0, TARGETS.len() + 1, WORKSPACE_BYTES)
            };
            if TARGETS.is_empty() || lanes == 0 || lanes > capacity || capacity > TILE
                || packed.len() != constants.len() + 1 + control + capacity * INPUT_WIDTH
                || packed[constants.len()] != lanes as f64
            {
                return Err("invalid CUDA buffer dimensions or lane count".into());
            }
            self.load(stats)?;
            let input_bytes = size_of_val(packed);
            let output_bytes = capacity * width * size_of::<f64>();
            let bytes = input_bytes.checked_add(output_bytes).ok_or("CUDA buffer byte size overflow")?;
            if let std::collections::btree_map::Entry::Vacant(entry) = self.buffers.entry(capacity) {
                let tick = Instant::now();
                let mut address = 0;
                unsafe { check((self.cu.allocate)(&mut address, bytes), "cuMemAlloc")? };
                self.reserved += bytes;
                entry.insert(Buffer { address, download: vec![f64::NAN; capacity * width], uploaded: false });
                stats.time("allocation_ns", tick);
            }
            stats.peak("reserved_peak_bytes", self.reserved + workspace);
            let buffer = self.buffers.get_mut(&capacity).unwrap();
            let (mut input, mut output) = (buffer.address, buffer.address + input_bytes as u64);
            let skip_values = if buffer.uploaded { constants.len() } else { 0 };
            let upload = &packed[skip_values..];
            let upload_bytes = size_of_val(upload);
            let skip_bytes = skip_values * size_of::<f64>();
            let valid_bytes = lanes * width * size_of::<f64>();
            let mut arguments = [(&mut input as *mut Address).cast(), (&mut output as *mut Address).cast()];
            unsafe {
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

                let tick = Instant::now();
                check((self.cu.event_record)(self.start, null_mut()), "cuEventRecord start")?;
                check((self.cu.launch)(self.function, lanes.div_ceil(128) as u32, 1, 1, 128, 1, 1, 0,
                                      null_mut(), arguments.as_mut_ptr(), null_mut()), "cuLaunchKernel")?;
                stats.add("kernel_count", 1);
                check((self.cu.event_record)(self.end, null_mut()), "cuEventRecord end")?;
                check((self.cu.sync)(), "cuCtxSynchronize")?;
                stats.time("kernel_sync_ns", tick);
                let mut milliseconds = 0.0f32;
                check((self.cu.event_elapsed)(&mut milliseconds, self.start, self.end), "cuEventElapsedTime")?;
                if !milliseconds.is_finite() || milliseconds < 0.0 {
                    return Err("invalid CUDA event duration".into());
                }
                stats.add("cuda_event_ns", (f64::from(milliseconds) * 1e6).round() as usize);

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
                    for pointer in self.buffers.values() {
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

#[cfg(target_os = "linux")]
pub use linux::Device;

#[cfg(not(target_os = "linux"))]
pub struct Device;

#[cfg(not(target_os = "linux"))]
impl Device {
    pub fn open(_: bool) -> crate::selector_runtime::Outcome<Self> {
        Err("native selector CUDA requires Linux or WSL".into())
    }

    pub fn identity(&self) -> &str {
        unreachable!("CUDA could not be opened on this platform")
    }

    pub fn execute(
        &mut self, _: &[f64], _: usize, _: usize, _: u64, _: &mut crate::selector_runtime::Stats,
    ) -> crate::selector_runtime::Outcome<(u64, &[f64])> {
        Err("native selector CUDA requires Linux or WSL".into())
    }
}

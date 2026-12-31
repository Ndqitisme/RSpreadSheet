//! Links Microsoft's static WebView2 loader into `x86_64-pc-windows-gnu` builds, so no
//! `WebView2Loader.dll` has to sit next to the executable. MSVC builds get this from
//! `webview2-com-sys` itself.
//!
//! The library was compiled by MSVC and expects a few functions of its C++ runtime, which MinGW
//! does not have. They are defined here under their MSVC names.

use std::ffi::c_void;
use std::sync::atomic::{AtomicI32, AtomicU64, Ordering};

#[link(name = "webview2_loader_static", kind = "static")]
unsafe extern "system" {
    fn CreateCoreWebView2EnvironmentWithOptions();
    fn GetAvailableCoreWebView2BrowserVersionString();
}

unsafe extern "C" {
    fn malloc(size: usize) -> *mut c_void;
    fn free(memory: *mut c_void);
}

/// Resolves both entry points from the static library before the linker reaches the import
/// library that `webview2-com-sys` names.
#[used]
static LOADER: [unsafe extern "system" fn(); 2] = [
    CreateCoreWebView2EnvironmentWithOptions,
    GetAvailableCoreWebView2BrowserVersionString,
];

#[unsafe(export_name = "?nothrow@std@@3Unothrow_t@1@B")]
static NOTHROW: u8 = 0;

/// `operator new(size_t, const std::nothrow_t&)`
#[unsafe(export_name = "??2@YAPEAX_KAEBUnothrow_t@std@@@Z")]
unsafe extern "C" fn new_nothrow(size: usize, _: *const u8) -> *mut c_void {
    unsafe { malloc(size.max(1)) }
}

/// `operator new[](size_t)`, which must not return null
#[unsafe(export_name = "??_U@YAPEAX_K@Z")]
unsafe extern "C" fn new_array(size: usize) -> *mut c_void {
    let memory = unsafe { malloc(size.max(1)) };
    if memory.is_null() {
        std::process::abort();
    }
    memory
}

/// `operator delete(void*, size_t)`
#[unsafe(export_name = "??3@YAXPEAX_K@Z")]
unsafe extern "C" fn delete_sized(memory: *mut c_void, _: usize) {
    unsafe { free(memory) }
}

/// `operator delete[](void*)`
#[unsafe(export_name = "??_V@YAXPEAX@Z")]
unsafe extern "C" fn delete_array(memory: *mut c_void) {
    unsafe { free(memory) }
}

// Function-local statics: 0 = not initialized, -1 = being initialized, `i32::MIN` = ready.
// The compiled code calls the header only while the guard is above the thread's epoch, which stays
// at `i32::MIN` here.

#[unsafe(export_name = "_Init_thread_header")]
extern "C" fn init_thread_header(guard: &AtomicI32) {
    while let Err(state) = guard.compare_exchange(0, -1, Ordering::Acquire, Ordering::Acquire) {
        if state != -1 {
            return;
        }
        std::thread::yield_now();
    }
}

#[unsafe(export_name = "_Init_thread_footer")]
extern "C" fn init_thread_footer(guard: &AtomicI32) {
    guard.store(i32::MIN, Ordering::Release);
}

/// Stack-protection value; the upper 16 bits stay clear, as MSVC does.
#[unsafe(export_name = "__security_cookie")]
static SECURITY_COOKIE: AtomicU64 = AtomicU64::new(0x2B99_2DDF_A232);

/// Runs with the C constructors, before any function of the library.
#[used]
#[unsafe(link_section = ".CRT$XCU")]
static INIT_COOKIE: extern "C" fn() = {
    extern "C" fn init() {
        let mut bytes = [0u8; 8];
        if getrandom::fill(&mut bytes[..6]).is_ok() {
            SECURITY_COOKIE.store(u64::from_le_bytes(bytes) | 1, Ordering::Relaxed);
        }
    }
    init
};

// `__security_check_cookie` runs in function epilogues with the return value still in RAX, so it may
// change nothing but RCX. `_Init_thread_epoch` is thread-local and is addressed through `.tls`.
std::arch::global_asm!(
    ".globl __security_check_cookie",
    "__security_check_cookie:",
    "cmp rcx, qword ptr [rip + __security_cookie]",
    "jne 2f",
    "ret",
    "2:",
    "mov ecx, 2", // FAST_FAIL_STACK_COOKIE_CHECK_FAILURE
    "int 0x29",
    ".section .tls$MMM,\"dw\"",
    ".globl _Init_thread_epoch",
    ".balign 4",
    "_Init_thread_epoch:",
    ".long 0x80000000",
    ".text",
);

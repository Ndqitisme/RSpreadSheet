//! The allocator of the WebAssembly builds: the one of `std`, which takes memory from the browser in
//! large steps instead of 64 KiB at a time.
//!
//! Each request costs the browser time in proportion to the memory already taken. 64 KiB at a time, a
//! workbook that fills 800 MiB spent 18 of its 21 loading seconds on requests.
//!
//! Kept out of `crates/`, where no crate may contain `unsafe`. A crate that builds a `.wasm` links it
//! with `use rspreadsheet_wasm_heap as _;`; on every other target it is empty.

#[cfg(target_arch = "wasm32")]
mod wasm {
    use core::arch::wasm32::memory_size;
    use std::alloc::{GlobalAlloc, Layout, System};
    use std::sync::atomic::{AtomicUsize, Ordering::Relaxed};

    const PAGE: usize = 64 << 10;
    const MIN_STEP: usize = 1 << 20;
    const MAX_STEP: usize = 16 << 20;

    struct LargeSteps;

    #[global_allocator]
    static HEAP: LargeSteps = LargeSteps;

    /// Pages the memory had after the last request.
    static PAGES: AtomicUsize = AtomicUsize::new(0);

    /// Asks for a quarter more right after the allocator had to ask for memory. A block that is
    /// allocated and freed at once leaves the allocator with that room, and costs one request.
    #[inline]
    fn grow_ahead() {
        if memory_size(0) != PAGES.load(Relaxed) {
            grow();
        }
    }

    #[cold]
    #[inline(never)]
    fn grow() {
        let step = (memory_size(0) * PAGE / 4).clamp(MIN_STEP, MAX_STEP);
        if let Ok(room) = Layout::from_size_align(step, 8) {
            // SAFETY: `room` has a size above zero, and the block is freed as it was allocated.
            unsafe {
                let block = System.alloc(room);
                // Without room for the block, the work goes on with what is left.
                if !block.is_null() {
                    System.dealloc(block, room);
                }
            }
        }
        PAGES.store(memory_size(0), Relaxed);
    }

    // SAFETY: every call goes to `System` unchanged.
    unsafe impl GlobalAlloc for LargeSteps {
        #[inline]
        unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
            let block = unsafe { System.alloc(layout) };
            grow_ahead();
            block
        }

        #[inline]
        unsafe fn alloc_zeroed(&self, layout: Layout) -> *mut u8 {
            let block = unsafe { System.alloc_zeroed(layout) };
            grow_ahead();
            block
        }

        #[inline]
        unsafe fn realloc(&self, block: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
            let block = unsafe { System.realloc(block, layout, new_size) };
            grow_ahead();
            block
        }

        #[inline]
        unsafe fn dealloc(&self, block: *mut u8, layout: Layout) {
            unsafe { System.dealloc(block, layout) }
        }
    }
}

//! Memory for bulk edits and for loading files, taken from the browser in large steps.
//!
//! The allocator of WebAssembly asks for more memory 64 KiB at a time, and the browser answers each
//! request with bookkeeping: a fifth of a large paste, and 19 of the 20 seconds that a 483 MiB
//! workbook took to load.

/// Bytes a pasted or moved cell takes, with its place in the shared state and in Undo.
const BYTES_PER_CELL: usize = 1024;
const STEP: usize = 16 << 20;

/// Grows the heap by `bytes` unless it has room for them. A block that is allocated and freed at once
/// leaves the allocator with that room, and costs one request.
pub(crate) fn grow(bytes: usize) {
    if cfg!(target_arch = "wasm32") {
        let mut block = Vec::<u8>::new();
        // Without room for the block, the work goes on with what is left.
        let _ = block.try_reserve_exact(bytes);
        std::hint::black_box(&block);
    }
}

/// Counts the cells of a bulk edit and grows the heap ahead of them.
#[derive(Default)]
pub(crate) struct HeapAhead {
    needed: usize,
}

impl HeapAhead {
    /// Call before writing `cells` more cells.
    pub(crate) fn before(&mut self, cells: usize) {
        self.needed += cells * BYTES_PER_CELL;
        if self.needed >= STEP {
            self.needed = 0;
            grow(STEP);
        }
    }
}

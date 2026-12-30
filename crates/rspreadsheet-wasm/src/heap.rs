//! Memory for bulk edits, taken from the browser in large steps.

/// Bytes a pasted or moved cell takes, with its place in the shared state and in Undo.
const BYTES_PER_CELL: usize = 1024;
#[cfg(target_arch = "wasm32")]
const STEP: usize = 16 << 20;

/// Counts the cells of a bulk edit and grows the heap ahead of them.
///
/// The allocator of WebAssembly asks for more memory 64 KiB at a time, and the browser answers each
/// request with bookkeeping that took a fifth of a large paste. A block that is allocated and freed
/// at once leaves the allocator with room for the next cells, and costs one request.
#[derive(Default)]
pub(crate) struct HeapAhead {
    needed: usize,
}

impl HeapAhead {
    /// Call before writing `cells` more cells.
    pub(crate) fn before(&mut self, cells: usize) {
        self.needed += cells * BYTES_PER_CELL;
        #[cfg(target_arch = "wasm32")]
        if self.needed >= STEP {
            self.needed = 0;
            drop(std::hint::black_box(Vec::<u8>::with_capacity(STEP)));
        }
    }
}

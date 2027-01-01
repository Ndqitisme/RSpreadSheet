//! Finds the arrays near a range without going through every array of the workbook.

use rspreadsheet_model::{CellCoord, CompactSort, CoordHashMap, SheetId, SheetStore, VisualRect};

/// Rows per block, as a shift.
const BLOCK_SHIFT: u32 = 6;
/// An array over more blocks than this is looked at for every range.
const MAX_BLOCKS: u32 = 16;
/// Moved anchors and outdated entries kept on top of the number of arrays.
const SLACK: usize = 1024;

/// Where the arrays of each sheet that was asked about are. An answer may hold an array that has
/// shrunk or gone since.
#[derive(Default)]
pub(crate) struct SpreadIndex {
    sheets: CoordHashMap<SheetId, SheetSpread>,
}

#[derive(Default)]
struct SheetSpread {
    layout: (u64, u64),
    /// Anchors whose array changed after it was filed.
    moved: Vec<CellCoord>,
    rects: CoordHashMap<CellCoord, VisualRect>,
    blocks: CoordHashMap<u32, Vec<CellCoord>>,
    tall: Vec<CellCoord>,
    filed: usize,
}

impl SheetSpread {
    fn file(&mut self, anchor: CellCoord, rect: VisualRect) {
        if self.rects.insert(anchor, rect) == Some(rect) {
            return;
        }
        self.filed += 1;
        let (first, last) = (rect.top_row >> BLOCK_SHIFT, rect.bottom_row >> BLOCK_SHIFT);
        if last - first >= MAX_BLOCKS {
            self.tall.push(anchor);
            return;
        }
        for block in first..=last {
            self.blocks.entry(block).or_default().push(anchor);
        }
    }
}

impl SpreadIndex {
    /// Notes that the array of `anchor` is a different one now.
    pub(crate) fn note(&mut self, anchor: CellCoord) {
        let Some(index) = self.sheets.get_mut(&anchor.sheet) else {
            return;
        };
        index.moved.push(anchor);
        if index.moved.len() > index.rects.len() + SLACK {
            self.sheets.remove(&anchor.sheet);
        }
    }

    /// The arrays on `sheet` that touch `rect`, in order of their anchors. `all` are the anchors on
    /// the sheet, and `rect_of` tells the cells that an array fills or wants to fill.
    pub(crate) fn near(
        &mut self,
        sheet: &SheetStore,
        rect: VisualRect,
        all: impl Iterator<Item = CellCoord>,
        rect_of: impl Fn(CellCoord) -> Option<VisualRect>,
    ) -> Vec<CellCoord> {
        let layout = (sheet.rows.layout_epoch(), sheet.cols.layout_epoch());
        let index = self.sheets.entry(sheet.id).or_default();
        if index.layout != layout || index.filed > 4 * index.rects.len() + SLACK {
            *index = SheetSpread {
                layout,
                moved: all.collect(),
                ..SheetSpread::default()
            };
        }
        for anchor in std::mem::take(&mut index.moved) {
            if let Some(rect) = rect_of(anchor) {
                index.file(anchor, rect);
            }
        }

        let blocks = rect.top_row >> BLOCK_SHIFT..=rect.bottom_row >> BLOCK_SHIFT;
        let touches = |anchor: &CellCoord| index.rects[anchor].intersects(rect);
        let mut found: Vec<CellCoord> = if (blocks.end() - blocks.start()) as usize >= index.blocks.len() {
            index.rects.keys().copied().filter(touches).collect()
        } else {
            blocks
                .filter_map(|block| index.blocks.get(&block))
                .flatten()
                .chain(&index.tall)
                .copied()
                .filter(touches)
                .collect()
        };
        found.compact_sort();
        found.dedup();
        found
    }
}

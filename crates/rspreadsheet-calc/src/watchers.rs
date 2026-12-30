//! Range watchers of a sheet, found by the formula that owns them.

use std::ops::Deref;

use rspreadsheet_model::CompactSort;
use rspreadsheet_model::hash::CoordHashMap;
use rspreadsheet_model::CellCoord;

/// Places in the list held by one formula; almost every formula watches one or two ranges.
#[derive(Clone, Debug)]
enum Places {
    One(u32),
    Many(Vec<u32>),
}

/// `(formula, range)` pairs read as a slice, from which the ranges of one formula can be taken
/// without passing over those of every other formula. The order of the pairs carries no meaning.
#[derive(Clone, Debug)]
pub(crate) struct WatcherList<T> {
    items: Vec<(CellCoord, T)>,
    places: CoordHashMap<CellCoord, Places>,
}

impl<T> Default for WatcherList<T> {
    fn default() -> Self {
        Self {
            items: Vec::new(),
            places: CoordHashMap::default(),
        }
    }
}

impl<T> WatcherList<T> {
    pub(crate) fn push(&mut self, item: (CellCoord, T)) {
        let at = self.items.len() as u32;
        self.places
            .entry(item.0)
            .and_modify(|places| match places {
                Places::One(first) => *places = Places::Many(vec![*first, at]),
                Places::Many(all) => all.push(at),
            })
            .or_insert(Places::One(at));
        self.items.push(item);
    }

    /// Takes out every range `owner` watches.
    pub(crate) fn remove_owner(&mut self, owner: &CellCoord) {
        match self.places.remove(owner) {
            None => {}
            Some(Places::One(at)) => self.take(at),
            Some(Places::Many(mut all)) => {
                // From the end, so that a pair moved into a gap is never one still to be taken.
                all.compact_sort();
                for at in all.into_iter().rev() {
                    self.take(at);
                }
            }
        }
    }

    fn take(&mut self, at: u32) {
        self.items.swap_remove(at as usize);
        let from = self.items.len() as u32;
        let Some((moved, _)) = self.items.get(at as usize) else {
            return;
        };
        match self.places.get_mut(moved) {
            Some(Places::One(place)) => *place = at,
            Some(Places::Many(all)) => {
                if let Some(place) = all.iter_mut().find(|place| **place == from) {
                    *place = at;
                }
            }
            None => {}
        }
    }
}

impl<T> Deref for WatcherList<T> {
    type Target = [(CellCoord, T)];

    fn deref(&self) -> &Self::Target {
        &self.items
    }
}

impl<'a, T> IntoIterator for &'a WatcherList<T> {
    type Item = &'a (CellCoord, T);
    type IntoIter = std::slice::Iter<'a, (CellCoord, T)>;

    fn into_iter(self) -> Self::IntoIter {
        self.items.iter()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use rspreadsheet_model::{ColId, RowId, SheetId};

    fn cell(row: u64) -> CellCoord {
        CellCoord::new(SheetId(0), RowId::new(0, row), ColId::new(0, 1))
    }

    #[test]
    fn removing_a_formula_takes_its_ranges_and_no_others() {
        let mut list = WatcherList::default();
        let mut expected: Vec<(CellCoord, u64)> = Vec::new();
        let mut seed = 7u64;
        for step in 0..4_000u64 {
            seed = seed.wrapping_mul(6_364_136_223_846_793_005).wrapping_add(1);
            let owner = cell((seed >> 33) % 40);
            if (seed >> 50) % 4 == 0 {
                list.remove_owner(&owner);
                expected.retain(|(o, _)| *o != owner);
            } else {
                list.push((owner, step));
                expected.push((owner, step));
            }
            let mut got = list.to_vec();
            got.compact_sort();
            let mut want = expected.clone();
            want.compact_sort();
            assert_eq!(got, want, "after step {step}");
        }
    }
}

//! Sorting that shares one copy of the sort code between all element types.
//!
//! The standard library compiles a separate copy of its sort, about 5 KB, for every element type and
//! every comparison. The engine sorts in about 60 places, so those copies took 7% of its WebAssembly
//! file. Here a list is sorted as a list of positions, by one copy that calls the comparison
//! through a pointer, and the elements then move to their places.

use std::cmp::Ordering;

/// Stable sorts with the results of the methods of the same name on slices.
pub trait CompactSort<T> {
    /// Same result as `slice::sort_by`.
    fn compact_sort_by<F: FnMut(&T, &T) -> Ordering>(&mut self, compare: F);

    /// Same result as `slice::sort_by_key`.
    fn compact_sort_by_key<K: Ord, F: FnMut(&T) -> K>(&mut self, mut key: F) {
        self.compact_sort_by(|a, b| key(a).cmp(&key(b)));
    }

    /// Same result as `slice::sort`.
    fn compact_sort(&mut self)
    where
        T: Ord,
    {
        self.compact_sort_by(T::cmp);
    }
}

impl<T> CompactSort<T> for [T] {
    fn compact_sort_by<F: FnMut(&T, &T) -> Ordering>(&mut self, mut compare: F) {
        let positions = sorted_positions(self.len(), &mut |a, b| compare(&self[a], &self[b]));
        let Some(mut order) = positions else {
            return;
        };
        // The element for place `i` starts at `order[i]`. Each cycle of moves ends where it began.
        for start in 0..order.len() {
            let mut place = start;
            while order[place] != start {
                let from = std::mem::replace(&mut order[place], place);
                self.swap(place, from);
                place = from;
            }
            order[place] = place;
        }
    }
}

/// Positions in sorted order, or `None` for a list that is in order already, as most are.
#[inline(never)]
fn sorted_positions(
    len: usize,
    compare: &mut dyn FnMut(usize, usize) -> Ordering,
) -> Option<Vec<usize>> {
    if (1..len).all(|i| compare(i - 1, i) != Ordering::Greater) {
        return None;
    }
    let mut order: Vec<usize> = (0..len).collect();
    order.sort_by(|a, b| compare(*a, *b));
    Some(order)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sorts_like_the_standard_library() {
        let mut seed = 7u32;
        let mut next = move |below: u32| {
            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            (seed >> 8) % below
        };
        for len in (0..60).chain([200, 1000]) {
            for keys in [1, 3, 50, 100_000] {
                // The second field shows whether equal keys kept their order.
                let list: Vec<(u32, usize)> = (0..len).map(|i| (next(keys), i)).collect();
                let backwards = |a: &(u32, usize), b: &(u32, usize)| b.0.cmp(&a.0);
                let mut expected = list.clone();
                expected.sort_by(backwards);
                let mut sorted = list.clone();
                sorted.compact_sort_by(backwards);
                assert_eq!(sorted, expected);

                let mut expected = list.clone();
                expected.sort_by_key(|e| e.0);
                let mut sorted = list.clone();
                sorted.compact_sort_by_key(|e| e.0);
                assert_eq!(sorted, expected);

                let mut expected: Vec<String> = list.iter().map(|e| e.0.to_string()).collect();
                let mut sorted = expected.clone();
                expected.sort();
                sorted.compact_sort();
                assert_eq!(sorted, expected);
            }
        }
    }
}

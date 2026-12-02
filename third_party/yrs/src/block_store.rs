use crate::block::{Block, BlockRange, BlockRef, ClientID, ItemPtr, ID};
use crate::slice::ItemSlice;
use crate::types::TypePtr;
use crate::update::BlockSet;
use crate::utils::client_hasher::ClientHasher;
use crate::*;
use std::cell::UnsafeCell;
use std::collections::hash_map::Entry;
use std::collections::{BTreeSet, HashMap};
use std::hash::BuildHasherDefault;
use std::ops::{Index, Range};
use std::vec::Vec;

/// A resizable list of blocks inserted by a single client.
#[repr(transparent)]
#[derive(Default)]
pub(crate) struct ClientBlockList {
    inner: Vec<UnsafeCell<Block>>,
}

/// Patched for BetterOffice: the integration work a transaction counts once
/// [crate::TransactionMut::limit_work] sets a budget (see there for the units).
#[derive(Default)]
pub(crate) struct Work {
    pub(crate) steps: u64,
    pub(crate) budget: Option<u64>,
}

/// Blocks a split or a merge moves in a client's list per step, and blocks
/// the struct picker scans on its stack or a pending merge reads per step:
/// a step is about the time one item of a conflict scan takes (85 ns in
/// release), moving a block about 0.7 ns, scanning one about 1.6 ns.
pub(crate) const MOVED_PER_STEP: u64 = 128;
pub(crate) const SCANNED_PER_STEP: u64 = 64;

impl Work {
    pub(crate) fn add(&mut self, steps: u64) {
        self.steps = self.steps.saturating_add(steps);
    }

    /// One step for a split or merge, plus one per [MOVED_PER_STEP] blocks
    /// it moves.
    pub(crate) fn moved(&mut self, blocks: usize) {
        self.add(1 + blocks as u64 / MOVED_PER_STEP);
    }

    /// One step for a scan of blocks, plus one per [SCANNED_PER_STEP].
    pub(crate) fn scanned(&mut self, blocks: usize) {
        self.add(1 + blocks as u64 / SCANNED_PER_STEP);
    }

    pub(crate) fn over(&self) -> bool {
        self.budget.is_some_and(|budget| self.steps > budget)
    }
}

unsafe impl Send for ClientBlockList {}
unsafe impl Sync for ClientBlockList {}

impl ClientBlockList {
    pub fn last(&self) -> Option<BlockRef<'_>> {
        let cell = self.inner.last()?;
        Some(BlockRef::new(cell))
    }

    pub fn clock(&self) -> u32 {
        match self.last() {
            None => 0,
            Some(block) => block.as_ref().next_clock(),
        }
    }

    pub(crate) fn get(&self, index: usize) -> Option<BlockRef<'_>> {
        let cell = self.inner.get(index)?;
        Some(BlockRef::new(cell))
    }

    /// Given a block's identifier clock value, return an offset under which this block could be
    /// found using binary search algorithm, or a index under which this block should be inserted.
    ///
    /// Patched for BetterOffice: `None` for a clock the list does not hold (an
    /// empty list, a clock past its last block or before its first) instead
    /// of a panic.
    pub(crate) fn find_index(&self, clock: u32) -> Option<usize> {
        let mut left = 0;
        let mut right = self.inner.len().checked_sub(1)?;
        let mut block = unsafe { &*self.inner[right].get() };
        let (mut start, mut end) = block.clock_range();
        if start == clock {
            // a common case is to just append a block at the end, so check first if we can do that
            Some(right)
        } else if clock > end {
            None
        } else {
            // Here `clock <= end` and `clock != start`, so `end > 0` and the
            // guess is the first block or the last.
            let mut mid = ((clock / end) * right as u32) as usize;
            while left <= right {
                block = unsafe { &*self.inner[mid].get() };
                (start, end) = block.clock_range();
                if start <= clock {
                    if clock <= end {
                        return Some(mid);
                    }
                    left = mid + 1;
                } else {
                    right = mid.checked_sub(1)?;
                }
                mid = (left + right) / 2;
            }

            None
        }
    }

    /// Attempts to find a Block which contains given clock sequence number within current block
    /// list. Clocks are considered to work in left-side inclusive way, meaning that block with
    /// an ID (<client-id>, 0) and length 2, with contain all elements with clock values
    /// corresponding to {0,1} but not 2.
    fn get_block(&self, clock: u32) -> Option<BlockRef<'_>> {
        let idx = self.find_index(clock)?;
        self.get(idx)
    }

    /// Inserts `cell` at `index`, counting the blocks it moves.
    pub(crate) fn insert(&mut self, index: usize, cell: Block, work: &mut Work) {
        work.moved(self.inner.len() - index);
        self.inner.insert(index, UnsafeCell::new(cell));
    }

    /// Pushes a new block at the end of this block list.
    fn push(&mut self, cell: Block) {
        self.inner.push(UnsafeCell::new(cell));
    }

    /// Returns a number of blocks stored within this list.
    pub fn len(&self) -> usize {
        self.inner.len()
    }

    pub fn iter(&self) -> ClientBlockListIter<'_> {
        ClientBlockListIter(self.inner.iter())
    }

    /// Patched for BetterOffice: merges the blocks around each of a commit's
    /// deleted `ranges` (given from the last) with their left neighbours as
    /// upstream's per-range `squash_left_range_compaction` did, then removes
    /// every merged block in one pass. Removing them range by range moved the
    /// list's tail once per range, quadratic in a commit that deletes in many
    /// places (a DOCX seed deleted a placeholder in each of thousands of
    /// stories). Each merged block went into the nearest kept block on its
    /// left, so the indexes a range reads skip merged ones, as they would be
    /// once removed.
    pub(crate) fn squash_deleted_ranges<'a>(
        &mut self,
        ranges: impl Iterator<Item = &'a Range<u32>>,
        work: &mut Work,
    ) {
        let mut merged: BTreeSet<usize> = BTreeSet::new();
        let kept_left = |merged: &BTreeSet<usize>, mut at: usize| loop {
            at -= 1;
            if !merged.contains(&at) {
                return at;
            }
        };
        for r in ranges {
            // Past the work budget, merge no more.
            if work.over() {
                break;
            }
            // Start with the block after the range's last deleted one.
            let mut found = self.find_index(r.end - 1).unwrap_or_default();
            while merged.contains(&found) {
                found -= 1;
            }
            let mut si = (found + 1..self.inner.len())
                .find(|at| !merged.contains(at))
                .unwrap_or(found);
            let mut rights = Vec::new();
            while si > 0 && self[si].clock_start() >= r.start {
                rights.push(si);
                si = kept_left(&merged, si);
            }
            work.scanned(rights.len());
            for right_index in rights {
                let left_index = kept_left(&merged, right_index);
                let left = unsafe { &mut *self.inner[left_index].get() };
                let right = unsafe { &mut *self.inner[right_index].get() };
                match (left, right) {
                    (Block::GC(left), Block::GC(right)) => {
                        left.len = right.clock - left.clock + right.len;
                        merged.insert(right_index);
                    }
                    (Block::Item(left), Block::Item(right)) => {
                        let mut left = ItemPtr::from(left);
                        let right = ItemPtr::from(right);
                        if left.try_squash(right) {
                            if let Some(key) = right.parent_sub.as_deref() {
                                if let TypePtr::Branch(mut parent) = right.parent {
                                    if let Some(e) = parent.map.get_mut(key) {
                                        if right == *e {
                                            *e = left;
                                        }
                                    }
                                }
                            }
                            merged.insert(right_index);
                        }
                    }
                    _ => { /* cannot squash incompatible types */ }
                }
            }
        }
        self.remove_merged(&merged, work);
    }

    /// Patched for BetterOffice: removes the `merged` blocks, moving each kept
    /// one at most once.
    fn remove_merged(&mut self, merged: &BTreeSet<usize>, work: &mut Work) {
        let Some(&first) = merged.first() else {
            return;
        };
        work.moved(self.inner.len() - first);
        let mut write = first;
        for read in first..self.inner.len() {
            if !merged.contains(&read) {
                self.inner.swap(write, read);
                write += 1;
            }
        }
        self.inner.truncate(write);
    }

    /// Patched for BetterOffice: squashes the block at `right` into the one at
    /// `left` if it can, as [Self::squash_left] did for each pair; the block
    /// at `right` stays in the list.
    fn squash_into(&mut self, left: usize, right: usize) -> bool {
        let left = unsafe { &mut *self.inner[left].get() };
        let right = unsafe { &mut *self.inner[right].get() };
        if !(left.is_deleted() == right.is_deleted()
            && left.same_type(right)
            && left.try_squash(right))
        {
            return false;
        }
        // update parent's map entry if necessary
        if let Block::Item(right) = right {
            if let Some(parent_sub) = &right.parent_sub {
                if let Some(mut parent) = right.parent.as_branch().copied() {
                    let e = parent.map.get_mut(parent_sub).unwrap();
                    if &**e == &**right {
                        *e = left.as_item().unwrap(); // already confirmed they're the same_type
                    }
                }
            }
        }
        true
    }

    /// Patched for BetterOffice: squashes each block from `first` (at least 1)
    /// on into the one on its left where it can, as upstream's commit did with
    /// [Self::squash_left] from the last block back, but from left to right.
    /// Squashing from the right copied the run merged so far at every step,
    /// quadratic in a run; appending each block to the run on its left copies
    /// it once.
    /// The same blocks merge into the same result: whether one merges reads
    /// the run's id, origin, right origin and flags, which are its first
    /// block's and shared by all of it. As upstream, the run reaching `first`
    /// then merges on left while it can. Past the work budget, merge no more.
    pub(crate) fn squash_forward(&mut self, first: usize, work: &mut Work) {
        let mut merged: BTreeSet<usize> = BTreeSet::new();
        let mut head = first - 1;
        for right in first..self.inner.len() {
            if work.over() {
                break;
            }
            if self.squash_into(head, right) {
                merged.insert(right);
            } else {
                head = right;
            }
        }
        if merged.contains(&first) {
            let mut right = first - 1;
            while right > 0 && self.squash_into(right - 1, right) {
                merged.insert(right);
                right -= 1;
            }
        }
        self.remove_merged(&merged, work);
    }

    /// Attempts to squash block at a given `index` with a corresponding block on its left side.
    /// If this succeeds, block under a given `index` will be removed, and its contents will be
    /// squashed into its left neighbor. In such case a squash result will be returned in order to
    /// later on rewire left/right neighbor changes that may have occurred as a result of squashing
    /// and block removal.
    pub(crate) fn squash_left(&mut self, pos: usize, work: &mut Work) -> usize {
        let mut i = pos;
        while i > 0 && self.squash_into(i - 1, i) {
            i -= 1;
        }

        let merged = pos - i;
        if merged > 0 {
            work.moved(self.inner.len() - pos - 1);
            self.inner.drain(i + 1..=pos);
        }
        merged
    }
}

impl Index<usize> for ClientBlockList {
    type Output = Block;

    fn index(&self, index: usize) -> &Self::Output {
        unsafe { &*self.inner[index].get() }
    }
}

pub(crate) struct ClientBlockListIter<'a>(std::slice::Iter<'a, UnsafeCell<Block>>);

impl<'a> Iterator for ClientBlockListIter<'a> {
    type Item = BlockRef<'a>;

    fn next(&mut self) -> Option<Self::Item> {
        let cell = self.0.next()?;
        Some(BlockRef::new(cell))
    }
}

/// Block store is a collection of all blocks known to a document owning instance of this type.
/// Blocks are organized per client ID and contain a resizable list of all blocks inserted by that
/// client.
#[derive(Default)]
pub(crate) struct BlockStore {
    clients: HashMap<ClientID, ClientBlockList, BuildHasherDefault<ClientHasher>>,
    pub(crate) skips: IdSet,
    /// Patched for BetterOffice: see [Work].
    pub(crate) work: Work,
}

pub(crate) type Iter<'a> = std::collections::hash_map::Iter<'a, ClientID, ClientBlockList>;
pub(crate) type IterMut<'a> = std::collections::hash_map::IterMut<'a, ClientID, ClientBlockList>;

impl BlockStore {
    /// Checks if block store is empty. Empty block store doesn't contain any blocks, neither active
    /// nor tombstoned.
    pub fn is_empty(&self) -> bool {
        self.clients.is_empty()
    }

    pub fn is_missing(&self, id: &ID) -> bool {
        id.clock >= self.get_clock(&id.client) || self.skips.contains(id)
    }

    pub fn contains(&self, id: &ID) -> bool {
        if let Some(clients) = self.clients.get(&id.client) {
            id.clock < clients.clock()
        } else {
            false
        }
    }

    pub fn push(&mut self, block: Block) {
        let id = block.id();
        match self.clients.entry(id.client) {
            Entry::Occupied(mut e) => {
                let list = e.get_mut();
                match list.last() {
                    Some(last) if last.as_ref().next_clock() != block.clock_start() => {
                        // this replaces an integrated skip
                        let clock_start = block.clock_start();
                        let mut index = list.find_index(clock_start).unwrap();
                        let skip = unsafe { &*list.inner[index].get() };
                        // Patched for BetterOffice: only a skip is a placeholder. Any
                        // other block there is placed and may be linked: replacing it
                        // would free it while its sequence still points at it. The
                        // new block is linked too, so it is kept alive, unlisted.
                        if !matches!(skip, Block::Skip(_)) || block.next_clock() > skip.next_clock()
                        {
                            std::mem::forget(block);
                            return;
                        }
                        let diff_start = clock_start - skip.clock_start();
                        let diff_end = skip.next_clock() - block.next_clock();
                        if diff_start > 0 {
                            let skip = Block::Skip(BlockRange::new(skip.id(), diff_start));
                            list.insert(index, skip, &mut self.work);
                            index += 1;
                        }
                        if diff_end > 0 {
                            let mut id = block.id();
                            id.clock += block.len();
                            let skip = Block::Skip(BlockRange::new(id, diff_end));
                            list.insert(index + 1, skip, &mut self.work);
                        }
                        self.skips.remove_range(&block.range());
                        list.inner[index] = UnsafeCell::new(block);
                    }
                    _ => list.inner.push(UnsafeCell::new(block)),
                }
            }
            Entry::Vacant(e) => {
                let list = e.insert(ClientBlockList::default());
                list.push(block);
            }
        }
    }

    /// Returns an iterator over the client and block lists pairs known to a current block store.
    pub fn iter(&self) -> Iter<'_> {
        self.clients.iter()
    }

    /// Returns an iterator over the client and mutable block lists pairs known to a current block store.
    pub fn iter_mut(&mut self) -> IterMut<'_> {
        self.clients.iter_mut()
    }

    /// Returns a state vector, which is a compact representation of the state of blocks integrated
    /// into a current block store. This state vector can later be encoded and send to a remote
    /// peers in order to calculate differences between two stored and produce a compact update,
    /// that can be applied in order to fill missing update information.
    pub fn get_state_vector(&self) -> StateVector {
        let mut map: HashMap<ClientID, u32, _> = self
            .clients
            .iter()
            .map(|(client_id, list)| (*client_id, list.clock()))
            .collect();

        for (client, ranges) in self.skips.iter() {
            if let Some(clock) = ranges.clock_start() {
                map.insert(*client, clock);
            }
        }

        StateVector::new(map)
    }

    /// Patched for BetterOffice: the clock below which `client` holds every
    /// block (its state vector entry). Unlike [Self::get_clock] it stops at the
    /// first skip, so it grows when that skip is filled.
    pub(crate) fn get_state(&self, client: &ClientID) -> u32 {
        let first_skip = self
            .skips
            .get(client)
            .and_then(|ranges| ranges.clock_start());
        first_skip.unwrap_or_else(|| self.get_clock(client))
    }

    pub(crate) fn known_state(&self, ss: &BlockSet) -> IdSet {
        let mut known_state = IdSet::default();
        for (client, _) in ss.clients.iter() {
            if let Some(store_structs) = self.clients.get(client) {
                let last = store_structs.last().unwrap().as_ref();
                known_state.insert(ID::new(*client, 0), last.next_clock());
                // remove known items from ss
                if let Some(skips) = self.skips.get(client) {
                    for (skip, _) in skips.iter() {
                        known_state.remove_range(&BlockRange::new(
                            ID::new(*client, skip.start),
                            skip.end - skip.start,
                        ));
                    }
                }
            }
        }
        known_state
    }

    pub(crate) fn get_client(&self, client_id: &ClientID) -> Option<&ClientBlockList> {
        self.clients.get(client_id)
    }

    pub(crate) fn get_client_mut(&mut self, client_id: &ClientID) -> Option<&mut ClientBlockList> {
        self.clients.get_mut(client_id)
    }

    /// Patched for BetterOffice: a client's block list and the work counter.
    pub(crate) fn client_and_work(
        &mut self,
        client_id: &ClientID,
    ) -> Option<(&mut ClientBlockList, &mut Work)> {
        Some((self.clients.get_mut(client_id)?, &mut self.work))
    }

    /// Returns immutable reference to a block, given its pointer. Returns `None` if not such
    /// block could be found.
    pub(crate) fn get_block(&self, id: &ID) -> Option<BlockRef<'_>> {
        let clients = self.clients.get(&id.client)?;
        clients.get_block(id.clock)
    }

    pub(crate) fn get_item(&self, id: &ID) -> Option<ItemPtr> {
        let mut cell = self.get_block(id)?;
        let item = cell.as_item_mut()?;
        Some(ItemPtr::from(&*item))
    }

    /// Returns a block slice that represents a range of data within a particular block containing
    /// provided [ID], starting from that [ID] until the end of the block.
    ///
    /// Example: *for a block `A:1..=5` and id `A:3`, the returned slice will represent `A:3..=5`*.
    pub(crate) fn get_item_clean_start(&self, id: &ID) -> Option<ItemSlice> {
        let ptr = self.get_item(id)?;
        let offset = id.clock - ptr.id().clock;
        Some(ItemSlice::new(ptr, offset, ptr.len() - 1))
    }

    /// Returns a block slice that represents a range of data within a particular block containing
    /// provided [ID], starting from the beginning of the block until the that [ID] (inclusive).
    ///
    /// Example: *for a block `A:1..=5` and id `A:3`, the returned slice will represent `A:1..=3`*.
    pub(crate) fn get_item_clean_end(&self, id: &ID) -> Option<ItemSlice> {
        let ptr = self.get_item(id)?;
        let block_id = ptr.id();
        let offset = id.clock - block_id.clock;
        Some(ItemSlice::new(ptr, 0, offset))
    }

    /// Returns the last observed clock sequence number for a given `client`. This is exclusive
    /// value meaning it describes a clock value of the beginning of the next block that's about
    /// to be inserted. You cannot use that clock value to find any existing block content.
    pub fn get_clock(&self, client: &ClientID) -> u32 {
        if let Some(list) = self.clients.get(client) {
            list.clock()
        } else {
            0
        }
    }

    /// Returns a mutable reference to block list for the given `client`. In case when no such list
    /// existed, a new one will be created and returned.
    pub(crate) fn get_client_blocks_mut(&mut self, client: ClientID) -> &mut ClientBlockList {
        self.clients
            .entry(client)
            .or_insert_with(ClientBlockList::default)
    }

    /// Patched for BetterOffice: [Self::get_client_blocks_mut] and the work
    /// counter.
    pub(crate) fn client_blocks_and_work(
        &mut self,
        client: ClientID,
    ) -> (&mut ClientBlockList, &mut Work) {
        let blocks = self.clients.entry(client).or_default();
        (blocks, &mut self.work)
    }

    /// Given block pointer, tries to split it, returning a true, if block was split in result of
    /// calling this action, and false otherwise.
    pub fn split_block(
        &mut self,
        mut block: ItemPtr,
        offset: u32,
        encoding: OffsetKind,
    ) -> Option<ItemPtr> {
        let id = block.id().clone();
        let blocks = self.clients.get_mut(&id.client)?;
        let index = blocks.find_index(id.clock)?;
        let mut right = block.splice(offset, encoding)?;
        let right_ptr = ItemPtr::from(&mut right);
        blocks.insert(index + 1, right.into(), &mut self.work);

        Some(right_ptr)
    }

    pub(crate) fn split_block_inner(&mut self, block: ItemPtr, offset: u32) -> Option<ItemPtr> {
        self.split_block(block, offset, OffsetKind::Utf16)
    }
}

impl std::fmt::Debug for ClientBlockList {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        std::fmt::Display::fmt(self, f)
    }
}

impl std::fmt::Display for ClientBlockList {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_list().entries(self.inner.iter()).finish()
    }
}

impl std::fmt::Debug for BlockStore {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        std::fmt::Display::fmt(self, f)
    }
}

impl std::fmt::Display for BlockStore {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let mut s = f.debug_struct("");
        for (k, v) in self.clients.iter() {
            s.field(&k.to_string(), v);
        }
        s.finish()
    }
}

#[cfg(test)]
mod find_index_test {
    use super::ClientBlockList;
    use crate::block::{Block, BlockRange, ClientID, ID};

    /// Collected runs of these lengths from clock 0.
    fn list(lens: &[u32]) -> ClientBlockList {
        let mut list = ClientBlockList::default();
        let mut clock = 0;
        for &len in lens {
            list.push(Block::GC(BlockRange::new(
                ID::new(ClientID::new(1), clock),
                len,
            )));
            clock += len;
        }
        list
    }

    // Patched for BetterOffice: a clock the list does not hold finds nothing.
    #[test]
    fn finds_held_clocks_only() {
        assert_eq!(list(&[]).find_index(0), None);
        let one = list(&[1]);
        assert_eq!(one.find_index(0), Some(0));
        assert_eq!(one.find_index(1), None);
        assert_eq!(one.find_index(5), None);
        let several = list(&[2, 1, 3, 1]);
        for (clock, &owner) in [0, 0, 1, 2, 2, 2, 3].iter().enumerate() {
            assert_eq!(several.find_index(clock as u32), Some(owner));
        }
        for clock in [7, 13, 1_000, u32::MAX] {
            assert_eq!(several.find_index(clock), None);
        }
        let mut late = ClientBlockList::default();
        late.push(Block::GC(BlockRange::new(ID::new(ClientID::new(1), 4), 2)));
        assert_eq!(late.find_index(1), None);
        assert_eq!(late.find_index(5), Some(0));
    }
}

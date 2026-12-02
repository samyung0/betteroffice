//! Security regressions for the patched yrs: updates a peer can craft.
//! `third_party/yrs` sits outside the cargo workspace, so its own unit tests
//! never run in CI; these do.

use std::sync::{Arc, Mutex};

use yrs::block::ClientID;
use yrs::encoding::write::Write;
use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::{
    Any, Array, ArrayPrelim, Doc, GetString, ID, Map, MapPrelim, Out, ReadTxn, StateVector, Text,
    Transact, Update, UpdateBlock,
};

/// An update of one client with one item whose content is a single `Any`
/// value starting with `value`, under the root text "t".
fn any_item(value: &[u8]) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.write_var(1u32); // clients
    bytes.write_var(1u32); // structs
    bytes.write_var(77u64); // client
    bytes.write_var(0u32); // clock
    bytes.write_u8(8); // item with Any content, no origins
    bytes.write_var(1u32); // parent is a root, by name
    bytes.write_string("t");
    bytes.write_var(1u32); // one value
    bytes.extend_from_slice(value);
    bytes.write_var(0u32); // empty delete set
    bytes
}

/// `depth` arrays nested in one another around a null.
fn nested_arrays(depth: usize) -> Vec<u8> {
    let mut value = Vec::new();
    for _ in 0..depth {
        value.write_u8(117);
        value.write_var(1u32);
    }
    value.write_u8(126);
    value
}

/// Security regression (notes REVIEW1 M3): an update listing a client with
/// no structs panicked in `BlockSet::exclude` when the document knew that
/// client, killing whatever task applied it.
#[test]
fn a_client_listed_with_no_structs_applies_as_nothing() {
    let doc = Doc::with_client_id(1);
    let text = doc.get_or_insert_text("t");
    text.insert(&mut doc.transact_mut(), 0, "abc");
    let before = doc.transact().state_vector();
    let update = Update::decode_v1(&[0x01, 0x00, 0x01, 0x01, 0x00, 0x18]).unwrap();
    doc.transact_mut().apply_update(update).unwrap();
    assert_eq!(text.get_string(&doc.transact()), "abc");
    assert_eq!(doc.transact().state_vector(), before);
}

/// Security regression (notes REVIEW1 M2): a 20 KB update holding a value
/// nested 10,000 deep overflowed the decoding thread's stack, an abort of the
/// whole process. Decoding stops past 128 levels with an error, also on a
/// thread with a tokio worker's 2 MiB stack.
#[test]
fn a_value_nested_past_128_levels_is_refused_at_decode() {
    assert!(Update::decode_v1(&any_item(&nested_arrays(128))).is_ok());
    assert!(Update::decode_v1(&any_item(&nested_arrays(129))).is_err());
    let deep = any_item(&nested_arrays(10_000));
    let refused = std::thread::Builder::new()
        .stack_size(2 << 20)
        .spawn(move || Update::decode_v1(&deep).is_err())
        .unwrap()
        .join()
        .unwrap();
    assert!(refused);
}

/// Security regression (yrs find-index, 2026-10-22): a lookup of a clock the
/// store does not hold, such as an id an update names, finds nothing. Here
/// the client holds one unit.
#[test]
fn a_lookup_past_a_single_unit_finds_nothing() {
    let doc = Doc::with_client_id(1);
    let text = doc.get_or_insert_text("t");
    text.insert(&mut doc.transact_mut(), 0, "a");
    let client = ClientID::new(1);
    let txn = doc.transact();
    let store = txn.store();
    assert!(store.get_item(&ID::new(client, 0)).is_some());
    for clock in [1, 5, 1_000] {
        assert!(store.get_item(&ID::new(client, clock)).is_none());
        assert!(store.get_block_range(&ID::new(client, clock)).is_none());
        assert_eq!(store.blocks_in(&client, clock..clock + 1).count(), 0);
    }
}

/// Security regression (yrs find-index, 2026-10-22): as above, for a client
/// holding several blocks, while every held clock still finds the block
/// holding it.
#[test]
fn a_lookup_past_several_blocks_finds_nothing() {
    let doc = Doc::with_client_id(1);
    let text = doc.get_or_insert_text("t");
    // Typed at the start, so no block merges with the one before: clocks 0,
    // 1-3 and 4.
    for typed in ["a", "xyz", "b"] {
        text.insert(&mut doc.transact_mut(), 0, typed);
    }
    let client = ClientID::new(1);
    let txn = doc.transact();
    let store = txn.store();
    for (clock, start, len) in [(0, 0, 1), (1, 1, 3), (2, 1, 3), (3, 1, 3), (4, 4, 1)] {
        let (range, _) = store.get_block_range(&ID::new(client, clock)).unwrap();
        assert_eq!((range.clock, range.len), (start, len), "clock {clock}");
    }
    for clock in [5, 9, 1_000, u32::MAX] {
        assert!(store.get_item(&ID::new(client, clock)).is_none());
        assert!(store.get_block_range(&ID::new(client, clock)).is_none());
        assert_eq!(
            store
                .blocks_in(&client, clock..clock.saturating_add(1))
                .count(),
            0
        );
    }
}

// Stored states (gc on) and updates from replicas that never saw the
// deletion, written by browser Yjs 13.6.31, which gives the expected texts.
// The root text "content" holds paragraphs as embedded texts.

/// "L", then a deleted paragraph that held three units.
const L_GONE3: &[u8] = &[
    1, 3, 1, 0, 4, 1, 7, 99, 111, 110, 116, 101, 110, 116, 1, 76, 129, 1, 0, 1, 0, 3, 1, 1, 1, 1, 4,
];
/// "L", a deleted paragraph of three units, "R".
const L_GONE3_R: &[u8] = &[
    1, 4, 1, 0, 4, 1, 7, 99, 111, 110, 116, 101, 110, 116, 1, 76, 129, 1, 0, 1, 0, 3, 132, 1, 1, 1,
    82, 1, 1, 1, 1, 4,
];
/// "L", then a deleted empty paragraph.
const L_GONE_EMPTY: &[u8] = &[
    1, 2, 1, 0, 4, 1, 7, 99, 111, 110, 116, 101, 110, 116, 1, 76, 129, 1, 0, 1, 1, 1, 1, 1, 1,
];
/// A deleted paragraph holding an empty embedded text.
const GONE_NESTED: &[u8] = &[
    1, 2, 1, 0, 1, 1, 7, 99, 111, 110, 116, 101, 110, 116, 1, 0, 1, 1, 1, 1, 0, 2,
];
/// A deleted paragraph with one unit and an attribute.
const GONE_ATTRIBUTE: &[u8] = &[
    1, 2, 1, 0, 1, 1, 7, 99, 111, 110, 116, 101, 110, 116, 1, 0, 2, 1, 1, 1, 0, 3,
];
/// "abc" with "b" deleted (a deleted item, not collected).
const A_DELETED_C: &[u8] = &[
    1, 3, 1, 0, 4, 1, 7, 99, 111, 110, 116, 101, 110, 116, 1, 97, 129, 1, 0, 1, 132, 1, 1, 1, 99,
    1, 1, 1, 1, 1,
];
/// A live paragraph "hel world" after deletions, then a deleted paragraph
/// whose children are collected (clocks 15..24).
const LIVE_THEN_GONE: &[u8] = &[
    1, 8, 1, 0, 7, 1, 7, 99, 111, 110, 116, 101, 110, 116, 6, 40, 0, 1, 0, 4, 116, 121, 112, 101,
    1, 119, 1, 112, 40, 0, 1, 0, 2, 105, 100, 1, 119, 2, 115, 49, 4, 0, 1, 0, 3, 104, 101, 108,
    129, 1, 5, 2, 132, 1, 7, 6, 32, 119, 111, 114, 108, 100, 129, 1, 0, 1, 0, 9, 1, 1, 2, 6, 2, 14,
    10,
];

/// One "X" of client 10 with origin `origin` and right origin `right`.
const fn x_between(origin: [u8; 2], right: [u8; 2]) -> [u8; 12] {
    [
        1, 1, 10, 0, 196, origin[0], origin[1], right[0], right[1], 1, 88, 0,
    ]
}

struct Case {
    name: &'static str,
    state: &'static [u8],
    updates: &'static [&'static [u8]],
    text: &'static str,
    collected: bool,
}

const CASES: &[Case] = &[
    Case {
        name: "origin and right origin collected",
        state: L_GONE3_R,
        updates: &[&x_between([1, 2], [1, 3])],
        text: "LR",
        collected: true,
    },
    Case {
        name: "origin collected, no right origin",
        state: L_GONE3,
        updates: &[&[1, 1, 10, 0, 132, 1, 4, 1, 88, 0]],
        text: "L",
        collected: true,
    },
    Case {
        name: "right origin collected, no origin",
        state: L_GONE3,
        updates: &[&[1, 1, 10, 0, 68, 1, 2, 1, 88, 0]],
        text: "L",
        collected: true,
    },
    Case {
        name: "parent is a collected type",
        state: L_GONE_EMPTY,
        updates: &[&[1, 1, 10, 0, 4, 0, 1, 1, 1, 88, 0]],
        text: "L",
        collected: true,
    },
    Case {
        name: "parent is a collected unit",
        state: GONE_NESTED,
        updates: &[&[1, 1, 10, 0, 4, 0, 1, 1, 1, 88, 0]],
        text: "",
        collected: true,
    },
    Case {
        name: "after an item that was collected on arrival",
        state: L_GONE3,
        updates: &[
            &x_between([1, 2], [1, 3]),
            &[1, 1, 11, 0, 196, 10, 0, 1, 3, 1, 89, 0],
        ],
        text: "L",
        collected: true,
    },
    Case {
        name: "the same two items in one update",
        state: L_GONE3,
        updates: &[&[
            2, 1, 11, 0, 196, 10, 0, 1, 3, 1, 89, 1, 10, 0, 196, 1, 2, 1, 3, 1, 88, 0,
        ]],
        text: "L",
        collected: true,
    },
    Case {
        name: "map entry whose origin is a collected value",
        state: GONE_ATTRIBUTE,
        updates: &[&[
            1, 1, 10, 0, 168, 1, 2, 1, 119, 5, 114, 105, 103, 104, 116, 1, 1, 1, 2, 1,
        ]],
        text: "",
        collected: true,
    },
    Case {
        name: "origin collected, right origin live",
        state: LIVE_THEN_GONE,
        updates: &[&x_between([1, 20], [1, 8])],
        text: "[hel world]",
        collected: true,
    },
    Case {
        name: "origin live, right origin collected",
        state: LIVE_THEN_GONE,
        updates: &[&x_between([1, 8], [1, 20])],
        text: "[hel world]",
        collected: true,
    },
    Case {
        name: "control: origin deleted but held as an item",
        state: A_DELETED_C,
        updates: &[&x_between([1, 1], [1, 2])],
        text: "aXc",
        collected: false,
    },
];

/// The root's strings, with each embedded paragraph's text in brackets.
fn content_text(doc: &Doc) -> String {
    let root = doc.get_or_insert_text("content");
    let txn = doc.transact();
    root.diff(&txn, YChange::identity)
        .into_iter()
        .map(|chunk| match chunk.insert {
            Out::Any(Any::String(text)) => text.to_string(),
            Out::YXmlText(paragraph) => format!("[{}]", paragraph.get_string(&txn)),
            other => panic!("unexpected chunk {other:?}"),
        })
        .collect()
}

/// Security regression (yrs GC neighbours, 2026-10-23): an item next to a
/// collected unit is collected, as in Yjs: each update's items integrate as
/// collected units over their whole length, the client's clock advances, and
/// the document's text equals Yjs's. Fails if the patch in `src/update.rs`
/// (missing_dependency) is reverted.
#[test]
fn an_item_next_to_a_collected_unit_is_collected_as_in_yjs() {
    for case in CASES {
        let doc = Doc::with_client_id(999);
        doc.transact_mut()
            .apply_update(Update::decode_v1(case.state).unwrap())
            .unwrap();
        for bytes in case.updates {
            let update = Update::decode_v1(bytes).unwrap();
            let items: Vec<(ID, u32)> = update
                .blocks()
                .filter_map(|block| match block {
                    UpdateBlock::Item(item) => Some((*item.id(), item.len())),
                    _ => None,
                })
                .collect();
            doc.transact_mut().apply_update(update).unwrap();
            let txn = doc.transact();
            let store = txn.store();
            assert!(store.pending_update().is_none(), "{}: pending", case.name);
            for (id, len) in items {
                assert_eq!(
                    txn.state_vector().get(&id.client),
                    id.clock + len,
                    "{}: clock of {id}",
                    case.name
                );
                let (range, item) = store.get_block_range(&id).unwrap();
                assert!(range.clock <= id.clock && id.clock + len <= range.clock + range.len);
                assert_eq!(
                    item.is_none(),
                    case.collected,
                    "{}: {id} collected",
                    case.name
                );
            }
        }
        assert_eq!(content_text(&doc), case.text, "{}", case.name);
    }
}

/// Whether each client's ranges in `set` are ascending and apart, as Yjs
/// writes a delete set.
fn ascending(set: &yrs::IdSet) -> bool {
    set.iter().all(|(_, ranges)| {
        let ranges: Vec<_> = ranges.iter().collect();
        ranges.windows(2).all(|pair| pair[0].end < pair[1].start)
    })
}

/// Each update `doc` writes from here on.
fn written(doc: &Doc) -> (yrs::Subscription, Arc<Mutex<Vec<Vec<u8>>>>) {
    let updates = Arc::new(Mutex::new(Vec::new()));
    let seen = Arc::clone(&updates);
    let subscription = doc
        .observe_update_v1(move |_, event| seen.lock().unwrap().push(event.update.clone()))
        .unwrap();
    (subscription, updates)
}

/// The delete set of the last update in `updates`.
fn last_deletes(updates: &Mutex<Vec<Vec<u8>>>) -> yrs::IdSet {
    let bytes = updates.lock().unwrap().pop().unwrap();
    Update::decode_v1(&bytes).unwrap().delete_set().clone()
}

fn ranges(set: &yrs::IdSet) -> usize {
    set.iter().map(|(_, ranges)| ranges.iter().count()).sum()
}

/// One-unit deletions of `client` at `clocks`, in that order, as an update.
fn deletions(client: u64, clocks: impl ExactSizeIterator<Item = u32>) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.write_var(0u32); // no structs
    bytes.write_var(1u32); // one client deletes
    bytes.write_var(client);
    bytes.write_var(clocks.len() as u32);
    for clock in clocks {
        bytes.write_var(clock);
        bytes.write_var(1u32);
    }
    bytes
}

/// Security regression (Capy admission audit, 2026-12-01): a transaction
/// kept its deleted ids sorted by inserting each in place, so every id
/// deleted out of clock order moved all after it: a peer's 100,000
/// one-unit deletions written backwards, or a local delete running right
/// to left, cost quadratic moves. They are appended and sorted once, so
/// the transaction's set and the update it writes come out ascending and
/// apart however the ids came. Fails if one comes out of order.
#[test]
fn deletions_out_of_clock_order_leave_a_sorted_delete_set() {
    let doc = Doc::with_client_id(1);
    let text = doc.get_or_insert_text("t");
    text.insert(&mut doc.transact_mut(), 0, &"ab".repeat(1_000));
    let (_local, local) = written(&doc);
    {
        let mut txn = doc.transact_mut();
        for at in (0..1_000).rev() {
            text.remove_range(&mut txn, 2 * at, 1);
        }
        txn.commit();
        assert!(ascending(txn.delete_set()));
        let update = Update::decode_v1(&txn.encode_update_v1()).unwrap();
        assert!(ascending(update.delete_set()));
    }
    assert_eq!(text.get_string(&doc.transact()), "b".repeat(1_000));
    let deleted = last_deletes(&local);
    assert!(ascending(&deleted));
    assert_eq!(ranges(&deleted), 1_000);

    let peer = Doc::with_client_id(2);
    let text = peer.get_or_insert_text("t");
    text.insert(&mut peer.transact_mut(), 0, &"ab".repeat(1_000));
    let (_remote, remote) = written(&peer);
    let backwards = deletions(2, (0..1_000).rev().map(|at| 2 * at));
    peer.transact_mut()
        .apply_update(Update::decode_v1(&backwards).unwrap())
        .unwrap();
    assert_eq!(text.get_string(&peer.transact()), "b".repeat(1_000));
    assert!(ascending(&last_deletes(&remote)));
}

/// Security regression (Capy admission audit, 2026-12-01): deleting a type
/// deletes its content, in list order, which runs against clock order for
/// values each put first: the cascade's ids came in backwards, interleaved
/// with a second list's. The update names them ascending and apart, and a
/// peer applying it deletes the list and keeps the other. Fails if the
/// cascade's set comes out of order or the peer reads it differently.
#[test]
fn a_cascade_against_clock_order_leaves_a_sorted_delete_set() {
    let doc = Doc::with_client_id(1);
    let map = doc.get_or_insert_map("m");
    {
        let mut txn = doc.transact_mut();
        let first = map.insert(&mut txn, "first", ArrayPrelim::default());
        let second = map.insert(&mut txn, "second", ArrayPrelim::default());
        for value in 0..1_000 {
            first.insert(&mut txn, 0, value);
            second.insert(&mut txn, 0, value);
        }
    }
    let peer = Doc::with_client_id(2);
    let state = doc
        .transact()
        .encode_state_as_update_v1(&StateVector::default());
    peer.transact_mut()
        .apply_update(Update::decode_v1(&state).unwrap())
        .unwrap();
    let (_writes, writes) = written(&doc);
    map.remove(&mut doc.transact_mut(), "first");
    let update = writes.lock().unwrap().pop().unwrap();
    let deleted = Update::decode_v1(&update).unwrap().delete_set().clone();
    assert!(ascending(&deleted));
    // The list's own item and each of its values, apart from the other's.
    assert_eq!(ranges(&deleted), 1_001);
    peer.transact_mut()
        .apply_update(Update::decode_v1(&update).unwrap())
        .unwrap();
    let txn = peer.transact();
    let map = txn.get_map("m").unwrap();
    assert!(map.get(&txn, "first").is_none());
    let Some(Out::YArray(second)) = map.get(&txn, "second") else {
        panic!("second list gone");
    };
    assert_eq!(second.len(&txn), 1_000);
}

/// Security regression (Capy admission audit, 2026-12-01): yrs deleted a
/// type's content and collected it by recursion, once per level, so a chain
/// of 8,000 nested maps and the deletion of its top overflowed a server
/// worker's 2 MiB stack, which aborts the process. Both walk an explicit
/// stack: a chain of 20,000 deleted locally, and by a peer's update naming
/// only its top, stays on a 2 MiB thread. Fails by aborting the test.
#[test]
fn a_deep_chain_is_deleted_and_collected_on_a_small_stack() {
    let left = std::thread::Builder::new()
        .stack_size(2 << 20)
        .spawn(|| {
            let doc = Doc::with_client_id(1);
            let root = doc.get_or_insert_map("blocks");
            {
                let mut txn = doc.transact_mut();
                let mut current: yrs::MapRef = root.insert(&mut txn, "d", MapPrelim::default());
                for _ in 1..20_000 {
                    current = current.insert(&mut txn, "k", MapPrelim::default());
                }
            }
            let peer = Doc::with_client_id(2);
            let state = doc
                .transact()
                .encode_state_as_update_v1(&StateVector::default());
            peer.transact_mut()
                .apply_update(Update::decode_v1(&state).unwrap())
                .unwrap();
            root.remove(&mut doc.transact_mut(), "d");
            peer.transact_mut()
                .apply_update(Update::decode_v1(&deletions(1, std::iter::once(0))).unwrap())
                .unwrap();
            let blocks = peer.get_or_insert_map("blocks");
            (root.len(&doc.transact()), blocks.len(&peer.transact()))
        })
        .unwrap()
        .join()
        .unwrap();
    assert_eq!(left, (0, 0));
}

/// Security regression (Capy admission audit, 2026-12-01): an open
/// transaction keeps the ids it deletes appended until it commits, so the
/// update it writes before then (`encode_update_v1`) sorts a copy. After
/// deletions running right to left, two per unit pair, the update names each
/// pair as one range, ascending and apart, and a peer holding the same state
/// applies it to the same text. Fails if the copy comes out of order or
/// unmerged.
#[test]
fn an_update_written_before_its_commit_names_sorted_merged_deletions() {
    let doc = Doc::with_client_id(1);
    let text = doc.get_or_insert_text("t");
    text.insert(&mut doc.transact_mut(), 0, &"abc".repeat(1_000));
    let peer = Doc::with_client_id(2);
    let state = doc
        .transact()
        .encode_state_as_update_v1(&StateVector::default());
    peer.transact_mut()
        .apply_update(Update::decode_v1(&state).unwrap())
        .unwrap();
    let update = {
        let mut txn = doc.transact_mut();
        for at in (0..1_000).rev() {
            text.remove_range(&mut txn, 3 * at + 1, 1);
        }
        for at in (0..1_000).rev() {
            text.remove_range(&mut txn, 2 * at + 1, 1);
        }
        txn.encode_update_v1()
    };
    let deleted = Update::decode_v1(&update).unwrap().delete_set().clone();
    assert!(ascending(&deleted));
    assert_eq!(ranges(&deleted), 1_000);
    peer.transact_mut()
        .apply_update(Update::decode_v1(&update).unwrap())
        .unwrap();
    let peer_text = peer.get_or_insert_text("t");
    assert_eq!(peer_text.get_string(&peer.transact()), "a".repeat(1_000));
    assert_eq!(text.get_string(&doc.transact()), "a".repeat(1_000));
}

/// Security regression (Capy admission audit, 2026-12-01): ids a
/// transaction appends out of order are merged into those it holds sorted,
/// a few one by one and more in one pass, so an update that deletes nothing
/// or deletes in order costs no pass over the set (a room's load replays
/// every row in the transaction its base filled). A peer's deletions in any
/// order, after others in the same transaction, leave the set that
/// inserting each gives. Fails if the merge loses, repeats or misorders a
/// range.
#[test]
fn deletions_out_of_order_merge_into_the_sorted_set() {
    let mut seed = 7u64;
    let mut next = move |bound: u32| {
        seed = seed
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        ((seed >> 33) as u32) % bound
    };
    let doc = Doc::with_client_id(1);
    doc.get_or_insert_text("t")
        .insert(&mut doc.transact_mut(), 0, &"x".repeat(4_000));
    let state = doc
        .transact()
        .encode_state_as_update_v1(&StateVector::default());
    for appended in [1usize, 3, 8, 9, 40, 400] {
        for round in 0..20 {
            let peer = Doc::with_client_id(2);
            peer.transact_mut()
                .apply_update(Update::decode_v1(&state).unwrap())
                .unwrap();
            let mut first: Vec<u32> = (0..30).map(|_| next(4_000)).collect();
            first.sort_unstable();
            first.dedup();
            let then: Vec<u32> = (0..appended).map(|_| next(4_000)).collect();
            let mut expected = yrs::IdSet::new();
            for &clock in first.iter().chain(&then) {
                expected.insert(ID::new(ClientID::new(1), clock), 1);
            }
            let mut txn = peer.transact_mut();
            for clocks in [&first, &then] {
                let bytes = deletions(1, clocks.iter().copied());
                txn.apply_update(Update::decode_v1(&bytes).unwrap())
                    .unwrap();
            }
            assert_eq!(
                txn.delete_set(),
                &expected,
                "{appended} appended, round {round}"
            );
        }
    }
}

/// One-character items of client 2 at the clocks of `clocks`, typed after
/// client 1's first unit and each after the one before, as separate structs
/// of one update.
fn typed_run(clocks: std::ops::Range<u32>) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.write_var(1u32);
    bytes.write_var(clocks.len() as u32);
    bytes.write_var(2u64);
    bytes.write_var(clocks.start);
    for clock in clocks {
        bytes.write_u8(0x80 | 4); // an origin, a string
        match clock {
            0 => {
                bytes.write_var(1u64);
                bytes.write_var(0u32);
            }
            _ => {
                bytes.write_var(2u64);
                bytes.write_var(clock - 1);
            }
        }
        bytes.write_string("y");
    }
    bytes.write_var(0u32);
    bytes
}

/// Security regression (Capy 2 s cap review, 2026-12-02): at commit yrs
/// merged a run of new items from its last one back, so each merge copied,
/// and counted the UTF-16 units of, the run merged so far: 160,000
/// one-character items of one 1.1 MB update held the commit 8.4 s in a
/// release build. The fork appends each item to the run on its left. Such a
/// run ends as one item holding all of it, and a run of 2,000 encodes the
/// same as the run applied one item per update. Fails if the run is not
/// merged into one, if it encodes otherwise, or by taking minutes, as
/// before, in a debug build.
#[test]
fn a_long_run_of_new_items_merges_left_to_right_into_one() {
    let room = || {
        let doc = Doc::with_client_id(1);
        doc.get_or_insert_text("t")
            .insert(&mut doc.transact_mut(), 0, "x");
        doc
    };
    let apply = |doc: &Doc, bytes: &[u8]| {
        doc.transact_mut()
            .apply_update(Update::decode_v1(bytes).unwrap())
            .unwrap();
    };
    let state = |doc: &Doc| {
        doc.transact()
            .encode_state_as_update_v1(&StateVector::default())
    };
    let long = room();
    apply(&long, &typed_run(0..160_000));
    let text = long.get_or_insert_text("t").get_string(&long.transact());
    assert_eq!(text, format!("x{}", "y".repeat(160_000)));
    let encoded = Update::decode_v1(&state(&long)).unwrap();
    let of_two = encoded
        .blocks()
        .filter(|block| {
            matches!(block, UpdateBlock::Item(item) if item.id().client == ClientID::new(2))
        })
        .count();
    assert_eq!(of_two, 1);

    let (at_once, one_by_one) = (room(), room());
    apply(&at_once, &typed_run(0..2_000));
    for clock in 0..2_000 {
        apply(&one_by_one, &typed_run(clock..clock + 1));
    }
    assert_eq!(state(&at_once), state(&one_by_one));
}

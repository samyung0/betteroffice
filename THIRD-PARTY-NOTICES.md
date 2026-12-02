# Third-party notices

This file records third-party software included in, or from which substantial
portions of, this repository derive, together with the applicable licenses.
Entries are appended as new third-party material is incorporated.

---

## eigenpal docx editor

The API design and portions of the TypeScript packages in this repository
derive from the eigenpal docx editor (upstream repository:
https://github.com/eigenpal/docx-editor, mirrored at
https://github.com/sorenlouv/docx-editor), published on npm as the following
packages (last release: 1.9.0):

- `@eigenpal/docx-editor-core`
- `@eigenpal/docx-editor-react`
- `@eigenpal/docx-editor-vue`
- `@eigenpal/docx-editor-i18n`
- `@eigenpal/docx-editor-agents`
- `@eigenpal/nuxt-docx-editor`

License: Apache License, Version 2.0 (per the `license` field of the published
package metadata and the `LICENSE` file shipped in the packages).
Copyright 2026 EigenPal Inc.

The license terms are identical to this repository's root `LICENSE`; that
file serves as the copy of the license for this derivation.

---

## Carlito (metric-compatible with Calibri)

`crates/xlsx-raster/assets/Carlito-Regular.ttf` is vendored unmodified from
the google/fonts repository, `ofl/carlito` (https://github.com/google/fonts);
upstream project https://github.com/googlefonts/carlito. The bytes are
compiled into the `betteroffice-xlsx-raster` crate via `include_bytes!`, and
shared unmodified by the `betteroffice-vsdx-raster` crate through the same path.

Copyright 2013 The Carlito Project Authors, with Reserved Font Name "Carlito".

License: SIL Open Font License, Version 1.1
(`crates/xlsx-raster/assets/OFL.txt`).

---

## Bundled font binaries (`packages/fonts`, `packages/fonts-latin`, `packages/fonts-cjk`, `packages/fonts-intl`)

Font binaries are vendored and redistributed in the published
`@betteroffice/fonts-latin`, `@betteroffice/fonts-cjk`, and `@betteroffice/fonts-intl` packages. All are licensed
under the SIL Open Font License, Version 1.1. Each package ships the applicable
license texts, with the copyright notices they cover, under its `LICENSES/`
directory; those files are the authoritative copies for redistribution.

`packages/fonts/assets` sources and `packages/fonts-latin/assets` pack - 70 faces:

- **Carlito** (4 faces) — Copyright 2013 The Carlito Project Authors, with
  Reserved Font Name "Carlito". From google/fonts `ofl/carlito`; upstream
  https://github.com/googlefonts/carlito. `LICENSES/OFL-Carlito.txt`.
- **Caladea** (4 faces) — Copyright 2012 The Caladea Project Authors. From
  google/fonts `ofl/caladea`; upstream
  https://github.com/huertatipografica/Caladea. `LICENSES/OFL-Caladea.txt`.
- **Liberation Sans / Serif / Mono** (12 faces) — Digitized data copyright (c)
  2010 Google Corporation; Copyright (c) 2012 Red Hat, Inc., with Reserved Font
  Name "Liberation". From the Liberation Fonts 2.1.5 release,
  https://github.com/liberationfonts/liberation-fonts.
  `LICENSES/OFL-Liberation.txt`.
- **Noto Sans Arabic, Noto Naskh Arabic** (3 faces) — Copyright 2022 The Noto
  Project Authors. From https://github.com/notofonts/notofonts.github.io;
  upstream https://github.com/notofonts/arabic. `LICENSES/OFL-NotoArabic.txt`.
- **Noto Sans Hebrew** (2 faces) — Copyright 2022 The Noto Project Authors.
  From https://github.com/notofonts/notofonts.github.io; upstream
  https://github.com/notofonts/hebrew. `LICENSES/OFL-NotoSansHebrew.txt`. The
  regular face is also compiled into the `betteroffice-vsdx-raster` tests via
  `include_bytes!`.
- **Gelasio** (4 faces): Copyright 2022 The Gelasio Project Authors,
  https://github.com/SorkinType/Gelasio. `LICENSES/OFL-Gelasio.txt`.
- **Comic Relief** (2 faces): Copyright 2013 The Comic Relief Project Authors,
  https://github.com/loudifier/Comic-Relief. `LICENSES/OFL-ComicRelief.txt`.
- **Inter** (4 faces): Copyright 2020 The Inter Project Authors,
  https://github.com/rsms/inter. `LICENSES/OFL-Inter.txt`.
- **Roboto** (4 faces): Copyright 2011 The Roboto Project Authors,
  https://github.com/googlefonts/roboto-classic. `LICENSES/OFL-Roboto.txt`.
- **Source Sans 3** (4 faces): Copyright 2010-2020 Adobe, with Reserved Font
  Name "Source". `LICENSES/OFL-SourceSans3.txt`.
- **DM Sans** (4 faces): Copyright 2014 The DM Sans Project Authors,
  https://github.com/googlefonts/dm-fonts. `LICENSES/OFL-DMSans.txt`.
- **DM Serif Display** (2 faces): Copyright 2014-2018 Adobe, with Reserved Font
  Name "Source"; Copyright 2019 Google LLC. `LICENSES/OFL-DMSerifDisplay.txt`.
- **Open Sans** (4 faces): Copyright 2020 The Open Sans Project Authors,
  https://github.com/googlefonts/opensans. `LICENSES/OFL-OpenSans.txt`.
- **Selawik** (5 faces): Copyright 2015 Microsoft Corporation, with Reserved
  Font Name "Selawik". Vendored unmodified from https://github.com/microsoft/Selawik.
  `LICENSES/OFL-Selawik.txt`.
- **Montserrat** (4 faces): Copyright 2024 The Montserrat.Git Project Authors,
  https://github.com/JulietaUla/Montserrat. `LICENSES/OFL-Montserrat.txt`.
- **Poppins** (4 faces): Copyright 2020 The Poppins Project Authors,
  https://github.com/itfoundry/Poppins. `LICENSES/OFL-Poppins.txt`.
- **Oswald** (2 faces): Copyright 2016 The Oswald Project Authors,
  https://github.com/googlefonts/OswaldFont. `LICENSES/OFL-Oswald.txt`.
- **Heebo** (2 faces): Copyright 2014 The Heebo Project Authors,
  https://github.com/OdedEzer/heebo. `LICENSES/OFL-Heebo.txt`.

`packages/fonts-cjk/assets` — 5 faces:

- **Noto Sans SC / TC / JP / KR** (4 faces) — Copyright 2014-2021 Adobe, with
  Reserved Font Name "Source".
- **Noto Serif SC** (1 face) — Copyright 2017-2024 Adobe, with Reserved Font
  Name "Source".

Both are static `SubsetOTF` Regulars from
https://github.com/notofonts/noto-cjk. `LICENSES/OFL-NotoCJK.txt`.

`packages/fonts-intl/assets` contains hinted static Noto coverage faces for
international scripts, stored with lossless Zstandard compression. Sources:
https://github.com/notofonts/notofonts.github.io. The decoded fonts retain
their copyright notices. `LICENSES/OFL-Noto.txt` contains the OFL 1.1 text.

---

## yrs (vendored copy)

`third_party/yrs` is the `yrs` 0.27.3 crate from crates.io (upstream
https://github.com/y-crdt/y-crdt). Its sources are byte-identical apart from
the changes below, each marked "Patched for BetterOffice" in the code.

Text:

- one match arm in `clean_format_gap` (`src/types/text.rs`) that counts a
  shared type as content;
- `Text::apply_delta_as_yjs` (`src/types/text.rs`, with
  `yjs_clean_format_gap`): a delta whose deletions clean the format items
  they leave behind as Yjs 13.6.31's `deleteText` does, for the native Office
  rebase (tested in `crates/office-service`, which CI runs);
- `insert_attributes` and `insert_negated_attributes` (`src/types/text.rs`)
  write an edit's format items in key order, not in hash order, so one edit
  writes the same items in every run and layout (tests in
  `crates/docx-edit/tests/yrs_format_order.rs`, which CI runs);
- a split at a UTF-16 offset inside a surrogate pair, at a slice boundary or
  in an `ItemContent` split, gives two replacement characters as Yjs does,
  instead of panicking (`split_str_utf16_lossy` in `src/block.rs`, with a unit
  test);
- `find_position` (`src/types/text.rs`) takes a live item's length, which is
  its content's UTF-16 length, in a UTF-16 walk instead of counting each
  string's characters again, so placing an edit costs one step per item
  before it (positions across surrogate pairs are tested in
  `crates/docx-edit/tests/raw_ops_surrogate_boundaries.rs`, which CI runs).

Transactions and updates:

- a transaction reads its insert set instead of building whole state vectors
  to tell what it inserted (`emit_update_v1`/`v2` and `write_blocks_since` in
  `src/store.rs`, `encode_update` and `add_changed_type` in
  `src/transaction.rs`, `event_keys` in `src/types/mod.rs`), so its cost no
  longer grows with every client the document saw. One result differs from a
  state-vector diff. A struct that arrives before one its client wrote earlier
  is integrated behind a skip, where the state vector stops. Its
  transaction's update now holds that struct (upstream sent none), and later
  transactions count it as made before them, so changes to it raise events
  (upstream counted it as new and raised none). Tests are in
  `crates/docx-edit/tests/yrs_transaction_work.rs`, which pins the skip case;
- a commit merges the blocks around each deleted range as upstream does, then
  removes every merged block from a client's list in one pass
  (`ClientBlockList::squash_deleted_ranges` in `src/block_store.rs`, called
  by `try_squash_with` in `src/id_set.rs`); upstream moved the list's tail
  once per range, quadratic in a commit that deletes in many places (tested
  in `crates/docx-edit/tests/yrs_squash_once.rs`);
- a commit merges the run of blocks it inserted from left to right, each
  block onto the head of its run, and removes the merged blocks in one pass
  (`ClientBlockList::squash_forward` in `src/block_store.rs`, called by
  `src/transaction.rs`); an item's merged length adds the two lengths
  (`Item::try_squash` in `src/block.rs`). Upstream merged right to left,
  copying the run so far and counting its UTF-16 length again at every
  block, quadratic in the run. The merged blocks are the same (tested in
  `crates/pptx-edit/tests/yrs_hostile.rs`);
- a pending update waits on each client's held state (`BlockStore::get_state`
  in `src/block_store.rs`, used by `src/update.rs` and `src/transaction.rs`)
  instead of its clock past skips, and on every client its stacked structs
  wait on, so structs that arrive before one they depend on are applied once
  it arrives (tests in `crates/docx-edit/tests/yrs_pending.rs`);
- `Update::decode` (`src/update.rs`) refuses an update in which a client's
  section starts inside or before an earlier one for that client, which yrs
  placed twice (CI runs its test in `crates/pptx-edit/tests/yrs_memory.rs`);
- limits for hostile input. `Any` decoding stops at `MAX_DECODE_DEPTH` (128)
  nesting levels (`src/any.rs`). No decoder reserves memory from a length the
  input declares: `src/any.rs`, the client and struct lists in
  `src/update.rs`, `src/state_vector.rs`, `src/id_set.rs`,
  `src/sync/awareness.rs` and two `ItemContent` decoders in `src/block.rs`.
  The `Any` one reserves its declared count up to the bytes left
  (`Decoder::remaining`, `src/updates/decoder.rs`; 0 for a decoder that does
  not say), so it keeps no spare slots.
  An update listing a client with no structs applies as nothing
  (`src/update.rs`). Tests are in `crates/pptx-edit/tests/yrs_hostile.rs` and
  `yrs_decode_alloc.rs`, and in `tests/decode_memory.rs` with its `[[test]]`
  entry in the crate's `Cargo.toml`;
- checked UTF-8 decoding instead of `from_utf8_unchecked` at three call sites
  (`src/encoding/read.rs`, `src/updates/decoder.rs`, `src/lib.rs`), so both
  update decoders reject invalid strings (see issue #224), with a unit test;
- a work counter with an optional budget (`Work` in `src/block_store.rs`,
  `TransactionMut::limit_work` and `work` in `src/transaction.rs`,
  `UpdateError::WorkBudgetExceeded` in `src/error.rs`).
  - Integration counts each item a conflict scan passes, each step of a map
    key's walk, the blocks a split or merge moves, picker switches and pending
    merges (`src/block.rs`, `src/update.rs`, `src/transaction.rs`,
    `src/id_set.rs`, `src/store.rs`).
  - Past the budget, `apply_update` stops before the next struct, a scan
    stops and the commit merges no more; the document must then be dropped.
  - A budget ends with its transaction (tests in
    `crates/pptx-edit/tests/yrs_placement.rs`);
- `BlockPicker::next` (`src/update.rs`) takes the next struct in a loop, not
  a call per drained client, so a chain of 20,000 clients no longer
  overflows the stack (tests in `crates/pptx-edit/tests/yrs_placement.rs`);
- `BlockStore::push` (`src/block_store.rs`) replaces only a skip; a block
  already placed stays, so it is never freed while its sequence links it
  (tests in `crates/pptx-edit/tests/yrs_placement.rs`);
- an item next to a collected unit (its origin or right origin) is collected
  too, as in Yjs 13.6.31's `Item.getMissing` (`missing_dependency` in
  `src/update.rs`; tests in `crates/pptx-edit/tests/yrs_hostile.rs`);
- `ClientBlockList::find_index` (`src/block_store.rs`) answers `None` for a
  clock its list does not hold (an empty list, a clock past its last block
  or before its first) instead of panicking, so `Store::get_item`,
  `get_block_range` and `blocks_in` find nothing for an id the document does
  not hold (tests in `crates/pptx-edit/tests/yrs_hostile.rs`, with a unit
  test);
- `TransactionMut::drop` (`src/transaction.rs`) skips the commit while a
  panic unwinds through it, so a second panic cannot abort the process; the
  document must then be dropped (tests in
  `crates/pptx-edit/tests/yrs_placement.rs`);
- a transaction appends the ids it deletes (`IdRanges::push` in `src/ids.rs`,
  `IdSet::push` in `src/id_set.rs`, `TransactionMut::push_delete` and the
  delete and integration sites in `src/transaction.rs` and `src/block.rs`),
  noting per client how many of its ranges are still sorted when one lands
  out of order, and merges only those into the sorted ones
  (`squash_deletes`, `IdRanges::squash_from`: a few inserted one by one as
  upstream did, more in one pass) when `apply_update` returns and as the
  commit starts, after the format cleanup and after the after-transaction
  callbacks (and in `UndoManager`'s, `src/undo.rs`); `encode_update` writes
  them sorted at any time. Upstream inserted each in place, so ids deleted
  out of clock order moved every one after them, quadratic in a transaction
  deleting many; an update that deletes nothing, or in order, costs no pass
  over the set, which a room's load fills from its base before replaying
  every row (tests in `crates/pptx-edit/tests/yrs_hostile.rs`);
- `TransactionMut::delete` (`src/transaction.rs`) deletes a type's content,
  and `Item::gc` (`src/block.rs`) collects it, from an explicit stack instead
  of a call per level, so a deep chain of nested types and the deletion of
  its top no longer overflow the stack (tests in
  `crates/pptx-edit/tests/yrs_hostile.rs`).

Undo and garbage collection:

- `follow_redone` (`src/store.rs`) keeps the offset into each redone item, as
  Yjs's `followRedone` does, so a sticky index inside a multi-unit item that
  Undo and Redo restored resolves to the same unit, and Undo after a delete,
  Undo and Redo removes only its own step instead of the text typed before it,
  with unit tests;
- `UndoManager::try_process` (`src/undo.rs`) redoes a step's items in the
  order its deletions list them, as Yjs does, not in hash order, so restored
  copies get the same clocks every time and a later Undo no longer deletes a
  neighbouring copy that merged with its own (tests in
  `crates/pptx-edit/tests/yrs_undo_order.rs`, which CI runs);
- the same function deletes no more units of a redone copy than its step
  inserted (as y-crdt PR #674), so Undo no longer takes a peer's restored
  text along with the copy it merged into;
- `Item::gc` (`src/block.rs`) and `GCCollector::collect_marked` (`src/gc.rs`)
  collect a collected type's children even when Undo keeps them, as Yjs does
  (upstream PR #682), so none is left pointing into the type's freed branch,
  and `UndoManager::try_process` (`src/undo.rs`) skips an inserted item whose
  redone copy was collected instead of dropping the whole step (CI runs
  their tests in `crates/pptx-edit/tests/yrs_undo.rs` and `yrs_memory.rs`);
- `Item::redo` (`src/block.rs`) lets Undo restore a map value past a value
  set concurrently that lost (deleted, its origin the value being restored,
  the winner to its right), so Undo of a concurrent set no longer leaves the
  key without a value; every other value blocks as in Yjs, a live one and a
  removal of the current value alike, also when that was the concurrent
  winner (Epo 2026-10-08 narrow Undo rule); a value is
  restored under its own parent, as Yjs 13.6.31 does (#757); and a restored
  value's parents are kept, as Yjs's `keepItem` does (CI runs the tests in
  `crates/pptx-edit/tests/yrs_undo.rs` and `convergence.rs`,
  `crates/docx-edit/tests/yrs_memory.rs` and `concurrent_undo.rs`, and
  `crates/betteroffice-xlsx/tests/stable_collaboration.rs`);
- `Item::redo` (`src/block.rs`) keeps the right neighbour a restored list
  item's trace finds only when it lies after the item's left neighbour, else
  takes the item now after the left, as a local insert does; a traced right
  with more than 4,096 items between the left and it gives way to the item
  after the left too. A trace through a copy an earlier Undo made can land at
  or before the left, and a copy whose right origin comes before its origin
  is placed by each replica's block boundaries, so peers and reloads read it
  elsewhere (tests in `crates/pptx-edit/tests/yrs_undo.rs`, which CI runs);
- `UndoManager::clear_undo` and `clear_redo` (`src/undo.rs`) clear only their
  own stack (tested in `crates/pptx-edit/tests/yrs_undo.rs`);
- `UndoManager::adopt_concurrent_edits` and `forward_concurrent_edits`
  (`src/undo.rs`), `TransactionMut::redundant_deletes` (`src/transaction.rs`),
  and in `UndoManager::try_process` and `Item::redo` (`src/block.rs`) an item
  restored into a copy an earlier Undo made comes after that copy's items and
  a value its writer's collection emptied blocks nothing: a manager that opts
  in keeps what a peer's update does inside content one of its steps deleted,
  so an Undo brings that content back with the peer's edits (Epo 2026-11-04,
  Q549; tests in `crates/pptx-edit/tests/yrs_undo_concurrent_delete.rs` and
  `concurrent_delete_undo.rs`, and `crates/docx-edit/tests/concurrent_delete_undo.rs`,
  which CI runs).

Read-only accessors, for structure walks and guards that compute no index:

- `Item::origin`, `right_origin`, `left`, `right`, `parent_sub`, `content`,
  `update_parent` (with `UpdateParent`), `parent_branch` and `redone` (the
  local link from a deleted item to the copy Undo or Redo made of it)
  (`src/block.rs`);
- `Branch::start`, `item`, `entry_item` and `map_items` (`src/branch.rs`);
- `Update::blocks` and `UpdateBlock` (`src/update.rs`, re-exported in
  `src/lib.rs`);
- `Store::get_item`, `get_block_range`, `blocks_in` (a client's blocks over a
  clock range, found with one search) and `next_live_item` (the first live
  item right of a deleted one, so the DOCX editor finds the field an edit
  ends at) (`src/store.rs`, with unit tests and tests in `crates/docx-edit`);
- `StickyIndex::get_offsets` (`src/sticky_index.rs`), which resolves many
  indexes in one walk as `get_offset` resolves each, with unit tests;
- `StickyIndex::at_many` (`src/sticky_index.rs`), which places many indexes in
  one walk as `at` places each, so a DOCX seed anchors all of a story's
  bookmarks and field boundaries in linear time (tested in
  `crates/docx-edit/tests/yrs_sticky_batch.rs`).

Its `Cargo.toml` also has a `[lints]` block that allows its upstream warnings.

The workspace and `fuzz` substitute it for the registry crate via
`[patch.crates-io]`, so it is compiled into the crates that use `yrs` and their
WASM builds; crates published to crates.io depend on the registry crate.

Copyright (c) 2020 Bartosz Sypytkowski, Kevin Jahns.

License: MIT (`third_party/yrs/LICENSE`).

---

## xlsx-populate blank workbook

`crates/office-service/starters/blank.xlsx` is the blank workbook Microsoft
Excel saved for xlsx-populate (https://github.com/dtjohnson/xlsx-populate,
`blank/blank.xlsx`), with the saving machine's path (`x15ac:absPath`) removed
from `xl/workbook.xml`. It is compiled into the `betteroffice-office-service`
crate via `include_bytes!` as the workbook the agent's `create` starts from.

Copyright (c) 2015 Dave Johnson.

License: MIT (`crates/office-service/starters/NOTICE.md`).

---

## python-docx default template

`crates/office-service/starters/blank.docx` is python-docx's default template
(https://github.com/python-openxml/python-docx,
`src/docx/templates/default.docx`), with its core properties emptied
(`docProps/core.xml`). It is compiled into the
`betteroffice-office-service` crate via `include_bytes!` as the document the
agent's `create` starts from.

Copyright (c) 2013 Steve Canny.

License: MIT (`crates/office-service/starters/NOTICE.md`).

---

## Zstandard decoder

`crates/betteroffice-fonts/vendor/zstd/zstddeclib.c` is the decompression-only amalgamation generated from
`facebook/zstd` v1.5.7, https://github.com/facebook/zstd/releases/tag/v1.5.7.
It is compiled into the `betteroffice-fonts` crate for native targets, so the
native engines and the native npm bindings link it; wasm
builds decode zstd with `ruzstd` instead.

Copyright (c) Meta Platforms, Inc. and affiliates. All rights reserved.

License: BSD-3-Clause (`crates/betteroffice-fonts/vendor/zstd/LICENSE`). The same
upstream notice is included under `packages/fonts/LICENSES/BSD-3-Clause-Zstandard.txt`,
and in each native platform package.

---

## ruzstd and twox-hash

Wasm builds of the font decoder, the standalone `fontpack.wasm` and the docx,
pptx, xlsx and vsdx wasm engines, link `ruzstd` 0.9.1, a zstd decoder in Rust,
https://github.com/KillingSpark/zstd-rs, and `twox-hash` 2 for its frame
checksums, https://github.com/shepmaster/twox-hash.

Copyright (c) 2019 Moritz Borcherding
Copyright (c) 2015 Jake Goulding

License: MIT. The unmodified upstream licences are included under
`packages/fonts/LICENSES/MIT-ruzstd.txt` and
`packages/fonts/LICENSES/MIT-twox-hash.txt`, and in the docx, pptx, xlsx and vsdx
packages, for decoder redistribution.

---

## lol_alloc

The standalone font decoder links `lol_alloc` 0.4.1's single-threaded freelist
allocator, https://github.com/Craig-Macomber/lol_alloc.

Copyright (c) 2022 Craig

License: MIT. The unmodified upstream licence is included under
`packages/fonts/LICENSES/MIT-lol_alloc.txt` for decoder redistribution.

---

## wuff

The internal font decoder links `wuff` 0.2.9 for WOFF2 reconstruction,
https://github.com/nicoburns/wuff. Its wasm feature set excludes brotli and
flate2. The native pack builder enables brotli for reference verification.

Copyright (c) 2013-2017 by the WOFF2 Authors.
Copyright (c) 2025 by Nico Burns.

License: MIT. The unmodified upstream licence is included under
`packages/fonts/LICENSES/MIT-wuff.txt`, in the docx, pptx, xlsx and vsdx packages,
and in each native platform package, which link it through
`betteroffice-fonts`.

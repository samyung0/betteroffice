#![allow(
    clippy::cloned_ref_to_slice_refs,
    clippy::collapsible_if,
    clippy::collapsible_match,
    clippy::doc_lazy_continuation,
    clippy::excessive_precision,
    clippy::field_reassign_with_default,
    clippy::if_same_then_else,
    clippy::inconsistent_digit_grouping,
    clippy::items_after_test_module,
    clippy::large_enum_variant,
    clippy::manual_contains,
    clippy::manual_is_multiple_of,
    clippy::manual_pattern_char_comparison,
    clippy::manual_repeat_n,
    clippy::manual_unwrap_or,
    clippy::map_clone,
    clippy::int_plus_one,
    clippy::needless_lifetimes,
    clippy::nonminimal_bool,
    clippy::unnecessary_mut_passed,
    clippy::useless_asref,
    clippy::obfuscated_if_else,
    clippy::too_many_arguments,
    clippy::trim_split_whitespace,
    clippy::type_complexity,
    clippy::unnecessary_filter_map,
    clippy::unnecessary_lazy_evaluations,
    clippy::unnecessary_sort_by
)]

//! The collaborative editing schema used by every DOCX editing slice.
//!
//! The load-bearing rule is that a Word story is one continuous [`yrs::TextRef`].
//!
//! OOXML maps to yrs as follows:
//!
//! - a story's ordered `w:p` stream -> one Y.Text stored under its ID in the `stories` Y.Map;
//! - each `w:p` boundary -> one countable Y.Text embed whose nested Y.Map carries `paraId`,
//!   `pStyle`, `alignment`, and paragraph-change values;
//! - adjacent `w:r` properties -> Y.Text formatting attributes (`bold`, `italic`, `fontFamily`,
//!   `fontSize`, `color`, plus opaque attributes);
//! - `w:ins` / `w:del` -> `ins` / `del` Y.Text formatting attributes. A suggested deletion is
//!   retained text with a `del` attribute, never a CRDT deletion;
//! - `w:commentRangeStart` / `w:commentRangeEnd` -> encoded [`StickyIndex`] pairs in the side
//!   `comments` Y.Map. Starts use [`Assoc::After`], ends use [`Assoc::Before`].
//!
//! Internal IDs are `{clientID}:{counter}`. Dense integer `w:id` values are an export concern and
//! must be minted only while serializing OOXML.

use std::collections::{BTreeMap, HashMap};
use std::fmt;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

use yrs::types::text::YChange;
use yrs::types::{Attrs, DeepObservable, Delta};
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;
use yrs::{
    Any, Assoc, ClientID, Doc, In, IndexedSequence, Map, MapPrelim, MapRef, OffsetKind, Options,
    Out, ReadTxn, StateVector, StickyIndex, Subscription, Text, TextPrelim, TextRef, Transact,
    Update,
};

mod ctx;
mod deterministic;
mod fmath;
mod format;
mod op;
mod ops;
mod presence;
mod queries;
mod raw;
mod read_state;
mod search;
mod seed;
mod segments;
mod undo;

pub mod canonical;
pub mod engine;
pub mod frame_delta;

pub use canonical::{CanonicalItem, checksum, project_story, story_checksum, to_canonical_bytes};
pub use ctx::{EditCtx, EditOrigin, SuggestCtx};
pub use engine::{EngineSession, EngineStats};
pub use format::{
    ColorPatch, FontFamilyPatch, FormatPolicy, HYPERLINK, InlineFormatDelta, Patch, SimpleFormat,
    StrikePatch, UnderlinePatch, highlight_color_name,
};
pub use op::{Loc, LocRange, OpError, OpResult, Receipt, SplitReceipt};
pub use ops::paragraph::{
    INDENT_STEP_TWIPS, MergeDirection, ParaAttrDelta, ParaSelector, STYLE_CONTROLLED_PARA_ATTRS,
    STYLE_NUMBERING_ATTRS, TabStop,
};
pub use ops::resolve::ChangeTarget;
pub use ops::table::{CellLoc, TableLocator, TableRange, TableReceipt};
pub use ops::text::RichRun;
pub use ops::toc::{TOC_INSTRUCTION, TocField, TocHeading, TocLayout, TocReceipt};
pub use queries::{
    ChangeInfo, ChangeKind, CommentInfo, FindMatch, FindOptions, LayoutBridge, NavDirection,
    NavUnit, PageContent, PageParagraph, SelectionInfo, TextView,
};
pub use raw::RawOp;
pub use read_state::{RevisionInfo, SelectionContextInfo, TriState};
pub use search::{TextSearchError, TextSearchMatch};
pub use seed::{
    MEDIA_REF_PREFIX, SEED_CLIENT_ID, SeedResolution, package_media, parse_docx_for_edit,
    seed_from_docx, seed_parsed_docx, seed_parsed_docx_for_view, seed_parsed_docx_in_place,
};
use segments::SegmentIndex;
pub use undo::{DocUndoManager, UNDO_CAPTURE_TIMEOUT_MS, UNDO_DEPTH, UndoCaptureMode, UndoSession};

#[cfg(feature = "wasm")]
pub mod wasm;
// Linear memory grows in large steps (crates/wasm-alloc).
#[cfg(all(feature = "wasm", target_arch = "wasm32"))]
use wasm_alloc as _;

const STORIES: &str = "stories";
const COMMENTS: &str = "comments";
mod bookmarks;
/// Largest yrs update a replica accepts, as in PPTX.
pub const MAX_UPDATE_BYTES: usize = 64 * 1024 * 1024;
const PILCROW_KIND: &str = "pilcrow";
/// Embed payload key holding the authored XML an unedited object replays on save.
const SOURCE_XML: &str = "sourceXml";
const KIND_KEY: &str = "_kind";
const PARA_ID: &str = "paraId";
const INS: &str = "ins";
const DEL: &str = "del";
/// Paragraph-mark insertion revision (suggested split), stored on the pilcrow map.
const PPR_INS: &str = "pPrIns";
/// Paragraph-mark deletion revision (suggested merge/delete), stored on the pilcrow map.
const PPR_DEL: &str = "pPrDel";
/// Paragraph-property revision, stored as OOXML-compatible change records on the pilcrow map.
const PPR_CHANGE: &str = "pPrChange";
/// `_kind` of a hard-break embed.
const BREAK_KIND: &str = "break";

pub type EditResult<T> = Result<T, EditError>;
pub type StoryId = String;
pub type ParagraphId = String;
pub type CommentId = String;
pub type RevisionId = String;

/// Cooperative durable authorship metadata for one suggested operation.
///
/// `date` is supplied by the host so native, WASM, and agent peers share one clock policy. yrs
/// transaction origins remain a separate concern used for local-only undo and authority policy.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Author {
    pub name: String,
    pub date: String,
}

impl Author {
    pub fn new(name: impl Into<String>, date: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            date: date.into(),
        }
    }
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Position {
    pub story: StoryId,
    /// UTF-16 units, with every embed (including a pilcrow) counting as one unit.
    pub index: u32,
}

impl Position {
    pub fn new(story: impl Into<StoryId>, index: u32) -> Self {
        Self {
            story: story.into(),
            index,
        }
    }
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct StoryRange {
    pub story: StoryId,
    pub start: u32,
    pub end: u32,
}

impl StoryRange {
    pub fn new(story: impl Into<StoryId>, start: u32, end: u32) -> Self {
        Self {
            story: story.into(),
            start,
            end,
        }
    }

    pub(crate) fn len(&self) -> EditResult<u32> {
        self.end
            .checked_sub(self.start)
            .ok_or(EditError::InvalidRange {
                start: self.start,
                end: self.end,
            })
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct ParagraphProperties {
    pub para_id: ParagraphId,
    pub values: BTreeMap<String, Any>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum SegmentContent {
    Text(String),
    Pilcrow(ParagraphProperties),
    /// A non-pilcrow map embed. The public read surface exposes the discriminator
    /// and payload so save can reconstruct structural tables and inline atoms.
    OtherEmbed {
        kind: String,
        payload: BTreeMap<String, Any>,
    },
}

#[derive(Clone, Debug, PartialEq)]
pub struct StorySegment {
    pub content: SegmentContent,
    pub attributes: BTreeMap<String, Any>,
}

/// Every story's bookmark and field-boundary positions from one scan of the
/// bookmarks map, for [`EditingDoc::story_segments_with`] while the document
/// does not change.
pub struct BookmarkPositions(HashMap<String, Vec<(u32, Any)>>);

/// Every story's bookmark and field-boundary anchors, decoded but not resolved.
type BookmarkAnchors = HashMap<String, Vec<(Any, StickyIndex)>>;

#[derive(Clone, Debug, PartialEq)]
pub struct ParagraphSnapshot {
    pub para_id: ParagraphId,
    pub text: String,
    pub properties: BTreeMap<String, Any>,
}

/// One paragraph of a [`EditingDoc::seed_story`] batch.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct SeedParagraph {
    pub text: String,
    pub p_style: String,
    pub alignment: String,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CommentAnchor {
    pub story: StoryId,
    pub start: StickyIndex,
    pub end: StickyIndex,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ResolvedCommentAnchor {
    pub story: StoryId,
    pub start: u32,
    pub end: u32,
}

#[derive(Debug, Clone, Eq, PartialEq)]
pub enum EditError {
    StoryExists(String),
    StoryNotFound(String),
    CommentNotFound(String),
    ParagraphNotFound(String),
    InvalidRange { start: u32, end: u32 },
    OutOfBounds { index: u32, len: u32 },
    ExpectedPilcrow { story: String, index: u32 },
    CannotMergeFinalParagraph { story: String, index: u32 },
    InvalidComment(String),
    InvalidStateVector(String),
    InvalidUpdate(String),
    ReservedParagraphKey(String),
}

impl fmt::Display for EditError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::StoryExists(id) => write!(f, "story {id:?} already exists"),
            Self::StoryNotFound(id) => write!(f, "story {id:?} was not found"),
            Self::CommentNotFound(id) => write!(f, "comment {id:?} was not found"),
            Self::ParagraphNotFound(id) => write!(f, "paragraph {id:?} was not found"),
            Self::InvalidRange { start, end } => write!(f, "invalid range {start}..{end}"),
            Self::OutOfBounds { index, len } => {
                write!(f, "index {index} is outside the story length {len}")
            }
            Self::ExpectedPilcrow { story, index } => {
                write!(f, "expected a pilcrow embed at {story}:{index}")
            }
            Self::CannotMergeFinalParagraph { story, index } => {
                write!(f, "cannot merge the final paragraph at {story}:{index}")
            }
            Self::InvalidComment(message) => write!(f, "invalid comment: {message}"),
            Self::InvalidStateVector(message) => write!(f, "invalid yrs state vector: {message}"),
            Self::InvalidUpdate(message) => write!(f, "invalid yrs update: {message}"),
            Self::ReservedParagraphKey(key) => {
                write!(f, "paragraph property {key:?} is managed by the schema")
            }
        }
    }
}

impl std::error::Error for EditError {}

/// Per-story values built at one committed epoch. Older values are never served, so the
/// first value of a newer epoch drops them all at once (upstream #908): reading every
/// story once after an edit stays linear in the story count.
struct EpochCache<T> {
    epoch: u64,
    entries: HashMap<Box<str>, Arc<T>>,
}

impl<T> Default for EpochCache<T> {
    fn default() -> Self {
        Self {
            epoch: 0,
            entries: HashMap::new(),
        }
    }
}

impl<T> EpochCache<T> {
    fn get(&self, story_id: &str, epoch: u64) -> Option<Arc<T>> {
        if self.epoch != epoch {
            return None;
        }
        self.entries.get(story_id).cloned()
    }

    fn insert(&mut self, story_id: &str, epoch: u64, value: Arc<T>) {
        if epoch < self.epoch {
            return;
        }
        if epoch > self.epoch {
            self.entries.clear();
            self.epoch = epoch;
        }
        self.entries.insert(story_id.into(), value);
    }
}

/// The revision each story last changed at (upstream #912, #1530). Every
/// committed change to the stories map stamps the stories it touched
/// (content, embedded maps, the story entry itself) with the next revision.
/// `marked` is the revision each story last changed at by anything that can
/// add a tracked change or a field keeping one ([`item_change`]); typing,
/// deleting and paragraph breaks outside tracked changes leave it.
/// `structure` moves on with each change that can add, remove or reshape a
/// table: a table embed inserted or deleted, a table's keys set, a story
/// added or removed.
#[derive(Default)]
struct StoryRevisions {
    current: u64,
    structure: u64,
    stamped: HashMap<Arc<str>, u64>,
    marked: HashMap<Arc<str>, u64>,
}

/// A story's revisions in [`StoryRevisions`]: `(stamped, marked)`.
type StoryStamp = (u64, u64);

/// The format keys whose ranges are tracked changes.
const TRACKED_FORMATS: [&str; 3] = [INS, DEL, "rPrChange"];

/// The paragraph mark keys holding tracked changes, as `list_changes` reads
/// them.
const MARK_CHANGE_KEYS: [&str; 4] = [PPR_INS, PPR_DEL, PPR_CHANGE, "_originalRunBoundaries"];

/// The kind an embed's map names, read also from a map this commit deleted
/// (its entries keep their content until the commit's garbage collection).
fn embed_kind(item: yrs::block::ItemPtr) -> Option<Arc<str>> {
    let yrs::block::ItemContent::Type(branch) = item.content() else {
        return None;
    };
    let entry = branch.entry_item(KIND_KEY)?;
    if entry.is_deleted() && !item.is_deleted() {
        return None;
    }
    match entry.content() {
        yrs::block::ItemContent::Any(values) => match values.last() {
            Some(Any::String(kind)) => Some(Arc::clone(kind)),
            _ => None,
        },
        _ => None,
    }
}

/// Whether a tracked-change format is open right before `item`: the format
/// markers left of it back to a paragraph mark `index` knows, then the
/// formats open after that mark; back to the story's start without one.
/// `index` is the story's segment index in step with the state before the
/// commit: a tracked format the commit inserted or deleted left of that mark
/// marks the story by itself.
fn tracked_format_open_before(item: yrs::block::ItemPtr, index: Option<&SegmentIndex>) -> bool {
    let mut decided = [false; TRACKED_FORMATS.len()];
    let mut left = item.left();
    while let Some(prev) = left {
        left = prev.left();
        if prev.is_deleted() {
            continue;
        }
        match prev.content() {
            yrs::block::ItemContent::Format(key, value) => {
                if let Some(at) = TRACKED_FORMATS
                    .iter()
                    .position(|tracked| **key == **tracked)
                    && !decided[at]
                {
                    if **value != Any::Null {
                        return true;
                    }
                    decided[at] = true;
                    if decided.iter().all(|decided| *decided) {
                        return false;
                    }
                }
            }
            yrs::block::ItemContent::Type(_) => {
                if let Some(index) = index
                    && let Some(slot) = index.slot_of(prev.id())
                {
                    let after = &index.paras()[slot].after;
                    return TRACKED_FORMATS.iter().zip(decided).any(|(key, decided)| {
                        !decided && after.get(*key).is_some_and(|value| *value != Any::Null)
                    });
                }
            }
            _ => {}
        }
    }
    false
}

/// What `item`, inserted (`added`) or deleted by a commit, did to its story:
/// `(story, marks, structure)`, `None` outside the stories. It marks the
/// story when it can add a tracked change or a field keeping one: a tracked
/// format inserted or deleted, content inserted where a tracked format is
/// open, an embed other than a paragraph mark inserted, a tracked-change key
/// of a paragraph mark set, any key of another embed set. Deleting content
/// and inserting plain text and paragraph marks does not. Tables and story
/// entries mark the story and the structure.
fn item_change(
    item: yrs::block::ItemPtr,
    added: bool,
    stories: yrs::branch::BranchPtr,
    inserted: &yrs::IdSet,
    index_of: &mut impl FnMut(&str) -> Option<Arc<SegmentIndex>>,
) -> Option<(Arc<str>, bool, bool)> {
    use yrs::block::ItemContent;
    let (story, level) = segments::story_level(item, stories)?;
    let Some(level) = level else {
        // A story added, removed or replaced.
        return Some((story, true, true));
    };
    // Inserted and deleted again, or arrived deleted: nothing of it stands.
    if (added && item.is_deleted()) || (!added && inserted.contains(item.id())) {
        return Some((story, false, false));
    }
    let tracked = |key: &str| TRACKED_FORMATS.contains(&key);
    if level != item {
        let kind_entry = item.parent_sub().is_some_and(|key| &**key == KIND_KEY)
            && matches!(item.content(), ItemContent::Any(values)
                if matches!(values.last(), Some(Any::String(kind)) if &**kind == "table"));
        let direct = item.parent_branch().and_then(|parent| parent.item()) == Some(level);
        let (marks, structure) = if kind_entry || !direct {
            (true, true)
        } else if level.is_deleted() {
            // Removed with its embed, which tells by itself.
            (false, false)
        } else {
            match embed_kind(level).as_deref() {
                Some("table") | None => (true, true),
                // A new mark's kind is told by the mark itself; an old one's
                // changing kind marks.
                Some(PILCROW_KIND) => (
                    item.parent_sub().is_some_and(|key| {
                        MARK_CHANGE_KEYS.contains(&&**key)
                            || (&**key == KIND_KEY && !inserted.contains(level.id()))
                    }),
                    false,
                ),
                Some(_) => (true, false),
            }
        };
        return Some((story, marks, structure));
    }
    // A run of inserted items reads the formats open before it from its first.
    let mut open = || {
        added
            && item
                .left()
                .is_none_or(|left| left.is_deleted() || !inserted.contains(left.id()))
            && tracked_format_open_before(item, index_of(&story).as_deref())
    };
    let (marks, structure) = match item.content() {
        ItemContent::Format(key, _) => (tracked(key) || open(), false),
        ItemContent::String(_) => (open(), false),
        ItemContent::Type(_) => match embed_kind(item).as_deref() {
            Some("table") => (true, true),
            Some(PILCROW_KIND) => (open(), false),
            _ => (added, false),
        },
        _ => (true, true),
    };
    Some((story, marks, structure))
}

impl StoryRevisions {
    /// Stamps the stories a commit touched, read from its inserted and
    /// deleted items rather than its events' deltas, which walk whole
    /// stories (Q807 A). `indexes` at `epoch` are the segment indexes in step
    /// with the state before the commit.
    fn stamp(
        &mut self,
        txn: &yrs::TransactionMut,
        events: &yrs::types::Events,
        indexes: &Mutex<segments::Indexes>,
        epoch: u64,
    ) {
        self.current += 1;
        if self.stamp_items(txn, indexes, epoch).is_none() {
            // A block the commit names is gone (a peer's update carrying a
            // collected range): every story an event names changed in every way.
            self.structure += 1;
            for event in events.iter() {
                let stories: Vec<Arc<str>> = match (event.path().front(), event) {
                    (Some(yrs::types::PathSegment::Key(story)), _) => vec![Arc::clone(story)],
                    (None, yrs::types::Event::Map(entries)) => {
                        entries.keys(txn).keys().cloned().collect()
                    }
                    _ => Vec::new(),
                };
                for story in stories {
                    self.stamped.insert(Arc::clone(&story), self.current);
                    self.marked.insert(story, self.current);
                }
            }
        }
    }

    fn stamp_items(
        &mut self,
        txn: &yrs::TransactionMut,
        indexes: &Mutex<segments::Indexes>,
        epoch: u64,
    ) -> Option<()> {
        let stories = txn.get_map(STORIES)?;
        let stories = yrs::branch::BranchPtr::from(AsRef::<yrs::branch::Branch>::as_ref(&stories));
        let inserted = txn.insert_set();
        let mut index_of = |story: &str| {
            indexes
                .lock()
                .unwrap()
                .get(story)
                .filter(|(at, _)| *at == epoch)
                .map(|(_, index)| Arc::clone(index))
        };
        let mut structure = false;
        for (set, added) in [(inserted, true), (txn.delete_set(), false)] {
            for (client, ranges) in set.iter() {
                for range in ranges.iter() {
                    for (_, item) in txn.store().blocks_in(client, range.clone()) {
                        let Some((story, marks, reshapes)) =
                            item_change(item?, added, stories, inserted, &mut index_of)
                        else {
                            continue;
                        };
                        if marks {
                            self.marked.insert(Arc::clone(&story), self.current);
                        }
                        self.stamped.insert(story, self.current);
                        structure |= reshapes;
                    }
                }
            }
        }
        if structure {
            self.structure += 1;
        }
        Some(())
    }
}

/// Per-story values kept across edits, each read at the story's revisions and
/// served while the story is unchanged, or while it only had plain text
/// inserted and the value says that cannot change it. A removed story's entry
/// is never served again: removing it stamped and marked a newer revision.
struct StoryCache<T> {
    entries: HashMap<Box<str>, (StoryStamp, Arc<T>)>,
}

impl<T> Default for StoryCache<T> {
    fn default() -> Self {
        Self {
            entries: HashMap::new(),
        }
    }
}

impl<T> StoryCache<T> {
    fn get(&self, story_id: &str, now: StoryStamp, keeps: impl Fn(&T) -> bool) -> Option<Arc<T>> {
        let (at, value) = self.entries.get(story_id)?;
        (at.0 == now.0 || (at.1 == now.1 && keeps(value))).then(|| Arc::clone(value))
    }

    fn insert(&mut self, story_id: &str, at: StoryStamp, value: Arc<T>) {
        self.entries.insert(story_id.into(), (at, value));
    }
}

/// The table cell stories, read at one `structure` revision.
struct TableMembership {
    structure: u64,
    cells: std::collections::HashSet<String>,
}

/// A single yrs replica of the DOCX editing model.
pub struct EditingDoc {
    doc: Doc,
    client_id: u64,
    id_counter: AtomicU64,
    /// Bumped once per committed update (local ops, remote merges, undo/redo); chunk
    /// snapshots older than the current value are rebuilt on next lookup.
    epoch: Arc<AtomicU64>,
    /// Each commit's changes are followed into the segment indexes in step
    /// with the epoch before it ([`segments::follow_commit`]).
    segment_indexes: Arc<Mutex<segments::Indexes>>,
    chunk_snapshots: Mutex<EpochCache<Vec<ops::Chunk>>>,
    bookmark_anchors: Mutex<Option<(u64, Arc<BookmarkAnchors>)>>,
    story_revisions: Arc<Mutex<StoryRevisions>>,
    table_membership: Mutex<Option<TableMembership>>,
    revision_lists: Mutex<StoryCache<Vec<RevisionInfo>>>,
    kept_field_changes: Mutex<StoryCache<ops::resolve::FieldChanges>>,
    /// What reseeding a field needs from the source package.
    package: Mutex<Option<Arc<seed::PackageContext>>>,
    _update_sub: Subscription,
    _story_revision_sub: Subscription,
}

impl EditingDoc {
    /// Creates a browser-compatible replica. All public positions use UTF-16 offsets.
    pub fn new(client_id: u64) -> Self {
        let mut options = Options::with_client_id(ClientID::new(client_id));
        options.offset_kind = OffsetKind::Utf16;
        // No formatting cleanup after a remote update (Epo 2026-10-08, D3): it
        // deleted redundant format items on this replica only, so replicas
        // diverged; the items stay and every replica holds the same ones.
        options.cleanup_formatting = false;
        let doc = Doc::with_options(options);
        // Root shared types are schema declarations; their contents are still changed only in the
        // explicit transactions below.
        doc.get_or_insert_map(STORIES);
        doc.get_or_insert_map(COMMENTS);
        doc.get_or_insert_map(bookmarks::ROOT);
        let epoch = Arc::new(AtomicU64::new(0));
        let observed = Arc::clone(&epoch);
        let segment_indexes = Arc::new(Mutex::new(segments::Indexes::new()));
        let followed = Arc::clone(&segment_indexes);
        // after_transaction: bumps on any store-changing commit without encoding an update.
        let update_sub = doc
            .observe_after_transaction(move |txn| {
                // The insert set, not the state vectors: those cost O(clients)
                // per transaction, and an override-layout session holds one
                // client per copy writer.
                if !txn.delete_set().is_empty() || !txn.insert_set().is_empty() {
                    let before = observed.fetch_add(1, Ordering::Relaxed);
                    segments::follow_commit(txn, &followed, before);
                }
            })
            .expect("a fresh doc accepts an update observer");
        let story_revisions = Arc::new(Mutex::new(StoryRevisions::default()));
        let stamped = Arc::clone(&story_revisions);
        let (indexes, epoch_now) = (Arc::clone(&segment_indexes), Arc::clone(&epoch));
        // Deep observers run before the update observer above moves the epoch
        // on, so the indexes at the current epoch are the pre-commit ones.
        let story_revision_sub = doc
            .get_or_insert_map(STORIES)
            .observe_deep(move |txn, events| {
                let before = epoch_now.load(Ordering::Relaxed);
                stamped.lock().unwrap().stamp(txn, events, &indexes, before);
            });
        Self {
            doc,
            client_id,
            id_counter: AtomicU64::new(0),
            epoch,
            segment_indexes,
            chunk_snapshots: Mutex::default(),
            bookmark_anchors: Mutex::new(None),
            story_revisions,
            table_membership: Mutex::new(None),
            revision_lists: Mutex::default(),
            kept_field_changes: Mutex::default(),
            package: Mutex::new(None),
            _update_sub: update_sub,
            _story_revision_sub: story_revision_sub,
        }
    }

    /// The revisions `story_id` last changed at: by anything, and by anything
    /// but inserting plain text.
    pub(crate) fn story_revision(&self, story_id: &str) -> StoryStamp {
        let revisions = self.story_revisions.lock().unwrap();
        let at = |stamps: &HashMap<Arc<str>, u64>| stamps.get(story_id).copied().unwrap_or(0);
        (at(&revisions.stamped), at(&revisions.marked))
    }

    /// Records what reseeding a field needs from the source package.
    pub(crate) fn set_package(&self, package: Option<seed::PackageContext>) {
        *self.package.lock().unwrap() = package.map(Arc::new);
    }

    pub(crate) fn package(&self) -> Option<Arc<seed::PackageContext>> {
        self.package.lock().unwrap().clone()
    }

    /// Segment geometry for `story_id`, read once and kept in step with each
    /// commit ([`segments::follow_commit`]).
    pub(crate) fn segment_index(&self, story_id: &str) -> EditResult<Arc<SegmentIndex>> {
        // Sampling before the read txn lets a racing commit tag the fresh index
        // stale rather than serve a pre-commit snapshot as current.
        let epoch = self.epoch.load(Ordering::Relaxed);
        {
            let cache = self.segment_indexes.lock().unwrap();
            if let Some((cached_epoch, index)) = cache.get(story_id) {
                if *cached_epoch == epoch {
                    return Ok(Arc::clone(index));
                }
            }
        }
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        let index = Arc::new(SegmentIndex::build(&story, &txn));
        let mut cache = self.segment_indexes.lock().unwrap();
        if let Some(stories) = txn.get_map(STORIES) {
            cache.retain(|key, _| &**key == story_id || stories.get(&txn, key).is_some());
        }
        drop(txn);
        cache.insert(story_id.into(), (epoch, Arc::clone(&index)));
        Ok(index)
    }

    /// [`Self::segment_index`] inside the write transaction `txn`, read with
    /// it when not in step: `None` once `txn` has changed the document, which
    /// the index does not show until the commit.
    pub(crate) fn segment_index_txn(
        &self,
        story_id: &str,
        story: &TextRef,
        txn: &yrs::TransactionMut,
    ) -> Option<Arc<SegmentIndex>> {
        if !txn.insert_set().is_empty() || !txn.delete_set().is_empty() {
            return None;
        }
        let epoch = self.epoch.load(Ordering::Relaxed);
        let mut cache = self.segment_indexes.lock().unwrap();
        if let Some((cached_epoch, index)) = cache.get(story_id)
            && *cached_epoch == epoch
        {
            return Some(Arc::clone(index));
        }
        let index = Arc::new(SegmentIndex::build(story, txn));
        cache.insert(story_id.into(), (epoch, Arc::clone(&index)));
        Some(index)
    }

    /// `ops::snapshot_range` inside `txn`, read from the paragraph slot `lo`
    /// is in where the segment index is in step.
    pub(crate) fn snapshot_range_in(
        &self,
        story_id: &str,
        story: &TextRef,
        txn: &yrs::TransactionMut,
        lo: u32,
        hi: u32,
    ) -> Vec<ops::Chunk> {
        if let Some(index) = self.segment_index_txn(story_id, story, txn) {
            let slot = index.slot_at(lo);
            if slot < index.paras().len()
                && let Some((next, at, attrs)) = index.slot_start(story.as_ref(), txn, slot)
            {
                return ops::chunks_from(txn, next, at, attrs, lo, hi);
            }
        }
        ops::snapshot_range(story, txn, lo, hi)
    }

    /// The [`segments::SlotMark`] of the slot holding `at`, from the segment
    /// index inside `txn` (before it changes anything).
    pub(crate) fn slot_mark_in(
        &self,
        story_id: &str,
        story: &TextRef,
        txn: &yrs::TransactionMut,
        at: u32,
    ) -> segments::SlotMark {
        self.segment_index_txn(story_id, story, txn)?.slot_mark(at)
    }

    /// `ops::last_pilcrow` inside `txn`, from the segment index where it is
    /// in step.
    pub(crate) fn last_pilcrow_in(
        &self,
        story_id: &str,
        story: &TextRef,
        txn: &yrs::TransactionMut,
    ) -> Option<(u32, MapRef)> {
        if let Some(index) = self.segment_index_txn(story_id, story, txn)
            && let Some(para) = index.paras().last()
            && let Some(map) = mark_map(txn, &para.mark)
        {
            return Some((para.pilcrow, map));
        }
        ops::last_pilcrow(story, txn)
    }

    /// `next_pilcrow` inside `txn`, from the segment index where it is in
    /// step.
    pub(crate) fn next_pilcrow_in(
        &self,
        story_id: &str,
        story: &TextRef,
        txn: &yrs::TransactionMut,
        from: u32,
    ) -> Option<(u32, MapRef)> {
        if let Some(index) = self.segment_index_txn(story_id, story, txn) {
            let para = index.para_at(from)?;
            if let Some(map) = mark_map(txn, &para.mark) {
                return Some((para.pilcrow, map));
            }
        }
        next_pilcrow(story, txn, from)
    }

    /// Where inline content replacing `[start, end)` lands: after the tables,
    /// block content controls and page or column breaks that still open its
    /// paragraph slot once the range is gone. Inline content never goes ahead
    /// of them in one slot, as in Word; the render bridge refuses that state.
    /// Nor does it go after a field whose code continues into the next
    /// paragraph: everything after it there is that code, so it lands ahead.
    pub(crate) fn inline_landing(&self, story_id: &str, start: u32, end: u32) -> EditResult<u32> {
        let segments = self.segment_index(story_id)?;
        let Some(para) = segments.para_at(start) else {
            return Ok(start);
        };
        if end < para.node_start {
            return Ok(start + (para.node_start - end));
        }
        // Only the edited paragraph, from the cached segment index.
        Ok(segments
            .code_continues_in(para.node_start, start)
            .unwrap_or(start))
    }

    /// The paragraph mark a delete of `[start, end)` keeps, as Word does: the
    /// one before a slot that opens with a table or break, when removing it
    /// would put the text before `start` ahead of that block. A plain delete
    /// from a paragraph's start takes the whole paragraph, mark included; a
    /// `replacing` one keeps the mark for the text it writes.
    pub(crate) fn kept_mark(
        &self,
        story_id: &str,
        start: u32,
        end: u32,
        replacing: bool,
    ) -> EditResult<Option<u32>> {
        let segments = self.segment_index(story_id)?;
        let (Some(first), Some(last)) = (segments.para_at(start), segments.para_at(end)) else {
            return Ok(None);
        };
        let inside = start > first.node_start || (replacing && start == first.node_start);
        Ok((inside && last.start > start && end < last.node_start).then(|| last.start - 1))
    }

    /// Shared `ops::snapshot` for `story_id`, rebuilt per committed epoch.
    pub(crate) fn chunk_snapshot<T: ReadTxn>(
        &self,
        story_id: &str,
        story: &TextRef,
        txn: &T,
    ) -> Arc<Vec<ops::Chunk>> {
        let epoch = self.epoch.load(Ordering::Relaxed);
        if let Some(chunks) = self.chunk_snapshots.lock().unwrap().get(story_id, epoch) {
            return chunks;
        }
        let chunks = Arc::new(ops::snapshot(story, txn));
        self.chunk_snapshots
            .lock()
            .unwrap()
            .insert(story_id, epoch, Arc::clone(&chunks));
        chunks
    }

    pub fn client_id(&self) -> u64 {
        self.client_id
    }

    /// Low-level access for the transport, awareness, and undo bridges.
    pub fn yrs_doc(&self) -> &Doc {
        &self.doc
    }

    /// Adds an arbitrary story with one paragraph and its final pilcrow.
    ///
    /// The text insertion carries explicit `ins:null,del:null` attributes; it is never a bare yrs
    /// insertion. The returned ID belongs to the final pilcrow.
    pub fn create_story(
        &self,
        story_id: impl Into<StoryId>,
        initial_text: &str,
        p_style: &str,
        alignment: &str,
    ) -> EditResult<ParagraphId> {
        let para_id = self.next_id();
        self.create_story_with_paragraph_id(story_id, para_id, initial_text, p_style, alignment)
    }

    /// Adds a one-paragraph story with a caller-supplied paragraph ID.
    pub fn create_story_with_paragraph_id(
        &self,
        story_id: impl Into<StoryId>,
        para_id: impl Into<ParagraphId>,
        initial_text: &str,
        p_style: &str,
        alignment: &str,
    ) -> EditResult<ParagraphId> {
        let story_id = story_id.into();
        let para_id = para_id.into();
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        if stories.contains_key(&txn, &story_id) {
            return Err(EditError::StoryExists(story_id));
        }
        let story = stories.insert(&mut txn, story_id, TextPrelim::new(""));
        if !initial_text.is_empty() {
            story.insert_with_attributes(&mut txn, 0, initial_text, insertion_attrs(None, None));
        }
        let at = story.len(&txn);
        let pilcrow = story.insert_embed_with_attributes(
            &mut txn,
            at,
            MapPrelim::default(),
            insertion_attrs(None, None),
        );
        write_pilcrow_properties(&pilcrow, &mut txn, &para_id, p_style, Some(alignment));
        Ok(para_id)
    }

    /// Seeds a story and returns its paragraph IDs in document order.
    pub fn seed_story(
        &self,
        story_id: impl Into<StoryId>,
        paragraphs: &[SeedParagraph],
    ) -> OpResult<Vec<ParagraphId>> {
        if paragraphs.is_empty() {
            return Err(OpError::EmptyRange);
        }
        for paragraph in &paragraphs[1..] {
            ops::text::validate_text(&paragraph.text)?;
        }
        let story_id = story_id.into();
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        if stories.contains_key(&txn, &story_id) {
            return Err(OpError::StoryExists(story_id));
        }
        let story = stories.insert(&mut txn, story_id, TextPrelim::new(""));
        let mut deltas = Vec::with_capacity(paragraphs.len() * 2);
        let mut para_ids = Vec::with_capacity(paragraphs.len());
        let attrs = Box::new(insertion_attrs(None, None));
        for paragraph in paragraphs.iter() {
            if !paragraph.text.is_empty() {
                deltas.push(Delta::Inserted(
                    In::Any(Any::String(Arc::from(paragraph.text.as_str()))),
                    Some(attrs.clone()),
                ));
            }
            let para_id = self.next_id();
            deltas.push(Delta::Inserted(
                In::Map(MapPrelim::from_iter([
                    (KIND_KEY.to_owned(), Any::from(PILCROW_KIND)),
                    (PARA_ID.to_owned(), Any::from(para_id.as_str())),
                    ("pStyle".to_owned(), Any::from(paragraph.p_style.as_str())),
                    (
                        "alignment".to_owned(),
                        Any::from(paragraph.alignment.as_str()),
                    ),
                ])),
                Some(attrs.clone()),
            ));
            para_ids.push(para_id);
        }
        story.apply_delta(&mut txn, deltas);
        Ok(para_ids)
    }

    /// Removes one complete story from the document map.
    pub fn delete_story(&self, story_id: &str) -> EditResult<()> {
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        if stories.remove(&mut txn, story_id).is_some() {
            self.chunk_snapshots
                .lock()
                .unwrap()
                .entries
                .remove(story_id);
            Ok(())
        } else {
            Err(EditError::StoryNotFound(story_id.to_owned()))
        }
    }

    /// Updates one independently-convergent property on the pilcrow identified by `para_id`.
    ///
    /// Arbitrary values leave room for `pPrIns`, `pPrDel`, `pPrChange`, and passive OOXML property
    /// bags. `paraId` and the embed discriminator are immutable schema identity.
    pub fn set_paragraph_attr(
        &self,
        para_id: &str,
        key: impl Into<String>,
        value: Any,
    ) -> EditResult<()> {
        let key = key.into();
        if key == PARA_ID || key == KIND_KEY {
            return Err(EditError::ReservedParagraphKey(key));
        }
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        for (_, value_ref) in stories.iter(&txn) {
            let Out::YText(story) = value_ref else {
                continue;
            };
            for (_, pilcrow) in pilcrows(&story, &txn) {
                if map_string(&pilcrow, &txn, PARA_ID).as_deref() == Some(para_id) {
                    pilcrow.insert(&mut txn, key, value);
                    return Ok(());
                }
            }
        }
        Err(EditError::ParagraphNotFound(para_id.to_owned()))
    }

    /// Creates a side-map comment whose anchors are sticky positions, in one transaction.
    pub fn add_comment(
        &self,
        ranges: &[StoryRange],
        author: &str,
        date: &str,
        body: Any,
    ) -> EditResult<CommentId> {
        if ranges.is_empty() {
            return Err(EditError::InvalidComment(
                "at least one anchored range is required".into(),
            ));
        }
        let comment_id = self.next_id();
        let mut txn = self.doc.transact_mut_with(self.client_id);
        let mut anchors = Vec::with_capacity(ranges.len());
        for range in ranges {
            let len = range.len()?;
            let story = story_ref(&txn, &range.story)?;
            check_range(&story, &txn, range.start, len)?;
            let start = story
                .sticky_index(&txn, range.start, Assoc::After)
                .ok_or_else(|| {
                    EditError::InvalidComment("start anchor could not be made".into())
                })?;
            let end = story
                .sticky_index(&txn, range.end, Assoc::Before)
                .ok_or_else(|| EditError::InvalidComment("end anchor could not be made".into()))?;
            anchors.push(anchor_value(&range.story, &start, &end));
        }
        let comments = txn
            .get_map(COMMENTS)
            .expect("comments root is declared by EditingDoc::new");
        let comment = comments.insert(&mut txn, comment_id.as_str(), MapPrelim::default());
        comment.insert(&mut txn, "author", author);
        comment.insert(&mut txn, "date", date);
        comment.insert(&mut txn, "parentId", Any::Null);
        comment.insert(&mut txn, "done", false);
        comment.insert(&mut txn, "body", body);
        comment.insert(&mut txn, "anchors", Any::Array(Arc::from(anchors)));
        Ok(comment_id)
    }

    pub fn comment_anchors(&self, comment_id: &str) -> EditResult<Vec<CommentAnchor>> {
        let txn = self.doc.transact();
        let comments = txn
            .get_map(COMMENTS)
            .expect("comments root is declared by EditingDoc::new");
        let comment = comments
            .get(&txn, comment_id)
            .and_then(|value| value.cast::<MapRef>().ok())
            .ok_or_else(|| EditError::CommentNotFound(comment_id.to_owned()))?;
        let anchors = match comment.get(&txn, "anchors") {
            Some(Out::Any(Any::Array(values))) => values,
            _ => {
                return Err(EditError::InvalidComment("anchors must be an array".into()));
            }
        };
        anchors.iter().map(decode_anchor).collect()
    }

    /// Resolves comment anchors for the current repaint.
    ///
    /// yrs follows an item's `redone` chain while undo/redo replaces deleted items, which is why
    /// the required undo test recovers the range. This is not an unlimited durability promise:
    /// `get_offset` returns `None` if the referenced tombstone has been garbage-collected, or if an
    /// importer rebuilds content with unrelated CRDT identities. UndoManager keeps its scoped
    /// deleted items from GC while they remain on an undo/redo stack.
    pub fn resolve_comment(&self, comment_id: &str) -> EditResult<Vec<ResolvedCommentAnchor>> {
        let anchors = self.comment_anchors(comment_id)?;
        let txn = self.doc.transact();
        anchors
            .into_iter()
            .map(|anchor| {
                let start = anchor.start.get_offset(&txn).ok_or_else(|| {
                    EditError::InvalidComment("start anchor no longer resolves".into())
                })?;
                let end = anchor.end.get_offset(&txn).ok_or_else(|| {
                    EditError::InvalidComment("end anchor no longer resolves".into())
                })?;
                Ok(ResolvedCommentAnchor {
                    story: anchor.story,
                    start: start.index,
                    end: end.index,
                })
            })
            .collect()
    }

    pub fn story_len(&self, story_id: &str) -> EditResult<u32> {
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        Ok(story.len(&txn))
    }

    /// Each paragraph of `story_id` as `(paraId, length in units)`, in story
    /// order, read from the committed segment index.
    pub fn paragraph_spans(&self, story_id: &str) -> EditResult<Vec<(String, u32)>> {
        Ok(self
            .segment_index(story_id)?
            .paras()
            .iter()
            .map(|para| (para.para_id.to_string(), para.pilcrow - para.start))
            .collect())
    }

    pub fn story_segments(&self, story_id: &str) -> EditResult<Vec<StorySegment>> {
        let anchors = self.bookmark_anchors();
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        let markers = anchors
            .get(story_id)
            .map_or_else(Vec::new, |anchors| bookmarks::positions_of(&txn, anchors));
        let bookmarks = bookmarks::paragraph_properties_at(&txn, &story, &markers);
        Ok(segments_of(&txn, &story, &bookmarks))
    }

    /// The bookmarks root's anchors, decoded once per committed epoch: a
    /// reader of every story (the editor's position map over a table's cells,
    /// a save) decodes them once, not once per story.
    fn bookmark_anchors(&self) -> Arc<BookmarkAnchors> {
        let epoch = self.epoch.load(Ordering::Relaxed);
        let mut cached = self.bookmark_anchors.lock().unwrap();
        if let Some((at, anchors)) = cached.as_ref()
            && *at == epoch
        {
            return Arc::clone(anchors);
        }
        let anchors = Arc::new(bookmarks::anchors_by_story(&self.doc.transact()));
        *cached = Some((epoch, Arc::clone(&anchors)));
        anchors
    }

    /// [`Self::story_segments`] for a reader of many stories: one story's read
    /// scans every bookmark of the document, this scan serves them all.
    pub fn bookmark_positions(&self) -> BookmarkPositions {
        BookmarkPositions(bookmarks::positions_by_story(&self.doc.transact()))
    }

    /// [`Self::story_segments`] with `positions` read since the last change.
    pub fn story_segments_with(
        &self,
        story_id: &str,
        positions: &BookmarkPositions,
    ) -> EditResult<Vec<StorySegment>> {
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        let markers = positions.0.get(story_id).map_or(&[][..], Vec::as_slice);
        let bookmarks = bookmarks::paragraph_properties_at(&txn, &story, markers);
        Ok(segments_of(&txn, &story, &bookmarks))
    }

    /// `story_segments` of every story, reading the bookmark anchors once:
    /// one story's read scans every bookmark of the document.
    pub fn all_story_segments(&self) -> HashMap<String, Vec<StorySegment>> {
        let txn = self.doc.transact();
        let Some(stories) = txn.get_map(STORIES) else {
            return HashMap::new();
        };
        let mut markers = bookmarks::positions_by_story(&txn);
        stories
            .iter(&txn)
            .filter_map(|(id, value)| {
                let story = value.cast::<TextRef>().ok()?;
                let markers = markers.remove(id).unwrap_or_default();
                let bookmarks = bookmarks::paragraph_properties_at(&txn, &story, &markers);
                Some((id.to_owned(), segments_of(&txn, &story, &bookmarks)))
            })
            .collect()
    }

    /// The payloads of `story_id`'s embeds of `kind` in order, read without
    /// lowering the story's text and paragraph marks.
    pub fn story_embeds(
        &self,
        story_id: &str,
        kind: &str,
    ) -> EditResult<Vec<BTreeMap<String, Any>>> {
        let txn = self.doc.transact();
        let story = story_ref(&txn, story_id)?;
        Ok(story
            .diff(&txn, YChange::identity)
            .into_iter()
            .filter_map(|diff| match diff.insert {
                Out::YMap(map) if map_string(&map, &txn, KIND_KEY).as_deref() == Some(kind) => {
                    match segment_content(Out::YMap(map), &txn) {
                        SegmentContent::OtherEmbed { payload, .. } => Some(payload),
                        _ => None,
                    }
                }
                _ => None,
            })
            .collect())
    }

    pub fn paragraphs(&self, story_id: &str) -> EditResult<Vec<ParagraphSnapshot>> {
        let mut paragraphs = Vec::new();
        let mut text = String::new();
        for segment in self.story_segments(story_id)? {
            match segment.content {
                SegmentContent::Text(value) => text.push_str(&value),
                SegmentContent::Pilcrow(properties) => {
                    paragraphs.push(ParagraphSnapshot {
                        para_id: properties.para_id,
                        text: std::mem::take(&mut text),
                        properties: properties.values,
                    });
                }
                SegmentContent::OtherEmbed { .. } => {}
            }
        }
        Ok(paragraphs)
    }

    pub fn paragraph_mark_position(&self, para_id: &str) -> EditResult<Position> {
        let txn = self.doc.transact();
        let stories = txn
            .get_map(STORIES)
            .expect("stories root is declared by EditingDoc::new");
        for (story_id, value) in stories.iter(&txn) {
            let Out::YText(story) = value else {
                continue;
            };
            for (index, pilcrow) in pilcrows(&story, &txn) {
                if map_string(&pilcrow, &txn, PARA_ID).as_deref() == Some(para_id) {
                    return Ok(Position::new(story_id.to_string(), index));
                }
            }
        }
        Err(EditError::ParagraphNotFound(para_id.to_owned()))
    }

    pub fn encode_state_as_update_v1(&self) -> Vec<u8> {
        deterministic::encode_state_as_update_v1(&self.doc.transact(), &StateVector::default())
    }

    pub fn encode_state_vector_v1(&self) -> Vec<u8> {
        self.doc.transact().state_vector().encode_v1()
    }

    pub fn encode_diff_v1(&self, remote_state_vector: &[u8]) -> EditResult<Vec<u8>> {
        let state_vector = StateVector::decode_v1(remote_state_vector)
            .map_err(|error| EditError::InvalidStateVector(error.to_string()))?;
        Ok(deterministic::encode_diff_v1(
            &self.doc.transact(),
            &state_vector,
        ))
    }

    pub fn apply_update_v1(&self, bytes: &[u8]) -> EditResult<()> {
        let update = decode_update_v1(bytes)?;
        self.doc
            .transact_mut()
            .apply_update(update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))
    }

    /// Loads a stored state. Only incoming updates are size-capped; the host
    /// caps the stored state.
    pub fn load_state_v1(&self, bytes: &[u8]) -> EditResult<()> {
        let update = Update::decode_v1(bytes)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        self.doc
            .transact_mut()
            .apply_update(update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))
    }

    /// Applies a v1 update using this replica's local transaction origin.
    ///
    /// This is reserved for a local worker replica executing an edit on behalf
    /// of this document. Ordinary collaboration updates must continue through
    /// [`Self::apply_update_v1`] so local undo never captures remote work.
    pub fn apply_local_update_v1(&self, bytes: &[u8]) -> EditResult<()> {
        let update = decode_update_v1(bytes)?;
        self.doc
            .transact_mut_with(self.client_id)
            .apply_update(update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))
    }

    pub(crate) fn next_id(&self) -> String {
        let counter = self.id_counter.fetch_add(1, Ordering::Relaxed);
        format!("{}:{counter}", self.client_id)
    }
}

/// Writes one embed payload entry; [`Any::Null`] removes it. Changing any
/// other entry drops [`SOURCE_XML`], so an edited object saves as its model.
pub(crate) fn set_embed_entry(
    map: &MapRef,
    txn: &mut yrs::TransactionMut<'_>,
    key: String,
    value: Any,
) {
    let changed = match map.get(txn, &key) {
        Some(Out::Any(current)) => current != value,
        Some(_) => true,
        None => value != Any::Null,
    };
    if changed && key != SOURCE_XML {
        map.remove(txn, SOURCE_XML);
    }
    if value == Any::Null {
        map.remove(txn, &key);
    } else {
        map.insert(txn, key, value);
    }
}

pub(crate) fn decode_update_v1(bytes: &[u8]) -> EditResult<Update> {
    if bytes.len() > MAX_UPDATE_BYTES {
        return Err(EditError::InvalidUpdate(format!(
            "update exceeds {MAX_UPDATE_BYTES} bytes"
        )));
    }
    Update::decode_v1(bytes).map_err(|error| EditError::InvalidUpdate(error.to_string()))
}

fn segments_of<T: ReadTxn>(
    txn: &T,
    story: &TextRef,
    bookmarks: &HashMap<String, Any>,
) -> Vec<StorySegment> {
    let mut segments: Vec<StorySegment> = Vec::new();
    for diff in story.diff(txn, YChange::identity) {
        let mut content = segment_content(diff.insert, txn);
        if let SegmentContent::Pilcrow(properties) = &mut content {
            bookmarks::project(&mut properties.values, &properties.para_id, bookmarks);
        }
        let attributes = ordered_attrs(diff.attributes.as_deref());
        // Formatting a run back to its neighbour's attributes leaves a
        // boundary yrs keeps; the text reads as one run.
        if let (SegmentContent::Text(text), Some(previous)) = (&content, segments.last_mut())
            && let SegmentContent::Text(before) = &mut previous.content
            && previous.attributes == attributes
        {
            before.push_str(text);
            continue;
        }
        segments.push(StorySegment {
            content,
            attributes,
        });
    }
    segments
}

fn story_ref<T: ReadTxn>(txn: &T, story_id: &str) -> EditResult<TextRef> {
    txn.get_map(STORIES)
        .and_then(|stories| stories.get(txn, story_id))
        .and_then(|value| value.cast::<TextRef>().ok())
        .ok_or_else(|| EditError::StoryNotFound(story_id.to_owned()))
}

fn check_position<T: ReadTxn>(story: &TextRef, txn: &T, index: u32) -> EditResult<()> {
    let len = story.len(txn);
    if index <= len {
        Ok(())
    } else {
        Err(EditError::OutOfBounds { index, len })
    }
}

fn check_range<T: ReadTxn>(story: &TextRef, txn: &T, start: u32, len: u32) -> EditResult<()> {
    let story_len = story.len(txn);
    if start.checked_add(len).is_some_and(|end| end <= story_len) {
        Ok(())
    } else {
        Err(EditError::OutOfBounds {
            index: start.saturating_add(len),
            len: story_len,
        })
    }
}

fn insertion_attrs(ins: Option<Any>, del: Option<Any>) -> Attrs {
    Attrs::from([
        (Arc::from(INS), ins.unwrap_or(Any::Null)),
        (Arc::from(DEL), del.unwrap_or(Any::Null)),
    ])
}

fn revision_value(id: &str, author: &Author) -> Any {
    Any::Map(Arc::new(HashMap::from([
        ("id".into(), Any::from(id)),
        ("author".into(), Any::from(author.name.as_str())),
        ("date".into(), Any::from(author.date.as_str())),
    ])))
}

fn write_pilcrow_properties(
    pilcrow: &MapRef,
    txn: &mut yrs::TransactionMut<'_>,
    para_id: &str,
    p_style: &str,
    alignment: Option<&str>,
) {
    pilcrow.insert(txn, KIND_KEY, PILCROW_KIND);
    pilcrow.insert(txn, PARA_ID, para_id);
    pilcrow.insert(txn, "pStyle", p_style);
    if let Some(alignment) = alignment {
        pilcrow.insert(txn, "alignment", alignment);
    }
}

/// The items `set` names, by client and clock, each block read once. A
/// catch-up update holds garbage-collected runs where a peer deleted a shared
/// type (a paragraph mark a join removed, a field, a comment); they are
/// stepped over, so the items after them are read too.
pub(crate) fn items_in<T: ReadTxn>(txn: &T, set: &yrs::IdSet) -> Vec<yrs::block::ItemPtr> {
    set.iter()
        .flat_map(|(client, ranges)| {
            ranges
                .iter()
                .flat_map(move |range| txn.store().blocks_in(client, range.start..range.end))
        })
        .filter_map(|(_, item)| item)
        .collect()
}

/// The garbage-collected runs within `set`: tests check that a catch-up
/// update holds one.
#[cfg(test)]
pub(crate) fn collected_runs<T: ReadTxn>(txn: &T, set: &yrs::IdSet) -> usize {
    let mut runs = 0;
    for (client, ranges) in set.iter() {
        for range in ranges.iter() {
            let mut clock = range.start;
            while let Some((block, item)) = (clock < range.end)
                .then(|| txn.store().get_block_range(&yrs::ID::new(*client, clock)))
                .flatten()
            {
                runs += usize::from(item.is_none());
                clock = block.clock + block.len;
            }
        }
    }
    runs
}

fn map_string<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<String> {
    match map.get(txn, key) {
        Some(Out::Any(Any::String(value))) => Some(value.to_string()),
        _ => None,
    }
}

fn is_pilcrow<T: ReadTxn>(map: &MapRef, txn: &T) -> bool {
    matches!(map.get(txn, KIND_KEY), Some(Out::Any(Any::String(kind))) if &*kind == PILCROW_KIND)
}

/// The live pilcrow `item` is, as a map.
fn pilcrow_map<T: ReadTxn>(item: &yrs::block::Item, txn: &T) -> Option<MapRef> {
    if item.is_deleted() || !matches!(item.content(), yrs::block::ItemContent::Type(_)) {
        return None;
    }
    match item.content().get_first() {
        Some(Out::YMap(map)) if is_pilcrow(&map, txn) => Some(map),
        _ => None,
    }
}

/// The map of the live pilcrow whose item is `mark`.
fn mark_map<T: ReadTxn>(txn: &T, mark: &yrs::ID) -> Option<MapRef> {
    pilcrow_map(&*txn.store().get_item(mark)?, txn)
}

/// Each pilcrow of a story with its index, read item by item.
fn pilcrows<T: ReadTxn>(story: &TextRef, txn: &T) -> Vec<(u32, MapRef)> {
    let mut offset = 0;
    let mut result = Vec::new();
    let mut next = AsRef::<yrs::branch::Branch>::as_ref(story).start();
    while let Some(item) = next {
        if let Some(map) = pilcrow_map(&item, txn) {
            result.push((offset, map));
        }
        offset += segments::units(&item);
        next = item.right();
    }
    result
}

/// The first pilcrow at or after index `from`, read item by item.
fn next_pilcrow<T: ReadTxn>(story: &TextRef, txn: &T, from: u32) -> Option<(u32, MapRef)> {
    let mut offset = 0;
    let mut next = AsRef::<yrs::branch::Branch>::as_ref(story).start();
    while let Some(item) = next {
        if offset >= from
            && let Some(map) = pilcrow_map(&item, txn)
        {
            return Some((offset, map));
        }
        offset += segments::units(&item);
        next = item.right();
    }
    None
}

fn out_len(value: &Out) -> u32 {
    match value {
        Out::Any(Any::String(value)) => value.encode_utf16().count() as u32,
        _ => 1,
    }
}

fn ordered_attrs(attrs: Option<&Attrs>) -> BTreeMap<String, Any> {
    attrs
        .into_iter()
        .flat_map(|attrs| attrs.iter())
        .map(|(key, value)| (key.to_string(), value.clone()))
        .collect()
}

fn segment_content<T: ReadTxn>(value: Out, txn: &T) -> SegmentContent {
    match value {
        Out::Any(Any::String(value)) => SegmentContent::Text(value.to_string()),
        Out::YMap(map) if is_pilcrow(&map, txn) => {
            let para_id = map_string(&map, txn, PARA_ID).unwrap_or_default();
            let values = map
                .iter(txn)
                .filter_map(|(key, value)| {
                    if matches!(key, KIND_KEY | PARA_ID) {
                        return None;
                    }
                    let Out::Any(value) = value else {
                        return None;
                    };
                    Some((key.to_string(), value))
                })
                .collect();
            SegmentContent::Pilcrow(ParagraphProperties { para_id, values })
        }
        Out::YMap(map) => {
            let kind = map_string(&map, txn, KIND_KEY).unwrap_or_default();
            let payload = map
                .iter(txn)
                .filter_map(|(key, value)| {
                    if key == KIND_KEY {
                        return None;
                    }
                    let Out::Any(value) = value else {
                        return None;
                    };
                    Some((key.to_string(), value))
                })
                .collect();
            SegmentContent::OtherEmbed { kind, payload }
        }
        _ => SegmentContent::OtherEmbed {
            kind: String::new(),
            payload: BTreeMap::new(),
        },
    }
}

fn anchor_value(story: &str, start: &StickyIndex, end: &StickyIndex) -> Any {
    Any::Map(Arc::new(HashMap::from([
        ("story".into(), Any::from(story)),
        ("start".into(), Any::from(start.encode_v1())),
        ("end".into(), Any::from(end.encode_v1())),
    ])))
}

/// Every comment range boundary, by story: its offset, and for an end
/// whether the export writes a reference run after it (a comment with no
/// reference mark anywhere).
pub(crate) fn comment_boundaries<T: ReadTxn>(txn: &T) -> HashMap<String, Vec<(u32, bool)>> {
    let mut boundaries: HashMap<String, Vec<(u32, bool)>> = HashMap::new();
    let (Some(comments), Some(stories)) = (txn.get_map(COMMENTS), txn.get_map(STORIES)) else {
        return boundaries;
    };
    let mut referenced = std::collections::HashSet::new();
    for (_, story) in stories.iter(txn) {
        let Out::YText(story) = story else {
            continue;
        };
        for diff in story.diff(txn, YChange::identity) {
            if let Out::YMap(embed) = diff.insert
                && map_string(&embed, txn, "modelKind").as_deref() == Some("commentReference")
                && let Some(Out::Any(id)) = embed.get(txn, "commentId")
            {
                referenced.insert(id.to_string());
            }
        }
    }
    for (id, comment) in comments.iter(txn) {
        let Out::YMap(comment) = comment else {
            continue;
        };
        let Some(Out::Any(Any::Array(anchors))) = comment.get(txn, "anchors") else {
            continue;
        };
        let referenced = referenced.contains(id);
        for anchor in anchors
            .iter()
            .filter_map(|anchor| decode_anchor(anchor).ok())
        {
            let (Some(start), Some(end)) =
                (anchor.start.get_offset(txn), anchor.end.get_offset(txn))
            else {
                continue;
            };
            let story = boundaries.entry(anchor.story).or_default();
            story.push((start.index, false));
            story.push((end.index, !referenced));
        }
    }
    boundaries
}

fn decode_anchor(value: &Any) -> EditResult<CommentAnchor> {
    let Any::Map(value) = value else {
        return Err(EditError::InvalidComment("anchor must be a map".into()));
    };
    let story = match value.get("story") {
        Some(Any::String(story)) => story.to_string(),
        _ => return Err(EditError::InvalidComment("anchor story is missing".into())),
    };
    let decode_sticky = |key: &str| -> EditResult<StickyIndex> {
        let Some(Any::Buffer(bytes)) = value.get(key) else {
            return Err(EditError::InvalidComment(format!(
                "anchor {key} is missing"
            )));
        };
        StickyIndex::decode_v1(bytes).map_err(|error| EditError::InvalidComment(error.to_string()))
    };
    Ok(CommentAnchor {
        story,
        start: decode_sticky("start")?,
        end: decode_sticky("end")?,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    const DATE: &str = "2026-07-13T12:00:00Z";

    fn local(author: &str) -> EditCtx {
        EditCtx::local(author, DATE)
    }

    fn suggesting(author: &str) -> EditCtx {
        EditCtx::local(author, DATE).suggesting()
    }

    fn seed(text: &str) -> EditingDoc {
        let doc = EditingDoc::new(100);
        doc.create_story("body", text, "Normal", "left").unwrap();
        // The same schema primitive backs a second story; body ops must never cross this boundary.
        doc.create_story("header:rId7", "Header", "Header", "center")
            .unwrap();
        doc
    }

    #[test]
    fn updates_above_the_size_cap_are_rejected_before_decoding() {
        let doc = seed("Kept");
        let state = doc.encode_state_as_update_v1();
        let oversized = vec![0; MAX_UPDATE_BYTES + 1];
        for result in [
            doc.apply_update_v1(&oversized),
            doc.apply_local_update_v1(&oversized),
        ] {
            assert!(
                matches!(result, Err(EditError::InvalidUpdate(message)) if message.contains("exceeds"))
            );
        }
        assert_eq!(doc.encode_state_as_update_v1(), state);
    }

    #[test]
    fn epoch_cache_serves_only_the_current_epoch() {
        let mut cache = EpochCache::default();
        cache.insert("body", 1, Arc::new(1));
        cache.insert("hdr", 1, Arc::new(2));
        assert_eq!(cache.get("body", 1).as_deref(), Some(&1));
        assert_eq!(cache.get("body", 2), None);
        cache.insert("body", 2, Arc::new(3));
        assert_eq!(
            cache.get("hdr", 2),
            None,
            "a newer epoch drops the older values"
        );
        cache.insert("hdr", 1, Arc::new(4));
        assert_eq!(
            cache.get("hdr", 2),
            None,
            "a value built before a commit is not kept"
        );
        assert_eq!(cache.entries.len(), 1);
    }

    #[test]
    fn field_change_answers_are_read_again_only_for_changed_stories() {
        let doc = seed("alpha");
        assert!(!doc.has_field_changes());
        let kept = |story: &str| doc.kept_field_changes.lock().unwrap().entries[story].0;
        let (header, body) = (kept("header:rId7"), kept("body"));

        // Plain typing reads neither story again: no field there could keep a change.
        doc.insert_text(
            &local("A"),
            Position::new("body", 5),
            "!",
            FormatPolicy::Plain,
        )
        .unwrap();
        assert!(!doc.has_field_changes());
        assert_eq!((kept("header:rId7"), kept("body")), (header, body));

        // Nor do Enter, Backspace, Delete and a join (Q808 A).
        // "al" | "pha!": Backspace, the mark (a join), Delete.
        doc.split_paragraph(&local("A"), Position::new("body", 2))
            .unwrap();
        for _ in 0..3 {
            doc.delete_range(&local("A"), StoryRange::new("body", 1, 2))
                .unwrap();
        }
        assert_eq!(doc.paragraphs("body").unwrap()[0].text, "aha!");
        assert!(!doc.has_field_changes());
        assert_eq!((kept("header:rId7"), kept("body")), (header, body));

        // A suggestion reads the body again, and only the body.
        doc.insert_text(
            &suggesting("A"),
            Position::new("body", 1),
            "s",
            FormatPolicy::Plain,
        )
        .unwrap();
        assert!(!doc.has_field_changes());
        assert_eq!(
            kept("header:rId7"),
            header,
            "an untouched story's answer is kept"
        );
        assert!(kept("body") > body);
    }

    #[test]
    fn paragraph_spans_are_read_from_the_segment_index() {
        let (a, b) = peers("one two", 1, 2);
        // b's index, read before the peer's edits, follows them.
        assert_eq!(b.paragraph_spans("body").unwrap().len(), 1);
        let split = a
            .split_paragraph(&local("A"), Position::new("body", 3))
            .unwrap();
        a.apply_raw_ops(
            "body",
            vec![RawOp::InsertEmbed {
                index: 1,
                kind: "image".into(),
                payload: Vec::new(),
                attrs: Attrs::new(),
            }],
            &local("A"),
        )
        .unwrap();
        sync(&a, &b);
        // "o", an inline image, "ne" | " two".
        let spans = vec![(split.first_para_id, 4), (split.second_para_id, 4)];
        assert_eq!(b.paragraph_spans("body").unwrap(), spans);

        let mut undo = b.undo_manager();
        b.split_paragraph(&local("B"), Position::new("body", 7))
            .unwrap();
        assert_eq!(b.paragraph_spans("body").unwrap().len(), 3);
        assert!(undo.undo());
        assert_eq!(b.paragraph_spans("body").unwrap(), spans);

        // The spans are the cached index's: one put in its place is read.
        let header = b.segment_index("header:rId7").unwrap();
        let epoch = b.epoch.load(Ordering::Relaxed);
        b.segment_indexes
            .lock()
            .unwrap()
            .insert("body".into(), (epoch, header));
        assert_eq!(
            b.paragraph_spans("body").unwrap(),
            b.paragraph_spans("header:rId7").unwrap()
        );
    }

    /// A body whose first paragraph holds a REF field whose result keeps a
    /// tracked insertion inside a hyperlink, then "tail".
    fn field_change_doc() -> EditingDoc {
        let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t xml:space="preserve">para </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF a \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:hyperlink w:anchor="a"><w:ins w:id="1" w:author="Ann" w:date="2026-01-01T00:00:00Z"><w:r><w:t>linked</w:t></w:r></w:ins></w:hyperlink><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p><w:r><w:t>tail</w:t></w:r></w:p></w:body></w:document>"#;
        let bytes =
            ooxml_opc::rezip_parts(&[("word/document.xml".into(), xml.as_bytes().to_vec())])
                .unwrap();
        let doc = EditingDoc::new(7);
        seed::seed_from_docx(&doc, &bytes).unwrap();
        doc
    }

    #[test]
    fn a_story_whose_fields_can_keep_changes_is_read_again_after_any_edit() {
        let doc = field_change_doc();
        let replica = EditingDoc::new(8);
        replica
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        assert!(doc.has_field_changes() && replica.has_field_changes());
        let kept = |doc: &EditingDoc| {
            Arc::clone(&doc.kept_field_changes.lock().unwrap().entries["body"].1)
        };
        let before = kept(&doc);

        // Plain typing in "tail": the field could keep a change, so it is read again.
        let tail = doc.story_len("body").unwrap() - 1;
        doc.insert_text(
            &local("A"),
            Position::new("body", tail),
            "!",
            FormatPolicy::Plain,
        )
        .unwrap();
        assert!(doc.has_field_changes());
        assert!(!Arc::ptr_eq(&kept(&doc), &before));

        // Accepting everything on the peer resolves the field's change here too.
        doc.accept_change(&local("A"), &ChangeTarget::All).unwrap();
        assert!(!doc.has_field_changes());
        replica
            .apply_update_v1(
                &doc.encode_diff_v1(&replica.encode_state_vector_v1())
                    .unwrap(),
            )
            .unwrap();
        assert!(!replica.has_field_changes());
    }

    #[test]
    fn story_revisions_name_the_stories_each_change_touched() {
        let (a, b) = peers("one two", 1, 2);
        // The stories changed after `since`, sorted, with the current revision.
        let changed_since = |since: u64| {
            let revisions = b.story_revisions.lock().unwrap();
            let mut stories: Vec<String> = revisions
                .stamped
                .iter()
                .filter(|(_, revision)| **revision > since)
                .map(|(story, _)| story.to_string())
                .collect();
            stories.sort();
            (revisions.current, revisions.structure, stories)
        };
        let (since, structure, stories) = changed_since(0);
        assert_eq!(stories, ["body", "header:rId7"]);

        a.insert_text(
            &local("A"),
            Position::new("body", 3),
            "!",
            FormatPolicy::Plain,
        )
        .unwrap();
        b.apply_update_v1(&a.encode_state_as_update_v1()).unwrap();
        let (since, typed, stories) = changed_since(since);
        assert_eq!(stories, ["body"], "a remote text edit");
        assert_eq!(typed, structure, "typing moves no table");
        let marked = |story: &str| {
            let revisions = b.story_revisions.lock().unwrap();
            revisions.marked.get(story).copied().unwrap_or(0)
        };
        assert!(marked("body") < since, "plain typing marks nothing");

        // Remote Backspace, Delete, Enter and a join (Q808 A): "on!" | "two".
        let mut since = since;
        for edit in 0..4 {
            let before = a.encode_state_vector_v1();
            match edit {
                0 => a.delete_range(&local("A"), StoryRange::new("body", 2, 3)),
                1 => a.delete_range(&local("A"), StoryRange::new("body", 3, 4)),
                2 => a
                    .split_paragraph(&local("A"), Position::new("body", 3))
                    .map(|_| Receipt::default()),
                _ => a.delete_range(&local("A"), StoryRange::new("body", 3, 4)),
            }
            .unwrap();
            b.apply_update_v1(&a.encode_diff_v1(&before).unwrap())
                .unwrap();
            let (now, moved, stories) = changed_since(since);
            assert_eq!(stories, ["body"], "edit {edit}");
            assert_eq!(moved, structure, "edit {edit} moves no table");
            since = now;
        }
        assert_eq!(b.paragraphs("body").unwrap()[0].text, "on!two");
        assert!(marked("body") < since, "nor do they mark it");

        // A paragraph property stamps its story; a suggestion marks it.
        let header = b.paragraphs("header:rId7").unwrap()[0].para_id.clone();
        b.set_paragraph_attr(&header, "keepNext", Any::Bool(true))
            .unwrap();
        let (since, _, stories) = changed_since(since);
        assert_eq!(stories, ["header:rId7"], "a pilcrow property");
        assert!(marked("header:rId7") < since);
        b.insert_text(
            &suggesting("B"),
            Position::new("header:rId7", 0),
            "s",
            FormatPolicy::Plain,
        )
        .unwrap();
        let (since, _, _) = changed_since(since);
        assert_eq!(marked("header:rId7"), since, "a suggestion marks its story");

        // A table embed inserted, its rows set and the embed deleted each move
        // the structure on, as do a story added and one removed.
        let rows = |cells: usize| Any::Array(Arc::from(vec![Any::Null; cells]));
        let mut structure = typed;
        for op in [
            RawOp::InsertEmbed {
                index: 0,
                kind: "table".into(),
                payload: vec![("rows".into(), rows(0))],
                attrs: Attrs::new(),
            },
            RawOp::SetEmbedAttr {
                index: 0,
                key: "rows".into(),
                value: rows(1),
            },
            RawOp::Delete { index: 0, len: 1 },
        ] {
            b.apply_raw_ops("body", vec![op], &local("B")).unwrap();
            let moved = changed_since(since).1;
            assert!(moved > structure);
            structure = moved;
        }
        b.create_story("fn:1", "note", "Normal", "left").unwrap();
        b.delete_story("header:rId7").unwrap();
        let (_, created, stories) = changed_since(since);
        assert_eq!(
            stories,
            ["body", "fn:1", "header:rId7"],
            "created and deleted stories"
        );
        assert!(created > structure + 1, "a story added or removed");
    }

    fn peers(text: &str, a_id: u64, b_id: u64) -> (EditingDoc, EditingDoc) {
        let baseline = seed(text);
        let update = baseline.encode_state_as_update_v1();
        let a = EditingDoc::new(a_id);
        let b = EditingDoc::new(b_id);
        a.apply_update_v1(&update).unwrap();
        b.apply_update_v1(&update).unwrap();
        (a, b)
    }

    fn sync(a: &EditingDoc, b: &EditingDoc) {
        let from_a = a.encode_state_as_update_v1();
        let from_b = b.encode_state_as_update_v1();
        a.apply_update_v1(&from_b).unwrap();
        b.apply_update_v1(&from_a).unwrap();
    }

    fn resolved(doc: &EditingDoc, comment_id: &str) -> ResolvedCommentAnchor {
        doc.resolve_comment(comment_id).unwrap().remove(0)
    }

    fn marker_attributes(doc: &EditingDoc, marker: &str) -> BTreeMap<String, Any> {
        doc.story_segments("body")
            .unwrap()
            .into_iter()
            .find_map(|segment| match segment.content {
                SegmentContent::Text(value) if value.contains(marker) => Some(segment.attributes),
                _ => None,
            })
            .unwrap_or_else(|| panic!("marker {marker:?} was not found"))
    }

    fn revision_author(attributes: &BTreeMap<String, Any>, key: &str) -> Option<String> {
        let Any::Map(revision) = attributes.get(key)? else {
            return None;
        };
        let Any::String(author) = revision.get("author")? else {
            return None;
        };
        Some(author.to_string())
    }

    fn seed_paragraph(text: &str) -> SeedParagraph {
        SeedParagraph {
            text: text.to_owned(),
            p_style: "Normal".to_owned(),
            alignment: "left".to_owned(),
        }
    }

    #[test]
    fn seed_story_returns_ids_in_order_and_marks_paragraphs() {
        let doc = EditingDoc::new(100);
        let ids = doc
            .seed_story(
                "body",
                &[
                    seed_paragraph("one"),
                    seed_paragraph("two"),
                    seed_paragraph(""),
                ],
            )
            .unwrap();
        assert_eq!(ids.len(), 3);
        let segments = doc.story_segments("body").unwrap();
        let joined: String = segments
            .iter()
            .filter_map(|segment| match &segment.content {
                SegmentContent::Text(text) => Some(text.clone()),
                _ => None,
            })
            .collect();
        assert_eq!(joined, "onetwo");
        assert_eq!(doc.story_len("body").unwrap(), 3 + "onetwo".len() as u32);
    }

    #[test]
    fn seed_story_rejects_breaks_without_committing() {
        let doc = EditingDoc::new(100);
        let result = doc.seed_story("body", &[seed_paragraph("ok"), seed_paragraph("bad\ntext")]);
        assert!(matches!(result, Err(OpError::TextContainsBreak)));
        assert!(matches!(
            doc.story_len("body"),
            Err(EditError::StoryNotFound(_))
        ));
    }

    #[test]
    fn seed_story_rejects_empty_and_existing() {
        let doc = EditingDoc::new(100);
        assert!(matches!(
            doc.seed_story("body", &[]),
            Err(OpError::EmptyRange)
        ));
        doc.seed_story("body", &[seed_paragraph("a")]).unwrap();
        assert!(matches!(
            doc.seed_story("body", &[seed_paragraph("b")]),
            Err(OpError::StoryExists(_))
        ));
    }

    #[test]
    fn local_worker_update_remains_owned_by_main_undo() {
        let main = seed("before");
        let worker = EditingDoc::new(200);
        worker
            .apply_update_v1(&main.encode_state_as_update_v1())
            .unwrap();
        let mut undo = main.undo_manager();

        worker
            .insert_text(
                &local("worker"),
                Position::new("body", 6),
                " after",
                FormatPolicy::Plain,
            )
            .unwrap();
        main.apply_local_update_v1(&worker.encode_state_as_update_v1())
            .unwrap();

        assert_eq!(main.paragraphs("body").unwrap()[0].text, "before after");
        assert!(undo.undo());
        assert_eq!(main.paragraphs("body").unwrap()[0].text, "before");
    }

    #[test]
    fn state_vector_diff_converges_and_rejects_invalid_vectors() {
        let left = seed("before");
        let right = EditingDoc::new(200);
        right
            .apply_update_v1(&left.encode_state_as_update_v1())
            .unwrap();
        let baseline = right.encode_state_vector_v1();

        left.insert_text(
            &local("left"),
            Position::new("body", 6),
            " after",
            FormatPolicy::Plain,
        )
        .unwrap();
        let update = left.encode_diff_v1(&baseline).unwrap();
        right.apply_update_v1(&update).unwrap();

        assert_eq!(left.paragraphs("body"), right.paragraphs("body"));
        assert_eq!(
            left.encode_state_vector_v1(),
            right.encode_state_vector_v1()
        );
        assert!(matches!(
            left.encode_diff_v1(&[0xff]),
            Err(EditError::InvalidStateVector(_))
        ));
    }

    #[test]
    fn assoc_orientation_lock() {
        let (a, b) = peers("ab", 1, 2);
        let story = story_ref(&a.doc.transact(), "body").unwrap();
        let after = story
            .sticky_index(&a.doc.transact(), 1, Assoc::After)
            .unwrap();
        let before = story
            .sticky_index(&a.doc.transact(), 1, Assoc::Before)
            .unwrap();
        b.insert_text(
            &local("B"),
            Position::new("body", 1),
            "X",
            FormatPolicy::Plain,
        )
        .unwrap();
        a.apply_update_v1(&b.encode_state_as_update_v1()).unwrap();
        // Actual behavior: After follows the concurrent insertion; Before stays before it.
        let txn = a.doc.transact();
        assert_eq!(
            (
                after.get_offset(&txn).unwrap().index,
                before.get_offset(&txn).unwrap().index
            ),
            (2, 1)
        );
    }

    #[test]
    fn split_merge_are_clean_sequence_ops_under_concurrency() {
        let (a, b) = peers("left suffix", 1, 2);
        let split = a
            .split_paragraph(&local("A"), Position::new("body", 5))
            .unwrap();
        b.insert_text(
            &local("B"),
            Position::new("body", 8),
            "REMOTE ",
            FormatPolicy::Plain,
        )
        .unwrap();
        sync(&a, &b);

        let paragraphs = a.paragraphs("body").unwrap();
        assert_eq!(paragraphs[0].text, "left ");
        assert_eq!(paragraphs[1].text, "sufREMOTE fix");
        assert_eq!(paragraphs, b.paragraphs("body").unwrap());
        assert_eq!(a.paragraphs("header:rId7").unwrap()[0].text, "Header");

        // The contract split gives the FIRST half the original paraId; its mark is the new
        // pilcrow at the split point.
        assert_eq!(
            a.paragraph_mark_position(&split.first_para_id).unwrap(),
            Position::new("body", 5)
        );
        a.merge_paragraphs(&local("A"), &split.first_para_id, MergeDirection::Forward)
            .unwrap();
        sync(&a, &b);
        assert_eq!(a.paragraphs("body").unwrap()[0].text, "left sufREMOTE fix");

        let merged_para_id = a.paragraphs("body").unwrap()[0].para_id.clone();
        a.toggle_format(
            &local("A"),
            StoryRange::new("body", 0, 4),
            SimpleFormat::Bold,
        )
        .unwrap();
        a.set_paragraph_attr(&merged_para_id, "alignment", Any::from("right"))
            .unwrap();
        sync(&a, &b);
        assert_eq!(
            marker_attributes(&a, "left").get("bold"),
            Some(&Any::Bool(true))
        );
        assert_eq!(
            a.paragraphs("body").unwrap()[0].properties.get("alignment"),
            Some(&Any::from("right"))
        );
        assert_eq!(a.paragraphs("body").unwrap(), b.paragraphs("body").unwrap());
        assert_eq!(
            a.doc.transact().state_vector(),
            b.doc.transact().state_vector(),
            "replicas contain identical CRDT history"
        );
    }

    #[test]
    fn comment_anchor_survives_insert_split_and_delete_undo_redo() {
        let baseline = seed("alpha beta gamma omega");
        let comment_id = baseline
            .add_comment(
                &[StoryRange::new("body", 6, 16)],
                "Reviewer",
                DATE,
                Any::from("comment body"),
            )
            .unwrap();
        let update = baseline.encode_state_as_update_v1();
        let a = EditingDoc::new(1);
        let b = EditingDoc::new(2);
        a.apply_update_v1(&update).unwrap();
        b.apply_update_v1(&update).unwrap();

        b.insert_text(
            &local("B"),
            Position::new("body", 11),
            "REMOTE ",
            FormatPolicy::Plain,
        )
        .unwrap();
        sync(&a, &b);
        assert_eq!(
            (
                resolved(&a, &comment_id).start,
                resolved(&a, &comment_id).end
            ),
            (6, 23)
        );

        a.split_paragraph(&local("A"), Position::new("body", 11))
            .unwrap();
        let before_delete = resolved(&a, &comment_id);
        assert_eq!((before_delete.start, before_delete.end), (6, 24));

        let mut undo = a.undo_manager();
        // Delete strictly inside the annotation, leaving both boundary identities alive. yrs can
        // follow ordinary redone chains, but does not promise the exact original side when the
        // boundary item itself is deleted and recreated (and cannot recover it after GC).
        a.delete_range(&local("A"), StoryRange::new("body", 13, 19))
            .unwrap();
        let after_delete = resolved(&a, &comment_id);
        assert_eq!((after_delete.start, after_delete.end), (6, 18));

        assert!(undo.undo());
        let after_undo = resolved(&a, &comment_id);
        assert_eq!((after_undo.start, after_undo.end), (6, 24));
        assert!(undo.redo());
        let after_redo = resolved(&a, &comment_id);
        assert_eq!((after_redo.start, after_redo.end), (6, 18));
    }

    #[test]
    fn case_e_plain_insert_inherits_delete_but_suggested_insert_is_legal() {
        let (plain_a, plain_b) = peers("abcdef", 1, 2);
        plain_a
            .delete_range(&suggesting("Alice"), StoryRange::new("body", 2, 4))
            .unwrap();
        plain_b
            .insert_text(
                &local("Bob"),
                Position::new("body", 3),
                "PLAIN",
                FormatPolicy::Plain,
            )
            .unwrap();
        sync(&plain_a, &plain_b);
        let wrong = marker_attributes(&plain_a, "PLAIN");
        // Wrong but unavoidable case E: Alice's concurrent range format captures Bob's plain text.
        assert_eq!(revision_author(&wrong, DEL).as_deref(), Some("Alice"));
        assert_eq!(revision_author(&wrong, INS), None);

        let (suggest_a, suggest_b) = peers("abcdef", 11, 12);
        suggest_a
            .delete_range(&suggesting("Alice"), StoryRange::new("body", 2, 4))
            .unwrap();
        suggest_b
            .insert_text(
                &suggesting("Bob"),
                Position::new("body", 3),
                "SUGGEST",
                FormatPolicy::Plain,
            )
            .unwrap();
        sync(&suggest_a, &suggest_b);
        let legal = marker_attributes(&suggest_a, "SUGGEST");
        // Suggesting mode makes the same race legal and reviewable as nested w:ins > w:del.
        assert_eq!(revision_author(&legal, DEL).as_deref(), Some("Alice"));
        assert_eq!(revision_author(&legal, INS).as_deref(), Some("Bob"));
    }
}

pub mod bridge;

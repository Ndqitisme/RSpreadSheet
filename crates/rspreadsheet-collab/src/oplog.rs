//! Compact binary operation log (`RSOP v1`) and gap-aware state vector (`RSSV v1`)
//! providing 100% idempotent, out-of-order-safe delta synchronization.

use std::collections::{BTreeMap, BTreeSet};

use rspreadsheet_model::{
    AutoFilterState, AxisMetric, BorderEdge, BorderStyle, CellBorders, CellComment, CellCoord,
    CellError, CellProtection, CellStyle, CellValue, ColId, HorizontalAlign, MergedRegion, RowId,
    SheetId, SheetVisibility, UnderlineStyle, VerticalAlign, Workbook,
};

use crate::error::CollabError;
use crate::snapshot::{
    decode_data_bar_exts, decode_media_asset, decode_media_mime, decode_opt_auto_filter,
    decode_sheet_baseline_meta, encode_data_bar_exts, encode_media_asset, encode_media_mime,
    encode_opt_auto_filter, encode_sheet_baseline_meta,
};
use crate::frackey::FracKey;
use crate::hlc::Hlc;
use crate::records::{
    Record, RecordKey, chart_cell, chart_from_text, chart_key_of_cell, chart_to_text,
    decode_opt_record, decode_record_key, encode_opt_record, encode_record_key,
};

/// 5-byte magic header for `RSOP v1` delta streams.
pub const RSOP_MAGIC: [u8; 5] = *b"RSOP\x01";

/// 5-byte magic header for `RSSV v1` state vectors.
pub const RSSV_MAGIC: [u8; 5] = *b"RSSV\x01";

/// Globally unique operation identifier `(origin_peer, op_seq)` (`seq >= 1`).
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug, Default)]
pub struct OpId {
    pub peer_id: u32,
    pub seq: u64,
}

impl OpId {
    pub const ZERO: Self = Self { peer_id: 0, seq: 0 };

    #[inline]
    pub const fn new(peer_id: u32, seq: u64) -> Self {
        Self { peer_id, seq }
    }
}

/// Per-peer causal progress tracking both the contiguous prefix `1..=contiguous_seq`
/// and any out-of-order `seq > contiguous_seq` gaps so out-of-order delivery never drops
/// or misreports missing operations.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct PeerProgress {
    pub contiguous_seq: u64,
    pub out_of_order: BTreeSet<u64>,
}

impl PeerProgress {
    /// Returns `true` if `seq` (`>= 1`) has already been applied.
    #[inline]
    pub fn has_seen(&self, seq: u64) -> bool {
        seq <= self.contiguous_seq || self.out_of_order.contains(&seq)
    }

    /// Marks `seq` (`>= 1`) as applied. Returns `true` if newly seen, `false` if duplicate.
    pub fn mark_seen(&mut self, seq: u64) -> bool {
        if seq == 0 || self.has_seen(seq) {
            return false;
        }
        if seq == self.contiguous_seq + 1 {
            self.contiguous_seq = seq;
            while let Some(next) = self.contiguous_seq.checked_add(1) {
                if !self.out_of_order.remove(&next) {
                    break;
                }
                self.contiguous_seq = next;
            }
        } else {
            self.out_of_order.insert(seq);
        }
        true
    }

    /// Highest sequence number observed for this peer (contiguous or out-of-order).
    #[inline]
    pub fn max_seen(&self) -> u64 {
        self.out_of_order
            .iter()
            .next_back()
            .copied()
            .unwrap_or(self.contiguous_seq)
            .max(self.contiguous_seq)
    }

    /// Returns `true` if `self` has already observed every sequence present in `other`.
    pub fn covers(&self, other: &Self) -> bool {
        if self.contiguous_seq < other.contiguous_seq {
            return false;
        }
        other.out_of_order.iter().all(|&seq| self.has_seen(seq))
    }

    /// Merges all causal progress from `other` into `self` in $O(|other.\text{out\_of\_order}|)$ time
    /// ($O(1)$ with respect to `other.contiguous_seq`), returning `true` if `self` advanced.
    pub fn merge_from(&mut self, other: &Self) -> bool {
        let prev_contig = self.contiguous_seq;
        let prev_ooo_len = self.out_of_order.len();

        if other.contiguous_seq > self.contiguous_seq {
            self.contiguous_seq = other.contiguous_seq;
            self.out_of_order = match self.contiguous_seq.checked_add(1) {
                Some(first_keep) => self.out_of_order.split_off(&first_keep),
                None => BTreeSet::new(),
            };
            while let Some(next) = self.contiguous_seq.checked_add(1) {
                if !self.out_of_order.remove(&next) {
                    break;
                }
                self.contiguous_seq = next;
            }
        }

        for &seq in &other.out_of_order {
            self.mark_seen(seq);
        }

        self.contiguous_seq != prev_contig || self.out_of_order.len() != prev_ooo_len
    }
}

/// Distributed state vector mapping `origin_peer -> PeerProgress`.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct StateVector {
    pub peers: BTreeMap<u32, PeerProgress>,
}

impl StateVector {
    #[inline]
    pub fn new() -> Self {
        Self::default()
    }

    /// Checks whether `id` has already been applied on this replica.
    #[inline]
    pub fn has_seen(&self, id: OpId) -> bool {
        if id.seq == 0 {
            return true;
        }
        self.peers
            .get(&id.peer_id)
            .is_some_and(|p| p.has_seen(id.seq))
    }

    /// Records `id` as applied, returning `true` if newly applied or `false` if already seen.
    #[inline]
    pub fn mark_seen(&mut self, id: OpId) -> bool {
        if id.seq == 0 {
            return false;
        }
        self.peers.entry(id.peer_id).or_default().mark_seen(id.seq)
    }

    /// Highest sequence number seen from `peer_id` (`0` if none).
    #[inline]
    pub fn max_seq_for_peer(&self, peer_id: u32) -> u64 {
        self.peers.get(&peer_id).map_or(0, PeerProgress::max_seen)
    }

    /// Returns `true` if `self` has empty progress across all peers.
    #[inline]
    pub fn is_empty(&self) -> bool {
        self.peers
            .values()
            .all(|p| p.contiguous_seq == 0 && p.out_of_order.is_empty())
    }

    /// Returns `true` if `self` covers every `(peer_id, seq)` recorded in `other`.
    pub fn covers(&self, other: &Self) -> bool {
        other.peers.iter().all(|(&pid, other_prog)| {
            if other_prog.contiguous_seq == 0 && other_prog.out_of_order.is_empty() {
                return true;
            }
            self.peers
                .get(&pid)
                .is_some_and(|my_prog| my_prog.covers(other_prog))
        })
    }

    /// Merges causal progress from `other` into `self`, returning `true` if any peer advanced.
    pub fn merge_from(&mut self, other: &Self) -> bool {
        let mut changed = false;
        for (&pid, other_prog) in &other.peers {
            if other_prog.contiguous_seq == 0 && other_prog.out_of_order.is_empty() {
                continue;
            }
            changed |= self.peers.entry(pid).or_default().merge_from(other_prog);
        }
        changed
    }

    /// Encodes this state vector in compact `RSSV v1` binary format.
    pub fn encode(&self) -> Vec<u8> {
        let mut w = VarWriter::with_capacity(8 + self.peers.len() * 8);
        w.write_raw(&RSSV_MAGIC);
        let active: Vec<(&u32, &PeerProgress)> = self
            .peers
            .iter()
            .filter(|(_, p)| p.contiguous_seq > 0 || !p.out_of_order.is_empty())
            .collect();
        w.write_var_u32(active.len() as u32);
        for (&peer_id, prog) in active {
            w.write_var_u32(peer_id);
            w.write_var_u64(prog.contiguous_seq);
            w.write_var_u32(prog.out_of_order.len() as u32);
            let mut prev = prog.contiguous_seq;
            for &seq in &prog.out_of_order {
                // Every out-of-order seq is strictly > contiguous_seq + 1 and strictly ascending.
                let delta = seq - prev;
                w.write_var_u64(delta);
                prev = seq;
            }
        }
        w.into_bytes()
    }

    /// Decodes an `RSSV v1` binary state vector (an empty `&[]` slice decodes as an empty `StateVector`
    /// for seamless initial `CLIENT_HELLO` handshakes).
    pub fn decode(bytes: &[u8]) -> Result<Self, CollabError> {
        if bytes.is_empty() {
            return Ok(Self::default());
        }
        let mut r = VarReader::new(bytes);
        r.expect_magic(&RSSV_MAGIC, "RSSV v1")?;
        let out = Self::decode_body(&mut r)?;
        r.expect_eof()?;
        Ok(out)
    }

    pub(crate) fn encode_body(&self, w: &mut VarWriter) {
        let active: Vec<(&u32, &PeerProgress)> = self
            .peers
            .iter()
            .filter(|(_, p)| p.contiguous_seq > 0 || !p.out_of_order.is_empty())
            .collect();
        w.write_var_u32(active.len() as u32);
        for (&peer_id, prog) in active {
            w.write_var_u32(peer_id);
            w.write_var_u64(prog.contiguous_seq);
            w.write_var_u32(prog.out_of_order.len() as u32);
            let mut prev = prog.contiguous_seq;
            for &seq in &prog.out_of_order {
                w.write_var_u64(seq - prev);
                prev = seq;
            }
        }
    }

    pub(crate) fn decode_body(r: &mut VarReader<'_>) -> Result<Self, CollabError> {
        let peer_count = r.read_var_u32("StateVector.peer_count")? as usize;
        // Each peer entry uses at least 3 varint bytes (`peer_id`, `contiguous_seq`, `extra_count`).
        if peer_count.saturating_mul(3) > r.remaining() {
            return Err(CollabError::TruncatedBuffer {
                context: "StateVector.peers",
            });
        }
        let mut peers = BTreeMap::new();
        let mut prev_peer: Option<u32> = None;
        for _ in 0..peer_count {
            let peer_id = r.read_var_u32("StateVector.peer_id")?;
            if let Some(last) = prev_peer {
                if peer_id <= last {
                    return Err(CollabError::CorruptedPayload {
                        context: "StateVector non-ascending peer_id",
                    });
                }
            }
            prev_peer = Some(peer_id);

            let contiguous_seq = r.read_var_u64("StateVector.contiguous_seq")?;
            let extra_count = r.read_var_u32("StateVector.extra_count")? as usize;
            if extra_count > r.remaining() {
                return Err(CollabError::TruncatedBuffer {
                    context: "StateVector.out_of_order",
                });
            }
            let mut out_of_order = BTreeSet::new();
            let mut cur = contiguous_seq;
            for i in 0..extra_count {
                let delta = r.read_var_u64("StateVector.extra_delta")?;
                // First out-of-order seq must leave a gap >= 2 above contiguous_seq (otherwise it would be contiguous!),
                // and every subsequent delta must be >= 1.
                let min_delta = if i == 0 { 2 } else { 1 };
                if delta < min_delta {
                    return Err(CollabError::CorruptedPayload {
                        context: "StateVector invalid out_of_order gap",
                    });
                }
                cur = cur.checked_add(delta).ok_or(CollabError::CorruptedPayload {
                    context: "StateVector out_of_order seq overflow",
                })?;
                out_of_order.insert(cur);
            }
            peers.insert(
                peer_id,
                PeerProgress {
                    contiguous_seq,
                    out_of_order,
                },
            );
        }
        Ok(Self { peers })
    }
}

/// Network-portable scalar cell value independent of local [`Workbook`] string interner IDs.
#[derive(Clone, PartialEq, Eq, Hash, Debug, Default)]
pub enum CrdtValue {
    #[default]
    Empty,
    /// Canonicalized finite IEEE 754 `f64` bit pattern (`-0.0` normalized to `+0.0`).
    NumberBits(u64),
    Bool(bool),
    Text(String),
    Error(CellError),
}

impl CrdtValue {
    /// Constructs a numeric [`CrdtValue`], normalizing `-0.0` to `+0.0` and non-finite `NaN`/`±Inf`
    /// to `CrdtValue::Error(CellError::Num)` matching [`CellValue::from_f64`].
    #[inline]
    pub fn number(val: f64) -> Self {
        if !val.is_finite() {
            Self::Error(CellError::Num)
        } else if val == 0.0 {
            Self::NumberBits(0.0f64.to_bits())
        } else {
            Self::NumberBits(val.to_bits())
        }
    }

    #[inline]
    pub fn text(s: impl Into<String>) -> Self {
        Self::Text(s.into())
    }

    #[inline]
    pub const fn boolean(b: bool) -> Self {
        Self::Bool(b)
    }

    #[inline]
    pub const fn error(err: CellError) -> Self {
        Self::Error(err)
    }

    #[inline]
    pub const fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }

    #[inline]
    pub fn as_number(&self) -> Option<f64> {
        match *self {
            Self::NumberBits(bits) => Some(f64::from_bits(bits)),
            _ => None,
        }
    }

    #[inline]
    pub const fn as_bool(&self) -> Option<bool> {
        match *self {
            Self::Bool(b) => Some(b),
            _ => None,
        }
    }

    #[inline]
    pub fn as_text(&self) -> Option<&str> {
        match self {
            Self::Text(s) => Some(s.as_str()),
            _ => None,
        }
    }

    #[inline]
    pub const fn as_error(&self) -> Option<CellError> {
        match *self {
            Self::Error(e) => Some(e),
            _ => None,
        }
    }

    /// Captures a [`CellValue`] from `wb` (resolving [`rspreadsheet_model::StringId`] via `wb.strings`).
    pub fn from_model(value: &CellValue, wb: &Workbook) -> Self {
        match *value {
            CellValue::Empty => Self::Empty,
            CellValue::Number(n) => Self::number(n),
            CellValue::Bool(b) => Self::Bool(b),
            CellValue::Text(sid) => Self::Text(wb.strings.get(sid).to_owned()),
            CellValue::Error(e) => Self::Error(e),
        }
    }

    /// Materializes this [`CrdtValue`] into `wb` (interning strings into `wb.strings`).
    pub fn to_model(&self, wb: &mut Workbook) -> CellValue {
        match self {
            Self::Empty => CellValue::Empty,
            Self::NumberBits(bits) => CellValue::from_f64(f64::from_bits(*bits)),
            Self::Bool(b) => CellValue::Bool(*b),
            Self::Text(s) => CellValue::Text(wb.strings.intern(s)),
            Self::Error(e) => CellValue::Error(*e),
        }
    }
}

impl From<f64> for CrdtValue {
    #[inline]
    fn from(v: f64) -> Self {
        Self::number(v)
    }
}

impl From<i32> for CrdtValue {
    #[inline]
    fn from(v: i32) -> Self {
        Self::number(v as f64)
    }
}

impl From<i64> for CrdtValue {
    #[inline]
    fn from(v: i64) -> Self {
        Self::number(v as f64)
    }
}

impl From<bool> for CrdtValue {
    #[inline]
    fn from(v: bool) -> Self {
        Self::Bool(v)
    }
}

impl From<&str> for CrdtValue {
    #[inline]
    fn from(v: &str) -> Self {
        Self::Text(v.to_owned())
    }
}

impl From<String> for CrdtValue {
    #[inline]
    fn from(v: String) -> Self {
        Self::Text(v)
    }
}

impl From<CellError> for CrdtValue {
    #[inline]
    fn from(v: CellError) -> Self {
        Self::Error(v)
    }
}

/// Atomic cell value + formula source stored inside a single LWW cell content register.
#[derive(Clone, PartialEq, Eq, Hash, Debug, Default)]
pub struct CellContent {
    pub value: CrdtValue,
    pub formula: Option<String>,
    /// Preserves legacy single-cell CSE array flag (`<f t="array" ref="C10">` without `XLDAPR`)
    /// across undo/redo, `RSOP` deltas, and `RSSN v2` snapshots.
    pub is_cse_array: bool,
}

impl CellContent {
    #[inline]
    pub const fn empty() -> Self {
        Self {
            value: CrdtValue::Empty,
            formula: None,
            is_cse_array: false,
        }
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.value.is_empty() && self.formula.is_none()
    }
}

impl From<CrdtValue> for CellContent {
    fn from(value: CrdtValue) -> Self {
        Self {
            value,
            ..Self::empty()
        }
    }
}

/// Number of leading rows and columns pinned by Freeze Panes.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub struct FreezePanes {
    pub rows: u32,
    pub cols: u32,
}

/// Maximum total byte length of a single attachment (raw ZIP part or media payload) that may
/// be split and reassembled via `BaselineSyncChunk::RawZipEntryChunk` / `MediaEntryChunk` (`64 MiB`).
pub const MAX_CHUNKED_ATTACHMENT_BYTES: usize = 64 * 1024 * 1024;

/// Chunked workbook/worksheet baseline metadata delivered to newly joining peers via `RSOP v1`
/// so individual WebSocket `OP_DELTA` frames split cleanly under `max_frame_bytes` even on
/// workbooks with multi-megabyte embedded images or OpenXML parts.
#[derive(Clone, PartialEq, Debug)]
pub enum BaselineSyncChunk {
    WorkbookCore {
        active_sheet: SheetId,
        date_system_1904: bool,
        workbook_ext_lst: Option<Vec<u8>>,
        preserved_content_types: Vec<u8>,
        preserved_workbook_rels: Vec<u8>,
    },
    RawZipEntry {
        path: String,
        bytes: std::sync::Arc<[u8]>,
    },
    MediaEntry(rspreadsheet_model::MediaAsset),
    SheetBaseline {
        sheet: SheetId,
        baseline: Box<crate::replica::SheetBaselineMeta>,
    },
    /// Sequential slice of a large preserved ZIP entry (`bytes.len() > chunk_limit`, `<= 64 MiB`).
    RawZipEntryChunk {
        path: String,
        total_len: u32,
        offset: u32,
        bytes: std::sync::Arc<[u8]>,
    },
    /// Sequential slice of a large workbook media asset (`<= 64 MiB`), preserving `MediaMime` and
    /// optional raw-DEFLATE metadata (`(uncompressed_len, crc32)`).
    MediaEntryChunk {
        path: String,
        mime: rspreadsheet_model::MediaMime,
        deflated_meta: Option<(u64, u32)>,
        total_len: u32,
        offset: u32,
        bytes: std::sync::Arc<[u8]>,
    },
}

/// Commutative atomic CRDT register operation payload encoded inside `RSOP v1`.
#[derive(Clone, PartialEq, Debug)]
pub enum OpPayload {
    UpsertSheet {
        sheet: SheetId,
        name: String,
        pos: FracKey,
        visible: SheetVisibility,
        tab_color_argb: Option<u32>,
    },
    SetSheetAlive {
        sheet: SheetId,
        alive: bool,
    },
    SetSheetName {
        sheet: SheetId,
        name: String,
    },
    SetSheetPos {
        sheet: SheetId,
        pos: FracKey,
    },
    SetSheetVisible {
        sheet: SheetId,
        visible: SheetVisibility,
    },
    SetSheetTabColor {
        sheet: SheetId,
        argb: Option<u32>,
    },
    /// Workbook-wide default cell style (`cellXfs[0]` / Normal font) replicated to joining peers.
    SetDefaultStyle {
        style: Option<CellStyle>,
    },
    /// Replicates baseline worksheet metadata (`page_setup`, `tables`, `drawings`, and preserved
    /// `<sheetProtection>` sidecar entry) when duplicating worksheet `from` into `to`.
    CopySheetBaseline {
        from: SheetId,
        to: SheetId,
    },
    SetSheetFreeze {
        sheet: SheetId,
        freeze: FreezePanes,
    },
    SetAutoFilter {
        sheet: SheetId,
        filter: Option<AutoFilterState>,
    },
    UpsertRow {
        sheet: SheetId,
        row: RowId,
        pos: FracKey,
        metric: AxisMetric,
    },
    SetRowAlive {
        sheet: SheetId,
        row: RowId,
        alive: bool,
    },
    SetRowPos {
        sheet: SheetId,
        row: RowId,
        pos: FracKey,
    },
    SetRowMetric {
        sheet: SheetId,
        row: RowId,
        metric: AxisMetric,
    },
    UpsertCol {
        sheet: SheetId,
        col: ColId,
        pos: FracKey,
        metric: AxisMetric,
    },
    SetColAlive {
        sheet: SheetId,
        col: ColId,
        alive: bool,
    },
    SetColPos {
        sheet: SheetId,
        col: ColId,
        pos: FracKey,
    },
    SetColMetric {
        sheet: SheetId,
        col: ColId,
        metric: AxisMetric,
    },
    SetCellContent {
        coord: CellCoord,
        content: CellContent,
    },
    SetCellStyle {
        coord: CellCoord,
        style: CellStyle,
    },
    SetCellComment {
        coord: CellCoord,
        comment: Option<CellComment>,
    },
    SetMergeAlive {
        sheet: SheetId,
        region: MergedRegion,
        alive: bool,
    },
    /// Sets a conditional format, data validation, hyperlink or defined name; `None` removes it.
    SetRecord {
        key: RecordKey,
        record: Option<Record>,
    },
    /// Server-to-client baseline workbook/worksheet metadata sync chunk sent on initial room join.
    WorkbookBaselineSync(Box<BaselineSyncChunk>),
    /// Causal compaction watermark advancing receiver [`StateVector`] across superseded
    /// operations that were garbage-collected into a [`crate::CompactedState`].
    CompactedWatermark {
        state_vector: StateVector,
    },
}

/// One uniquely identified, HLC-stamped CRDT operation in the `RSOP v1` op-log.
#[derive(Clone, PartialEq, Debug)]
pub struct CrdtOp {
    pub id: OpId,
    pub hlc: Hlc,
    pub payload: OpPayload,
}

/// Encodes a slice of [`CrdtOp`]s into a compact `RSOP v1` binary delta payload.
pub fn encode_rsop_delta(ops: &[CrdtOp]) -> Vec<u8> {
    let mut w = VarWriter::with_capacity(6 + ops.len() * 24);
    w.write_raw(&RSOP_MAGIC);
    w.write_var_u32(ops.len() as u32);
    for op in ops {
        encode_crdt_op(&mut w, op);
    }
    w.into_bytes()
}

/// Like [`encode_rsop_delta`], split so that each delta stays below `max_bytes`. Only a single
/// operation larger than that makes one that does not.
pub fn encode_rsop_deltas(ops: &[CrdtOp], max_bytes: usize) -> Vec<Vec<u8>> {
    let mut writer = RsopStreamWriter::new_chunked(max_bytes);
    for op in ops {
        writer.emit_op(op);
    }
    writer.finish_chunked()
}

/// Borrowed view of [`CrdtValue`] for zero-allocation streaming wire encoding directly from
/// [`CellPools`](crate::replica) without cloning heap `String`s.
#[derive(Clone, Copy, Debug)]
pub(crate) enum BorrowedCrdtValue<'a> {
    Empty,
    NumberBits(u64),
    Bool(bool),
    Text(&'a str),
    Error(CellError),
}

#[inline]
pub(crate) fn encode_op_header(w: &mut VarWriter, id: OpId, hlc: Hlc, tag: u8) {
    w.write_var_u32(id.peer_id);
    w.write_var_u64(id.seq);
    encode_hlc(w, hlc);
    w.write_u8(tag);
}

#[inline]
pub(crate) fn encode_borrowed_cell_content(
    w: &mut VarWriter,
    val: BorrowedCrdtValue<'_>,
    formula: Option<&str>,
    is_cse_array: bool,
) {
    match val {
        BorrowedCrdtValue::Empty => w.write_u8(0),
        BorrowedCrdtValue::NumberBits(bits) => {
            w.write_u8(1);
            w.write_u64_le(bits);
        }
        BorrowedCrdtValue::Bool(b) => {
            w.write_u8(2);
            w.write_bool(b);
        }
        BorrowedCrdtValue::Text(s) => {
            w.write_u8(3);
            w.write_str(s);
        }
        BorrowedCrdtValue::Error(err) => {
            w.write_u8(4);
            w.write_u8(err.code());
        }
    }
    match formula {
        None => w.write_u8(0),
        Some(f) => {
            w.write_u8(if is_cse_array { 2 } else { 1 });
            w.write_str(f);
        }
    }
}

/// Streaming `RSOP v1` encoder that writes operations directly into either a single wire buffer
/// (`new_single`) or bounded-size chunks (`new_chunked`) without intermediate `Vec<CrdtOp>` or
/// `BTreeMap<OpId, CrdtOp>` materialization.
pub(crate) struct RsopStreamWriter {
    body: VarWriter,
    count: u32,
    max_bytes: Option<usize>,
    deltas: Vec<Vec<u8>>,
}

impl RsopStreamWriter {
    const SINGLE_PREFIX_PAD: usize = 10;

    pub(crate) fn new_single(estimated_bytes: usize) -> Self {
        let mut body = VarWriter::with_capacity(estimated_bytes.saturating_add(Self::SINGLE_PREFIX_PAD));
        body.buf.resize(Self::SINGLE_PREFIX_PAD, 0);
        Self {
            body,
            count: 0,
            max_bytes: None,
            deltas: Vec::new(),
        }
    }

    pub(crate) fn new_chunked(max_bytes: usize) -> Self {
        let cap = max_bytes.min(1024 * 1024).saturating_add(256);
        Self {
            body: VarWriter::with_capacity(cap),
            count: 0,
            max_bytes: Some(max_bytes),
            deltas: Vec::new(),
        }
    }

    #[inline]
    pub(crate) fn emit_with<F>(&mut self, encode_fn: F)
    where
        F: FnOnce(&mut VarWriter),
    {
        if let Some(max_bytes) = self.max_bytes {
            let before = self.body.buf.len();
            encode_fn(&mut self.body);
            if self.count > 0 && self.body.buf.len().saturating_add(10) > max_bytes {
                let mut w = VarWriter::with_capacity(before.saturating_add(10));
                w.write_raw(&RSOP_MAGIC);
                w.write_var_u32(self.count);
                w.write_raw(&self.body.buf[..before]);
                self.deltas.push(w.into_bytes());
                self.body.buf.drain(..before);
                self.count = 1;
            } else {
                self.count = self.count.saturating_add(1);
            }
        } else {
            encode_fn(&mut self.body);
            self.count = self.count.saturating_add(1);
        }
    }

    #[inline]
    pub(crate) fn emit_op(&mut self, op: &CrdtOp) {
        self.emit_with(|w| encode_crdt_op(w, op));
    }

    pub(crate) fn finish_single(mut self) -> Vec<u8> {
        debug_assert!(self.max_bytes.is_none());
        let mut hdr = VarWriter::with_capacity(Self::SINGLE_PREFIX_PAD);
        hdr.write_raw(&RSOP_MAGIC);
        hdr.write_var_u32(self.count);
        let hdr_bytes = hdr.into_bytes();
        let start = Self::SINGLE_PREFIX_PAD - hdr_bytes.len();
        self.body.buf[start..Self::SINGLE_PREFIX_PAD].copy_from_slice(&hdr_bytes);
        if start > 0 {
            self.body.buf.drain(..start);
        }
        self.body.into_bytes()
    }

    pub(crate) fn finish_chunked(mut self) -> Vec<Vec<u8>> {
        debug_assert!(self.max_bytes.is_some());
        if self.count > 0 {
            let mut w = VarWriter::with_capacity(self.body.buf.len().saturating_add(10));
            w.write_raw(&RSOP_MAGIC);
            w.write_var_u32(self.count);
            w.write_raw(&self.body.buf);
            self.deltas.push(w.into_bytes());
        }
        self.deltas
    }
}

/// Decodes and validates a complete `RSOP v1` binary delta payload without mutating any state.
pub fn decode_rsop_delta(bytes: &[u8]) -> Result<Vec<CrdtOp>, CollabError> {
    let mut r = VarReader::new(bytes);
    r.expect_magic(&RSOP_MAGIC, "RSOP v1")?;
    let op_count = r.read_var_u32("RSOP.op_count")? as usize;
    // Minimum wire size of one CrdtOp is 13 bytes (`peer_id:1 + seq:1 + hlc_packed:8 + hlc_peer:1 + tag:1 + body:>=1`).
    if op_count.saturating_mul(13) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "RSOP.ops",
        });
    }
    let mut ops = Vec::with_capacity(op_count);
    for _ in 0..op_count {
        ops.push(decode_crdt_op(&mut r)?);
    }
    r.expect_eof()?;
    Ok(ops)
}

/* ============================================================================
 * Binary Wire Encoding for CrdtOp, FracKey, AxisMetric, CrdtValue, CellStyle
 * ============================================================================ */

pub(crate) fn encode_crdt_op(w: &mut VarWriter, op: &CrdtOp) {
    w.write_var_u32(op.id.peer_id);
    w.write_var_u64(op.id.seq);
    encode_hlc(w, op.hlc);
    match &op.payload {
        OpPayload::UpsertSheet {
            sheet,
            name,
            pos,
            visible,
            tab_color_argb,
        } => {
            w.write_u8(0x01);
            w.write_u16_le(sheet.0);
            w.write_str(name);
            encode_frackey(w, pos);
            encode_visibility(w, *visible);
            w.write_opt_u32_le(*tab_color_argb);
        }
        OpPayload::SetSheetAlive { sheet, alive } => {
            w.write_u8(0x02);
            w.write_u16_le(sheet.0);
            w.write_bool(*alive);
        }
        OpPayload::SetSheetName { sheet, name } => {
            w.write_u8(0x03);
            w.write_u16_le(sheet.0);
            w.write_str(name);
        }
        OpPayload::SetSheetPos { sheet, pos } => {
            w.write_u8(0x04);
            w.write_u16_le(sheet.0);
            encode_frackey(w, pos);
        }
        OpPayload::SetSheetFreeze { sheet, freeze } => {
            w.write_u8(0x05);
            w.write_u16_le(sheet.0);
            encode_freeze(w, *freeze);
        }
        OpPayload::SetAutoFilter { sheet, filter } => {
            w.write_u8(0x06);
            w.write_u16_le(sheet.0);
            encode_opt_auto_filter(w, filter.as_ref());
        }
        OpPayload::SetSheetVisible { sheet, visible } => {
            w.write_u8(0x07);
            w.write_u16_le(sheet.0);
            encode_visibility(w, *visible);
        }
        OpPayload::SetSheetTabColor { sheet, argb } => {
            w.write_u8(0x08);
            w.write_u16_le(sheet.0);
            w.write_opt_u32_le(*argb);
        }
        OpPayload::SetDefaultStyle { style } => {
            w.write_u8(0x09);
            encode_opt_cell_style(w, style.as_ref());
        }
        OpPayload::CopySheetBaseline { from, to } => {
            w.write_u8(0x0A);
            w.write_u16_le(from.0);
            w.write_u16_le(to.0);
        }
        OpPayload::UpsertRow {
            sheet,
            row,
            pos,
            metric,
        } => {
            w.write_u8(0x10);
            w.write_u16_le(sheet.0);
            w.write_u64_le(row.0);
            encode_frackey(w, pos);
            encode_axis_metric(w, *metric);
        }
        OpPayload::SetRowAlive { sheet, row, alive } => {
            w.write_u8(0x11);
            w.write_u16_le(sheet.0);
            w.write_u64_le(row.0);
            w.write_bool(*alive);
        }
        OpPayload::SetRowPos { sheet, row, pos } => {
            w.write_u8(0x12);
            w.write_u16_le(sheet.0);
            w.write_u64_le(row.0);
            encode_frackey(w, pos);
        }
        OpPayload::SetRowMetric { sheet, row, metric } => {
            w.write_u8(0x13);
            w.write_u16_le(sheet.0);
            w.write_u64_le(row.0);
            encode_axis_metric(w, *metric);
        }
        OpPayload::UpsertCol {
            sheet,
            col,
            pos,
            metric,
        } => {
            w.write_u8(0x20);
            w.write_u16_le(sheet.0);
            w.write_u64_le(col.0);
            encode_frackey(w, pos);
            encode_axis_metric(w, *metric);
        }
        OpPayload::SetColAlive { sheet, col, alive } => {
            w.write_u8(0x21);
            w.write_u16_le(sheet.0);
            w.write_u64_le(col.0);
            w.write_bool(*alive);
        }
        OpPayload::SetColPos { sheet, col, pos } => {
            w.write_u8(0x22);
            w.write_u16_le(sheet.0);
            w.write_u64_le(col.0);
            encode_frackey(w, pos);
        }
        OpPayload::SetColMetric { sheet, col, metric } => {
            w.write_u8(0x23);
            w.write_u16_le(sheet.0);
            w.write_u64_le(col.0);
            encode_axis_metric(w, *metric);
        }
        OpPayload::SetCellContent { coord, content } => {
            w.write_u8(0x30);
            encode_coord(w, *coord);
            encode_cell_content(w, content);
        }
        OpPayload::SetCellStyle { coord, style } => {
            w.write_u8(0x31);
            encode_coord(w, *coord);
            encode_cell_style(w, style);
        }
        OpPayload::SetCellComment { coord, comment } => {
            w.write_u8(0x32);
            encode_coord(w, *coord);
            encode_opt_comment(w, comment.as_ref());
        }
        OpPayload::SetMergeAlive {
            sheet,
            region,
            alive,
        } => {
            w.write_u8(0x40);
            w.write_u16_le(sheet.0);
            encode_merged_region(w, *region);
            w.write_bool(*alive);
        }
        OpPayload::SetRecord { key, record } => {
            if let Some(coord) = chart_cell(key) {
                w.write_u8(0x30);
                encode_coord(w, coord);
                encode_cell_content(w, &content_of_chart(record.as_ref()));
                return;
            }
            w.write_u8(0x50);
            encode_record_key(w, key);
            encode_opt_record(w, record.as_ref());
        }
        OpPayload::WorkbookBaselineSync(chunk) => {
            w.write_u8(0x7E);
            encode_baseline_sync_chunk(w, chunk);
        }
        OpPayload::CompactedWatermark { state_vector } => {
            w.write_u8(0x7F);
            state_vector.encode_body(w);
        }
    }
}

pub(crate) fn decode_crdt_op(r: &mut VarReader<'_>) -> Result<CrdtOp, CollabError> {
    let peer_id = r.read_var_u32("CrdtOp.peer_id")?;
    let seq = r.read_var_u64("CrdtOp.seq")?;
    if seq == 0 {
        return Err(CollabError::CorruptedPayload {
            context: "CrdtOp.seq cannot be 0",
        });
    }
    let hlc = decode_hlc(r)?;
    let tag = r.read_u8("CrdtOp.tag")?;
    let payload = match tag {
        0x01 => {
            let sheet = SheetId(r.read_u16_le("UpsertSheet.sheet")?);
            let name = r.read_str("UpsertSheet.name")?;
            let pos = decode_frackey(r)?;
            let visible = decode_visibility(r)?;
            let tab_color_argb = r.read_opt_u32_le("UpsertSheet.tab_color")?;
            OpPayload::UpsertSheet {
                sheet,
                name,
                pos,
                visible,
                tab_color_argb,
            }
        }
        0x02 => OpPayload::SetSheetAlive {
            sheet: SheetId(r.read_u16_le("SetSheetAlive.sheet")?),
            alive: r.read_bool("SetSheetAlive.alive")?,
        },
        0x03 => OpPayload::SetSheetName {
            sheet: SheetId(r.read_u16_le("SetSheetName.sheet")?),
            name: r.read_str("SetSheetName.name")?,
        },
        0x04 => OpPayload::SetSheetPos {
            sheet: SheetId(r.read_u16_le("SetSheetPos.sheet")?),
            pos: decode_frackey(r)?,
        },
        0x05 => OpPayload::SetSheetFreeze {
            sheet: SheetId(r.read_u16_le("SetSheetFreeze.sheet")?),
            freeze: decode_freeze(r)?,
        },
        0x06 => OpPayload::SetAutoFilter {
            sheet: SheetId(r.read_u16_le("SetAutoFilter.sheet")?),
            filter: decode_opt_auto_filter(r)?,
        },
        0x07 => OpPayload::SetSheetVisible {
            sheet: SheetId(r.read_u16_le("SetSheetVisible.sheet")?),
            visible: decode_visibility(r)?,
        },
        0x08 => OpPayload::SetSheetTabColor {
            sheet: SheetId(r.read_u16_le("SetSheetTabColor.sheet")?),
            argb: r.read_opt_u32_le("SetSheetTabColor.argb")?,
        },
        0x09 => OpPayload::SetDefaultStyle {
            style: decode_opt_cell_style(r)?,
        },
        0x0A => OpPayload::CopySheetBaseline {
            from: SheetId(r.read_u16_le("CopySheetBaseline.from")?),
            to: SheetId(r.read_u16_le("CopySheetBaseline.to")?),
        },
        0x10 => OpPayload::UpsertRow {
            sheet: SheetId(r.read_u16_le("UpsertRow.sheet")?),
            row: RowId(r.read_u64_le("UpsertRow.row")?),
            pos: decode_frackey(r)?,
            metric: decode_axis_metric(r)?,
        },
        0x11 => OpPayload::SetRowAlive {
            sheet: SheetId(r.read_u16_le("SetRowAlive.sheet")?),
            row: RowId(r.read_u64_le("SetRowAlive.row")?),
            alive: r.read_bool("SetRowAlive.alive")?,
        },
        0x12 => OpPayload::SetRowPos {
            sheet: SheetId(r.read_u16_le("SetRowPos.sheet")?),
            row: RowId(r.read_u64_le("SetRowPos.row")?),
            pos: decode_frackey(r)?,
        },
        0x13 => OpPayload::SetRowMetric {
            sheet: SheetId(r.read_u16_le("SetRowMetric.sheet")?),
            row: RowId(r.read_u64_le("SetRowMetric.row")?),
            metric: decode_axis_metric(r)?,
        },
        0x20 => OpPayload::UpsertCol {
            sheet: SheetId(r.read_u16_le("UpsertCol.sheet")?),
            col: ColId(r.read_u64_le("UpsertCol.col")?),
            pos: decode_frackey(r)?,
            metric: decode_axis_metric(r)?,
        },
        0x21 => OpPayload::SetColAlive {
            sheet: SheetId(r.read_u16_le("SetColAlive.sheet")?),
            col: ColId(r.read_u64_le("SetColAlive.col")?),
            alive: r.read_bool("SetColAlive.alive")?,
        },
        0x22 => OpPayload::SetColPos {
            sheet: SheetId(r.read_u16_le("SetColPos.sheet")?),
            col: ColId(r.read_u64_le("SetColPos.col")?),
            pos: decode_frackey(r)?,
        },
        0x23 => OpPayload::SetColMetric {
            sheet: SheetId(r.read_u16_le("SetColMetric.sheet")?),
            col: ColId(r.read_u64_le("SetColMetric.col")?),
            metric: decode_axis_metric(r)?,
        },
        0x30 => {
            let coord = decode_coord(r)?;
            let content = decode_cell_content(r)?;
            match chart_key_of_cell(coord) {
                Some(key) => OpPayload::SetRecord {
                    key,
                    record: chart_of_content(&content)?,
                },
                None => OpPayload::SetCellContent { coord, content },
            }
        }
        0x31 => OpPayload::SetCellStyle {
            coord: decode_coord(r)?,
            style: decode_cell_style(r)?,
        },
        0x32 => OpPayload::SetCellComment {
            coord: decode_coord(r)?,
            comment: decode_opt_comment(r)?,
        },
        0x40 => OpPayload::SetMergeAlive {
            sheet: SheetId(r.read_u16_le("SetMergeAlive.sheet")?),
            region: decode_merged_region(r)?,
            alive: r.read_bool("SetMergeAlive.alive")?,
        },
        0x50 => {
            let key = decode_record_key(r)?;
            let record = decode_opt_record(r, &key)?;
            OpPayload::SetRecord { key, record }
        }
        0x7E => OpPayload::WorkbookBaselineSync(Box::new(decode_baseline_sync_chunk(r)?)),
        0x7F => OpPayload::CompactedWatermark {
            state_vector: StateVector::decode_body(r)?,
        },
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "unknown CrdtOp payload tag",
            });
        }
    };

    Ok(CrdtOp {
        id: OpId { peer_id, seq },
        hlc,
        payload,
    })
}

pub(crate) fn encode_freeze(w: &mut VarWriter, freeze: FreezePanes) {
    w.write_var_u32(freeze.rows);
    w.write_var_u32(freeze.cols);
}

pub(crate) fn decode_freeze(r: &mut VarReader<'_>) -> Result<FreezePanes, CollabError> {
    Ok(FreezePanes {
        rows: r.read_var_u32("FreezePanes.rows")?,
        cols: r.read_var_u32("FreezePanes.cols")?,
    })
}

pub(crate) fn encode_opt_comment(w: &mut VarWriter, comment: Option<&CellComment>) {
    match comment {
        None => w.write_u8(0),
        Some(c) => {
            w.write_u8(1);
            w.write_str(&c.author);
            w.write_str(&c.text);
            w.write_bool(c.resolved);
        }
    }
}

pub(crate) fn decode_opt_comment(
    r: &mut VarReader<'_>,
) -> Result<Option<CellComment>, CollabError> {
    match r.read_u8("CellComment.flag")? {
        0 => Ok(None),
        1 => Ok(Some(CellComment {
            author: r.read_str("CellComment.author")?,
            text: r.read_str("CellComment.text")?,
            resolved: r.read_bool("CellComment.resolved")?,
        })),
        _ => Err(CollabError::CorruptedPayload {
            context: "CellComment.flag",
        }),
    }
}

#[inline]
pub(crate) fn encode_hlc(w: &mut VarWriter, hlc: Hlc) {
    w.write_u64_le(hlc.packed_time);
    w.write_var_u32(hlc.peer_id);
}

#[inline]
pub(crate) fn decode_hlc(r: &mut VarReader<'_>) -> Result<Hlc, CollabError> {
    let packed_time = r.read_u64_le("Hlc.packed_time")?;
    let peer_id = r.read_var_u32("Hlc.peer_id")?;
    Ok(Hlc {
        packed_time,
        peer_id,
    })
}

#[inline]
pub(crate) fn encode_op_id(w: &mut VarWriter, id: OpId) {
    w.write_var_u32(id.peer_id);
    w.write_var_u64(id.seq);
}

#[inline]
pub(crate) fn decode_op_id(r: &mut VarReader<'_>) -> Result<OpId, CollabError> {
    let peer_id = r.read_var_u32("OpId.peer_id")?;
    let seq = r.read_var_u64("OpId.seq")?;
    Ok(OpId { peer_id, seq })
}

#[inline]
pub(crate) fn encode_frackey(w: &mut VarWriter, key: &FracKey) {
    w.write_bytes(&key.0);
}

#[inline]
pub(crate) fn decode_frackey(r: &mut VarReader<'_>) -> Result<FracKey, CollabError> {
    let bytes = r.read_bytes("FracKey")?;
    FracKey::try_from_bytes(bytes)
}

#[inline]
pub(crate) fn encode_coord(w: &mut VarWriter, coord: CellCoord) {
    w.write_u16_le(coord.sheet.0);
    w.write_u64_le(coord.row.0);
    w.write_u64_le(coord.col.0);
}

#[inline]
pub(crate) fn decode_coord(r: &mut VarReader<'_>) -> Result<CellCoord, CollabError> {
    Ok(CellCoord {
        sheet: SheetId(r.read_u16_le("CellCoord.sheet")?),
        row: RowId(r.read_u64_le("CellCoord.row")?),
        col: ColId(r.read_u64_le("CellCoord.col")?),
    })
}

#[inline]
pub(crate) fn encode_merged_region(w: &mut VarWriter, region: MergedRegion) {
    w.write_u64_le(region.top_row.0);
    w.write_u64_le(region.left_col.0);
    w.write_u64_le(region.bottom_row.0);
    w.write_u64_le(region.right_col.0);
}

#[inline]
pub(crate) fn decode_merged_region(r: &mut VarReader<'_>) -> Result<MergedRegion, CollabError> {
    Ok(MergedRegion {
        top_row: RowId(r.read_u64_le("MergedRegion.top_row")?),
        left_col: ColId(r.read_u64_le("MergedRegion.left_col")?),
        bottom_row: RowId(r.read_u64_le("MergedRegion.bottom_row")?),
        right_col: ColId(r.read_u64_le("MergedRegion.right_col")?),
    })
}

#[inline]
pub(crate) fn encode_visibility(w: &mut VarWriter, vis: SheetVisibility) {
    w.write_u8(vis as u8);
}

#[inline]
pub(crate) fn decode_visibility(r: &mut VarReader<'_>) -> Result<SheetVisibility, CollabError> {
    match r.read_u8("SheetVisibility")? {
        0 => Ok(SheetVisibility::Visible),
        1 => Ok(SheetVisibility::Hidden),
        2 => Ok(SheetVisibility::VeryHidden),
        _ => Err(CollabError::CorruptedPayload {
            context: "invalid SheetVisibility discriminant",
        }),
    }
}

#[inline]
pub(crate) fn encode_axis_metric(w: &mut VarWriter, metric: AxisMetric) {
    w.write_u16_le(metric.size_px);
    let flags = (if metric.explicitly_sized { 0x01 } else { 0 })
        | (if metric.hidden { 0x02 } else { 0 })
        | (if metric.hidden_by_hand { 0x04 } else { 0 })
        | (if metric.hidden_by_filter { 0x08 } else { 0 });
    w.write_u8(flags);
    w.write_u8(metric.outline_level);
}

#[inline]
pub(crate) fn decode_axis_metric(r: &mut VarReader<'_>) -> Result<AxisMetric, CollabError> {
    let size_px = r.read_u16_le("AxisMetric.size_px")?;
    let flags = r.read_u8("AxisMetric.flags")?;
    if (flags & !0x0F) != 0 {
        return Err(CollabError::CorruptedPayload {
            context: "AxisMetric reserved flag bits",
        });
    }
    let outline_level = r.read_u8("AxisMetric.outline_level")?;
    Ok(AxisMetric {
        size_px,
        explicitly_sized: (flags & 0x01) != 0,
        hidden: (flags & 0x02) != 0,
        hidden_by_hand: (flags & 0x04) != 0,
        hidden_by_filter: (flags & 0x08) != 0,
        outline_level,
    })
}

pub(crate) fn encode_crdt_value(w: &mut VarWriter, val: &CrdtValue) {
    match val {
        CrdtValue::Empty => w.write_u8(0),
        CrdtValue::NumberBits(bits) => {
            w.write_u8(1);
            w.write_u64_le(*bits);
        }
        CrdtValue::Bool(b) => {
            w.write_u8(2);
            w.write_bool(*b);
        }
        CrdtValue::Text(s) => {
            w.write_u8(3);
            w.write_str(s);
        }
        CrdtValue::Error(err) => {
            w.write_u8(4);
            w.write_u8(err.code());
        }
    }
}

pub(crate) fn decode_crdt_value(r: &mut VarReader<'_>) -> Result<CrdtValue, CollabError> {
    match r.read_u8("CrdtValue.tag")? {
        0 => Ok(CrdtValue::Empty),
        1 => {
            let bits = r.read_u64_le("CrdtValue.number")?;
            Ok(CrdtValue::number(f64::from_bits(bits)))
        }
        2 => Ok(CrdtValue::Bool(r.read_bool("CrdtValue.bool")?)),
        3 => Ok(CrdtValue::Text(r.read_str("CrdtValue.text")?)),
        4 => {
            let code = r.read_u8("CrdtValue.error")?;
            let Some(err) = CellError::from_code(code) else {
                return Err(CollabError::CorruptedPayload {
                    context: "invalid CellError discriminant",
                });
            };
            Ok(CrdtValue::Error(err))
        }
        _ => Err(CollabError::CorruptedPayload {
            context: "invalid CrdtValue tag",
        }),
    }
}

pub(crate) fn encode_cell_content(w: &mut VarWriter, content: &CellContent) {
    encode_crdt_value(w, &content.value);
    match content.formula.as_deref() {
        None => w.write_u8(0),
        Some(f) => {
            w.write_u8(if content.is_cse_array { 2 } else { 1 });
            w.write_str(f);
        }
    }
}

pub(crate) fn decode_cell_content(r: &mut VarReader<'_>) -> Result<CellContent, CollabError> {
    let value = decode_crdt_value(r)?;
    let (formula, is_cse_array) = match r.read_u8("CellContent.formula_flag")? {
        0 => (None, false),
        1 => (Some(r.read_str("CellContent.formula")?), false),
        2 => (Some(r.read_str("CellContent.formula")?), true),
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "CellContent.formula_flag",
            });
        }
    };
    Ok(CellContent {
        value,
        formula,
        is_cse_array,
    })
}

/// What the cell of `chart_cell` holds.
pub(crate) fn content_of_chart(record: Option<&Record>) -> CellContent {
    let value = match record {
        Some(Record::Chart(chart)) => CrdtValue::Text(chart_to_text(chart)),
        _ => CrdtValue::Empty,
    };
    value.into()
}

/// The chart a cell of `chart_key_of_cell` holds.
pub(crate) fn chart_of_content(content: &CellContent) -> Result<Option<Record>, CollabError> {
    match &content.value {
        CrdtValue::Text(text) => chart_from_text(text).map(Some),
        _ => Ok(None),
    }
}

pub(crate) fn encode_opt_cell_style(w: &mut VarWriter, style: Option<&CellStyle>) {
    match style {
        None => w.write_u8(0),
        Some(st) => {
            w.write_u8(1);
            encode_cell_style(w, st);
        }
    }
}

pub(crate) fn decode_opt_cell_style(
    r: &mut VarReader<'_>,
) -> Result<Option<CellStyle>, CollabError> {
    match r.read_u8("OptCellStyle.flag")? {
        0 => Ok(None),
        1 => Ok(Some(decode_cell_style(r)?)),
        _ => Err(CollabError::CorruptedPayload {
            context: "OptCellStyle.flag",
        }),
    }
}

pub(crate) fn encode_cell_style(w: &mut VarWriter, style: &CellStyle) {
    if *style == CellStyle::default() {
        w.write_u8(0x00);
        return;
    }
    w.write_u8(0x01);
    w.write_opt_str(style.font_family.as_deref());
    w.write_u32_le(style.font_size_pt.to_bits());
    let prot_flags = match style.protection {
        None => 0u8,
        Some(p) => 0x20 | (if !p.locked { 0x40 } else { 0 }) | (if p.hidden { 0x80 } else { 0 }),
    };
    let bool_flags = (if style.bold { 0x01 } else { 0 })
        | (if style.italic { 0x02 } else { 0 })
        | (if style.strike { 0x04 } else { 0 })
        | (if style.wrap_text { 0x08 } else { 0 })
        | (if style.checkbox { 0x10 } else { 0 })
        | prot_flags;
    w.write_u8(bool_flags);
    w.write_u8(style.underline as u8);
    w.write_opt_u32_le(style.fg_argb);
    w.write_opt_u32_le(style.bg_argb);
    encode_border_edge(w, style.borders.top);
    encode_border_edge(w, style.borders.right);
    encode_border_edge(w, style.borders.bottom);
    encode_border_edge(w, style.borders.left);
    w.write_u8(style.h_align as u8);
    w.write_u8(style.v_align as u8);
    w.write_u8(style.indent);
    w.write_u16_le(style.num_fmt_id);
    w.write_opt_str(style.num_fmt_code.as_deref());
}

pub(crate) fn decode_cell_style(r: &mut VarReader<'_>) -> Result<CellStyle, CollabError> {
    match r.read_u8("CellStyle.tag")? {
        0x00 => Ok(CellStyle::default()),
        0x01 => {
            let font_family = r.read_opt_str("CellStyle.font_family")?;
            let font_size_pt = f32::from_bits(r.read_u32_le("CellStyle.font_size_pt")?);
            if !font_size_pt.is_finite() || font_size_pt <= 0.0 || font_size_pt > 409.0 {
                return Err(CollabError::CorruptedPayload {
                    context: "CellStyle.font_size_pt out of valid finite range",
                });
            }
            let bool_flags = r.read_u8("CellStyle.bool_flags")?;
            if (bool_flags & 0x20) == 0 && (bool_flags & 0xC0) != 0 {
                return Err(CollabError::CorruptedPayload {
                    context: "CellStyle reserved bool_flags bits",
                });
            }
            let protection = if (bool_flags & 0x20) != 0 {
                Some(CellProtection {
                    locked: (bool_flags & 0x40) == 0,
                    hidden: (bool_flags & 0x80) != 0,
                })
            } else {
                None
            };
            let underline = match r.read_u8("CellStyle.underline")? {
                0 => UnderlineStyle::None,
                1 => UnderlineStyle::Single,
                2 => UnderlineStyle::Double,
                3 => UnderlineStyle::SingleAccounting,
                4 => UnderlineStyle::DoubleAccounting,
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "invalid UnderlineStyle",
                    });
                }
            };
            let fg_argb = r.read_opt_u32_le("CellStyle.fg_argb")?;
            let bg_argb = r.read_opt_u32_le("CellStyle.bg_argb")?;
            let borders = CellBorders {
                top: decode_border_edge(r)?,
                right: decode_border_edge(r)?,
                bottom: decode_border_edge(r)?,
                left: decode_border_edge(r)?,
            };
            let h_align = match r.read_u8("CellStyle.h_align")? {
                0 => HorizontalAlign::General,
                1 => HorizontalAlign::Left,
                2 => HorizontalAlign::Center,
                3 => HorizontalAlign::Right,
                4 => HorizontalAlign::Fill,
                5 => HorizontalAlign::Justify,
                6 => HorizontalAlign::CenterContinuous,
                7 => HorizontalAlign::Distributed,
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "invalid HorizontalAlign",
                    });
                }
            };
            let v_align = match r.read_u8("CellStyle.v_align")? {
                0 => VerticalAlign::Top,
                1 => VerticalAlign::Middle,
                2 => VerticalAlign::Bottom,
                3 => VerticalAlign::Justify,
                4 => VerticalAlign::Distributed,
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "invalid VerticalAlign",
                    });
                }
            };
            let indent = r.read_u8("CellStyle.indent")?;
            let num_fmt_id = r.read_u16_le("CellStyle.num_fmt_id")?;
            let num_fmt_code = r.read_opt_str("CellStyle.num_fmt_code")?;
            Ok(CellStyle {
                font_family,
                font_size_pt,
                bold: (bool_flags & 0x01) != 0,
                italic: (bool_flags & 0x02) != 0,
                underline,
                strike: (bool_flags & 0x04) != 0,
                fg_argb,
                bg_argb,
                borders,
                h_align,
                v_align,
                wrap_text: (bool_flags & 0x08) != 0,
                indent,
                num_fmt_id,
                num_fmt_code,
                checkbox: (bool_flags & 0x10) != 0,
                protection,
            })
        }
        _ => Err(CollabError::CorruptedPayload {
            context: "invalid CellStyle tag",
        }),
    }
}

fn encode_border_edge(w: &mut VarWriter, edge: BorderEdge) {
    w.write_u8(edge.style as u8);
    if !edge.is_none() {
        w.write_opt_u32_le(edge.color_argb);
    }
}

fn decode_border_edge(r: &mut VarReader<'_>) -> Result<BorderEdge, CollabError> {
    let style = match r.read_u8("BorderEdge.style")? {
        0 => BorderStyle::None,
        1 => BorderStyle::Thin,
        2 => BorderStyle::Medium,
        3 => BorderStyle::Thick,
        4 => BorderStyle::Dashed,
        5 => BorderStyle::Dotted,
        6 => BorderStyle::Double,
        7 => BorderStyle::Hair,
        8 => BorderStyle::MediumDashed,
        9 => BorderStyle::DashDot,
        10 => BorderStyle::MediumDashDot,
        11 => BorderStyle::DashDotDot,
        12 => BorderStyle::MediumDashDotDot,
        13 => BorderStyle::SlantDashDot,
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "invalid BorderStyle",
            });
        }
    };
    let color_argb = if matches!(style, BorderStyle::None) {
        None
    } else {
        r.read_opt_u32_le("BorderEdge.color_argb")?
    };
    Ok(BorderEdge { style, color_argb })
}

/* ============================================================================
 * Compact LEB128 Binary Writer & Bounds-Checked Reader
 * ============================================================================ */

pub(crate) struct VarWriter {
    buf: Vec<u8>,
}

impl VarWriter {
    #[inline]
    pub(crate) fn with_capacity(cap: usize) -> Self {
        Self {
            buf: Vec::with_capacity(cap),
        }
    }

    #[inline]
    pub(crate) fn into_bytes(self) -> Vec<u8> {
        self.buf
    }

    #[inline]
    pub(crate) fn write_raw(&mut self, bytes: &[u8]) {
        self.buf.extend_from_slice(bytes);
    }

    #[inline]
    pub(crate) fn write_u8(&mut self, val: u8) {
        self.buf.push(val);
    }

    #[inline]
    pub(crate) fn write_bool(&mut self, val: bool) {
        self.buf.push(u8::from(val));
    }

    #[inline]
    pub(crate) fn write_u16_le(&mut self, val: u16) {
        self.buf.extend_from_slice(&val.to_le_bytes());
    }

    #[inline]
    pub(crate) fn write_u32_le(&mut self, val: u32) {
        self.buf.extend_from_slice(&val.to_le_bytes());
    }

    #[inline]
    pub(crate) fn write_u64_le(&mut self, val: u64) {
        self.buf.extend_from_slice(&val.to_le_bytes());
    }

    #[inline]
    pub(crate) fn write_opt_u32_le(&mut self, val: Option<u32>) {
        match val {
            Some(v) => {
                self.write_u8(1);
                self.write_u32_le(v);
            }
            None => self.write_u8(0),
        }
    }

    #[inline]
    pub(crate) fn write_var_u32(&mut self, mut val: u32) {
        while val >= 0x80 {
            self.buf.push(((val as u8) & 0x7F) | 0x80);
            val >>= 7;
        }
        self.buf.push(val as u8);
    }

    #[inline]
    pub(crate) fn write_var_u64(&mut self, mut val: u64) {
        while val >= 0x80 {
            self.buf.push(((val as u8) & 0x7F) | 0x80);
            val >>= 7;
        }
        self.buf.push(val as u8);
    }

    #[inline]
    pub(crate) fn write_bytes(&mut self, bytes: &[u8]) {
        self.write_var_u64(bytes.len() as u64);
        self.buf.extend_from_slice(bytes);
    }

    #[inline]
    pub(crate) fn write_str(&mut self, s: &str) {
        self.write_bytes(s.as_bytes());
    }

    #[inline]
    pub(crate) fn write_opt_str(&mut self, opt: Option<&str>) {
        match opt {
            Some(s) => {
                self.write_u8(1);
                self.write_str(s);
            }
            None => self.write_u8(0),
        }
    }
}

pub(crate) struct VarReader<'a> {
    bytes: &'a [u8],
    offset: usize,
}

impl<'a> VarReader<'a> {
    #[inline]
    pub(crate) const fn new(bytes: &'a [u8]) -> Self {
        Self { bytes, offset: 0 }
    }

    #[inline]
    pub(crate) const fn remaining(&self) -> usize {
        self.bytes.len() - self.offset
    }

    #[inline]
    pub(crate) fn has_prefix(&self, prefix: &[u8]) -> bool {
        self.remaining() >= prefix.len()
            && &self.bytes[self.offset..self.offset + prefix.len()] == prefix
    }

    pub(crate) fn expect_magic(
        &mut self,
        magic: &[u8],
        expected_label: &'static str,
    ) -> Result<(), CollabError> {
        if self.remaining() < magic.len() {
            return Err(CollabError::InvalidBinaryHeader {
                expected: expected_label,
            });
        }
        let head = &self.bytes[self.offset..self.offset + magic.len()];
        if head != magic {
            return Err(CollabError::InvalidBinaryHeader {
                expected: expected_label,
            });
        }
        self.offset += magic.len();
        Ok(())
    }

    #[inline]
    pub(crate) fn expect_eof(&self) -> Result<(), CollabError> {
        if self.remaining() != 0 {
            Err(CollabError::TrailingBytes {
                remaining: self.remaining(),
            })
        } else {
            Ok(())
        }
    }

    #[inline]
    pub(crate) fn take(
        &mut self,
        len: usize,
        context: &'static str,
    ) -> Result<&'a [u8], CollabError> {
        if len > self.remaining() {
            return Err(CollabError::TruncatedBuffer { context });
        }
        let s = &self.bytes[self.offset..self.offset + len];
        self.offset += len;
        Ok(s)
    }

    #[inline]
    pub(crate) fn read_u8(&mut self, context: &'static str) -> Result<u8, CollabError> {
        Ok(self.take(1, context)?[0])
    }

    #[inline]
    pub(crate) fn read_bool(&mut self, context: &'static str) -> Result<bool, CollabError> {
        match self.read_u8(context)? {
            0 => Ok(false),
            1 => Ok(true),
            _ => Err(CollabError::CorruptedPayload { context }),
        }
    }

    #[inline]
    pub(crate) fn read_u16_le(&mut self, context: &'static str) -> Result<u16, CollabError> {
        let s = self.take(2, context)?;
        Ok(u16::from_le_bytes([s[0], s[1]]))
    }

    #[inline]
    pub(crate) fn read_u32_le(&mut self, context: &'static str) -> Result<u32, CollabError> {
        let s = self.take(4, context)?;
        Ok(u32::from_le_bytes([s[0], s[1], s[2], s[3]]))
    }

    #[inline]
    pub(crate) fn read_u64_le(&mut self, context: &'static str) -> Result<u64, CollabError> {
        let s = self.take(8, context)?;
        Ok(u64::from_le_bytes([
            s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7],
        ]))
    }

    #[inline]
    pub(crate) fn read_opt_u32_le(
        &mut self,
        context: &'static str,
    ) -> Result<Option<u32>, CollabError> {
        match self.read_u8(context)? {
            0 => Ok(None),
            1 => Ok(Some(self.read_u32_le(context)?)),
            _ => Err(CollabError::CorruptedPayload { context }),
        }
    }

    pub(crate) fn read_var_u32(&mut self, context: &'static str) -> Result<u32, CollabError> {
        let mut acc = 0u32;
        let mut shift = 0u32;
        for _ in 0..5 {
            let byte = self.read_u8(context)?;
            let low = (byte & 0x7F) as u32;
            if shift == 28 && (byte & 0xF0) != 0 {
                return Err(CollabError::VarintOverflow);
            }
            acc |= low << shift;
            if (byte & 0x80) == 0 {
                return Ok(acc);
            }
            shift += 7;
        }
        Err(CollabError::VarintOverflow)
    }

    pub(crate) fn read_var_u64(&mut self, context: &'static str) -> Result<u64, CollabError> {
        let mut acc = 0u64;
        let mut shift = 0u32;
        for _ in 0..10 {
            let byte = self.read_u8(context)?;
            let low = (byte & 0x7F) as u64;
            if shift == 63 && byte > 1 {
                return Err(CollabError::VarintOverflow);
            }
            acc |= low << shift;
            if (byte & 0x80) == 0 {
                return Ok(acc);
            }
            shift += 7;
        }
        Err(CollabError::VarintOverflow)
    }

    pub(crate) fn read_bytes(&mut self, context: &'static str) -> Result<Vec<u8>, CollabError> {
        let len_u64 = self.read_var_u64(context)?;
        let Ok(len) = usize::try_from(len_u64) else {
            return Err(CollabError::TruncatedBuffer { context });
        };
        let s = self.take(len, context)?;
        Ok(s.to_vec())
    }

    pub(crate) fn read_str(&mut self, context: &'static str) -> Result<String, CollabError> {
        let len_u64 = self.read_var_u64(context)?;
        let Ok(len) = usize::try_from(len_u64) else {
            return Err(CollabError::TruncatedBuffer { context });
        };
        let s = self.take(len, context)?;
        std::str::from_utf8(s)
            .map(str::to_owned)
            .map_err(|_| CollabError::InvalidUtf8 { context })
    }

    pub(crate) fn read_opt_str(
        &mut self,
        context: &'static str,
    ) -> Result<Option<String>, CollabError> {
        match self.read_u8(context)? {
            0 => Ok(None),
            1 => Ok(Some(self.read_str(context)?)),
            _ => Err(CollabError::CorruptedPayload { context }),
        }
    }
}

fn encode_baseline_sync_chunk(w: &mut VarWriter, chunk: &BaselineSyncChunk) {
    match chunk {
        BaselineSyncChunk::WorkbookCore {
            active_sheet,
            date_system_1904,
            workbook_ext_lst,
            preserved_content_types,
            preserved_workbook_rels,
        } => {
            w.write_u8(0);
            w.write_u16_le(active_sheet.0);
            w.write_bool(*date_system_1904);
            match workbook_ext_lst {
                Some(ext) => {
                    w.write_u8(1);
                    w.write_bytes(ext);
                }
                None => w.write_u8(0),
            }
            w.write_bytes(preserved_content_types);
            w.write_bytes(preserved_workbook_rels);
        }
        BaselineSyncChunk::RawZipEntry { path, bytes } => {
            w.write_u8(1);
            w.write_str(path);
            w.write_bytes(bytes);
        }
        BaselineSyncChunk::MediaEntry(asset) => {
            w.write_u8(2);
            encode_media_asset(w, asset);
        }
        BaselineSyncChunk::SheetBaseline { sheet, baseline } => {
            if baseline.data_bar_exts.is_empty() {
                w.write_u8(3);
                w.write_u16_le(sheet.0);
                encode_sheet_baseline_meta(w, baseline);
            } else {
                w.write_u8(6);
                w.write_u16_le(sheet.0);
                encode_sheet_baseline_meta(w, baseline);
                encode_data_bar_exts(w, &baseline.data_bar_exts);
            }
        }
        BaselineSyncChunk::RawZipEntryChunk {
            path,
            total_len,
            offset,
            bytes,
        } => {
            w.write_u8(4);
            w.write_str(path);
            w.write_u32_le(*total_len);
            w.write_u32_le(*offset);
            w.write_bytes(bytes);
        }
        BaselineSyncChunk::MediaEntryChunk {
            path,
            mime,
            deflated_meta,
            total_len,
            offset,
            bytes,
        } => {
            w.write_u8(5);
            w.write_str(path);
            encode_media_mime(w, *mime);
            match deflated_meta {
                Some((uncompressed_len, crc32)) => {
                    w.write_u8(1);
                    w.write_var_u64(*uncompressed_len);
                    w.write_u32_le(*crc32);
                }
                None => w.write_u8(0),
            }
            w.write_u32_le(*total_len);
            w.write_u32_le(*offset);
            w.write_bytes(bytes);
        }
    }
}

fn decode_baseline_sync_chunk(r: &mut VarReader<'_>) -> Result<BaselineSyncChunk, CollabError> {
    match r.read_u8("BaselineSyncChunk.tag")? {
        0 => {
            let active_sheet = SheetId(r.read_u16_le("BaselineSyncChunk.active_sheet")?);
            let date_system_1904 = r.read_bool("BaselineSyncChunk.date_system_1904")?;
            let workbook_ext_lst = match r.read_u8("BaselineSyncChunk.workbook_ext_lst_flag")? {
                0 => None,
                1 => Some(r.read_bytes("BaselineSyncChunk.workbook_ext_lst")?),
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "BaselineSyncChunk.workbook_ext_lst_flag",
                    });
                }
            };
            let preserved_content_types =
                r.read_bytes("BaselineSyncChunk.preserved_content_types")?;
            let preserved_workbook_rels =
                r.read_bytes("BaselineSyncChunk.preserved_workbook_rels")?;
            Ok(BaselineSyncChunk::WorkbookCore {
                active_sheet,
                date_system_1904,
                workbook_ext_lst,
                preserved_content_types,
                preserved_workbook_rels,
            })
        }
        1 => {
            let path = r.read_str("BaselineSyncChunk.path")?;
            let data = r.read_bytes("BaselineSyncChunk.bytes")?;
            Ok(BaselineSyncChunk::RawZipEntry {
                path,
                bytes: std::sync::Arc::from(data),
            })
        }
        2 => Ok(BaselineSyncChunk::MediaEntry(decode_media_asset(r)?)),
        3 => {
            let sheet = SheetId(r.read_u16_le("BaselineSyncChunk.sheet")?);
            let baseline = decode_sheet_baseline_meta(r)?;
            Ok(BaselineSyncChunk::SheetBaseline {
                sheet,
                baseline: Box::new(baseline),
            })
        }
        6 => {
            let sheet = SheetId(r.read_u16_le("BaselineSyncChunk.sheet")?);
            let mut baseline = decode_sheet_baseline_meta(r)?;
            baseline.data_bar_exts = decode_data_bar_exts(r)?;
            Ok(BaselineSyncChunk::SheetBaseline {
                sheet,
                baseline: Box::new(baseline),
            })
        }
        4 => {
            let path = r.read_str("BaselineSyncChunk.chunk_path")?;
            let total_len = r.read_u32_le("BaselineSyncChunk.chunk_total_len")?;
            let offset = r.read_u32_le("BaselineSyncChunk.chunk_offset")?;
            let data = r.read_bytes("BaselineSyncChunk.chunk_bytes")?;
            let total_usize = total_len as usize;
            let offset_usize = offset as usize;
            if total_usize == 0
                || total_usize > MAX_CHUNKED_ATTACHMENT_BYTES
                || data.is_empty()
                || offset_usize.saturating_add(data.len()) > total_usize
            {
                return Err(CollabError::CorruptedPayload {
                    context: "BaselineSyncChunk.RawZipEntryChunk bounds",
                });
            }
            Ok(BaselineSyncChunk::RawZipEntryChunk {
                path,
                total_len,
                offset,
                bytes: std::sync::Arc::from(data),
            })
        }
        5 => {
            let path = r.read_str("BaselineSyncChunk.media_chunk_path")?;
            let mime = decode_media_mime(r)?;
            let deflated_meta = match r.read_u8("BaselineSyncChunk.media_chunk_deflated_flag")? {
                0 => None,
                1 => {
                    let uncomp = r.read_var_u64("BaselineSyncChunk.media_chunk_uncompressed_len")?;
                    let crc32 = r.read_u32_le("BaselineSyncChunk.media_chunk_crc32")?;
                    Some((uncomp, crc32))
                }
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "BaselineSyncChunk.media_chunk_deflated_flag",
                    });
                }
            };
            let total_len = r.read_u32_le("BaselineSyncChunk.media_chunk_total_len")?;
            let offset = r.read_u32_le("BaselineSyncChunk.media_chunk_offset")?;
            let data = r.read_bytes("BaselineSyncChunk.media_chunk_bytes")?;
            let total_usize = total_len as usize;
            let offset_usize = offset as usize;
            if total_usize == 0
                || total_usize > MAX_CHUNKED_ATTACHMENT_BYTES
                || data.is_empty()
                || offset_usize.saturating_add(data.len()) > total_usize
            {
                return Err(CollabError::CorruptedPayload {
                    context: "BaselineSyncChunk.MediaEntryChunk bounds",
                });
            }
            Ok(BaselineSyncChunk::MediaEntryChunk {
                path,
                mime,
                deflated_meta,
                total_len,
                offset,
                bytes: std::sync::Arc::from(data),
            })
        }
        _ => Err(CollabError::CorruptedPayload {
            context: "BaselineSyncChunk.tag",
        }),
    }
}

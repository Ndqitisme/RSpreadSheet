//! Workbook root container, defined names, and lossless OpenXML `UnknownPartsStore`.

use std::collections::{BTreeMap, HashMap};
use std::fmt;
use std::ops::{Deref, DerefMut};
use std::sync::{Arc, OnceLock};

use crate::drawing::MediaStore;
use crate::ids::SheetId;
use crate::intern::StringInterner;
use crate::sheet::SheetStore;
use crate::style::StyleTable;

/// Excel maximum worksheet name length (`31` UTF-16 code units / characters).
pub const MAX_SHEET_NAME_CHARS: usize = 31;

/// Preserves unedited OpenXML parts (Charts, PivotTables, VBA `vbaProject.bin`, Drawings, Slicers,
/// CustomXML, RichData metadata) and package relationships byte-for-byte across `.xlsx` round-trips.
#[derive(Clone, Default, PartialEq, Eq, Debug)]
pub struct UnknownPartsStore {
    pub raw_zip_entries: BTreeMap<String, Arc<[u8]>>,
    pub workbook_ext_lst: Option<Vec<u8>>,
    pub preserved_content_types: Vec<u8>,
    pub preserved_workbook_rels: Vec<u8>,
}

/// Workbook-scoped or worksheet-scoped Excel Defined Name (`<definedName>`).
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct DefinedName {
    pub name: String,
    /// `None` = global workbook scope; `Some(sheet_id)` = local to that worksheet.
    pub scope: Option<SheetId>,
    /// Formula expression without leading `'='` (e.g. `'Kho hàng'!$A$1:$D$50`).
    pub formula: String,
    pub comment: Option<String>,
    pub hidden: bool,
}

impl DefinedName {
    pub fn new(
        name: impl Into<String>,
        scope: Option<SheetId>,
        formula: impl Into<String>,
    ) -> Self {
        Self {
            name: name.into(),
            scope,
            formula: formula.into(),
            comment: None,
            hidden: false,
        }
    }
}

/// The defined names of a workbook: a list that finds a name without going through all of it, which
/// every formula with a name does each time it is calculated.
#[derive(Default)]
pub struct DefinedNames {
    list: Vec<DefinedName>,
    /// Positions in `list` by lower-case name. Borrowing the list mutably drops it.
    by_name: OnceLock<HashMap<String, Vec<u32>>>,
}

impl DefinedNames {
    fn key(name: &str) -> String {
        name.chars().flat_map(char::to_lowercase).collect()
    }

    fn position(&self, name: &str, scope: Option<SheetId>) -> Option<usize> {
        if self.list.is_empty() {
            return None;
        }
        let by_name = self.by_name.get_or_init(|| {
            let mut by_name: HashMap<String, Vec<u32>> = HashMap::with_capacity(self.list.len());
            for (i, d) in (0..).zip(&self.list) {
                by_name.entry(Self::key(&d.name)).or_default().push(i);
            }
            by_name
        });
        let at = by_name.get(&Self::key(name))?;
        at.iter().map(|&i| i as usize).find(|&i| self.list[i].scope == scope)
    }

    fn set(&mut self, def: DefinedName) {
        if let Some(i) = self.position(&def.name, def.scope) {
            self.list[i] = def;
            return;
        }
        if let Some(by_name) = self.by_name.get_mut() {
            by_name.entry(Self::key(&def.name)).or_default().push(self.list.len() as u32);
        }
        self.list.push(def);
    }

    /// The formula of `name` in exactly `scope`.
    pub fn formula_mut(&mut self, name: &str, scope: Option<SheetId>) -> Option<&mut String> {
        let i = self.position(name, scope)?;
        Some(&mut self.list[i].formula)
    }
}

impl Deref for DefinedNames {
    type Target = Vec<DefinedName>;

    fn deref(&self) -> &Self::Target {
        &self.list
    }
}

impl DerefMut for DefinedNames {
    fn deref_mut(&mut self) -> &mut Self::Target {
        self.by_name.take();
        &mut self.list
    }
}

impl From<Vec<DefinedName>> for DefinedNames {
    fn from(list: Vec<DefinedName>) -> Self {
        Self {
            list,
            by_name: OnceLock::new(),
        }
    }
}

impl Clone for DefinedNames {
    fn clone(&self) -> Self {
        self.list.clone().into()
    }
}

impl PartialEq for DefinedNames {
    fn eq(&self, other: &Self) -> bool {
        self.list == other.list
    }
}

impl fmt::Debug for DefinedNames {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        self.list.fmt(f)
    }
}

impl<'a> IntoIterator for &'a DefinedNames {
    type Item = &'a DefinedName;
    type IntoIter = std::slice::Iter<'a, DefinedName>;

    fn into_iter(self) -> Self::IntoIter {
        self.list.iter()
    }
}

impl<'a> IntoIterator for &'a mut DefinedNames {
    type Item = &'a mut DefinedName;
    type IntoIter = std::slice::IterMut<'a, DefinedName>;

    fn into_iter(self) -> Self::IntoIter {
        self.iter_mut()
    }
}

/// Errors produced when adding, renaming, or deleting worksheets in a [`Workbook`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum WorkbookError {
    EmptySheetName,
    /// Worksheet name exceeds 31 UTF-16 code units (`char_count` reports the UTF-16 length).
    SheetNameTooLong { char_count: usize },
    InvalidSheetNameChar(char),
    LeadingOrTrailingApostrophe,
    DuplicateSheetName(String),
    DuplicateSheetId(SheetId),
    SheetNotFound(SheetId),
    CannotRemoveLastVisibleSheet,
    SheetLimitExceeded,
}

impl fmt::Display for WorkbookError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::EmptySheetName => f.write_str("worksheet name cannot be empty"),
            Self::SheetNameTooLong { char_count } => write!(
                f,
                "worksheet name length ({char_count} UTF-16 units) exceeds maximum of {MAX_SHEET_NAME_CHARS}"
            ),
            Self::InvalidSheetNameChar(ch) => {
                write!(f, "worksheet name contains forbidden character {ch:?}")
            }
            Self::LeadingOrTrailingApostrophe => {
                f.write_str("worksheet name cannot start or end with an apostrophe")
            }
            Self::DuplicateSheetName(name) => {
                write!(f, "duplicate worksheet name: {name:?}")
            }
            Self::DuplicateSheetId(id) => {
                write!(f, "duplicate worksheet SheetId({})", id.0)
            }
            Self::SheetNotFound(id) => {
                write!(f, "worksheet SheetId({}) not found", id.0)
            }
            Self::CannotRemoveLastVisibleSheet => {
                f.write_str("cannot remove the last visible worksheet")
            }
            Self::SheetLimitExceeded => {
                f.write_str("workbook exceeded maximum capacity of 65,536 worksheets")
            }
        }
    }
}

impl std::error::Error for WorkbookError {}

/// Case-insensitive Unicode equality matching Excel's sheet and defined-name lookup rules
/// (handles Vietnamese diacritics such as `'Kho Hàng'` == `'kho hàng'` == `'KHO HÀNG'`).
#[inline]
pub fn excel_names_eq_ignore_case(a: &str, b: &str) -> bool {
    if a.is_ascii() && b.is_ascii() {
        return a.eq_ignore_ascii_case(b);
    }
    a.chars()
        .flat_map(char::to_lowercase)
        .eq(b.chars().flat_map(char::to_lowercase))
}

/// The longest start of `s` with at most `max_units` UTF-16 code units, which Excel counts lengths in.
#[must_use]
pub fn truncate_utf16(s: &str, max_units: usize) -> String {
    let mut used = 0usize;
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        let w = ch.len_utf16();
        if used + w > max_units {
            break;
        }
        used += w;
        out.push(ch);
    }
    out
}

/// Validates a worksheet name against Excel's rules (`1..=31` UTF-16 code units, no `: \ / ? * [ ]`,
/// no control characters `\0..=\x1f` / `\x7f..=\x9f`, and cannot begin or end with `'`).
pub fn validate_sheet_name(name: &str) -> Result<(), WorkbookError> {
    if name.is_empty() {
        return Err(WorkbookError::EmptySheetName);
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Err(WorkbookError::LeadingOrTrailingApostrophe);
    }
    for ch in name.chars() {
        if ch.is_control() || matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']') {
            return Err(WorkbookError::InvalidSheetNameChar(ch));
        }
    }
    let utf16_len = name.encode_utf16().count();
    if utf16_len > MAX_SHEET_NAME_CHARS {
        return Err(WorkbookError::SheetNameTooLong {
            char_count: utf16_len,
        });
    }
    Ok(())
}

/// Top-level headless spreadsheet workbook model.
#[derive(Clone, PartialEq, Debug)]
pub struct Workbook {
    pub sheets: Vec<SheetStore>,
    pub active_sheet: SheetId,
    pub strings: StringInterner,
    pub styles: StyleTable,
    pub defined_names: DefinedNames,
    /// `false` by default (1900 date system standard on Excel Windows; `true` for 1904 Mac system).
    pub date_system_1904: bool,
    pub media: MediaStore,
    pub unknown_parts: UnknownPartsStore,
    next_sheet_id: u16,
}

impl Default for Workbook {
    fn default() -> Self {
        Self::new()
    }
}

impl Workbook {
    /// Creates a new workbook containing a single default worksheet `"Sheet1"` (`SheetId(0)`).
    pub fn new() -> Self {
        let first_id = SheetId(0);
        let sheet = SheetStore::new(first_id, "Sheet1");
        Self {
            sheets: vec![sheet],
            active_sheet: first_id,
            strings: StringInterner::new(),
            styles: StyleTable::new(),
            defined_names: DefinedNames::default(),
            date_system_1904: false,
            media: MediaStore::new(),
            unknown_parts: UnknownPartsStore::default(),
            next_sheet_id: 1,
        }
    }

    /// Creates an empty workbook shell with `0` sheets (useful for `.xlsx`/`.csv`/`.xls` importers
    /// before populating parsed worksheets).
    pub fn empty() -> Self {
        Self {
            sheets: Vec::new(),
            active_sheet: SheetId(0),
            strings: StringInterner::new(),
            styles: StyleTable::new(),
            defined_names: DefinedNames::default(),
            date_system_1904: false,
            media: MediaStore::new(),
            unknown_parts: UnknownPartsStore::default(),
            next_sheet_id: 0,
        }
    }

    fn alloc_sheet_id(&mut self) -> Result<SheetId, WorkbookError> {
        if self.sheets.len() > u16::MAX as usize {
            return Err(WorkbookError::SheetLimitExceeded);
        }
        let start = self.next_sheet_id;
        for offset in 0..=u16::MAX {
            let raw = start.wrapping_add(offset);
            let candidate = SheetId(raw);
            if !self.sheets.iter().any(|s| s.id == candidate) {
                self.next_sheet_id = raw.wrapping_add(1);
                return Ok(candidate);
            }
        }
        Err(WorkbookError::SheetLimitExceeded)
    }

    /// Adds a new worksheet with a validated, case-insensitively unique name.
    pub fn add_sheet(&mut self, name: impl Into<String>) -> Result<SheetId, WorkbookError> {
        let name = name.into();
        validate_sheet_name(&name)?;
        if self.sheet_by_name(&name).is_some() {
            return Err(WorkbookError::DuplicateSheetName(name));
        }
        let id = self.alloc_sheet_id()?;
        let was_empty = self.sheets.is_empty();
        self.sheets.push(SheetStore::new(id, name));
        if was_empty {
            self.active_sheet = id;
        }
        Ok(id)
    }

    /// Appends a pre-built [`SheetStore`] after verifying both [`SheetId`] and name uniqueness.
    pub fn push_sheet(&mut self, sheet: SheetStore) -> Result<SheetId, WorkbookError> {
        validate_sheet_name(&sheet.name)?;
        if self.sheet(sheet.id).is_some() {
            return Err(WorkbookError::DuplicateSheetId(sheet.id));
        }
        if self.sheet_by_name(&sheet.name).is_some() {
            return Err(WorkbookError::DuplicateSheetName(sheet.name));
        }
        let id = sheet.id;
        if id.0 >= self.next_sheet_id {
            self.next_sheet_id = id.0.wrapping_add(1);
        }
        let was_empty = self.sheets.is_empty();
        self.sheets.push(sheet);
        if was_empty {
            self.active_sheet = id;
        }
        Ok(id)
    }

    /// Renames `id` after validating Excel name constraints and checking case-insensitive uniqueness.
    pub fn rename_sheet(
        &mut self,
        id: SheetId,
        new_name: impl Into<String>,
    ) -> Result<(), WorkbookError> {
        let new_name = new_name.into();
        validate_sheet_name(&new_name)?;
        if let Some(existing) = self.sheet_by_name(&new_name) {
            if existing.id != id {
                return Err(WorkbookError::DuplicateSheetName(new_name));
            }
        }
        let sheet = self
            .sheet_mut(id)
            .ok_or(WorkbookError::SheetNotFound(id))?;
        sheet.name = new_name;
        Ok(())
    }

    /// Removes a worksheet by [`SheetId`], preventing deletion of the last visible sheet.
    pub fn remove_sheet(&mut self, id: SheetId) -> Result<SheetStore, WorkbookError> {
        let Some(pos) = self.sheets.iter().position(|s| s.id == id) else {
            return Err(WorkbookError::SheetNotFound(id));
        };
        let remaining_visible = self
            .sheets
            .iter()
            .filter(|s| s.id != id && s.visible == crate::sheet::SheetVisibility::Visible)
            .count();
        if remaining_visible == 0 {
            return Err(WorkbookError::CannotRemoveLastVisibleSheet);
        }
        let removed = self.sheets.remove(pos);
        if self.active_sheet == id {
            if let Some(next_visible) = self
                .sheets
                .iter()
                .find(|s| s.visible == crate::sheet::SheetVisibility::Visible)
            {
                self.active_sheet = next_visible.id;
            } else if let Some(first) = self.sheets.first() {
                self.active_sheet = first.id;
            }
        }
        Ok(removed)
    }

    /// Looks up a worksheet by [`SheetId`].
    #[inline]
    pub fn sheet(&self, id: SheetId) -> Option<&SheetStore> {
        self.sheets.iter().find(|s| s.id == id)
    }

    /// Mutably looks up a worksheet by [`SheetId`].
    #[inline]
    pub fn sheet_mut(&mut self, id: SheetId) -> Option<&mut SheetStore> {
        self.sheets.iter_mut().find(|s| s.id == id)
    }

    /// `raw_name` from a file as a name this workbook can use: valid, and not taken by another sheet.
    #[must_use]
    pub fn unique_sheet_name(&self, raw_name: &str) -> String {
        if validate_sheet_name(raw_name).is_ok() && self.sheet_by_name(raw_name).is_none() {
            return raw_name.to_string();
        }

        let mut cleaned: String = raw_name
            .chars()
            .map(|ch| {
                if ch.is_control() || matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']') {
                    '_'
                } else {
                    ch
                }
            })
            .collect();
        cleaned = cleaned.trim_matches('\'').to_string();
        if cleaned.is_empty() {
            cleaned = "Sheet".to_string();
        }
        // Truncate to at most 31 UTF-16 code units.
        cleaned = truncate_utf16(&cleaned, MAX_SHEET_NAME_CHARS);
        cleaned = cleaned.trim_matches('\'').to_string();
        if cleaned.is_empty() {
            cleaned = "Sheet".to_string();
        }

        if validate_sheet_name(&cleaned).is_ok() && self.sheet_by_name(&cleaned).is_none() {
            return cleaned;
        }

        for suffix_num in 2..=65535u32 {
            let suffix = format!("_{suffix_num}");
            let max_base = MAX_SHEET_NAME_CHARS.saturating_sub(suffix.len());
            let base = truncate_utf16(&cleaned, max_base);
            let candidate = format!("{}{suffix}", base.trim_matches('\''));
            if validate_sheet_name(&candidate).is_ok() && self.sheet_by_name(&candidate).is_none() {
                return candidate;
            }
        }
        format!("Sheet{}", self.sheets.len() + 1)
    }

    /// Finds a worksheet by name using Unicode case-insensitive comparison (`'Kho hàng'` == `'KHO HÀNG'`).
    pub fn sheet_by_name(&self, name: &str) -> Option<&SheetStore> {
        let target = crate::ids::unquote_sheet_name(name);
        let probe = target.as_deref().unwrap_or(name);
        self.sheets
            .iter()
            .find(|s| excel_names_eq_ignore_case(&s.name, probe))
    }

    /// Finds a worksheet's [`SheetId`] by name (case-insensitive, accepts quoted `'Kho hàng'` or unquoted `Kho hàng`).
    #[inline]
    pub fn sheet_id_by_name(&self, name: &str) -> Option<SheetId> {
        self.sheet_by_name(name).map(|s| s.id)
    }

    /// Resolves a defined name, checking worksheet-local scope first (when `sheet_scope` is given)
    /// and falling back to global workbook scope, case-insensitively.
    pub fn defined_name(&self, name: &str, sheet_scope: Option<SheetId>) -> Option<&DefinedName> {
        let names = &self.defined_names;
        let local = sheet_scope.and_then(|sid| names.position(name, Some(sid)));
        local.or_else(|| names.position(name, None)).map(|i| &names[i])
    }

    /// Inserts or updates a [`DefinedName`] matching `(name, scope)` case-insensitively.
    pub fn set_defined_name(&mut self, def: DefinedName) {
        self.defined_names.set(def);
    }
}

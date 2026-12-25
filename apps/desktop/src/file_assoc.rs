//! Windows 10/11 Per-User (`HKCU`, zero Admin privileges required) file association installer and
//! uninstaller for `.csv`, `.xls`, and `.xlsx` (`docs/IO_AND_DESKTOP_DECISION.md` §2.4).
//!
//! Architecture:
//! - Writes strictly under `HKEY_CURRENT_USER\Software\...` so standard non-elevated corporate
//!   workstation accounts can register `Open with -> RSpreadsheet` and select RSpreadsheet in
//!   *Windows Settings -> Apps -> Default apps* without UAC prompts or breaking existing Excel
//!   defaults unless chosen by the user.
//! - Uses a pluggable [`RegistryBackend`] trait so unit and integration tests verify every ProgID,
//!   `OpenWithProgids`, `Capabilities\FileAssociations`, `RegisteredApplications`, command quoting,
//!   and clean unregistration in memory without polluting the host machine's real Windows Registry (`D3`).

use std::collections::BTreeMap;
use std::fmt;
use std::path::Path;

/// Canonical application key registered under `HKCU\Software\RegisteredApplications`.
pub const REGISTERED_APP_NAME: &str = "RSpreadsheet";

/// Relative `HKCU` path to the application `Capabilities` key.
pub const CAPABILITIES_SUBKEY: &str = r"Software\RSpreadsheet\Capabilities";

/// Relative `HKCU` path to `Capabilities\FileAssociations`.
pub const FILE_ASSOC_CAPABILITIES_SUBKEY: &str =
    r"Software\RSpreadsheet\Capabilities\FileAssociations";

/// Relative `HKCU` path to `RegisteredApplications`.
pub const REGISTERED_APPLICATIONS_SUBKEY: &str = r"Software\RegisteredApplications";

/// Supported spreadsheet file extensions & ProgID descriptors registered by RSpreadsheet.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct FileTypeSpec {
    pub extension: &'static str,
    pub prog_id: &'static str,
    pub friendly_name: &'static str,
    pub icon_index: i32,
}

/// The three spreadsheet formats registered per `docs/IO_AND_DESKTOP_DECISION.md` §2.4.
pub const SUPPORTED_FILE_TYPES: [FileTypeSpec; 3] = [
    FileTypeSpec {
        extension: ".csv",
        prog_id: "RSpreadsheet.CSV",
        friendly_name: "RSpreadsheet CSV UTF-8 Worksheet (.csv)",
        icon_index: 0,
    },
    FileTypeSpec {
        extension: ".xls",
        prog_id: "RSpreadsheet.XLS",
        friendly_name: "RSpreadsheet Legacy Excel 97-2003 Workbook (.xls)",
        icon_index: 0,
    },
    FileTypeSpec {
        extension: ".xlsx",
        prog_id: "RSpreadsheet.XLSX",
        friendly_name: "RSpreadsheet Excel OpenXML Workbook (.xlsx)",
        icon_index: 0,
    },
];

/// Actionable error returned by file association operations.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum FileAssocError {
    InvalidExePath(String),
    UnsupportedPlatform,
    Registry { operation: &'static str, subkey: String, detail: String },
}

impl fmt::Display for FileAssocError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidExePath(msg) => {
                write!(f, "Đường dẫn tệp thực thi không hợp lệ để đăng ký định dạng: {msg}")
            }
            Self::UnsupportedPlatform => f.write_str(
                "Đăng ký định dạng HKCU Windows chỉ áp dụng trên hệ điều hành Windows.",
            ),
            Self::Registry {
                operation,
                subkey,
                detail,
            } => write!(
                f,
                "Không thực hiện được thao tác Registry ({operation}) tại HKCU\\{subkey}: {detail}",
            ),
        }
    }
}

impl std::error::Error for FileAssocError {}

/// Abstraction over `HKEY_CURRENT_USER` registry mutations and shell change notification.
pub trait RegistryBackend {
    /// Creates `HKCU\<subkey>` (if missing) and sets a `REG_SZ` string value (`value_name = None` sets `(Default)`).
    fn set_string_value(
        &mut self,
        subkey: &str,
        value_name: Option<&str>,
        data: &str,
    ) -> Result<(), FileAssocError>;

    /// Recursively deletes `HKCU\<subkey>` if it exists (idempotent when already absent).
    fn delete_tree(&mut self, subkey: &str) -> Result<(), FileAssocError>;

    /// Deletes a single named value under `HKCU\<subkey>` if present (idempotent when absent).
    fn delete_value(&mut self, subkey: &str, value_name: &str) -> Result<(), FileAssocError>;

    /// Broadcasts `SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, ...)` so Windows Explorer refreshes icons immediately.
    fn notify_shell_assoc_changed(&mut self);
}

/// Formats the `shell\open\command` value `"<exe_path>" "%1"` safely for paths containing spaces
/// or Vietnamese Unicode characters (`TD6`).
pub fn format_open_command(exe_path: &Path) -> Result<String, FileAssocError> {
    let raw = exe_path.to_string_lossy();
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err(FileAssocError::InvalidExePath(
            "đường dẫn rỗng".to_string(),
        ));
    }
    if trimmed.contains('"') || trimmed.contains('\0') {
        return Err(FileAssocError::InvalidExePath(
            "đường dẫn chứa ký tự ngoặc kép hoặc NUL không hợp lệ".to_string(),
        ));
    }
    Ok(format!("\"{trimmed}\" \"%1\""))
}

/// Formats the `DefaultIcon` value `"<exe_path>",<icon_index>`.
pub fn format_default_icon(exe_path: &Path, icon_index: i32) -> Result<String, FileAssocError> {
    let raw = exe_path.to_string_lossy();
    let trimmed = raw.trim();
    if trimmed.is_empty() || trimmed.contains('"') || trimmed.contains('\0') {
        return Err(FileAssocError::InvalidExePath(
            "đường dẫn biểu tượng không hợp lệ".to_string(),
        ));
    }
    Ok(format!("\"{trimmed}\",{icon_index}"))
}

/// Registers `.csv`, `.xls`, and `.xlsx` ProgIDs, `OpenWithProgids`, `Capabilities`, and
/// `RegisteredApplications` into `backend` and triggers shell icon refresh.
pub fn register_file_associations_with_backend<B: RegistryBackend>(
    backend: &mut B,
    exe_path: &Path,
) -> Result<(), FileAssocError> {
    let open_cmd = format_open_command(exe_path)?;

    // 1. Register each ProgID under `HKCU\Software\Classes\<ProgID>` and add to `<ext>\OpenWithProgids`
    //    (does NOT overwrite `<ext>\(Default)` or `UserChoice`, respecting user's existing Excel default).
    for spec in &SUPPORTED_FILE_TYPES {
        let icon_val = format_default_icon(exe_path, spec.icon_index)?;
        let prog_root = format!(r"Software\Classes\{}", spec.prog_id);
        let icon_key = format!(r"{prog_root}\DefaultIcon");
        let shell_open_key = format!(r"{prog_root}\shell\open");
        let cmd_key = format!(r"{shell_open_key}\command");

        backend.set_string_value(&prog_root, None, spec.friendly_name)?;
        backend.set_string_value(&prog_root, Some("FriendlyTypeName"), spec.friendly_name)?;
        backend.set_string_value(&icon_key, None, &icon_val)?;
        backend.set_string_value(&shell_open_key, Some("FriendlyAppName"), "RSpreadsheet")?;
        backend.set_string_value(&cmd_key, None, &open_cmd)?;

        let open_with_key = format!(r"Software\Classes\{}\OpenWithProgids", spec.extension);
        backend.set_string_value(&open_with_key, Some(spec.prog_id), "")?;
    }

    // 2. Register Windows 10/11 Default Apps Capabilities & RegisteredApplications
    backend.set_string_value(
        CAPABILITIES_SUBKEY,
        Some("ApplicationName"),
        "RSpreadsheet",
    )?;
    backend.set_string_value(
        CAPABILITIES_SUBKEY,
        Some("ApplicationDescription"),
        "RSpreadsheet — Ứng dụng bảng tính độc lập siêu nhẹ cho .xlsx, .xls và .csv",
    )?;

    for spec in &SUPPORTED_FILE_TYPES {
        backend.set_string_value(
            FILE_ASSOC_CAPABILITIES_SUBKEY,
            Some(spec.extension),
            spec.prog_id,
        )?;
    }

    backend.set_string_value(
        REGISTERED_APPLICATIONS_SUBKEY,
        Some(REGISTERED_APP_NAME),
        CAPABILITIES_SUBKEY,
    )?;

    backend.notify_shell_assoc_changed();
    Ok(())
}

/// Cleanly removes all RSpreadsheet ProgIDs, `OpenWithProgids` entries, `Capabilities`, and
/// `RegisteredApplications` without touching any third-party (e.g. Microsoft Excel) keys (`D3`).
pub fn unregister_file_associations_with_backend<B: RegistryBackend>(
    backend: &mut B,
) -> Result<(), FileAssocError> {
    for spec in &SUPPORTED_FILE_TYPES {
        let open_with_key = format!(r"Software\Classes\{}\OpenWithProgids", spec.extension);
        backend.delete_value(&open_with_key, spec.prog_id)?;

        let prog_root = format!(r"Software\Classes\{}", spec.prog_id);
        backend.delete_tree(&prog_root)?;
    }

    backend.delete_value(REGISTERED_APPLICATIONS_SUBKEY, REGISTERED_APP_NAME)?;
    backend.delete_tree(r"Software\RSpreadsheet")?;

    backend.notify_shell_assoc_changed();
    Ok(())
}

/// Registers `.csv` / `.xls` / `.xlsx` for the current user on Windows (`HKCU`, 0 Admin).
pub fn register_current_user_file_associations(exe_path: &Path) -> Result<(), FileAssocError> {
    #[cfg(windows)]
    {
        let mut backend = Win32HkcuBackend;
        register_file_associations_with_backend(&mut backend, exe_path)
    }
    #[cfg(not(windows))]
    {
        let _ = exe_path;
        Err(FileAssocError::UnsupportedPlatform)
    }
}

/// Unregisters `.csv` / `.xls` / `.xlsx` for the current user on Windows (`HKCU`, 0 Admin).
pub fn unregister_current_user_file_associations() -> Result<(), FileAssocError> {
    #[cfg(windows)]
    {
        let mut backend = Win32HkcuBackend;
        unregister_file_associations_with_backend(&mut backend)
    }
    #[cfg(not(windows))]
    {
        Err(FileAssocError::UnsupportedPlatform)
    }
}

/// Deterministic in-memory `HKCU` simulator for isolated unit & integration tests (zero impact on host OS registry).
#[derive(Clone, Default, Debug)]
pub struct InMemoryRegistryBackend {
    keys: BTreeMap<String, BTreeMap<String, String>>,
    pub shell_notify_count: usize,
}

impl InMemoryRegistryBackend {
    pub fn new() -> Self {
        Self::default()
    }

    fn normalize_key(subkey: &str) -> String {
        subkey.trim_matches('\\').replace('/', "\\")
    }

    /// Reads a value (`value_name = None` reads `(Default)` stored under `""`).
    pub fn get_value(&self, subkey: &str, value_name: Option<&str>) -> Option<&str> {
        let k = Self::normalize_key(subkey);
        let vn = value_name.unwrap_or("");
        self.keys.get(&k)?.get(vn).map(String::as_str)
    }

    /// Returns `true` if `HKCU\<subkey>` still exists in the simulated hive.
    pub fn has_key(&self, subkey: &str) -> bool {
        let k = Self::normalize_key(subkey);
        self.keys.contains_key(&k)
    }

    /// Returns all currently stored subkey paths in sorted order.
    pub fn all_subkeys(&self) -> Vec<String> {
        self.keys.keys().cloned().collect()
    }
}

impl RegistryBackend for InMemoryRegistryBackend {
    fn set_string_value(
        &mut self,
        subkey: &str,
        value_name: Option<&str>,
        data: &str,
    ) -> Result<(), FileAssocError> {
        let k = Self::normalize_key(subkey);
        let vn = value_name.unwrap_or("").to_string();
        self.keys.entry(k).or_default().insert(vn, data.to_string());
        Ok(())
    }

    fn delete_tree(&mut self, subkey: &str) -> Result<(), FileAssocError> {
        let root = Self::normalize_key(subkey);
        let prefix = format!(r"{root}\");
        let to_remove: Vec<String> = self
            .keys
            .keys()
            .filter(|k| **k == root || k.starts_with(&prefix))
            .cloned()
            .collect();
        for k in to_remove {
            self.keys.remove(&k);
        }
        Ok(())
    }

    fn delete_value(&mut self, subkey: &str, value_name: &str) -> Result<(), FileAssocError> {
        let k = Self::normalize_key(subkey);
        if let Some(map) = self.keys.get_mut(&k) {
            map.remove(value_name);
        }
        Ok(())
    }

    fn notify_shell_assoc_changed(&mut self) {
        self.shell_notify_count = self.shell_notify_count.saturating_add(1);
    }
}

/// Real Windows `HKEY_CURRENT_USER` backend using Win32 Registry & Shell APIs.
#[cfg(windows)]
pub struct Win32HkcuBackend;

#[cfg(windows)]
impl Win32HkcuBackend {
    fn wide_nul(s: &str) -> Vec<u16> {
        s.encode_utf16().chain(std::iter::once(0)).collect()
    }
}

#[cfg(windows)]
struct RegKeyGuard(windows::Win32::System::Registry::HKEY);

#[cfg(windows)]
impl Drop for RegKeyGuard {
    fn drop(&mut self) {
        if !self.0.is_invalid() && !self.0.0.is_null() {
            // SAFETY: `self.0` is an opened Win32 `HKEY` owned by this guard.
            unsafe {
                let _ = windows::Win32::System::Registry::RegCloseKey(self.0);
            }
        }
    }
}

#[cfg(windows)]
impl RegistryBackend for Win32HkcuBackend {
    fn set_string_value(
        &mut self,
        subkey: &str,
        value_name: Option<&str>,
        data: &str,
    ) -> Result<(), FileAssocError> {
        use windows::Win32::Foundation::ERROR_SUCCESS;
        use windows::Win32::System::Registry::{
            HKEY, HKEY_CURRENT_USER, KEY_SET_VALUE, REG_OPTION_NON_VOLATILE, REG_SZ,
            RegCreateKeyExW, RegSetValueExW,
        };
        use windows::core::PCWSTR;

        let wide_subkey = Self::wide_nul(subkey);
        let mut hkey = HKEY::default();

        // SAFETY: `wide_subkey` is NUL-terminated UTF-16; `hkey` is closed by `RegKeyGuard`.
        let status = unsafe {
            RegCreateKeyExW(
                HKEY_CURRENT_USER,
                PCWSTR::from_raw(wide_subkey.as_ptr()),
                Some(0),
                PCWSTR::null(),
                REG_OPTION_NON_VOLATILE,
                KEY_SET_VALUE,
                None,
                &mut hkey,
                None,
            )
        };
        if status != ERROR_SUCCESS {
            return Err(FileAssocError::Registry {
                operation: "RegCreateKeyExW",
                subkey: subkey.to_string(),
                detail: format!("Win32 status {:?}", status),
            });
        }
        let _guard = RegKeyGuard(hkey);

        let wide_name = value_name.map(Self::wide_nul);
        let name_pcwstr = match &wide_name {
            Some(buf) => PCWSTR::from_raw(buf.as_ptr()),
            None => PCWSTR::null(),
        };

        let wide_data = Self::wide_nul(data);
        let data_bytes: &[u8] =
            // SAFETY: `wide_data` is a valid contiguous `u16` slice converted to read-only `u8` bytes.
            unsafe { std::slice::from_raw_parts(wide_data.as_ptr() as *const u8, wide_data.len() * 2) };

        // SAFETY: `hkey` is valid, `name_pcwstr` and `data_bytes` outlive the call.
        let set_status =
            unsafe { RegSetValueExW(hkey, name_pcwstr, Some(0), REG_SZ, Some(data_bytes)) };
        if set_status != ERROR_SUCCESS {
            return Err(FileAssocError::Registry {
                operation: "RegSetValueExW",
                subkey: subkey.to_string(),
                detail: format!("Win32 status {:?}", set_status),
            });
        }

        Ok(())
    }

    fn delete_tree(&mut self, subkey: &str) -> Result<(), FileAssocError> {
        use windows::Win32::Foundation::{ERROR_FILE_NOT_FOUND, ERROR_PATH_NOT_FOUND, ERROR_SUCCESS};
        use windows::Win32::System::Registry::{HKEY_CURRENT_USER, RegDeleteTreeW};
        use windows::core::PCWSTR;

        let wide_subkey = Self::wide_nul(subkey);
        // SAFETY: `wide_subkey` is NUL-terminated UTF-16.
        let status = unsafe {
            RegDeleteTreeW(
                HKEY_CURRENT_USER,
                PCWSTR::from_raw(wide_subkey.as_ptr()),
            )
        };
        if status == ERROR_SUCCESS
            || status == ERROR_FILE_NOT_FOUND
            || status == ERROR_PATH_NOT_FOUND
        {
            Ok(())
        } else {
            Err(FileAssocError::Registry {
                operation: "RegDeleteTreeW",
                subkey: subkey.to_string(),
                detail: format!("Win32 status {:?}", status),
            })
        }
    }

    fn delete_value(&mut self, subkey: &str, value_name: &str) -> Result<(), FileAssocError> {
        use windows::Win32::Foundation::{ERROR_FILE_NOT_FOUND, ERROR_PATH_NOT_FOUND, ERROR_SUCCESS};
        use windows::Win32::System::Registry::{
            HKEY, HKEY_CURRENT_USER, KEY_SET_VALUE, RegDeleteValueW, RegOpenKeyExW,
        };
        use windows::core::PCWSTR;

        let wide_subkey = Self::wide_nul(subkey);
        let mut hkey = HKEY::default();
        // SAFETY: `wide_subkey` is NUL-terminated UTF-16.
        let open_status = unsafe {
            RegOpenKeyExW(
                HKEY_CURRENT_USER,
                PCWSTR::from_raw(wide_subkey.as_ptr()),
                Some(0),
                KEY_SET_VALUE,
                &mut hkey,
            )
        };
        if open_status == ERROR_FILE_NOT_FOUND || open_status == ERROR_PATH_NOT_FOUND {
            return Ok(());
        }
        if open_status != ERROR_SUCCESS {
            return Err(FileAssocError::Registry {
                operation: "RegOpenKeyExW",
                subkey: subkey.to_string(),
                detail: format!("Win32 status {:?}", open_status),
            });
        }
        let _guard = RegKeyGuard(hkey);

        let wide_val = Self::wide_nul(value_name);
        // SAFETY: `hkey` is valid and `wide_val` is NUL-terminated UTF-16.
        let del_status =
            unsafe { RegDeleteValueW(hkey, PCWSTR::from_raw(wide_val.as_ptr())) };
        if del_status == ERROR_SUCCESS || del_status == ERROR_FILE_NOT_FOUND {
            Ok(())
        } else {
            Err(FileAssocError::Registry {
                operation: "RegDeleteValueW",
                subkey: subkey.to_string(),
                detail: format!("Win32 status {:?}", del_status),
            })
        }
    }

    fn notify_shell_assoc_changed(&mut self) {
        use windows::Win32::UI::Shell::{SHCNE_ASSOCCHANGED, SHCNF_IDLIST, SHChangeNotify};
        // SAFETY: `SHCNE_ASSOCCHANGED` with `SHCNF_IDLIST` requires null item pointers per Win32 docs.
        unsafe {
            SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, None, None);
        }
    }
}

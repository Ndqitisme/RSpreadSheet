//! Unified error definitions for `rspreadsheet-server`.

use std::fmt;
use std::io;

use rspreadsheet_collab::{CollabError, RswsProtocolError};
use rspreadsheet_xlsx::{IoError, OpcError};

/// Actionable server-level error covering configuration, authentication, WAL/atomic storage,
/// CRDT synchronization, and network transport.
#[derive(Debug)]
pub enum ServerError {
    /// Invalid server or CLI configuration parameter.
    InvalidConfig(String),
    /// Invalid room identifier (must match `[a-zA-Z0-9_-]{1,64}` and not be a reserved device name).
    InvalidRoomId(String),
    /// Requested room does not exist and automatic room creation is disabled.
    RoomNotFound(String),
    /// Room or peer capacity ceiling reached.
    CapacityExceeded(String),
    /// Cryptographic random number generator or HMAC operation failed.
    Crypto(String),
    /// Underlying filesystem or network socket I/O failure.
    Io(io::Error),
    /// WAL (`.rswal`) or atomic `.xlsx` storage validation/limit failure.
    Storage(StorageError),
    /// OpenXML `.xlsx` read/write error.
    Xlsx(IoError),
    /// CRDT operation log or state vector error.
    Collab(CollabError),
    /// Binary `RSWS v1` framing error.
    Protocol(RswsProtocolError),
}

impl fmt::Display for ServerError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidConfig(msg) => write!(f, "invalid server configuration: {msg}"),
            Self::InvalidRoomId(raw) => write!(
                f,
                "invalid room identifier {raw:?}: must match [a-zA-Z0-9_-]{{1,64}}"
            ),
            Self::RoomNotFound(room) => write!(f, "collaboration room {room:?} was not found"),
            Self::CapacityExceeded(msg) => write!(f, "server capacity limit reached: {msg}"),
            Self::Crypto(msg) => write!(f, "cryptographic subsystem error: {msg}"),
            Self::Io(err) => write!(f, "I/O error: {err}"),
            Self::Storage(err) => write!(f, "storage error: {err}"),
            Self::Xlsx(err) => write!(f, "workbook .xlsx error: {err}"),
            Self::Collab(err) => write!(f, "CRDT sync error: {err}"),
            Self::Protocol(err) => write!(f, "RSWS protocol error: {err}"),
        }
    }
}

impl std::error::Error for ServerError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Io(err) => Some(err),
            Self::Storage(err) => Some(err),
            Self::Xlsx(err) => Some(err),
            Self::Collab(err) => Some(err),
            Self::Protocol(err) => Some(err),
            _ => None,
        }
    }
}

impl From<io::Error> for ServerError {
    fn from(err: io::Error) -> Self {
        Self::Io(err)
    }
}

impl From<StorageError> for ServerError {
    fn from(err: StorageError) -> Self {
        match err {
            StorageError::InvalidRoomId(id) => Self::InvalidRoomId(id),
            other => Self::Storage(other),
        }
    }
}

impl From<IoError> for ServerError {
    fn from(err: IoError) -> Self {
        Self::Xlsx(err)
    }
}

impl From<CollabError> for ServerError {
    fn from(err: CollabError) -> Self {
        Self::Collab(err)
    }
}

impl From<RswsProtocolError> for ServerError {
    fn from(err: RswsProtocolError) -> Self {
        Self::Protocol(err)
    }
}

/// Detailed storage error for `.rswal` write-ahead logs and atomic `.xlsx` persistence.
#[derive(Debug)]
pub enum StorageError {
    /// Room identifier failed strict `[a-zA-Z0-9_-]{1,64}` validation.
    InvalidRoomId(String),
    /// Filesystem I/O failure with human-readable operation context.
    Io {
        context: String,
        source: io::Error,
    },
    /// `.rswal` file header magic or header CRC-32 check failed.
    CorruptedWalHeader {
        path: String,
        reason: String,
    },
    /// Configured storage size budget exceeded (record, WAL file, `.xlsx` file, or data directory).
    LimitExceeded {
        resource: &'static str,
        requested_bytes: u64,
        max_bytes: u64,
    },
    /// `.xlsx` serialization error before writing temporary file.
    XlsxSerialize(IoError),
    /// Post-write verification of `<file>.xlsx.tmp` rejected an empty or corrupt OPC ZIP archive (`MC4`).
    VerificationFailed {
        path: String,
        reason: String,
    },
}

impl StorageError {
    pub(crate) fn io(context: impl Into<String>, source: io::Error) -> Self {
        Self::Io {
            context: context.into(),
            source,
        }
    }

    pub(crate) fn opc_verify(path: impl Into<String>, err: OpcError) -> Self {
        Self::VerificationFailed {
            path: path.into(),
            reason: err.to_string(),
        }
    }
}

impl fmt::Display for StorageError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidRoomId(raw) => write!(
                f,
                "invalid room identifier {raw:?}: only [a-zA-Z0-9_-]{{1,64}} is permitted"
            ),
            Self::Io { context, source } => write!(f, "{context}: {source}"),
            Self::CorruptedWalHeader { path, reason } => {
                write!(f, "corrupted WAL header in {path:?}: {reason}")
            }
            Self::LimitExceeded {
                resource,
                requested_bytes,
                max_bytes,
            } => write!(
                f,
                "{resource} size ({requested_bytes} bytes) exceeds configured limit ({max_bytes} bytes)"
            ),
            Self::XlsxSerialize(err) => write!(f, "failed to serialize .xlsx workbook: {err}"),
            Self::VerificationFailed { path, reason } => write!(
                f,
                "atomic save verification rejected temporary file {path:?}: {reason}"
            ),
        }
    }
}

impl std::error::Error for StorageError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Io { source, .. } => Some(source),
            Self::XlsxSerialize(err) => Some(err),
            _ => None,
        }
    }
}

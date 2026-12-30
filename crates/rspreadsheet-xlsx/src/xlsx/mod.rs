//! OpenXML (`.xlsx` / `.xlsm`) reader, writer, formula prefix normalizer, shared-formula translator,
//! stylesheet codec, and `xl/metadata.xml` (`XLDAPR`) merger.

pub mod chart;
mod comments;
pub mod drawing;
pub mod external_links;
pub mod metadata;
mod plain_cells;
pub mod prefix;
pub mod reader;
pub mod rich_data;
pub mod shared_formula;
pub mod styles;
pub mod writer;
pub mod x14_cf;
pub mod xml_util;

pub use drawing::{inflate_media_asset, inflate_media_payload};
pub use external_links::{
    ExternalCachedBook, ExternalCachedSheet, ExternalLinkCache, extract_external_link_count,
    parse_external_link_cache,
};
pub use metadata::{
    CONTENT_TYPE_SHEET_METADATA, OpcRelationship, ParsedMetadataInfo, REL_TYPE_SHEET_METADATA,
    UnsupportedContentReport, XDA_NAMESPACE, XLDAPR_EXT_URI, XLDAPR_METADATA_NAME,
    build_or_merge_xldapr_metadata, parse_metadata_xml, parse_rels_xml, resolve_opc_target,
    write_rels_xml,
};
pub use prefix::{ensure_openxml_formula_prefixes, strip_openxml_formula_prefixes};
pub use reader::{
    XlsxLoadPhase, XlsxMetadata, XlsxStreamLoader, inspect_xlsx_metadata,
    inspect_xlsx_metadata_with_options, read_xlsx_bytes,
};
pub use shared_formula::{translate_shared_formula, transpose_formula};
pub use styles::{
    ColorPalette, DEFAULT_OFFICE_THEME_COLORS, ParsedStylesheet, STANDARD_INDEXED_COLORS,
    apply_openxml_tint, parse_styles_xml, write_styles_xml,
};
pub use writer::{
    clear_unsupported_content, copy_preserved_sheet_protection, extract_unsupported_content,
    extract_xf0_style, write_xlsx_bytes, write_xlsx_bytes_with_xf0,
};

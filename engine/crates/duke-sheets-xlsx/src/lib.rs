//! # duke-sheets-xlsx
//!
//! XLSX (Office Open XML) reader and writer for duke-sheets.

pub mod error;
mod external;
pub mod reader;
pub mod writer;

mod opc;
mod pivots;
mod styles;
mod text;

pub use error::{XlsxError, XlsxResult};
pub use opc::{XlsxDiagnostic, XlsxDiagnosticCode, XlsxDiagnosticSeverity, XlsxPackagePolicy};
pub use reader::{XlsxReadOptions, XlsxReadReport, XlsxReader};
pub use writer::{EncryptionProfile, XlsxWriter};

#[derive(serde::Serialize, serde::Deserialize)]
pub struct RoundtripSnapshot {
    styles: Option<styles::RoundtripStyleData>,
    theme: Option<Vec<u8>>,
    pivots: Option<pivots::PivotRoundtrip>,
}

pub fn export_roundtrip_snapshot(workbook: &duke_sheets_core::Workbook) -> RoundtripSnapshot {
    RoundtripSnapshot {
        styles: styles::roundtrip_style_data_for(workbook),
        theme: styles::roundtrip_theme_data_for(workbook),
        pivots: pivots::roundtrip_for(workbook),
    }
}

pub fn restore_roundtrip_snapshot(
    workbook: &duke_sheets_core::Workbook,
    snapshot: RoundtripSnapshot,
) {
    if let Some(styles) = snapshot.styles {
        styles::register_roundtrip_style_data(workbook, styles);
    }
    if let Some(theme) = snapshot.theme {
        styles::register_roundtrip_theme_data(workbook, theme);
    }
    if let Some(pivots) = snapshot.pivots {
        pivots::register_roundtrip(workbook, pivots);
    }
}

pub mod viewer;

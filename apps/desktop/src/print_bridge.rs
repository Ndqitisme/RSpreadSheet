//! Paper of a PDF export, as the print dialog of the UI sends it.
//!
//! The pages themselves are laid out by the engine in the WebView; WebView2 only needs the paper.

use rspreadsheet_model::{PaperSize, SheetStore};
use serde::{Deserialize, Serialize};

/// Supported physical paper sizes.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
pub enum DesktopPrintPaperSize {
    #[default]
    A4,
    Letter,
    A3,
    Legal,
    Custom,
}

impl DesktopPrintPaperSize {
    #[inline]
    const fn to_model(self) -> PaperSize {
        match self {
            Self::A4 | Self::Custom => PaperSize::A4,
            Self::Letter => PaperSize::Letter,
            Self::A3 => PaperSize::A3,
            Self::Legal => PaperSize::Legal,
        }
    }
}

/// Page orientation.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum DesktopPrintOrientation {
    #[default]
    Portrait,
    Landscape,
}

/// Theme of the window chrome.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum ActiveUiTheme {
    #[default]
    Light,
    Dark,
}

/// Part of the print setup of the UI that WebView2 `PrintToPdf` needs; the other fields are ignored.
#[derive(Clone, PartialEq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", default)]
pub struct DesktopPrintSetup {
    pub paper_size: DesktopPrintPaperSize,
    /// Explicit Portrait `[width_mm, height_mm]` when `paper_size == DesktopPrintPaperSize::Custom`
    /// (e.g. JIS B5 `[182.0, 257.0]`). When omitted and `paper_size == Custom` (or `preserve_sheet_paper_size == true`),
    /// preserves the target worksheet's `page_setup.paper_size` (`PaperSize::CustomMm`).
    pub custom_paper_mm: Option<[f64; 2]>,
    pub preserve_sheet_paper_size: bool,
    pub orientation: DesktopPrintOrientation,
    pub sheet_index: Option<usize>,
}

impl DesktopPrintSetup {
    /// Resolves the model [`PaperSize`], preserving `PaperSize::CustomMm` (e.g. B5 `182×257 mm`)
    /// whenever `paper_size == DesktopPrintPaperSize::Custom` or `preserve_sheet_paper_size == true`.
    #[inline]
    pub fn resolve_model_paper_size(&self, sheet: Option<&SheetStore>) -> PaperSize {
        if self.preserve_sheet_paper_size {
            if let Some(sh) = sheet {
                return sh.page_setup.paper_size;
            }
        }
        match self.paper_size {
            DesktopPrintPaperSize::Custom => {
                if let Some([w, h]) = self.custom_paper_mm {
                    if w.is_finite() && h.is_finite() && w >= 25.0 && h >= 25.0 {
                        return PaperSize::CustomMm {
                            width_mm: (w as f32).clamp(25.0, 2000.0),
                            height_mm: (h as f32).clamp(25.0, 2000.0),
                        };
                    }
                }
                if let Some(sh) = sheet {
                    sh.page_setup.paper_size
                } else {
                    PaperSize::A4
                }
            }
            other => other.to_model(),
        }
    }

    /// Returns Portrait `(width_mm, height_mm)` before orientation rotation.
    #[inline]
    pub fn base_paper_mm(&self) -> (f64, f64) {
        self.base_paper_mm_for_sheet(None)
    }

    /// Returns Portrait `(width_mm, height_mm)` before orientation rotation, falling back to `sheet`'s
    /// `PaperSize::CustomMm` when `paper_size == Custom` and `custom_paper_mm` was omitted.
    #[inline]
    pub fn base_paper_mm_for_sheet(&self, sheet: Option<&SheetStore>) -> (f64, f64) {
        let (w, h) = self.resolve_model_paper_size(sheet).dimensions_mm();
        (f64::from(w), f64::from(h))
    }
}

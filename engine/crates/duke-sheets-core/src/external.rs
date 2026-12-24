//! Other workbooks that formulas refer to, with the values they had when last read.

use std::collections::BTreeMap;

use crate::cell::{CellRange, CellValue};

/// A linked workbook. Formulas call the first one `[1]`: `=[1]Sheet1!A1`.
#[derive(Debug, Clone, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ExternalBook {
    /// Where the workbook is: a file name, path or address.
    pub target: String,
    pub sheets: Vec<ExternalSheet>,
    /// Defined names and what they refer to in the linked workbook.
    pub names: Vec<(String, String)>,
    /// The part this was read from and its relationships, to be written back unchanged.
    pub source: Option<(Vec<u8>, Vec<u8>)>,
}

#[derive(Debug, Clone, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ExternalSheet {
    pub name: String,
    /// The cells that formulas use, by row and column.
    pub cells: BTreeMap<(u32, u16), CellValue>,
}

impl ExternalBook {
    pub fn sheet(&self, name: &str) -> Option<&ExternalSheet> {
        self.sheets
            .iter()
            .find(|sheet| sheet.name.to_lowercase() == name.to_lowercase())
    }
}

impl ExternalSheet {
    /// The part of `area` down to the last remembered row and column in it.
    pub fn stored(&self, area: &CellRange) -> CellRange {
        let inside = self.cells.keys().filter(|(row, col)| {
            (area.start.row..=area.end.row).contains(row)
                && (area.start.col..=area.end.col).contains(col)
        });
        let (row, col) = inside.fold((area.start.row, area.start.col), |last, cell| {
            (last.0.max(cell.0), last.1.max(cell.1))
        });
        CellRange::from_indices(area.start.row, area.start.col, row, col)
    }
}

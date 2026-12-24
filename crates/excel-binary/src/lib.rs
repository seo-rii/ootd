//! Workbooks in the binary formats of Excel, as packages of the XML format.
//!
//! The rest of the workspace knows one format, in which it can also save. This crate translates
//! the others into it. What a workbook contains and the translation does not know is reported.

mod formula;
mod records;
mod xls;
mod xlsb;
mod xml;

pub use xls::OldWorkbook;
pub use xlsb::{convert, is_binary_workbook};

/// A workbook in the XML format.
#[derive(Debug)]
pub struct Converted {
    pub package: office_opc::OpcPackage,
    /// What the binary workbook has and this one has not.
    pub left_out: Vec<String>,
}

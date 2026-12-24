//! Signed workbooks, which can be saved without their signatures only.

use office_common::{OmErrorCode, OmValue};

use super::sheet_copies::took_place;
use super::tables::object;
use super::{
    Failure, Probe, cells, changed_parts, edit_cells, failed, first_difference, open, parts,
    reopen, save,
};

/// The parts of a package that name the others.
fn names_parts(uri: &str) -> bool {
    uri == "/[Content_Types].xml" || uri.ends_with(".rels")
}

/// Deletes every signature. All else stays as it is, and the workbook can be edited and saved.
pub(super) fn remove_signatures(bytes: &[u8]) -> Result<Probe, Failure> {
    let mut probe = Probe::default();
    let (mut runtime, workbook) = open(bytes)?;
    if !runtime.workbook_has_digital_signature_artifacts(workbook)? {
        return Ok(probe);
    }
    let refusal = save(&runtime, workbook).err().map(|error| error.code);
    if refusal != Some(OmErrorCode::SignedPackageMutationUnsupported) {
        return Err(failed("a signed workbook was saved with its signatures"));
    }
    let (cells_before, parts_before) = (cells(&runtime, workbook)?, parts(&runtime, workbook)?);
    let signatures = object(runtime.dispatch_get(workbook.0, "Signatures", &[])?)?;
    while runtime.dispatch_get(signatures, "Count", &[])? != OmValue::Number(0.0) {
        let signature = runtime.dispatch_get(signatures, "Item", &[OmValue::Number(1.0)])?;
        let deleted = runtime.dispatch_invoke(object(signature)?, "Delete", &[]);
        if !took_place(deleted, &mut probe)? {
            return Ok(probe);
        }
    }
    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    if reopened.workbook_has_digital_signature_artifacts(reopened_workbook)? {
        return Err(failed("something of the signatures is left"));
    }
    let found = cells(&reopened, reopened_workbook)?;
    if let Some(difference) = first_difference(&cells_before, &found) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    let changed = changed_parts(&parts_before, &parts(&reopened, reopened_workbook)?);
    let other = changed
        .iter()
        .find(|uri| !names_parts(uri) && !uri.to_ascii_lowercase().contains("signature"));
    if let Some(uri) = other {
        return Err(failed(format!("part changed: {uri}")));
    }
    edit_cells(&output)?;
    probe.output = Some(output);
    Ok(probe)
}

//! `Workbook.Signatures`: the digital signatures of a workbook, which can only be deleted.

use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{no_arguments, number, position};
use excel_xlsx::DigitalSignatureInventory;
use office_common::{OmError, OmResult, OmValue, WorkbookHandle};

impl ExcelRuntime {
    /// Takes all digital signatures of a workbook away, valid ones or not, so that it can be saved.
    /// The result names the parts of the package that went, and those with relationships that did.
    ///
    /// A signed workbook cannot be saved without this. Nothing takes signatures away on its own.
    pub fn remove_digital_signatures(
        &mut self,
        workbook: WorkbookHandle,
    ) -> OmResult<DigitalSignatureInventory> {
        let runtime = self.editable_workbook(workbook)?;
        let removed = runtime.loaded.remove_digital_signatures()?;
        if removed.has_artifacts() {
            runtime.mark_semantic_dirty();
        }
        Ok(removed)
    }

    /// `Workbook.Signatures`, or one of its items.
    pub(super) fn workbook_signatures(
        &mut self,
        workbook: WorkbookHandle,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let signature = match args {
            [] => None,
            [index] => {
                let loaded = &self.runtime_workbook(workbook)?.loaded;
                let mut signatures = loaded.digital_signatures()?;
                let index = position(index, "Signatures.Item Index", signatures.len())?;
                Some(signatures.swap_remove(index))
            }
            _ => {
                return Err(OmError::invalid_argument(
                    "Signatures.Item takes one Index argument",
                ));
            }
        };
        let kind = RuntimeObjectKind::Signatures {
            workbook,
            signature,
        };
        Ok(OmValue::Object(self.register_object(kind)))
    }

    /// Reads a member of `SignatureSet` or, with the part of a `signature`, of a `Signature`.
    pub(crate) fn dispatch_get_signatures(
        &mut self,
        workbook: WorkbookHandle,
        signature: Option<&str>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if signature.is_none() && matches!(member, "Item" | "_Default") && !args.is_empty() {
            return self.workbook_signatures(workbook, args);
        }
        let name = match signature {
            Some(_) => "Signature",
            None => "SignatureSet",
        };
        no_arguments(&format!("{name}.{member}"), args)?;
        match (member, signature) {
            ("Application", _) => Ok(OmValue::Object(self.root_application())),
            ("Creator", _) => Ok(number(XL_CREATOR_CODE)),
            ("Parent", None) => {
                let kind = RuntimeObjectKind::Workbook { workbook };
                Ok(OmValue::Object(self.register_object(kind)))
            }
            ("Parent", Some(_)) => self.workbook_signatures(workbook, &[]),
            ("Count", None) => {
                let loaded = &self.runtime_workbook(workbook)?.loaded;
                Ok(number(loaded.digital_signatures()?.len() as u32))
            }
            ("IsValid" | "IsCertificateExpired" | "IsCertificateRevoked", Some(_)) => {
                Err(OmError::unsupported(format!(
                    "Signature.{member} is not implemented, since signatures are not checked"
                )))
            }
            ("Commit", None) => Err(OmError::unsupported(
                "SignatureSet.Commit is not implemented; saving the workbook writes what changed",
            )),
            _ => Err(OmError::unsupported(format!(
                "{name}.{member} is not implemented"
            ))),
        }
    }
    pub(crate) fn dispatch_invoke_signatures(
        &mut self,
        workbook: WorkbookHandle,
        signature: Option<&str>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let (Some(signature), "Delete") = (signature, member) else {
            return self.dispatch_get_signatures(workbook, signature, member, args);
        };
        no_arguments("Signature.Delete", args)?;
        let runtime = self.editable_workbook(workbook)?;
        runtime.loaded.remove_digital_signature(signature)?;
        runtime.mark_semantic_dirty();
        Ok(OmValue::Empty)
    }
}

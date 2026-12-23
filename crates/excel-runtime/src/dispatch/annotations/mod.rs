//! What cells have besides their content: links, as `Hyperlinks`, and notes, as `Comment`.

mod hyperlinks;
mod notes;

use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{Place, argument, no_arguments, number, refused};
use super::validation::rule_areas;
use office_common::{
    OmError, OmErrorCode, OmResult, OmValue, RangeArea, RangeSet, Rect, SheetId, SheetScope,
    WorkbookHandle,
};

/// The members of a range that are about its links and notes.
pub(crate) const RANGE_ANNOTATION_MEMBERS: [&str; 7] = [
    "AddComment",
    "ClearComments",
    "ClearHyperlinks",
    "ClearNotes",
    "Comment",
    "Hyperlinks",
    "NoteText",
];

/// The members of a worksheet that are about its links and notes.
pub(crate) const WORKSHEET_ANNOTATION_MEMBERS: [&str; 2] = ["Comments", "Hyperlinks"];

/// What an object stands for among the links and notes of a worksheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum AnnotationPart {
    /// The links of a range, or of the whole worksheet.
    Hyperlinks(Option<RangeSet>),
    /// A link by what the worksheet knows it by.
    Hyperlink(u32),
    Comments,
    /// A note by what the worksheet knows it by.
    Comment(u32),
}

impl AnnotationPart {
    pub(crate) fn name(&self) -> &'static str {
        match self {
            Self::Hyperlinks(_) => "Hyperlinks",
            Self::Hyperlink(_) => "Hyperlink",
            Self::Comments => "Comments",
            Self::Comment(_) => "Comment",
        }
    }
}

fn not_implemented(label: &str) -> OmError {
    OmError::unsupported(format!("{label} is not implemented"))
}

/// The text of an argument that may be left out. Numbers are not text, as in Excel.
fn optional_text(args: &[OmValue], index: usize, label: &str) -> OmResult<Option<String>> {
    match argument(args, index) {
        None => Ok(None),
        Some(OmValue::Text(text)) => Ok(Some(text.clone())),
        Some(_) => Err(OmError::type_mismatch(format!("{label} must be text"))),
    }
}

fn needed_text(value: &OmValue, label: &str) -> OmResult<String> {
    optional_text(std::slice::from_ref(value), 0, label)?
        .ok_or_else(|| OmError::type_mismatch(format!("{label} must be text")))
}

/// Refuses a text that has more characters than Excel takes.
fn ensure_length(text: &str, longest: usize, label: &str) -> OmResult<()> {
    if excel_model::text_length(text) <= longest {
        return Ok(());
    }
    Err(refused(
        label,
        &format!("has more than {longest} characters"),
    ))
}

impl ExcelRuntime {
    fn annotation(&mut self, place: Place, part: AnnotationPart) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::Annotation {
            workbook: place.workbook,
            sheet_id: place.sheet_id,
            part,
        }))
    }

    fn range_of_rect(&mut self, place: Place, rect: Rect) -> OmResult<OmValue> {
        let area = RangeArea {
            scope: SheetScope::Single(place.sheet_id),
            rect,
        };
        let workbook_id = self.workbook_model(place.workbook)?.id;
        let range = RangeSet::new(workbook_id, vec![area])?;
        let handle = self.register_range_set_handle(place.workbook, range);
        Ok(OmValue::Object(handle.0))
    }

    /// The members of a range that are about its links and notes, methods and properties alike.
    pub(crate) fn range_annotation_member(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Range.{member}");
        let (sheet_id, areas) = rule_areas(range)?;
        self.ensure_grid_worksheet(workbook, sheet_id, &label)?;
        let place = Place { workbook, sheet_id };
        let first = range.areas()[0].rect;
        match member {
            "Hyperlinks" if args.is_empty() => {
                Ok(self.annotation(place, AnnotationPart::Hyperlinks(Some(range.clone()))))
            }
            "Hyperlinks" => self.hyperlink_item(place, Some(range), args),
            "Comment" => {
                no_arguments(&label, args)?;
                let note = self
                    .runtime_workbook(workbook)?
                    .worksheet(sheet_id)?
                    .note_at((first.row_first, first.col_first))
                    .filter(|note| !note.is_threaded)
                    .map(|note| note.key);
                Ok(note.map_or(OmValue::Empty, |key| {
                    self.annotation(place, AnnotationPart::Comment(key))
                }))
            }
            "AddComment" => self.add_comment(place, &areas, args),
            "NoteText" => self.note_text(place, first, args),
            _ => {
                no_arguments(&label, args)?;
                let worksheet = self
                    .editable_workbook(workbook)?
                    .loaded
                    .state
                    .worksheet_data_for_sheet_mut(sheet_id)?;
                let changed = match member {
                    "ClearHyperlinks" => worksheet.clear_hyperlinks(&areas),
                    "ClearNotes" => worksheet.clear_plain_notes(&areas),
                    _ => worksheet.clear_notes(&areas),
                };
                self.finish_edit(workbook, changed)?;
                Ok(OmValue::Empty)
            }
        }
    }

    /// The members of a worksheet that are about its links and notes.
    pub(crate) fn worksheet_annotation_member(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        self.ensure_grid_worksheet(workbook, sheet_id, &format!("Worksheet.{member}"))?;
        let place = Place { workbook, sheet_id };
        match (member, args.is_empty()) {
            ("Hyperlinks", true) => Ok(self.annotation(place, AnnotationPart::Hyperlinks(None))),
            ("Hyperlinks", false) => self.hyperlink_item(place, None, args),
            (_, true) => Ok(self.annotation(place, AnnotationPart::Comments)),
            (_, false) => self.comment_item(place, args),
        }
    }

    pub(crate) fn dispatch_get_annotation(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: &AnnotationPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        if matches!(member, "Item" | "_Default") {
            match part {
                AnnotationPart::Hyperlinks(range) => {
                    return self.hyperlink_item(place, range.as_ref(), args);
                }
                AnnotationPart::Comments => return self.comment_item(place, args),
                _ => {}
            }
        }
        no_arguments(&label, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            _ => {}
        }
        match part {
            AnnotationPart::Hyperlinks(range) => {
                self.get_hyperlinks(place, range.as_ref(), member, &label)
            }
            AnnotationPart::Hyperlink(key) => self.get_hyperlink(place, *key, member, &label),
            AnnotationPart::Comments => self.get_comments(place, member, &label),
            AnnotationPart::Comment(key) => self.get_comment(place, *key, member, &label),
        }
    }

    pub(crate) fn dispatch_set_annotation(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: &AnnotationPart,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        no_arguments(&label, args)?;
        self.editable_workbook(workbook)?;
        match part {
            AnnotationPart::Hyperlink(key) => {
                self.set_hyperlink(place, *key, member, value, &label)
            }
            AnnotationPart::Comment(key) => self.set_comment(place, *key, member, value, &label),
            _ => Err(OmError::unsupported(format!("{label} is not writable"))),
        }
    }

    pub(crate) fn dispatch_invoke_annotation(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: &AnnotationPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        match (part, member) {
            (AnnotationPart::Hyperlinks(_), "Add") => self.add_hyperlink(place, args, &label),
            (AnnotationPart::Hyperlinks(range), "Delete") => {
                no_arguments(&label, args)?;
                self.delete_hyperlinks(place, range.as_ref())?;
                Ok(OmValue::Empty)
            }
            (AnnotationPart::Hyperlink(key), "Delete") => {
                no_arguments(&label, args)?;
                let range = self.hyperlink(place, *key)?.range;
                self.delete_links_and_formats(place, vec![range])?;
                Ok(OmValue::Empty)
            }
            (AnnotationPart::Comment(key), _) => {
                self.invoke_comment(place, *key, member, args, &label)
            }
            _ => self.dispatch_get_annotation(workbook, sheet_id, part, member, args),
        }
    }

    /// The link or the note is not on the worksheet any more.
    fn gone(what: &str) -> OmError {
        OmError::new(
            OmErrorCode::NotFound,
            format!("the {what} is not on the worksheet any more"),
        )
    }
}

//! `Hyperlinks` and `Hyperlink`: the links of cells.

use super::super::super::{ExcelRuntime, RuntimeObjectKind};
use super::super::arguments::{Place, argument, at_most, number, position, refused};
use super::super::validation::rule_areas;
use super::{AnnotationPart, ensure_length, needed_text, not_implemented, optional_text};
use excel_model::{ColorBase, Hyperlink, StyleColor};
use office_common::{CellValue, OmArray, OmError, OmResult, OmValue, RangeRef, RangeSet, Rect};

/// `msoHyperlinkRange`.
const RANGE_LINK: u32 = 0;

/// The most characters of an address and of the text that shows over a link.
const LONGEST_ADDRESS: usize = 2083;
const LONGEST_TIP: usize = 255;

/// The place of the color for links in a theme.
const LINK_COLOR: u32 = 10;

const MAIL: &str = "mailto:";
const SUBJECT: &str = "subject=";

/// The address and the place in it that a text with both states.
fn split_address(address: String, sub_address: Option<String>) -> (String, String) {
    match (sub_address, address.split_once('#')) {
        (Some(place), _) => (address, place),
        (None, Some((file, place))) => (file.to_string(), place.to_string()),
        (None, None) => (address, String::new()),
    }
}

/// The subject of a message that an address begins.
fn subject_of(address: &str) -> String {
    let query = address.split_once('?').map_or("", |(_, query)| query);
    query
        .split('&')
        .find_map(|part| {
            part.get(..SUBJECT.len())
                .filter(|name| name.eq_ignore_ascii_case(SUBJECT))
                .map(|_| part[SUBJECT.len()..].replace("%20", " "))
        })
        .unwrap_or_default()
}

/// The address with another subject, and with what else it says about the message.
fn with_subject(address: &str, subject: &str) -> String {
    let (mailbox, query) = address.split_once('?').unwrap_or((address, ""));
    let is_other = |part: &&str| {
        !part.is_empty()
            && !part
                .get(..SUBJECT.len())
                .is_some_and(|name| name.eq_ignore_ascii_case(SUBJECT))
    };
    let mut parts = Vec::new();
    if !subject.is_empty() {
        let mut text = String::from(SUBJECT);
        for ch in subject.chars() {
            match ch {
                ' ' => text.push_str("%20"),
                '%' | '&' | '#' | '?' => text.push_str(&format!("%{:02X}", u32::from(ch))),
                _ => text.push(ch),
            }
        }
        parts.push(text);
    }
    parts.extend(query.split('&').filter(is_other).map(str::to_string));
    if parts.is_empty() {
        mailbox.to_string()
    } else {
        format!("{mailbox}?{}", parts.join("&"))
    }
}

fn is_mail(address: &str) -> bool {
    address
        .get(..MAIL.len())
        .is_some_and(|start| start.eq_ignore_ascii_case(MAIL))
}

impl ExcelRuntime {
    pub(super) fn hyperlink(&self, place: Place, key: u32) -> OmResult<&Hyperlink> {
        self.runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?
            .hyperlink(key)
            .ok_or_else(|| Self::gone("hyperlink"))
    }

    /// The links of a range, or of the whole worksheet, in their order.
    fn hyperlink_keys(&self, place: Place, range: Option<&RangeSet>) -> OmResult<Vec<u32>> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        Ok(match range {
            Some(range) => worksheet
                .hyperlinks_of(&rule_areas(range)?.1)
                .into_iter()
                .map(|link| link.key)
                .collect(),
            None => worksheet.hyperlinks().iter().map(|link| link.key).collect(),
        })
    }

    pub(super) fn hyperlink_item(
        &mut self,
        place: Place,
        range: Option<&RangeSet>,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "Hyperlinks.Item takes one Index argument",
            ));
        };
        let keys = self.hyperlink_keys(place, range)?;
        let index = position(index, "Hyperlinks.Item Index", keys.len())?;
        Ok(self.annotation(place, AnnotationPart::Hyperlink(keys[index])))
    }

    pub(super) fn get_hyperlinks(
        &mut self,
        place: Place,
        range: Option<&RangeSet>,
        member: &str,
        label: &str,
    ) -> OmResult<OmValue> {
        match (member, range) {
            ("Count", _) => Ok(number(self.hyperlink_keys(place, range)?.len() as u32)),
            ("Parent", Some(range)) => Ok(OmValue::Object(
                self.register_range_set_handle(place.workbook, range.clone())
                    .0,
            )),
            ("Parent", None) => Ok(OmValue::Object(
                self.register_worksheet_handle(place.workbook, place.sheet_id)
                    .0,
            )),
            _ => Err(not_implemented(label)),
        }
    }

    pub(super) fn get_hyperlink(
        &mut self,
        place: Place,
        key: u32,
        member: &str,
        label: &str,
    ) -> OmResult<OmValue> {
        let link = self.hyperlink(place, key)?;
        let range = link.range;
        Ok(OmValue::Text(match member {
            "Address" => link.address.clone(),
            "SubAddress" => link.sub_address.clone(),
            "ScreenTip" => link.screen_tip.clone(),
            "EmailSubject" if is_mail(&link.address) => subject_of(&link.address),
            "EmailSubject" => String::new(),
            "TextToDisplay" => {
                let cell = Rect::single_cell(range.row_first, range.col_first);
                return self.shared_cell_text(place.workbook, [(place.sheet_id, cell)]);
            }
            "Type" => return Ok(number(RANGE_LINK)),
            "Range" | "Parent" => return self.range_of_rect(place, range),
            _ => return Err(not_implemented(label)),
        }))
    }

    pub(super) fn set_hyperlink(
        &mut self,
        place: Place,
        key: u32,
        member: &str,
        value: &OmValue,
        label: &str,
    ) -> OmResult<()> {
        let mut link = self.hyperlink(place, key)?.clone();
        let text = needed_text(value, label)?;
        match member {
            "Address" => {
                ensure_length(&text, LONGEST_ADDRESS, label)?;
                let place = (!link.sub_address.is_empty()).then(|| link.sub_address.clone());
                (link.address, link.sub_address) = split_address(text, place);
            }
            "SubAddress" => {
                ensure_length(&text, LONGEST_ADDRESS, label)?;
                link.sub_address = text;
            }
            "ScreenTip" => {
                ensure_length(&text, LONGEST_TIP, label)?;
                link.screen_tip = text;
            }
            "EmailSubject" => {
                if !is_mail(&link.address) {
                    return Err(refused(label, "needs an address that begins with mailto:"));
                }
                ensure_length(&text, LONGEST_TIP, label)?;
                link.address = with_subject(&link.address, &text);
            }
            "TextToDisplay" => {
                self.show_text(place, link.range, &text)?;
                link.display = Some(text);
            }
            _ => return Err(OmError::unsupported(format!("{label} is not writable"))),
        }
        // Files have links without a target, and those can still get a screen tip.
        let states_target = matches!(member, "Address" | "SubAddress");
        if states_target && link.address.is_empty() && link.sub_address.is_empty() {
            return Err(refused(label, "would leave the hyperlink without a target"));
        }
        self.editable_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?
            .replace_hyperlink(link);
        self.finish_edit(place.workbook, true)
    }

    /// Writes a text into the first cell of a link.
    fn show_text(&mut self, place: Place, range: Rect, text: &str) -> OmResult<()> {
        let workbook_id = self.workbook_model(place.workbook)?.id;
        let cell = RangeRef::single_cell(
            workbook_id,
            place.sheet_id,
            range.row_first,
            range.col_first,
        );
        let value = OmArray {
            rows: 1,
            cols: 1,
            values: vec![OmValue::Text(text.to_string())],
        };
        self.editable_workbook(place.workbook)?
            .loaded
            .state
            .set_range_values(&cell, &value)
    }

    /// `Hyperlinks.Add` with `Anchor`, `Address`, `SubAddress`, `ScreenTip`, and `TextToDisplay`.
    pub(super) fn add_hyperlink(
        &mut self,
        place: Place,
        args: &[OmValue],
        label: &str,
    ) -> OmResult<OmValue> {
        at_most(label, args, 5)?;
        let anchor = match argument(args, 0) {
            Some(OmValue::Object(object)) => self.runtime_object(*object)?,
            _ => return Err(OmError::type_mismatch(format!("{label} needs an Anchor"))),
        };
        let RuntimeObjectKind::Range {
            workbook, range, ..
        } = anchor
        else {
            return Err(OmError::unsupported(format!(
                "{label} is implemented for ranges only"
            )));
        };
        let (sheet_id, range) = Self::range_set_single_area(&range)?;
        if (workbook, sheet_id) != (place.workbook, place.sheet_id) {
            return Err(refused(label, "needs an Anchor on the same worksheet"));
        }
        let text =
            |index: usize, name: &str| optional_text(args, index, &format!("{label} {name}"));
        let address = text(1, "Address")?.unwrap_or_default();
        let (address, sub_address) = split_address(address, text(2, "SubAddress")?);
        ensure_length(&address, LONGEST_ADDRESS, &format!("{label} Address"))?;
        ensure_length(
            &sub_address,
            LONGEST_ADDRESS,
            &format!("{label} SubAddress"),
        )?;
        if address.is_empty() && sub_address.is_empty() {
            return Err(refused(label, "needs an Address or a SubAddress"));
        }
        let screen_tip = text(3, "ScreenTip")?.unwrap_or_default();
        ensure_length(&screen_tip, LONGEST_TIP, &format!("{label} ScreenTip"))?;
        let shown = text(4, "TextToDisplay")?.filter(|text| !text.is_empty());

        let worksheet = self.editable_workbook(workbook)?.worksheet(sheet_id)?;
        worksheet.ensure_restyle_fits(range)?;
        let is_empty = worksheet
            .cells
            .get(&(range.row_first, range.col_first))
            .is_none_or(|cell| cell.formula.is_none() && matches!(cell.value, CellValue::Blank));
        // Cells with content keep it, unless another text is asked for.
        let new_text = shown.or_else(|| {
            let target = if address.is_empty() {
                &sub_address
            } else {
                &address
            };
            is_empty.then(|| target.clone())
        });
        if let Some(text) = &new_text {
            self.show_text(place, range, text)?;
        }
        self.change_formats(workbook, &vec![(sheet_id, range)], &|format| {
            format.font.underline = Some("single".to_string());
            format.font.color = Some(StyleColor {
                base: ColorBase::Theme(LINK_COLOR),
                tint: 0.0,
            });
        })?;
        let link = Hyperlink {
            screen_tip,
            display: new_text,
            ..Hyperlink::new(range, &address, &sub_address)
        };
        let key = self
            .editable_workbook(workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .add_hyperlink(link);
        self.finish_edit(workbook, true)?;
        Ok(self.annotation(place, AnnotationPart::Hyperlink(key)))
    }

    /// `Hyperlinks.Delete`, which clears the links and the formats of the range, or of the cells
    /// of a worksheet that have links.
    pub(super) fn delete_hyperlinks(
        &mut self,
        place: Place,
        range: Option<&RangeSet>,
    ) -> OmResult<()> {
        let areas = match range {
            Some(range) => rule_areas(range)?.1,
            None => self
                .runtime_workbook(place.workbook)?
                .worksheet(place.sheet_id)?
                .hyperlinks()
                .iter()
                .map(|link| link.range)
                .collect(),
        };
        if areas.is_empty() {
            return Ok(());
        }
        self.delete_links_and_formats(place, areas)
    }

    pub(super) fn delete_links_and_formats(
        &mut self,
        place: Place,
        areas: Vec<Rect>,
    ) -> OmResult<()> {
        let workbook_id = self.workbook_model(place.workbook)?.id;
        let state = &mut self.editable_workbook(place.workbook)?.loaded.state;
        let range = RangeRef {
            areas: areas.clone(),
            ..RangeRef::single_cell(workbook_id, place.sheet_id, 1, 1)
        };
        let mut changed = state.clear_range_formats_with_change(&range)?;
        changed |= state
            .worksheet_data_for_sheet_mut(place.sheet_id)?
            .clear_hyperlinks(&areas);
        self.finish_edit(place.workbook, changed)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_mail_address_carries_its_subject() {
        let address = "mailto:a@example.com?cc=b@example.com&Subject=Old%20one";
        assert_eq!(subject_of(address), "Old one");
        assert_eq!(
            with_subject(address, "50% & more"),
            "mailto:a@example.com?subject=50%25%20%26%20more&cc=b@example.com"
        );
        assert_eq!(
            with_subject("mailto:a@example.com?subject=x", ""),
            "mailto:a@example.com"
        );
        assert_eq!(subject_of("mailto:a@example.com"), "");
    }

    #[test]
    fn an_address_comes_apart_at_the_first_number_sign() {
        let split = |address: &str, place: Option<&str>| {
            split_address(address.to_string(), place.map(str::to_string))
        };
        let pair = |address: &str, place: &str| (address.to_string(), place.to_string());
        assert_eq!(split("http://a/b#c#d", None), pair("http://a/b", "c#d"));
        assert_eq!(split("#Sheet2!A1", None), pair("", "Sheet2!A1"));
        assert_eq!(split("a#b.xlsx", Some("A1")), pair("a#b.xlsx", "A1"));
    }
}

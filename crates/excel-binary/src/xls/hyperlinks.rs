//! Links from cells to places, files, and addresses ([MS-OSHARED] 2.3.7).

use super::build::{Bytes, Records};
use super::links::escaped;
use super::sheet::{Context, range, widened};
use super::stream::{Biff, Pieces};
use super::{Report, kind};
use crate::records::{Range, damaged};
use crate::xlsb::kind as new;
use office_common::OmResult;

struct Hyperlink {
    range: Range,
    /// Where it leads outside of the workbook.
    address: Option<String>,
    location: String,
    display: String,
    tip: String,
}

#[derive(Default)]
pub(super) struct Hyperlinks(Vec<Hyperlink>);

/// The kinds of addresses, by the classes that read them.
const ADDRESS: [u8; 16] = [
    0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B,
];
const FILE: [u8; 16] = [0x03, 0x03, 0, 0, 0, 0, 0, 0, 0xC0, 0, 0, 0, 0, 0, 0, 0x46];

impl Hyperlinks {
    /// Takes a record, if it is about a link.
    pub fn take(&mut self, record: &Biff<'_>, report: &mut Report) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::H_LINK => {
                let range = widened(range(&mut values)?);
                values.skip(16)?;
                match read(range, values) {
                    Ok(link) => self.0.push(link),
                    Err(_) => report.leave_out(format!("a link of {range} that is not readable")),
                }
            }
            kind::H_LINK_TOOLTIP => {
                values.skip(2)?;
                let range = widened(range(&mut values)?);
                let units = values.rest().len() / 2;
                let tip = until_end(&values.characters(units, true)?);
                let mut links = self.0.iter_mut();
                if let Some(link) = links.rfind(|link| link.range == range) {
                    link.tip = tip;
                }
            }
            _ => return Ok(false),
        }
        Ok(true)
    }

    pub fn write(self, out: &mut Records, context: &mut Context<'_>) {
        for link in self.0 {
            let id = link.address.map(|address| {
                context
                    .package
                    .relate_out(context.part, "hyperlink", &address)
            });
            let data = Bytes::default().range(link.range);
            let data = data.optional_text(id.as_deref()).text(&link.location);
            out.add(new::H_LINK, &data.text(&link.tip).text(&link.display));
        }
    }
}

/// The text up to the character that ends it.
fn until_end(text: &str) -> String {
    text.split('\0').next().unwrap_or_default().to_string()
}

/// A text after the number of its characters, one of which is its end.
fn text(values: &mut Pieces<'_>) -> OmResult<String> {
    let count = values.u32()? as usize;
    Ok(until_end(&values.characters(count, true)?))
}

fn read(range: Range, mut values: Pieces<'_>) -> OmResult<Hyperlink> {
    values.skip(4)?;
    let flags = values.u32()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let mut link = Hyperlink {
        range,
        address: None,
        location: String::new(),
        display: String::new(),
        tip: String::new(),
    };
    if has(4) {
        link.display = text(&mut values)?;
    }
    if has(7) {
        text(&mut values)?;
    }
    if has(0) {
        link.address = Some(if has(8) {
            escaped(&text(&mut values)?)
        } else {
            address(&mut values)?
        });
    }
    if has(3) {
        link.location = text(&mut values)?;
    }
    Ok(link)
}

/// Where a link of a shape leads.
pub(super) struct ShapeLink {
    /// Whether it stays in the workbook.
    pub is_inside: bool,
    pub target: String,
}

/// Reads the link of a shape, which stands after the class that reads it.
pub(super) fn link_of_shape(data: &[u8]) -> OmResult<ShapeLink> {
    let mut values = Pieces::new(data);
    values.skip(16)?;
    let nowhere = Range {
        first_row: 0,
        last_row: 0,
        first_column: 0,
        last_column: 0,
    };
    let link = read(nowhere, values)?;
    let is_inside = link.address.is_none();
    let mut target = link.address.unwrap_or_default();
    if !link.location.is_empty() {
        target = format!("{target}#{}", link.location);
    }
    if target.is_empty() {
        return Err(damaged("a link leads nowhere"));
    }
    Ok(ShapeLink { is_inside, target })
}

/// The address of a file that is named by its path, or by an address already.
pub(super) fn address_of_path(path: &str) -> String {
    if path.contains("://") {
        return escaped(path).replace("%25", "%");
    }
    let is_absolute = path.starts_with(r"\\") || path.as_bytes().get(1) == Some(&b':');
    if is_absolute {
        format!("file:///{}", escaped(path))
    } else {
        escaped(&path.replace('\\', "/"))
    }
}

fn address(values: &mut Pieces<'_>) -> OmResult<String> {
    let class = values.take(16)?;
    if class == ADDRESS {
        let size = values.u32()? as usize;
        let mut address = Pieces::new(values.take(size)?);
        let address = until_end(&address.characters(size / 2, true)?);
        // Such addresses can be escaped already.
        return Ok(escaped(&address).replace("%25", "%"));
    }
    if class != FILE {
        return Err(damaged("a link leads to something unknown"));
    }
    let levels = usize::from(values.u16()?);
    let size = values.u32()? as usize;
    let short = values.take(size)?.iter().copied().map(char::from);
    let mut path = until_end(&short.collect::<String>());
    values.skip(24)?;
    if values.u32()? != 0 {
        let size = values.u32()? as usize;
        values.skip(2)?;
        path = until_end(&values.characters(size / 2, true)?);
    }
    let address = address_of_path(&path);
    Ok(if address.starts_with("file:") {
        address
    } else {
        "../".repeat(levels.min(64)) + &address
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn wide(text: &str) -> Vec<u8> {
        let units = text.encode_utf16().chain([0]);
        units.flat_map(u16::to_le_bytes).collect()
    }

    fn counted(text: &str) -> Vec<u8> {
        let count = u32::try_from(text.encode_utf16().count() + 1).unwrap();
        [count.to_le_bytes().to_vec(), wide(text)].concat()
    }

    fn link(flags: u32, rest: &[Vec<u8>]) -> OmResult<Hyperlink> {
        let data = [
            &2_u32.to_le_bytes()[..],
            &flags.to_le_bytes(),
            &rest.concat(),
        ]
        .concat();
        let range = Range::try_new(0, 0, 0, 0).expect("range");
        read(range, Pieces::new(&data))
    }

    #[test]
    fn links_lead_to_places_addresses_and_files() {
        let place = link(0x18, &[counted("shown"), counted("Sheet2!A1")]).expect("link");
        assert_eq!(place.address, None);
        assert_eq!(
            (place.display.as_str(), place.location.as_str()),
            ("shown", "Sheet2!A1")
        );
        let target = wide("http://a.example/b c%20d");
        let size = u32::try_from(target.len()).unwrap().to_le_bytes().to_vec();
        let web = link(3, &[ADDRESS.to_vec(), size, target]).expect("link");
        let address = web.address.expect("address");
        assert_eq!(address, "http://a.example/b%20c%20d");

        let file = |levels: u16, short: &str, long: Option<&str>| {
            let size = u32::try_from(short.len() + 1).unwrap();
            let mut data = vec![
                FILE.to_vec(),
                levels.to_le_bytes().to_vec(),
                size.to_le_bytes().to_vec(),
                [short.as_bytes(), &[0]].concat(),
                vec![0; 24],
            ];
            match long {
                None => data.push(vec![0; 4]),
                Some(long) => {
                    let name = wide(long);
                    let name = &name[..name.len() - 2];
                    let size = u32::try_from(name.len()).unwrap();
                    data.push((size + 6).to_le_bytes().to_vec());
                    data.push(size.to_le_bytes().to_vec());
                    data.push(vec![3, 0]);
                    data.push(name.to_vec());
                }
            }
            link(1, &data).expect("link").address.expect("address")
        };
        assert_eq!(
            file(2, r"A\B1.XLS", Some(r"a\b 1.xls")),
            "../../a/b%201.xls"
        );
        assert_eq!(file(0, r"C:\a.xls", None), r"file:///C:\a.xls");
        assert_eq!(file(0, r"\\server\a.xls", None), r"file:///\\server\a.xls");
        assert!(link(1, &[vec![1; 16]]).is_err());
    }
}

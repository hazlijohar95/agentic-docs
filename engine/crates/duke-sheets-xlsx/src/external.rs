//! The `xl/externalLinks` parts: workbooks that formulas refer to as `[1]`, `[2]`, …

use std::io::{Cursor, Read, Seek, Write};

use duke_sheets_core::{CellAddress, CellError, CellValue, ExternalBook, ExternalSheet, Workbook};
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};

use crate::error::XlsxResult;
use crate::opc::{OpcPackage, PartName};

pub(crate) const CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(crate) const LINK_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";

fn attribute(element: &BytesStart, name: &[u8]) -> Option<String> {
    let attribute = element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == name)?;
    attribute
        .unescape_value()
        .ok()
        .map(|value| value.into_owned())
}

/// Every element of a part, in order.
fn elements(xml: &[u8], mut visit: impl FnMut(&Event)) {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut buffer = Vec::new();
    while let Ok(event) = reader.read_event_into(&mut buffer) {
        if matches!(event, Event::Eof) {
            break;
        }
        visit(&event);
        buffer.clear();
    }
}

fn read_part<R: Read + Seek>(package: &mut OpcPackage<R>, path: &str) -> Option<Vec<u8>> {
    let mut bytes = Vec::new();
    package
        .open_zip_name(path)
        .ok()?
        .read_to_end(&mut bytes)
        .ok()?;
    Some(bytes)
}

fn relationships_of(path: &str) -> String {
    let (folder, name) = path.rsplit_once('/').unwrap_or(("", path));
    format!("{folder}/_rels/{name}.rels")
        .trim_start_matches('/')
        .to_string()
}

/// The targets in a relationships part, by id.
fn targets(xml: &[u8]) -> Vec<(String, String)> {
    let mut found = Vec::new();
    elements(xml, |event| {
        if let Event::Start(element) | Event::Empty(element) = event {
            if let (Some(id), Some(target)) =
                (attribute(element, b"Id"), attribute(element, b"Target"))
            {
                found.push((id, target));
            }
        }
    });
    found
}

/// The linked workbooks, in the order that gives them their numbers.
pub(crate) fn read<R: Read + Seek>(
    package: &mut OpcPackage<R>,
    workbook: &PartName,
) -> Vec<ExternalBook> {
    let workbook_path = workbook.as_str().trim_start_matches('/').to_string();
    let Some(xml) = read_part(package, &workbook_path) else {
        return Vec::new();
    };
    let mut ids = Vec::new();
    elements(&xml, |event| {
        if let Event::Start(element) | Event::Empty(element) = event {
            if element.local_name().as_ref() == b"externalReference" {
                ids.push(attribute(element, b"id").unwrap_or_default());
            }
        }
    });
    if ids.is_empty() {
        return Vec::new();
    }
    let links = read_part(package, &relationships_of(&workbook_path))
        .map(|xml| targets(&xml))
        .unwrap_or_default();
    let folder = workbook_path
        .rsplit_once('/')
        .map_or("", |(folder, _)| folder);
    ids.iter()
        .map(|id| {
            // A link that can't be read still has a number, so that the others keep theirs.
            let Some((_, target)) = links.iter().find(|(link, _)| link == id) else {
                return ExternalBook::default();
            };
            let path = match target.strip_prefix('/') {
                Some(absolute) => absolute.to_string(),
                None => format!("{folder}/{target}")
                    .trim_start_matches('/')
                    .to_string(),
            };
            let Some(part) = read_part(package, &path) else {
                return ExternalBook::default();
            };
            let relationships = read_part(package, &relationships_of(&path)).unwrap_or_default();
            parse(part, relationships)
        })
        .collect()
}

fn parse(part: Vec<u8>, relationships: Vec<u8>) -> ExternalBook {
    let mut book = ExternalBook::default();
    let mut link = None;
    let mut sheet = None;
    let mut cell: Option<(CellAddress, Option<String>)> = None;
    let mut text = None;
    elements(&part, |event| match event {
        Event::Start(element) | Event::Empty(element) => match element.local_name().as_ref() {
            b"externalBook" => link = attribute(element, b"id"),
            b"sheetName" => book.sheets.push(ExternalSheet {
                name: attribute(element, b"val").unwrap_or_default(),
                ..ExternalSheet::default()
            }),
            b"definedName" => {
                if let (Some(name), Some(refers_to)) =
                    (attribute(element, b"name"), attribute(element, b"refersTo"))
                {
                    book.names.push((name, refers_to));
                }
            }
            b"sheetData" => {
                sheet = attribute(element, b"sheetId").and_then(|index| index.parse::<usize>().ok())
            }
            b"cell" => {
                let address =
                    attribute(element, b"r").and_then(|address| CellAddress::parse(&address).ok());
                cell = address.map(|address| (address, attribute(element, b"t")));
            }
            b"v" => text = Some(String::new()),
            _ => {}
        },
        Event::Text(content) => {
            if let (Some(text), Ok(content)) = (&mut text, content.unescape()) {
                text.push_str(&content);
            }
        }
        Event::End(element) if element.local_name().as_ref() == b"v" => {
            let (Some(text), Some((address, kind))) = (text.take(), &cell) else {
                return;
            };
            let value = match kind.as_deref() {
                Some("str") => Some(CellValue::string(text)),
                Some("b") => Some(CellValue::Boolean(text == "1" || text == "true")),
                Some("e") => CellError::parse(&text).map(CellValue::Error),
                _ => text.trim().parse().ok().map(CellValue::Number),
            };
            if let (Some(value), Some(sheet)) =
                (value, sheet.and_then(|index| book.sheets.get_mut(index)))
            {
                sheet.cells.insert((address.row, address.col), value);
            }
        }
        _ => {}
    });
    if let Some((_, target)) = targets(&relationships)
        .into_iter()
        .find(|(id, _)| Some(id) == link.as_ref())
    {
        book.target = target;
    }
    book.source = Some((part, relationships));
    book
}

pub(crate) fn path(index: usize) -> String {
    format!("xl/externalLinks/externalLink{}.xml", index + 1)
}

pub(crate) fn write<W: Write + Seek>(
    zip: &mut zip::ZipWriter<W>,
    workbook: &Workbook,
) -> XlsxResult<()> {
    for (index, book) in workbook.external_books().iter().enumerate() {
        let (part, relationships) = match &book.source {
            Some(source) => source.clone(),
            None => (
                link_xml(book).into_bytes(),
                relationships_xml(book).into_bytes(),
            ),
        };
        let path = path(index);
        for (path, bytes) in [(relationships_of(&path), relationships), (path, part)] {
            if !bytes.is_empty() {
                zip.start_file(path, zip::write::SimpleFileOptions::default())?;
                std::io::copy(&mut Cursor::new(bytes), zip)?;
            }
        }
    }
    Ok(())
}

const DECLARATION: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;

fn relationships_xml(book: &ExternalBook) -> String {
    // Excel wants a drive or share as a file address, and anything else as it is.
    let is_absolute =
        book.target.as_bytes().get(1) == Some(&b':') || book.target.starts_with("\\\\");
    let target = if is_absolute {
        format!("file:///{}", book.target)
    } else {
        book.target.clone()
    };
    let target = if target.is_empty() {
        "unknown.xlsx".to_string()
    } else {
        target.replace(' ', "%20")
    };
    format!(
        r#"{DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELATIONSHIPS}/externalLinkPath" Target="{}" TargetMode="External"/></Relationships>"#,
        escape(target.as_str())
    )
}

fn link_xml(book: &ExternalBook) -> String {
    let mut xml = format!(
        r#"{DECLARATION}<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="{RELATIONSHIPS}" r:id="rId1">"#
    );
    if !book.sheets.is_empty() {
        xml.push_str("<sheetNames>");
        for sheet in &book.sheets {
            xml.push_str(&format!(
                r#"<sheetName val="{}"/>"#,
                escape(sheet.name.as_str())
            ));
        }
        xml.push_str("</sheetNames>");
    }
    if !book.names.is_empty() {
        xml.push_str("<definedNames>");
        for (name, refers_to) in &book.names {
            xml.push_str(&format!(r#"<definedName name="{}""#, escape(name.as_str())));
            if !refers_to.is_empty() {
                xml.push_str(&format!(r#" refersTo="{}""#, escape(refers_to.as_str())));
            }
            xml.push_str("/>");
        }
        xml.push_str("</definedNames>");
    }
    if !book.sheets.is_empty() {
        xml.push_str("<sheetDataSet>");
        for (index, sheet) in book.sheets.iter().enumerate() {
            xml.push_str(&format!(r#"<sheetData sheetId="{index}">"#));
            let mut current = None;
            for (&(row, col), value) in &sheet.cells {
                if current != Some(row) {
                    if current.is_some() {
                        xml.push_str("</row>");
                    }
                    xml.push_str(&format!(r#"<row r="{}">"#, row + 1));
                    current = Some(row);
                }
                let (kind, text) = match value {
                    CellValue::Number(number) => ("", number.to_string()),
                    CellValue::Boolean(value) => (r#" t="b""#, u8::from(*value).to_string()),
                    CellValue::Error(error) => (r#" t="e""#, error.as_str().to_string()),
                    CellValue::Empty | CellValue::SpillTarget { .. } => continue,
                    text => (r#" t="str""#, text.to_string()),
                };
                let address = CellAddress::new(row, col).to_a1_string();
                xml.push_str(&format!(
                    r#"<cell r="{address}"{kind}><v>{}</v></cell>"#,
                    escape(text.as_str())
                ));
            }
            if current.is_some() {
                xml.push_str("</row>");
            }
            xml.push_str("</sheetData>");
        }
        xml.push_str("</sheetDataSet>");
    }
    xml.push_str("</externalBook></externalLink>");
    xml
}

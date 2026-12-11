//! Data-only OpenDocument Spreadsheet import backed by `craft-ods`.
//! Formula caches become constants; styles and other ODF features are deliberately not translated.

use std::io::{Cursor, Read};
use std::sync::Arc;

use gridcraft_core::{CellError, CellRef, RangeRef, Value};
use gridcraft_model::{Cell, NumFmt, Sheet, StyleId, Visibility, Workbook};
use quick_xml::NsReader;
use quick_xml::XmlVersion;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;

use crate::package::MAX_ENTRIES;
use crate::read::SheetNames;
use crate::{IoError, ReadReport};

const MIME: &[u8] = b"application/vnd.oasis.opendocument.spreadsheet";
const MAX_SHEETS: usize = 1024;
const NS_OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const NS_TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const NS_STYLE: &str = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";

/// Reads only the small, exact mimetype entry, including when the ZIP uses compression.
/// Looking at a filename or at arbitrary bytes inside the archive is not sufficient.
pub(crate) fn has_mimetype(bytes: &[u8]) -> bool {
    let Ok(mut zip) = zip::ZipArchive::new(Cursor::new(bytes)) else { return false };
    if zip.len() > MAX_ENTRIES {
        return false;
    }
    let Ok(mut file) = zip.by_name("mimetype") else { return false };
    if file.size() != MIME.len() as u64 {
        return false;
    }
    let mut value = Vec::new();
    (&mut file).take(MIME.len() as u64 + 1).read_to_end(&mut value).is_ok() && value == MIME
}

/// Imports ODS sheets, typed values, displayed text and merges. Cached formula results are
/// imported as constants, so editing their inputs does not recalculate the original formula.
/// Always inspect the returned warnings. Saving to ODS is not supported.
pub fn read_ods(bytes: &[u8]) -> Result<(Workbook, ReadReport), IoError> {
    // The exact mimetype, as `sniff` requires: craft-ods alone accepts some near misses.
    if !has_mimetype(bytes) {
        return Err(IoError::Format("missing or invalid ODS mimetype".into()));
    }
    let book = craft_ods::read(bytes, &craft_ods::Options::default()).map_err(map_error)?;
    // craft-ods doesn't report table styles; a second, light pass over content.xml finds the
    // tables whose style hides them. It reads the tables craft-ods read (the top-level ones, in
    // order); when the counts disagree, every sheet stays visible.
    let hidden = hidden_tables(bytes).filter(|h| h.len() == book.sheets.len()).unwrap_or_default();
    if book.sheets.is_empty() {
        return Err(IoError::Format("ODS contains no worksheets".into()));
    }
    if book.sheets.len() > MAX_SHEETS {
        return Err(IoError::TooLarge("ODS contains more than 1024 sheets".into()));
    }

    // `Workbook::new` starts with an empty Sheet1; the ODS tables are the only sheets.
    let mut wb = Workbook::new();
    wb.sheets.clear();
    let mut names = SheetNames::default();
    let mut report = ReadReport::default();
    report.warn("ODS data-only import: formulas become their saved results and will not recalculate. Source formatting, charts, images and other features are not imported. Save a new .xlsx file; ODS saving is not supported.");

    let mut warned_rename = false;
    let mut warned_unavailable = false;

    for (index, src_sheet) in book.sheets.into_iter().enumerate() {
        let mut name = names.unique(src_sheet.name.trim_matches('\''), wb.sheets.len());
        if wb.check_sheet_name(&name, None).is_err() {
            name = wb.next_sheet_name();
            names.insert(&name);
        }
        let mut sheet = Sheet::new(name);
        if hidden.get(index).copied().unwrap_or(false) {
            sheet.visibility = Visibility::Hidden;
        }
        if !warned_rename && sheet.name != src_sheet.name {
            warned_rename = true;
            report.warn("Some ODS sheet names were shortened or renamed to valid, unique XLSX sheet names.");
        }

        for (coord, src_cell) in src_sheet.cells {
            // A typed value that cannot be read (an unparsable number or date, an error cache,
            // a formula without a result) keeps what the cell showed, else its raw value.
            let Some(value) = src_cell.value().map(map_value) else {
                if !warned_unavailable {
                    warned_unavailable = true;
                    report.warn("Some ODS values or formula caches were unsupported or missing; their displayed text (or raw value) was kept as text. A formula without either is marked [Unavailable ODS formula result].");
                }
                let text = if !src_cell.text.is_empty() {
                    src_cell.text.as_str()
                } else if let Some(raw) = src_cell.raw.as_deref() {
                    raw
                } else if src_cell.formula.is_some() {
                    "[Unavailable ODS formula result]"
                } else {
                    "[Unsupported ODS value]"
                };
                sheet.set_cell(CellRef::new(coord.row, coord.col), Cell::styled(Value::Text(Arc::from(text)), StyleId::DEFAULT));
                continue;
            };

            let format = match src_cell.value_type {
                Some(craft_ods::ValueType::Date) => {
                    let with_time = src_cell.raw.as_deref().and_then(craft_ods::date_serial).is_some_and(|(_, time)| time);
                    Some(if with_time { "yyyy-mm-dd hh:mm:ss.000" } else { "yyyy-mm-dd" })
                }
                Some(craft_ods::ValueType::Time) => Some("[h]:mm:ss.000"),
                Some(craft_ods::ValueType::Percentage) => Some("0.00%"),
                Some(craft_ods::ValueType::Currency) => Some("#,##0.00"),
                _ => None,
            };
            let style_id = format.map_or(StyleId::DEFAULT, |code| wb.styles.derive(StyleId::DEFAULT, |s| s.num_fmt = NumFmt::new(code)));

            let target_coord = CellRef::new(coord.row, coord.col);
            sheet.set_cell(target_coord, Cell::styled(value, style_id));
        }

        for m in src_sheet.merges {
            let range = RangeRef::new(CellRef::new(m.first.row, m.first.col), CellRef::new(m.last.row, m.last.col));
            sheet.merges.push(range);
        }
        wb.sheets.push(Arc::new(sheet));
    }

    // A workbook shows at least one sheet, and opens on a visible one.
    if wb.sheets.iter().all(|sh| sh.visibility != Visibility::Visible)
        && let Some(first) = wb.sheet_mut(0)
    {
        first.visibility = Visibility::Visible;
    }
    if let Some(first_visible) = wb.sheets.iter().position(|sh| sh.visibility == Visibility::Visible) {
        wb.set_active_sheet(first_visible);
    }

    Ok((wb, report))
}

/// One flag per top-level table of content.xml, in order: whether its table style says
/// `table:display="false"` (the sheet is hidden). `None` when content.xml can't be read again.
fn hidden_tables(bytes: &[u8]) -> Option<Vec<bool>> {
    #[derive(PartialEq)]
    enum Open {
        Spreadsheet,
        TableStyle,
        Other,
    }
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).ok()?;
    let mut content = Vec::new();
    zip.by_name("content.xml").ok()?.take(crate::package::MAX_PART).read_to_end(&mut content).ok()?;
    let mut reader = NsReader::from_reader(content.as_slice());
    let mut buf = Vec::new();
    let mut stack: Vec<Open> = Vec::new();
    let mut style_name: Option<String> = None;
    let mut hidden_styles: std::collections::HashSet<String> = std::collections::HashSet::new();
    let mut tables: Vec<Option<String>> = Vec::new();
    loop {
        buf.clear();
        let (namespace, event) = reader.read_resolved_event_into(&mut buf).ok()?;
        let ns = match namespace {
            ResolveResult::Bound(ns) => Some(ns.as_ref().to_string()),
            _ => None,
        };
        let (start, empty) = match &event {
            Event::Start(e) => (e, false),
            Event::Empty(e) => (e, true),
            Event::End(_) => {
                if stack.pop() == Some(Open::TableStyle) {
                    style_name = None;
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let local = start.local_name();
        let open = match (ns.as_deref(), local.as_ref()) {
            (Some(NS_OFFICE), "spreadsheet") => Open::Spreadsheet,
            (Some(NS_STYLE), "style") if attr(&reader, start, NS_STYLE, "family").as_deref() == Some("table") => {
                if empty {
                    continue;
                }
                style_name = attr(&reader, start, NS_STYLE, "name");
                Open::TableStyle
            }
            (Some(NS_STYLE), "table-properties") => {
                if stack.last() == Some(&Open::TableStyle)
                    && attr(&reader, start, NS_TABLE, "display").as_deref() == Some("false")
                    && let Some(name) = &style_name
                {
                    hidden_styles.insert(name.clone());
                }
                Open::Other
            }
            (Some(NS_TABLE), "table") => {
                if stack.last() == Some(&Open::Spreadsheet) {
                    tables.push(attr(&reader, start, NS_TABLE, "style-name"));
                }
                Open::Other
            }
            _ => Open::Other,
        };
        if !empty {
            stack.push(open);
        }
    }
    Some(tables.into_iter().map(|style| style.is_some_and(|s| hidden_styles.contains(&s))).collect())
}

/// The value of the attribute `local` in namespace `ns` on `e`.
fn attr<R>(reader: &NsReader<R>, e: &BytesStart<'_>, ns: &str, local: &str) -> Option<String> {
    e.attributes().with_checks(false).flatten().find_map(|a| {
        let (bound, name) = reader.resolver().resolve_attribute(a.key);
        let matches = matches!(bound, ResolveResult::Bound(b) if b.as_ref() == ns) && name.as_ref() == local;
        matches.then(|| a.normalized_value(XmlVersion::Explicit1_0).map(|v| v.into_owned()).unwrap_or_else(|_| a.value.to_string()))
    })
}

fn map_error(e: craft_ods::Error) -> IoError {
    match e {
        craft_ods::Error::Encrypted => IoError::Format("encrypted ODS files are not supported".into()),
        craft_ods::Error::Xml(msg) => IoError::Xml(format!("ODS: {msg}")),
        craft_ods::Error::TooLarge(msg) => IoError::TooLarge(msg),
        craft_ods::Error::Invalid(msg) => IoError::Format(msg),
        other => IoError::Format(other.to_string()),
    }
}

fn map_value(v: craft_ods::Value) -> Value {
    match v {
        craft_ods::Value::Empty => Value::Empty,
        craft_ods::Value::Number(n) => Value::Number(n),
        craft_ods::Value::Text(s) => Value::Text(s),
        craft_ods::Value::Bool(b) => Value::Bool(b),
        craft_ods::Value::Error(e) => Value::Error(map_cell_error(e)),
    }
}

fn map_cell_error(e: craft_ods::CellError) -> CellError {
    match e {
        craft_ods::CellError::Null => CellError::Null,
        craft_ods::CellError::Div0 => CellError::Div0,
        craft_ods::CellError::Value => CellError::Value,
        craft_ods::CellError::Ref => CellError::Ref,
        craft_ods::CellError::Name => CellError::Name,
        craft_ods::CellError::Num => CellError::Num,
        craft_ods::CellError::NA => CellError::NA,
        craft_ods::CellError::GettingData => CellError::GettingData,
        craft_ods::CellError::Spill => CellError::Spill,
        craft_ods::CellError::Calc => CellError::Calc,
        craft_ods::CellError::Blocked => CellError::Blocked,
        _ => CellError::Value,
    }
}

//! Read Excel web-page exports as data, never as a web page. The HTML parser
//! does not execute scripts or fetch images, links, frames or stylesheets.
//! MHTML is a MIME container; only its embedded text/html parts are parsed.
use std::fs::File;
use std::io::Read;
use std::path::Path;
use std::sync::LazyLock;

use calamine::{Data, Dimensions, ExcelDateTime, ExcelDateTimeType, Range};
use chrono::NaiveDate;
use encoding_rs::{Encoding, UTF_8};
use mailparse::{MailHeaderMap, ParsedMail};
use regex::bytes::Regex;
use scraper::{ElementRef, Html, Selector};

use crate::error::{AppError, AppResult};
use crate::job::JobCtx;

const MAX_BYTES: u64 = 64 * 1024 * 1024;
const MAX_ROWS: usize = 1_048_576;
const MAX_COLS: usize = 16_384;
const MAX_CELLS: usize = 2_000_000;
const MAX_TABLES: usize = 128;

pub const WARNING: &str = "Web-page import reads table values only. Styles, formulas, charts, and linked files are not imported. Unmarked or ambiguous values stay text.";

pub struct WebSheet {
    pub name: String,
    pub cells: Range<Data>,
    pub merges: Vec<Dimensions>,
}

fn extension(path: &Path) -> Option<String> {
    path.extension()
        .and_then(|s| s.to_str())
        .map(str::to_ascii_lowercase)
}

/// File types dispatched to the web-table importer. An .xls suffix is only
/// a candidate: the on-disk header must confirm HTML or MHTML.
pub fn is_web_candidate_path(path: &Path) -> bool {
    matches!(
        extension(path).as_deref(),
        Some("htm" | "html" | "mht" | "mhtml" | "xls")
    )
}

#[derive(Debug, Clone, Copy)]
enum WebFormat {
    Html,
    Mhtml,
}

fn detect_xls_web_format(bytes: &[u8]) -> AppResult<WebFormat> {
    let unsupported = || {
        AppError::invalid(
        "this .xls file is not an HTML/MHTML workbook. For a legacy Excel binary .xls, open it in Excel or WPS and save a copy as .xlsx",
    )
    };
    // The OLE signature is common for true binary .xls workbooks. Never
    // interpret that container as either HTML or delimited text.
    if bytes.starts_with(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1") {
        return Err(unsupported());
    }

    let prefix = &bytes[..bytes.len().min(16 * 1024)];
    let mime_prefix = prefix.strip_prefix(b"\xef\xbb\xbf").unwrap_or(prefix);
    if let Ok((headers, _)) = mailparse::parse_headers(mime_prefix) {
        if let Some(value) = headers.get_first_value("Content-Type") {
            let ty = mailparse::parse_content_type(&value).mimetype;
            if matches!(ty.as_str(), "text/html" | "multipart/related")
                || (ty.starts_with("multipart/")
                    && headers.get_first_value("MIME-Version").is_some())
            {
                return Ok(WebFormat::Mhtml);
            }
        }
    }

    // A second common export writes plain HTML with an .xls suffix.
    // Only recognize an actual opening markup signature, not a string like
    // "<table" quoted somewhere in a CSV or binary workbook.
    static HTML_START: LazyLock<regex::Regex> = LazyLock::new(|| {
        regex::Regex::new(r"(?is)^(?:\s|<!--.*?-->)*(?:<!doctype\s+html[\s>]|<(?:html|head|body|table|meta)[\s/>])").unwrap()
    });
    if HTML_START.is_match(&decode_html(prefix, None)) {
        return Ok(WebFormat::Html);
    }
    Err(unsupported())
}

fn format_for_path(path: &Path, bytes: &[u8]) -> AppResult<WebFormat> {
    match extension(path).as_deref() {
        Some("xls") => detect_xls_web_format(bytes),
        Some("mht" | "mhtml") => Ok(WebFormat::Mhtml),
        _ => Ok(WebFormat::Html),
    }
}

fn too_large() -> AppError {
    AppError::invalid(
        "the Excel web page exceeds the import size limit; split it or export it as XLSX",
    )
}

fn check(ctx: Option<&JobCtx>) -> AppResult<()> {
    if let Some(ctx) = ctx {
        ctx.check()?;
    }
    Ok(())
}

fn decode_html(bytes: &[u8], mime_charset: Option<&str>) -> String {
    if let Some((enc, len)) = Encoding::for_bom(bytes) {
        return enc
            .decode_without_bom_handling(&bytes[len..])
            .0
            .into_owned();
    }
    // Look only inside meta tags near the beginning; match both the HTML5
    // charset attribute and Excel's old http-equiv Content-Type syntax.
    static META_TAG: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"(?i)<meta\b[^>]*>").unwrap());
    static CHARSET: LazyLock<Regex> =
        LazyLock::new(|| Regex::new(r#"(?i)\bcharset\s*=\s*["']?([\w-]+)"#).unwrap());
    let mime = mime_charset
        .filter(|s| {
            bytes.is_ascii() || !matches!(&*s.trim().to_ascii_lowercase(), "us-ascii" | "ascii")
        })
        .and_then(|s| Encoding::for_label(s.as_bytes()));
    let meta = || {
        META_TAG
            .find_iter(&bytes[..bytes.len().min(16 * 1024)])
            .find_map(|tag| {
                let label = CHARSET.captures(tag.as_bytes())?.get(1)?.as_bytes();
                Encoding::for_label(label)
            })
    };
    let enc = mime
        .or_else(meta)
        .filter(|enc| *enc != encoding_rs::REPLACEMENT)
        .unwrap_or_else(|| {
            if std::str::from_utf8(bytes).is_ok() {
                UTF_8
            } else {
                let mut detector = chardetng::EncodingDetector::new();
                detector.feed(bytes, true);
                detector.guess(None, true)
            }
        });
    enc.decode(bytes).0.into_owned()
}

static TABLE: LazyLock<Selector> = LazyLock::new(|| Selector::parse("table").unwrap());
static ROW: LazyLock<Selector> = LazyLock::new(|| Selector::parse("tr").unwrap());
static CAPTION: LazyLock<Selector> = LazyLock::new(|| Selector::parse("caption").unwrap());

fn text_of(cell: ElementRef<'_>) -> String {
    let mut out = String::new();
    for node in cell.descendants().skip(1) {
        if node
            .ancestors()
            .take_while(|a| a.id() != cell.id())
            .filter_map(ElementRef::wrap)
            .any(|a| {
                matches!(
                    a.value().name(),
                    "script" | "style" | "table" | "template" | "noscript"
                )
            })
        {
            continue;
        }
        if let Some(t) = node.value().as_text() {
            out.push_str(&t.text);
        } else if ElementRef::wrap(node).is_some_and(|e| e.value().name() == "br") {
            out.push('\n');
        }
    }
    out.trim().to_owned()
}

fn parse_value(cell: ElementRef<'_>) -> Data {
    let displayed = text_of(cell);
    if displayed.is_empty() {
        return Data::Empty;
    }
    let el = cell.value();
    // No blanket guessing: numeric-looking codes and ambiguous dates often
    // came from explicit Excel text cells. Keep unmarked values as text too.
    if el.attr("x:str").is_some() || el.attr("x:num").is_none() {
        return Data::String(displayed);
    }
    // For an explicitly numeric date, recognize only a visible unambiguous
    // year-first date. Never guess the workbook epoch from a raw serial.
    let date = ["%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日"]
        .iter()
        .filter_map(|fmt| NaiveDate::parse_from_str(&displayed, fmt).ok())
        .find(|d| {
            displayed
                .as_bytes()
                .get(..4)
                .is_some_and(|s| s.iter().all(u8::is_ascii_digit))
                && d >= &NaiveDate::from_ymd_opt(1900, 1, 1).unwrap()
        });
    if let Some(date) = date {
        let base = NaiveDate::from_ymd_opt(1899, 12, 31).unwrap();
        let leap_bug = NaiveDate::from_ymd_opt(1900, 3, 1).unwrap();
        let serial = (date - base).num_days() + i64::from(date >= leap_bug);
        return Data::DateTime(ExcelDateTime::new(
            serial as f64,
            ExcelDateTimeType::DateTime,
            false,
        ));
    }
    // Accept canonical ASCII numbers or unambiguous comma grouping only.
    // In particular do not coerce zero-padded IDs, anything longer than 15
    // significant/displayed digits, ambiguous decimal commas, or currency.
    static NUMBER: LazyLock<regex::Regex> = LazyLock::new(|| {
        regex::Regex::new(r"^[+-]?(?:0|[1-9][0-9]*|[1-9][0-9]{0,2}(?:,[0-9]{3})+)(?:\.[0-9]+)?$")
            .unwrap()
    });
    if NUMBER.is_match(&displayed) && displayed.bytes().filter(u8::is_ascii_digit).count() <= 15 {
        let clean = displayed.replace(',', "");
        if displayed.contains(',') && !displayed.contains('.') {
            // "1,234" could mean 1234 or 1.234 depending on the export locale.
            // Require matching Excel metadata before treating it as grouped.
            let cached = el.attr("x:num").and_then(|v| v.parse::<f64>().ok());
            if cached.is_none() || cached != clean.parse::<f64>().ok() {
                return Data::String(displayed);
            }
        }
        if let Ok(n) = clean.parse::<i64>() {
            return Data::Int(n);
        }
        if let Ok(n) = clean.parse::<f64>() {
            if n.is_finite() {
                return Data::Float(n);
            }
        }
    }
    Data::String(displayed)
}

fn span(cell: ElementRef<'_>, name: &str) -> usize {
    cell.value()
        .attr(name)
        .and_then(|s| s.trim().parse().ok())
        .unwrap_or(1)
        .max(1)
}

fn table_grid(
    table: ElementRef<'_>,
    budget: usize,
    ctx: Option<&JobCtx>,
) -> AppResult<Option<WebSheet>> {
    let mut placed = Vec::new();
    let mut merges = Vec::new();
    // Per-column exclusive row endpoint of the current row span. The grid
    // budget also includes the blank interior of merged regions.
    let mut occupied_until = Vec::<usize>::new();
    let mut height = 0;
    let mut width = 0;
    let mut nonempty = false;
    let rows = table.select(&ROW).filter(|tr| {
        tr.ancestors()
            .filter_map(ElementRef::wrap)
            .find(|e| e.value().name() == "table")
            .is_some_and(|owner| owner.id() == table.id())
    });
    for (r, tr) in rows.enumerate() {
        if r.is_multiple_of(256) {
            check(ctx)?;
        }
        height = height.max(r + 1);
        if height > MAX_ROWS || height.saturating_mul(width.max(1)) > budget {
            return Err(too_large());
        }
        let mut col: usize = 0;
        for cell in tr
            .child_elements()
            .filter(|e| matches!(e.value().name(), "td" | "th"))
        {
            let cw = span(cell, "colspan");
            let rh = span(cell, "rowspan");
            let er = r
                .checked_add(rh)
                .filter(|&x| x <= MAX_ROWS)
                .ok_or_else(too_large)?;
            let ec = loop {
                let end = col
                    .checked_add(cw)
                    .filter(|&x| x <= MAX_COLS)
                    .ok_or_else(too_large)?;
                let stop = end.min(occupied_until.len());
                if col < stop {
                    if let Some(i) = occupied_until[col..stop]
                        .iter()
                        .rposition(|&until| until > r)
                    {
                        col += i + 1;
                        continue;
                    }
                }
                break end;
            };
            height = height.max(er);
            width = width.max(ec);
            if height.saturating_mul(width) > budget {
                return Err(too_large());
            }
            let data = parse_value(cell);
            if !matches!(data, Data::Empty) {
                nonempty = true;
                placed.push(((r as u32, col as u32), data));
            }
            if rh > 1 || cw > 1 {
                occupied_until.resize(occupied_until.len().max(ec), 0);
                occupied_until[col..ec].fill(er);
                merges.push(Dimensions::new(
                    (r as u32, col as u32),
                    ((er - 1) as u32, (ec - 1) as u32),
                ));
            }
            col = ec;
        }
    }
    if !nonempty {
        return Ok(None);
    }
    let mut cells = Range::new((0, 0), ((height - 1) as u32, (width - 1) as u32));
    for (pos, data) in placed {
        cells.set_value(pos, data);
    }
    Ok(Some(WebSheet {
        name: String::new(),
        cells,
        merges,
    }))
}

fn add_html(
    html: &str,
    part_name: Option<&str>,
    sheets: &mut Vec<WebSheet>,
    budget: &mut usize,
    ctx: Option<&JobCtx>,
) -> AppResult<()> {
    check(ctx)?;
    let dom = Html::parse_document(html);
    for table in dom.select(&TABLE) {
        if let Some(mut sheet) = table_grid(table, *budget, ctx)? {
            if sheets.len() >= MAX_TABLES {
                return Err(too_large());
            }
            *budget -= sheet.cells.width() * sheet.cells.height();
            let fallback = format!("Table {}", sheets.len() + 1);
            let base = table
                .select(&CAPTION)
                .next()
                .map(text_of)
                .filter(|s| !s.is_empty())
                .or_else(|| part_name.map(str::to_owned))
                .unwrap_or(fallback);
            let base: String = base.chars().filter(|c| !c.is_control()).take(120).collect();
            let mut name = base.clone();
            let mut n = 2;
            while sheets.iter().any(|s| s.name == name) {
                name = format!("{base} ({n})");
                n += 1;
            }
            sheet.name = name;
            sheets.push(sheet);
        }
    }
    Ok(())
}

fn add_part(
    part: &ParsedMail<'_>,
    sheets: &mut Vec<WebSheet>,
    budget: &mut usize,
    ctx: Option<&JobCtx>,
) -> AppResult<()> {
    if !part.ctype.mimetype.eq_ignore_ascii_case("text/html") {
        return Ok(());
    }
    let location = part.headers.get_first_value("Content-Location");
    let part_name = location
        .as_deref()
        .and_then(|s| s.rsplit(['/', '\\']).next())
        .map(|s| s.split(['?', '#']).next().unwrap_or(s))
        .filter(|s| !s.is_empty());
    // Excel embeds a navigation tab strip in addition to its worksheets.
    if part_name.is_some_and(|s| {
        s.eq_ignore_ascii_case("tabstrip.htm") || s.eq_ignore_ascii_case("tabstrip.html")
    }) {
        return Ok(());
    }
    let raw = part
        .get_body_raw()
        .map_err(|e| AppError::invalid(format!("could not decode an HTML part in MHTML: {e}")))?;
    let charset = part.ctype.params.get("charset").map(String::as_str);
    let html = decode_html(&raw, charset);
    add_html(&html, part_name, sheets, budget, ctx)
}

pub fn read(path: &Path, ctx: Option<&JobCtx>) -> AppResult<Vec<WebSheet>> {
    check(ctx)?;
    let file = File::open(path)?;
    if file.metadata()?.len() > MAX_BYTES {
        return Err(too_large());
    }
    let mut bytes = Vec::new();
    file.take(MAX_BYTES + 1).read_to_end(&mut bytes)?;
    if bytes.len() as u64 > MAX_BYTES {
        return Err(too_large());
    }
    let mut sheets = Vec::new();
    let mut budget = MAX_CELLS;
    if matches!(format_for_path(path, &bytes)?, WebFormat::Mhtml) {
        let bytes = bytes.strip_prefix(b"\xef\xbb\xbf").unwrap_or(&bytes);
        let root = mailparse::parse_mail(bytes)
            .map_err(|e| AppError::invalid(format!("could not read the MHTML archive: {e}")))?;
        for part in root.parts() {
            check(ctx)?;
            add_part(part, &mut sheets, &mut budget, ctx)?;
        }
    } else {
        add_html(
            &decode_html(&bytes, None),
            None,
            &mut sheets,
            &mut budget,
            ctx,
        )?;
    }
    if sheets.is_empty() {
        return Err(AppError::invalid(
            "no readable table was found. For Excel web pages that reference separate worksheet files, open the worksheet .htm itself, or use Excel to save as a single-file MHTML or XLSX",
        ));
    }
    Ok(sheets)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn xls_sniffs_plain_html_but_rejects_binary_and_non_html_text() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("report.XLS");
        std::fs::write(&path, b"\xef\xbb\xbf<!-- WPS -->\n<html><body><table><tr><td>000012</td></tr></table></body></html>").unwrap();
        assert!(is_web_candidate_path(&path));
        let sheets = read(&path, None).unwrap();
        assert_eq!(
            sheets[0].cells.get_value((0, 0)),
            Some(&Data::String("000012".into()))
        );

        for not_web in [
            b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1".as_slice(),
            b"some,csv\n<foo>,<table",
            b"<?xml version='1.0'?><Workbook/>",
        ] {
            std::fs::write(&path, not_web).unwrap();
            assert!(read(&path, None)
                .err()
                .unwrap()
                .to_string()
                .contains("not an HTML/MHTML workbook"));
        }
    }

    #[test]
    fn xls_sniffs_single_mime_part_and_decodes_before_html() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("report.xls");
        let wps_style = concat!(
            "MIME-Version: 1.0\r\nX-Document-Type: Worksheet\r\n",
            "Content-Location: file:///C:/ksoet/worksheet.htm\r\n",
            "Content-Transfer-Encoding: quoted-printable\r\nContent-Type: text/html; charset=\"us-ascii\"\r\n\r\n",
            "<html><head><meta charset=3D\"utf-8\"></head><body><table>",
            "<tr><td>&#37329;&#39069;<td>=E6=97=A5=E6=9C=9F",
            "<tr><td x:num=3D\"-363\">-3=\r\n63.00<td x:num>2026-01-09",
            "</table></body></html>\r\n",
        );
        std::fs::write(&path, wps_style).unwrap();
        let sheets = read(&path, None).unwrap();
        let s = &sheets[0];
        assert_eq!((s.cells.height(), s.cells.width()), (2, 2));
        assert_eq!(
            s.cells.get_value((0, 0)),
            Some(&Data::String("金额".into()))
        );
        assert_eq!(
            s.cells.get_value((0, 1)),
            Some(&Data::String("日期".into()))
        );
        assert_eq!(s.cells.get_value((1, 0)), Some(&Data::Float(-363.0)));
        assert_eq!(std::fs::read_to_string(&path).unwrap(), wps_style);
    }

    #[test]
    fn html_keeps_values_and_blank_cells_without_loading_resources() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("SHEET.HTM");
        let page = r#"<meta http-equiv="Content-Type" content="text/html; charset=gbk">
            <iframe src="https://example.invalid/not-loaded"></iframe>
            <table><caption>明细</caption>
            <tr><th>账号<td>金额<td>日期<td>备注<td>货币<td>编号</tr>
            <tr><td rowspan=2 x:str>000012<td x:num="-363">-363.00<td x:num>2026/1/9
                <td>A&amp;B<br>甲<script>ignore me</script><img src="x">
                <td x:num="1.234">1,234<td x:num>123456789012345678</tr>
            <tr><td colspan=2>&nbsp;<td x:str>=1+1<td x:num="1234">1,234</tr></table>"#;
        let (bytes, _, had_errors) = encoding_rs::GBK.encode(page);
        assert!(!had_errors);
        std::fs::write(&path, bytes).unwrap();
        let sheets = read(&path, None).unwrap();
        let sheet = &sheets[0];
        assert_eq!(sheet.name, "明细");
        assert_eq!(
            sheet.cells.get_value((0, 0)),
            Some(&Data::String("账号".into()))
        );
        assert_eq!(
            sheet.cells.get_value((1, 0)),
            Some(&Data::String("000012".into()))
        );
        assert_eq!(sheet.cells.get_value((1, 1)), Some(&Data::Float(-363.0)));
        assert_eq!(
            sheet
                .cells
                .get_value((1, 2))
                .and_then(calamine::DataType::as_date),
            NaiveDate::from_ymd_opt(2026, 1, 9)
        );
        assert_eq!(
            sheet.cells.get_value((1, 3)),
            Some(&Data::String("A&B\n甲".into()))
        );
        assert_eq!(
            sheet.cells.get_value((1, 4)),
            Some(&Data::String("1,234".into()))
        );
        assert_eq!(
            sheet.cells.get_value((1, 5)),
            Some(&Data::String("123456789012345678".into()))
        );
        assert_eq!(sheet.cells.get_value((2, 1)), Some(&Data::Empty));
        assert_eq!(
            sheet.cells.get_value((2, 3)),
            Some(&Data::String("=1+1".into()))
        );
        assert_eq!(sheet.cells.get_value((2, 4)), Some(&Data::Int(1234)));
        assert_eq!(sheet.merges.len(), 2);
        assert!(sheet.merges[0].contains(2, 0));
        assert!(sheet.merges[1].contains(2, 2));
    }

    #[test]
    fn mhtml_decodes_quoted_printable_and_base64_and_skips_tabstrip() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.mhtml");
        let message = concat!(
            "MIME-Version: 1.0\r\nContent-Type: multipart/related;\r\n\tboundary=\"example\"\r\n\r\n",
            "--example\r\nContent-Type: text/html\r\nContent-Location: file:///book.htm\r\n\r\n",
            "<frameset><frame src=\"sheet001.htm\"></frameset>\r\n",
            "--example\r\nContent-Type: text/html; charset=gb2312\r\n",
            "Content-Location: file:///book_files/sheet001.htm\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n",
            "<table><tr><td>=BD=F0=B6=EE</td><td x:num=3D\"-363\">-3=\r\n63.00</td></tr></table>\r\n",
            "--example\r\nContent-Type: text/html; charset=utf-8\r\n",
            "Content-Location: file:///book_files/sheet002.htm\r\nContent-Transfer-Encoding: base64\r\n\r\n",
            "PHRhYmxlPjx0cj48dGQ+QTwvdGQ+PC90cj48L3RhYmxlPg==\r\n",
            "--example\r\nContent-Type: text/html\r\nContent-Location: file:///book_files/tabstrip.htm\r\n\r\n",
            "<table><tr><td>Navigation</td></tr></table>\r\n--example--\r\n",
        );
        std::fs::write(&path, message).unwrap();
        let sheets = read(&path, None).unwrap();
        assert_eq!(
            sheets.iter().map(|s| s.name.as_str()).collect::<Vec<_>>(),
            ["sheet001.htm", "sheet002.htm"]
        );
        assert_eq!(
            sheets[0].cells.get_value((0, 0)),
            Some(&Data::String("金额".into()))
        );
        assert_eq!(
            sheets[0].cells.get_value((0, 1)),
            Some(&Data::Float(-363.0))
        );
        assert_eq!(
            sheets[1].cells.get_value((0, 0)),
            Some(&Data::String("A".into()))
        );
    }

    #[test]
    fn refuses_external_only_or_oversized_table() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("index.html");
        std::fs::write(&path, "<frameset><frame src=sheet001.htm></frameset>").unwrap();
        assert!(read(&path, None)
            .err()
            .unwrap()
            .to_string()
            .contains("no readable table"));
        std::fs::write(
            &path,
            "<table><tr><td rowspan=1000000 colspan=1000>A</td></tr></table>",
        )
        .unwrap();
        assert!(read(&path, None)
            .err()
            .unwrap()
            .to_string()
            .contains("import size limit"));
    }
}

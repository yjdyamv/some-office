//! Writing Word 97 documents, with character and paragraph formatting.
//!
//! This is the reverse of the reader: the same FIB pairs, the same CLX, the same
//! CHPX/PAPX pages — only the direction differs. Keeping both sides in one crate
//! means a wrong field width shows up as a failed round-trip instead of a
//! mystery in Word.
//!
//! What Word actually insists on was established by experiment, not by reading
//! MS-DOC (see `docs/doc.md` §14): a document whose `PlcfBteChpx`/`PlcfBtePapx`
//! pairs are empty hangs the reader, and a missing stylesheet or section table
//! makes it report "the document could not be opened". So the writer always
//! emits one CHPX page, one PAPX page, a one-style `STSH` and a one-section
//! `PlcfSed`.

use crate::fmt::{
    Border, CharProps, ParaProps, Shading, TabAlignment, TabLeader, TabStop, TableBorders,
    colour_ico,
};

/// A single picture, stored in the `Data` stream and referenced from a `CHPX`
/// through `sprmCPicLocation`.
///
/// The bytes are the complete image file (PNG, JPEG, ...) exactly as it should
/// be extracted again; the size is what Word uses to lay it out, in twips
/// (1/1440 inch -- a 16x16 pixel image at 96 dpi is 240x240).
#[derive(Clone, Debug)]
pub struct InlinePicture {
    pub data: Vec<u8>,
    pub width_twips: u16,
    pub height_twips: u16,
}

impl InlinePicture {
    pub fn new(data: impl Into<Vec<u8>>, width_twips: u16, height_twips: u16) -> Self {
        InlinePicture { data: data.into(), width_twips, height_twips }
    }
}

/// The `PICF` + `OfficeArt` wrapper is built from scratch: a 68-byte `PICF`
/// header, an `OfficeArtSpContainer` whose `OfficeArtFOPT` table mirrors what
/// Word writes for an inline picture, then the `OfficeArtFBSE` and the BLIP.
/// Every byte is computed here — the wrapper carries no copied template
/// (`docs/doc.md` §14.31).
const PICTURE_NAME: &str = "picture";

/// Byte offset where the text starts inside the `WordDocument` stream.
const TEXT_AT: usize = 0x800;
/// FIB object size: `FibBase` + `fibRgW97` + `fibRgLw97` + `FibRgFcLcb97` + `cswNew`.
const FIB_LEN: usize = 0x380;
/// A formatting page is one sector; the run count lives in the last byte.
const PAGE: usize = 512;

/// The length of `DopBase`, the part of the `DOP` the reader always sees.
///
/// Only written when a section needs the odd/even header switch; every other
/// field is left at zero, which is what Word fills in for a document that has
/// no `DOP` at all.
const DOP_LEN: usize = 84;

/// One list level as the writer builds it: the marker kind and its template.
///
/// `Bullet` carries the marker character itself (e.g. `•`), `Number` a template
/// whose placeholder is the digit `1` (e.g. `"1."` or `"(1)"`). Word stores
/// the template with a placeholder code point instead of a literal digit; the
/// writer swaps each `1` for `U+0000` when it serialises the level.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Marker {
    Bullet(char),
    Number(&'static str),
}

/// A list a paragraph can point at: one marker per (nested) level.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ListSpec {
    pub levels: Vec<Marker>,
}

impl ListSpec {
    /// A single-level bulleted list drawing `bullet`.
    pub fn bullets(bullet: char) -> Self {
        ListSpec { levels: vec![Marker::Bullet(bullet)] }
    }

    /// A single-level numbered list; `template` must contain one `1` where the
    /// number goes (`"1."`, `"1)"`, `"(1)"`).
    pub fn numbers(template: &'static str) -> Self {
        ListSpec { levels: vec![Marker::Number(template)] }
    }

    /// A list with several nested levels, outermost first.
    pub fn levels(levels: Vec<Marker>) -> Self {
        ListSpec { levels }
    }
}

/// A stretch of text that shares one set of character properties.
#[derive(Clone, Debug, Default)]
pub struct Run {
    pub text: String,
    pub props: CharProps,
    /// An inline picture: the run's text becomes the picture mark (`\x01`) and
    /// its `CHPX` gains `sprmCPicLocation` + `sprmCFSpec`.
    pub picture: Option<InlinePicture>,
}

impl Run {
    pub fn new(text: impl Into<String>) -> Self {
        Run {
            text: text.into(),
            props: CharProps::default(),
            picture: None,
        }
    }

    /// An inline picture; its size is in twips (a 96-dpi pixel is 15 twips).
    pub fn picture(picture: InlinePicture) -> Self {
        Run {
            text: String::from('\u{1}'),
            props: CharProps::default(),
            picture: Some(picture),
        }
    }

    pub fn styled(text: impl Into<String>, props: CharProps) -> Self {
        Run {
            text: text.into(),
            props,
            picture: None,
        }
    }
}

/// One paragraph: one or more runs plus its paragraph properties.
///
/// The paragraph mark is written for you; `text()` splits on `\n` so the common
/// case needs no run bookkeeping at all.
#[derive(Clone, Debug, Default)]
pub struct Paragraph {
    pub runs: Vec<Run>,
    pub props: ParaProps,
    /// The character that ends the paragraph: `\r` for a normal one, `\x07`
    /// for a table cell (and for the row-end mark).
    pub mark: char,
}

impl Paragraph {
    pub fn text(text: impl Into<String>) -> Self {
        Paragraph { mark: '\r', ..Paragraph::raw(text) }
    }

    fn raw(text: impl Into<String>) -> Self {
        Paragraph {
            runs: vec![Run::new(text)],
            props: ParaProps::default(),
            mark: char::from(13),
        }
    }

    pub fn styled(runs: Vec<Run>, props: ParaProps) -> Self {
        Paragraph { runs, props, mark: char::from(13) }
    }

    /// One table cell: the paragraph mark becomes the cell mark (``).
    pub fn cell(runs: Vec<Run>, props: ParaProps) -> Self {
        Paragraph { runs, props, mark: char::from(7) }
    }

    /// The mark that ends a table row: empty text, `fTtp` set, and the column
    /// widths that `TDefTable` carries.
    pub fn row_end(widths: &[i16]) -> Self {
        let props = ParaProps {
            in_table: Some(true),
            ttp: Some(true),
            col_widths: widths.to_vec(),
            ..ParaProps::default()
        };
        Paragraph { runs: Vec::new(), props, mark: char::from(7) }
    }
}

/// Build a `.doc` from plain text, one paragraph per line.
pub fn write_minimal(text: &str) -> Vec<u8> {
    // Both separators are accepted: a caller may hand us text copied out of a
    // Word stream (CR marks) or a plain file (LF).
    let paragraphs: Vec<Paragraph> = text
        .split(['\n', '\r'])
        .filter(|line| !line.is_empty())
        .map(Paragraph::text)
        .collect();
    write_document(&paragraphs)
}

/// Append plain header-story text, one paragraph per carriage return.
/// Make the paragraph runs cover `fc_min..fc_mac` without holes.
fn close_gaps(para_ends: &mut [(u32, u32, ParaProps)], fc_min: u32, fc_mac: u32) {
    if para_ends.is_empty() {
        return;
    }
    para_ends[0].0 = fc_min;
    for i in 1..para_ends.len() {
        if para_ends[i].0 != para_ends[i - 1].1 {
            para_ends[i].0 = para_ends[i - 1].1;
        }
    }
    let last = para_ends.len() - 1;
    if para_ends[last].1 < fc_mac {
        para_ends[last].1 = fc_mac;
    }
}

fn push_story(
    text: &str,
    utf16: &mut Vec<u8>,
    spans: &mut Vec<(u32, u32, CharProps)>,
    para_ends: &mut Vec<(u32, u32, ParaProps)>,
) {
    let mut para_start = TEXT_AT as u32 + utf16.len() as u32;
    for ch in text.chars() {
        let start = TEXT_AT as u32 + utf16.len() as u32;
        utf16.extend_from_slice(&(ch as u16).to_le_bytes());
        let end = TEXT_AT as u32 + utf16.len() as u32;
        // Field characters are not text: Word only treats 0x13/0x14/0x15 as
        // field begin/separator/end when `sprmCFSpec` marks them special
        // (`docs/doc.md` §14.12).
        let props = if is_field_character(ch) {
            CharProps { spec: Some(true), ..CharProps::default() }
        } else {
            CharProps::default()
        };
        spans.push((start, end, props));
        if ch == '\r' {
            para_ends.push((para_start, end, ParaProps::default()));
            para_start = end;
        }
    }
}

/// The `flt` code Word stores for a field, from the first word of its
/// instruction. Unknown instructions get zero, which Word reports as an empty
/// field but still shows the cached result for.
///
/// The numbers are [MS-DOC] §2.9.90 `flt`, and were checked against Word 2016
/// itself: `tools/tmp_fieldtypes.ps1` asks Word to insert one field of every
/// `wdField*` type and prints the `Field.Type` it reports, which matches this
/// table for every instruction both lists. The values that look surprising are
/// the ones the earlier hand-written table got wrong: `IF` is 7 (not 8, which is
/// `INDEX`), `STYLEREF` is 10 (not 90, which is `LISTNUM`), `INCLUDETEXT` is 68
/// (79 is `AUTOTEXT`), and the `AUTONUM` family is 52/53/54
/// (`AUTONUMOUT`/`AUTONUMLGL`/`AUTONUM`).
///
/// A handful of codes Word writes are not in the published table (`XE` 4, `TC`
/// 9, `RD` 11, `TA` 74, `PRIVATE` 77, `DISPLAYNFC` 86, `CITATION` 96); Word
/// reports those types back, so they are listed too.
fn field_type_code(instruction: &[char]) -> u8 {
    let word: String = instruction
        .iter()
        .take_while(|ch| !is_field_character(**ch))
        .take(16)
        .collect::<String>()
        .split_whitespace()
        .next()
        .unwrap_or("")
        .to_uppercase();
    match word.as_str() {
        "REF" => 3,
        "XE" => 4,
        "FTNREF" => 5,
        "SET" => 6,
        "IF" => 7,
        "INDEX" => 8,
        "TC" => 9,
        "STYLEREF" => 10,
        "RD" => 11,
        "SEQ" => 12,
        "TOC" => 13,
        "INFO" => 14,
        "TITLE" => 15,
        "SUBJECT" => 16,
        "AUTHOR" => 17,
        "KEYWORDS" => 18,
        "COMMENTS" => 19,
        "LASTSAVEDBY" => 20,
        "CREATEDATE" => 21,
        "SAVEDATE" => 22,
        "PRINTDATE" => 23,
        "REVNUM" => 24,
        "EDITTIME" => 25,
        "NUMPAGES" => 26,
        "NUMWORDS" => 27,
        "NUMCHARS" => 28,
        "FILENAME" => 29,
        "TEMPLATE" => 30,
        "DATE" => 31,
        "TIME" => 32,
        "PAGE" => 33,
        "=" => 34,
        "QUOTE" => 35,
        "INCLUDE" => 36,
        "PAGEREF" => 37,
        "ASK" => 38,
        "FILLIN" => 39,
        "DATA" => 40,
        "NEXT" => 41,
        "NEXTIF" => 42,
        "SKIPIF" => 43,
        "MERGEREC" => 44,
        "DDE" => 45,
        "DDEAUTO" => 46,
        "GLOSSARY" => 47,
        "PRINT" => 48,
        "EQ" => 49,
        "GOTOBUTTON" => 50,
        "MACROBUTTON" => 51,
        "AUTONUMOUT" => 52,
        "AUTONUMLGL" => 53,
        "AUTONUM" => 54,
        "IMPORT" => 55,
        "LINK" => 56,
        "SYMBOL" => 57,
        "EMBED" => 58,
        "MERGEFIELD" => 59,
        "USERNAME" => 60,
        "USERINITIALS" => 61,
        "USERADDRESS" => 62,
        "BARCODE" => 63,
        "DOCVARIABLE" => 64,
        "SECTION" => 65,
        "SECTIONPAGES" => 66,
        "INCLUDEPICTURE" => 67,
        "INCLUDETEXT" => 68,
        "FILESIZE" => 69,
        "FORMTEXT" => 70,
        "FORMCHECKBOX" => 71,
        "NOTEREF" => 72,
        "TOA" => 73,
        "TA" => 74,
        "MERGESEQ" => 75,
        "PRIVATE" => 77,
        "AUTOTEXT" => 79,
        "COMPARE" => 80,
        "ADDIN" => 81,
        "FORMDROPDOWN" => 83,
        "ADVANCE" => 84,
        "DOCPROPERTY" => 85,
        "DISPLAYNFC" => 86,
        "CONTROL" => 87,
        "HYPERLINK" => 88,
        "AUTOTEXTLIST" => 89,
        "LISTNUM" => 90,
        "HTMLCONTROL" => 91,
        "BIDIOUTLINE" => 92,
        "ADDRESSBLOCK" => 93,
        "GREETINGLINE" => 94,
        "SHAPE" => 95,
        "CITATION" => 96,
        _ => 0,
    }
}

/// The characters that bracket a field: begin, separator, end.
fn is_field_character(ch: char) -> bool {
    matches!(ch, '\u{13}' | '\u{14}' | '\u{15}')
}

/// A character that Word stores with `sprmCFSpec` set: field brackets plus the
/// footnote and comment reference marks (`0x02` and `0x05`). `PlcfandRef`
/// requires every comment anchor to be a special character, so the mark has to
/// carry that flag or Word rejects the file.
fn is_special_character(ch: char) -> bool {
    is_field_character(ch) || matches!(ch, '\u{2}' | '\u{5}')
}

/// A field as it sits in the text stream: `code` between begin and separator,
/// `cached` as the result Word shows until the field is updated.
pub fn field(code: &str, cached: &str) -> String {
    format!("\u{13} {code} \u{14}{cached}\u{15}")
}

/// The `PAGE` field: the page number, showing `cached` until Word updates it.
pub fn page_field(cached: &str) -> String {
    field("PAGE", cached)
}

/// The `NUMPAGES` field: the number of pages in the document.
pub fn numpages_field(cached: &str) -> String {
    field("NUMPAGES", cached)
}

/// A table of contents: the `TOC` field with `entries` as its cached result.
///
/// The field has to span paragraphs -- the switch sits in the first one and the
/// closing `\u{15}` in the last -- so this returns the paragraphs to append.
pub fn table_of_contents(entries: &[&str]) -> Vec<Paragraph> {
    // `\o "1-3"` takes heading levels one to three, `\h` makes the entries into
    // hyperlinks.
    let switch = "TOC \\o \"1-3\" \\h";
    let mut paragraphs = Vec::new();
    for (index, entry) in entries.iter().enumerate() {
        let mut text = String::new();
        if index == 0 {
            text.push('\u{13}');
            text.push(' ');
            text.push_str(switch);
            text.push(' ');
            text.push('\u{14}');
        }
        text.push_str(entry);
        if index + 1 == entries.len() {
            text.push('\u{15}');
        }
        paragraphs.push(Paragraph::text(&text));
    }
    if paragraphs.is_empty() {
        paragraphs.push(Paragraph::text("\u{13} TOC \u{14}\u{15}"));
    }
    paragraphs
}

/// One cached table-of-contents entry: the text the entry shows, the page
/// number Word would compute for it, and the bookmark it jumps to.
#[derive(Clone, Copy, Debug)]
pub struct TocEntry<'a> {
    pub text: &'a str,
    pub page: u32,
    pub bookmark: Option<&'a str>,
    /// `0` for a level-one heading, `1` for level two, and so on.
    pub level: u8,
}

impl<'a> TocEntry<'a> {
    pub fn new(text: &'a str, page: u32) -> Self {
        TocEntry { text, page, bookmark: None, level: 0 }
    }

    /// Indent the entry one step per level (`240` twips each, like Word).
    pub fn level(mut self, level: u8) -> Self {
        self.level = level;
        self
    }

    /// The bookmark the entry jumps to; without one the entry points at a
    /// `_Toc…` name that no bookmark defines, and Word still shows the text.
    pub fn bookmark(mut self, bookmark: &'a str) -> Self {
        self.bookmark = Some(bookmark);
        self
    }
}

/// Right-aligned tab stop for a table-of-contents entry: A4 width minus the
/// default 1800-twip margins.
const TOC_TAB: i16 = 8306;

/// A table of contents **with its cached entries**, so Word shows the list the
/// moment the file opens (F9 rebuilds it from the headings).
///
/// Each entry is a `HYPERLINK \l` field whose result is the text, a tab, and a
/// nested `PAGEREF` field carrying the page number — the same nesting Word
/// writes, which also exercises the nested-field path (`docs/doc.md` §14.14.2).
pub fn table_of_contents_with(entries: &[TocEntry<'_>]) -> Vec<Paragraph> {
    // `\o "1-3"` takes heading levels one to three, `\h` makes the entries
    // hyperlinks.
    let switch = "TOC \\o \"1-3\" \\h";
    let mut paragraphs = Vec::new();
    for (index, entry) in entries.iter().enumerate() {
        let generated;
        let bookmark = match entry.bookmark {
            Some(name) => name,
            None => {
                generated = format!("_Toc{}", 90_000_001 + index);
                &generated
            }
        };
        let mut text = String::new();
        if index == 0 {
            text.push('\u{13}');
            text.push(' ');
            text.push_str(switch);
            text.push(' ');
            text.push('\u{14}');
        }
        // `{ HYPERLINK \l "bookmark" }text<TAB>{ PAGEREF bookmark \h }page`
        text.push('\u{13}');
        text.push_str(&format!(" HYPERLINK \\l \"{bookmark}\" "));
        text.push('\u{14}');
        text.push_str(entry.text);
        text.push('\t');
        text.push('\u{13}');
        text.push_str(&format!(" PAGEREF {bookmark} \\h "));
        text.push('\u{14}');
        text.push_str(&entry.page.to_string());
        text.push('\u{15}');
        text.push('\u{15}');
        if index + 1 == entries.len() {
            text.push('\u{15}');
        }
        let mut paragraph = Paragraph::text(&text);
        paragraph.props.tabs =
            vec![TabStop::new(TOC_TAB, TabAlignment::Right).leader(TabLeader::Dots)];
        paragraph.props.dxa_left = Some(i16::from(entry.level) * 240);
        paragraphs.push(paragraph);
    }
    if paragraphs.is_empty() {
        paragraphs.push(Paragraph::text("\u{13} TOC \u{14}\u{15}"));
    }
    paragraphs
}

/// A `HYPERLINK` field: `text` shows as a clickable link to `url` until Word
/// refreshes it.
///
/// Word turns this field into a real hyperlink when the document is opened, so
/// `Hyperlinks.Count` picks it up without any extra structure -- unlike `.xls`,
/// where a link is a separate `HLINK` record (`docs/doc.md` §14.14).
pub fn hyperlink(url: &str, text: &str) -> String {
    field(&format!("HYPERLINK \"{url}\""), text)
}

/// A jump inside the document: Word's `HYPERLINK` field with the `\l` switch.
///
/// The target is a bookmark name, so this only makes sense when the document
/// also carries a matching [`BookmarkSpec`]; Word shows the field's result text
/// and jumps to the bookmark when it is clicked.
pub fn hyperlink_to(bookmark: &str, text: &str) -> String {
    // `\l` is the switch, the quotes keep names with spaces intact.
    field(&format!("HYPERLINK \\l \"{}\"", bookmark), text)
}

/// Split the runs so every special character gets a run of its own, marked
/// with `sprmCFSpec`. `lay_out` copies a paragraph's runs as they came in, so a
/// run can cover "Page " plus the field begin; Word only recognises the field,
/// footnote or comment mark when the character itself is special.
fn split_special_characters(
    spans: Vec<(u32, u32, CharProps)>,
    utf16: &[u8],
) -> Vec<(u32, u32, CharProps)> {
    let char_at = |fc: u32| -> char {
        let at = (fc - TEXT_AT as u32) as usize;
        let unit = u16::from_le_bytes([utf16[at], utf16[at + 1]]);
        char::from_u32(u32::from(unit)).unwrap_or('\u{0}')
    };
    let mut out = Vec::with_capacity(spans.len());
    for (start, end, props) in spans {
        let mut at = start;
        while at < end {
            let field = is_special_character(char_at(at));
            let mut stop = at + 2;
            while stop < end && is_special_character(char_at(stop)) == field {
                stop += 2;
            }
            let mut props = props.clone();
            if field {
                props.spec = Some(true);
                // Word's own files put `sprmCPicLocation` = 0 on the field
                // *begin* character only; putting it on the separator makes
                // Word read the separator as a picture mark and merge the
                // cached result back into the field code.
                if char_at(at) == '\u{13}' {
                    props.pic_location = Some(0);
                }
            }
            out.push((at, stop.min(end), props));
            at = stop;
        }
    }
    out
}

/// Lay `paragraphs` out in the text stream, recording runs and paragraph marks.
fn lay_out(
    paragraphs: &[Paragraph],
    utf16: &mut Vec<u8>,
    spans: &mut Vec<(u32, u32, CharProps)>,
    para_ends: &mut Vec<(u32, u32, ParaProps)>,
    next_picture: &mut usize,
    picture_offsets: &[u32],
) {
    for paragraph in paragraphs {
        let para_start = TEXT_AT as u32 + utf16.len() as u32;
        let mut runs: Vec<(u32, u32, CharProps)> = Vec::new();
        for run in &paragraph.runs {
            let start = TEXT_AT as u32 + utf16.len() as u32;
            for ch in run.text.chars() {
                utf16.extend_from_slice(&(ch as u16).to_le_bytes());
            }
            let mut props = run.props.clone();
            if run.picture.is_some() {
                props.pic_location = Some(picture_offsets[*next_picture]);
                props.spec = Some(true);
                *next_picture += 1;
            }
            runs.push((start, TEXT_AT as u32 + utf16.len() as u32, props));
        }
        if runs.is_empty() {
            runs.push((
                TEXT_AT as u32 + utf16.len() as u32,
                TEXT_AT as u32 + utf16.len() as u32,
                CharProps::default(),
            ));
        }
        // The paragraph mark belongs to the last run.
        utf16.extend_from_slice(&(paragraph.mark as u16).to_le_bytes());
        let end = TEXT_AT as u32 + utf16.len() as u32;
        if let Some(last) = runs.last_mut() {
            last.1 = end;
        }
        spans.extend(runs);
        para_ends.push((para_start, end, paragraph.props.clone()));
    }
}

/// A page header and footer, laid out with the same paragraph model as the body.
///
/// Word keeps both in the "header subdocument": their text follows the body
/// text in the same stream and `PlcfHdd` records where each slot starts
/// (`docs/doc.md` section 8). Only the odd-page slots are filled, which is what
/// Word shows when "different first page" and "different odd and even" are off.
#[derive(Clone, Debug, Default)]
pub struct HeaderFooter<'a> {
    pub header: &'a [Paragraph],
    pub footer: &'a [Paragraph],
}

/// The character that stands for a footnote reference mark.
///
/// Word stores the mark as `0x02` when the note is auto-numbered; the number
/// itself is computed at layout time, so documents that autosave a drawn number
/// still carry `0x02` in the text stream.
pub const FOOTNOTE_MARK: char = '\u{2}';

/// The mark a caller puts where an *endnote* is referenced.
///
/// Word stores both kinds with the same `0x02` character and tells them apart
/// only by which PLC lists the position, so the writer needs a different
/// character in the source text to know which list a mark belongs to. It is
/// rewritten to `0x02` before the text stream is laid out, so the file never
/// contains this character (`samples/ms/both.doc`, written by Word, holds a
/// footnote and an endnote and shows `0x02` twice).
pub const ENDNOTE_MARK: char = '\u{5}';

/// The mark a caller puts where a *comment* anchors.
///
/// Word stores a comment's reference mark as `0x05` in both the main text and
/// the annotation story. The writer needs a character that no other story uses
/// in the source text, so a comment is written as `0x06` and rewritten to `0x05`
/// before the text stream is laid out. This is distinct from [`ENDNOTE_MARK`],
/// which is `0x05` in the source and becomes the `0x02` footnote mark.
pub const COMMENT_MARK: char = '\u{6}';

/// The character Word stores for a comment reference in the text stream
/// (`0x05`), which a [`COMMENT_MARK`] becomes once the text is laid out.
const COMMENT_REF_MARK: char = '\u{5}';

/// One Word comment: the author, their initials and the text.
///
/// The author name is needed even though `ATRDPre10` stores only the initials:
/// Word requires a `GrpXstAtnOwners` table of author names whenever a document
/// has comments (`docs/doc.md` §14.16), and each comment's `ATRDPre10.ibst`
/// indexes it.
#[derive(Clone, Copy, Debug)]
pub struct CommentSpec {
    /// The author's full name, as Word shows it in the review pane.
    pub author: &'static str,
    /// The author's initials, stored in the comment's `ATRDPre10`.
    pub initials: &'static str,
    /// The comment text. Multiple paragraphs are separated by `\r`.
    pub text: &'static str,
}

/// A named range in the main text, written into `SttbfBkmk` (pair 21) plus the
/// two PLCs `PlcfBkf` (22) and `PlcfBkl` (23).
///
/// Bookmarks are pure CP ranges: unlike footnotes and comments they put no
/// character in the text, so a document that has them is byte-identical to one
/// that does not apart from the three tables (`docs/doc.md` §14.18).
/// One paragraph style in the style sheet.
///
/// The style sheet is the array of styles Word shows in the style gallery; a
/// paragraph joins one through [`ParaProps::style_id`], which is the style's
/// index in the `Documents::styles` array. Writing no styles leaves the sheet
/// with the single unnamed `Normal` style the writer has always emitted.
#[derive(Clone, Debug)]
pub struct StyleSpec<'a> {
    /// The name Word shows in the style pane, for example `Heading 1`.
    pub name: &'a str,
    /// The style this one inherits from, as an index into the same array; the
    /// caller-written properties win over the inherited ones.
    pub based_on: Option<u16>,
    /// A character style (`stk` 2) instead of a paragraph style (`stk` 1).
    /// A run joins one through [`CharProps::style_id`]; a character style has
    /// no paragraph properties and never becomes a paragraph's default.
    pub character: bool,
    /// Paragraph properties the style carries (`sprmP*`). Unused, and not
    /// written, for a character style.
    pub para: ParaProps,
    /// Character properties the style carries (`sprmC*`).
    pub char_props: CharProps,
}

impl<'a> StyleSpec<'a> {
    /// A style with a name and nothing else: it only groups paragraphs.
    pub fn new(name: &'a str) -> Self {
        StyleSpec {
            name,
            based_on: None,
            character: false,
            para: ParaProps::default(),
            char_props: CharProps::default(),
        }
    }

    /// A character style: runs join it through [`CharProps::style_id`], and it
    /// carries only character properties. Word lists it under "Character
    /// styles" and appends " Char" to built-in names it mirrors.
    pub fn character(name: &'a str) -> Self {
        StyleSpec {
            name,
            based_on: None,
            character: true,
            para: ParaProps::default(),
            char_props: CharProps::default(),
        }
    }

    /// The paragraph properties the style carries.
    pub fn para(mut self, para: ParaProps) -> Self {
        self.para = para;
        self
    }

    /// The character properties the style carries.
    pub fn char_props(mut self, char_props: CharProps) -> Self {
        self.char_props = char_props;
        self
    }

    /// Inherit from the style at `istd`.
    pub fn based_on(mut self, istd: u16) -> Self {
        self.based_on = Some(istd);
        self
    }
}

#[derive(Clone, Copy, Debug)]
pub struct BookmarkSpec<'a> {
    /// The name Word shows in Insert > Bookmark. Must be unique.
    pub name: &'a str,
    /// The paragraph index (0-based, in the same order as `Paragraph`s) the
    /// bookmark starts in, and the column offset inside that paragraph.
    pub start: (usize, usize),
    /// The paragraph index and column offset the bookmark ends in. The end is
    /// exclusive: `start == end` makes a zero-length (collapsed) bookmark.
    pub end: (usize, usize),
}

/// Build a `.doc` from paragraphs that carry character and paragraph properties.
pub fn write_document(paragraphs: &[Paragraph]) -> Vec<u8> {
    write_document_with(paragraphs, &HeaderFooter::default())
}

/// One section of a document: its paragraphs and the page it prints on.
///
/// A document made of several sections carries a section mark (`U+000C`) after
/// the last paragraph of every section but the last, and the `PlcfSed` lists one
/// character position per section boundary plus one per `SEPX`. Word's own
/// `samples/ms/sections2.doc` reads `[0, 19, 40]` for a two-section document
/// whose first section ends in `"Portrait section.\r\u{0c}"`.
#[derive(Clone, Copy, Debug, Default)]
pub struct SectionSpec<'a> {
    /// The section's body paragraphs.
    pub paragraphs: &'a [Paragraph],
    /// The page this section prints on, or `None` for the writer's default.
    pub page: Option<PageSetup>,
}

impl<'a> SectionSpec<'a> {
    pub fn new(paragraphs: &'a [Paragraph]) -> Self {
        SectionSpec { paragraphs, page: None }
    }

    pub fn page(mut self, page: PageSetup) -> Self {
        self.page = Some(page);
        self
    }
}

/// The page every section uses when the caller names none.
const DEFAULT_PAGE: PageSetup = PageSetup {
    width: 12240,
    height: 15840,
    left: 1800,
    right: 1800,
    top: None,
    bottom: None,
    columns: None,
    border: None,
    start: crate::SectionStart::NewPage,
};

/// The property body of one `SEPX`: the page size and margins that Word reads
/// back as `PageSetup`, in the order Word writes them.
fn sepx_body(page: PageSetup, title_page: bool) -> Vec<u8> {
    let mut sepx: Vec<u8> = Vec::new();
    // `sprmSBkc`: how the section begins. Word leaves it out for a new page,
    // which is what every section does unless told otherwise.
    if page.start != crate::SectionStart::NewPage {
        push_sprm(&mut sepx, 0x3009, &[page.start.code()]);
    }
    // Sprms go in ascending order, as Word writes them. `sprmSFTitlePage` is a
    // one-byte boolean that makes the section use the first-page header pair.
    if title_page {
        push_sprm(&mut sepx, 0x300A, &[1]); // sprmSFTitlePage
    }
    // `sprmSBOrientation` carries the paper's orientation on its own: Word
    // reports a section as landscape from this byte even though the page size
    // is what actually decides the layout (`samples/ms/sections2.doc` section 1
    // writes `2` here and `PageSetup.Orientation` reads back as `wdOrientLandscape`).
    if page.width > page.height {
        push_sprm(&mut sepx, 0x301D, &[2]);
    }
    push_sprm(&mut sepx, 0xB01F, &page.width.to_le_bytes()); // sprmSXaPage
    push_sprm(&mut sepx, 0xB020, &page.height.to_le_bytes()); // sprmSYaPage
    push_sprm(&mut sepx, 0xB021, &page.left.to_le_bytes()); // sprmSDxaLeft
    push_sprm(&mut sepx, 0xB022, &page.right.to_le_bytes()); // sprmSDxaRight
    if let Some(top) = page.top {
        push_sprm(&mut sepx, 0x9023, &top.to_le_bytes()); // sprmSDyaTop
    }
    if let Some(bottom) = page.bottom {
        push_sprm(&mut sepx, 0x9024, &bottom.to_le_bytes()); // sprmSDyaBottom
    }
    if let Some(border) = page.border {
        // `sprmSPgbBrcTop` 0xD234 .. `sprmSPgbBrcRight` 0xD237, eight-byte
        // `Brc`s with their own length byte, then the Word 6/95 `Brc80` twins.
        for (sprm, twin, edge) in [
            (0xD234, 0x702B, border.top),
            (0xD235, 0x702C, border.left),
            (0xD236, 0x702D, border.bottom),
            (0xD237, 0x702E, border.right),
        ] {
            if let Some(edge) = edge {
                push_border(&mut sepx, sprm, twin, edge);
            }
        }
    }
    if let Some(columns) = page.columns.filter(|c| c.count > 1) {
        // Word appends the column sprms after the paper ones. `sprmSCcolumns`
        // stores the count one less than it is.
        push_sprm(&mut sepx, 0x500B, &u16::from(columns.count - 1).to_le_bytes());
        if columns.widths.is_some() {
            push_sprm(&mut sepx, 0x3005, &[0]); // sprmSFEvenlySpaced false
        }
        push_sprm(&mut sepx, 0x900C, &columns.spacing.to_le_bytes()); // sprmSDxaColumns
        if let Some(widths) = columns.widths {
            // One `sprmSDxaColWidth` per column and the gap that follows all
            // but the last one.
            for (index, width) in widths.iter().take(usize::from(columns.count)).enumerate() {
                let mut operand = [0u8; 3];
                operand[0] = index as u8;
                operand[1..].copy_from_slice(&(*width as u16).to_le_bytes());
                push_sprm(&mut sepx, 0xF203, &operand);
                if index + 1 < usize::from(columns.count) {
                    let mut gap = [0u8; 3];
                    gap[0] = index as u8;
                    gap[1..].copy_from_slice(&columns.spacing.to_le_bytes());
                    push_sprm(&mut sepx, 0xF204, &gap);
                }
            }
        }
        push_sprm(&mut sepx, 0x3019, &[u8::from(columns.line_between)]); // sprmSLBetween
    }
    sepx
}

/// The three stories a `.doc` can carry, in one value.
///
/// They are bundled because the text stream holds them back to back in a fixed
/// order, so writing them one function at a time would let a caller produce a
/// file whose counts disagree with its PLCs.
#[derive(Clone, Debug, Default)]
pub struct Documents<'a> {
    /// Header and footer paragraphs: the ones every page uses.
    pub header: &'a [Paragraph],
    pub footer: &'a [Paragraph],
    /// Header and footer for the first page, when the section asks for a
    /// different one (Word's "Different first page").
    pub first_header: &'a [Paragraph],
    pub first_footer: &'a [Paragraph],
    /// Header and footer for even-numbered pages (Word's "Different odd and
    /// even pages").
    pub even_header: &'a [Paragraph],
    pub even_footer: &'a [Paragraph],
    /// Each footnote's own paragraphs, in the order their marks appear.
    pub notes: &'a [Vec<Paragraph>],
    /// How each footnote is marked, parallel to `notes`: `None` lets Word
    /// number the note itself, `Some(mark)` uses a custom reference mark such
    /// as `*` or a dagger. A short or empty slice counts as all `None`.
    ///
    /// A custom mark is written as the literal character in both the body text
    /// and the footnote story, and its `FRD` has `fAuto = 0`
    /// (`samples/ms/footnote-custom.doc`, written by Word, reads back `*` as a
    /// custom note and a second note as auto-numbered).
    pub note_marks: &'a [Option<char>],
    /// Give the endnotes custom reference marks, parallel to `endnotes`.
    ///
    /// Same rules as [`Documents::note_marks`]: the literal character goes in
    /// the body and at the head of the note's story, and the note's `FRD` has
    /// `fAuto = 0`.
    pub endnote_marks: &'a [Option<char>],
    /// Each endnote's own paragraphs, in the order their marks appear.
    ///
    /// Endnotes use the same `0x02` mark as footnotes: only the PLC pair and
    /// the `ccpEdn` count tell the two apart, so a document may carry both as
    /// long as each mark is matched by one note in the story its kind belongs
    /// to. The text stream order decides the counts, so endnotes always come
    /// after the header story.
    pub endnotes: &'a [Vec<Paragraph>],
    /// The page the section is printed on, or `None` for the writer's default
    /// (A4 with 1800-twip side margins).
    pub page: Option<PageSetup>,
    /// The sections, when the document has more than one. Empty means "one
    /// section, made of the body paragraphs and `page`".
    pub sections: &'a [SectionSpec<'a>],
    /// The list definitions. A paragraph joins one with
    /// `sprmPIlfo`/`sprmPIlvl` in its `ParaProps`: the `ilfo` is the one-based
    /// index into this slice, the `ilvl` the level. Empty means "no lists".
    pub lists: &'a [ListSpec],
    /// The Word comments. Each one anchors at a [`COMMENT_MARK`] the caller left
    /// in the body text, in the same order. Empty means "no comments".
    pub comments: &'a [CommentSpec],
    /// The document metadata shown in File > Properties. `None` writes no
    /// `\x05SummaryInformation` stream at all.
    pub summary: Option<office_oleps::Summary>,
    /// Company, manager and the per-application counts. `None` writes no
    /// `\x05DocumentSummaryInformation` stream.
    pub doc_summary: Option<office_oleps::DocSummary>,
    /// Named ranges in the main text (Word's Insert > Bookmark). Each one
    /// resolves `start`/`end` to a character offset in the body text.
    pub bookmarks: &'a [BookmarkSpec<'a>],
    /// The style sheet. Empty keeps the built-in one-style sheet (`Normal`).
    pub styles: &'a [StyleSpec<'a>],
}

impl<'a> Documents<'a> {
    pub fn new(header: &'a [Paragraph], footer: &'a [Paragraph]) -> Self {
        Documents {
            header,
            footer,
            first_header: &[],
            first_footer: &[],
            even_header: &[],
            even_footer: &[],
            notes: &[],
            note_marks: &[],
            endnotes: &[],
            endnote_marks: &[],
            page: None,
            sections: &[],
            lists: &[],
            comments: &[],
            bookmarks: &[],
            styles: &[],
            summary: None,
            doc_summary: None,
        }
    }

    /// Replace the style sheet. A paragraph's `style_id` indexes this array.
    pub fn styles(mut self, styles: &'a [StyleSpec<'a>]) -> Self {
        self.styles = styles;
        self
    }

    /// Add bookmarks: named character ranges in the body text.
    pub fn bookmarks(mut self, bookmarks: &'a [BookmarkSpec<'a>]) -> Self {
        self.bookmarks = bookmarks;
        self
    }

    /// Give the document File > Properties metadata.
    pub fn summary(mut self, summary: office_oleps::Summary) -> Self {
        self.summary = Some(summary);
        self
    }

    /// Give the document the company/manager property set.
    pub fn doc_summary(mut self, doc_summary: office_oleps::DocSummary) -> Self {
        self.doc_summary = Some(doc_summary);
        self
    }

    /// Give the document list definitions; a paragraph's `ilfo`/`ilvl` join one.
    pub fn lists(mut self, lists: &'a [ListSpec]) -> Self {
        self.lists = lists;
        self
    }

    /// Attach Word comments; each anchors at a [`COMMENT_MARK`] in the body.
    pub fn comments(mut self, comments: &'a [CommentSpec]) -> Self {
        self.comments = comments;
        self
    }

    pub fn notes(mut self, notes: &'a [Vec<Paragraph>]) -> Self {
        self.notes = notes;
        self
    }

    /// Give the footnotes custom reference marks, parallel to `notes`.
    pub fn note_marks(mut self, marks: &'a [Option<char>]) -> Self {
        self.note_marks = marks;
        self
    }

    /// Give the endnotes custom reference marks, parallel to `endnotes`.
    pub fn endnote_marks(mut self, marks: &'a [Option<char>]) -> Self {
        self.endnote_marks = marks;
        self
    }

    pub fn endnotes(mut self, endnotes: &'a [Vec<Paragraph>]) -> Self {
        self.endnotes = endnotes;
        self
    }

    pub fn page_setup(mut self, page: PageSetup) -> Self {
        self.page = Some(page);
        self
    }

    /// Print the document in several sections, each with its own page setup.
    ///
    /// This replaces the body paragraphs: `paragraphs` becomes unused, and the
    /// section list decides the text. Headers, footers, footnotes and endnotes
    /// still work as usual and belong to the document, not to a section.
    pub fn sections(mut self, sections: &'a [SectionSpec<'a>]) -> Self {
        self.sections = sections;
        self
    }

    /// Use a different header and footer on the first page.
    ///
    /// Word stores this as `sprmSFTitlePage` in the section properties, so the
    /// section has to be written with that sprm for the first-page slots of
    /// `PlcfHdd` to be read at all.
    pub fn first_page(
        mut self,
        header: &'a [Paragraph],
        footer: &'a [Paragraph],
    ) -> Self {
        self.first_header = header;
        self.first_footer = footer;
        self
    }

    /// Use a different header and footer on even-numbered pages.
    ///
    /// The switch for this one is not a section property but the document-wide
    /// `fFacingPages` bit in the `DOP`, so the writer has to emit a `DOP` for
    /// it to take effect.
    pub fn even_pages(
        mut self,
        header: &'a [Paragraph],
        footer: &'a [Paragraph],
    ) -> Self {
        self.even_header = header;
        self.even_footer = footer;
        self
    }
}

pub use crate::PageSetup;

/// Build a `.doc` with a repeating header and/or footer.
pub fn write_document_with(paragraphs: &[Paragraph], extras: &HeaderFooter<'_>) -> Vec<u8> {
    write_document_and(paragraphs, &Documents::new(extras.header, extras.footer))
}

/// Build a `.doc` with a header, a footer and footnotes in one call.
pub fn write_document_and(paragraphs: &[Paragraph], extras: &Documents<'_>) -> Vec<u8> {
    // Slot order, measured on Word's own files: even-page header, the header
    // every page uses, even-page footer, the footer every page uses, then the
    // first page's pair. Only the pairs the caller filled in are offered: a
    // slot that is `None` stays empty, and its flag is not set.
    let mut slots: [Option<&[Paragraph]>; 6] = [None; 6];
    if !extras.even_header.is_empty() || !extras.even_footer.is_empty() {
        slots[0] = Some(extras.even_header);
        slots[2] = Some(extras.even_footer);
    }
    slots[1] = Some(extras.header);
    slots[3] = Some(extras.footer);
    if !extras.first_header.is_empty() || !extras.first_footer.is_empty() {
        slots[4] = Some(extras.first_header);
        slots[5] = Some(extras.first_footer);
    }
    write_document_all_with(
        paragraphs,
        &slots,
        extras.notes,
        extras.note_marks,
        extras.endnotes,
        extras.endnote_marks,
        extras.page,
        extras.lists,
        extras.comments,
        extras.bookmarks,
        extras.styles,
        extras.summary.clone(),
        extras.doc_summary.clone(),
    )
}

/// The stories of a `.doc`, in the order they appear in the text stream.
///
/// The reader finds a story by walking the `ccp*` counts in `fibRgLw97`, so the
/// stream order *is* the contract: body, footnotes, header, macros, annotations,
/// endnotes, textboxes. Only the first three are written here.
struct Builder<'a> {
    paragraphs: &'a [Paragraph],
    slots: &'a [Option<&'a [Paragraph]>; 6],
    notes: &'a [Vec<Paragraph>],
    /// Custom reference marks, parallel to `notes` (`None` per auto-numbered note).
    note_marks: &'a [Option<char>],
    endnotes: &'a [Vec<Paragraph>],
    /// Custom reference marks, parallel to `endnotes`.
    endnote_marks: &'a [Option<char>],
    page: Option<PageSetup>,
    /// The sections, empty for a one-section document.
    sections: &'a [SectionSpec<'a>],
    /// The list definitions (`PlfLst`) and their overrides (`PlfLfo`).
    lists: &'a [ListSpec],
    /// The Word comments and the author table they index.
    comments: &'a [CommentSpec],
    /// File > Properties metadata, and the company/manager set.
    summary: Option<office_oleps::Summary>,
    doc_summary: Option<office_oleps::DocSummary>,
    /// Named character ranges in the body text.
    bookmarks: &'a [BookmarkSpec<'a>],
    /// The style sheet, empty for the built-in `Normal`-only one.
    styles: &'a [StyleSpec<'a>],
    /// `sprmSFTitlePage`: the section uses the first-page header pair.
    title_page: bool,
    /// `DOP.fFacingPages`: even pages get their own header pair.
    facing_pages: bool,
}

/// Build a `.doc` placing paragraphs into arbitrary header-story slots, which
/// is only useful for probing which slot Word shows as the header.
pub fn write_document_slots(
    paragraphs: &[Paragraph],
    slots: &[Option<&[Paragraph]>; 6],
) -> Vec<u8> {
    write_document_all(paragraphs, slots, &[], &[])
}

/// Build a `.doc` with footnotes.
///
/// `documents.notes` holds each note's own paragraphs, in the order their
/// reference marks appear in `paragraphs` (marks are `Run`s whose text is
/// [`FOOTNOTE_MARK`]).
pub fn write_document_with_footnotes(
    paragraphs: &[Paragraph],
    documents: &Documents<'_>,
) -> Vec<u8> {
    write_document_and(paragraphs, documents)
}

/// The one entry point that knows about every story.
pub fn write_document_full(
    paragraphs: &[Paragraph],
    slots: &[Option<&[Paragraph]>; 6],
    notes: &[Vec<Paragraph>],
) -> Vec<u8> {
    write_document_all(paragraphs, slots, notes, &[])
}

/// The entry point that also knows about endnotes.
pub fn write_document_all(
    paragraphs: &[Paragraph],
    slots: &[Option<&[Paragraph]>; 6],
    notes: &[Vec<Paragraph>],
    endnotes: &[Vec<Paragraph>],
) -> Vec<u8> {
    write_document_all_with(
        paragraphs, slots, notes, &[], endnotes, &[], None, &[], &[], &[], &[], None, None,
    )
}

/// Write a document in several sections, each with its own page setup.
///
/// The sections follow one another in the text, closed by a section mark, and
/// each gets its own `SEPX`, so Word shows them as separate sections with
/// their own paper size and orientation.
pub fn write_document_sections(sections: &[SectionSpec<'_>]) -> Vec<u8> {
    let slots: [Option<&[Paragraph]>; 6] = [None; 6];
    write_document_sections_all(sections, &slots, &[], &[])
}

/// [`write_document_sections`] with header slots, footnotes and endnotes.
pub fn write_document_sections_all(
    sections: &[SectionSpec<'_>],
    slots: &[Option<&[Paragraph]>; 6],
    notes: &[Vec<Paragraph>],
    endnotes: &[Vec<Paragraph>],
) -> Vec<u8> {
    let title_page = slots[4].is_some() || slots[5].is_some();
    let facing_pages = slots[0].is_some() || slots[2].is_some();
    let builder = Builder {
        paragraphs: &[],
        sections,
        lists: &[],
        comments: &[],
        summary: None,
        doc_summary: None,
        bookmarks: &[],
        styles: &[],
        slots,
        notes,
        note_marks: &[],
        endnotes,
        endnote_marks: &[],
        page: None,
        title_page,
        facing_pages,
    };
    builder.build()
}

/// [`write_document_all`] with a page setup for the section.
#[allow(clippy::too_many_arguments)] // mirrors the document's parts one-to-one
pub fn write_document_all_with(
    paragraphs: &[Paragraph],
    slots: &[Option<&[Paragraph]>; 6],
    notes: &[Vec<Paragraph>],
    note_marks: &[Option<char>],
    endnotes: &[Vec<Paragraph>],
    endnote_marks: &[Option<char>],
    page: Option<PageSetup>,
    lists: &[ListSpec],
    comments: &[CommentSpec],
    bookmarks: &[BookmarkSpec<'_>],
    styles: &[StyleSpec<'_>],
    summary: Option<office_oleps::Summary>,
    doc_summary: Option<office_oleps::DocSummary>,
) -> Vec<u8> {
    // The flags follow from the slots the caller filled in: the first-page
    // pair lives in slots 4 and 5, the even-page pair in 0 and 2.
    let title_page = slots[4].is_some() || slots[5].is_some();
    let facing_pages = slots[0].is_some() || slots[2].is_some();
    let builder = Builder {
        paragraphs,
        sections: &[],
        lists,
        comments,
        bookmarks,
        styles,
        slots,
        notes,
        note_marks,
        endnotes,
        endnote_marks,
        page,
        summary,
        doc_summary,
        title_page,
        facing_pages,
    };
    builder.build()
}

impl Builder<'_> {
    fn build(&self) -> Vec<u8> {
    // ---- pictures: the `Data` stream is built first so each run can be given
    // the offset of its `PICF` while the text is laid out ---------------------
    let mut data_stream: Vec<u8> = Vec::new();
    let mut picture_offsets: Vec<u32> = Vec::new();
    for paragraph in self.paragraphs {
        for run in &paragraph.runs {
            if let Some(picture) = &run.picture {
                picture_offsets.push(data_stream.len() as u32);
                append_picture(&mut data_stream, picture);
            }
        }
    }

    // ---- lay the text out and record where every run starts and ends --------
    let mut utf16: Vec<u8> = Vec::new();
    let mut next_picture = 0usize;
    let mut spans: Vec<(u32, u32, CharProps)> = Vec::new();
    let mut para_ends: Vec<(u32, u32, ParaProps)> = Vec::new();
    // Sections follow one another in the text, each closed by a section mark
    // (`0x0C`) that belongs to the section it ends.
    let single;
    let sections: &[SectionSpec<'_>] = if self.sections.is_empty() {
        single = [SectionSpec { paragraphs: self.paragraphs, page: self.page }];
        &single
    } else {
        self.sections
    };
    let mut section_ends: Vec<u32> = Vec::new();
    for (i, section) in sections.iter().enumerate() {
        lay_out(
            section.paragraphs,
            &mut utf16,
            &mut spans,
            &mut para_ends,
            &mut next_picture,
            &picture_offsets,
        );
        if i + 1 < sections.len() {
            push_story("\u{0C}", &mut utf16, &mut spans, &mut para_ends);
        }
        section_ends.push(utf16.len() as u32 / 2);
    }
    let ccp_text = utf16.len() as u32 / 2;
    // The footnote story comes next, because the reader walks the `ccp*`
    // counts in stream order. Every note starts with its own mark character and
    // ends with a paragraph mark; the story as a whole ends one character after
    // the last note's CP, and `ccpFtn` stops two short of that, exactly like
    // `ccpHdd` does. `samples/ms/footnote2.doc` (Word 2016, one note) reads
    // `PlcffndTxt` as `[0, 11]` with `ccpFtn = 12`, so the last CP is 13.
    // The marks in the body keep their positions -- a mark is one character, so
    // inserting it shifts every later CP by exactly one.
    let mut ftn_cps: Vec<u32> = Vec::new();
    let mut ccp_ftn = 0u32;
    // The marks are already in the body: the caller put a `FOOTNOTE_MARK` run
    // wherever the note is referenced, so their CPs are simply where those
    // characters ended up. Counting them is also the check that the caller
    // supplied one note per mark.
    let ref_cps: Vec<u32> = (0..ccp_text)
        .filter(|cp| {
            let at = (*cp as usize) * 2;
            u16::from_le_bytes([utf16[at], utf16[at + 1]]) == FOOTNOTE_MARK as u16
        })
        .collect();
    // Endnote marks arrive as `ENDNOTE_MARK` and leave as `0x02`: the PLC that
    // lists the position is the only thing that says which story it belongs to.
    let end_cps: Vec<u32> = (0..ccp_text)
        .filter(|cp| {
            let at = (*cp as usize) * 2;
            u16::from_le_bytes([utf16[at], utf16[at + 1]]) == ENDNOTE_MARK as u16
        })
        .collect();
    for cp in &end_cps {
        let at = (*cp as usize) * 2;
        utf16[at..at + 2].copy_from_slice(&(FOOTNOTE_MARK as u16).to_le_bytes());
    }
    // Comment marks arrive as `COMMENT_MARK` (`0x06`) and leave as `0x05`, the
    // character Word stores for a comment reference in both the main text and
    // the annotation story. The PLC that lists the position is what tells Word
    // it is a comment anchor (`samples/ms/comments.doc` holds two `0x05` marks
    // at the CPs `PlcfandRef` records).
    let comment_cps: Vec<u32> = (0..ccp_text)
        .filter(|cp| {
            let at = (*cp as usize) * 2;
            u16::from_le_bytes([utf16[at], utf16[at + 1]]) == COMMENT_MARK as u16
        })
        .collect();
    for cp in &comment_cps {
        let at = (*cp as usize) * 2;
        utf16[at..at + 2].copy_from_slice(&(COMMENT_REF_MARK as u16).to_le_bytes());
    }
    // A custom-marked footnote puts its literal mark in the body instead of the
    // `0x02` placeholder, and the same character leads its footnote entry. The
    // `FRD` for that note has `fAuto = 0`; an auto-numbered one keeps `0x02`
    // and `fAuto = 1` (`samples/ms/footnote-custom.doc`).
    let note_mark = |i: usize| -> Option<char> { self.note_marks.get(i).copied().flatten() };
    for (i, cp) in ref_cps.iter().enumerate() {
        if let Some(mark) = note_mark(i) {
            let at = (*cp as usize) * 2;
            utf16[at..at + 2].copy_from_slice(&(mark as u16).to_le_bytes());
        }
    }
    // A custom-marked endnote follows the footnote rule: the literal character
    // replaces the `0x02` placeholder in the body and leads its story entry.
    let endnote_mark = |i: usize| -> Option<char> { self.endnote_marks.get(i).copied().flatten() };
    for (i, cp) in end_cps.iter().enumerate() {
        if let Some(mark) = endnote_mark(i) {
            let at = (*cp as usize) * 2;
            utf16[at..at + 2].copy_from_slice(&(mark as u16).to_le_bytes());
        }
    }
    // One `FRD.fAuto` bit per note, in the order the notes appear.
    let mut fnd_auto: Vec<bool> = Vec::new();
    if !self.notes.is_empty() {
        for (i, note) in self.notes.iter().enumerate() {
            ftn_cps.push(utf16.len() as u32 / 2 - ccp_text);
            match note_mark(i) {
                Some(mark) => push_story(&mark.to_string(), &mut utf16, &mut spans, &mut para_ends),
                None => push_story(&FOOTNOTE_MARK.to_string(), &mut utf16, &mut spans, &mut para_ends),
            }
            fnd_auto.push(note_mark(i).is_none());
            lay_out(note, &mut utf16, &mut spans, &mut para_ends, &mut next_picture, &picture_offsets);
        }
        let closing = utf16.len() as u32 / 2 - ccp_text;
        push_story("\r", &mut utf16, &mut spans, &mut para_ends);
        ftn_cps.push(closing);
        // `ccpFtn` is the length of the whole footnote story, i.e. one past the
        // last CP -- Word writes `[0, 13, 50]` with `ccpFtn = 51`. Stopping at
        // the last CP instead loses the story's final paragraph mark, and Word
        // then shows every note one character short.
        ccp_ftn = closing + 1;
    }
    // The header story follows the body. `PlcfHdd` splits it into six
    // document-wide separator slots, then six slots per section, then a closing
    // slot -- the shape Word writes for a one-section document. Within a section
    // the slots are even-page header, primary header, even-page footer, primary
    // footer, first-page header and first-page footer. Every slot ends with at
    // least one paragraph mark, and `ccpHdd` stops two characters before the
    // last CP. The story is only written when a slot holds something: Word
    // accepts a document without one, and leaving it out keeps the file small.
    let mut hdd_cps: Vec<u32> = Vec::new();
    let mut ccp_hdd = 0u32;
    // Word always writes the header story, even for a document with no header:
    // `samples/ms/footnote2.doc` carries a 13-character story of separators and
    // paragraph marks. It is optional for a plain document (and leaving it out
    // keeps such files byte-identical to what this writer produced before
    // headers existed), but a document with footnotes needs it: with
    // `ccpHdd = 0` Word refuses the file, claiming it "cannot read the headers
    // and footers".
    let has_slot = self.slots.iter().any(|slot| matches!(slot, Some(filled) if !filled.is_empty()));
    if has_slot || !self.notes.is_empty() || !self.endnotes.is_empty() || !self.comments.is_empty() {
        // `PlcfHdd` CPs are relative to the start of the header story, which is
        // right after the footnote story.
        let story_start = ccp_text + ccp_ftn;
        hdd_cps.push(0);
        let separators = ["\u{3}\r\r", "\u{4}\r\r", "", "\u{3}\r\r", "\u{4}\r\r", ""];
        for text in separators {
            push_story(text, &mut utf16, &mut spans, &mut para_ends);
            hdd_cps.push(utf16.len() as u32 / 2 - story_start);
        }
        for slot in self.slots {
            match slot {
                Some(filled) if !filled.is_empty() => {
                    lay_out(
                        filled,
                        &mut utf16,
                        &mut spans,
                        &mut para_ends,
                        &mut next_picture,
                        &picture_offsets,
                    );
                    push_story("\r", &mut utf16, &mut spans, &mut para_ends);
                }
                // An empty slot still holds two paragraph marks: Word's own
                // files write `\r\r` there (`samples/ms/header.doc`, slots 6,
                // 8, 10 and 11). A zero-length slot makes Word drop the whole
                // header story, and the document then shows no header at all.
                _ => push_story("\r\r", &mut utf16, &mut spans, &mut para_ends),
            }
            hdd_cps.push(utf16.len() as u32 / 2 - story_start);
        }
        let closing = utf16.len() as u32 / 2 - story_start;
        // Word wants `ccpHdd` two short of the story it wrote, with the closing
        // cut point at the story's end: `samples/ms/header.doc` and
        // `samples/ms/header-note.doc` (both Word 2016) carry a 51-character
        // story, `ccpHdd = 49` and a last cut point of 51. Anything else makes
        // Word open the document with no header at all, which the body text
        // does not show -- only `tools/check_header.ps1` catches it.
        //
        // `ccpHdd` and the closing CP never move. Only the number of trailing
        // paragraph marks depends on whether another story follows the header:
        // when the last story is the header (`header.doc`) Word writes three
        // marks, but when an endnote story follows (`header-note.doc`) it writes
        // one, because that story has to start exactly at the `ccp*` sum. The
        // two extra characters the first case carries are the overhang the last
        // `PlcfHdd` cut point reaches past `ccpHdd`.
        let story_follows = !self.comments.is_empty() || !self.endnotes.is_empty();
        if story_follows {
            push_story("\r", &mut utf16, &mut spans, &mut para_ends);
        } else {
            push_story("\r\r\r", &mut utf16, &mut spans, &mut para_ends);
        }
        ccp_hdd = closing + 1;
        hdd_cps.push(closing + 3);
    }
    // The annotation (comment) story sits between the header and the endnote
    // stories, matching the `ccp*` walk order (body, footnotes, header, macros,
    // annotations, endnotes). Each comment is a `0x05` reference mark followed
    // by its text; the story ends with one paragraph mark, and `ccpAtn` is its
    // length. `samples/ms/comments.doc` (Word 2016, two comments) reads
    // `PlcfandTxt` as `[0, 18, 33, 36]` with `ccpAtn = 34`.
    let mut ann_cps: Vec<u32> = Vec::new();
    let mut ccp_atn = 0u32;
    if !self.comments.is_empty() {
        let story_start = utf16.len() as u32 / 2;
        for comment in self.comments {
            ann_cps.push(utf16.len() as u32 / 2 - story_start);
            push_story(&COMMENT_REF_MARK.to_string(), &mut utf16, &mut spans, &mut para_ends);
            let paragraphs: Vec<Paragraph>
                = comment.text.split('\r').map(Paragraph::text).collect();
            lay_out(&paragraphs, &mut utf16, &mut spans, &mut para_ends, &mut next_picture, &picture_offsets);
        }
        // One paragraph mark closes the story, but `lay_out` already ends each
        // comment's last paragraph with one; the mark separates the last
        // comment from the story end, exactly as Word writes it. A second mark
        // follows uncounted: the piece table has to reach one character past
        // the `ccp*` sum or Word drops the header story of the section.
        let closing = utf16.len() as u32 / 2 - story_start;
        push_story("\r\r", &mut utf16, &mut spans, &mut para_ends);
        ann_cps.push(closing);
        ccp_atn = closing + 1;
    }
    // The endnote story comes after the header story, because the reader finds
    // stories by summing the `ccp*` counts in stream order. Its shape mirrors
    // the footnote story exactly: `PlcfendRef` cuts the main text at the marks,
    // `PlcfendTxt` cuts the story itself, and `ccpEdn` is the whole story's
    // length (one past the last cut point). `samples/ms/endnote2.doc` (Word
    // 2016, one note) reads `PlcfendTxt` as `[0, 12, 15]` with `ccpEdn = 13`.
    let mut edn_cps: Vec<u32> = Vec::new();
    let mut edn_auto: Vec<bool> = Vec::new();
    let mut ccp_edn = 0u32;
    if !self.endnotes.is_empty() {
        let story_start = utf16.len() as u32 / 2;
        for (i, note) in self.endnotes.iter().enumerate() {
            edn_cps.push(utf16.len() as u32 / 2 - story_start);
            match endnote_mark(i) {
                Some(mark) => push_story(&mark.to_string(), &mut utf16, &mut spans, &mut para_ends),
                None => {
                    push_story(&FOOTNOTE_MARK.to_string(), &mut utf16, &mut spans, &mut para_ends)
                }
            }
            edn_auto.push(endnote_mark(i).is_none());
            lay_out(note, &mut utf16, &mut spans, &mut para_ends, &mut next_picture, &picture_offsets);
        }
        let closing = utf16.len() as u32 / 2 - story_start;
        // Two marks: one closes the story (counted in `ccpEdn`), the second is
        // the uncounted character the piece table has to cover. Without it the
        // last piece ends exactly on the `ccp*` sum and Word 2016 then refuses
        // to build the header story (`samples/written-notes-header.doc` read
        // back as `section 1 header: []` before this).
        push_story("\r\r", &mut utf16, &mut spans, &mut para_ends);
        edn_cps.push(closing);
        ccp_edn = closing + 1;
    }
    // The piece table reaches exactly `sum(ccp*) + 1` whenever the document has
    // a sub-story, and the stream really holds that byte: Word 2016 builds no
    // header story at all for a file whose last piece ends on the `ccp*` sum
    // (`docs/doc.md` §14.7). The extra character comes from whichever story
    // closes the file: the annotation or endnote story, which ends with two
    // paragraph marks, or the header story, whose three-mark trailer reaches two
    // characters past `ccpHdd`. So `ccp_total` here is `sum(ccp*) + 1` by
    // construction, never `sum(ccp*)`.
    let ccp_total = utf16.len() as u32 / 2;
    let fc_min = TEXT_AT as u32;
    let fc_mac = TEXT_AT as u32 + utf16.len() as u32;
    // Paragraph runs have to tile the text stream with no holes. A note's
    // reference mark is pushed by its own `push_story` call, so the paragraph
    // after it starts one character late, and when a formatting page happens
    // to begin on that character Word hangs on the file with a spinning
    // cursor (`samples/sw-3-both.doc`). Closing the holes also gives the mark
    // to the note's first paragraph, which is where it belongs.
    close_gaps(&mut para_ends, fc_min, fc_mac);

    // ---- formatting pages --------------------------------------------------
    // Each page holds a run array, a per-run offset array and the sprms, all
    // inside one 512-byte sector, so the page split depends on how big the
    // sprms are — not just on how many runs there are.
    let spans = split_special_characters(spans, &utf16);
    let chpx_bodies: Vec<Vec<u8>> = spans.iter().map(|(_, _, p)| char_grpprl(p)).collect();
    let chpx_sizes: Vec<usize> = chpx_bodies
        .iter()
        .map(|b| if b.is_empty() { 0 } else { (1 + b.len() + 1) & !1 })
        .collect();
    let papx_bodies: Vec<Vec<u8>> = para_ends
        .iter()
        .map(|(_, _, props)| {
            // A PAPX body is `istd u16` followed by the paragraph sprms. The
            // `cb == 0` form stores the length in two-byte units, which is what
            // Word itself writes, so the body must be even. Padding with a
            // stray zero byte would leave Word reading a truncated `sprm` id,
            // so pad with a real no-op sprm instead (`sprmPFWidowControl`,
            // whose default is already "on").
            let mut body: Vec<u8> = Vec::new();
            body.extend_from_slice(&props.style_id.unwrap_or(0).to_le_bytes());
            body.extend_from_slice(&para_grpprl(props));
            if body.len() % 2 == 1 {
                body.extend_from_slice(&[0x31, 0x24, 0x01]);
            }
            body
        })
        .collect();
    let papx_sizes: Vec<usize> = papx_bodies.iter().map(|b| 2 + b.len()).collect();
    let chpx_pages = paginate_fit(&chpx_sizes, chpx_array_len);
    let papx_pages = paginate_fit(&papx_sizes, papx_array_len);
    let page_count = chpx_pages.len() + papx_pages.len();
    // A `SEPX` (section properties) sits between the text and the first
    // formatting page. Word reads the section through `PlcfSed.fcSepx`, and a
    // `0xFFFFFFFF` "no SEPX" makes it treat the body as empty.
    // Word's own `SEPX` (measured with `examples/sepxdump.rs` on
    // `samples/ms/page-*.doc`) also carries printer defaults; the four sprms
    // below are the ones that decide what `PageSetup` reports.
    let first_page = fc_mac.div_ceil(PAGE as u32) as usize;
    // Word puts the section descriptors after the formatting pages, at the very
    // end of the stream; each `PlcfSed.fcSepx` points at its own.
    let sepxes: Vec<Vec<u8>> = sections
        .iter()
        .map(|section| sepx_body(section.page.unwrap_or(DEFAULT_PAGE), self.title_page))
        .collect();
    let sepx_base = ((first_page + page_count) * PAGE) as u32;
    let stream_len = sepx_base as usize + sepxes.iter().map(|b| 2 + b.len()).sum::<usize>();

    let mut wd = vec![0u8; stream_len];
    wd[TEXT_AT..TEXT_AT + utf16.len()].copy_from_slice(&utf16);
    let mut fc_sepxes: Vec<u32> = Vec::new();
    let mut sepx_at = sepx_base as usize;
    for body in &sepxes {
        fc_sepxes.push(sepx_at as u32);
        wd[sepx_at..sepx_at + 2].copy_from_slice(&(body.len() as u16).to_le_bytes());
        wd[sepx_at + 2..sepx_at + 2 + body.len()].copy_from_slice(body);
        sepx_at += 2 + body.len();
    }

    // CHPX pages: `rgfc`, then one byte per run, then `cb`-prefixed sprms.
    let mut chpx_plc: Vec<(u32, u32)> = Vec::new();
    let mut next_page = first_page;
    for chunk in chpx_pages {
        let page = &mut wd[next_page * PAGE..(next_page + 1) * PAGE];
        let runs = &spans[chunk.clone()];
        page[0..4].copy_from_slice(&runs[0].0.to_le_bytes());
        for (i, (_, end, _)) in runs.iter().enumerate() {
            page[(i + 1) * 4..(i + 2) * 4].copy_from_slice(&end.to_le_bytes());
        }
        let mut data = chpx_array_len(runs.len());
        for (i, grpprl) in chpx_bodies[chunk.clone()].iter().enumerate() {
            if grpprl.is_empty() {
                continue;
            }
            page[(runs.len() + 1) * 4 + i] = (data / 2) as u8;
            page[data] = grpprl.len() as u8;
            page[data + 1..data + 1 + grpprl.len()].copy_from_slice(grpprl);
            data += 1 + grpprl.len();
            if data % 2 == 1 {
                data += 1;
            }
        }
        page[511] = runs.len() as u8;
        chpx_plc.push((runs[0].0, next_page as u32));
        next_page += 1;
    }
    chpx_plc.push((fc_mac, 0));

    // PAPX pages: `rgfc`, then 13-byte `BX` entries, then the PAPX bodies.
    let mut papx_plc: Vec<(u32, u32)> = Vec::new();
    for chunk in papx_pages {
        let page = &mut wd[next_page * PAGE..(next_page + 1) * PAGE];
        let paras = &para_ends[chunk.clone()];
        page[0..4].copy_from_slice(&paras[0].0.to_le_bytes());
        for (i, (_, end, _)) in paras.iter().enumerate() {
            page[(i + 1) * 4..(i + 2) * 4].copy_from_slice(&end.to_le_bytes());
        }
        let mut data = papx_array_len(paras.len());
        for (i, body) in papx_bodies[chunk.clone()].iter().enumerate() {
            page[(paras.len() + 1) * 4 + i * 13] = (data / 2) as u8;
            page[data] = 0;
            page[data + 1] = (body.len() / 2) as u8;
            page[data + 2..data + 2 + body.len()].copy_from_slice(body);
            data += 2 + body.len();
            if data % 2 == 1 {
                data += 1;
            }
        }
        page[511] = paras.len() as u8;
        papx_plc.push((paras[0].0, next_page as u32));
        next_page += 1;
    }
    papx_plc.push((fc_mac, 0));

    // ---- 1Table: CLX, stylesheet, section table, BTE tables -----------------
    let mut table: Vec<u8> = Vec::new();

    // Stylesheet first: every Word file we have starts its table stream with
    // the `STSH`, and Word reads the style names only out of that place.
    let stsh_at = table.len() as u32;
    let sheet = stsh_bytes(self.styles);
    table.extend_from_slice(&sheet);
    let stsh_len = table.len() as u32 - stsh_at;

    // CLX: one piece per story, stored as UTF-16. A piece may not span a story
    // boundary, so the body and the header subdocument get their own.
    let mut pieces: Vec<(u32, u32)> = vec![(0, 0)]; // (CP start, offset in fc space)
    let mut story_at = ccp_text;
    if ccp_ftn > 0 {
        pieces.push((story_at, story_at * 2));
        story_at += ccp_ftn;
    }
    if ccp_hdd > 0 {
        pieces.push((story_at, story_at * 2));
        story_at += ccp_hdd;
    }
    if ccp_atn > 0 {
        pieces.push((story_at, story_at * 2));
        story_at += ccp_atn;
    }
    if ccp_edn > 0 {
        pieces.push((story_at, story_at * 2));
    }
    let cps: Vec<u32> = pieces.iter().map(|(cp, _)| *cp).chain([ccp_total]).collect();
    table.push(0x02); // clxt = Pcdt
    let lcb = (cps.len() * 4 + pieces.len() * 8) as u32;
    table.extend_from_slice(&lcb.to_le_bytes());
    for cp in &cps {
        table.extend_from_slice(&cp.to_le_bytes());
    }
    for (_, offset) in &pieces {
        table.extend_from_slice(&0u16.to_le_bytes()); // PCD flags
        table.extend_from_slice(&(fc_min + offset).to_le_bytes()); // fc, bit 30 clear
        table.extend_from_slice(&0u16.to_le_bytes()); // prm
    }
    let clx_len: u32 = 5 + lcb;
    let clx_at = stsh_len;

    // One section covering the whole text. Word closes the section at the end
    // of *every* story plus one character whenever the document has a footnote
    // or header story, and at plain `ccpText` when it has neither; `PlcffndRef`
    // and `PlcfHdd` both end on that same CP, so a one-character disagreement
    // between them makes Word refuse the file.
    let sed_end = if ccp_ftn > 0 || ccp_hdd > 0 || ccp_atn > 0 || ccp_edn > 0 {
        ccp_text + ccp_ftn + ccp_hdd + ccp_atn + ccp_edn + 1
    } else {
        ccp_text
    };
    let sed_at = table.len() as u32;
    table.extend_from_slice(&0u32.to_le_bytes()); // CP[0]
    // Every section but the last ends where its section mark does; the last one
    // runs to `sed_end`, which covers the note and header stories too.
    for cp in &section_ends[..section_ends.len() - 1] {
        table.extend_from_slice(&cp.to_le_bytes());
    }
    table.extend_from_slice(&sed_end.to_le_bytes());
    for fc_sepx in &fc_sepxes {
        table.extend_from_slice(&0u16.to_le_bytes()); // fn
        table.extend_from_slice(&fc_sepx.to_le_bytes()); // fcSepx
        table.extend_from_slice(&0u16.to_le_bytes()); // fnMpr
        table.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes()); // fcMpr
    }
    let sed_len = table.len() as u32 - sed_at;

    let chpx_plc_at = table.len() as u32;
    for (fc, _) in &chpx_plc {
        table.extend_from_slice(&fc.to_le_bytes());
    }
    for (_, pn) in &chpx_plc {
        if *pn != 0 {
            table.extend_from_slice(&pn.to_le_bytes());
        }
    }
    let chpx_plc_len = table.len() as u32 - chpx_plc_at;

    let papx_plc_at = table.len() as u32;
    for (fc, _) in &papx_plc {
        table.extend_from_slice(&fc.to_le_bytes());
    }
    for (_, pn) in &papx_plc {
        if *pn != 0 {
            table.extend_from_slice(&pn.to_le_bytes());
        }
    }
    let papx_plc_len = table.len() as u32 - papx_plc_at;

    // `PlcffndRef`: one CP per mark plus a closing CP, then one `FRD` (2 bytes)
    // per note. A document with no notes keeps the pair at 0/0 so its bytes do
    // not change just because the writer learned about footnotes.
    let fnd_ref_at = if ref_cps.is_empty() { 0 } else { table.len() as u32 };
    let fnd_ref_len = if !ref_cps.is_empty() {
        for cp in &ref_cps {
            table.extend_from_slice(&cp.to_le_bytes());
        }
        // The closing CP is one past every story, and it has to agree with
        // `Plcfsed`'s CP[1] character for character: `samples/ms/footnote.doc`
        // reads `[31, 75, 166]` with the three stories totalling 165. Word
        // blames its header story when the two disagree, so the message it
        // prints for a mismatch here says nothing about this PLC.
        table.extend_from_slice(&sed_end.to_le_bytes());
        for auto in &fnd_auto {
            // FRD: bit 0 is `fAuto`, which Word sets for a numbered note and
            // clears for a custom mark. A custom-marked note carries its mark
            // character in the body and at the head of its story, so no
            // `FrdExtraData` is needed (`samples/ms/footnote-custom.doc`:
            // `*` reads back with `fAuto = 0`, the auto note with `fAuto = 1`).
            table.extend_from_slice(&(u16::from(*auto)).to_le_bytes());
        }
        table.len() as u32 - fnd_ref_at
    } else {
        0
    };

    // `PlcffndTxt` is a bare CP array relative to the start of the footnote
    // story: one CP per note, then a closing pair. Word writes `[0, 11, 14]`
    // for a one-note story of 12 characters (`lcb = 12`), so the closing pair
    // sits two past `ccpFtn` even though the story has no more characters.
    let fnd_txt_at = if ftn_cps.is_empty() { 0 } else { table.len() as u32 };
    let fnd_txt_len = if !ftn_cps.is_empty() {
        for cp in &ftn_cps {
            table.extend_from_slice(&cp.to_le_bytes());
        }
        // `[0, 11, 14]` for Word's twelve-character story: the closing cut
        // point sits three past the last note's end in both its file and ours.
        table.extend_from_slice(&(ftn_cps.last().copied().unwrap_or(0) + 3).to_le_bytes());
        table.len() as u32 - fnd_txt_at
    } else {
        0
    };

    // `PlcfHdd`: six document-wide separators, six slots per section, then a
    // closing CP, all relative to the start of the header subdocument. A
    // document with no header story keeps the pair at 0/0 so its bytes do not
    // change just because the writer learned about headers.
    let hdd_at = if hdd_cps.is_empty() { 0 } else { table.len() as u32 };
    for cp in &hdd_cps {
        table.extend_from_slice(&cp.to_le_bytes());
    }
    let hdd_len = if hdd_cps.is_empty() { 0 } else { table.len() as u32 - hdd_at };

    // `PlcfandRef` (pair 4) and `PlcfandTxt` (pair 5) hold the comments. The
    // first cuts the main text at each anchor and closes on `sed_end`, then
    // trails one 30-byte `ATRDPre10` per comment; the second cuts the
    // annotation story. A document with no comments keeps both pairs at 0/0,
    // and the author table (pair 36) with them.
    let (and_ref_at, and_ref_len) = if self.comments.is_empty() {
        (0, 0)
    } else {
        let at = table.len() as u32;
        for cp in &comment_cps {
            table.extend_from_slice(&cp.to_le_bytes());
        }
        table.extend_from_slice(&sed_end.to_le_bytes());
        // Distinct authors, in the order they first appear; `ATRDPre10.ibst`
        // indexes this table.
        let mut authors: Vec<&'static str> = Vec::new();
        for comment in self.comments {
            if !authors.contains(&comment.author) {
                authors.push(comment.author);
            }
        }
        for comment in self.comments {
            // `ATRDPre10`: `xstUsrInitl` is a 20-byte LPXCharBuffer9 -- a two
            // byte `cch` then up to nine UTF-16 initials -- followed by a two
            // byte `ibst` author index, two unused zero words, and the four
            // byte `lTagBkmk`, which is `-1` for a zero-length comment range.
            let mut atrd = [0u8; 30];
            let initials: Vec<u16> = comment.initials.chars().map(|c| c as u16).collect();
            let cch = initials.len().min(9) as u16;
            atrd[0..2].copy_from_slice(&cch.to_le_bytes());
            for (k, unit) in initials.iter().take(cch as usize).enumerate() {
                atrd[2 + k * 2..4 + k * 2].copy_from_slice(&unit.to_le_bytes());
            }
            let ibst = authors.iter().position(|a| *a == comment.author).unwrap_or(0) as u16;
            atrd[20..22].copy_from_slice(&ibst.to_le_bytes());
            atrd[26..30].copy_from_slice(&0xFFFF_FFFFu32.to_le_bytes()); // lTagBkmk = -1
            table.extend_from_slice(&atrd);
        }
        (at, table.len() as u32 - at)
    };
    let (and_txt_at, and_txt_len) = if self.comments.is_empty() {
        (0, 0)
    } else {
        let at = table.len() as u32;
        for cp in &ann_cps {
            table.extend_from_slice(&cp.to_le_bytes());
        }
        table.extend_from_slice(&(ann_cps.last().copied().unwrap_or(0) + 3).to_le_bytes());
        (at, table.len() as u32 - at)
    };
    // `GrpXstAtnOwners` (pair 36): a bare XST array of author names, one per
    // distinct author. MS-DOC requires it whenever a document has comments.
    let (owners_at, owners_len) = if self.comments.is_empty() {
        (0, 0)
    } else {
        let at = table.len() as u32;
        let mut authors: Vec<&'static str> = Vec::new();
        for comment in self.comments {
            if !authors.contains(&comment.author) {
                authors.push(comment.author);
            }
        }
        for author in &authors {
            let units: Vec<u16> = author.chars().map(|c| c as u16).collect();
            table.extend_from_slice(&(units.len() as u16).to_le_bytes());
            for unit in units {
                table.extend_from_slice(&unit.to_le_bytes());
            }
        }
        (at, table.len() as u32 - at)
    };

    // `PlcfendRef`/`PlcfendTxt` are the footnote pair moved to the endnote
    // story: the first cuts the main text at each mark and closes on the same
    // CP `Plcfsed` does, the second cuts the story itself. A document with no
    // endnotes keeps both pairs at 0/0.
    let end_ref_at = if self.endnotes.is_empty() { 0 } else { table.len() as u32 };
    let end_ref_len = if !self.endnotes.is_empty() {
        for cp in &end_cps {
            table.extend_from_slice(&cp.to_le_bytes());
        }
        table.extend_from_slice(&sed_end.to_le_bytes());
        for auto in &edn_auto {
            // Same `FRD` as the footnote pair: bit 0 is `fAuto`, which Word
            // clears for a custom mark (the mark character itself rides in the
            // body text and at the head of the note's story).
            table.extend_from_slice(&(u16::from(*auto)).to_le_bytes());
        }
        table.len() as u32 - end_ref_at
    } else {
        0
    };
    let end_txt_at = if edn_cps.is_empty() { 0 } else { table.len() as u32 };
    let end_txt_len = if !edn_cps.is_empty() {
        for cp in &edn_cps {
            table.extend_from_slice(&cp.to_le_bytes());
        }
        table.extend_from_slice(&(edn_cps.last().copied().unwrap_or(0) + 3).to_le_bytes());
        table.len() as u32 - end_txt_at
    } else {
        0
    };

    // `PlfLst` (pair 73) lists the definitions; the `LVL` array follows the PLC
    // body (`fc + lcb`) and `PlfLfo` (pair 74) is the override table that a
    // paragraph's `sprmPIlfo` indexes. A file with no lists keeps both pairs at
    // 0/0, so its bytes do not change just because the writer learned lists.
    let (lst_at, lst_len, lfo_at, lfo_len) = if self.lists.is_empty() {
        (0, 0, 0, 0)
    } else {
        // `lcb` is filled in after we know the body length; the LVLs follow.
        let at = table.len() as u32;
        table.extend_from_slice(&(self.lists.len() as u16).to_le_bytes()); // cLst
        for (i, _) in self.lists.iter().enumerate() {
            // lsid is arbitrary but must match the override below.
            let lsid = (0x1000_0000u32 + i as u32 + 1).to_le_bytes();
            table.extend_from_slice(&lsid);
            table.extend_from_slice(&0x0409_0000u32.to_le_bytes()); // tplc
            for _ in 0..9 {
                table.extend_from_slice(&0x0FFFu16.to_le_bytes()); // rgistdPara: none
            }
            table.push(0x01); // bit0 fSimpleList
            table.push(0x00); // grfhic
        }
        let body_len = table.len() as u32 - at;
        // The LVL array, one level per list, right after the body. Word's `lcb`
        // counts only the body (`cLst` + LSTFs), never the LVLs: readers find
        // the array at `fc + lcb` (`samples/ms/lists.doc` reads `lcb = 58` for
        // two 28-byte LSTFs plus the `cLst` word).
        for spec in self.lists {
            for marker in &spec.levels {
                table.extend_from_slice(&lvl_record(marker));
            }
        }
        let len = body_len;

        // `PlfLfo`: lfoMac, then one 16-byte LFO per list, then LFOData.
        let at2 = table.len() as u32;
        table.extend_from_slice(&(self.lists.len() as u32).to_le_bytes());
        for i in 0..self.lists.len() {
            table.extend_from_slice(&(0x1000_0000u32 + i as u32 + 1).to_le_bytes()); // lsid
            table.extend_from_slice(&[0u8; 12]); // unused1, unused2, clfolvl=0, ibst, grfhic, unused3
        }
        for _ in 0..self.lists.len() {
            table.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes()); // cp = ignore
        }
        let len2 = table.len() as u32 - at2;
        (at, len, at2, len2)
    };

    // ---- bookmarks ---------------------------------------------------------
    // Three tables, all indexed the same way: `SttbfBkmk` (pair 21) holds the
    // names, `PlcfBkf` (22) the start CPs, `PlcfBkl` (23) the end CPs. A
    // bookmark adds no characters to the text, so a document without them keeps
    // all three pairs at 0/0 and its bytes do not change. Each spec's
    // `(paragraph, column)` pair is resolved against the paragraph layout, which
    // is why this block runs after the body has been laid out.
    let (bkmk_at, bkmk_len, bkf_at, bkf_len, bkl_at, bkl_len) = if self.bookmarks.is_empty() {
        (0, 0, 0, 0, 0, 0)
    } else {
        // `para_ends` records `fc` (= TEXT_AT + 2 * CP) for every paragraph of
        // the body, in order, so a column offset is just added to that CP.
        let cp_at = |(para, column): (usize, usize)| -> u32 {
            let start = para_ends.get(para).map(|(start, _, _)| *start).unwrap_or(TEXT_AT as u32);
            (start - TEXT_AT as u32) / 2 + column as u32
        };
        let names_at = table.len() as u32;
        table.extend_from_slice(&0xFFFFu16.to_le_bytes()); // fExtend: names are UTF-16
        table.extend_from_slice(&(self.bookmarks.len() as u16).to_le_bytes()); // cData
        table.extend_from_slice(&0u16.to_le_bytes()); // cbExtra
        for bookmark in self.bookmarks {
            let units: Vec<u16> = bookmark.name.encode_utf16().collect();
            table.extend_from_slice(&(units.len() as u16).to_le_bytes());
            for unit in units {
                table.extend_from_slice(&unit.to_le_bytes());
            }
        }
        let names_len = table.len() as u32 - names_at;

        // The closing CP Word writes is one past the last character of the main
        // text; readers ignore it, but Word itself uses `ccpText + 2` for the
        // same slot, so both ends of the two PLCs share one value.
        let closing = ccp_text + 1;
        let starts_at = table.len() as u32;
        for bookmark in self.bookmarks {
            table.extend_from_slice(&cp_at(bookmark.start).to_le_bytes());
        }
        table.extend_from_slice(&closing.to_le_bytes());
        for (i, _) in self.bookmarks.iter().enumerate() {
            table.extend_from_slice(&(i as u16).to_le_bytes()); // ibkl
            table.extend_from_slice(&0u16.to_le_bytes()); // fCol and the column
        }
        let starts_len = table.len() as u32 - starts_at;

        // `PlcfBkl` carries no data of its own: only the end CPs, in the same
        // order, so entry `i` of both PLCs frames bookmark `i`.
        let ends_at = table.len() as u32;
        for bookmark in self.bookmarks {
            table.extend_from_slice(&cp_at(bookmark.end).to_le_bytes());
        }
        table.extend_from_slice(&closing.to_le_bytes());
        let ends_len = table.len() as u32 - ends_at;
        (names_at, names_len, starts_at, starts_len, ends_at, ends_len)
    };

    // ---- DOP ---------------------------------------------------------------
    // The document properties carry the odd/even header switch: `fFacingPages`
    // is bit 0 of the first byte, and Word only reads the even-page slots of
    // `PlcfHdd` when it is set. Measured with `examples/dopdump.rs` on
    // `samples/ms/hdr-{firstpage,evenodd}.doc`: the two files differ in exactly
    // that bit (0x20 against 0x21), so it is not a section property.
    // The rest of `DopBase` stays zero: Word accepts a document without a DOP
    // at all, so the defaults it fills in are the ones we want.
    let (dop_at, dop_len) = if self.facing_pages {
        let at = table.len() as u32;
        let mut dop = [0u8; DOP_LEN];
        dop[0] |= 0x01; // fFacingPages
        table.extend_from_slice(&dop);
        (at, DOP_LEN as u32)
    } else {
        (0, 0)
    };

    // ---- PlcffldMom --------------------------------------------------------
    // Every field character of the main story, one CP each, in order. Word
    // needs this table to know where a field's result starts: with pair 16
    // zeroed it keeps the field code and throws the cached result away
    // (measured on a Word-written PAGE field, `docs/doc.md` §14.14.3).
    let story: Vec<char> = utf16[..ccp_text as usize * 2]
        .chunks_exact(2)
        .map(|unit| {
            char::from_u32(u32::from(u16::from_le_bytes([unit[0], unit[1]]))).unwrap_or('\0')
        })
        .collect();
    let field_chars: Vec<(u32, char)> = story
        .iter()
        .enumerate()
        .filter(|(_, ch)| is_field_character(**ch))
        .map(|(index, ch)| (index as u32, *ch))
        .collect();
    let (fld_at, fld_len) = if field_chars.is_empty() {
        (0, 0)
    } else {
        let at = table.len() as u32;
        for (cp, _) in &field_chars {
            table.extend_from_slice(&cp.to_le_bytes());
        }
        table.extend_from_slice(&ccp_text.to_le_bytes());
        for (cp, ch) in &field_chars {
            // `fldch` in the low byte. The high byte is the field's type for a
            // begin mark (`0x21` is `wdFieldPage`), `0xFF` for a separator and
            // `0x80` for an end; Word reports `wdFieldEmpty` without it.
            let high = match ch {
                '\u{13}' => u16::from(field_type_code(&story[*cp as usize + 1..])),
                '\u{14}' => 0xFF,
                _ => 0x80,
            };
            table.extend_from_slice(&((high << 8) | *ch as u16).to_le_bytes());
        }
        (at, table.len() as u32 - at)
    };

    // ---- FIB ---------------------------------------------------------------
    let mut fib = vec![0u8; FIB_LEN];
    fib[0x00..0x02].copy_from_slice(&0xA5ECu16.to_le_bytes()); // wIdent
    fib[0x02..0x04].copy_from_slice(&0x00C1u16.to_le_bytes()); // nFib (Word 97)
    fib[0x06..0x08].copy_from_slice(&0x0409u16.to_le_bytes()); // lid (en-US)
    // fComplex (bit 2) is required as soon as a piece table (CLX) exists:
    // without it Word ignores the CLX and reads fcMin..fcMac as one run.
    // fExtChar (bit 12) | fWhichTblStm (bit 9) => UTF-16 text, auxiliary 1Table.
    fib[0x0A..0x0C].copy_from_slice(&0x1204u16.to_le_bytes());
    fib[0x0C..0x0E].copy_from_slice(&0x00BFu16.to_le_bytes()); // nFibBack
    fib[0x18..0x1C].copy_from_slice(&fc_min.to_le_bytes()); // fcMin
    fib[0x1C..0x20].copy_from_slice(&fc_mac.to_le_bytes()); // fcMac
    fib[0x20..0x22].copy_from_slice(&0x000Eu16.to_le_bytes()); // csw
    fib[0x3E..0x40].copy_from_slice(&0x0016u16.to_le_bytes()); // cslw
    fib[0x40..0x44].copy_from_slice(&(stream_len as u32).to_le_bytes()); // cbMac
    fib[0x4C..0x50].copy_from_slice(&ccp_text.to_le_bytes()); // ccpText
    fib[0x50..0x54].copy_from_slice(&ccp_ftn.to_le_bytes()); // ccpFtn
    fib[0x54..0x58].copy_from_slice(&ccp_hdd.to_le_bytes()); // ccpHdd
    // ccpMcr (0x58) stays zero: no macros.
    fib[0x5C..0x60].copy_from_slice(&ccp_atn.to_le_bytes()); // ccpAtn
    fib[0x60..0x64].copy_from_slice(&ccp_edn.to_le_bytes()); // ccpEdn
    fib[0x98..0x9A].copy_from_slice(&0x005Du16.to_le_bytes()); // cbRgFcLcb

    // FibRgFcLcb97 pairs: 0/1 stylesheet, 6 section table, 12/13 BTE, 33 CLX.
    fib[0x9A..0x9E].copy_from_slice(&stsh_at.to_le_bytes());
    fib[0x9E..0xA2].copy_from_slice(&stsh_len.to_le_bytes());
    fib[0xA2..0xA6].copy_from_slice(&stsh_at.to_le_bytes());
    fib[0xA6..0xAA].copy_from_slice(&stsh_len.to_le_bytes());
    fib[0xCA..0xCE].copy_from_slice(&sed_at.to_le_bytes());
    fib[0xCE..0xD2].copy_from_slice(&sed_len.to_le_bytes());
    fib[0x0AA..0x0AE].copy_from_slice(&fnd_ref_at.to_le_bytes());
    fib[0x0AE..0x0B2].copy_from_slice(&fnd_ref_len.to_le_bytes());
    fib[0x0B2..0x0B6].copy_from_slice(&fnd_txt_at.to_le_bytes());
    fib[0x0B6..0x0BA].copy_from_slice(&fnd_txt_len.to_le_bytes());
    fib[0x0F2..0x0F6].copy_from_slice(&hdd_at.to_le_bytes());
    fib[0x0F6..0x0FA].copy_from_slice(&hdd_len.to_le_bytes());
    // FibRgFcLcb97 pairs 4/5 are `PlcfendRef`/`PlcfendTxt`.
    // Pairs 46 and 47, not 4 and 5: those are the annotation PLCs.
    fib[0x20A..0x20E].copy_from_slice(&end_ref_at.to_le_bytes());
    fib[0x20E..0x212].copy_from_slice(&end_ref_len.to_le_bytes());
    fib[0x212..0x216].copy_from_slice(&end_txt_at.to_le_bytes());
    fib[0x216..0x21A].copy_from_slice(&end_txt_len.to_le_bytes());
    fib[0x0FA..0x0FE].copy_from_slice(&chpx_plc_at.to_le_bytes());
    fib[0x0FE..0x102].copy_from_slice(&chpx_plc_len.to_le_bytes());
    fib[0x102..0x106].copy_from_slice(&papx_plc_at.to_le_bytes());
    fib[0x106..0x10A].copy_from_slice(&papx_plc_len.to_le_bytes());
    let clx_pair = 0x9A + 33 * 8;
    fib[clx_pair..clx_pair + 4].copy_from_slice(&clx_at.to_le_bytes()); // fcClx
    fib[clx_pair + 4..clx_pair + 8].copy_from_slice(&clx_len.to_le_bytes());
    // Pair 31 is `fcDop/lcbDop`; the odd/even header switch lives in it.
    let dop_pair = 0x9A + 31 * 8;
    fib[dop_pair..dop_pair + 4].copy_from_slice(&dop_at.to_le_bytes());
    fib[dop_pair + 4..dop_pair + 8].copy_from_slice(&dop_len.to_le_bytes());
    // Pairs 73/74 are `fcPlfLst`/`fcPlfLfo`, the list definitions and overrides.
    let lst_pair = 0x9A + 73 * 8;
    fib[lst_pair..lst_pair + 4].copy_from_slice(&lst_at.to_le_bytes());
    fib[lst_pair + 4..lst_pair + 8].copy_from_slice(&lst_len.to_le_bytes());
    let lfo_pair = 0x9A + 74 * 8;
    fib[lfo_pair..lfo_pair + 4].copy_from_slice(&lfo_at.to_le_bytes());
    fib[lfo_pair + 4..lfo_pair + 8].copy_from_slice(&lfo_len.to_le_bytes());
    // Pairs 4/5 are `fcPlcfandRef`/`fcPlcfandTxt`, the comment anchors and the
    // annotation story. Distinguish them from the endnote PLCs at 46/47.
    let and_ref_pair = 0x9A + 4 * 8;
    fib[and_ref_pair..and_ref_pair + 4].copy_from_slice(&and_ref_at.to_le_bytes());
    fib[and_ref_pair + 4..and_ref_pair + 8].copy_from_slice(&and_ref_len.to_le_bytes());
    let and_txt_pair = 0x9A + 5 * 8;
    fib[and_txt_pair..and_txt_pair + 4].copy_from_slice(&and_txt_at.to_le_bytes());
    fib[and_txt_pair + 4..and_txt_pair + 8].copy_from_slice(&and_txt_len.to_le_bytes());
    // Pairs 21/22/23 are `fcSttbfBkmk`, `fcPlcfBkf` and `fcPlcfBkl`: the
    // bookmark names and the two ends of every bookmark range.
    for (n, (at, len)) in [(21usize, (bkmk_at, bkmk_len)), (22, (bkf_at, bkf_len)), (23, (bkl_at, bkl_len))] {
        let pair = 0x9A + n * 8;
        fib[pair..pair + 4].copy_from_slice(&at.to_le_bytes());
        fib[pair + 4..pair + 8].copy_from_slice(&len.to_le_bytes());
    }
    // Pair 16 is `fcPlcffldMom`, the field characters of the main story.
    let fld_pair = 0x9A + 16 * 8;
    fib[fld_pair..fld_pair + 4].copy_from_slice(&fld_at.to_le_bytes());
    fib[fld_pair + 4..fld_pair + 8].copy_from_slice(&fld_len.to_le_bytes());
    // Pair 36 is `fcGrpXstAtnOwners`, the comment author names.
    let owners_pair = 0x9A + 36 * 8;
    fib[owners_pair..owners_pair + 4].copy_from_slice(&owners_at.to_le_bytes());
    fib[owners_pair + 4..owners_pair + 8].copy_from_slice(&owners_len.to_le_bytes());

    wd[..FIB_LEN].copy_from_slice(&fib);

    let mut streams = vec![
        office_cfb::OutputStream::new("WordDocument", &wd),
        office_cfb::OutputStream::new("1Table", &table),
    ];
    if !data_stream.is_empty() {
        streams.push(office_cfb::OutputStream::new("Data", &data_stream));
    }
    // The property sets live outside the text entirely: two extra streams, and
    // a file without them keeps exactly the bytes it had before.
    let summary_stream;
    if let Some(summary) = &self.summary {
        summary_stream = summary.to_bytes();
        streams.push(office_cfb::OutputStream::new(
            office_oleps::SUMMARY_STREAM,
            &summary_stream,
        ));
    }
    let doc_summary_stream;
    if let Some(doc_summary) = &self.doc_summary {
        doc_summary_stream = doc_summary.to_bytes();
        streams.push(office_cfb::OutputStream::new(
            office_oleps::DOC_SUMMARY_STREAM,
            &doc_summary_stream,
        ));
    }
    office_cfb::write(&streams)
    }
}

/// Append one picture to the `Data` stream: `PICF` + `OfficeArt` wrapper +
/// `OfficeArtFBSE` + BLIP, all computed here (`docs/doc.md` §14.31).
fn append_picture(out: &mut Vec<u8>, picture: &InlinePicture) {
    let start = out.len();
    let blip_len = 17 + picture.data.len(); // uid + tag + image
    let fbse_len = 36 + 8 + blip_len; // header fields + the nested BLIP record
    // The wrapper: `PICF` (0x44) + `SpContainer` header (8) + `F00A` (16) +
    // `F00B` (8 + 54 + 2*name + 10) + `F122` (14) + `F010` (12) + the `FBSE`
    // record header (8).
    let name: Vec<u8> = PICTURE_NAME
        .encode_utf16()
        .chain([0])
        .flat_map(|c| c.to_le_bytes())
        .collect();
    let prefix = 0x44 + 8 + 16 + 8 + 54 + name.len() * 2 + 10 + 14 + 12 + 8;
    let total = prefix + fbse_len;

    // The `PICF`: total length, the picture type, the layout size in twips
    // (`dxaGoal`/`dyaGoal` at 0x1C/0x1E) and the scale (per mille, ≈100%) at
    // 0x20/0x22.
    let mut picf = vec![0u8; 0x44];
    picf[0..4].copy_from_slice(&(total as u32).to_le_bytes());
    picf[4..6].copy_from_slice(&0x44u16.to_le_bytes());
    picf[6..8].copy_from_slice(&100u16.to_le_bytes());
    picf[0x1C..0x1E].copy_from_slice(&picture.width_twips.to_le_bytes());
    picf[0x1E..0x20].copy_from_slice(&picture.height_twips.to_le_bytes());
    picf[0x20..0x22].copy_from_slice(&1004u16.to_le_bytes());
    picf[0x22..0x24].copy_from_slice(&1004u16.to_le_bytes());
    out.extend_from_slice(&picf);

    // The `SpContainer`: `F00A` (spid, `fHaveAnchor`|`fHaveSpt`), the `F00B`
    // property table with the `pib` and the name, the tiny `F122` preset and
    // the `F010` anchor at the origin.
    let mut sp = Vec::new();
    sp.extend_from_slice(&[0xB2u8, 0x04, 0x0A, 0xF0]);
    sp.extend_from_slice(&8u32.to_le_bytes());
    sp.extend_from_slice(&0x401u32.to_le_bytes()); // spid
    sp.extend_from_slice(&0x0A00u16.to_le_bytes()); // fHaveAnchor|fHaveSpt
    sp.extend_from_slice(&0u16.to_le_bytes());
    // The `SpContainer`: `F00A` (spid, `fHaveAnchor`|`fHaveSpt`), the `F00B`
    // property table with the `pib` and the name, the tiny `F122` preset and
    // the `F010` anchor at the origin. The `F00B`'s complex data holds the
    // shape name twice with a fixed 10-byte blob between; the two complex
    // entries point past the first name.
    let name_len = name.len();
    let f00b_len = 54 + name_len * 2 + 10;
    let mut f00b: Vec<u8> = Vec::new();
    f00b.extend_from_slice(&[0x93u8, 0x00, 0x0B, 0xF0]);
    f00b.extend_from_slice(&(f00b_len as u32).to_le_bytes());
    let mut prop = |f00b: &mut Vec<u8>, pid: u16, value: u32| {
        f00b.extend_from_slice(&pid.to_le_bytes());
        f00b.extend_from_slice(&value.to_le_bytes());
    };
    prop(&mut f00b, 0x007F, 0x0080_0000); // protection flags
    prop(&mut f00b, 0x4104, 1); // pib: blip 1
    prop(&mut f00b, 0x8105, 0x0C); // pibName, complex
    prop(&mut f00b, 0x017F, 0x0038_0028);
    prop(&mut f00b, 0x01BF, 0x0011_0001);
    prop(&mut f00b, 0x01FF, 0x0008_0000);
    prop(&mut f00b, 0x033F, 0x0010_0010);
    prop(&mut f00b, 0x8380, 0x0A);
    prop(&mut f00b, 0x8381, 0x0C); // the second name, complex
    f00b.extend_from_slice(&name);
    f00b.extend_from_slice(&[0xFEu8, 0x56, 0x47, 0x72, 0x20, 0x00, 0x31,
        0x00, 0x00, 0x00]);
    f00b.extend_from_slice(&name);
    debug_assert_eq!(f00b.len(), 8 + f00b_len);
    sp.extend_from_slice(&f00b);
    sp.extend_from_slice(&[0x13u8, 0x00, 0x22, 0xF1]);
    sp.extend_from_slice(&6u32.to_le_bytes());
    sp.extend_from_slice(&[0xBF, 0x03, 0x00, 0x80, 0x00, 0x80]); // F122
    sp.extend_from_slice(&[0x00u8, 0x00, 0x10, 0xF0]);
    sp.extend_from_slice(&4u32.to_le_bytes());
    sp.extend_from_slice(&0x8000_0000u32.to_le_bytes()); // anchor: origin, bit 31 set
    out.extend_from_slice(&[0x0Fu8, 0x00, 0x04, 0xF0]);
    out.extend_from_slice(&(sp.len() as u32).to_le_bytes());
    out.extend_from_slice(&sp);

    // `OfficeArtFBSE`: the header, then btWin32/btMacOS (6 = JPEG source per
    // the template), our uid, the tag and the four size fields — 36 bytes of
    // fields with the BLIP record nested inside (`len` covers both).
    out.extend_from_slice(&[0x62u8, 0x00, 0x07, 0xF0]);
    out.extend_from_slice(&(fbse_len as u32).to_le_bytes());
    out.extend_from_slice(&[0x06, 0x06]); // btWin32, btMacOS
    out.extend_from_slice(&[0x0Au8, 0x1B, 0x2C, 0x3D, 0x4E, 0x5F, 0x60, 0x71,
        0x82, 0x93, 0xA4, 0xB5, 0xC6, 0xD7, 0xE8, 0xF9]); // uid (ours)
    out.extend_from_slice(&[0xFF, 0x00]); // tag
    out.extend_from_slice(&((8 + blip_len) as u32).to_le_bytes()); // size
    out.extend_from_slice(&1u32.to_le_bytes()); // cRef
    out.extend_from_slice(&0u32.to_le_bytes()); // foDelay
    out.extend_from_slice(&0u32.to_le_bytes()); // unused

    // The BLIP: uid + tag byte + the image, typed by sniffing the magic
    // bytes. The `ver_inst` carries the blip-type instance: 0x6E0 PNG,
    // 0x46A JPEG, 0x216 DIB.
    let (kind, inst) = match office_blip::PictureKind::sniff(&picture.data) {
        office_blip::PictureKind::Png => (0xF01Eu16, 0x6E0u16),
        office_blip::PictureKind::Jpeg => (0xF01Fu16, 0x46Au16),
        office_blip::PictureKind::Bmp => (0xF02Au16, 0x216u16),
        _ => (0xF01Eu16, 0x6E0u16),
    };
    out.extend_from_slice(&[(inst & 0xFF) as u8, (inst >> 8) as u8, kind as u8,
        (kind >> 8) as u8]);
    out.extend_from_slice(&(blip_len as u32).to_le_bytes());
    out.extend_from_slice(&[0x0Au8, 0x1B, 0x2C, 0x3D, 0x4E, 0x5F, 0x60, 0x71,
        0x82, 0x93, 0xA4, 0xB5, 0xC6, 0xD7, 0xE8, 0xF9]); // uid (ours)
    out.extend_from_slice(&[0xFF]); // tag
    out.extend_from_slice(&picture.data);

    debug_assert_eq!(out.len() - start, total);
}

/// Round up to an even offset: formatting pages address their data in
/// two-byte units, one byte per entry.
fn align2(at: usize) -> usize {
    (at + 1) & !1
}

/// Bytes a `CHPX` page spends before its data: the run array plus one offset
/// byte per run.
fn chpx_array_len(runs: usize) -> usize {
    align2(4 * (runs + 1) + runs)
}

/// Bytes a `PAPX` page spends before its data: the run array plus a thirteen
/// byte `BX` per run.
fn papx_array_len(paras: usize) -> usize {
    align2(4 * (paras + 1) + 13 * paras)
}

/// Split items into formatting pages. `array(n)` is the space the run array and
/// the offset array take for `n` items, `sizes` is each item's data size. Data
/// follows the array directly, which is what Word does and what keeps a page
/// from splitting at an arbitrary point (`samples/sw-3-both.doc` hung on the
/// fixed data offset this used to have).
fn paginate_fit(sizes: &[usize], array: impl Fn(usize) -> usize) -> Vec<std::ops::Range<usize>> {
    let mut out = Vec::new();
    let mut start = 0usize;
    while start < sizes.len() {
        let mut end = start;
        let mut data = 0usize;
        while end < sizes.len() {
            let count = end - start + 1;
            let next = data + sizes[end];
            if array(count) + next > 511 {
                break;
            }
            data = next;
            end += 1;
        }
        if end == start {
            end = start + 1; // a single oversized item still gets its own page
        }
        out.push(start..end);
        start = end;
    }
    if out.is_empty() {
        out.push(0..0);
    }
    out
}

fn push_sprm(out: &mut Vec<u8>, id: u16, operand: &[u8]) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(operand);
}

/// Encode character properties the way Word stores them in a CHPX.
fn char_grpprl(props: &CharProps) -> Vec<u8> {
    let mut out = Vec::new();
    if let Some(v) = props.bold {
        push_sprm(&mut out, 0x0835, &[v as u8]);
    }
    if let Some(v) = props.italic {
        push_sprm(&mut out, 0x0836, &[v as u8]);
    }
    if let Some(v) = props.strike {
        push_sprm(&mut out, 0x0837, &[v as u8]);
    }
    if let Some(v) = props.double_strike {
        push_sprm(&mut out, 0x2A53, &[v as u8]);
    }
    if let Some(v) = props.caps {
        push_sprm(&mut out, 0x083B, &[v as u8]);
    }
    if let Some(v) = props.small_caps {
        push_sprm(&mut out, 0x083A, &[v as u8]);
    }
    if let Some(v) = props.underline {
        push_sprm(&mut out, 0x2A3E, &[v]);
    }
    if let Some(v) = props.size_half_points {
        push_sprm(&mut out, 0x4A43, &v.to_le_bytes());
    }
    // Word only honours `sprmCCv` when `sprmCIco` says "use the RGB value".
    if let Some(v) = props.color {
        push_sprm(&mut out, 0x2A42, &[props.color_index.unwrap_or(0)]);
        push_sprm(&mut out, 0x6870, &v.to_le_bytes());
    } else if let Some(v) = props.color_index {
        push_sprm(&mut out, 0x2A42, &[v]);
    }
    if let Some(v) = props.font_id {
        push_sprm(&mut out, 0x4A4F, &v.to_le_bytes());
    }
    if let Some(v) = props.iss {
        push_sprm(&mut out, 0x2A48, &[v]);
    }
    if let Some(v) = props.highlight {
        push_sprm(&mut out, 0x2A0C, &[v]);
    }
    if let Some(shading) = props.shading {
        // The Word 6/95 twin (`sprmCShd80`) comes first, exactly as Word orders
        // the pair: it names the fill as a palette index in bits 5..10, and
        // Word 97+ still paints a character's fill from this record rather
        // than from the newer `sprmCShd` after it.
        let word = (shading.pattern & 0x1F)
            | (u16::from(shading.colour().map_or(0, colour_ico)) << 5);
        push_sprm(&mut out, 0x4866, &word.to_le_bytes());
        let mut op = [0u8; 10];
        // `sprmCShd`: `cvFore` stays automatic and `cvBack` carries the fill,
        // so the newer record keeps the exact colour the twin can approximate.
        op[..4].copy_from_slice(&[0, 0, 0, 0xFF]);
        op[4..8].copy_from_slice(&bgr(shading.colour()));
        op[8..].copy_from_slice(&shading.pattern.to_le_bytes());
        push_sprm(&mut out, 0xCA71, &[10]);
        out.extend_from_slice(&op);
    }
    if let Some(v) = props.style_id {
        push_sprm(&mut out, 0x4A30, &v.to_le_bytes());
    }
    if let Some(v) = props.spacing {
        push_sprm(&mut out, 0x8840, &v.to_le_bytes());
    }
    if let Some(v) = props.scale {
        push_sprm(&mut out, 0x4852, &v.to_le_bytes());
    }
    if let Some(v) = props.position {
        push_sprm(&mut out, 0x4845, &v.to_le_bytes());
    }
    if let Some(v) = props.kerning {
        push_sprm(&mut out, 0x484B, &v.to_le_bytes());
    }
    // A picture mark needs both: where the `PICF` lives, and the flag that says
    // "this character is not text".
    if let Some(v) = props.pic_location {
        push_sprm(&mut out, 0x6A03, &v.to_le_bytes());
        push_sprm(&mut out, 0x0855, &[props.spec.unwrap_or(true) as u8]);
    } else if let Some(v) = props.spec {
        push_sprm(&mut out, 0x0855, &[v as u8]);
    }
    out
}

/// Serialise the style sheet (`STSH`): `cbStshi` + `Stshif` + `cstd` × `STD`.
///
/// The `Stshif` fields come first — `cstd`, `cbSTDBaseInFile` (0x0012, because
/// every `STD` here carries an `StdfPost2000`), the flags word (bit 0 says the
/// names are written), `stiMaxWhenSaved`, `istdMaxFixedWhenSaved`,
/// `nVerBuiltInNamesWhenSaved` and `rgftc[3]` — and `cbStshi` declares 1566
/// bytes, the size Word itself declares, so the `STD`s start where Word looks
/// for them.
///
/// Each `STD` is `cbStd` + `StdfBase` + `StdfPost2000` + the name as an `Xstz`
/// (UTF-16 count, the characters, a NUL unit) + the `grupe` array of
/// `cbUPX u16` + `grpprl` entries. `cupx` counts them: a paragraph style carries
/// the paragraph properties and then the character properties, so it writes
/// two. Every record must be an even number of bytes — Word discards the whole
/// sheet otherwise.
///
/// The first fifteen slots are Word's own styles, with their built-in indexes;
/// the caller's styles follow from slot 15.
fn stsh_bytes(styles: &[StyleSpec<'_>]) -> Vec<u8> {
    // The sheet's `STD`s all carry an `StdfPost2000`, so 0x0012.
    const CB_STD_BASE: u16 = 18;
    // The first fifteen `istd`s are reserved for Word's own styles, so the
    // caller's styles start at 15 (`style_id` = 15 + position).
    const FIRST_FREE_ISTD: u16 = 15;
    // The thirteen styles Word keeps in the fixed range, in `istd` order, each
    // with its built-in index (`sti`), its kind (`stk`: 1 paragraph, 2
    // character, 3 table, 4 numbering) and the number of property blocks it
    // carries (`cupx`). Slots 13 and 14 stay empty (`cbStd` 0), exactly as
    // Word's own files leave them.
    const BUILT_IN: [(&str, u16, u16, u8); 13] = [
        ("Normal", 0x0000, 1, 2),
        ("Heading 1", 0x0001, 1, 2),
        ("Heading 2", 0x0002, 1, 2),
        ("Heading 3", 0x0003, 1, 2),
        ("Heading 4", 0x0004, 1, 2),
        ("Heading 5", 0x0005, 1, 2),
        ("Heading 6", 0x0006, 1, 2),
        ("Heading 7", 0x0007, 1, 2),
        ("Heading 8", 0x0008, 1, 2),
        ("Heading 9", 0x0009, 1, 2),
        ("Default Paragraph Font", 0x0041, 2, 1),
        ("Normal Table", 0x0069, 3, 3),
        ("No List", 0x006B, 4, 1),
    ];
    let count = FIRST_FREE_ISTD as usize + styles.len();
    let mut out = Vec::new();
    // `cbStshi` is the size of the `Stshif`. The fields documented for it are
    // 18 bytes, but every Word file seen here declares 1566 and puts the `STD`s
    // after that many bytes, so the tail is written as zeros to keep the `STD`s
    // where Word looks for them.
    const CB_STSHI: u16 = 1566;
    out.extend_from_slice(&CB_STSHI.to_le_bytes()); // cbStshi
    out.extend_from_slice(&(count as u16).to_le_bytes()); // cstd
    out.extend_from_slice(&CB_STD_BASE.to_le_bytes()); // cbSTDBaseInFile
    out.extend_from_slice(&1u16.to_le_bytes()); // flags: names are written
    out.extend_from_slice(&1u16.to_le_bytes()); // stiMaxWhenSaved
    out.extend_from_slice(&15u16.to_le_bytes()); // istdMaxFixedWhenSaved
    out.extend_from_slice(&1u16.to_le_bytes()); // nVerBuiltInNamesWhenSaved
    out.extend_from_slice(&[0u8; 6]); // rgftc[3]
    // Pad the `Stshif` out to its declared size so the `STD`s start where Word
    // expects them.
    out.resize(2 + CB_STSHI as usize, 0);
    for (istd, (name, sti, stk, cupx)) in BUILT_IN.iter().enumerate() {
        let built = StdBase {
            name,
            sti: *sti,
            stk: *stk,
            base: if istd == 0 || !(1..=9).contains(&istd) { 0x0FFF } else { 0 },
            next: if *stk == 1 { 0 } else { istd as u16 },
            cupx: *cupx,
            grfstd: match istd {
                0 | 1 => 0x140C,
                2..=9 => 0x1D0C,
                10 | 11 => 0x0D0C,
                _ => 0x0D00,
            },
            // Word's own values: `Normal` 6, `Heading 1` 4, the other headings
            // 0, `Default Paragraph Font` 2, `Normal Table` 0, `No List` 2.
            flags: match istd {
                0 => 6,
                1 => 4,
                2..=9 => 0,
                10 => 2,
                11 => 0,
                _ => 2,
            },
        };
        // The nine heading styles carry their outline level, which is what a
        // `TOC` field collects (`\o` looks at the level, not the style name).
        let mut para = Vec::new();
        if (1..=9).contains(&istd) {
            push_sprm(&mut para, 0x2640, &[(istd - 1) as u8]); // sprmPOutLvl
        }
        push_std(&mut out, &built, &para, &[], istd);
    }
    // istd 13 and 14: Word writes nothing but the length there.
    out.extend_from_slice(&0u16.to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes());
    for (offset, style) in styles.iter().enumerate() {
        let istd = FIRST_FREE_ISTD as usize + offset;
        // A paragraph style is `stk` 1 with two blocks (its own `istd` and the
        // paragraph sprms, then the character sprms) and inherits `Normal`
        // unless told otherwise. A character style is `stk` 2 with one block
        // of character sprms and no parent: Word's own `Emphasis2` has
        // `base` 0x0FFF, `cupx` 1 and `next` pointing at itself.
        let stk = if style.character { 2 } else { 1 };
        let base = match (style.character, style.based_on) {
            (true, None) => 0x0FFF,
            (_, Some(base)) => base,
            (false, None) => 0,
        };
        let built = StdBase {
            name: style.name,
            sti: 0x0FFE,
            stk,
            base,
            next: istd as u16,
            cupx: if style.character { 1 } else { 2 },
            grfstd: 0x000C,
            // Every style Word wrote in the sample files carries `0b0110`.
            flags: 6,
        };
        let para = if style.character { &[][..] } else { &para_grpprl(&style.para)[..] };
        let chars = char_grpprl(&style.char_props);
        push_std(&mut out, &built, para, &chars, istd);
    }
    out
}

/// One style as Word records it: the `StdfBase` fields, with the properties
/// kept apart so the caller decides what goes in the `grupe` blocks.
struct StdBase<'a> {
    name: &'a str,
    /// Built-in index; 0x0FFE marks a style the user made.
    sti: u16,
    /// 1 paragraph, 2 character, 3 table, 4 numbering.
    stk: u16,
    /// Parent style, or 0x0FFF for none.
    base: u16,
    /// The style a fresh paragraph takes next.
    next: u16,
    /// Number of property blocks (`grupe` entries).
    cupx: u8,
    grfstd: u16,
    /// The four flags in the top nibble of `StdfBase`'s first word:
    /// `fScratch`, `fInvalHeight`, `fHasUpe`, `fMassCopy`. Word sets them per
    /// style -- `0b0110` for `Normal` (has a `UPX`, stale height), `0b0100` for
    /// `Heading 1`, `0` for the other headings.
    flags: u16,
}

/// Append one `STD` (a style definition) to a stylesheet.
///
/// The layout is `cbStd` + `StdfBase` + `StdfPost2000OrNone` + the name as an
/// `Xstz` + the `grupe` array of `cbUPX u16` + `grpprl` entries.
fn push_std(out: &mut Vec<u8>, built: &StdBase<'_>, para: &[u8], chars: &[u8], istd: usize) {
    // `StdfBase` (10 bytes) plus an eight-byte `StdfPost2000`, which Word
    // always writes for `nFib` 0x00C1 files: `cbSTDBaseInFile` is 0x0012.
    const CB_STD_BASE: usize = 18;
    let mut grupe: Vec<u8> = Vec::new();
    let cupx: u8 = if built.stk == 1 {
        // A paragraph style's first block starts with the style's own `istd`,
        // counted in its `cb`, and only then the paragraph sprms. Word's
        // `samples/ms/custom-style.doc` shows the two-byte form (`cb` 2 with
        // nothing but the `istd`); a block without it makes Word drop the
        // whole stylesheet. Paragraph styles always write both blocks.
        let mut block = Vec::with_capacity(2 + para.len());
        block.extend_from_slice(&(istd as u16).to_le_bytes());
        block.extend_from_slice(para);
        grupe.extend_from_slice(&(block.len() as u16).to_le_bytes());
        grupe.extend_from_slice(&block);
        grupe.extend_from_slice(&(chars.len() as u16).to_le_bytes());
        grupe.extend_from_slice(chars);
        2
    } else {
        // Character, table and numbering styles carry `cupx` blocks of their
        // own; only the first one is filled here.
        grupe.extend_from_slice(&(chars.len() as u16).to_le_bytes());
        grupe.extend_from_slice(chars);
        for _ in 1..built.cupx {
            grupe.extend_from_slice(&0u16.to_le_bytes());
        }
        built.cupx
    };
    let name: Vec<u16> = built.name.encode_utf16().collect();
    let mut cb_std = CB_STD_BASE + 2 + name.len() * 2 + 2 + grupe.len();
    // Every `STD` Word writes is an even number of bytes: it pads the last
    // block with one zero when the record would be odd. A stylesheet with an
    // odd record makes Word throw the whole sheet away.
    if cb_std % 2 == 1 {
        grupe.push(0);
        cb_std += 1;
    }
    out.extend_from_slice(&(cb_std as u16).to_le_bytes());
    // `sti` is twelve bits; the top nibble holds Word's own flags (0b0110 for
    // `Normal` and for every style a user made), which it writes back as-is.
    out.extend_from_slice(&((built.flags << 12) | (built.sti & 0x0FFF)).to_le_bytes());
    // `stk` sits in the low four bits, `istdBase` in the upper twelve. A style
    // may never be its own parent, which `istdBase` spells 0x0FFF for none.
    out.extend_from_slice(&(((built.base & 0x0FFF) << 4) | (built.stk & 0x0F)).to_le_bytes());
    out.extend_from_slice(&(((built.next & 0x0FFF) << 4) | u16::from(cupx)).to_le_bytes());
    out.extend_from_slice(&(cb_std as u16).to_le_bytes()); // bchUpe: equals cbStd
    out.extend_from_slice(&built.grfstd.to_le_bytes());
    if built.sti == 0x0FFE {
        // `StdfPost2000OrNone` as Word writes it for a style a user made.
        out.extend_from_slice(&[0x24, 0x00, 0x05, 0x7B, 0x0A, 0x00, 0x00, 0x00]);
    } else {
        out.extend_from_slice(&[0u8; 8]); // no original style, no rsid
    }
    out.extend_from_slice(&(name.len() as u16).to_le_bytes());
    for unit in &name {
        out.extend_from_slice(&unit.to_le_bytes());
    }
    out.extend_from_slice(&0u16.to_le_bytes()); // NUL terminator
    out.extend_from_slice(&grupe);
}

/// Serialise one `LVL` record: `LVLF` (28) + `grpprlPapx` + `grpprlChpx` + `Xst`.
///
/// Word's own `samples/ms/lists.doc` is the template: a numbered level writes
/// `xst` with a placeholder code point (`"1."` becomes `U+0000` then `.`), a
/// bulleted one a single symbol in the private-use area. The `grpprl`s carry
/// the indent and spacing Word puts on a list paragraph, copied byte for byte
/// from that file.
fn lvl_record(marker: &Marker) -> Vec<u8> {
    // The indent every level uses: 720 twips of hanging indent.
    const PAPX: [u8; 16] = [
        0x0F, 0x84, 0xB8, 0x01, 0x11, 0x84, 0x48, 0xFE, 0x5E, 0x84, 0xB8, 0x01, 0x60, 0x84,
        0x48, 0xFE,
    ];
    const CHPX_BULLET: [u8; 21] = [
        0x87, 0x68, 0x00, 0x00, 0x00, 0x00, 0x88, 0x48, 0x00, 0x00, 0x4F, 0x4A, 0x05, 0x00,
        0x51, 0x4A, 0x05, 0x00, 0x6F, 0x28, 0x00,
    ];
    const CHPX_NUMBER: [u8; 10] =
        [0x87, 0x68, 0x00, 0x00, 0x00, 0x00, 0x88, 0x48, 0x00, 0x00];

    let (nfc, chpx): (u8, &[u8]) = match marker {
        Marker::Bullet(_) => (0x17, &CHPX_BULLET),
        Marker::Number(_) => (0x00, &CHPX_NUMBER),
    };
    // The template: a placeholder code point for each `1`, otherwise the char.
    let template: Vec<u16> = match marker {
        Marker::Bullet(c) => vec![*c as u16],
        Marker::Number(t) => t
            .chars()
            .map(|ch| if ch == '1' { 0 } else { ch as u16 })
            .collect(),
    };
    // `rgbxchNums[0]` is the one-based index of the first placeholder.
    // A bullet's single character is literal, not a placeholder: Word's
    // `samples/ms/lists.doc` leaves `rgbxchNums` all zero for the bullet level
    // and only fills it for a numbered one.
    let first_placeholder = match marker {
        Marker::Number(t) => t
            .chars()
            .position(|c| c == '1')
            .map(|i| i as u8 + 1)
            .unwrap_or(0),
        Marker::Bullet(_) => 0,
    };

    let mut out = Vec::with_capacity(28 + PAPX.len() + chpx.len() + 2 + template.len() * 2);
    out.extend_from_slice(&1i32.to_le_bytes()); // iStartAt
    out.push(nfc);
    out.push(0x00); // jc/flags byte
    let mut xch = [0u8; 9];
    xch[0] = first_placeholder;
    out.extend_from_slice(&xch);
    out.push(0x00); // ixchFollow: tab
    out.extend_from_slice(&0i32.to_le_bytes()); // dxaIndentSav
    out.extend_from_slice(&0u32.to_le_bytes()); // unused2
    out.push(chpx.len() as u8); // cbGrpprlChpx
    out.push(PAPX.len() as u8); // cbGrpprlPapx
    out.push(0x00); // ilvlRestartLim
    out.push(0x00); // grfhic
    out.extend_from_slice(&PAPX);
    out.extend_from_slice(chpx);
    out.extend_from_slice(&(template.len() as u16).to_le_bytes());
    for code in &template {
        out.extend_from_slice(&code.to_le_bytes());
    }
    out
}

/// Encode paragraph properties (the `istd` is written separately).
/// Write `sprmPChgTabsPapx`: drop nothing, then add `tabs`.
///
/// The operand is `cb`, then a list of stops to ignore, then a list to add.
/// Each added entry is a position (`XAS`, twips) plus one `TBD` byte holding
/// `jc` in the low three bits and `tlc` above them.
fn update_tabs(out: &mut Vec<u8>, tabs: &[TabStop]) {
    let mut operand = vec![0u8]; // cTabsDel: no default stop is suppressed
    operand.push(tabs.len() as u8);
    for tab in tabs {
        operand.extend_from_slice(&tab.position.to_le_bytes());
    }
    for tab in tabs {
        operand.push(tab.tbd());
    }
    // `spra == 6`: the operand carries its own length byte.
    out.extend_from_slice(&0xC60Du16.to_le_bytes());
    out.push(operand.len() as u8);
    out.extend_from_slice(&operand);
}

fn para_grpprl(props: &ParaProps) -> Vec<u8> {
    let mut out = Vec::new();
    // Always state the alignment. A document whose stylesheet carries no
    // alignment (ours does not) otherwise makes Word fall back to justified
    // text, which is not what the caller asked for.
    push_sprm(&mut out, 0x2403, &[props.justify.unwrap_or(0)]);
    if let Some(v) = props.dxa_right {
        push_sprm(&mut out, 0x840E, &v.to_le_bytes());
    }
    if let Some(v) = props.dxa_left {
        push_sprm(&mut out, 0x840F, &v.to_le_bytes());
    }
    if let Some(v) = props.dxa_left_first {
        push_sprm(&mut out, 0x8411, &v.to_le_bytes());
    }
    if let Some(v) = props.dya_before {
        push_sprm(&mut out, 0xA413, &v.to_le_bytes());
    }
    if let Some(v) = props.dya_after {
        push_sprm(&mut out, 0xA414, &v.to_le_bytes());
    }
    if let Some(v) = props.in_table {
        push_sprm(&mut out, 0x2416, &[v as u8]);
        // Table depth. Word refuses a table whose paragraphs do not carry it;
        // a table inside a cell is the same paragraphs one level deeper.
        push_sprm(&mut out, 0x6649, &u32::from(props.itap.unwrap_or(1)).to_le_bytes());
    }
    // The two "inside another table" flags. Without them Word reads a nested
    // table's rows as extra rows of the outer table, even with the depth set.
    if let Some(v) = props.inner_cell {
        push_sprm(&mut out, 0x244B, &[v as u8]);
    }
    if let Some(v) = props.inner_ttp {
        push_sprm(&mut out, 0x244C, &[v as u8]);
    }
    if let Some(v) = props.ttp {
        push_sprm(&mut out, 0x2417, &[v as u8]);
    }
    if let Some(h) = props.row_height {
        // `sprmTDyaRowHeight`: the sign carries the rule, positive "at least",
        // negative "exactly".
        push_sprm(&mut out, 0x9407, &h.to_le_bytes());
    }
    if let Some(v) = props.ilvl {
        push_sprm(&mut out, 0x260A, &[v]);
    }
    if let Some(v) = props.ilfo {
        push_sprm(&mut out, 0x460B, &v.to_le_bytes());
    }
    if let Some(v) = props.outline_level {
        push_sprm(&mut out, 0x2640, &[v]);
    }
    // The page-flow switches; Word only writes them when they are not the
    // default, and a reader treats a missing one as off.
    if props.keep_together {
        push_sprm(&mut out, 0x2405, &[1]); // sprmPFKeep
    }
    if props.keep_with_next {
        push_sprm(&mut out, 0x2406, &[1]); // sprmPFKeepFollow
    }
    if props.page_break_before {
        push_sprm(&mut out, 0x2407, &[1]); // sprmPFPageBreakBefore
    }
    if !props.tabs.is_empty() {
        update_tabs(&mut out, &props.tabs);
    }
    if let Some(spacing) = props.line_spacing {
        let (line, multiple) = spacing.lspd();
        let mut operand = [0u8; 4];
        operand[..2].copy_from_slice(&line.to_le_bytes());
        operand[2..].copy_from_slice(&multiple.to_le_bytes());
        push_sprm(&mut out, 0x6412, &operand);
    }
    if let Some(shading) = props.shading {
        // `sprmPShd`: two `Colour`s and the pattern.
        let mut op = [0u8; 10];
        op[..4].copy_from_slice(&bgr(shading.foreground));
        op[4..8].copy_from_slice(&bgr(shading.background));
        op[8..].copy_from_slice(&shading.pattern.to_le_bytes());
        // `spra` 6: these sprms carry their operand length in a byte of their
        // own, exactly like `sprmTDefTable`.
        push_sprm(&mut out, 0xC64D, &[10]);
        out.extend_from_slice(&op);
        // Every Office 97 file also carries the Word 6/95 twin, which can only
        // name palette indices. Word accepts a file with just the modern
        // record, but readers that predate it need this one.
        let word = (shading.pattern & 0x3F)
            | (u16::from(colour_ico(shading.foreground.unwrap_or((0, 0, 0)))) << 6)
            | (u16::from(colour_ico(shading.background.unwrap_or((0, 0, 0)))) << 11);
        push_sprm(&mut out, 0x442D, &word.to_le_bytes());
    }
    for (sprm, twin, border) in [
        (0xC64E, 0x6424, props.borders.top),
        (0xC64F, 0x6425, props.borders.left),
        (0xC650, 0x6426, props.borders.bottom),
        (0xC651, 0x6427, props.borders.right),
        (0xC652, 0x6428, props.borders.between),
        (0xC653, 0x6429, props.borders.bar),
    ] {
        if let Some(border) = border {
            push_border(&mut out, sprm, twin, border);
        }
    }
    if let Some(borders) = props.table_borders {
        // `sprmTTableBorders80` (0xD605) is the Word 6/95 twin: six `Brc80`
        // of four bytes each. The modern `sprmTTableBorders` (0xD613) follows
        // with the same six edges as eight-byte `Brc`s.
        let mut old = Vec::with_capacity(24);
        let mut new = Vec::with_capacity(48);
        for edge in borders.edges() {
            old.extend_from_slice(&brc80(edge));
            new.extend_from_slice(&brc(edge));
        }
        push_sprm(&mut out, 0xD605, &[24]);
        out.extend_from_slice(&old);
        push_sprm(&mut out, 0xD613, &[48]);
        out.extend_from_slice(&new);
    }
    if props.col_widths.len() >= 2 {
        // spra 6: the operand is preceded by its own byte length.
        let op = tdef_table(&props.col_widths, &props.cell_merge);
        out.extend_from_slice(&0xD608u16.to_le_bytes());
        out.push(op.len() as u8);
        out.extend_from_slice(&op);
    }
    if !props.cell_shading.is_empty() {
        // `sprmTDefTableShd`: one `Shd` per cell, in column order.
        let mut op = Vec::with_capacity(props.cell_shading.len() * 10);
        for shading in &props.cell_shading {
            op.extend_from_slice(&table_shd(*shading));
        }
        push_sprm(&mut out, 0xD670, &[op.len() as u8]);
        out.extend_from_slice(&op);
    }
    // `PapxInFkp.cb` counts 2-byte words, not bytes, so a `grpprl` of odd
    // length loses its last byte. Word pads with a single zero — an
    // incomplete `sprm` header that a reader simply stops at.
    if out.len() % 2 == 1 {
        out.push(0);
    }
    out
}

/// A `Colour` operand: `0x00BBGGRR`, zero meaning automatic.
fn bgr(rgb: Option<(u8, u8, u8)>) -> [u8; 4] {
    match rgb {
        Some((r, g, b)) => [r, g, b, 0],
        None => [0; 4],
    }
}

/// `Brc`: `cv`(4) + `dptLineWidth`(1) + `brcType`(1) + `dptSpace`(1) + flags(1),
/// plus the Word 6/95 `Brc80` twin that names an `ico` palette index instead.
fn push_border(out: &mut Vec<u8>, sprm: u16, twin: u16, border: Border) {
    push_sprm(out, sprm, &[8]);
    out.extend_from_slice(&brc(Some(border)));
    push_sprm(out, twin, &brc80(Some(border)));
}

/// A `Shd` operand for `sprmTDefTableShd`. A cell with no shading needs
/// `0xFF000000` in both colour slots, Word's "automatic": zero there means
/// black, and Word fills the cell with it.
fn table_shd(shading: Shading) -> [u8; 10] {
    let colour = |rgb: Option<(u8, u8, u8)>| match rgb {
        Some((r, g, b)) => [r, g, b, 0],
        None => [0, 0, 0, 0xFF],
    };
    let mut op = [0u8; 10];
    op[..4].copy_from_slice(&colour(shading.foreground));
    op[4..8].copy_from_slice(&colour(shading.background));
    op[8..].copy_from_slice(&shading.pattern.to_le_bytes());
    op
}

/// `Brc`: `cv`(4) + `dptLineWidth` + `brcType` + `dptSpace` + flags.
fn brc(border: Option<Border>) -> [u8; 8] {
    let mut op = [0u8; 8];
    let Some(border) = border else {
        return op;
    };
    op[..4].copy_from_slice(&bgr(border.colour));
    op[4] = border.width;
    op[5] = border.kind;
    op[6] = border.space & 0x1F;
    op
}

/// `Brc80`: the Word 6/95 form, which names an `ico` palette index.
fn brc80(border: Option<Border>) -> [u8; 4] {
    match border {
        Some(border) => {
            let ico = colour_ico(border.colour.unwrap_or((0, 0, 0)));
            [border.width, border.kind, ico, border.space & 0x3F]
        }
        None => [0; 4],
    }
}

/// `TDefTableOperand`: a zero lead byte, `itcMac`, then `itcMac + 1` cell
/// centres in twips followed by `itcMac` 20-byte `TC` entries.
fn tdef_table(centres: &[i16], merge: &[u16]) -> Vec<u8> {
    let itc = (centres.len() - 1).min(63) as u8;
    let mut out = Vec::with_capacity(2 + (itc as usize + 1) * 2 + itc as usize * 20);
    out.push(0); // undocumented lead byte, zero in every file we have seen
    out.push(itc);
    for c in &centres[..itc as usize + 1] {
        out.extend_from_slice(&c.to_le_bytes());
    }
    for i in 0..itc as usize {
        // `TC80`: the `TCGRF` word, the cell width, then four `Brc80`.
        let rgf = merge.get(i).copied().unwrap_or(TC_RGF_PLAIN);
        out.extend_from_slice(&rgf.to_le_bytes());
        let width = centres[i + 1] - centres[i];
        out.extend_from_slice(&width.to_le_bytes());
        out.extend_from_slice(&[0u8; 16]);
    }
    out
}

/// The `TCGRF` word Word writes on an ordinary cell: two reserved bits set.
const TC_RGF_PLAIN: u16 = 0x0600;
/// `fVertMerge`: this cell continues the one above it.
const TC_RGF_VERT_MERGE: u16 = 0x0020;
/// `fVertRestart`: this cell is the top of a vertical merge.
const TC_RGF_VERT_RESTART: u16 = 0x0040;

/// A table to be written: the cells plus the column boundaries.
///
/// Word stores a table as ordinary paragraphs whose mark is the cell mark
/// (`U+0007`); the row ends with one more such paragraph carrying `fTtp` and a
/// `TDefTable` operand with the cell centres. `Table` is just a convenient way
/// to build those paragraphs.
#[derive(Clone, Debug, Default)]
pub struct Table {
    pub rows: Vec<Vec<String>>,
    /// `itcMac + 1` cell centres in twips, measured from the left margin.
    pub centres: Vec<i16>,
    /// The borders around and inside the table, on every row-end paragraph.
    pub borders: Option<TableBorders>,
    /// Per-cell shading, indexed by row then column.
    pub shading: Vec<Vec<Option<Shading>>>,
    /// Vertical merges: `(row, column, rows spanned)`, from the top cell down.
    pub merges: Vec<(usize, usize, usize)>,
    /// Horizontal merges: `(row, column, columns spanned)`, from the left cell.
    pub spans: Vec<(usize, usize, usize)>,
    /// Row heights, indexed by row: positive means "at least this many twips",
    /// negative means "exactly" (`sprmTDyaRowHeight`, `0x9407`). A missing
    /// entry means "as tall as the text".
    pub heights: Vec<Option<i16>>,
}

impl Table {
    /// Build a table with equally wide columns (1440 twips = 1 inch each).
    pub fn new(rows: &[&[&str]]) -> Table {
        let columns = rows.iter().map(|r| r.len()).max().unwrap_or(0);
        Table {
            rows: rows
                .iter()
                .map(|r| r.iter().map(|c| (*c).to_string()).collect())
                .collect(),
            centres: (0..=columns).map(|i| (i as i16) * 1440).collect(),
            borders: None,
            shading: Vec::new(),
            merges: Vec::new(),
            spans: Vec::new(),
            heights: Vec::new(),
        }
    }

    /// Merge `columns` cells across, starting at `(row, column)`.
    ///
    /// Word drops the cell boundaries inside the span and widens the first
    /// cell; the cells the span covers must be empty.
    pub fn horizontal_merge(mut self, row: usize, column: usize, columns: usize) -> Self {
        self.spans.push((row, column, columns.max(1)));
        self
    }

    /// Merge `rows` cells downwards, starting at `(row, column)`.
    ///
    /// The cells below stay in the file — a vertically merged table still has
    /// one paragraph per row — but they carry `fVertMerge` and hold no text.
    pub fn vertical_merge(mut self, row: usize, column: usize, rows: usize) -> Self {
        self.merges.push((row, column, rows.max(1)));
        self
    }

    /// The `TCGRF` word for every cell of row `r`, in the row's own cell order.
    fn merge_words(&self, r: usize, columns: &[usize]) -> Vec<u16> {
        let mut words = vec![TC_RGF_PLAIN; columns.len()];
        for &(row, column, span) in &self.merges {
            let Some(at) = columns.iter().position(|c| *c == column) else {
                continue;
            };
            for k in 0..span {
                if row + k != r || row + k >= self.rows.len() {
                    continue;
                }
                words[at] = if k == 0 {
                    TC_RGF_PLAIN | TC_RGF_VERT_MERGE | TC_RGF_VERT_RESTART
                } else {
                    TC_RGF_PLAIN | TC_RGF_VERT_MERGE
                };
            }
        }
        words
    }

    /// Draw `border` on every edge, inside ones included.
    pub fn borders(mut self, borders: TableBorders) -> Self {
        self.borders = Some(borders);
        self
    }

    /// Give row `row` a height: positive twips mean "at least this tall",
    /// negative mean "exactly this tall" (Word writes 40 points "exactly" as
    /// `-800`). Zero means "as tall as the text".
    pub fn row_height(mut self, row: usize, twips: i16) -> Self {
        while self.heights.len() <= row {
            self.heights.push(None);
        }
        self.heights[row] = (twips != 0).then_some(twips);
        self
    }

    /// Fill one cell with a colour (or a pattern, when `shading.pattern` says so).
    pub fn cell_shading(mut self, row: usize, column: usize, shading: Shading) -> Self {
        while self.shading.len() <= row {
            self.shading.push(Vec::new());
        }
        let line = &mut self.shading[row];
        while line.len() <= column {
            line.push(None);
        }
        line[column] = Some(shading);
        self
    }

    /// The paragraphs this table turns into: one per cell, one per row end.
    ///
    /// A table nested inside a cell is *not* supported on the write side: Word
    /// stores one in the same paragraphs with `sprmPItap` = 2 plus
    /// `sprmPFInnerTableCell`/`sprmPFInnerTtp`, and it also moves the inner
    /// row's `TDefTable` out of the `PAPX` (`sprmTDefTable` claims 512 bytes and
    /// ships nine, next to a 4-byte `0x646B` pointer). Writing the depth and the
    /// two flags alone makes Word flatten the inner table into the outer one —
    /// it reads `Tables.Count` = 1 and the inner rows as extra rows — so the
    /// reader parses nested tables (`Doc::tables`) but the writer does not
    /// produce them yet. See docs/doc.md §14.25.
    pub fn paragraphs(&self) -> Vec<Paragraph> {
        let mut out = Vec::new();
        let props = ParaProps { in_table: Some(true), ..ParaProps::default() };
        for (r, row) in self.rows.iter().enumerate() {
            // A row with a horizontal merge has fewer cells than the table has
            // columns: Word widens the first cell and drops the boundary, it
            // does not set a "merged" flag.
            let (centres, columns) = self.row_layout(r);
            for &c in &columns {
                let text = row.get(c).cloned().unwrap_or_default();
                out.push(Paragraph::cell(vec![Run::new(text)], props.clone()));
            }
            // The table's borders and its cell shading live on the row-end
            // paragraph, in the `TAP`, so every row end repeats them.
            let mut end = Paragraph::row_end(&centres);
            end.props.itap = props.itap;
            end.props.table_borders = self.borders;
            end.props.cell_merge = self.merge_words(r, &columns);
            end.props.row_height = self.heights.get(r).copied().flatten();
            if let Some(line) = self.shading.get(r) {
                if line.iter().any(Option::is_some) {
                    end.props.cell_shading = columns
                        .iter()
                        .map(|c| line.get(*c).copied().flatten().unwrap_or_default())
                        .collect();
                }
            }
            out.push(end);
        }
        out
    }

    /// The cell boundaries of row `r`, and the table column each cell starts at.
    fn row_layout(&self, r: usize) -> (Vec<i16>, Vec<usize>) {
        let cells = self.centres.len().saturating_sub(1);
        let mut dropped = Vec::new();
        for &(row, column, span) in &self.spans {
            if row != r {
                continue;
            }
            for k in 1..span {
                dropped.push(column + k);
            }
        }
        let mut centres = Vec::with_capacity(cells + 1);
        let mut columns = Vec::with_capacity(cells);
        for (i, centre) in self.centres.iter().take(cells).enumerate() {
            if dropped.contains(&i) {
                continue;
            }
            centres.push(*centre);
            columns.push(i);
        }
        centres.push(self.centres[cells]);
        (centres, columns)
    }
}

/// A document made of some text, a table, and some more text.
pub fn write_table_document(before: &str, table: &Table, after: &str) -> Vec<u8> {
    let mut paragraphs = Vec::new();
    if !before.is_empty() {
        paragraphs.push(Paragraph::text(before));
    }
    paragraphs.extend(table.paragraphs());
    if !after.is_empty() {
        paragraphs.push(Paragraph::text(after));
    }
    write_document(&paragraphs)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn writes_a_document_the_reader_accepts() {
        let bytes = write_minimal("Hello from the writer.\nSecond paragraph 中文.");
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.fib.n_fib, 0x00C1);
        assert_eq!(doc.fib.table_stream, "1Table");
        assert_eq!(doc.text, "Hello from the writer.\rSecond paragraph 中文.\r");
        assert_eq!(doc.pieces.len(), 1);
        assert!(!doc.pieces[0].compressed);
        let paras = doc.paragraphs();
        assert_eq!(paras, vec!["Hello from the writer.", "Second paragraph 中文."]);
    }

    #[test]
    fn writes_the_formatting_pages_word_insists_on() {
        // Word hangs on a document whose PlcfBteChpx/PlcfBtePapx pairs are
        // empty, so the writer always emits both pages.
        let bytes = write_minimal("One\nTwo\n\u{4e09}");
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.para_runs.len(), 3);
        assert_eq!(doc.paragraphs(), vec!["One", "Two", "\u{4e09}"]);
        // The paragraph boundaries are UTF-16 code units, not UTF-8 bytes.
        let ends: Vec<u32> = doc.para_runs.iter().map(|r| r.fc_end).collect();
        assert_eq!(ends, vec![0x808, 0x810, 0x814]);
    }

    #[test]
    fn characters_are_counted_not_bytes() {
        let bytes = write_minimal("中文测试字符");
        let doc = crate::parse(&bytes).unwrap();
        // Six CJK characters plus the paragraph mark the writer always adds.
        assert_eq!(doc.text.chars().count(), 7);
        assert_eq!(doc.fib.ccp_text, 7);
        assert_eq!(doc.fib.fc_mac - doc.fib.fc_min, 14);
    }

    #[test]
    fn writes_character_formatting() {
        let bold = CharProps {
            bold: Some(true),
            size_half_points: Some(36),
            color: Some(0x0000_00FF),
            ..CharProps::default()
        };
        let paragraph = Paragraph::styled(
            vec![
                Run::new("plain "),
                Run::styled("bold", bold),
                Run::new(" plain again"),
            ],
            ParaProps {
                justify: Some(1),
                dxa_left: Some(720),
                ..ParaProps::default()
            },
        );
        let bytes = write_document(&[paragraph]);
        let doc = crate::parse(&bytes).unwrap();
        let paras = doc.paragraphs_rich();
        assert_eq!(paras.len(), 1);
        let p = &paras[0];
        assert_eq!(p.text, "plain bold plain again");
        assert_eq!(p.props.justify, Some(1));
        assert_eq!(p.props.dxa_left, Some(720));
        assert_eq!(p.runs.len(), 3);
        assert_eq!(p.runs[0].props.bold, None);
        assert_eq!(p.runs[1].props.bold, Some(true));
        assert_eq!(p.runs[1].props.size_half_points, Some(36));
        assert_eq!(p.runs[1].props.color, Some(0x0000_00FF));
        // The spans must line up with the text the reader sliced.
        let bold_text: String = p
            .runs
            .iter()
            .map(|s| s.text(&p.text))
            .collect::<Vec<_>>()
            .join("|");
        assert_eq!(bold_text, "plain |bold| plain again");
    }

    #[test]
    fn writes_an_inline_picture_the_reader_extracts_again() {
        let png = std::fs::read("../../samples/pixel.png").expect("sample png");
        let paragraphs = vec![
            Paragraph::text("before the image"),
            Paragraph::styled(
                vec![Run::picture(InlinePicture::new(png.clone(), 240, 240))],
                ParaProps::default(),
            ),
            Paragraph::text("after the image"),
        ];
        let bytes = write_document(&paragraphs);
        let doc = crate::parse(&bytes).expect("parses");
        assert_eq!(doc.fib.ccp_text as usize, doc.text.chars().count());
        // The picture mark is a real character in the text stream.
        assert!(doc.full_text.contains('\u{1}'));
        let pictures = doc.pictures();
        assert_eq!(pictures.len(), 1, "one picture");
        assert_eq!(pictures[0].kind, office_blip::PictureKind::Png);
        assert_eq!(pictures[0].data, png, "the image round-trips byte for byte");
        assert_eq!(pictures[0].fc, 0, "the first PICF sits at the start of Data");
    }

    #[test]
    fn writes_two_pictures_at_different_offsets() {
        let png = std::fs::read("../../samples/pixel.png").expect("sample png");
        let paragraphs = vec![
            Paragraph::styled(
                vec![Run::picture(InlinePicture::new(png.clone(), 240, 240))],
                ParaProps::default(),
            ),
            Paragraph::text("between"),
            Paragraph::styled(
                vec![Run::picture(InlinePicture::new(png.clone(), 480, 240))],
                ParaProps::default(),
            ),
        ];
        let doc = crate::parse(&write_document(&paragraphs)).expect("parses");
        let pictures = doc.pictures();
        assert_eq!(pictures.len(), 2);
        assert_ne!(pictures[0].fc, pictures[1].fc, "two separate PICF records");
        assert_eq!(pictures[0].data, png);
        assert_eq!(pictures[1].data, png);
    }

    #[test]
    fn writes_many_paragraphs_across_pages() {
        // 40 paragraphs need two PAPX pages (29 runs each), and the reader has
        // to walk both to see every paragraph.
        let paragraphs: Vec<Paragraph> = (0..40)
            .map(|i| Paragraph::text(format!("paragraph {i}")))
            .collect();
        let bytes = write_document(&paragraphs);
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.para_runs.len(), 40);
        assert_eq!(doc.paragraphs().len(), 40);
        assert_eq!(doc.paragraphs()[39], "paragraph 39");
    }

    #[test]
    fn writes_a_table_word_can_see() {
        let table = Table::new(&[&["H1", "H2", "H3"], &["a", "b", "c"]]);
        let bytes = write_table_document("Before", &table, "After");
        let doc = crate::parse(&bytes).unwrap();
        let paras = doc.paragraphs_rich();
        // 1 intro + (3 cells + 1 row end) * 2 rows + 1 outro
        assert_eq!(paras.len(), 10);
        let cells: Vec<&str> = paras
            .iter()
            .filter(|p| p.props.in_table == Some(true) && p.props.ttp != Some(true))
            .map(|p| p.text.as_str())
            .collect();
        assert_eq!(cells, vec!["H1", "H2", "H3", "a", "b", "c"]);
        let rows: Vec<&crate::fmt::Paragraph> =
            paras.iter().filter(|p| p.props.ttp == Some(true)).collect();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].props.col_widths, vec![0, 1440, 2880, 4320]);
        assert_eq!(paras[9].text, "After");
    }

    #[test]
    fn header_and_footer_land_in_the_header_story() {
        let body = vec![Paragraph::text("Body paragraph.")];
        let header = vec![Paragraph::text("Draft header")];
        let footer = vec![Paragraph::text("Draft footer")];
        let bytes = write_document_with(
            &body,
            &HeaderFooter { header: &header, footer: &footer },
        );
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.fib.ccp_text, 16); // "Body paragraph." plus the mark
        assert_ne!(doc.fib.ccp_counts[2], 0, "ccpHdd covers the header story");
        let story = doc.story(crate::Story::Header);
        assert!(story.contains("Draft header\r"), "header story: {story:?}");
        assert!(story.contains("Draft footer\r"), "header story: {story:?}");
        assert_eq!(doc.paragraphs(), vec!["Body paragraph."]);
    }

    #[test]
    fn the_header_story_has_the_shape_word_writes() {
        // Word needs `ccpHdd` to be the story's length minus two and the last
        // `PlcfHdd` cut point to be the story's length; it also wants every
        // slot to hold at least a paragraph mark. Getting any of that wrong
        // makes the document open with no header at all -- the body reads
        // fine, so only `tools/check_header.ps1` notices.
        let body = vec![Paragraph::text("Body paragraph.")];
        let header = vec![Paragraph::text("Draft header")];
        let footer = vec![Paragraph::text("Draft footer")];
        let bytes = write_document_with(&body, &HeaderFooter { header: &header, footer: &footer });
        let doc = crate::parse(&bytes).unwrap();
        let slots = &doc.hdd_slots;
        // Six document-wide separators, six per section, one closing cut point.
        assert_eq!(slots.len(), 14, "slots: {slots:?}");
        assert_eq!(slots[0], 0);
        // A slot's width is the distance to the next cut point.
        assert_eq!(slots[1] - slots[0], 3, "U+0003 then two marks");
        assert_eq!(slots[2] - slots[1], 3, "U+0004 then two marks");
        assert_eq!(slots[3] - slots[2], 0, "the separator slots may stay empty");
        assert_eq!(slots[6] - slots[5], 0, "the separator slots may stay empty");
        assert_eq!(slots[7] - slots[6], 2, "an empty slot still holds two marks");
        assert_eq!(slots[8] - slots[7], 14, "\"Draft header\" plus two marks");
        assert_eq!(slots[9] - slots[8], 2);
        assert_eq!(slots[10] - slots[9], 14, "\"Draft footer\" plus two marks");
        assert_eq!(slots[11] - slots[10], 2);
        assert_eq!(slots[12] - slots[11], 2);
        assert_eq!(*slots.last().unwrap(), doc.fib.ccp_counts[2] + 2);
    }

    #[test]
    fn first_and_even_headers_land_in_their_slots() {
        let body = vec![Paragraph::text("Body.")];
        let header = vec![Paragraph::text("Every-page header")];
        let footer = vec![Paragraph::text("Every-page footer")];
        let first = vec![Paragraph::text("First-page header")];
        let even = vec![Paragraph::text("Even-page header")];
        let documents =
            Documents::new(&header, &footer).first_page(&first, &[]).even_pages(&even, &[]);
        let bytes = write_document_and(&body, &documents);
        let doc = crate::parse(&bytes).expect("parse back");
        assert_eq!(
            doc.header_footer(0),
            Some(("Every-page header".to_string(), "Every-page footer".to_string()))
        );
        assert_eq!(
            doc.first_page_header_footer(0),
            Some(("First-page header".to_string(), String::new()))
        );
        assert_eq!(
            doc.even_page_header_footer(0),
            Some(("Even-page header".to_string(), String::new()))
        );
        // The switches are what make Word look at those slots at all: the
        // first-page one is a section sprm, the even-page one a `DOP` bit.
        let cfb = office_cfb::Cfb::parse(bytes).expect("cfb");
        let wd = cfb.stream("WordDocument").expect("WordDocument");
        assert!(
            wd.windows(3).any(|w| w == [0x0A, 0x30, 0x01]),
            "sprmSFTitlePage is written"
        );
        let table = cfb.stream("1Table").expect("1Table");
        let at = 0x9A + 31 * 8;
        let fc = u32::from_le_bytes([wd[at], wd[at + 1], wd[at + 2], wd[at + 3]]) as usize;
        let lcb = u32::from_le_bytes([wd[at + 4], wd[at + 5], wd[at + 6], wd[at + 7]]) as usize;
        assert_eq!(lcb, 84, "DopBase");
        assert_eq!(table[fc] & 0x01, 0x01, "fFacingPages");
    }

    #[test]
    fn a_document_without_a_header_has_no_header_story() {
        let bytes = write_minimal("Only the body.");
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.fib.ccp_counts[2], 0);
        assert!(doc.story(crate::Story::Header).is_empty());
    }
    #[test]
    fn footnotes_land_in_the_footnote_story() {
        let body = vec![
            Paragraph::text(format!(
                "Body one comes before the mark.{FOOTNOTE_MARK} and continues after it."
            )),
            Paragraph::text(format!("Body two is short.{FOOTNOTE_MARK}")),
            Paragraph::text("Body three has no note."),
        ];
        let notes = vec![
            vec![Paragraph::text("first note")],
            vec![Paragraph::text("second note, longer than the first")],
        ];
        let bytes = write_document_with_footnotes(&body, &Documents::default().notes(&notes));
        let doc = crate::parse(&bytes).unwrap();
        let main = doc.story(crate::Story::Main);
        let [ccp_text, ccp_ftn, ..] = doc.fib.ccp_counts;
        assert_eq!(main.chars().count() as u32, ccp_text);
        assert_eq!(doc.fib.ccp_text, ccp_text, "the marks count as body characters");
        assert_eq!(main.matches(FOOTNOTE_MARK).count(), 2);
        // Each note is its mark, its text and a paragraph mark; the story ends
        // with one more paragraph mark. No space follows the mark (Word types
        // one itself in its own files, but reads ours without it).
        assert_eq!(ccp_ftn, 1 + 10 + 1 + 1 + 34 + 1 + 1);
        let story = doc.story(crate::Story::Footnote);
        assert_eq!(
            story,
            format!(
                "{mark}first note\r{mark}second note, longer than the first\r\r",
                mark = FOOTNOTE_MARK
            ),
        );
        // `PlcffndRef` lists the marks' own positions and closes one past every
        // story.
        let mut marks: Vec<u32> = main
            .chars()
            .enumerate()
            .filter(|(_, ch)| *ch == FOOTNOTE_MARK)
            .map(|(i, _)| i as u32)
            .collect();
        let hdd = doc.fib.ccp_counts[2];
        // One CP per mark plus a closing CP one past every story, so the header
        // story counts too.
        marks.push(ccp_text + ccp_ftn + hdd + 1);
        assert_eq!(doc.footnote_slots, marks);
        // `PlcffndTxt` is two past the note count: one cut point per note, then
        // the closing pair Word writes (`[0, 13, 50, 53]` for two notes).
        assert_eq!(doc.footnote_text_slots.len(), 4);
        assert_eq!(doc.footnote_text_slots[0], 0);
        let described = doc.footnote_text_slots.windows(2).all(|w| w[0] < w[1]);
        assert!(described, "slots must increase: {:?}", doc.footnote_text_slots);
        assert!(hdd > 0, "a footnote document carries a separator story");
    }

    #[test]
    fn custom_endnote_marks_ride_in_the_text() {
        // The endnote pair takes the same `FRD` bits as the footnote pair.
        let body = vec![
            Paragraph::text(format!("Starred.{ENDNOTE_MARK}")),
            Paragraph::text(format!("Numbered.{ENDNOTE_MARK}")),
        ];
        let endnotes = vec![
            vec![Paragraph::text("star endnote")],
            vec![Paragraph::text("numbered endnote")],
        ];
        let marks = [Some('*'), None];
        let documents = Documents::default().endnotes(&endnotes).endnote_marks(&marks);
        let bytes = write_document_with_footnotes(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        let main = doc.story(crate::Story::Main);
        assert!(main.starts_with("Starred.*"), "body was {main:?}");
        assert!(main.contains(&FOOTNOTE_MARK.to_string()), "the auto note keeps 0x02");
        let story = doc.story(crate::Story::Endnote);
        assert!(story.starts_with("*star endnote"), "story was {story:?}");
        assert!(story.contains(&format!("{FOOTNOTE_MARK}numbered endnote")));
        assert_eq!(doc.endnote_auto, vec![false, true]);
        assert_eq!(doc.endnote_marks(), vec![Some('*'), None]);
    }

    #[test]
    fn custom_footnote_marks_ride_in_the_text() {
        // A custom-marked note puts its literal character in the body and at
        // the head of its story; the auto-numbered one keeps `0x02`.
        let body = vec![
            Paragraph::text(format!("Starred.{FOOTNOTE_MARK}")),
            Paragraph::text(format!("Numbered.{FOOTNOTE_MARK}")),
        ];
        let notes = vec![vec![Paragraph::text("star note")], vec![Paragraph::text("auto note")]];
        let marks = [Some('*'), None];
        let documents = Documents::default().notes(&notes).note_marks(&marks);
        let bytes = write_document_with_footnotes(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        let main = doc.story(crate::Story::Main);
        assert!(main.starts_with("Starred.*"), "body was {main:?}");
        assert!(main.contains(&FOOTNOTE_MARK.to_string()), "the auto note keeps 0x02");
        let story = doc.story(crate::Story::Footnote);
        assert!(story.starts_with("*star note"), "story was {story:?}");
        assert!(story.contains(&format!("{FOOTNOTE_MARK}auto note")));
    }

    #[test]
    fn footnote_closing_cps_agree_across_the_three_tables() {
        let body = vec![Paragraph::text(format!("Alpha beta gamma.{FOOTNOTE_MARK}"))];
        let notes = vec![vec![Paragraph::text("one note")]];
        let bytes = write_document_with_footnotes(&body, &Documents::default().notes(&notes));
        let doc = crate::parse(&bytes).unwrap();
        let [ccp_text, ccp_ftn, ccp_hdd, ..] = doc.fib.ccp_counts;
        assert_eq!((ccp_text, ccp_ftn), (19, 11), "body plus its paragraph mark");
        // The note story is mark, text, two paragraph marks; Word would write 12
        // because it also drops a space after the mark.
        assert_eq!(doc.story(crate::Story::Footnote), format!("{FOOTNOTE_MARK}one note\r\r"));
        // `PlcffndRef` ends one past every story, and `Plcfsed` closes on the
        // same value -- Word refuses a file where they differ by even one and
        // then blames the header story.
        assert_eq!(doc.footnote_slots, vec![17, ccp_text + ccp_ftn + ccp_hdd + 1]);
        // `PlcffndTxt` closes two past the note story, like Word's `[0, 11, 14]`
        // for a twelve-character story.
        assert_eq!(doc.footnote_text_slots, vec![0, ccp_ftn - 1, ccp_ftn + 2]);
    }

    #[test]
    fn notes_and_a_header_share_one_stream() {
        let body = vec![Paragraph::text(format!("Body.{FOOTNOTE_MARK}"))];
        let notes = vec![vec![Paragraph::text("a note")]];
        let header = vec![Paragraph::text("Draft header")];
        let footer = vec![Paragraph::text("Draft footer")];
        let documents = Documents::new(&header, &footer).notes(&notes);
        let bytes = write_document_with_footnotes(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        let [ccp_text, ccp_ftn, ccp_hdd, ..] = doc.fib.ccp_counts;
        assert!(ccp_text > 0 && ccp_ftn > 0 && ccp_hdd > 0, "{:?}", doc.fib.ccp_counts);
        assert_eq!(doc.story(crate::Story::Main), format!("Body.{FOOTNOTE_MARK}\r"));
        assert!(doc.story(crate::Story::Footnote).contains("a note"));
        assert_eq!(doc.header_footer(0).unwrap(), ("Draft header".into(), "Draft footer".into()));
        // Every PLC closes one past the three stories.
        assert_eq!(doc.footnote_slots.last(), Some(&(ccp_text + ccp_ftn + ccp_hdd + 1)));
        // One piece per story keeps Word reading each at the right place.
        assert_eq!(doc.pieces.len(), 3);
        // ...and the last piece reaches past the counted text. A header that
        // closes the file carries two uncounted marks of its own; Word needs at
        // least one such byte, because a table that ends exactly on the `ccp*`
        // sum costs the header story (docs/doc.md §14.7).
        assert_eq!(doc.pieces.last().unwrap().cp_end, ccp_text + ccp_ftn + ccp_hdd + 2);
    }

    #[test]
    fn endnotes_land_in_the_endnote_story() {
        let body = vec![
            Paragraph::text(format!("Body{FOOTNOTE_MARK} with a footnote.")),
            Paragraph::text(format!("Body{ENDNOTE_MARK} with an endnote.")),
        ];
        let notes = vec![vec![Paragraph::text("a note")]];
        let endnotes = vec![vec![Paragraph::text("an endnote")]];
        let documents = Documents::new(&[], &[]).notes(&notes).endnotes(&endnotes);
        let bytes = write_document_with_footnotes(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        let [ccp_text, ccp_ftn, ccp_hdd, _mcr, _atn, ccp_edn, ..] = doc.fib.ccp_counts;
        assert!(ccp_ftn > 0 && ccp_hdd > 0 && ccp_edn > 0, "{:?}", doc.fib.ccp_counts);
        // The source text carries a different character for each kind, but the
        // stream carries `0x02` for both: only the PLC says which is which.
        let main = doc.story(crate::Story::Main);
        assert_eq!(main.matches(FOOTNOTE_MARK).count(), 2, "{main:?}");
        assert!(!main.contains(ENDNOTE_MARK));
        assert_eq!(doc.story(crate::Story::Footnote), format!("{FOOTNOTE_MARK}a note\r\r"));
        assert_eq!(doc.story(crate::Story::Endnote), format!("{FOOTNOTE_MARK}an endnote\r\r"));
        let closing = ccp_text + ccp_ftn + ccp_hdd + ccp_edn + 1;
        assert_eq!(doc.footnote_slots, vec![4, closing]);
        // The first paragraph is `Body`, the mark and seventeen characters of
        // text plus its paragraph mark: the second mark lands at CP 27.
        assert_eq!(doc.endnote_slots, vec![27, closing]);
        assert_eq!(doc.endnote_text_slots, vec![0, ccp_edn - 1, ccp_edn + 2]);
        assert_eq!(doc.pieces.len(), 4, "one piece per story");
        // The endnote story carries one paragraph mark the counts do not know
        // about, so the piece table covers one character past the summed
        // `ccp*`. Without it Word 2016 builds no header story for the section.
        let counted = ccp_text + ccp_ftn + ccp_hdd + ccp_edn;
        assert_eq!(doc.pieces.last().unwrap().cp_end, counted + 1);
    }

    #[test]
    fn the_piece_table_covers_one_uncounted_character_per_compound_document() {
        // Every document with a sub-story (a note, a comment, a header) ends
        // its last piece one past `sum(ccp*)`; a plain document ends on the
        // sum, exactly as the Word files in `samples/ms` do.
        let header = [Paragraph::text("H")];
        let notes = [vec![Paragraph::text("a note")]];
        let comments = [CommentSpec {
            author: "Jamie Yates",
            initials: "jy",
            text: "a remark",
        }];
        let cases: [(Documents, Vec<Paragraph>); 3] = [
            (Documents::new(&header, &[]), vec![Paragraph::text("plain body")]),
            (
                Documents::new(&[], &[]).endnotes(&notes),
                vec![Paragraph::text(format!("body{ENDNOTE_MARK}"))],
            ),
            (
                Documents::new(&[], &[]).comments(&comments),
                vec![Paragraph::text(format!("body{COMMENT_MARK}"))],
            ),
        ];
        for (documents, body) in cases {
            let bytes = write_document_and(&body, &documents);
            let doc = crate::parse(&bytes).unwrap();
            let counted: u32 = [0, 1, 2, 4, 5].iter().map(|i| doc.fib.ccp_counts[*i]).sum();
            let compound = counted > doc.fib.ccp_counts[0];
            let end = doc.pieces.last().unwrap().cp_end;
            if compound {
                assert!(end > counted, "piece ends on {end}, counted {counted}");
            } else {
                assert_eq!(end, counted);
            }
            assert_eq!(doc.fib.fc_mac - doc.fib.fc_min, 2 * end, "fcMac tracks the pieces");
        }
    }

    #[test]
    fn page_setup_lands_in_the_section_properties() {
        // The sprms are `sprmSXaPage` 0xB01F, `sprmSYaPage` 0xB020,
        // `sprmSDxaLeft` 0xB021, `sprmSDxaRight` 0xB022 and, when the margins
        // are given, `sprmSDyaTop` 0x9023 and `sprmSDyaBottom` 0x9024 -- the
        // codes Word writes in `samples/ms/page-*.doc`.
        let body = vec![Paragraph::text("A page.")];
        let page = PageSetup::letter().landscape().margins(1440, 720, 1080, 900);
        let bytes = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.page, Some(page), "landscape swaps the page's sides");
        assert_eq!(page.width, 15840);
        assert_eq!(page.height, 12240);
        // A document without a page setup keeps the writer's default and says
        // nothing about the top and bottom margins.
        let plain = write_minimal("A page.");
        let doc = crate::parse(&plain).unwrap();
        assert_eq!(
            doc.page,
            Some(PageSetup {
                width: 12240,
                height: 15840,
                left: 1800,
                right: 1800,
                top: None,
                bottom: None,
                columns: None,
                border: None,
                start: crate::SectionStart::NewPage,
            })
        );
    }

    #[test]
    fn sections_get_their_own_page_setups() {
        // A two-section document: A4 portrait, then A4 turned on its side.
        // Word reads `Plcfsed` `[0, 19, 40]` from `samples/ms/sections2.doc`
        // for exactly this shape, with the first section's text ending in
        // `"Portrait section.\r\u{0c}"`.
        let first = vec![Paragraph::text("Portrait section.")];
        let second = vec![Paragraph::text("Landscape section.")];
        let portrait = PageSetup::a4();
        let landscape = PageSetup::a4().landscape();
        let sections = [
            SectionSpec::new(&first).page(portrait),
            SectionSpec::new(&second).page(landscape),
        ];
        let bytes = write_document_sections(&sections);
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.sections, vec![portrait, landscape]);
        assert_eq!(doc.sections[1].width, 16838);
        // The section mark belongs to the section it ends, so it sits in the
        // text before the second body paragraph.
        assert!(doc.text.contains('\u{0c}'), "text was {:?}", doc.text);
    }

    #[test]
    fn lists_carry_their_markers_and_levels() {
        // Two lists: a bulleted one and a numbered one. Word's own
        // `samples/ms/lists.doc` shows a bullet level with `nfc = 0x17` and a
        // literal single-character `xst`, and a numbered level with `nfc = 0`
        // whose `xst` is the template with a placeholder code point.
        let lists = [ListSpec::bullets('\u{2022}'), ListSpec::numbers("1.")];
        let bullet = Paragraph {
            props: ParaProps { ilfo: Some(1), ilvl: Some(0), ..ParaProps::default() },
            ..Paragraph::text("item")
        };
        let number = Paragraph {
            props: ParaProps { ilfo: Some(2), ilvl: Some(0), ..ParaProps::default() },
            ..Paragraph::text("step")
        };
        let paras = vec![bullet, number];
        let documents = Documents::new(&[], &[]).lists(&lists);
        let bytes = write_document_and(&paras, &documents);
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.lists.len(), 2);
        assert_eq!(doc.list_overrides.len(), 2);
        let rich = doc.paragraphs_rich();
        let b = rich[0].list.clone().expect("the bullet paragraph joins a list");
        assert_eq!(b.kind, crate::fmt::ListKind::Bullet);
        assert_eq!(b.text, "\u{2022}");
        let n = rich[1].list.clone().expect("the numbered paragraph joins a list");
        assert_eq!(n.kind, crate::fmt::ListKind::Number);
        assert_eq!(n.text, "1.");
        assert_eq!(n.start, 1);
    }

    #[test]
    fn a_document_without_lists_keeps_the_pairs_at_zero() {
        let bytes = write_document(&[Paragraph::text("plain")]);
        let doc = crate::parse(&bytes).unwrap();
        assert!(doc.lists.is_empty());
        assert!(doc.list_overrides.is_empty());
        assert!(doc.paragraphs_rich()[0].list.is_none());
    }

    #[test]
    fn an_endnote_story_starts_where_the_counts_put_it() {
        // `ccpHdd` stops two characters short of the header story's trailing
        // marks, and its last cut point reaches two characters past `ccpHdd`
        // into whatever story follows -- exactly what Word writes for
        // `samples/ms/header-note.doc` (header story 49 characters, `ccpHdd = 49`,
        // last cut point 51). Those two overhang characters are the story's own
        // paragraph marks; the endnote story still begins at the `ccp*` sum, so
        // both a visible header and readable endnotes coexist.
        let body = vec![Paragraph::text(format!("Body{ENDNOTE_MARK}."))];
        let header = vec![Paragraph::text("Draft header")];
        let endnotes = vec![vec![Paragraph::text("an endnote")]];
        let documents = Documents::new(&header, &[]).endnotes(&endnotes);
        let bytes = write_document_with_footnotes(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        let slots = &doc.hdd_slots;
        assert_eq!(*slots.last().unwrap(), doc.fib.ccp_counts[2] + 2);
        assert!(doc.story(crate::Story::Header).contains("Draft header"));
        assert_eq!(doc.story(crate::Story::Endnote), format!("{FOOTNOTE_MARK}an endnote\r\r"));
    }

    #[test]
    fn endnote_fib_pairs_are_forty_six_and_forty_seven() {
        let body = vec![Paragraph::text(format!("Body{ENDNOTE_MARK}."))];
        let endnotes = vec![vec![Paragraph::text("only")]];
        let documents = Documents::new(&[], &[]).endnotes(&endnotes);
        let bytes = write_document_with_footnotes(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        // Pairs 4 and 5 are the annotation PLCs; an endnote written there is
        // invisible to Word, which reports the file as damaged.
        assert!(!doc.endnote_slots.is_empty());
        assert!(!doc.endnote_text_slots.is_empty());
        assert!(doc.footnote_slots.is_empty(), "no footnotes were written");
    }

    #[test]
    fn field_characters_are_marked_special() {
        let text = field("PAGE", "1");
        assert_eq!(text, "\u{13} PAGE \u{14}1\u{15}");
        let paragraphs = [Paragraph::text(&text)];
        let bytes = write_document(&paragraphs);
        // `sprmCFSpec` with the value 1, in some CHPX.
        assert!(
            bytes.windows(3).any(|w| w == [0x55, 0x08, 0x01]),
            "no sprmCFSpec in the document"
        );
    }

    #[test]
    fn every_field_is_read_back_with_its_cached_result() {
        // A plain field, a hyperlink, and a nested one: the `IF` result contains
        // a `PAGE` field, which Word shows as the page number.
        let nested = "\u{13} IF \u{13} PAGE \u{14}7\u{15} > 5 \u{14}yes\u{15}";
        let paragraphs = [
            Paragraph::text(format!("start {}", page_field("3"))),
            Paragraph::text(hyperlink("https://example.com/x", "the site")),
            Paragraph::text(nested),
        ];
        let doc = crate::parse(&write_document(&paragraphs)).unwrap();
        let fields = doc.fields();
        let codes: Vec<&str> = fields.iter().map(|f| f.code.as_str()).collect();
        assert_eq!(
            codes,
            [
                "PAGE",
                "HYPERLINK \"https://example.com/x\"",
                "IF \u{13} PAGE \u{14}7\u{15} > 5",
                "PAGE",
            ]
        );
        assert_eq!(fields[0].result, "3");
        assert_eq!(fields[1].result, "the site");
        // The `IF` shows only "yes": the nested `PAGE` and the comparison are
        // part of its instruction, not of the result Word displays.
        assert_eq!(fields[2].result, "yes");
        assert_eq!(fields[3].result, "7");
        // The `flt` type codes come back from `PlcffldMom`, so a reader can tell
        // a page number from a link without pattern-matching the instruction.
        let kinds: Vec<u8> = fields.iter().map(|f| f.kind).collect();
        assert_eq!(kinds, [33, 88, 7, 33]);
    }

    #[test]
    fn field_type_codes_are_what_word_writes() {
        // `tools/tmp_fieldtypes.ps1` asks Word to insert one field of every
        // `wdField*` type and prints `Field.Type`; these are the ones the map
        // got wrong before that measurement, plus the four in the docs.
        let code = |instruction: &str| {
            let chars: Vec<char> = instruction.chars().collect();
            super::field_type_code(&chars)
        };
        assert_eq!(code(" PAGE \\u{14}1\\u{15}"), 33);
        assert_eq!(code(" /\\u{14}1\\u{15}"), 0, "a bare expression is not an = field");
        assert_eq!(code(" = 2 * 3 \\u{14}6\\u{15}"), 34);
        assert_eq!(code(" IF \\u{13} PAGE \\u{14}7\\u{15} > 5 \\u{14}yes\\u{15}"), 7);
        assert_eq!(code(" INDEX \\u{14}1\\u{15}"), 8);
        assert_eq!(code(" STYLEREF \"Heading 1\" \\u{14}One\\u{15}"), 10);
        assert_eq!(code(" AUTONUMOUT \\u{14}I.\\u{15}"), 52);
        assert_eq!(code(" AUTONUMLGL \\u{14}I.\\u{15}"), 53);
        assert_eq!(code(" AUTONUM \\u{14}1\\u{15}"), 54);
        assert_eq!(code(" INCLUDETEXT \"a.docx\" \\u{14}x\\u{15}"), 68);
        assert_eq!(code(" AUTOTEXT \"note\" \\u{14}x\\u{15}"), 79);
        assert_eq!(code(" LISTNUM \\u{14}1\\u{15}"), 90);
        // Case and extra words: only the first word counts.
        assert_eq!(code(" numpages \\u{14}2\\u{15}"), 26);
        assert_eq!(code(" DOCPROPERTY \"Title\" \\u{14}T\\u{15}"), 85);
        // An instruction the table does not list stays zero, which Word reports
        // as `wdFieldEmpty` but still shows the cached result for.
        assert_eq!(code(" NOSUCHFIELD \\u{14}x\\u{15}"), 0);
    }

    #[test]
    fn every_field_character_is_listed_in_plcffldmom() {
        // Word keeps the field code but drops the cached result unless the
        // FIB pair 16 table lists every field character: the begin mark with
        // its `wdField*` type, the separator as 0xFF and the end as 0x80.
        let paragraphs = [
            Paragraph::text(page_field("7")),
            Paragraph::text(hyperlink("https://example.com/x", "the site")),
        ];
        let bytes = write_document(&paragraphs);
        let cfb = office_cfb::Cfb::parse(bytes).unwrap();
        let wd = cfb.stream("WordDocument").unwrap();
        let u32_at = |i: usize| u32::from_le_bytes([wd[i], wd[i + 1], wd[i + 2], wd[i + 3]]);
        let at = 0x9A + 16 * 8;
        let (fc, lcb) = (u32_at(at) as usize, u32_at(at + 4) as usize);
        assert!(lcb > 0, "pair 16 is empty");
        let table =
            cfb.stream(if wd[0x0B] & 0x02 != 0 { "1Table" } else { "0Table" }).unwrap();
        let plc = &table[fc..fc + lcb];
        let n = (lcb - 4) / 6;
        let entries: Vec<u16> = (0..n)
            .map(|i| {
                let o = (n + 1) * 4 + i * 2;
                u16::from_le_bytes([plc[o], plc[o + 1]])
            })
            .collect();
        assert_eq!(entries, [0x2113, 0xFF14, 0x8015, 0x5813, 0xFF14, 0x8015]);
    }

    #[test]
    fn a_table_of_contents_keeps_its_cached_entries() {
        let entries = table_of_contents_with(&[
            TocEntry::new("Chapter one", 1),
            TocEntry::new("Chapter two", 2),
        ]);
        let paragraphs: Vec<Paragraph> =
            entries.iter().map(|p| Paragraph::text(p.runs[0].text.clone())).collect();
        let doc = crate::parse(&write_document(&paragraphs)).unwrap();
        let fields = doc.fields();
        assert!(fields[0].code.starts_with("TOC "), "{:?}", fields[0].code);
        // One paragraph per entry, so the cached result runs them together
        // with the paragraph marks Word shows between them.
        assert_eq!(fields[0].result, "Chapter one\t1\rChapter two\t2");
        assert!(fields[1].code.contains("_Toc90000001"), "{:?}", fields[1].code);
        assert_eq!(fields[1].result, "Chapter one	1");
        // `TOC` is `flt` 13; the entry wrapping the bookmark is a `HYPERLINK`
        // (88), with the page number a `PAGEREF` (37) inside it.
        assert_eq!(fields[0].kind, 13);
        assert_eq!(fields[1].kind, 88);
    }

    #[test]
    fn character_shading_round_trips() {
        let body = [Paragraph::styled(
            vec![
                Run::new("plain "),
                Run::styled(
                    "yellow",
                    CharProps {
                        shading: Some(Shading::fill((255, 255, 0))),
                        ..CharProps::default()
                    },
                ),
                Run::styled(
                    "auto",
                    CharProps {
                        shading: Some(Shading {
                            pattern: 0,
                            foreground: None,
                            background: None,
                        }),
                        ..CharProps::default()
                    },
                ),
            ],
            ParaProps::default(),
        )];
        let bytes = write_document(&body);
        let doc = crate::parse(&bytes).expect("parse back");
        let spans = &doc.paragraphs_rich()[0].runs;
        assert_eq!(spans[0].props.shading, None, "no shading by default");
        // A character's fill is `Shd`'s background colour: `cvFore` stays
        // automatic, exactly as Word writes it.
        assert_eq!(
            spans[1].props.shading,
            Some(Shading {
                pattern: 0,
                foreground: None,
                background: Some((255, 255, 0))
            }),
            "{spans:?}"
        );
        assert_eq!(
            spans[2].props.shading,
            Some(Shading {
                pattern: 0,
                foreground: None,
                background: None
            })
        );
    }

    #[test]
    fn a_hyperlink_is_a_field_with_a_url() {
        let text = hyperlink("https://example.com/page", "click me");
        assert_eq!(text, "\u{13} HYPERLINK \"https://example.com/page\" \u{14}click me\u{15}");
        let paragraphs = [Paragraph::text(&text)];
        let bytes = write_document(&paragraphs);
        let doc = crate::parse(&bytes).unwrap();
        let main = doc.story(crate::Story::Main);
        assert!(main.contains("HYPERLINK \"https://example.com/page\""), "{main:?}");
        assert!(main.contains("click me"));
    }

    #[test]
    fn close_gaps_fills_holes_and_pins_the_ends() {
        // A note's reference mark is pushed on its own, so the paragraph after
        // it starts one character late. A `rgfc` array stores only the first
        // run's start and every run's end, which hides such a hole inside a
        // page -- it only bites when a formatting page begins on it, and Word
        // then spins forever (`samples/sw-3-both.doc`). `close_gaps` hands the
        // mark to the paragraph that follows it.
        let mut runs = vec![
            (2048, 2084, ParaProps::default()),
            (2086, 2100, ParaProps::default()),
        ];
        close_gaps(&mut runs, 2048, 2104);
        assert_eq!(runs[0], (2048, 2084, ParaProps::default()));
        assert_eq!(runs[1].0, 2084, "the hole must be closed");
        assert_eq!(runs[1].1, 2104, "the last run must reach fc_mac");
    }

    #[test]
    fn paragraph_runs_cover_the_whole_text_stream() {
        let body = vec![
            Paragraph::text(format!("Paragraph 0 body{FOOTNOTE_MARK}")),
            Paragraph::text("Paragraph 1 body"),
            Paragraph::text(format!("Paragraph 2 body{ENDNOTE_MARK}")),
        ];
        let notes = vec![vec![Paragraph::text("footnote text")]];
        let endnotes = vec![vec![Paragraph::text("endnote text")]];
        let documents = Documents::new(&[], &[]).notes(&notes).endnotes(&endnotes);
        let bytes = write_document_with_footnotes(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        assert!(doc.fib.ccp_counts[1] > 0 && doc.fib.ccp_counts[5] > 0);
        let mut expected = doc.fib.fc_min;
        for run in &doc.para_runs {
            assert_eq!(run.fc_start, expected, "hole before {run:?}");
            expected = run.fc_end;
        }
        assert_eq!(expected, doc.fib.fc_mac, "the last run must reach fc_mac");
    }

    #[test]
    fn comments_land_in_the_annotation_story() {
        let body = vec![
            Paragraph::text(format!("First para with a note.{COMMENT_MARK}")),
            Paragraph::text(format!("Second para also noted.{COMMENT_MARK}")),
        ];
        let comments = [
            CommentSpec { author: "Jamie Yates", initials: "jy", text: "please cite this" },
            CommentSpec { author: "Alex Lee", initials: "al", text: "second remark here" },
        ];
        let documents = Documents::new(&[], &[]).comments(&comments);
        let bytes = write_document_and(&body, &documents);
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.comments.len(), 2);
        assert_eq!(doc.comments[0].initials, "jy");
        assert_eq!(doc.comments[0].text, "please cite this");
        assert_eq!(doc.comments[1].initials, "al");
        assert_eq!(doc.comments[1].text, "second remark here");
        // The anchors are the `0x05` characters in the main text.
        let main = doc.story(crate::Story::Main);
        let marks: Vec<u32> = main
            .char_indices()
            .filter(|(_, c)| *c == '\u{5}')
            .map(|(i, _)| i as u32)
            .collect();
        assert_eq!(marks.len(), 2, "main text: {main:?}");
        assert_eq!(doc.comments[0].anchor, marks[0]);
        assert_eq!(doc.comments[1].anchor, marks[1]);
        assert!(doc.fib.ccp_counts[4] > 0, "the annotation story has length");
        assert_eq!(doc.fib.ccp_counts[1], 0, "no footnote story");
        assert_eq!(doc.fib.ccp_counts[5], 0, "no endnote story");
    }

    #[test]
    fn a_document_without_comments_keeps_the_pairs_at_zero() {
        let bytes = write_document(&[Paragraph::text("plain")]);
        let doc = crate::parse(&bytes).unwrap();
        assert!(doc.comments.is_empty());
        assert_eq!(doc.fib.ccp_counts[4], 0);
    }

    #[test]
    fn bookmarks_land_in_the_three_tables() {
        let paragraphs = [
            Paragraph::text("Alpha target line."),
            Paragraph::text("Beta target line."),
            Paragraph::text("Tail line."),
        ];
        let bookmarks = [
            BookmarkSpec { name: "alpha", start: (0, 6), end: (0, 12) },
            BookmarkSpec { name: "beta", start: (1, 0), end: (1, 4) },
            BookmarkSpec { name: "tail", start: (2, 0), end: (2, 5) },
        ];
        let docs = Documents::new(&[], &[]).bookmarks(&bookmarks);
        let bytes = write_document_and(&paragraphs, &docs);
        let doc = crate::parse(&bytes).expect("parse back");
        assert_eq!(doc.bookmarks.len(), 3, "{:?}", doc.bookmarks);
        assert_eq!(doc.bookmarks[0].name, "alpha");
        assert_eq!((doc.bookmarks[0].start, doc.bookmarks[0].end), (6, 12));
        assert_eq!(doc.bookmarks[1].name, "beta");
        assert_eq!((doc.bookmarks[1].start, doc.bookmarks[1].end), (19, 23));
        assert_eq!(doc.bookmarks[2].name, "tail");
        let tail: String = doc.text.chars().skip(37).take(5).collect();
        assert_eq!(tail, "Tail ");
    }

    #[test]
    fn a_document_without_bookmarks_keeps_the_pairs_at_zero() {
        let bytes = write_document(&[Paragraph::text("plain")]);
        let doc = crate::parse(&bytes).unwrap();
        assert!(doc.bookmarks.is_empty());
        assert!(doc.fib.ccp_counts[0] > 0);
    }

    #[test]
    fn styles_land_in_the_sheet_with_their_properties() {
        let heading = StyleSpec::new("Heading 1")
            .para(ParaProps {
                dya_before: Some(480),
                outline_level: Some(0),
                justify: Some(1),
                ..ParaProps::default()
            })
            .char_props(CharProps {
                size_half_points: Some(28),
                ..CharProps::default()
            });
        let body = StyleSpec::new("Body Text");
        let styles = [heading, body];
        let paragraphs = [
            Paragraph {
                props: ParaProps { style_id: Some(15), ..ParaProps::default() },
                ..Paragraph::text("Report title")
            },
            Paragraph {
                props: ParaProps { style_id: Some(16), ..ParaProps::default() },
                ..Paragraph::text("Body paragraph.")
            },
        ];
        let docs = Documents::new(&[], &[]).styles(&styles);
        let bytes = write_document_and(&paragraphs, &docs);
        let doc = crate::parse(&bytes).expect("parse back");
        // Slots 0..15 are Word's own styles; the caller's follow.
        assert_eq!(doc.styles.len(), 17);
        assert_eq!(doc.styles[0].name.as_deref(), Some("Normal"));
        assert_eq!(doc.styles[10].name.as_deref(), Some("Default Paragraph Font"));
        assert_eq!(doc.styles[15].name.as_deref(), Some("Heading 1"));
        assert_eq!(doc.styles[15].para.dya_before, Some(480));
        assert_eq!(doc.styles[15].para.outline_level, Some(0));
        // The style's first `UPX` opens with its own `istd`, so a reader that
        // does not skip those two bytes sees no properties at all.
        assert_eq!(doc.styles[15].para.justify, Some(1));
        assert_eq!(doc.styles[15].char.size_half_points, Some(28));
        assert_eq!(doc.styles[16].name.as_deref(), Some("Body Text"));
        // And the paragraphs point at them.
        assert_eq!(doc.para_runs[0].props.style_id, Some(15));
        assert_eq!(doc.para_runs[1].props.style_id, Some(16));
    }

    #[test]
    fn every_style_record_is_an_even_number_of_bytes() {
        // Word throws the whole stylesheet away when a record is odd, which is
        // easy to trip: a two-byte `istd` plus an odd-length name is odd.
        let styles = [
            StyleSpec::new("A"),
            StyleSpec::new("Body Text"),
            StyleSpec::new("Heading 1").char_props(CharProps {
                bold: Some(true),
                ..CharProps::default()
            }),
        ];
        let sheet = stsh_bytes(&styles);
        let cb_stshi = u16::from_le_bytes([sheet[0], sheet[1]]) as usize;
        let cstd = u16::from_le_bytes([sheet[2], sheet[3]]) as usize;
        assert_eq!(cstd, 18, "15 built-in slots plus three styles");
        let mut at = 2 + cb_stshi;
        for slot in 0..cstd {
            let cb = u16::from_le_bytes([sheet[at], sheet[at + 1]]) as usize;
            assert_eq!(cb % 2, 0, "slot {slot} is {cb} bytes");
            at += 2 + cb;
        }
        assert_eq!(at, sheet.len(), "the records fill the sheet exactly");
    }

    #[test]
    fn line_spacing_round_trips() {
        use crate::fmt::LineSpacing;
        let spacing = [
            LineSpacing::single(),
            LineSpacing::one_and_a_half(),
            LineSpacing::double(),
            LineSpacing::Exactly(360),
            LineSpacing::AtLeast(400),
        ];
        let body: Vec<Paragraph> = spacing
            .iter()
            .map(|spacing| Paragraph {
                props: ParaProps { line_spacing: Some(*spacing), ..ParaProps::default() },
                ..Paragraph::text("spaced")
            })
            .collect();
        let bytes = write_document(&body);
        let doc = crate::parse(&bytes).expect("parse back");
        let found: Vec<Option<LineSpacing>> = doc
            .para_runs
            .iter()
            .map(|run| run.props.line_spacing)
            .collect();
        let want: Vec<Option<LineSpacing>> = spacing.iter().copied().map(Some).collect();
        assert_eq!(found, want);
        // The exact rule really is the negative half of `dyaLine`.
        assert_eq!(LineSpacing::Exactly(360).lspd(), (0u16.wrapping_sub(360), 0));
    }

    #[test]
    fn table_borders_and_cell_shading_round_trip() {
        // `sprmTTableBorders` (0xD613) keeps all six edges on the row-end
        // paragraph; `sprmTDefTableShd` (0xD670) keeps one `Shd` per cell.
        let red = Border::single(8, (0xFF, 0, 0));
        // Not black: `0x00BBGGRR` zero means "automatic", so a black border
        // and no colour at all are the same word in the file.
        let thin = Border::single(4, (0, 0, 0xFF));
        let table = Table::new(&[&["A1", "B1"], &["A2", "B2"]])
            .borders(TableBorders { inside_h: Some(thin), inside_v: Some(thin), ..TableBorders::boxed(red) })
            .cell_shading(0, 0, Shading::fill((0xFF, 0xFF, 0)));
        let bytes = write_table_document("above", &table, "below");
        let doc = crate::parse(&bytes).expect("parse back");
        let ends: Vec<_> = doc
            .para_runs
            .iter()
            .filter(|r| r.props.ttp == Some(true))
            .collect();
        assert_eq!(ends.len(), 2, "one row-end paragraph per row");
        let borders = ends[0].props.table_borders.expect("borders");
        assert_eq!(borders.top, Some(red));
        assert_eq!(borders.right, Some(red));
        assert_eq!(borders.inside_h, Some(thin));
        assert_eq!(borders.inside_v, Some(thin));
        assert_eq!(ends[0].props.cell_shading.len(), 2);
        assert_eq!(ends[0].props.cell_shading[0].background, Some((0xFF, 0xFF, 0)));
        assert_eq!(ends[0].props.cell_shading[1], Shading::default());
        // The second row carries the borders but no shading of its own.
        assert!(ends[1].props.cell_shading.is_empty());
    }

    #[test]
    fn a_vertical_merge_marks_the_cells_below() {
        // `TCGRF` bit 5 is `fVertMerge`, bit 6 `fVertRestart`: the top cell
        // carries both, the cells under it only the first. The cells stay in
        // the file, one paragraph per row.
        let table = Table::new(&[&["A", "B"], &["", "C"]]).vertical_merge(0, 0, 2);
        let bytes = write_table_document("above", &table, "below");
        let doc = crate::parse(&bytes).expect("parse back");
        let ends: Vec<_> = doc.para_runs.iter().filter(|r| r.props.ttp == Some(true)).collect();
        assert_eq!(ends.len(), 2);
        assert_eq!(ends[0].props.cell_merge.len(), 2);
        assert_eq!(ends[0].props.cell_merge[0] & 0x60, 0x60, "top of the merge");
        assert_eq!(ends[1].props.cell_merge[0] & 0x60, 0x20, "continues it");
        assert_eq!(ends[0].props.cell_merge[1] & 0x60, 0, "the other column is plain");
    }

    #[test]
    fn a_row_height_round_trips_through_the_sign() {
        let table = Table::new(&[&["A", "B"], &["C", "D"], &["E", "F"]])
            .row_height(1, -800)
            .row_height(2, 500);
        let bytes = write_table_document("above", &table, "below");
        let doc = crate::parse(&bytes).expect("parse back");
        let tables = doc.tables();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].rows[0].height, None, "auto");
        assert_eq!(tables[0].rows[1].height, Some(-800), "exactly 40 points");
        assert_eq!(tables[0].rows[2].height, Some(500), "at least 25 points");
        assert_eq!(
            tables[0].text_rows(),
            vec![
                vec!["A".to_string(), "B".to_string()],
                vec!["C".to_string(), "D".to_string()],
                vec!["E".to_string(), "F".to_string()],
            ]
        );
    }

    #[test]
    fn a_horizontal_merge_drops_a_boundary() {
        // Word represents a horizontal merge by *removing* the cell boundary
        // from that row's `TDefTable`: two cells with three centres, and the
        // first cell as wide as the two it covers.
        let table = Table::new(&[&["AB", "", "C"]]).horizontal_merge(0, 0, 2);
        let bytes = write_table_document("above", &table, "below");
        let doc = crate::parse(&bytes).expect("parse back");
        let end = doc
            .para_runs
            .iter()
            .find(|r| r.props.ttp == Some(true))
            .expect("row end");
        assert_eq!(end.props.cell_merge.len(), 2, "one cell fewer");
        assert_eq!(end.props.col_widths, vec![0, 2880, 4320]);
        assert_eq!(end.props.cell_merge[0], 0x0600, "no merge flag at all");
    }

    #[test]
    fn the_page_flow_switches_round_trip() {
        // `sprmPFKeepFollow` 0x2405, `sprmPFKeep` 0x2406,
        // `sprmPFPageBreakBefore` 0x2407, `sprmPFWidowControl` 0x2461.
        let flow = |props: ParaProps| {
            vec![Paragraph {
                runs: vec![Run {
                    text: "kept".into(),
                    props: CharProps::default(),
                    picture: None,
                }],
                props,
                mark: '\r',
            }]
        };
        let kept = ParaProps {
            keep_with_next: true,
            keep_together: true,
            page_break_before: true,
            ..ParaProps::default()
        };
        let doc = crate::parse(&write_document(&flow(kept))).expect("parse back");
        let props = doc.para_runs[0].props.clone();
        assert!(props.keep_with_next && props.keep_together && props.page_break_before);
        let plain = crate::parse(&write_document(&flow(ParaProps::default()))).expect("parse");
        let props = plain.para_runs[0].props.clone();
        assert!(!props.keep_with_next && !props.keep_together && !props.page_break_before);
    }

    #[test]
    fn a_table_of_contents_is_a_field_with_cached_entries() {
        let contents = table_of_contents(&["One", "Two"]);
        assert_eq!(contents.len(), 2);
        let doc = crate::parse(&write_document(&contents)).expect("parse");
        assert!(doc.text.contains("TOC"));
        assert!(doc.text.contains("1-3"));
        assert!(doc.text.starts_with('\u{13}'), "{:?}", &doc.text[..1]);
        assert!(doc.text.trim_end_matches(['\r', '\n']).ends_with('\u{15}'));
        assert!(doc.text.contains("One\rTwo"));
    }

    #[test]
    fn unequal_columns_land_in_the_section_properties() {
        let body = vec![Paragraph::text("Three columns.")];
        let columns = crate::Columns::new(3, 360).widths(&[2200, 1800, 2600]);
        let page = PageSetup::a4().columns(columns);
        let bytes = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
        let doc = crate::parse(&bytes).expect("parse back");
        let columns = doc.page.expect("page").columns.expect("columns");
        assert_eq!(columns.count, 3);
        assert_eq!(columns.spacing, 360);
        let widths = columns.widths.expect("widths");
        assert_eq!(&widths[..3], &[2200, 1800, 2600]);
    }

    #[test]
    fn the_section_start_lands_in_the_section_properties() {
        let first = vec![Paragraph::text("Portrait section.")];
        let second = vec![Paragraph::text("Landscape section.")];
        let page = PageSetup::a4().start(crate::SectionStart::OddPage);
        let sections = [
            SectionSpec::new(&first),
            SectionSpec::new(&second).page(page),
        ];
        let doc = crate::parse(&write_document_sections(&sections)).expect("parse back");
        assert_eq!(doc.sections[0].start, crate::SectionStart::NewPage);
        assert_eq!(doc.sections[1].start, crate::SectionStart::OddPage);
    }

    #[test]
    fn a_page_border_lands_in_the_section_properties() {
        // `sprmSPgbBrcTop` 0xD234 .. `sprmSPgbBrcRight` 0xD237, one per edge.
        let body = vec![Paragraph::text("Boxed.")];
        let border = crate::Border::single(12, (0xFF, 0, 0)).spacing(24);
        let page = PageSetup::a4().border(crate::PageBorder::boxed(border));
        let bytes = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
        let doc = crate::parse(&bytes).expect("parse back");
        let page = doc.page.expect("page setup");
        let border = page.border.expect("page border");
        assert_eq!(border.top, Some(border_top(12)));
        assert_eq!(border.left, Some(border_top(12)));
        assert_eq!(border.bottom, Some(border_top(12)));
        assert_eq!(border.right, Some(border_top(12)));
        // A section without a page border writes none of them.
        let plain = crate::parse(&write_document(&body)).expect("parse back");
        assert!(plain.page.expect("page").border.is_none());
    }

    fn border_top(width: u8) -> crate::Border {
        crate::Border::single(width, (0xFF, 0, 0)).spacing(24)
    }

    #[test]
    fn columns_land_in_the_section_properties() {
        let body = [Paragraph::text("column text")];
        let page = PageSetup::a4().columns(crate::Columns::new(3, 360).line_between());
        let bytes = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
        let doc = crate::parse(&bytes).expect("parse back");
        let columns = doc.sections[0].columns.expect("columns");
        assert_eq!(columns.count, 3);
        assert_eq!(columns.spacing, 360);
        assert!(columns.line_between);
        // A single-column section writes nothing at all.
        let plain = crate::parse(&write_document(&body)).expect("parse back");
        assert!(plain.sections[0].columns.is_none());
    }

    #[test]
    fn shading_and_borders_round_trip() {
        use crate::fmt::{Border, Borders, Shading};
        let yellow = (255u8, 255u8, 0u8);
        let red = (255u8, 0u8, 0u8);
        let body = [
            Paragraph::text("plain"),
            Paragraph {
                props: ParaProps { shading: Some(Shading::fill(yellow)), ..Default::default() },
                ..Paragraph::text("shaded")
            },
            Paragraph {
                props: ParaProps { borders: Borders::boxed(Border::single(8, red)), ..Default::default() },
                ..Paragraph::text("bordered")
            },
        ];
        let doc = crate::parse(&write_document(&body)).expect("parse back");
        let paras = doc.paragraphs_rich();
        assert!(paras[0].props.shading.is_none());
        let shading = paras[1].props.shading.expect("shaded");
        assert_eq!(shading.colour(), Some(yellow));
        assert_eq!(shading.pattern, 0);
        let borders = paras[2].props.borders;
        for side in [borders.top, borders.left, borders.bottom, borders.right] {
            let side = side.expect("a side");
            assert_eq!(side.kind, 1);
            assert_eq!(side.width, 8);
            assert_eq!(side.colour, Some(red));
        }
        assert!(paras[0].props.borders.is_empty());
    }

    #[test]
    fn tab_stops_round_trip() {
        use crate::fmt::{TabAlignment, TabLeader, TabStop};
        let tabs = vec![
            TabStop::new(1440, TabAlignment::Left),
            TabStop::new(2880, TabAlignment::Centre),
            TabStop::new(4320, TabAlignment::Right).leader(TabLeader::Dots),
            TabStop::new(5760, TabAlignment::Decimal),
        ];
        let body = [Paragraph::styled(
            vec![Run::new("one	two	three	four")],
            ParaProps { tabs: tabs.clone(), ..ParaProps::default() },
        )];
        let bytes = write_document(&body);
        let doc = crate::parse(&bytes).expect("parse back");
        assert_eq!(doc.paragraphs_rich()[0].props.tabs, tabs);
        // A paragraph without tab stops must stay without them.
        let plain = write_document(&[Paragraph::text("no tabs")]);
        let plain = crate::parse(&plain).expect("parse back");
        assert!(plain.paragraphs_rich()[0].props.tabs.is_empty());
    }

    #[test]
    fn a_long_grpprl_keeps_its_tail() {
        // `PapxInFkp.cb` counts 2-byte words. Reading it as bytes truncated
        // every `grpprl` past a few `sprm`s, which lost a paragraph's tab
        // stops while its leading properties still applied.
        use crate::fmt::{TabAlignment, TabStop};
        let body = [Paragraph::styled(
            vec![Run::new("x")],
            ParaProps {
                tabs: vec![TabStop::new(1440, TabAlignment::Left)],
                dya_after: Some(240),
                ..ParaProps::default()
            },
        )];
        let doc = crate::parse(&write_document(&body)).expect("parse back");
        let props = &doc.paragraphs_rich()[0].props;
        assert_eq!(props.tabs.len(), 1);
        assert_eq!(props.dya_after, Some(240));
    }

    #[test]
    fn character_spacing_scaling_position_and_kerning_round_trip() {
        let body = [Paragraph::styled(
            vec![
                Run::new("plain "),
                Run::styled("spaced", CharProps { spacing: Some(40), ..CharProps::default() }),
                Run::styled("scaled", CharProps { scale: Some(150), ..CharProps::default() }),
                Run::styled("raised", CharProps { position: Some(6), ..CharProps::default() }),
                Run::styled("kerned", CharProps { kerning: Some(24), ..CharProps::default() }),
            ],
            ParaProps::default(),
        )];
        let bytes = write_document(&body);
        let doc = crate::parse(&bytes).expect("parse back");
        let spans = &doc.paragraphs_rich()[0].runs;
        let props: Vec<&CharProps> = spans.iter().map(|span| &span.props).collect();
        assert_eq!(props.len(), 5, "{spans:?}");
        assert_eq!(props[1].spacing, Some(40), "2 points is 40 twips");
        assert_eq!(props[2].scale, Some(150));
        assert_eq!(props[3].position, Some(6), "3 points is 6 half-points");
        assert_eq!(props[4].kerning, Some(24), "12 points is 24 half-points");
        // Nothing else moved: the plain run still has no tricks.
        assert_eq!(props[0].spacing, None);
        assert_eq!(props[0].scale, None);
        assert_eq!(props[0].position, None);
    }

    #[test]
    fn a_character_style_carries_only_character_properties() {
        let emphasis = StyleSpec::character("Emphasis2").char_props(CharProps {
            bold: Some(true),
            italic: Some(true),
            size_half_points: Some(26),
            ..CharProps::default()
        });
        let styles = [emphasis];
        let paragraphs = [Paragraph::styled(
            vec![
                Run::new("plain "),
                Run::styled("style", CharProps { style_id: Some(15), ..CharProps::default() }),
                Run::new(" plain"),
            ],
            ParaProps::default(),
        )];
        let docs = Documents::new(&[], &[]).styles(&styles);
        let bytes = write_document_and(&paragraphs, &docs);
        let doc = crate::parse(&bytes).expect("parse back");
        assert_eq!(doc.styles.len(), 16, "15 built-in slots plus one style");
        assert_eq!(doc.styles[15].name.as_deref(), Some("Emphasis2"));
        // The style's own properties, and none of the paragraph ones.
        assert_eq!(doc.styles[15].char.bold, Some(true));
        assert_eq!(doc.styles[15].char.italic, Some(true));
        assert_eq!(doc.styles[15].char.size_half_points, Some(26));
        assert_eq!(doc.styles[15].para, ParaProps::default());
        // And the run names it.
        let run = doc
            .char_runs
            .iter()
            .find(|run| run.props.style_id == Some(15))
            .expect("the run that joins the style");
        assert_eq!(run.fc_start, 2060, "the run starts after the six characters of \"plain \"");
    }

    #[test]
    fn a_document_without_styles_still_has_words_own_sheet() {
        let bytes = write_document(&[Paragraph::text("plain")]);
        let doc = crate::parse(&bytes).expect("parse back");
        assert_eq!(doc.styles.len(), 15);
        assert_eq!(doc.styles[1].name.as_deref(), Some("Heading 1"));
        assert_eq!(doc.styles[11].name.as_deref(), Some("Normal Table"));
        assert_eq!(doc.styles[12].name.as_deref(), Some("No List"));
        // A PAPX always states its `istd`; a plain paragraph names `Normal`.
        assert_eq!(doc.para_runs[0].props.style_id, Some(0));
    }

    #[test]
    fn metadata_lands_in_its_own_streams() {
        let summary = office_oleps::Summary {
            title: "Quarterly report".into(),
            author: "Jamie Yates".into(),
            application: "some-office".into(),
            pages: 3,
            ..office_oleps::Summary::new()
        };
        let doc_summary = office_oleps::DocSummary {
            company: "Example Ltd".into(),
            paragraphs: 2,
            ..office_oleps::DocSummary::default()
        };
        let documents = Documents::new(&[], &[])
            .summary(summary.clone())
            .doc_summary(doc_summary.clone());
        let bytes = write_document_and(&[Paragraph::text("metadata")], &documents);
        let doc = crate::parse(&bytes).unwrap();
        assert_eq!(doc.summary, Some(summary));
        assert_eq!(doc.doc_summary, Some(doc_summary));
    }

    #[test]
    fn a_document_without_metadata_has_no_property_streams() {
        // The two streams are pure additions: a plain document's compound file
        // must not grow a byte just because the writer learned about them.
        let bytes = write_document(&[Paragraph::text("plain")]);
        let cfb = office_cfb::Cfb::parse(bytes.clone()).unwrap();
        assert!(cfb.stream(office_oleps::SUMMARY_STREAM).is_err());
        assert!(cfb.stream(office_oleps::DOC_SUMMARY_STREAM).is_err());
        let doc = crate::parse(&bytes).unwrap();
        assert!(doc.summary.is_none());
        assert!(doc.doc_summary.is_none());
    }
}

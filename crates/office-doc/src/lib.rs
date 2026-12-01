//! # office-doc — Word 97-2003 binary format (`.doc`)
//!
//! A `.doc` file is a CFB container holding a `WordDocument` stream plus a
//! table stream (`0Table` or `1Table`, selected by FIB flag `fWhichTblStm`).
//! The `WordDocument` stream starts with the **FIB** (File Information Block),
//! which points at the **CLX** (a piece table) inside the table stream. Text
//! is not stored contiguously: the piece table maps character positions (CPs)
//! to file offsets, and each piece is either compressed (one byte per char,
//! CP1252) or UTF-16LE.
//!
//! ```text
//! WordDocument stream                    1Table stream
//! +----------------------+               +--------------------+
//! | FIB (>= 0x01A2 bytes)|--fcClx/lcbClx->| CLX: Prc*, Pcdt    |
//! | ...                  |               |  PlcPcd: CP[] PCD[]|
//! | text bytes           |<--fc of PCD---|                    |
//! +----------------------+               +--------------------+
//! ```
//!
//! Verified against Word 97+ files and WPS Office output; see `docs/doc.md`.

use office_cfb::{Cfb, Error as CfbError};

pub type Result<T> = std::result::Result<T, Error>;

#[derive(Debug)]
pub enum Error {
    Cfb(CfbError),
    NotWordDocument { w_ident: u16 },
    UnsupportedFib(u16),
    Truncated(&'static str),
    BadClx(&'static str),
    /// The file is password protected and no password was supplied.
    Encrypted,
    /// A password was supplied but the stored verifier rejected it.
    WrongPassword,
    Crypto(office_crypto::Error),
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Error::Cfb(e) => write!(f, "cfb: {e}"),
            Error::NotWordDocument { w_ident } => {
                write!(f, "not a Word document: wIdent=0x{w_ident:04X} (expected 0xA5EC)")
            }
            Error::UnsupportedFib(n) => write!(f, "unsupported Word nFib 0x{n:04X}"),
            Error::Truncated(what) => write!(f, "truncated {what}"),
            Error::BadClx(why) => write!(f, "bad CLX/piece table: {why}"),
            Error::Encrypted => write!(f, "document is encrypted; a password is required"),
            Error::WrongPassword => write!(f, "wrong password"),
            Error::Crypto(e) => write!(f, "crypto: {e}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<office_crypto::Error> for Error {
    fn from(e: office_crypto::Error) -> Self {
        Error::Crypto(e)
    }
}

impl From<CfbError> for Error {
    fn from(e: CfbError) -> Self {
        Error::Cfb(e)
    }
}

/// `wIdent` of every Word binary document.
pub const W_IDENT: u16 = 0xA5EC;

pub mod fmt;
pub mod write;

pub use write::{
    write_document, write_minimal, write_table_document, Paragraph, Run, Table,
};
pub use fmt::{Border, Shading, TableBorders};

/// Word's paragraph mark, the separator between paragraphs in `Doc::text`.
pub const PARA_MARK: char = '\u{000D}';

/// Word's table cell mark: it ends a cell exactly like a paragraph mark ends a
/// paragraph, and a row ends with one extra mark whose properties carry
/// `sprmPFTtp`.
pub const CELL_MARK: char = '\u{0007}';

/// Parsed File Information Block (the fields this crate needs).
#[derive(Clone, Debug)]
pub struct Fib {
    pub w_ident: u16,
    pub n_fib: u16,
    /// Language id (`lid`), e.g. 0x0804 = Chinese (PRC).
    pub lid: u16,
    pub flags: u16,
    pub fc_min: u32,
    pub fc_mac: u32,
    /// Number of characters in the main document text.
    pub ccp_text: u32,
    /// `"1Table"` when `fWhichTblStm` (flags bit 9) is set, else `"0Table"`.
    pub table_stream: &'static str,
    pub fc_clx: u32,
    pub lcb_clx: u32,
    /// `fibRgLw97` character counts, in text-stream order: main text,
    /// footnotes, headers, macros, annotations, endnotes, textboxes, header
    /// textboxes.
    pub ccp_counts: [u32; 8],
}

/// One piece of the piece table.
#[derive(Clone, Debug)]
pub struct Piece {
    pub cp_start: u32,
    pub cp_end: u32,
    /// Raw `fc` from the PCD (bit 30 = `fCompressed`).
    pub fc: u32,
    pub compressed: bool,
    pub text: String,
}

/// The page a section is printed on.
///
/// Every length is in twips (1/20 pt), the unit `SEPX` uses. The writer emits
/// `sprmSXaPage`, `sprmSYaPage`, `sprmSDxaLeft`, `sprmSDxaRight` and, when the
/// margins are given, `sprmSDyaTop` / `sprmSDyaBottom`; Word's own files also
/// carry a handful of printer defaults that a document reads fine without.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct PageSetup {
    /// Page width in twips (A4 is 11906).
    pub width: u16,
    /// Page height in twips (A4 is 16838).
    pub height: u16,
    pub left: i16,
    pub right: i16,
    /// Top margin, or `None` to leave Word's default (1440 twips).
    pub top: Option<i16>,
    /// Bottom margin, or `None` to leave Word's default (1440 twips).
    pub bottom: Option<i16>,
    /// Newspaper-style columns, or `None` for a single column.
    pub columns: Option<Columns>,
    /// How this section begins.
    pub start: SectionStart,
    /// The box drawn around the page, or `None` for no page border.
    pub border: Option<PageBorder>,
}

/// The four edges of a page border (`sprmSPgbBrc*`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct PageBorder {
    pub top: Option<Border>,
    pub left: Option<Border>,
    pub bottom: Option<Border>,
    pub right: Option<Border>,
}

impl PageBorder {
    /// The same border on all four edges — Word's "box".
    pub fn boxed(border: Border) -> Self {
        PageBorder {
            top: Some(border),
            left: Some(border),
            bottom: Some(border),
            right: Some(border),
        }
    }
}

/// The section's column layout (`sprmSCcolumns`, `sprmSDxaColumns`,
/// `sprmSLBetween`). Only evenly spaced columns are supported: Word's
/// `sprmSDxaColWidth` per-column widths are not written.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Columns {
    /// How many columns; 1 means a single column and is never written.
    pub count: u8,
    /// The space between two columns, in twips.
    pub spacing: i16,
    /// `sprmSLBetween`: draw a vertical line in the gap.
    pub line_between: bool,
    /// Per-column widths in twips when the columns are not equal
    /// (`sprmSDxaColWidth`); `None` means Word works them out itself.
    pub widths: Option<[i16; MAX_COLUMN_WIDTHS]>,
}

/// The most unequal column widths a section can carry.
pub const MAX_COLUMN_WIDTHS: usize = 8;

/// How a section begins — `sprmSBkc`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum SectionStart {
    /// Carry on down the same page.
    Continuous,
    /// Start a new column.
    NewColumn,
    /// Start a new page (Word's default, and the one it never writes).
    #[default]
    NewPage,
    /// Start on the next even-numbered page.
    EvenPage,
    /// Start on the next odd-numbered page.
    OddPage,
}

impl SectionStart {
    pub fn code(self) -> u8 {
        match self {
            SectionStart::Continuous => 0,
            SectionStart::NewColumn => 1,
            SectionStart::NewPage => 2,
            SectionStart::EvenPage => 3,
            SectionStart::OddPage => 4,
        }
    }

    pub fn from_code(code: u8) -> Self {
        match code {
            0 => SectionStart::Continuous,
            1 => SectionStart::NewColumn,
            3 => SectionStart::EvenPage,
            4 => SectionStart::OddPage,
            _ => SectionStart::NewPage,
        }
    }
}

impl Columns {
    pub fn new(count: u8, spacing: i16) -> Self {
        Columns { count, spacing, line_between: false, widths: None }
    }

    /// Unequal column widths, in twips — `sprmSDxaColWidth`.
    pub fn widths(mut self, widths: &[i16]) -> Self {
        let mut fixed = [0i16; MAX_COLUMN_WIDTHS];
        for (slot, width) in fixed.iter_mut().zip(widths) {
            *slot = *width;
        }
        self.widths = Some(fixed);
        self
    }

    pub fn line_between(mut self) -> Self {
        self.line_between = true;
        self
    }
}

impl PageSetup {
    /// A4 portrait with 1800-twip (1.25") left and right margins.
    pub fn a4() -> Self {
        PageSetup {
            width: 11906,
            height: 16838,
            left: 1800,
            right: 1800,
            top: None,
            bottom: None,
            columns: None,
            border: None,
            start: SectionStart::NewPage,
        }
    }

    /// US Letter portrait with 1800-twip left and right margins.
    pub fn letter() -> Self {
        PageSetup {
            width: 12240,
            height: 15840,
            left: 1800,
            right: 1800,
            top: None,
            bottom: None,
            columns: None,
            border: None,
            start: SectionStart::NewPage,
        }
    }

    pub fn margins(mut self, left: i16, right: i16, top: i16, bottom: i16) -> Self {
        self.left = left;
        self.right = right;
        self.top = Some(top);
        self.bottom = Some(bottom);
        self
    }

    /// How this section begins — continuous, new page, odd or even page.
    pub fn start(mut self, start: SectionStart) -> Self {
        self.start = start;
        self
    }

    /// Draw a border around the page.
    pub fn border(mut self, border: PageBorder) -> Self {
        self.border = Some(border);
        self
    }

    /// Lay the section out in newspaper columns.
    pub fn columns(mut self, columns: Columns) -> Self {
        self.columns = Some(columns);
        self
    }

    /// Swap width and height: Word decides landscape from the page shape.
    pub fn landscape(mut self) -> Self {
        std::mem::swap(&mut self.width, &mut self.height);
        self
    }
}
/// A parsed `.doc` file.
#[derive(Clone, Debug)]
pub struct Doc {
    pub fib: Fib,
    pub pieces: Vec<Piece>,
    /// Main document text, exactly `fib.ccp_text` characters.
    pub text: String,
    /// The whole text stream: main text followed by the footnote, header,
    /// annotation, endnote and textbox stories (see [`Story`]).
    pub full_text: String,
    /// Character formatting runs, in stream order (see [`fmt`]).
    pub char_runs: Vec<fmt::CharRun>,
    /// Paragraph formatting runs, in stream order (see [`fmt`]).
    pub para_runs: Vec<fmt::ParaRun>,
    /// The encryption scheme, when the document was password protected.
    pub encryption: Option<office_crypto::Scheme>,
    /// The `Data` stream: pictures (`PICF` + OfficeArt) and form fields.
    pub data: Vec<u8>,
    /// The style sheet indexed by `istd` (see [`Doc::style_name`]); an entry
    /// with no name is a style whose definition the file never wrote.
    pub styles: Vec<fmt::StyleDef>,
    /// `PlcfHdd` cut points, relative to the start of the header story: six
    /// document-wide separators, then six slots per section (even-page header,
    /// primary header, even-page footer, primary footer, first-page header,
    /// first-page footer), then a closing slot. Empty when the file has no
    /// header story.
    pub hdd_slots: Vec<u32>,
    /// The page the first section is printed on, from its `SEPX`. `None` when
    /// the file carries no section properties.
    pub page: Option<PageSetup>,
    /// Every section's page setup, in document order, from `Plcfsed`. A section
    /// that inherits its properties (`fcSepx` is `0xFFFF_0000`) repeats the one
    /// before it.
    pub sections: Vec<PageSetup>,
    /// `PlcffndRef` cut points: where each footnote's reference mark sits in the
    /// main text (`0x02`, one character each), followed by one CP past every
    /// story -- the same value `Plcfsed` closes on. Empty when the file has no
    /// footnotes.
    pub footnote_slots: Vec<u32>,
    /// One `FRD` word per footnote, from `PlcffndRef`: bit 0 is `fAuto`, set for
    /// an auto-numbered note and clear for a custom mark. Empty when the file
    /// has no footnotes.
    pub footnote_auto: Vec<bool>,
    /// `PlcffndTxt` cut points, relative to the start of the footnote story:
    /// where each note's own text starts, followed by a closing CP three past
    /// the last note. Empty when the file has no footnotes.
    pub footnote_text_slots: Vec<u32>,
    /// `PlcfendRef` cut points: the same convention as [`Doc::footnote_slots`],
    /// for the endnote marks in the main text. Empty when the file has no
    /// endnotes.
    pub endnote_slots: Vec<u32>,
    /// One `FRD` word per endnote, from `PlcfendRef`: bit 0 is `fAuto`. Empty
    /// when the file has no endnotes.
    pub endnote_auto: Vec<bool>,
    /// `PlcfendTxt` cut points, relative to the start of the endnote story.
    /// Empty when the file has no endnotes.
    pub endnote_text_slots: Vec<u32>,
    /// The list definitions from `PlfLst` (FIB pair 73), in `ilfo`-addressable
    /// order after [`Doc::list_overrides`]. Empty when the file has no lists.
    pub lists: Vec<ListDef>,
    /// The `lsid` of each override in `PlfLfo` (FIB pair 74); a paragraph's
    /// `sprmPIlfo` indexes this one-based.
    pub list_overrides: Vec<i32>,
    /// One entry per annotation (Word comment), in document order, from
    /// `PlcfandRef`/`PlcfandTxt` (FIB pairs 4 and 5). Empty when the file has
    /// no comments.
    pub comments: Vec<DocComment>,
    /// The `\x05SummaryInformation` property set: title, author, keywords and
    /// the like, as the File > Properties dialog shows them. `None` when the
    /// file carries no summary stream.
    pub summary: Option<office_oleps::Summary>,
    /// The `\x05DocumentSummaryInformation` property set: company, manager and
    /// the per-application counts. `None` when the stream is absent.
    pub doc_summary: Option<office_oleps::DocSummary>,
    /// The bookmarks, in the order Word wrote them, from `SttbfBkmk` (FIB
    /// pair 21) and the two PLCs `PlcfBkf` (22) and `PlcfBkl` (23). Empty
    /// when the file has none.
    pub bookmarks: Vec<Bookmark>,
    /// Where each field's begin mark sits in the main text, and the `flt` code
    /// Word filed it under: `(CP of the 0x13, high byte)` from `PlcffldMom`
    /// (FIB pair 16). Empty when the file has no field table.
    pub field_marks: Vec<(u32, u8)>,
}

/// One Word comment: where it anchors in the main text, who wrote it, and what
/// it says.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DocComment {
    /// Character offset of the comment's reference mark in the main text (the
    /// `U+0005` character Word stores there). `PlcfandRef` records this one CP
    /// per comment; the commented text sits just before it.
    pub anchor: u32,
    /// The author's initials, from the comment's `ATRDPre10`; empty when none.
    pub initials: String,
    /// The comment text, without the leading `U+0005` mark Word stores.
    pub text: String,
}

/// One field in the main text: the instruction Word runs, and the result it
/// shows until the field is updated.
///
/// The two are only the characters between the field marks; a `TOC` field's
/// result is therefore the cached entry list Word stored last time it updated.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Field {
    /// The instruction, e.g. `PAGE`, `HYPERLINK "https://example.com"`,
    /// `TOC \o "1-3" \h`.
    pub code: String,
    /// The text Word shows for it (empty when the file stored no result).
    pub result: String,
    /// The `flt` code Word filed the field under ([MS-DOC] §2.9.90), from the
    /// high byte of the begin mark in `PlcffldMom`. `0` when the file's table
    /// does not list this field (or lists it as `fldchOnly`); a file Word wrote
    /// with a field it could not parse stores `1` there, which is what Word
    /// reports as `wdFieldEmpty` with type `-1`.
    pub kind: u8,
}

/// One bookmark: a named character range in the main text.
///
/// Bookmarks carry no characters of their own. Word keeps the start positions
/// in one PLC (`PlcfBkf`) and the end positions in another (`PlcfBkl`), and the
/// names in a string table; the two PLCs are indexed by the same `ibkl`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Bookmark {
    /// The name shown in Insert > Bookmark.
    pub name: String,
    /// Character offset of the bookmark's first character in the main text.
    pub start: u32,
    /// Character offset one past its last character. Equal to `start` for a
    /// collapsed (zero-length) bookmark.
    pub end: u32,
}

/// One picture stored in the `Data` stream.
#[derive(Debug, Clone)]
pub struct DocPicture {
    /// Offset of the `PICF` structure inside the `Data` stream
    /// (`sprmCPicLocation`).
    pub fc: u32,
    pub kind: office_blip::PictureKind,
    /// The image bytes exactly as stored (a complete PNG/JPEG/… file).
    pub data: Vec<u8>,
}

/// Open and parse a `.doc` file from disk.
pub fn open<P: AsRef<std::path::Path>>(path: P) -> Result<Doc> {
    let bytes = std::fs::read(path).map_err(CfbError::Io)?;
    parse(&bytes)
}

/// Open and parse a password protected `.doc` file from disk.
pub fn open_with_password<P: AsRef<std::path::Path>>(path: P, password: &str) -> Result<Doc> {
    let bytes = std::fs::read(path).map_err(CfbError::Io)?;
    parse_with_password(&bytes, password)
}

/// Parse a `.doc` file from its raw bytes (the CFB container).
pub fn parse(bytes: &[u8]) -> Result<Doc> {
    parse_impl(bytes, None)
}

/// Parse a password protected `.doc` file from its raw bytes.
pub fn parse_with_password(bytes: &[u8], password: &str) -> Result<Doc> {
    parse_impl(bytes, Some(password))
}

/// Bytes of the `WordDocument` stream that are never encrypted (FibBase plus
/// the first part of `fibRgW97`).
const FIB_PLAIN_LEN: usize = 0x44;

/// `FibBase.flags` bit 8: the document is protected.
const FLAG_ENCRYPTED: u16 = 0x0100;
/// `FibBase.flags` bit 15: the protection is XOR obfuscation, not RC4.
/// `FibBase.lKey` (u32 at 0x0E) then holds the XOR password verifier in its low
/// 16 bits (MS-DOC 2.5.1).
const FLAG_OBFUSCATED: u16 = 0x8000;
/// Offset of `FibBase.lKey`.
const FIB_LKEY: usize = 0x0E;

/// Undo Word's XOR obfuscation on one stream.
///
/// Unlike RC4, obfuscation has no blocks: every byte is `ror8(byte ^ array[i], 5)`
/// with `i` cycling over 16 positions anchored at the *end* of the stream, so
/// the stream must be passed whole (position 0..len). The first
/// `plain_prefix` bytes were written back in the clear and are restored.
pub fn deobfuscate_stream(data: &[u8], password: &str, plain_prefix: usize) -> Vec<u8> {
    let arr = office_crypto::xor::array(password);
    let mut out = office_crypto::xor::decrypt_run(data, &arr, 0, false);
    let keep = plain_prefix.min(out.len()).min(data.len());
    out[..keep].copy_from_slice(&data[..keep]);
    out
}

/// Decrypt a Word stream.
///
/// Word encrypts the *whole* stream in 512-byte RC4 blocks numbered from offset
/// 0, then writes a few leading bytes back in plaintext (`FIB_PLAIN_LEN` for
/// `WordDocument`, the encryption header for the table stream). Those bytes are
/// restored here, which is why the prefix length is a parameter.
fn decrypt_stream(
    data: &[u8],
    scheme: &office_crypto::Scheme,
    password: &str,
    plain_prefix: usize,
) -> Result<Vec<u8>> {
    let mut out = office_crypto::decrypt(scheme, password, data, 512)?;
    let keep = plain_prefix.min(out.len()).min(data.len());
    out[..keep].copy_from_slice(&data[..keep]);
    Ok(out)
}

fn parse_impl(bytes: &[u8], password: Option<&str>) -> Result<Doc> {
    let cfb = Cfb::parse(bytes.to_vec())?;
    let wd_raw = cfb.stream("WordDocument")?;
    if wd_raw.len() < 0x20 {
        return Err(Error::Truncated("FIB"));
    }
    let raw_flags = u16::from_le_bytes([wd_raw[10], wd_raw[11]]);
    let table_stream = if raw_flags & 0x0200 != 0 { "1Table" } else { "0Table" };

    // A protected document keeps its FIB in the clear (so the stream names are
    // readable) and sets fEncrypted; the encryption header then sits at the
    // start of the table stream.
    // Two protection schemes live under the same flag: Word 97 XOR obfuscation
    // (`fObfuscated`, verifier in `lKey`, no header anywhere) and RC4/RC4
    // CryptoAPI (verifier in an encryption header at the start of the table
    // stream).
    let (wd, table, encryption) = if raw_flags & FLAG_ENCRYPTED != 0 && raw_flags & FLAG_OBFUSCATED != 0 {
        let password = password.ok_or(Error::Encrypted)?;
        let verifier = u32::from_le_bytes([
            wd_raw[FIB_LKEY],
            wd_raw[FIB_LKEY + 1],
            wd_raw[FIB_LKEY + 2],
            wd_raw[FIB_LKEY + 3],
        ]) as u16;
        if !office_crypto::xor::verify(password, verifier) {
            return Err(Error::WrongPassword);
        }
        let scheme = office_crypto::Scheme::Xor {
            key: office_crypto::xor::key(password),
        };
        // The FIB stays readable; everything after it is obfuscated. The table
        // and `Data` streams are obfuscated from their first byte.
        let wd = deobfuscate_stream(&wd_raw, password, FIB_PLAIN_LEN);
        let table = deobfuscate_stream(&cfb.stream(table_stream)?, password, 0);
        (wd, table, Some(scheme))
    } else if raw_flags & FLAG_ENCRYPTED != 0 {
        let password = password.ok_or(Error::Encrypted)?;
        let table_raw = cfb.stream(table_stream)?;
        let header = office_crypto::parse_header(&table_raw)?;
        if !header.scheme.verify(password) {
            return Err(Error::WrongPassword);
        }
        let wd = decrypt_stream(&wd_raw, &header.scheme, password, FIB_PLAIN_LEN)?;
        let table = decrypt_stream(&table_raw, &header.scheme, password, header.consumed)?;
        (wd, table, Some(header.scheme))
    } else {
        (wd_raw, cfb.stream(table_stream)?, None)
    };

    // The `Data` stream holds pictures and form-field data; it is empty in a
    // document without pictures.
    let data = cfb.stream("Data").unwrap_or_default();

    let u16_at = |o: usize| u16::from_le_bytes([wd[o], wd[o + 1]]);
    let u32_at = |o: usize| u32::from_le_bytes([wd[o], wd[o + 1], wd[o + 2], wd[o + 3]]);

    let w_ident = u16_at(0);
    if w_ident != W_IDENT {
        return Err(Error::NotWordDocument { w_ident });
    }
    let n_fib = u16_at(2);
    let lid = u16_at(6);
    let flags = u16_at(10);
    let fc_min = u32_at(24);
    let fc_mac = u32_at(28);
    // `ccpText` sits in `FibRgLw97`, which a Word 6/95 file does not have.
    let ccp_text = if wd.len() >= 0x50 { u32_at(76) } else { 0 };

    // Word 6/95 (nFib <= 0x0068) has no piece table: text is the raw byte run
    // [fcMin, fcMac) in the WordDocument stream.
    if n_fib < 0x00C1 {
        if fc_min as usize > wd.len() || fc_mac as usize > wd.len() || fc_min > fc_mac {
            return Err(Error::Truncated("Word 6/95 text range"));
        }
        let text = decode_cp1252(&wd[fc_min as usize..fc_mac as usize]);
        let fib = Fib {
            w_ident,
            n_fib,
            lid,
            flags,
            fc_min,
            fc_mac,
            ccp_text,
            table_stream,
            fc_clx: 0,
            lcb_clx: 0,
            ccp_counts: [text.chars().count() as u32, 0, 0, 0, 0, 0, 0, 0],
        };
        return Ok(Doc {
            fib,
            pieces: vec![Piece {
                cp_start: 0,
                cp_end: text.chars().count() as u32,
                fc: fc_min,
                compressed: true,
                text: text.clone(),
            }],
            full_text: text.clone(),
            text,
            page: None,
            sections: Vec::new(),
            footnote_auto: Vec::new(),
            char_runs: Vec::new(),
            para_runs: Vec::new(),
            encryption: encryption.clone(),
            data,
            styles: Vec::new(),
            hdd_slots: Vec::new(),
            footnote_slots: Vec::new(),
            footnote_text_slots: Vec::new(),
            endnote_slots: Vec::new(),
            endnote_auto: Vec::new(),
            endnote_text_slots: Vec::new(),
            lists: Vec::new(),
            list_overrides: Vec::new(),
            comments: Vec::new(),
            bookmarks: Vec::new(),
            field_marks: Vec::new(),
            summary: None,
            doc_summary: None,
        });
    }

    if wd.len() < 0x01AA {
        return Err(Error::Truncated("FibRgFcLcb97"));
    }
    let fc_clx = u32_at(0x01A2);
    let lcb_clx = u32_at(0x01A6);
    // `FibRgFcLcb97` starts at 0x9A and holds 8 bytes per pair; a writer that
    // stops early simply has no value for the later pairs, which read as an
    // empty range instead of a panic.
    let pair = |index: usize| -> (u32, u32) {
        let base = 0x9A + index * 8;
        if base + 8 <= wd.len() {
            (u32_at(base), u32_at(base + 4))
        } else {
            (0, 0)
        }
    };
    let fib = Fib {
        w_ident,
        n_fib,
        lid,
        flags,
        fc_min,
        fc_mac,
        ccp_text,
        table_stream,
        fc_clx,
        lcb_clx,
        ccp_counts: std::array::from_fn(|i| u32_at(0x4C + i * 4)),
    };

    let clx = table
        .get(fc_clx as usize..fc_clx as usize + lcb_clx as usize)
        .ok_or(Error::Truncated("CLX range in table stream"))?;

    let pieces = parse_clx(clx, &wd)?;
    let mut text = String::new();
    for p in &pieces {
        if text.chars().count() as u32 >= ccp_text {
            break;
        }
        let take = (ccp_text - text.chars().count() as u32) as usize;
        let slice: String = p.text.chars().take(take).collect();
        text.push_str(&slice);
    }
    let full_text: String = pieces.iter().map(|p| p.text.as_str()).collect();
    let char_runs = formatting_pages(&wd, &table, 12, fmt::chpx_page);
    let para_runs = formatting_pages(&wd, &table, 13, fmt::papx_page);
    // fibRgFcLcb97 pair 1 is `fcStshf`/`lcbStshf`.
    let styles = parse_stsh(&table, pair(1).0, pair(1).1);
    // Pair 6 is `fcPlcfsed`/`lcbPlcfsed`: a `Plc` of `n + 1` CPs followed by
    // `n` twelve-byte `SED`s, each `fn` (2), `fcSepx` (4), `fnMpr` (2),
    // `fcMpr` (4). `fcSepx` points into the WordDocument stream, not the table.
    let sections = section_pages(&wd, &table, pair(6).0, pair(6).1);
    let page = sections.first().copied();
    // Pair 11 is `fcPlcfhdd`/`lcbPlcfhdd`: bare CPs, no trailing data.
    let hdd_slots = plcfhdd(&table, pair(11).0, pair(11).1);
    // Pair 2 is `fcPlcffndRef`/`lcbPlcffndRef`, pair 3 `fcPlcffndTxt`/`lcb`.
    // Both carry CP arrays with no trailing data, like `PlcfHdd`.
    let footnote_slots = plcfndref(&table, pair(2).0, pair(2).1);
    let footnote_auto: Vec<bool> = plcfndref_frd(
        &table,
        pair(2).0,
        pair(2).1,
    )
    .into_iter()
    .map(|frd| frd & 1 != 0)
    .collect();
    let footnote_text_slots = plcfhdd(&table, pair(3).0, pair(3).1);
    // Pairs 4 and 5 are `fcPlcfendRef`/`fcPlcfendTxt`: the footnote pair again,
    // this time cutting the endnote story.
    // Pairs 46 and 47 hold the endnote cut points; pairs 4 and 5 are the
    // annotation PLCs and reading those made the endnote story come out empty.
    let endnote_slots = plcfndref(&table, pair(46).0, pair(46).1);
    let endnote_auto: Vec<bool> = plcfndref_frd(
        &table,
        pair(46).0,
        pair(46).1,
    )
    .into_iter()
    .map(|frd| frd & 1 != 0)
    .collect();
    let endnote_text_slots = plcfhdd(&table, pair(47).0, pair(47).1);
    // Pairs 73 and 74 are `PlfLst` (the definitions, with the `LVL` array right
    // after the PLC) and `PlfLfo` (the override table that `sprmPIlfo` indexes).
    let lists = parse_plflst(&table, pair(73).0, pair(73).1);
    let list_overrides = parse_plflfo(&table, pair(74).0, pair(74).1);
    // Pairs 4 and 5 are `PlcfandRef`/`PlcfandTxt`: where each Word comment
    // anchors and the story that holds its text. `PlcfandTxt` cut points are
    // relative to the annotation story, so pass that slice on its own.
    let ann_start = (fib.ccp_counts[0] + fib.ccp_counts[1] + fib.ccp_counts[2] + fib.ccp_counts[3])
        as usize;
    let ann_len = fib.ccp_counts[4] as usize;
    let ann_story = full_text.get(ann_start..ann_start + ann_len).unwrap_or("");
    let comments = parse_comments(
        &table,
        pair(4).0,
        pair(4).1,
        pair(5).0,
        pair(5).1,
        ann_story,
    );

    // Bookmarks: names in `SttbfBkmk`, start CPs in `PlcfBkf`, end CPs in
    // `PlcfBkl`. The three tables are written in the same order, so entry `i`
    // of each belongs to the same bookmark.
    let names = bookmark_names(&table, pair(21).0, pair(21).1);
    let starts = plcfhdd(&table, pair(22).0, pair(22).1);
    let ends = plcfhdd(&table, pair(23).0, pair(23).1);
    let indices = bookmark_indices(&table, pair(22).0, pair(22).1);
    let bookmarks = names
        .iter()
        .enumerate()
        .map(|(i, name)| Bookmark {
            name: name.clone(),
            start: starts.get(i).copied().unwrap_or(0),
            end: ends.get(indices.get(i).copied().unwrap_or(i as u16) as usize)
                .copied()
                .unwrap_or(0),
        })
        .collect();

    Ok(Doc {
        fib,
        pieces,
        text,
        full_text,
        char_runs,
        para_runs,
        encryption,
        data,
        styles,
        hdd_slots,
        page,
        sections,
        footnote_slots,
        footnote_auto,
        footnote_text_slots,
        endnote_slots,
        endnote_auto,
        endnote_text_slots,
        lists,
        list_overrides,
        comments,
        bookmarks,
        field_marks: plcf_fld(&table, pair(16).0, pair(16).1)
            .into_iter()
            // Only the begin marks carry a type: the separator (`0x14`) and the
            // end mark (`0x15`) sit in the same table with 0xFF / 0x80 there.
            .filter(|(_, fld)| (fld & 0xFF) == 0x13)
            .map(|(cp, fld)| (cp, (fld >> 8) as u8))
            .collect(),
        summary: cfb
            .stream(office_oleps::SUMMARY_STREAM)
            .ok()
            .and_then(|data| office_oleps::Summary::from_bytes(&data)),
        doc_summary: cfb
            .stream(office_oleps::DOC_SUMMARY_STREAM)
            .ok()
            .and_then(|data| office_oleps::DocSummary::from_bytes(&data)),
    })
}

/// A bare CP array: `PlcfHdd` and `PlcffndTxt` are just lists of cut points.
/// Read every section's `SEPX` and pull the page setups out of them.
///
/// A section with `fcSepx = 0xFFFF_0000` has no properties of its own and
/// inherits the previous one, which is how Word stores a section the user never
/// changed (`samples/ms/hdd-twosections.doc`).
fn section_pages(wd: &[u8], table: &[u8], fc: u32, lcb: u32) -> Vec<PageSetup> {
    let fc = fc as usize;
    let lcb = lcb as usize;
    if lcb < 16 || fc + lcb > table.len() {
        return Vec::new();
    }
    let sections = (lcb - 4) / 12;
    let mut pages: Vec<PageSetup> = Vec::new();
    for i in 0..sections {
        let sed = fc + (sections + 1) * 4 + i * 12;
        if sed + 12 > table.len() {
            break;
        }
        let fc_sepx = u32_at_in(table, sed + 2) as usize;
        if fc_sepx == 0xFFFF_FFFF || fc_sepx == 0xFFFF_0000 || fc_sepx + 2 > wd.len() {
            if let Some(previous) = pages.last().copied() {
                pages.push(previous);
            }
            continue;
        }
        let cb = u16::from_le_bytes([wd[fc_sepx], wd[fc_sepx + 1]]) as usize;
        let body = &wd[fc_sepx + 2..(fc_sepx + 2 + cb).min(wd.len())];
        if let Some(page) = sepx_page(body) {
            pages.push(page);
        }
    }
    pages
}

/// Pull the page setup out of one `SEPX` body.
///
/// Word writes far more sprms than these (`sprmSFpc`, `sprmSBkc`, printer
/// defaults, ...); the five below are the ones `PageSetup` reports.
fn sepx_page(body: &[u8]) -> Option<PageSetup> {
    let mut page = PageSetup {
        width: 0,
        height: 0,
        left: 0,
        right: 0,
        top: None,
        bottom: None,
        columns: None,
        border: None,
        start: SectionStart::NewPage,
    };
    let mut count = 1u8;
    let mut spacing = 0i16;
    let mut line_between = false;
    let mut border: (Option<Border>, Option<Border>, Option<Border>, Option<Border>) =
        (None, None, None, None);
    let mut widths: Option<[i16; MAX_COLUMN_WIDTHS]> = None;
    let mut uneven = false;
    let mut start = SectionStart::NewPage;
    let mut seen = false;
    let mut at = 0;
    while at + 2 <= body.len() {
        let sprm = u16::from_le_bytes([body[at], body[at + 1]]);
        let fixed = match (sprm >> 13) & 0x7 {
            0 | 1 => 1,
            2 | 4 | 5 => 2,
            3 => 4,
            6 => 0,
            _ => 3,
        };
        let (size, body_at) = if fixed == 0 {
            (body.get(at + 2).copied().unwrap_or(0) as usize, at + 3)
        } else {
            (fixed, at + 2)
        };
        if body_at + size > body.len() {
            break;
        }
        let operand = &body[body_at..body_at + size];
        let word = || u16::from_le_bytes([operand[0], operand[1]]);
        match sprm {
            0xB01F => {
                page.width = word();
                seen = true;
            }
            0xB020 => page.height = word(),
            0xB021 => page.left = word() as i16,
            0xB022 => page.right = word() as i16,
            0x9023 => page.top = Some(word() as i16),
            0x9024 => page.bottom = Some(word() as i16),
            // `sprmSPgbBrcTop` 0xD234 .. `sprmSPgbBrcRight` 0xD237, one per
            // edge, as an eight-byte `Brc` (the Word 6/95 twins are 0x702B..).
            0xD234 => border.0 = crate::fmt::read_brc(operand),
            0xD235 => border.1 = crate::fmt::read_brc(operand),
            0xD236 => border.2 = crate::fmt::read_brc(operand),
            0xD237 => border.3 = crate::fmt::read_brc(operand),
            // `sprmSCcolumns`: the count is stored one less than it is.
            // `sprmSBkc`: how this section begins. Word omits it for the
            // default (a new page).
            0x3009 => start = SectionStart::from_code(operand.first().copied().unwrap_or(2)),
            // `sprmSFEvenlySpaced` false, then one `sprmSDxaColWidth` per
            // column: the operand is a one-byte column index and the width.
            0x3005 => uneven = operand.first().is_some_and(|b| *b == 0),
            0xF203 => {
                let slot = widths.get_or_insert([0; MAX_COLUMN_WIDTHS]);
                let column = operand.first().copied().unwrap_or(0) as usize;
                if let Some(entry) = slot.get_mut(column) {
                    *entry = u16::from_le_bytes([operand[1], operand[2]]) as i16;
                }
            }
            0x500B => count = word().saturating_add(1) as u8,
            0x900C => spacing = word() as i16,
            0x3019 => line_between = operand.first().is_some_and(|b| *b != 0),
            _ => {}
        }
        at = body_at + size;
    }
    if count > 1 {
        // Word only records the widths when it also says they are uneven.
        let widths = if uneven { widths } else { None };
        page.columns = Some(Columns { count, spacing, line_between, widths });
    }
    page.start = start;
    if border.0.is_some() || border.1.is_some() || border.2.is_some() || border.3.is_some() {
        page.border = Some(PageBorder { top: border.0, left: border.1, bottom: border.2, right: border.3 });
    }
    seen.then_some(page)
}

fn u32_at_in(data: &[u8], at: usize) -> u32 {
    u32::from_le_bytes([data[at], data[at + 1], data[at + 2], data[at + 3]])
}

/// A bookmark string table (`SttbfBkmk`, FIB pair 21): `fExtend`, `cData`,
/// `cbExtra`, then one `cch` + UTF-16 name per entry.
fn bookmark_names(table: &[u8], fc: u32, lcb: u32) -> Vec<String> {
    if lcb < 6 {
        return Vec::new();
    }
    let Some(sttb) = table.get(fc as usize..(fc + lcb) as usize) else {
        return Vec::new();
    };
    let f_extend = u16::from_le_bytes([sttb[0], sttb[1]]);
    let count = u16::from_le_bytes([sttb[2], sttb[3]]) as usize;
    let cb_extra = u16::from_le_bytes([sttb[4], sttb[5]]) as usize;
    let mut out = Vec::with_capacity(count);
    let mut at = 6usize;
    for _ in 0..count {
        if f_extend == 0xFFFF {
            if at + 2 > sttb.len() {
                break;
            }
            let cch = u16::from_le_bytes([sttb[at], sttb[at + 1]]) as usize;
            at += 2;
            let end = (at + cch * 2).min(sttb.len());
            let units: Vec<u16> = sttb[at..end]
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect();
            out.push(String::from_utf16_lossy(&units));
            at = end + cb_extra;
        } else {
            if at + 1 > sttb.len() {
                break;
            }
            let cch = sttb[at] as usize;
            at += 1;
            let end = (at + cch).min(sttb.len());
            out.push(String::from_utf8_lossy(&sttb[at..end]).into_owned());
            at = end + cb_extra;
        }
    }
    out
}

/// The `ibkl` field of each `BKF` in `PlcfBkf` (FIB pair 22).
fn bookmark_indices(table: &[u8], fc: u32, lcb: u32) -> Vec<u16> {
    // A PLC is `count+1` CPs then `count` entries of 4 bytes (BKF).
    let count = (lcb as usize).saturating_sub(4) / 8;
    let Some(plc) = table.get(fc as usize..(fc + lcb) as usize) else {
        return Vec::new();
    };
    (0..count)
        .map(|i| {
            let at = (count + 1) * 4 + i * 4;
            u16::from_le_bytes([plc[at], plc[at + 1]])
        })
        .collect()
}

fn plcfhdd(table: &[u8], fc: u32, lcb: u32) -> Vec<u32> {
    if lcb < 8 {
        return Vec::new();
    }
    let Some(plc) = table.get(fc as usize..(fc + lcb) as usize) else {
        return Vec::new();
    };
    (0..plc.len() / 4)
        .map(|i| u32::from_le_bytes([plc[i * 4], plc[i * 4 + 1], plc[i * 4 + 2], plc[i * 4 + 3]]))
        .collect()
}

impl Doc {
    /// The style name for an `istd` (a paragraph style index from `PAPX`, or a
    /// character style index from `sprmCIstd`).
    pub fn style_name(&self, istd: u16) -> Option<&str> {
        self.styles
            .get(istd as usize)
            .and_then(|s| s.name.as_deref())
    }

    /// The properties a style itself carries (`STD.grupe`), if it was defined.
    pub fn style_props(&self, istd: u16) -> Option<&fmt::StyleDef> {
        self.styles.get(istd as usize)
    }

    /// Every picture reachable from a `sprmCPicLocation` run.
    ///
    /// Word stores pictures in the `Data` stream, not in `WordDocument`: the
    /// character properties of the picture character (0x01) carry the offset of
    /// a `PICF` structure, whose 68-byte header is followed by OfficeArt
    /// records — an `OfficeArtSpContainer` with the shape and an
    /// `OfficeArtFBSE` (0xF007) holding the BLIP.
    pub fn pictures(&self) -> Vec<DocPicture> {
        let mut out = Vec::new();
        let mut seen: Vec<u32> = Vec::new();
        for run in &self.char_runs {
            let Some(fc) = run.props.pic_location else {
                continue;
            };
            if seen.contains(&fc) {
                continue;
            }
            seen.push(fc);
            if let Some(pic) = self.picture_at(fc) {
                out.push(pic);
            }
        }
        out
    }

    fn picture_at(&self, fc: u32) -> Option<DocPicture> {
        let data = &self.data;
        let off = fc as usize;
        let lcb = u32::from_le_bytes(data.get(off..off + 4)?.try_into().ok()?) as usize;
        let cb_header = u16::from_le_bytes(data.get(off + 4..off + 6)?.try_into().ok()?) as usize;
        // PICF: lcb (4) cbHeader (2) mfHeader (2) bm_rcWinMF (8) dxaGoal (2)
        // dyaGoal (2) mx (2) my (2) dxaCropLeft … (8×2) brcl (2) …
        let start = off + cb_header.max(0x44);
        let end = (off + lcb).min(data.len());
        if start >= end {
            return None;
        }
        let blip = find_blip(data, start, end)?;
        Some(DocPicture {
            fc,
            kind: blip.kind,
            data: blip.data.to_vec(),
        })
    }
}

/// Depth-first search for a BLIP in an OfficeArt record range.
fn find_blip(data: &[u8], start: usize, end: usize) -> Option<office_blip::Blip<'_>> {
    let mut pos = start;
    while pos + 8 <= end {
        let ver_inst = u16::from_le_bytes([data[pos], data[pos + 1]]);
        let kind = u16::from_le_bytes([data[pos + 2], data[pos + 3]]);
        let len = u32::from_le_bytes([
            data[pos + 4],
            data[pos + 5],
            data[pos + 6],
            data[pos + 7],
        ]) as usize;
        let body = data.get(pos + 8..pos + 8 + len).unwrap_or(&data[pos + 8..]);
        if kind == office_blip::RT_FBSE {
            if let Some(blip) = office_blip::from_bse(body) {
                return Some(blip);
            }
        } else if office_blip::is_blip(kind) {
            if let Some(blip) = office_blip::from_blip(body) {
                return Some(blip);
            }
        } else if ver_inst & 0x000F == 0x000F {
            // 0xF ⇒ container (0xF000..0xF006): recurse into it.
            if let Some(blip) = find_blip(data, pos + 8, (pos + 8 + len).min(end)) {
                return Some(blip);
            }
        }
        pos += 8 + len;
    }
    None
}

/// Follow one `PlcfBte*` pair (`PlcfBteChpx` = pair 12, `PlcfBtePapx` = 13)
/// to its 512-byte FKP pages and decode each of them.
fn formatting_pages<T>(
    word: &[u8],
    table: &[u8],
    pair_index: usize,
    decode: fn(&[u8]) -> Vec<T>,
) -> Vec<T> {
    let o = 0x9A + pair_index * 8;
    let (Some(fc), Some(lcb)) = (
        word.get(o..o + 4).map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]])),
        word.get(o + 4..o + 8).map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]])),
    ) else {
        return Vec::new();
    };
    if lcb == 0 {
        return Vec::new();
    }
    let Some(plc) = table.get(fc as usize..(fc + lcb) as usize) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    for pn in fmt::bte_pages(plc) {
        let start = pn as usize * 512;
        if let Some(page) = word.get(start..start + 512) {
            out.extend(decode(page));
        }
    }
    out
}

/// Parse the style sheet (`STSH`) out of the table stream.
///
/// The layout was measured on real files, and WPS and Microsoft agree on it:
/// `cbStshi u16`, `cstd u16`, `cbSTDBaseInFile u16`, … , then `cstd` `STD`
/// records starting at `2 + cbStshi`, each a `cbStd u16` length followed by
/// that many bytes. The style name (`Xstz`) sits at `STD + cbSTDBaseInFile`:
/// a `cch u16` count followed by UTF-16 characters.
///
/// `cbStd == 0` means the style exists in the index space but its definition
/// was not written — Word omits built-in styles that are still at their
/// defaults — so it gets no name.
///
/// Note the leading `cbStshi`: it is not in MS-DOC 2.9.272's `STSHI`, but both
/// `PROTTPLN.DOC` (1118) and the WPS samples (1062) carry it, and the `STD`
/// walk only lands exactly on the end of the block when it is honoured.
fn parse_stsh(table: &[u8], fc: u32, lcb: u32) -> Vec<fmt::StyleDef> {
    let Some(block) = table.get(fc as usize..(fc + lcb) as usize) else {
        return Vec::new();
    };
    let u16_at = |o: usize| -> Option<u16> {
        block
            .get(o..o + 2)
            .map(|b| u16::from_le_bytes([b[0], b[1]]))
    };
    let (Some(cb_stshi), Some(cstd), Some(cb_base)) = (u16_at(0), u16_at(2), u16_at(4)) else {
        return Vec::new();
    };
    let mut out = Vec::with_capacity(cstd as usize);
    let mut pos = 2 + cb_stshi as usize;
    for istd in 0..cstd {
        let Some(cb_std) = u16_at(pos) else { break };
        let body = pos + 2;
        let mut style = fmt::StyleDef::default();
        if cb_std > 0 {
            let at = body + cb_base as usize;
            let limit = (body + cb_std as usize).min(block.len());
            let mut rest = limit;
            if let Some(cch) = u16_at(at) {
                if let Some(chars) = block.get(at + 2..limit) {
                    let take = (cch as usize * 2).min(chars.len());
                    let name = decode_utf16le(&chars[..take]);
                    if !name.is_empty() {
                        style.name = Some(name);
                    }
                    // The name is NUL-terminated, then the `grupe` array
                    // follows: `cbUPX u16` + that many bytes of `grpprl`.
                    rest = (at + 2 + take + 2).min(limit);
                }
            }
            if rest < limit {
                // A paragraph style's first property block opens with the
                // style's own `istd` (MS-DOC 2.9.272, `STD.grupe`: a `stk` 1
                // style whose `cupx` is 2 starts its first `UPX` with the
                // `istd`), two bytes counted in its `cbUPX`. Reading them as a
                // `sprm` slides every property in the block by one pair —
                // `0f 00 03 24 03 00` pars as a sprm `0x000F` plus operand
                // and then a `0x2403` whose operand is the pad byte — so the
                // style's justification and size never reached `StyleDef`.
                // Word writes it for every style (`samples/ms/styles.doc`,
                // `Heading 1`: `01 00 05 24 01 ...`) and so does WPS
                // (`samples/formatted.doc`, `正文`: `00 00 61 24 03 ...`).
                let stk = u16_at(body + 2).map_or(0, |w| w & 0x000F);
                let cupx = u16_at(body + 4).map_or(0, |w| w & 0x00FF);
                let mut first = true;
                for upx in fmt::style_upx(&block[rest..limit]) {
                    let mut upx = upx;
                    // Only strip when the bytes are the `istd` this record is
                    // being read as: a first block that opens with a real
                    // `sprm` must keep those two bytes.
                    if first
                        && stk == 1
                        && cupx >= 1
                        && upx.len() >= 2
                        && u16::from_le_bytes([upx[0], upx[1]]) == istd
                    {
                        upx = &upx[2..];
                    }
                    first = false;
                    // The array holds a paragraph block and a character block;
                    // feeding both to both walkers is safe because each only
                    // reacts to the `sprm` ids it knows.
                    fmt::apply_para_sprms(&mut style.para, upx);
                    fmt::apply_char_sprms(&mut style.char, upx);
                }
            }
        }
        out.push(style);
        pos = body + cb_std as usize;
    }
    out
}

/// Walk the CLX: zero or more `Prc` (0x01) records followed by one `Pcdt`
/// (0x02) that carries the `PlcPcd` (CP array + PCD array).
fn parse_clx(clx: &[u8], word: &[u8]) -> Result<Vec<Piece>> {
    let mut i = 0usize;
    loop {
        let kind = *clx.get(i).ok_or(Error::BadClx("empty CLX"))?;
        match kind {
            0x01 => {
                // Prc: cbGrpprl (u16) + grpprl — property modifiers, skipped
                let cb = u16::from_le_bytes([
                    *clx.get(i + 1).ok_or(Error::BadClx("Prc length"))?,
                    *clx.get(i + 2).ok_or(Error::BadClx("Prc length"))?,
                ]) as usize;
                i += 3 + cb;
            }
            0x02 => {
                let lcb = u32::from_le_bytes([
                    *clx.get(i + 1).ok_or(Error::BadClx("Pcdt length"))?,
                    *clx.get(i + 2).ok_or(Error::BadClx("Pcdt length"))?,
                    *clx.get(i + 3).ok_or(Error::BadClx("Pcdt length"))?,
                    *clx.get(i + 4).ok_or(Error::BadClx("Pcdt length"))?,
                ]) as usize;
                let plc = clx
                    .get(i + 5..i + 5 + lcb)
                    .ok_or(Error::BadClx("PlcPcd out of range"))?;
                return parse_plcpcd(plc, word);
            }
            other => return Err(Error::BadClx(if other == 0x00 { "zero byte" } else { "unknown CLX tag" })),
        }
    }
}

fn parse_plcpcd(plc: &[u8], word: &[u8]) -> Result<Vec<Piece>> {
    if plc.len() < 4 {
        return Err(Error::BadClx("PlcPcd too short"));
    }
    // A PlcPcd of n pieces is 4*(n+1) bytes of CPs followed by 8*n bytes of
    // PCDs: 4*(n+1) + 8*n = lcb  =>  n = (lcb - 4) / 12.
    if (plc.len() - 4) % 12 != 0 {
        return Err(Error::BadClx("PlcPcd length not of form 4+12n"));
    }
    let n = (plc.len() - 4) / 12;
    let mut cps = Vec::with_capacity(n + 1);
    for k in 0..=n {
        let o = k * 4;
        cps.push(u32::from_le_bytes([plc[o], plc[o + 1], plc[o + 2], plc[o + 3]]));
    }
    let pcd_base = 4 * (n + 1);
    let mut pieces = Vec::with_capacity(n);
    for k in 0..n {
        let pcd = &plc[pcd_base + k * 8..pcd_base + k * 8 + 8];
        // PCD: flags(u16) fc(u32) prm(u16). fc bit 30 = fCompressed.
        let fc_raw = u32::from_le_bytes([pcd[2], pcd[3], pcd[4], pcd[5]]);
        let compressed = fc_raw & 0x4000_0000 != 0;
        let fc = fc_raw & 0x3FFF_FFFF;
        let cp_start = cps[k];
        let cp_end = cps[k + 1];
        let n_chars = cp_end.saturating_sub(cp_start) as usize;
        // Compressed pieces are stored at half the byte offset.
        let byte_off = if compressed { (fc as usize) / 2 } else { fc as usize };
        let byte_len = if compressed { n_chars } else { n_chars * 2 };
        let raw = word
            .get(byte_off..byte_off + byte_len)
            .ok_or(Error::Truncated("piece text in WordDocument"))?;
        let text = if compressed {
            decode_cp1252(raw)
        } else {
            decode_utf16le(raw)
        };
        pieces.push(Piece {
            cp_start,
            cp_end,
            fc: fc_raw,
            compressed,
            text,
        });
    }
    Ok(pieces)
}


/// The parts of a Word document's text stream.
///
/// Word concatenates every "story" into one stream: the main text first, then
/// footnotes, headers and footers, macros, annotations, endnotes and textbox
/// text. The FIB's `fibRgLw97` counts say where each one starts, so no extra
/// structures are needed to split them apart.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Story {
    Main,
    Footnote,
    Header,
    Annotation,
    Endnote,
    Textbox,
    HeaderTextbox,
}

impl Story {
    /// Order of the stories inside the text stream.
    pub const ALL: [Story; 7] = [
        Story::Main,
        Story::Footnote,
        Story::Header,
        Story::Annotation,
        Story::Endnote,
        Story::Textbox,
        Story::HeaderTextbox,
    ];

    pub fn name(&self) -> &'static str {
        match self {
            Story::Main => "main",
            Story::Footnote => "footnote",
            Story::Header => "header",
            Story::Annotation => "annotation",
            Story::Endnote => "endnote",
            Story::Textbox => "textbox",
            Story::HeaderTextbox => "header-textbox",
        }
    }
}

/// The field table `PlcffldMom` (FIB pair 16): one cut point per field mark in
/// the main text, plus one `FLD` per cut point but the last. The PLC holds every
/// mark of the field — the `0x13`, the `0x14` and the `0x15` — so the entries
/// come in threes, and the `FLD`'s high byte on the begin mark is the `flt` type
/// code ([MS-DOC] §2.9.90).
///
/// A `FLD` is 1 byte when its `cchAndFlags` stays under `0x80` (`fldchOnly`: the
/// mark exists in the text but the table carries no type) and 2 bytes
/// otherwise, and the PLC's total size is what tells the two apart: `4k + 2(k -
/// 1)` versus `4k + (k - 1)` for `k` cut points. Word 2016 writes the 2-byte
/// form for every field it types, and so does our writer.
fn plcf_fld(table: &[u8], fc: u32, lcb: u32) -> Vec<(u32, u16)> {
    let lcb = lcb as usize;
    // `lcb = 4k + w(k - 1)` with `w` the FLD width in bytes.
    let width = if lcb >= 4 && (lcb - 4) % 6 == 0 {
        2
    } else if lcb >= 4 && (lcb - 4) % 5 == 0 {
        1
    } else {
        return Vec::new();
    };
    let count = (lcb - 4) / (4 + width) + 1;
    let Some(plc) = table.get(fc as usize..fc as usize + lcb) else {
        return Vec::new();
    };
    (0..count - 1)
        .filter_map(|i| {
            let cp = plc.get(i * 4..i * 4 + 4)?;
            let cp = u32::from_le_bytes([cp[0], cp[1], cp[2], cp[3]]);
            let at = count * 4 + i * width;
            // The 2-byte form keeps `fldch` in the low byte and the `flt` code
            // in the high one; the 1-byte form is the mark alone.
            let low = u16::from(plc.get(at).copied().unwrap_or(0));
            let high = if width == 2 { u16::from(plc.get(at + 1).copied().unwrap_or(0)) } else { 0 };
            Some((cp, low | (high << 8)))
        })
        .collect()
}

/// `PlcffndRef` cut points. Unlike the bare arrays this PLC trails one 2-byte
/// `FRD` per note after the cut points, so `lcb` is `4k + 2(k-1)` for k cut
/// points: `samples/ms/footnote2.doc` reads `lcb = 10` for `[17, 63]` plus one
/// `FRD`, and `samples/ms/footnote.doc` `lcb = 16` for `[31, 75, 166]` plus two.
/// Reading the whole `lcb` as u32s turns each `FRD` into a bogus cut point.
fn plcfndref(table: &[u8], fc: u32, lcb: u32) -> Vec<u32> {
    let Some(count) = lcb.checked_add(2).map(|n| (n / 6) as usize) else {
        return Vec::new();
    };
    let Some(plc) = table.get(fc as usize..(fc + lcb) as usize) else {
        return Vec::new();
    };
    (0..count)
        .filter_map(|i| plc.get(i * 4..i * 4 + 4))
        .map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
        .collect()
}
/// The `FRD` words that `PlcffndRef` stores after its cut points, one per note.
fn plcfndref_frd(table: &[u8], fc: u32, lcb: u32) -> Vec<u16> {
    let Some(count) = lcb.checked_add(2).map(|n| (n / 6) as usize) else {
        return Vec::new();
    };
    if count == 0 {
        return Vec::new();
    }
    let Some(plc) = table.get(fc as usize..(fc + lcb) as usize) else {
        return Vec::new();
    };
    (0..count - 1)
        .filter_map(|i| plc.get(count * 4 + i * 2..count * 4 + i * 2 + 2))
        .map(|b| u16::from_le_bytes([b[0], b[1]]))
        .collect()
}

/// One list definition parsed from `PlfLst`; `levels` are outermost first.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ListDef {
    pub lsid: i32,
    pub levels: Vec<fmt::ListFormat>,
}

/// Parse `PlfLst` (FIB pair 73) and the `LVL` array that follows it.
///
/// `PlfLst` is `cLst` (u16) then `cLst` 28-byte `LSTF`s; the `LVL`s live right
/// after the PLC (`fc + lcb`), one per level, with a simple list carrying a
/// single level and a multi-level list nine.
fn parse_plflst(table: &[u8], fc: u32, lcb: u32) -> Vec<ListDef> {
    // Word leaves the pair at 0/0 for a document with no lists.
    if lcb == 0 {
        return Vec::new();
    }
    let base = fc as usize;
    let Some(head) = table.get(base..base + 2) else { return Vec::new() };
    let clst = u16::from_le_bytes([head[0], head[1]]) as usize;
    let mut defs = Vec::with_capacity(clst);
    // The LVL array starts right after the PlfLst body (`fc + lcb`).
    let mut cursor = base + lcb as usize;
    for i in 0..clst {
        let at = base + 2 + i * 28;
        let Some(lstf) = table.get(at..at + 28) else { break };
        let lsid = i32::from_le_bytes([lstf[0], lstf[1], lstf[2], lstf[3]]);
        let simple = lstf[26] & 0x01 != 0;
        let count = if simple { 1 } else { 9 };
        let mut levels = Vec::with_capacity(count);
        for lvl in 0..count {
            let Some((def, next)) = parse_lvl(table, cursor, lvl as u8) else { break };
            levels.push(def);
            cursor = next;
        }
        defs.push(ListDef { lsid, levels });
    }
    defs
}

/// One `LVL` record at `at`: `LVLF` (28) + `grpprlPapx` + `grpprlChpx` + `Xst`.
fn parse_lvl(table: &[u8], at: usize, level: u8) -> Option<(fmt::ListFormat, usize)> {
    let lvlf = table.get(at..at + 28)?;
    let start = i32::from_le_bytes([lvlf[0], lvlf[1], lvlf[2], lvlf[3]]);
    let nfc = lvlf[4];
    // `rgbxchNums[9]` at 6..15 marks which template characters are placeholders.
    let placeholders: Vec<usize> = lvlf[6..15]
        .iter()
        .take_while(|b| **b != 0)
        .map(|b| (*b as usize).saturating_sub(1))
        .collect();
    let cb_chpx = lvlf[24] as usize;
    let cb_papx = lvlf[25] as usize;
    let xst_at = at + 28 + cb_papx + cb_chpx;
    let cch = u16::from_le_bytes([*table.get(xst_at)?, *table.get(xst_at + 1)?]) as usize;
    let mut template = String::new();
    for i in 0..cch {
        let off = xst_at + 2 + i * 2;
        let code = u16::from_le_bytes([*table.get(off)?, *table.get(off + 1)?]);
        let ch = char::from_u32(code as u32).unwrap_or('\u{FFFD}');
        // A placeholder becomes `1` so the caller sees `1.` rather than `\u{0}.`.
        template.push(if placeholders.contains(&i) { '1' } else { ch });
    }
    let kind = match nfc {
        0x17 => fmt::ListKind::Bullet,
        0xFF => fmt::ListKind::None,
        _ => fmt::ListKind::Number,
    };
    let end = xst_at + 2 + cch * 2;
    Some(
        (
            fmt::ListFormat { kind, level, text: template, start },
            end,
        ),
    )
}

/// The `lsid` of every list override in `PlfLfo` (FIB pair 74), in `ilfo` order.
fn parse_plflfo(table: &[u8], fc: u32, lcb: u32) -> Vec<i32> {
    // Word leaves the pair at 0/0 for a document with no lists.
    if lcb == 0 {
        return Vec::new();
    }
    let base = fc as usize;
    let Some(head) = table.get(base..base + 4) else { return Vec::new() };
    let mac = u32::from_le_bytes([head[0], head[1], head[2], head[3]]) as usize;
    let mut out = Vec::with_capacity(mac);
    for i in 0..mac {
        let at = base + 4 + i * 16;
        let Some(lfo) = table.get(at..at + 4) else { break };
        out.push(i32::from_le_bytes([lfo[0], lfo[1], lfo[2], lfo[3]]));
    }
    out
}

/// Parse the annotations (Word comments) from `PlcfandRef` (pair 4) and
/// `PlcfandTxt` (pair 5).
///
/// `PlcfandRef` is a `Plc` whose cut points bracket each comment's reference in
/// the main text; after them trail one 30-byte `ATRDPre10` per comment, whose
/// first two bytes are `xstUsrInitl` (the author's initials stored as a
/// `cch`-prefixed UTF-16 string). `PlcfandTxt` slices the annotation story, one
/// `U+0005`-prefixed block per comment. `samples/ms/comments.doc` reads
/// `PlcfandRef lcb = 72` for `[27, 58, 98]` plus two `ATRDPre10`, and
/// `PlcfandTxt lcb = 16` for `[0, 18, 33, 36]`.
fn parse_comments(
    table: &[u8],
    ref_fc: u32,
    ref_lcb: u32,
    txt_fc: u32,
    txt_lcb: u32,
    story: &str,
) -> Vec<DocComment> {
    // Each comment costs 4 bytes of cut-point plus 30 bytes of `ATRDPre10`, so
    // `lcb = 4(n+1) + 30n = 34n + 4`.
    if ref_lcb < 4 {
        return Vec::new();
    }
    let count = ((ref_lcb - 4) / 34) as usize;
    let Some(plc) = table.get(ref_fc as usize..(ref_fc + ref_lcb) as usize) else {
        return Vec::new();
    };
    let cut = |i: usize| -> u32 {
        let at = i * 4;
        u32::from_le_bytes([plc[at], plc[at + 1], plc[at + 2], plc[at + 3]])
    };
    let atrds = &plc[(count + 1) * 4..];
    // `PlcfandTxt` cut points slice the annotation story, two per comment (its
    // own characters, then the paragraph that follows).
    let txt = plcfhdd(table, txt_fc, txt_lcb);

    let mut out = Vec::with_capacity(count);
    for i in 0..count {
        let anchor = cut(i);
        // The initials ride in the `ATRDPre10` at 30 bytes per comment.
        let initials = atrds
            .get(i * 30..i * 30 + 30)
            .map(|a| {
                let cch = u16::from_le_bytes([a[0], a[1]]) as usize;
                let mut s = String::new();
                for k in 0..cch {
                    let at = 2 + k * 2;
                    if let Some(code) = a.get(at..at + 2) {
                        s.push(char::from_u32(u16::from_le_bytes([code[0], code[1]]) as u32).unwrap_or('?'));
                    }
                }
                s
            })
            .unwrap_or_default();
        // The comment's own text lives between consecutive `PlcfandTxt` cut
        // points, one `U+0005` block each; drop the leading mark.
        let text = txt
            .get(i)
            .zip(txt.get(i + 1))
            .and_then(|(&from, &to)| {
                let from = from as usize;
                let to = to as usize;
                story.get(from..to).map(|slice| {
                    slice
                        .trim_start_matches(['\u{5}', '\u{2}'])
                        .trim_end_matches(['\r', '\n'])
                        .to_string()
                })
            })
            .unwrap_or_default();
        out.push(DocComment { anchor, initials, text });
    }
    out
}

impl Doc {
    /// Character range of one story inside [`Doc::full_text`].
    pub fn story_range(&self, story: Story) -> (u32, u32) {
        // fibRgLw97: cbMac, reserved, reserved, ccpText, ccpFtn, ccpHdd,
        // ccpMcr, ccpAtn, ccpEdn, ccpTxbx, ccpHdrTxbx at 0x40 + 4*i.
        let counts = |i: usize| -> u32 {
            // The counts are cached on the Fib at parse time for the main text;
            // the rest are read from the same offsets on demand.
            self.fib.ccp_counts.get(i).copied().unwrap_or(0)
        };
        let start = match story {
            Story::Main => 0,
            Story::Footnote => counts(0),
            Story::Header => counts(0) + counts(1),
            // The macro story sits between the headers and the annotations;
            // it is almost always empty, but skipping it would shift every
            // later story by the macros' length.
            Story::Annotation => counts(0) + counts(1) + counts(2) + counts(3),
            Story::Endnote => counts(0) + counts(1) + counts(2) + counts(3) + counts(4),
            Story::Textbox => {
                counts(0) + counts(1) + counts(2) + counts(3) + counts(4) + counts(5)
            }
            Story::HeaderTextbox => {
                counts(0) + counts(1) + counts(2) + counts(3) + counts(4) + counts(5) + counts(6)
            }
        };
        let len = match story {
            Story::Main => counts(0),
            Story::Footnote => counts(1),
            Story::Header => counts(2),
            Story::Annotation => counts(4),
            Story::Endnote => counts(5),
            Story::Textbox => counts(6),
            Story::HeaderTextbox => counts(7),
        };
        (start, start + len)
    }

    /// The text of one story, control characters untouched.
    pub fn story(&self, story: Story) -> String {
        let (a, b) = self.story_range(story);
        self.full_text
            .chars()
            .skip(a as usize)
            .take((b - a) as usize)
            .collect()
    }

    /// The header story's slots as text, one entry per `PlcfHdd` slot. Only the
    /// per-section slots are named by [`Doc::header_footer`]; this returns the
    /// raw separators too, which is what the CP layout actually contains.
    pub fn hdd_story_slots(&self) -> Vec<String> {
        let story = self.story(Story::Header);
        let chars: Vec<char> = story.chars().collect();
        self.hdd_slots
            .windows(2)
            .map(|w| {
                let (a, b) = (w[0] as usize, w[1] as usize);
                chars.get(a..b).map(|s| s.iter().collect()).unwrap_or_default()
            })
            .collect()
    }

    /// The primary header and footer text for one section (0-based), as Word's
    /// `Headers.Item(1)` and `Footers.Item(1)` report them. The six
    /// document-wide separators come first, then six slots per section in the
    /// order even-page header, primary header, even-page footer, primary footer,
    /// first-page header, first-page footer.
    pub fn header_footer(&self, section: usize) -> Option<(String, String)> {
        self.header_footer_slots(section, 1, 3)
    }

    /// The header and footer of the first page of `section`, if the section
    /// carries a separate pair.
    ///
    /// Word only shows these when the section has `sprmSFTitlePage` set; the
    /// slots exist either way, so an empty pair means "not used".
    pub fn first_page_header_footer(&self, section: usize) -> Option<(String, String)> {
        self.header_footer_slots(section, 4, 5)
    }

    /// The header and footer of even-numbered pages of `section`.
    ///
    /// Word only shows these when the document's `DOP` has `fFacingPages` set.
    pub fn even_page_header_footer(&self, section: usize) -> Option<(String, String)> {
        self.header_footer_slots(section, 0, 2)
    }

    /// Read one pair of `PlcfHdd` slots, trimming the paragraph marks Word
    /// keeps in them.
    fn header_footer_slots(
        &self,
        section: usize,
        header_slot: usize,
        footer_slot: usize,
    ) -> Option<(String, String)> {
        let slots = self.hdd_story_slots();
        let base = 6 + section * 6;
        let header = slots.get(base + header_slot)?.trim_end_matches('\r').to_string();
        let footer = slots.get(base + footer_slot)?.trim_end_matches('\r').to_string();
        Some((header, footer))
    }

    /// Each footnote's reference mark, in order: the auto-numbered ones are
    /// `None`, custom-marked ones carry their literal character. The mark sits
    /// in the main text exactly where `footnote_slots[i]` points, so this reads
    /// that character back when the corresponding `FRD` has `fAuto` clear.
    pub fn footnote_marks(&self) -> Vec<Option<char>> {
        let main: Vec<char> = self.story(Story::Main).chars().collect();
        let auto = &self.footnote_auto;
        (0..auto.len())
            .map(|i| {
                if auto[i] {
                    None
                } else {
                    self.footnote_slots
                        .get(i)
                        .and_then(|cp| main.get(*cp as usize).copied())
                }
            })
            .collect()
    }

    /// Each endnote's reference mark, in order: `None` for auto-numbered notes,
    /// the literal character for custom ones. Same rule as
    /// [`Doc::footnote_marks`], read through `PlcfendRef`.
    pub fn endnote_marks(&self) -> Vec<Option<char>> {
        let main: Vec<char> = self.story(Story::Main).chars().collect();
        let auto = &self.endnote_auto;
        (0..auto.len())
            .map(|i| {
                if auto[i] {
                    None
                } else {
                    self.endnote_slots
                        .get(i)
                        .and_then(|cp| main.get(*cp as usize).copied())
                }
            })
            .collect()
    }

    /// Every `HYPERLINK` field in the main text, as `(url, display text)`.
    ///
    /// Word stores a hyperlink as a field, not a record: the instruction sits
    /// between `0x13` and `0x14`, the visible text between `0x14` and `0x15`
    /// (`docs/doc.md` §14.14). `.xls` links are a separate `HLINK` record, but
    /// here the field is the whole thing.
    pub fn hyperlinks(&self) -> Vec<(String, String)> {
        let text: Vec<char> = self.story(Story::Main).chars().collect();
        let mut out = Vec::new();
        let mut i = 0;
        while i < text.len() {
            if text[i] != '\u{13}' {
                i += 1;
                continue;
            }
            // Gather the instruction up to the separator.
            let mut j = i + 1;
            let mut instr = String::new();
            while j < text.len() && text[j] != '\u{14}' && text[j] != '\u{15}' {
                instr.push(text[j]);
                j += 1;
            }
            let mut shown = String::new();
            if j < text.len() && text[j] == '\u{14}' {
                j += 1;
                while j < text.len() && text[j] != '\u{15}' {
                    shown.push(text[j]);
                    j += 1;
                }
            }
            let instr = instr.trim();
            if let Some(rest) = instr.strip_prefix("HYPERLINK") {
                let rest = rest.trim();
                // The instruction is a switch list followed by the target in
                // quotes: `\l "bookmark"` jumps inside the document,
                // `"https://..."` opens a file. Either way the last quoted
                // string is the target, so skip the switches instead of
                // treating the first token as the address.
                if let Some(start) = rest.find('"') {
                    if let Some(len) = rest[start + 1..].find('"') {
                        let url = &rest[start + 1..start + 1 + len];
                        if !url.is_empty() {
                            // Word pads the visible text with a trailing space
                            // before the field end; strip it like it does.
                            out.push((url.to_string(), shown.trim_end().to_string()));
                        }
                    }
                }
            }
            i = j + 1;
        }
        out
    }

    /// Every field in the main text, in document order.
    ///
    /// A field is bracketed by three marks: `0x13` opens it, `0x14` separates
    /// the instruction from the result, `0x15` closes it. Fields nest (a `TOC`
    /// entry is a `HYPERLINK` inside the `TOC` result), so this walks with a
    /// stack; a nested field's result also becomes part of the text of the field
    /// that contains it, which is what Word shows.
    pub fn fields(&self) -> Vec<Field> {
        let text: Vec<char> = self.story(Story::Main).chars().collect();
        // (start position, code, result, past the separator?)
        let mut stack: Vec<(usize, String, String, bool)> = Vec::new();
        let mut out: Vec<(usize, Field)> = Vec::new();
        // `PlcffldMom` is authoritative for the type code and is keyed by CP, so
        // a mark the text walker skipped still never borrows its neighbour's.
        let kinds: std::collections::HashMap<u32, u8> = self.field_marks.iter().copied().collect();
        // Every enclosing field that is still reading its instruction also sees
        // the nested field's own characters — marks included — so the outer
        // instruction comes back exactly as written.
        fn spill(stack: &mut [(usize, String, String, bool)], ch: char, skip_last: bool) {
            let len = stack.len() - usize::from(skip_last);
            for frame in stack.iter_mut().take(len) {
                if !frame.3 {
                    frame.1.push(ch);
                }
            }
        }
        for (pos, &ch) in text.iter().enumerate() {
            match ch {
                '\u{13}' => {
                    spill(&mut stack, ch, false);
                    stack.push((pos, String::new(), String::new(), false));
                }
                '\u{14}' => {
                    spill(&mut stack, ch, true);
                    if let Some(top) = stack.last_mut() {
                        top.3 = true;
                    }
                }
                '\u{15}' => {
                    spill(&mut stack, ch, true);
                    if let Some((start, code, result, _)) = stack.pop() {
                        let field = Field {
                            code: code.trim().to_string(),
                            result: result.trim_end().to_string(),
                            kind: kinds.get(&(start as u32)).copied().unwrap_or(0),
                        };
                        if let Some(parent) = stack.last_mut() {
                            if parent.3 {
                                parent.2.push_str(&field.result);
                            }
                        }
                        out.push((start, field));
                    }
                }
                _ => {
                    // The innermost field takes the character; every enclosing
                    // field still reading its instruction sees it verbatim.
                    let last = stack.len().saturating_sub(1);
                    for (i, frame) in stack.iter_mut().enumerate() {
                        if i == last {
                            if frame.3 {
                                frame.2.push(ch);
                            } else {
                                frame.1.push(ch);
                            }
                        } else if !frame.3 {
                            frame.1.push(ch);
                        }
                    }
                }
            }
        }
        out.sort_by_key(|(start, _)| *start);
        out.into_iter().map(|(_, field)| field).collect()
    }

    /// Every non-empty story, main text included.
    pub fn stories(&self) -> Vec<(Story, String)> {
        Story::ALL
            .iter()
            .map(|s| (*s, self.story(*s)))
            .filter(|(_, t)| !t.is_empty())
            .collect()
    }
}

/// Text decoders live in `office-enc` so .doc/.xls/.ppt agree on CP1252.
pub use office_enc::{decode_cp1252, decode_utf16le};

impl Doc {
    /// Map a byte offset in the WordDocument stream to a character position in
    /// [`Doc::text`]. FKPs store byte offsets, the piece table stores
    /// characters, so every formatting run has to cross this bridge.
    pub fn fc_to_cp(&self, fc: u32) -> Option<u32> {
        for p in &self.pieces {
            // A compressed piece addresses two characters per byte, so the FKP
            // pages (which always speak in file offsets) start at `fc / 2`.
            // Microsoft Word relies on this: its `fc` is `0x40001000` for a
            // piece whose first byte is 0x1000, while WPS writes 0x800 (an
            // already-halved offset) — comparing the raw value works for one
            // writer and fails for the other.
            let raw = p.fc & 0x3FFF_FFFF;
            let scale = if p.compressed { 1 } else { 2 };
            let piece_fc = if p.compressed { raw / 2 } else { raw };
            let len = (p.cp_end - p.cp_start) * scale;
            // `fc` may be an *end* position (a formatting run ends at the
            // first byte it does not cover), so the upper bound is inclusive:
            // without this every PAPX/CHPX run that ends exactly at `fcMac`
            // silently disappears.
            if fc >= piece_fc && fc <= piece_fc + len {
                return Some(p.cp_start + (fc - piece_fc) / scale);
            }
        }
        None
    }

    /// Resolve a paragraph's `sprmPIlfo`/`sprmPIlvl` into a concrete marker.
    ///
    /// `ilfo` indexes [`Doc::list_overrides`] one-based; the override's `lsid`
    /// names the definition in [`Doc::lists`]. When the override carries its
    /// own level formatting we would use it, but Word's simplest files (such as
    /// `samples/ms/lists.doc`) leave `clfolvl = 0` and rely on the definition's
    /// levels, which is all this reader follows.
    fn list_format(&self, ilfo: Option<u16>, ilvl: Option<u8>) -> Option<fmt::ListFormat> {
        let ilfo = ilfo?;
        if ilfo == 0 {
            return None;
        }
        let lsid = *self.list_overrides.get(ilfo as usize - 1)?;
        let def = self.lists.iter().find(|d| d.lsid == lsid)?;
        let level = ilvl.unwrap_or(0);
        def.levels.get(level as usize).cloned()
    }

    /// Every table in the main story, in document order.
    ///
    /// A table is a run of paragraphs that carry `sprmPFInTable`; the cell mark
    /// (`U+0007`) ends both a paragraph and a cell, so each of those paragraphs
    /// is one cell. The paragraph whose properties carry `sprmPFTtp` ends a row
    /// and holds the row's definition (`TDefTable`, its height, its merges), so
    /// it is consumed as the terminator rather than kept as a cell.
    pub fn tables(&self) -> Vec<fmt::Table> {
        let paragraphs = self.paragraphs_rich();
        // The mark that ends each paragraph tells a cell apart from a mere
        // paragraph break: a table cell ends with the cell mark (`U+0007`), so
        // two paragraphs inside one cell are joined instead of split.
        let mut marks = self.paragraph_marks();
        marks.truncate(paragraphs.len());
        let mut tables = Vec::new();
        let mut i = 0usize;
        while i < paragraphs.len() {
            if paragraphs[i].props.in_table != Some(true) {
                i += 1;
                continue;
            }
            let (table, next) = self.table_at(&paragraphs, &marks, i, 1);
            tables.push(table);
            i = next.max(i + 1);
        }
        tables
    }

    /// One table whose paragraphs sit at `sprmPItap` = `depth`, starting at
    /// paragraph `i`. Returns it with the index just past its last row.
    ///
    /// A nested table is not a container record: it is a run of ordinary cell
    /// paragraphs with a **deeper** `sprmPItap` inside the outer cell, so the
    /// depth is what separates the two. Word numbers the outer table 1 and
    /// every table inside it one higher.
    fn table_at(
        &self,
        paragraphs: &[fmt::Paragraph],
        marks: &[char],
        mut i: usize,
        depth: u16,
    ) -> (fmt::Table, usize) {
        let mut table = fmt::Table { columns: Vec::new(), rows: Vec::new() };
        let deep_enough = |p: &fmt::Paragraph| {
            p.props.in_table == Some(true) && p.props.itap.unwrap_or(1) >= depth
        };
        // A row runs until a row-end paragraph at *this* depth; paragraphs one
        // level deeper belong to a nested table inside one of its cells.
        while i < paragraphs.len() && deep_enough(&paragraphs[i]) {
            let mut row = fmt::TableRow { height: None, cell_merge: Vec::new(), cells: Vec::new() };
            let mut cell: Vec<fmt::Paragraph> = Vec::new();
            let mut nested: Vec<fmt::Table> = Vec::new();
            while i < paragraphs.len() && paragraphs[i].props.in_table == Some(true) {
                let paragraph = &paragraphs[i];
                let here = paragraph.props.itap.unwrap_or(1);
                if here < depth {
                    break;
                }
                if here > depth {
                    // A nested table opens inside the cell we are filling.
                    let (inner, next) = self.table_at(paragraphs, marks, i, here);
                    nested.push(inner);
                    i = next.max(i + 1);
                    continue;
                }
                // Word writes the cell mark (`U+0007`) at the end of an outer
                // table's cell, but a *nested* table's cells end with a plain
                // paragraph mark (`\r`) — verified on `tools/nest.doc`, whose
                // inner text is `in-11\rin-12\r\rin-21\rin-22\r\r`. So one
                // paragraph is one cell there.
                let ends_cell = if depth > 1 {
                    true
                } else {
                    marks.get(i) == Some(&CELL_MARK)
                };
                // Word sets `sprmPFTtp` on the outer table's row ends but not
                // on a nested table's: there the row ends where a paragraph
                // carries a fresh `TDefTable`. Verified on a Word-written
                // two-table document (`tools/nest.doc`): the inner row-end
                // paragraphs have `sprmPItap` = 2 and `col_widths`, no
                // `sprmPFTtp`.
                let row_end = paragraph.props.ttp == Some(true)
                    || (depth > 1
                        && !paragraph.props.col_widths.is_empty()
                        && paragraph.text.trim_end_matches(['\r', '\u{7}']).is_empty());
                if row_end {
                    // The row terminator: it holds the table definition and
                    // is not a cell of its own.
                    if table.columns.is_empty() && !paragraph.props.col_widths.is_empty() {
                        table.columns = paragraph.props.col_widths.clone();
                    }
                    row.height = paragraph.props.row_height;
                    row.cell_merge = paragraph.props.cell_merge.clone();
                    i += 1;
                    break;
                }
                cell.push(paragraph.clone());
                i += 1;
                if ends_cell {
                    row.cells.push(fmt::TableCell {
                        paragraphs: std::mem::take(&mut cell),
                        tables: std::mem::take(&mut nested),
                    });
                }
            }
            if !cell.is_empty() || !nested.is_empty() {
                row.cells.push(fmt::TableCell { paragraphs: cell, tables: nested });
            }
            table.rows.push(row);
        }
        (table, i)
    }

    /// The character that ends each paragraph `paragraphs_rich` emits, in the
    /// same order: the paragraph mark (`PARA_MARK`) for a plain paragraph, the
    /// cell mark (`CELL_MARK`, `U+0007`) for a table cell, and the paragraph's
    /// own last character for an unterminated final paragraph.
    fn paragraph_marks(&self) -> Vec<char> {
        let chars: Vec<char> = self.text.chars().collect();
        let mut marks = Vec::new();
        let mut start = 0usize;
        for (i, ch) in chars.iter().enumerate() {
            if start > i {
                continue;
            }
            let last = i + 1 == chars.len();
            if *ch != PARA_MARK && *ch != CELL_MARK && !last {
                continue;
            }
            marks.push(*ch);
            start = i + 1;
        }
        marks
    }

    /// Paragraphs with their formatting, in document order.
    ///
    /// Character runs are clipped to each paragraph and expressed as character
    /// offsets into `paragraph.text`, so a caller can render bold/italic runs
    /// without touching the FKP pages.
    pub fn paragraphs_rich(&self) -> Vec<fmt::Paragraph> {
        // Character runs as CP ranges, merged when neighbours agree.
        let mut cp_runs: Vec<(u32, u32, fmt::CharProps)> = Vec::new();
        for r in &self.char_runs {
            let (Some(a), Some(b)) = (self.fc_to_cp(r.fc_start), self.fc_to_cp(r.fc_end))
            else {
                continue;
            };
            match cp_runs.last_mut() {
                Some((_, end, props)) if *end == a && *props == r.props => *end = b,
                _ => cp_runs.push((a, b, r.props.clone())),
            }
        }
        let para_props: Vec<(u32, u32, fmt::ParaProps)> = self
            .para_runs
            .iter()
            .filter_map(|r| {
                Some((
                    self.fc_to_cp(r.fc_start)?,
                    self.fc_to_cp(r.fc_end)?,
                    r.props.clone(),
                ))
            })
            .collect();

        let chars: Vec<char> = self.text.chars().collect();
        let mut out = Vec::new();
        let mut start = 0u32;
        for (i, ch) in chars.iter().enumerate() {
            if start as usize > i {
                continue; // inside a paragraph already emitted
            }
            let last = i + 1 == chars.len();
            if *ch != PARA_MARK && *ch != CELL_MARK && !last {
                continue;
            }
            // A cell mark is a boundary too: the mark itself is not part of the
            // cell's text, so the paragraph ends *before* it.
            let end = if *ch == PARA_MARK || *ch == CELL_MARK {
                i as u32
            } else {
                i as u32 + 1
            };
            // A paragraph mark that no PAPX run covers inherits the previous
            // paragraph's properties, exactly like a run with `bOffset == 0`.
            let mut props = out
                .last()
                .map(|p: &fmt::Paragraph| p.props.clone())
                .unwrap_or_default();
            for (a, b, p) in &para_props {
                if *a <= start && start < *b {
                    props = p.clone();
                    break;
                }
            }
            // The style's own properties sit underneath the direct formatting
            // that `PAPX`/`CHPX` carry: start from the style, then let the
            // run's sprms win.
            if let Some(id) = props.style_id {
                if let Some(style) = self.style_props(id) {
                    let mut base = style.para.clone();
                    base.merge(&props);
                    props = base;
                }
            }
            let mut runs = Vec::new();
            for (a, b, cp) in &cp_runs {
                let (lo, hi) = ((*a).max(start), (*b).min(end));
                if lo < hi {
                    let mut cprops = cp.clone();
                    if let Some(id) = cprops.style_id {
                        if let Some(style) = self.style_props(id) {
                            let mut base = style.char.clone();
                            base.merge(&cprops);
                            cprops = base;
                        }
                    }
                    runs.push(fmt::CharSpan {
                        start: (lo - start) as usize,
                        end: (hi - start) as usize,
                        props: cprops,
                    });
                }
            }
            let style_name = props
                .style_id
                .and_then(|id| self.style_name(id))
                .map(str::to_owned);
            let list = self.list_format(props.ilfo, props.ilvl);
            out.push(fmt::Paragraph {
                text: chars[start as usize..end as usize].iter().collect(),
                props,
                runs,
                style_name,
                list,
            });
            start = end + 1;
        }
        // A trailing paragraph mark terminates the last paragraph rather than
        // starting a new one; drop the empty paragraph it would otherwise add.
        if out.last().is_some_and(|p: &fmt::Paragraph| p.text.is_empty()) {
            out.pop();
        }
        out
    }

    /// Text with Word's in-line control characters translated to something a
    /// terminal can show: `\r` -> `\n`, cell/row marks -> `\t`, field
    /// delimiters (0x13/0x14/0x15) and object anchors removed.
    pub fn plain_text(&self) -> String {
        let mut out = String::with_capacity(self.text.len());
        for ch in self.text.chars() {
            match ch {
                '\r' => out.push('\n'),
                '\u{0007}' => out.push('\t'),
                '\u{000B}' => out.push('\n'),
                '\u{0013}' | '\u{0014}' | '\u{0015}' => {}
                '\u{0001}' | '\u{0002}' | '\u{0008}' => {}
                c => out.push(c),
            }
        }
        out
    }

    /// Paragraph strings (split on Word's `\r` paragraph mark).
    pub fn paragraphs(&self) -> Vec<String> {
        self.text
            .split('\r')
            .map(|p| p.replace('\u{0007}', "\t"))
            .filter(|p| !p.is_empty())
            .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cp1252_special_block() {
        assert_eq!(decode_cp1252(&[0x93, b'h', b'i', 0x94]), "\u{201C}hi\u{201D}");
        assert_eq!(decode_cp1252(b"abc"), "abc");
        assert_eq!(decode_cp1252(&[0xE9]), "é");
    }

    #[test]
    fn utf16_surrogates_are_lossy() {
        assert_eq!(decode_utf16le(&[0x2D, 0x4E]), "中");
    }

    fn sample() -> Option<Doc> {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/hello.doc");
        if !std::path::Path::new(p).exists() {
            return None;
        }
        Some(open(p).expect("parse hello.doc"))
    }

    fn formatted() -> Option<Doc> {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/formatted.doc");
        if !std::path::Path::new(p).exists() {
            return None;
        }
        Some(open(p).expect("parse formatted.doc"))
    }

    fn encrypted() -> Option<Vec<u8>> {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/encrypted.doc");
        if !std::path::Path::new(p).exists() {
            return None;
        }
        Some(std::fs::read(p).expect("read encrypted.doc"))
    }

    /// A paragraph style's first `UPX` block opens with the style's own
    /// `istd`, counted in its `cbUPX`. Reading those two bytes as a `sprm`
    /// slid the whole block by one pair and lost every property in it, so the
    /// reader has to strip them — but only when they really are the `istd`.
    #[test]
    fn a_paragraph_styles_first_upx_opens_with_its_istd() {
        // Block 0 = istd 0x0F + sprmPJc 3 (+ pad), block 1 = sprmCHps 24.
        // istd 0 for a one-record sheet, so the prefix is `00 00`.
        let mut upx: Vec<u8> = vec![6, 0, 0x00, 0x00, 0x03, 0x24, 0x03, 0x00];
        upx.extend_from_slice(&[4, 0, 0x43, 0x4A, 0x18, 0x00]);
        let stsh = one_style(1, 2, "My Head", &upx);

        let styles = parse_stsh(&stsh, 0, stsh.len() as u32);
        assert_eq!(styles.len(), 1);
        assert_eq!(styles[0].name.as_deref(), Some("My Head"));
        assert_eq!(styles[0].para.justify, Some(3), "sprmPJc from UPX[0]");
        assert_eq!(styles[0].char.size_half_points, Some(24), "sprmCHps from UPX[1]");
    }

    /// The strip must not fire on a block that opens with a real `sprm` whose
    /// two bytes happen to equal the style's `istd` — that is why it is gated
    /// on the record's kind and on the value matching.
    #[test]
    fn a_first_upx_without_an_istd_prefix_keeps_its_first_sprm() {
        // No `istd` prefix: the block is a bare `sprm` run (a trailing zero
        // would not tile it exactly, so `cbUPX` counts only the sprm).
        let mut upx: Vec<u8> = vec![3, 0, 0x03, 0x24, 0x01]; // sprmPJc 1
        upx.extend_from_slice(&[4, 0, 0x43, 0x4A, 0x18, 0x00]); // sprmCHps 24
        // A character style (`stk` 2) never carries the prefix.
        let stsh = one_style(2, 2, "N", &upx);
        let styles = parse_stsh(&stsh, 0, stsh.len() as u32);
        assert_eq!(styles[0].para.justify, Some(1));
    }

    /// Build a one-record stylesheet whose `grupe` is `upx` verbatim.
    fn one_style(stk: u16, cupx: u16, name: &str, upx: &[u8]) -> Vec<u8> {
        let mut std: Vec<u8> = vec![0u8; 18]; // cbSTDBaseInFile
        // `istdBase` (0x0FFF = none) in the upper twelve bits, `stk` below.
        std[2..4].copy_from_slice(&(((0x0FFFu16) << 4) | (stk & 0x0F)).to_le_bytes());
        std[4..6].copy_from_slice(&cupx.to_le_bytes()); // next 0, cupx
        std.extend_from_slice(&(name.encode_utf16().count() as u16).to_le_bytes());
        for unit in name.encode_utf16() {
            std.extend_from_slice(&unit.to_le_bytes());
        }
        std.extend_from_slice(&0u16.to_le_bytes()); // NUL terminator
        std.extend_from_slice(upx);
        // `cbStshi` counts the `Stshif` that follows it: `cstd`,
        // `cbSTDBaseInFile` and the rest of the fixed fields.
        let mut stsh: Vec<u8> = vec![4, 0, 1, 0];
        stsh.extend_from_slice(&18u16.to_le_bytes());
        stsh.extend_from_slice(&(std.len() as u16).to_le_bytes());
        stsh.extend_from_slice(&std);
        stsh
    }

    #[test]
    fn refuses_an_encrypted_document_without_a_password() {
        let Some(bytes) = encrypted() else { return };
        assert!(matches!(parse(&bytes), Err(Error::Encrypted)));
        assert!(matches!(
            parse_with_password(&bytes, "wrong-password"),
            Err(Error::WrongPassword)
        ));
    }

    #[test]
    fn decrypts_the_sample_document() {
        let Some(bytes) = encrypted() else { return };
        let d = parse_with_password(&bytes, "secret123").expect("decrypt");
        let scheme = d.encryption.expect("scheme recorded");
        assert_eq!(scheme.name(), "RC4 (legacy, v1.1)");
        assert_eq!(d.fib.n_fib, 0x00C1);
        assert_eq!(d.fib.ccp_text, 39);
        assert_eq!(d.fib.flags & 0x0100, 0x0100, "fEncrypted stays set in the FIB");
        assert!(d.text.starts_with("ENCRYPTED-DOC-777"));
        assert!(d.text.contains("Second secret line."));
    }

    #[test]
    fn splits_the_text_stream_into_stories() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/stories.doc");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let d = open(p).expect("parse stories.doc");
        // fibRgLw97: ccpText 57, ccpFtn 19, ccpHdd 33, the rest empty.
        assert_eq!(d.fib.ccp_counts, [57, 19, 33, 0, 0, 0, 0, 0]);
        let main = d.story(Story::Main);
        assert!(main.starts_with("Body paragraph one.\rBody paragraph two.\r"));
        assert_eq!(main.chars().count(), 57);
        let ftn = d.story(Story::Footnote);
        assert_eq!(ftn.chars().count(), 19);
        assert!(ftn.contains("FOOTNOTE-MARK-33"));
        let hdd = d.story(Story::Header);
        assert_eq!(hdd.chars().count(), 33);
        assert!(hdd.contains("HEADER-MARK-11"));
        assert!(hdd.contains("FOOTER-MARK-22"));
        // The stories partition the stream exactly.
        let total: usize = d.stories().iter().map(|(_, t)| t.chars().count()).sum();
        assert_eq!(total, d.full_text.chars().count() - 1);
        assert!(d.story(Story::Endnote).is_empty());
    }

    #[test]
    fn reads_comments_from_the_sample() {
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms");
        let path = format!("{dir}/comments.doc");
        if !std::path::Path::new(&path).exists() {
            return;
        }
        let d = open(&path).expect("parse comments sample");
        assert_eq!(d.comments.len(), 2);
        assert_eq!(d.comments[0].initials, "jy");
        assert_eq!(d.comments[0].text, "needs a citation");
        assert_eq!(d.comments[1].text, "second remark");
        // The reference mark sits in the main text at each anchor.
        let marks: Vec<u32> = d
            .text
            .chars()
            .enumerate()
            .filter(|(_, c)| *c == '\u{5}')
            .map(|(i, _)| i as u32)
            .collect();
        assert_eq!(marks, vec![d.comments[0].anchor, d.comments[1].anchor]);
    }

    #[test]
    fn reads_an_internal_hyperlink_with_its_bookmark() {
        let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/hyperlink-internal.doc");
        if !std::path::Path::new(path).exists() {
            return;
        }
        let d = open(path).expect("parse the internal-link sample");
        // Word writes `HYPERLINK \l "bookmark"`: the switch comes first, so the
        // reader must not mistake it for the address.
        assert_eq!(d.hyperlinks(), vec![("alpha".to_string(), "jump".to_string())]);
        assert_eq!(d.bookmarks.len(), 1);
        assert_eq!(d.bookmarks[0].name, "alpha");
    }

    #[test]
    fn reads_bookmarks_from_the_sample() {
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms");
        let path = format!("{dir}/bookmarks.doc");
        if !std::path::Path::new(&path).exists() {
            return;
        }
        let d = open(&path).expect("parse the bookmark sample");
        let found: Vec<(&str, u32, u32)> = d
            .bookmarks
            .iter()
            .map(|b| (b.name.as_str(), b.start, b.end))
            .collect();
        // Word's own coordinates, cross-checked with
        // `tools/check_bookmarks.ps1` (which prints `Bookmark.Start/End`).
        assert_eq!(found, vec![("alpha", 6, 12), ("beta", 19, 23), ("tail", 31, 36)]);
        let text = |start: u32, end: u32| -> String {
            d.text.chars().skip(start as usize).take((end - start) as usize).collect()
        };
        assert_eq!(text(6, 12), "target");
        assert_eq!(text(31, 36), "line.");
    }

    #[test]
    fn reads_table_borders_and_cell_shading_from_the_sample() {
        // Word keeps both on the row-end paragraph: `sprmTTableBorders`
        // (0xD613) for the six edges and `sprmTDefTableShd` (0xD670) for the
        // cells, which is where `samples/ms/table-format.doc` puts them.
        let doc = open("../../samples/ms/table-format.doc").expect("open");
        let ends: Vec<_> = doc
            .para_runs
            .iter()
            .filter(|r| r.props.ttp == Some(true))
            .collect();
        assert_eq!(ends.len(), 2, "one row-end paragraph per row");
        let borders = ends[0].props.table_borders.expect("borders");
        let outside = borders.top.expect("top");
        assert_eq!(outside.kind, 1);
        assert_eq!(outside.width, 8);
        assert_eq!(outside.colour, Some((0xFF, 0, 0)));
        assert_eq!(borders.bottom.expect("bottom").width, 8);
        assert_eq!(borders.inside_h.expect("inside").width, 4);
        let shading = &ends[0].props.cell_shading;
        assert_eq!(shading.len(), 2);
        assert_eq!(shading[0].background, Some((0xFF, 0xFF, 0)));
        assert_eq!(shading[1].background, None);
    }

    #[test]
    fn tables_split_cells_at_the_cell_mark_not_at_every_paragraph() {
        // `samples/ms/table-merge.doc` as Word 2016 reads it: row 1 is
        // `[11\r12] [13]` (A1:B1 merged across, two paragraphs in one cell),
        // row 2 is `[21\r31] [22] [23]`, row 3 is `[] [32] [33]`.
        let doc = open("../../samples/ms/table-merge.doc").expect("open");
        let tables = doc.tables();
        assert_eq!(tables.len(), 1);
        let table = &tables[0];
        assert_eq!(table.rows.len(), 3);
        assert_eq!(table.column_count(), 2, "`TDefTable` counts the columns");
        assert_eq!(table.columns, vec![0, 5537, 8306]);
        assert_eq!(
            table.text_rows(),
            vec![
                vec!["11\n12".to_string(), "13".to_string()],
                vec!["21\n31".to_string(), "22".to_string(), "23".to_string()],
                vec![String::new(), "32".to_string(), "33".to_string()],
            ]
        );
        // The row-end paragraph holds the geometry, not a cell.
        assert!(table.rows[0].cells.iter().all(|c| c.text() != "\u{7}"));
        assert_eq!(table.rows[1].cell_merge, vec![0x0660, 0x0600, 0x0600]);
    }

    #[test]
    fn a_written_table_reads_back_row_by_row() {
        let doc = open("../../samples/written-table.doc").expect("open");
        let tables = doc.tables();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].column_count(), 3);
        assert_eq!(
            tables[0].text_rows(),
            vec![
                vec!["H1".to_string(), "H2".to_string(), "H3".to_string()],
                vec!["a".to_string(), "b".to_string(), "c".to_string()],
            ]
        );
        // The table sits between two ordinary paragraphs, which must not leak
        // into it and must not be swallowed by it.
        assert!(doc.tables()[0].rows.iter().all(|r| r.height.is_none()));
    }

    #[test]
    fn a_row_height_carries_its_rule_in_the_sign() {
        // Word writes 40 points "exactly" as `-800` and 25 points "at least"
        // as `500`, both through `sprmTDyaRowHeight`; real Word reads the
        // sample back as height=40 rule=2 (exactly) and height=25 rule=1.
        let doc = open("../../samples/written-table-height.doc").expect("open");
        let table = &doc.tables()[0];
        assert_eq!(table.rows.len(), 3);
        assert_eq!(table.rows[0].height, None, "auto");
        assert_eq!(table.rows[1].height, Some(-800), "exactly 40 points");
        assert_eq!(table.rows[2].height, Some(500), "at least 25 points");
    }

    #[test]
    fn reads_merges_from_the_sample() {
        // `samples/ms/table-merge.doc` merges A1:B1 across and A2:A3 down. A
        // horizontal merge removes a cell from that row's `TDefTable` (two
        // cells, three centres), a vertical one keeps the cell and sets
        // `fVertMerge`/`fVertRestart` in its `TCGRF`.
        let doc = open("../../samples/ms/table-merge.doc").expect("open");
        let ends: Vec<_> = doc.para_runs.iter().filter(|r| r.props.ttp == Some(true)).collect();
        assert_eq!(ends.len(), 3);
        assert_eq!(ends[0].props.cell_merge.len(), 2, "A1:B1 merged across");
        // The boundary between the two merged cells is gone, and the first
        // cell now spans both widths.
        assert_eq!(ends[0].props.col_widths, vec![0, 5537, 8306]);
        assert_eq!(ends[1].props.cell_merge.len(), 3);
        assert_eq!(ends[1].props.cell_merge[0] & 0x60, 0x60, "top of A2:A3");
        assert_eq!(ends[2].props.cell_merge[0] & 0x60, 0x20, "the cell under it");
    }

    #[test]
    fn reads_a_nested_table_from_the_sample() {
        // `samples/ms/table-nested.doc` is a Word-written 2x2 table whose cell
        // (2,1) holds another 2x2 table. Word writes no container for it: the
        // inner rows are ordinary paragraphs with `sprmPItap` = 2 plus
        // `sprmPFInnerTableCell`/`sprmPFInnerTtp`, and their cells end with a
        // plain paragraph mark instead of the cell mark.
        let doc = open("../../samples/ms/table-nested.doc").expect("open");
        let tables = doc.tables();
        assert_eq!(tables.len(), 1, "the inner table is not a second top-level one");
        let outer = &tables[0];
        assert_eq!(outer.rows.len(), 2);
        assert_eq!(outer.text_rows()[0], vec!["outer-11".to_string(), "outer-12".to_string()]);
        assert_eq!(outer.rows[1].cells[1].text(), "outer-22");
        let inner = &outer.rows[1].cells[0].tables;
        assert_eq!(inner.len(), 1);
        assert_eq!(inner[0].rows.len(), 2);
        assert_eq!(
            inner[0].text_rows(),
            vec![
                vec!["in-11".to_string(), "in-12".to_string()],
                vec!["in-21".to_string(), "in-22".to_string()],
            ]
        );
        // The cell around it keeps no text of its own.
        assert_eq!(outer.rows[1].cells[0].paragraphs.len(), 1);
        assert_eq!(outer.rows[1].cells[0].text(), "");
    }

    #[test]
    fn reads_a_page_border_from_the_sample() {
        // `samples/ms/page-border.doc`: a red 1.5-point box, 24 points from the
        // page edge, written as `sprmSPgbBrc*` 0xD234..0xD237.
        let doc = open("../../samples/ms/page-border.doc").expect("open");
        let page = doc.page.expect("page setup");
        let border = page.border.expect("page border");
        for edge in [border.top, border.left, border.bottom, border.right] {
            let edge = edge.expect("edge");
            assert_eq!(edge.kind, 1);
            assert_eq!(edge.width, 12);
            assert_eq!(edge.space, 24);
            assert_eq!(edge.colour, Some((0xFF, 0, 0)));
        }
    }

    #[test]
    fn reads_the_page_flow_switches_from_the_sample() {
        // `samples/ms/pageflow.doc`: paragraph 2 keeps with the next one,
        // paragraph 3 keeps its lines together, paragraph 4 breaks the page.
        let doc = open("../../samples/ms/pageflow.doc").expect("open");
        let flows: Vec<_> = doc
            .para_runs
            .iter()
            .map(|run| {
                (run.props.keep_with_next, run.props.keep_together, run.props.page_break_before)
            })
            .collect();
        // Word keeps an extra empty paragraph after the five we filled in.
        assert!(flows.len() >= 5, "{flows:?}");
        assert_eq!(flows[0], (false, false, false));
        assert_eq!(flows[1], (true, false, false));
        assert_eq!(flows[2], (false, true, false));
        assert_eq!(flows[3], (false, false, true));
    }

    #[test]
    fn reads_unequal_columns_from_the_sample() {
        // `samples/ms/cols-unequal.doc`: three columns of 110, 90 and 130
        // points with 18-point gaps, written as `sprmSDxaColWidth` per column
        // after `sprmSFEvenlySpaced` false.
        let doc = open("../../samples/ms/cols-unequal.doc").expect("open");
        let columns = doc.page.expect("page").columns.expect("columns");
        assert_eq!(columns.count, 3);
        assert_eq!(columns.spacing, 360);
        let widths = columns.widths.expect("widths");
        assert_eq!(&widths[..3], &[2200, 1800, 2600]);
    }

    #[test]
    fn reads_the_section_start_from_the_samples() {
        // `sprmSBkc` is one byte; Word leaves it out for the default, a new
        // page.
        let odd = open("../../samples/ms/sec-oddpage.doc").expect("open");
        assert_eq!(odd.sections.len(), 2);
        assert_eq!(odd.sections[1].start, SectionStart::OddPage);
        let even = open("../../samples/ms/sec-evenpage.doc").expect("open");
        assert_eq!(even.sections[1].start, SectionStart::EvenPage);
        let continuous = open("../../samples/ms/sec-continuous.doc").expect("open");
        assert_eq!(continuous.sections[1].start, SectionStart::Continuous);
        let next = open("../../samples/ms/sec-nextpage.doc").expect("open");
        assert_eq!(next.sections[1].start, SectionStart::NewPage);
    }

    #[test]
    fn reads_columns_from_the_sample() {
        // `sprmSCcolumns` 0x500B stores the count one less than it is,
        // `sprmSDxaColumns` 0x900C the gap and `sprmSLBetween` 0x3019 the
        // vertical rule.
        let doc = open("../../samples/ms/columns.doc").expect("open");
        let columns = doc.sections[0].columns.expect("two columns");
        assert_eq!(columns.count, 2);
        assert_eq!(columns.spacing, 360);
        assert!(columns.line_between);
    }

    #[test]
    fn reads_line_spacing_from_the_sample() {
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms");
        let path = format!("{dir}/linespacing.doc");
        if !std::path::Path::new(&path).exists() {
            return;
        }
        let d = open(&path).expect("parse the line spacing sample");
        // The FKP carries one run past the last paragraph mark, which holds
        // no properties of its own.
        let found: Vec<Option<fmt::LineSpacing>> = d
            .para_runs
            .iter()
            .take(4)
            .map(|run| run.props.line_spacing)
            .collect();
        // Word's four rules, cross-checked with `tools/check_linespacing.ps1`
        // (single, one and a half, double, exactly 18 pt = 360 twips).
        assert_eq!(
            found,
            vec![
                Some(fmt::LineSpacing::single()),
                Some(fmt::LineSpacing::one_and_a_half()),
                Some(fmt::LineSpacing::double()),
                Some(fmt::LineSpacing::Exactly(360)),
            ]
        );
    }

    #[test]
    fn reads_the_metadata_word_writes() {
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms");
        let path = format!("{dir}/header.doc");
        if !std::path::Path::new(&path).exists() {
            return;
        }
        let d = open(&path).expect("parse sample with metadata");
        let summary = d.summary.expect("Word writes a summary stream");
        // Word stores these as `VT_LPSTR` under codepage 936, padded with more
        // NULs than the count implies: the reader must trim them all.
        assert_eq!(summary.author, "jd yuan");
        assert_eq!(summary.template, "Normal");
        assert_eq!(summary.revision, "1");
        assert_eq!(summary.application, "Microsoft Office Word");
        assert_eq!(summary.title, "");
        assert_eq!(summary.pages, 1);
        assert!(summary.created != 0 && summary.saved != 0);
        let doc_summary = d.doc_summary.expect("Word writes the second stream too");
        assert_eq!(doc_summary.paragraphs, 1);
        // WPS writes the same property set with UTF-16 strings and codepage
        // 1200; both must decode.
        let wps = open(concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/hello.doc"))
            .expect("parse WPS sample");
        let wps_summary = wps.summary.expect("WPS writes a summary stream");
        assert_eq!(wps_summary.author, "袁建东");
        assert_eq!(wps_summary.application, "WPS 文字");
        assert_eq!(wps_summary.template, "Normal.dotm");
    }

    #[test]
    fn reads_the_primary_header_and_footer_from_the_sample() {
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms");
        let header = format!("{dir}/hdd-hdr-primary.doc");
        if !std::path::Path::new(&header).exists() {
            return;
        }
        let d = open(&header).expect("parse header sample");
        assert_eq!(d.hdd_slots.len(), 14, "six separators, six slots, closing");
        assert_eq!(d.header_footer(0).unwrap(), ("MARK-hdr-primary".into(), String::new()));
        let footer = open(format!("{dir}/hdd-ftr-primary.doc")).expect("footer sample");
        assert_eq!(footer.header_footer(0).unwrap(), (String::new(), "MARK-ftr-primary".into()));
        // A document without a header story has no slots at all.
        let plain = open(concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/written.doc"))
            .expect("plain sample");
        assert!(plain.hdd_slots.is_empty());
        assert!(plain.header_footer(0).is_none());
    }

    #[test]
    fn reads_a_word_hyperlink_field_from_the_sample() {
        let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/hyperlink.doc");
        if !std::path::Path::new(path).exists() {
            return;
        }
        let d = open(path).expect("parse the hyperlink sample");
        assert_eq!(
            d.hyperlinks(),
            vec![("https://example.com/guide".to_string(), "the site".to_string())]
        );
    }

    #[test]
    fn reads_hyperlinks_as_fields() {
        let body = vec![
            Paragraph::text("Intro line."),
            Paragraph::text(format!(
                "Go to {} now.",
                crate::write::hyperlink("https://example.com/page", "the site")
            )),
        ];
        let bytes = crate::write::write_document(&body);
        let d = parse(&bytes).unwrap();
        assert_eq!(d.hyperlinks(), vec![("https://example.com/page".to_string(), "the site".to_string())]);
    }

    #[test]
    fn reads_custom_endnote_marks_from_the_sample() {
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms");
        let path = format!("{dir}/endnote-custom.doc");
        if !std::path::Path::new(&path).exists() {
            return;
        }
        let d = open(&path).expect("parse the custom-mark endnote sample");
        assert_eq!(d.endnote_auto, vec![false, true]);
        assert_eq!(d.endnote_marks(), vec![Some('*'), None]);
        let story = d.story(Story::Endnote);
        assert!(story.starts_with("* star endnote"), "story was {story:?}");
    }

    #[test]
    fn reads_custom_footnote_marks_from_the_sample() {
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms");
        let path = format!("{dir}/footnote-custom.doc");
        if !std::path::Path::new(&path).exists() {
            return;
        }
        let d = open(&path).expect("parse the custom-mark sample");
        // Two notes: a starred one (custom) and an auto-numbered one.
        assert_eq!(d.footnote_auto, vec![false, true]);
        assert_eq!(d.footnote_marks(), vec![Some('*'), None]);
        let story = d.story(Story::Footnote);
        assert!(story.starts_with("* star note"), "story was {story:?}");
    }

    #[test]
    fn reads_character_formatting_from_fkp_pages() {
        let Some(d) = formatted() else { return };
        let paras = d.paragraphs_rich();
        assert_eq!(paras.len(), 5, "one entry per paragraph");

        // 1: bold, 18 pt, red
        let p0 = &paras[0];
        assert_eq!(p0.text, "Bold red heading");
        let r0 = &p0.runs[0];
        assert_eq!(r0.props.bold, Some(true));
        assert_eq!(r0.props.size_half_points, Some(36));
        assert_eq!(r0.props.color, Some(0xFF)); // sprmCCv: 0x000000FF

        // 2: italic+underline, with a bold word in the middle
        let p1 = &paras[1];
        assert_eq!(p1.runs.len(), 3);
        assert_eq!(p1.runs[0].props.italic, Some(true));
        assert_eq!(p1.runs[0].props.underline, Some(1));
        assert_eq!(p1.runs[0].props.bold, None);
        let mid: String = p1.text.chars().skip(p1.runs[1].start).take(p1.runs[1].end - p1.runs[1].start).collect();
        assert_eq!(mid, "mixed ");
        assert_eq!(p1.runs[1].props.bold, Some(true));

        // 3..5: no character properties at all
        for p in &paras[2..] {
            assert!(p.runs.iter().all(|r| r.props == fmt::CharProps::default()));
        }
    }

    #[test]
    fn formatting_runs_cover_the_text() {
        let Some(d) = formatted() else { return };
        for p in d.paragraphs_rich() {
            let mut at = 0usize;
            for r in &p.runs {
                assert_eq!(r.start, at, "runs are contiguous in {:?}", p.text);
                assert!(r.end > r.start);
                at = r.end;
            }
            assert_eq!(at, p.text.chars().count());
        }
    }

    #[test]
    fn reads_hello_doc() {
        let Some(doc) = sample() else { return };
        assert_eq!(doc.fib.w_ident, W_IDENT);
        assert_eq!(doc.fib.n_fib, 0x00C1);
        assert!(doc.text.contains("HELLO-DOC-001"));
        assert!(doc.text.contains("中文测试"));
        assert!(doc.text.contains("END-MARKER-42"));
        assert!(doc.text.chars().count() >= doc.fib.ccp_text as usize);
    }
}

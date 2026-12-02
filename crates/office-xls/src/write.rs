//! Write a minimal BIFF8 workbook.
//!
//! The point is not to be a spreadsheet engine but to close the loop: the bytes
//! come out of the same model the reader uses, and the tests prove the reader
//! reads them back. Anything the reader cannot re-read is a hole in the model,
//! which is exactly what this file exists to expose.
//!
//! ```text
//! BOF(0x0809, dt=0x0005 globals)
//!   CODEPAGE 0x0042 (0x04B0 = UTF-16)
//!   DATEMODE 0x0022 (0 = 1900 epoch)
//!   SST 0x00FC          (only when there is text)
//!   BOUNDSHEET 0x0085   -> sheet substream offset + name
//!   EOF 0x000A
//! BOF(0x0809, dt=0x0010 worksheet)   <- the offset recorded above
//!   LABELSST 0x00FD / NUMBER 0x0203 / RK 0x027E / BOOLERR 0x0205
//!   FORMULA 0x0006   (rgce compiled from the formula text)
//!   EOF 0x000A
//! ```

use crate::{
    AutoFilter, CachedValue, ErrorStyle, Font, COLINFO_COLLAPSED, COLINFO_LEVEL_SHIFT,
    ROW_COLLAPSED, WINDOW2_GRIDLINES, WINDOW2_HEADINGS, WINDOW2_OUTLINE, WINDOW2_ZOOM_AT,
    REC_AUTOFILTERINFO, REC_BOF,
    REC_BOOLERR, REC_BOUNDSHEET, REC_EXTERNSHEET, REC_NAME, REC_SUPBOOK,
    PrintArea, PrintSetup, PrintTitles, REC_BOTTOMMARGIN, REC_DV, REC_DVAL, REC_EOF, REC_FOOTER, REC_HEADER, REC_LEFTMARGIN,
    REC_RIGHTMARGIN, REC_SETUP, REC_TOPMARGIN, ValidationKind, ValidationOperator,
    REC_FORMULA, REC_LABELSST, REC_NUMBER, REC_RK, REC_SST,
};

// Re-exported so callers of `XfSpec` can name the types it takes without
// reaching into the crate root.
pub use crate::{
    Align, Border, BorderStyle, BoxBorder, Cell, CellValue, ConditionOperator, Dxf, Fill, Pattern,
    RuleKind, VAlign,
};
pub use crate::chart::{ChartKind, LegendPos};

/// The corners of a range, in the order `ptgArea3d` stores them.
trait Area {
    fn corners(self) -> (u16, u16, u16, u16);
}

impl Area for PrintArea {
    fn corners(self) -> (u16, u16, u16, u16) {
        (self.first.0, self.last.0, self.first.1, self.last.1)
    }
}

impl Area for PrintTitles {
    fn corners(self) -> (u16, u16, u16, u16) {
        // The dimension that is not repeated covers everything, which is how
        // Excel tells "row 1 repeated" from "column A repeated".
        let (row_first, row_last) = self.rows.unwrap_or((0, u16::MAX));
        let (col_first, col_last) = self.cols.unwrap_or((0, 0x00FF));
        (row_first, row_last, col_first, col_last)
    }
}

impl Area for AutoFilter {
    fn corners(self) -> (u16, u16, u16, u16) {
        (self.first.0, self.last.0, self.first.1, self.last.1)
    }
}

/// One workbook-level defined name (`docs/xls.md` §35).
///
/// Excel keeps three very different things in one `NAME` record: a range
/// (`Data!$A$1:$B$3`), a constant (`0.07`) and a formula (`SUM(Data!A1:A3)`).
/// [`formula`](Self::formula) is the text of any of them, written without the
/// leading `=`, exactly as Excel's name box shows it.
#[derive(Clone, Copy, Debug)]
pub struct DefinedNameSpec<'a> {
    pub name: &'a str,
    pub formula: &'a str,
    pub hidden: bool,
}

impl<'a> DefinedNameSpec<'a> {
    pub fn new(name: &'a str, formula: &'a str) -> Self {
        DefinedNameSpec { name, formula, hidden: false }
    }

    /// Keep the name out of Excel's name box (`grbit.fHidden`).
    pub fn hidden(mut self) -> Self {
        self.hidden = true;
        self
    }
}

/// Write one `NAME` record: a plain name (`MyRange`), its token stream, and the
/// sheet it belongs to.
///
/// The name is a `ShortXLUnicodeString` — a width flag byte and then the
/// characters, with no second count — which is the trap that made the reader
/// lose its first character (`docs/xls.md` §35).
fn write_defined_name(out: &mut Vec<u8>, name: &str, rgce: &[u8], hidden: bool, itab: u16) {
    let wide = !name.is_ascii();
    let mut p = Vec::new();
    p.extend_from_slice(&(if hidden { 0x0001u16 } else { 0x0000 }).to_le_bytes());
    p.push(0); // chKey
    p.push(name.chars().count().min(255) as u8); // cch
    p.extend_from_slice(&(rgce.len().min(0xFFFF) as u16).to_le_bytes()); // cce
    p.extend_from_slice(&0u16.to_le_bytes()); // ixals
    p.extend_from_slice(&itab.to_le_bytes());
    p.extend_from_slice(&[0, 0, 0, 0]); // cchCustMenu/Description/Helptopic/Statustext
    p.push(u8::from(wide)); // the name's width flag
    if wide {
        for ch in name.chars() {
            p.extend_from_slice(&(ch as u16).to_le_bytes());
        }
    } else {
        p.extend_from_slice(name.as_bytes());
    }
    p.extend_from_slice(&rgce[..rgce.len().min(0xFFFF)]);
    rec(out, REC_NAME, &p);
}

/// Write one built-in name record: a one-character name (the built-in id) and a
/// single `ptgArea3d` naming the range.
fn write_builtin_name(
    out: &mut Vec<u8>,
    sheet_index: usize,
    builtin: u8,
    hidden: bool,
    area: impl Area,
) {
    let (row_first, row_last, col_first, col_last) = area.corners();
    let mut p = Vec::new();
    // fBuiltin, plus fHidden for names Excel keeps out of the name box.
    p.extend_from_slice(&(if hidden { 0x0021u16 } else { 0x0020u16 }).to_le_bytes());
    p.push(0); // chKey
    p.push(1); // cch: the name is one character
    p.extend_from_slice(&11u16.to_le_bytes()); // cce: one `ptgArea3d`
    p.extend_from_slice(&0u16.to_le_bytes()); // ixals
    p.extend_from_slice(&((sheet_index + 1) as u16).to_le_bytes()); // itab, 1-based
    p.extend_from_slice(&[0, 0, 0, 0]); // cchCustMenu/Description/Helptopic/Statustext
    p.push(0x00); // the name: not wide
    p.push(builtin); // 0x06 Print_Area, 0x0D _FilterDatabase
    p.push(0x3B); // ptgArea3d
    p.extend_from_slice(&(sheet_index as u16).to_le_bytes()); // ixti: that sheet
    p.extend_from_slice(&row_first.to_le_bytes());
    p.extend_from_slice(&row_last.to_le_bytes());
    p.extend_from_slice(&col_first.to_le_bytes());
    p.extend_from_slice(&col_last.to_le_bytes());
    rec(out, REC_NAME, &p);
}

/// `FONT` — Excel refuses a workbook whose XF table points at a missing font.
const REC_FONT: u16 = 0x0031;
/// `PALETTE` — only written when a font asks for a colour the default table
/// cannot name (`docs/xls.md` §18).
const REC_PALETTE: u16 = 0x0092;
/// `XF` — a cell's `xf` indexes this table, so it cannot be left out either.
const REC_XF: u16 = 0x00E0;
/// `SHEETLAYOUT` — carries the tab colour (`docs/xls.md` §37).
const REC_SHEETLAYOUT: u16 = 0x0862;
/// `STYLE` — names the built-in "Normal" style that owns XF 0.
/// `DIMENSIONS` — the used range; Excel shows `#REF!` worksheets without it.
const REC_DIMENSIONS: u16 = 0x0200;
/// `WINDOW1` / `WINDOW2` — window state; Excel is tolerant but writes them.
const REC_WINDOW2: u16 = 0x023E;
/// `DEFCOLWIDTH` / `COLINFO` — the default and per-column widths.
const REC_DEFCOLWIDTH: u16 = 0x0055;
/// Chart substream only: the literal-data header and its three blocks
/// (`docs/xls.md` §33.14). They reuse `DIMENSIONS`/`NUMBER`/`LABEL` ids, which
/// is why they live under their own names here.
const CHART_REC_CACHED_VALUE: u16 = 0x0203;
const CHART_REC_CACHED_LABEL: u16 = 0x0204;
const CHART_REC_DATA_SOURCE: u16 = 0x1065;
const REC_COLINFO: u16 = 0x007D;
/// `ROW` — one record per row that has a non-default height.
const REC_ROW: u16 = 0x0208;
/// `PROTECT` — 1 when the sheet's cells are protected.
const REC_PROTECT: u16 = 0x0012;
/// `PASSWORD` — the hash of the sheet's protection password.
const REC_PASSWORD: u16 = 0x0013;
/// `XF.flags` bit 0: the cell is locked (the default).
///
/// Measured by byte-patching one XF in a protected workbook (`samples/flag-*.xls`):
/// `0xFFF1` is locked and `0xFFF0` is not. Bit 2 also makes Excel report a cell
/// as locked, but a cell XF that sets it loses its `ifmt`/`ifnt` — Excel reads
/// it as a style definition — so this writer keeps bit 2 clear and only ever
/// toggles bit 0 (`docs/xls.md` §27.2).
const XF_LOCKED: u16 = 0x0001;
/// `PANE` — the frozen/split panes of a sheet.
const REC_PANE: u16 = 0x0041;
/// `MERGEDCELLS` — the list of merged ranges.
const REC_MERGEDCELLS: u16 = 0x00E5;

/// `WINDOW2.grbit` as Excel writes it for a plain sheet, and the two extra
/// bits it sets when panes are frozen (`docs/xls.md` §15.4).
const WINDOW2_FLAGS: u16 = 0x06B6;
const WINDOW2_FROZEN: u16 = 0x0108;
/// `Scl` — the zoom of the window, as a fraction.
const REC_SCL: u16 = 0x00A0;
/// `COLINFO.grbit`: the width was set by the user rather than by Excel.
const COLINFO_USER_SET: u16 = 0x0002;
/// `COLINFO.grbit`: the column is hidden.
const COLINFO_HIDDEN: u16 = 0x0001;
/// `ROW.grbit`: the row is hidden (`fDyZero`).
const ROW_HIDDEN: u16 = 0x0020;
/// `coldx` for the default width of 8.43 characters: `width * 256 + 184`.
const DEFAULT_COLDX: u16 = 2342;

/// `HLINK`: one hyperlink on a cell range (`docs/xls.md` §20.2).
const REC_HLINK: u16 = 0x01B8;
/// `HLinkToolTip`: the tooltip of the `HLINK` in front of it.
const REC_HLINK_TOOLTIP: u16 = 0x0800;
/// `CLSID_Hyperlink`, the first moniker in an `HLINK` payload.
const CLSID_HYPERLINK: [u8; 16] = [
    0xD0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B,
];
/// `CLSID_StdURLMoniker`, the second one.
const CLSID_URL_MONIKER: [u8; 16] = [
    0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B,
];
/// `MSODRAWINGGROUP`: the workbook-wide half of the drawing a comment box lives
/// in (`docs/xls.md` §32).
const REC_MSODRAWINGGROUP: u16 = 0x00EB;

/// How many `FONT` entries a chart's records may address; Excel's own chart
/// workbooks carry this many (`docs/xls.md` §33).
const CHART_FONT_SLOTS: usize = 24;
/// `MSODRAWING`: the sheet half of the same drawing.
const REC_MSODRAWING: u16 = 0x00EC;
/// `OBJ`: one drawing object's properties.
const REC_OBJ_WRITE: u16 = 0x005D;
/// `TXO`: the text of a comment.
const REC_TXO_WRITE: u16 = 0x01B6;
/// `CONTINUE`: the text itself, then its formatting runs.
const REC_CONTINUE: u16 = 0x003C;
/// `NOTE`: one cell comment, its author and the object that draws it.
const REC_NOTE: u16 = 0x001C;
/// `Dv`: one data validation rule (`docs/xls.md` section 22).
const REC_DV_WRITE: u16 = REC_DV;
/// `DVal`: the header of the `Dv` list, and the number of rules.
const REC_DVAL_WRITE: u16 = REC_DVAL;
/// The 26 bytes Excel writes after the address: a NUL, a GUID, and two
/// counters. Identical in every `HLINK` we have measured.
const HLINK_TAIL: [u8; 26] = [
    0x00, 0x00, 0x79, 0x58, 0x81, 0xF4, 0x3B, 0x1D, 0x7F, 0x48, 0xAF, 0x2C, 0x82, 0x5D, 0xC4, 0x85,
    0x27, 0x63, 0x00, 0x00, 0x00, 0x00, 0xA5, 0xAB, 0x00, 0x03,
];
/// `ROW.grbit` for a row whose height was set by the user.
const ROW_CUSTOM_HEIGHT: u16 = 0x0140;

/// `ROW.grbit`: set on every row Excel writes.
const ROW_EXISTS: u16 = 0x0100;


/// Index of the cell XF every written cell points at.
const CELL_XF: u16 = 15;
/// Custom `FORMAT` records start here (MS-XLS reserves 0..=163 for built-ins).
const FIRST_CUSTOM_IFMT: u16 = 164;
/// The faces every workbook starts with: the default one plus the
/// bold/italic/bold-italic variants Excel's built-in styles expect.
const BASE_FONTS: u16 = 4;
/// Records per caller-supplied face. Excel renumbers the font table from index
/// 4 on — it inserts a copy of the default face at 4 — so an index that is
/// correct by the specification shows the *previous* face in Excel. Writing
/// every custom face twice and pointing the `XF` at the second copy lands on
/// the same face under both readings (`docs/xls.md` §18).
const FONT_PAIR: u16 = 2;
/// `FONT.icv` for "let Excel pick the text colour".
const ICV_AUTOMATIC: u16 = 0x7FFF;
/// `PALETTE` entries replace the default table from this index on.
const FIRST_PALETTE_INDEX: u16 = 8;

/// Index of the first colour that is *ours*: right after the 56 defaults.
const FIRST_CUSTOM_INDEX: u16 = FIRST_PALETTE_INDEX;
const REC_FORMAT: u16 = 0x041E;

/// BIFF8 version word, the one Excel 97-2003 writes.
const VERSION: u16 = 0x0600;
/// `BOF.rupBuild`, as written by Excel 97.
const BUILD: u16 = 0x4F5A;
/// `BOF.rupYear`.
const BUILD_YEAR: u16 = 0x07CD;
/// `BOF.bfh` — the flag word Excel 97 writes (0x000180C1).
const BOF_FLAGS: u32 = 0x0001_80C1;
/// `BOF.verLowestBiff` — 6.6, i.e. "Excel 97 can read this".
const LOWEST_BIFF: u32 = 0x0000_0606;

fn rec(out: &mut Vec<u8>, id: u16, payload: &[u8]) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    out.extend_from_slice(payload);
}

fn bof(out: &mut Vec<u8>, dt: u16) {
    let mut p = Vec::new();
    p.extend_from_slice(&VERSION.to_le_bytes()); // vers
    p.extend_from_slice(&dt.to_le_bytes()); // dt: 0x0005 globals, 0x0010 sheet
    p.extend_from_slice(&BUILD.to_le_bytes()); // rupBuild
    p.extend_from_slice(&BUILD_YEAR.to_le_bytes()); // rupYear
    p.extend_from_slice(&BOF_FLAGS.to_le_bytes()); // bfh
    p.extend_from_slice(&LOWEST_BIFF.to_le_bytes()); // verLowestBiff
    rec(out, REC_BOF, &p);
}

fn push_utf16(out: &mut Vec<u8>, s: &str) {
    for ch in s.chars() {
        let mut buf = [0u16; 2];
        for unit in ch.encode_utf16(&mut buf) {
            out.extend_from_slice(&unit.to_le_bytes());
        }
    }
}

/// `XLUnicodeRichExtendedString` without the rich/extended tails, as used in `SST`.
fn sst_string_rich(out: &mut Vec<u8>, s: &str, runs: &[(u16, u16)]) {
    out.extend_from_slice(&(s.chars().count() as u16).to_le_bytes());
    // Always UTF-16: one code path, and CJK needs no code page. Bit 3 says the
    // formatting-run block follows the characters.
    out.push(if runs.is_empty() { 0x01 } else { 0x09 });
    if !runs.is_empty() {
        out.extend_from_slice(&(runs.len() as u16).to_le_bytes());
    }
    push_utf16(out, s);
    for (ich, ifnt) in runs {
        out.extend_from_slice(&ich.to_le_bytes());
        out.extend_from_slice(&ifnt.to_le_bytes());
    }
}

fn rk_number(out: &mut Vec<u8>, row: u16, col: u16, n: f64) {
    // Integer form when it fits, otherwise the top 32 bits of the f64.
    let rk = if n.fract() == 0.0 && n.abs() < 2.0_f64.powi(29) {
        ((n as i32) << 2) as u32 | 0x2
    } else {
        (n.to_bits() >> 32) as u32 & 0xFFFF_FFFC
    };
    let mut p = Vec::new();
    p.extend_from_slice(&row.to_le_bytes());
    p.extend_from_slice(&col.to_le_bytes());
    p.extend_from_slice(&0u16.to_le_bytes()); // xf
    p.extend_from_slice(&rk.to_le_bytes());
    rec(out, REC_RK, &p);
}

/// The `FONT` records every workbook starts with. They must all differ:
/// Excel de-duplicates identical `FONT` records and then every `ifnt` in the
/// `XF` table is off by one, which silently applies the wrong face
/// (`docs/xls.md` §18).
fn base_fonts() -> [Font; BASE_FONTS as usize] {
    let face = Font::default_face;
    [
        face(),
        Font { bold: true, ..face() },
        Font { italic: true, ..face() },
        Font { bold: true, italic: true, ..face() },
    ]
}

/// One `FONT` record for a caller-supplied face (`docs/xls.md` §18).
fn write_custom_font(out: &mut Vec<u8>, font: &Font, icv: u16) {
    let mut p = Vec::new();
    p.extend_from_slice(&((font.size * 20.0).round() as u16).to_le_bytes());
    let mut grbit = 0u16;
    if font.bold {
        grbit |= 0x0001;
    }
    if font.italic {
        grbit |= 0x0002;
    }
    if font.underline {
        grbit |= 0x0004;
    }
    if font.strikeout {
        grbit |= 0x0008;
    }
    p.extend_from_slice(&grbit.to_le_bytes());
    p.extend_from_slice(&icv.to_le_bytes()); // icv: palette index or automatic
    p.extend_from_slice(&(if font.bold { 700u16 } else { 400 }).to_le_bytes()); // bls
    p.extend_from_slice(&0u16.to_le_bytes()); // sss: no super/subscript
    p.push(0); // uls: the underline style, unused (grbit bit 2 is enough)
    p.push(0); // bFamily
    p.push(0); // bCharSet
    p.push(0); // reserved
    let name = if font.name.is_empty() { "Arial" } else { font.name.as_str() };
    p.push(name.chars().count() as u8);
    p.push(1); // fHighByte
    for ch in name.encode_utf16() {
        p.extend_from_slice(&ch.to_le_bytes());
    }
    rec(out, REC_FONT, &p);
}

/// `PALETTE`: only the colours the default table cannot name, from index 8 on.
///
/// Excel pins its own colour table and never installs this record — a cell
/// painted through slot 8 comes back black whatever we declare, and
/// `Workbook.Colors` still reports Excel's defaults after we patch the record
/// (`tools/check_rich.ps1`, `tools/tmp_col.ps1`). Keeping the record short is
/// therefore not a workaround for that; it just keeps the workbook honest.
/// Never pad it with the defaults: that used to shift the builtin slots, so a
/// font asking for `#003366` (builtin 56) painted `#3366FF`.
fn write_palette(out: &mut Vec<u8>, colours: &[(u8, u8, u8)]) {
    let mut p = Vec::new();
    let full = colours;
    p.extend_from_slice(&(full.len() as u16).to_le_bytes());
    for &(r, g, b) in full {
        p.push(r); // red first: the bytes of the little-endian u32 `0x00BBGGRR`
        p.push(g);
        p.push(b);
        p.push(0);
    }
    rec(out, REC_PALETTE, &p);
}

/// Tail of a cell `XF` (everything after `ifnt`/`ifmt`), copied byte for byte
/// from what Excel writes: `flags 0xFFF5` says every attribute group applies,
/// then `f5 ff 10 00 00 f4 ...` and the trailing `c0 20`.
///
/// A hand-made tail (`flags 0x0001` + zeros) makes Excel refuse the workbook
/// with "Office 检测到文件数据有一个问题".
const CELL_TAIL: [u8; 16] = [
    // flags 0xFFF1: every attribute group applies except fStyle (bit 2) — a cell
    // XF that claims fStyle is treated as a style definition and its `ifmt` is
    // ignored, which is why formatted cells came out as General.
    0xf1, 0xff, 0x10, 0x00, 0x00, 0xf4, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xc0,
    0x20,
];

/// Same, for the style `XF` 0 (Excel writes zeros where the cell XF has `f4`).
const STYLE_TAIL: [u8; 16] = [
    0xf5, 0xff, 0x10, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xc0,
    0x20,
];

/// The 16 `XF` records Excel's built-in "Normal" style occupies: XF 0 is the
/// style XF, XFs 1..=14 are spare cell XFs, XF 15 is the default cell XF.
fn write_xfs(
    out: &mut Vec<u8>,
    formats: &[&str],
    combos: &[XfSpec],
    pairs: &[(u16, u16)],
    palette: &[(u8, u8, u8)],
) {
    // `FORMAT` first: Excel resolves each XF's `ifmt` while reading, so an XF that
    // names a `FORMAT` appearing later falls back to General (the values then show
    // up unformatted even though the file is structurally fine).
    for (i, code) in formats.iter().enumerate() {
        let ifmt = FIRST_CUSTOM_IFMT + i as u16;
        let mut p = Vec::new();
        p.extend_from_slice(&ifmt.to_le_bytes());
        p.extend_from_slice(&(code.chars().count() as u16).to_le_bytes());
        p.push(1); // fHighByte: UTF-16
        for ch in code.encode_utf16() {
            p.extend_from_slice(&ch.to_le_bytes());
        }
        rec(out, REC_FORMAT, &p);
    }
    for i in 0..16u16 {
        let mut p = Vec::new();
        p.extend_from_slice(&0u16.to_le_bytes()); // ifnt: our single font
        p.extend_from_slice(&0u16.to_le_bytes()); // ifmt: General
        p.extend_from_slice(if i == 0 { &STYLE_TAIL } else { &CELL_TAIL });
        rec(out, REC_XF, &p);
    }
    // One extra XF per (number format, font) pair: `CELL_XF + 1 + i`.
    for (spec, &(ifmt, ifnt)) in combos.iter().zip(pairs) {
        let mut p = Vec::new();
        p.extend_from_slice(&ifnt.to_le_bytes());
        p.extend_from_slice(&ifmt.to_le_bytes());
        p.extend_from_slice(&xf_tail(spec, palette));
        rec(out, REC_XF, &p);
    }
}

/// Build a one-sheet BIFF8 workbook and wrap it in a CFB container.
///
/// Cells are written in the order given; `xf` is always 0, so no number format
/// is applied (a written date stays a bare serial number).
pub fn write_minimal(sheet_name: &str, cells: &[Cell]) -> Vec<u8> {
    write_impl(sheet_name, cells, &[], &Layout::default())
}

/// Like [`write_minimal`] but with per-cell number formats: a cell whose `xf` is
/// `i` gets `formats[i]` (Excel shows the cached value through that format).
pub fn write_with_formats(sheet_name: &str, cells: &[Cell], formats: &[&str]) -> Vec<u8> {
    write_impl(sheet_name, cells, formats, &Layout::default())
}

/// Sheet furniture that is not a cell: merged ranges, column widths, row
/// heights and frozen panes (`docs/xls.md` §15.4).
///
/// Rows and columns are zero-based like [`Cell::row`] / [`Cell::col`]; a merged
/// range is inclusive on both ends, so `(0, 0, 0, 2)` merges `A1:C1`.
#[derive(Clone, Debug, Default)]
pub struct Layout {
    /// Merged ranges as `(first_row, last_row, first_col, last_col)`.
    pub merged: Vec<(u16, u16, u16, u16)>,
    /// `(col, width)` in characters, i.e. what Excel's `ColumnWidth` shows.
    pub columns: Vec<(u16, f64)>,
    /// `(row, height)` in points, i.e. what Excel's `RowHeight` shows.
    pub rows: Vec<(u16, f64)>,
    /// `(rows, cols)` to freeze at the top-left corner.
    pub frozen: Option<(u16, u16)>,
    /// Columns to hide.
    pub hidden_columns: Vec<u16>,
    /// Rows to hide.
    pub hidden_rows: Vec<u16>,
    /// `(row, level, collapsed)` outline entries, level 1..=7.
    pub outlined_rows: Vec<(u16, u8, bool)>,
    /// `(col, level, collapsed)` outline entries, level 1..=7.
    pub outlined_columns: Vec<(u16, u8, bool)>,
    /// Show gridlines; Excel's default is on.
    pub gridlines: Option<bool>,
    /// Show row and column headings; Excel's default is on.
    pub headings: Option<bool>,
    /// Show the outline symbols in the margin; Excel's default is on.
    pub outline_symbols: Option<bool>,
    /// Window zoom in percent; Excel's default is 100.
    pub zoom: Option<u16>,
}

impl Layout {
    /// Merge an inclusive rectangle, e.g. `.merge(0, 0, 0, 2)` for `A1:C1`.
    pub fn merge(mut self, first_row: u16, last_row: u16, first_col: u16, last_col: u16) -> Self {
        self.merged.push((first_row, last_row, first_col, last_col));
        self
    }

    /// Set a column's width in characters.
    pub fn column(mut self, col: u16, width: f64) -> Self {
        self.columns.push((col, width));
        self
    }

    /// Set a row's height in points.
    pub fn row(mut self, row: u16, height: f64) -> Self {
        self.rows.push((row, height));
        self
    }

    /// Show or hide the gridlines.
    pub fn gridlines(mut self, show: bool) -> Self {
        self.gridlines = Some(show);
        self
    }

    /// Show or hide the row and column headings.
    pub fn headings(mut self, show: bool) -> Self {
        self.headings = Some(show);
        self
    }

    /// Show or hide the outline symbols in the margin.
    pub fn outline_symbols(mut self, show: bool) -> Self {
        self.outline_symbols = Some(show);
        self
    }

    /// Set the window zoom in percent, e.g. `.zoom(125)`.
    pub fn zoom(mut self, percent: u16) -> Self {
        self.zoom = Some(percent);
        self
    }

    /// Freeze `rows` rows and `cols` columns at the top-left corner.
    pub fn freeze(mut self, rows: u16, cols: u16) -> Self {
        self.frozen = Some((rows, cols));
        self
    }

    /// Hide a column. Its width still matters, so a column that is both sized
    /// and hidden keeps the width it was given.
    pub fn hide_column(mut self, col: u16) -> Self {
        self.hidden_columns.push(col);
        self
    }

    /// Hide a row.
    pub fn hide_row(mut self, row: u16) -> Self {
        self.hidden_rows.push(row);
        self
    }

    /// Put an inclusive row range into an outline level (`1`..=`7`), which is
    /// what Excel's «分组» does (`docs/xls.md` §30).
    pub fn group_rows(mut self, first: u16, last: u16, level: u8) -> Self {
        for row in first..=last {
            self.outlined_rows.push((row, level.clamp(1, 7), false));
        }
        self
    }

    /// Put an inclusive column range into an outline level (`1`..=`7`).
    pub fn group_columns(mut self, first: u16, last: u16, level: u8) -> Self {
        for col in first..=last {
            self.outlined_columns.push((col, level.clamp(1, 7), false));
        }
        self
    }

    /// Mark a row as the collapsed summary row of the outline above it: Excel
    /// keeps the summary row itself outside the group (level 0).
    pub fn collapse_row(mut self, row: u16) -> Self {
        self.outlined_rows.push((row, 0, true));
        self
    }

    /// Collapse a grouped row range: hide the rows and flag the summary row
    /// just below the group, which is what Excel does when the user collapses.
    pub fn collapse_rows(mut self, first: u16, last: u16) -> Self {
        for row in first..=last {
            self.hidden_rows.push(row);
        }
        self.outlined_rows.push((last.saturating_add(1), 0, true));
        self
    }

    /// Collapse a grouped column range: hide the columns and flag the summary
    /// column just to the right of the group.
    pub fn collapse_columns(mut self, first: u16, last: u16) -> Self {
        for col in first..=last {
            self.hidden_columns.push(col);
        }
        self.outlined_columns.push((last.saturating_add(1), 0, true));
        self
    }

    /// Mark a column as the collapsed summary column.
    pub fn collapse_column(mut self, col: u16) -> Self {
        self.outlined_columns.push((col, 0, true));
        self
    }
}

/// Like [`write_with_formats`], plus merged ranges, column widths, row heights
/// and frozen panes.
pub fn write_with_layout(
    sheet_name: &str,
    cells: &[Cell],
    formats: &[&str],
    layout: &Layout,
) -> Vec<u8> {
    write_impl(sheet_name, cells, formats, layout)
}

/// Excel's password hash (`docs/xls.md` §27).
///
/// The sheet's `PASSWORD` record stores this, and Excel only asks for the
/// password when the hash matches what the user typed.
pub fn excel_password_hash(password: &str) -> u16 {
    if password.is_empty() {
        return 0;
    }
    // The rotate is over 15 bits, not 16: bit 14 wraps into bit 0.
    let rotate = |hash: u16| ((hash >> 14) & 1) | ((hash << 1) & 0x7FFF);
    let mut hash = 0u16;
    for ch in password.chars().rev() {
        hash = rotate(hash) ^ (ch as u16 & 0x00FF);
    }
    hash = rotate(hash) ^ (password.chars().count() as u16);
    hash ^ 0xCE4B
}

/// `coldx` from a width in characters.
///
/// Excel's own files store `width * 256 + 164`, but that padding is a function of
/// the workbook's default font: our `FONT` record is Arial 10, and Excel then
/// reads back `coldx / 256 - 0.71875`, so the constant is 184. Measured
/// (`docs/xls.md` §15.4): 10 → 10.00, 20 → 20.00, 50 → 50.00; Excel quantises
/// widths to whole pixels, so an odd width can read back a few hundredths off.
fn coldx(width: f64) -> u16 {
    (width * 256.0 + 184.0).round().clamp(0.0, 65535.0) as u16
}

/// `miyRw` from a height in points: 20 twips per point.
fn miyrw(height: f64) -> u16 {
    (height * 20.0).round().clamp(0.0, 65535.0) as u16
}

fn write_impl(sheet_name: &str, cells: &[Cell], formats: &[&str], layout: &Layout) -> Vec<u8> {
    write_workbook(&[SheetData {
        name: sheet_name,
        cells,
        formats,
        xfs: &[],
        layout: layout.clone(),
        links: &[],
        validations: &[],
        print_area: None,
        print_titles: None,
        filter: None,
        protection: None,
        print: None,
        conditional: &[],
        comments: &[],
        charts: &[],
        pictures: &[],
        defined_names: &[],
        hidden: false,
        tab_colour: None,
    }])
}

/// One entry of a sheet's XF table: the number format, the font and the cell
/// appearance a cell's `xf` index selects (`docs/xls.md` §18, §19).
#[derive(Clone, Debug, PartialEq)]
pub struct XfSpec<'a> {
    /// `None` keeps the General format.
    pub format: Option<&'a str>,
    pub font: Font,
    /// The four edges and two diagonals.
    pub border: BoxBorder,
    pub align: Align,
    pub valign: VAlign,
    /// Wrap text inside the cell.
    pub wrap: bool,
    /// Indent level, 0..=15.
    pub indent: u8,
    /// Background pattern and colours.
    pub fill: Fill,
    /// `false` lets the cell be edited while the sheet is protected.
    pub locked: bool,
    /// The raw text-rotation byte (`trot`, `docs/xls.md` §19.1): 0 horizontal,
    /// 1..=90 counter-clockwise degrees, 91..=180 clockwise (180 - value), 255
    /// stacked vertically. Build it with [`XfSpec::rotation`] or
    /// [`XfSpec::stacked`].
    pub rotation: u8,
}

impl<'a> Default for XfSpec<'a> {
    /// A General-format entry with the default face, no borders and a locked
    /// cell — the state Excel starts from.
    fn default() -> Self {
        XfSpec {
            format: None,
            font: Font::default(),
            border: BoxBorder::default(),
            align: Align::default(),
            valign: VAlign::default(),
            wrap: false,
            indent: 0,
            fill: Fill::default(),
            locked: true,
            rotation: 0,
        }
    }
}

impl<'a> XfSpec<'a> {
    /// A General-format entry with the default face and no borders.
    pub fn plain() -> Self {
        XfSpec { format: None, font: Font::default_face(), ..XfSpec::default() }
    }

    /// Leave this cell editable while the sheet is protected.
    pub fn unlocked(mut self) -> Self {
        self.locked = false;
        self
    }

    /// An entry whose number format is `code`.
    pub fn format(code: &'a str) -> Self {
        XfSpec { format: Some(code), ..XfSpec::plain() }
    }

    /// Use `font` for this entry.
    pub fn font(mut self, font: Font) -> Self {
        self.font = font;
        self
    }

    /// Draw `border` around (or through) the cell.
    pub fn border(mut self, border: BoxBorder) -> Self {
        self.border = border;
        self
    }

    /// Align the text horizontally.
    pub fn align(mut self, align: Align) -> Self {
        self.align = align;
        self
    }

    /// Align the text vertically.
    pub fn valign(mut self, valign: VAlign) -> Self {
        self.valign = valign;
        self
    }

    /// Wrap long text instead of letting it spill into the next cell.
    pub fn wrap(mut self, wrap: bool) -> Self {
        self.wrap = wrap;
        self
    }

    /// Indent the text by `level` character widths (0..=15).
    pub fn indent(mut self, level: u8) -> Self {
        self.indent = level.min(15);
        self
    }

    /// Paint the background with `fill`.
    pub fn fill(mut self, fill: Fill) -> Self {
        self.fill = fill;
        self
    }

    /// Turn the text: `degrees` in -90..=90, counter-clockwise when positive.
    ///
    /// Excel stores the angle in one byte, `0` for horizontal, `1..=90` for the
    /// counter-clockwise half and `91..=180` for the clockwise one — so -45 is
    /// stored as 135 and -90 as 180 (`docs/xls.md` §19.4).
    pub fn rotation(mut self, degrees: i16) -> Self {
        self.rotation = match degrees.clamp(-90, 90) {
            d if d >= 0 => d as u8,
            d => (90 - d) as u8,
        };
        self
    }

    /// Stack the characters on top of each other instead of turning the text.
    pub fn stacked(mut self) -> Self {
        self.rotation = 255;
        self
    }
}

/// The 16 bytes of a cell `XF` that follow `ifnt`/`ifmt` (`docs/xls.md` §19):
/// alignment, borders and the palette indices that colour them.
fn xf_tail(xf: &XfSpec, palette: &[(u8, u8, u8)]) -> [u8; 16] {
    let icv = |colour: Option<(u8, u8, u8)>| -> u16 {
        match colour {
            // 0x40 is Excel's "automatic" for borders (`FONT.icv` uses 0x7FFF).
            None => 0x40,
            Some(rgb) => colour_index(rgb, palette),
        }
    };
    let mut tail = CELL_TAIL;
    if !xf.locked {
        let flags = u16::from_le_bytes([tail[0], tail[1]]) & !XF_LOCKED;
        tail[0..2].copy_from_slice(&flags.to_le_bytes());
    }
    tail[2] = xf.align.code() | (xf.wrap as u8) << 3 | xf.valign.code() << 4;
    tail[3] = xf.rotation;
    tail[4] = xf.indent & 0x0F;
    let dg = u16::from(xf.border.left.style.code())
        | u16::from(xf.border.right.style.code()) << 4
        | u16::from(xf.border.top.style.code()) << 8
        | u16::from(xf.border.bottom.style.code()) << 12;
    tail[6..8].copy_from_slice(&dg.to_le_bytes());
    let mut edges = (icv(xf.border.left.colour) & 0x7F) | (icv(xf.border.right.colour) & 0x7F) << 7;
    if xf.border.diagonal_down {
        edges |= 1 << 14;
    }
    if xf.border.diagonal_up {
        edges |= 1 << 15;
    }
    tail[8..10].copy_from_slice(&edges.to_le_bytes());
    let fill_icv = |colour: Option<(u8, u8, u8)>| -> u16 {
        match colour {
            // 0x40 / 0x41 are the two "automatic" values for fills.
            None => 0x40,
            Some(rgb) => colour_index(rgb, palette),
        }
    };
    tail[14..16].copy_from_slice(
        &((fill_icv(xf.fill.fore) & 0x7F) | (fill_icv(xf.fill.back) & 0x7F) << 7).to_le_bytes(),
    );
    let rest = u32::from(icv(xf.border.top.colour) & 0x7F)
        | u32::from(icv(xf.border.bottom.colour) & 0x7F) << 7
        | u32::from(icv(xf.border.diagonal.colour) & 0x7F) << 14
        | u32::from(xf.border.diagonal.style.code()) << 21
        | u32::from(xf.fill.pattern.code()) << 26;
    tail[10..14].copy_from_slice(&rest.to_le_bytes());
    tail
}

/// One worksheet of a workbook written by [`write_workbook`].
/// One hyperlink: an address, a place inside the workbook, a tooltip, or any
/// combination of the three, attached to a range of cells.
#[derive(Clone, Copy, Debug)]
pub struct Link<'a> {
    /// 0-based row and column of the first cell the link hangs on.
    pub row: u16,
    pub col: u16,
    /// The address, e.g. `https://example.com/` or `mailto:someone@example.com`.
    pub url: &'a str,
    /// The text shown in the cell. An empty string shows `url`.
    pub text: &'a str,
    /// A place inside this workbook, e.g. `Sheet2!A1`. Empty for a plain link.
    pub sub_address: &'a str,
    /// The tooltip Excel shows when the pointer rests on the cell.
    pub tip: &'a str,
    /// How many columns the link spans, `1` for a single cell.
    pub cols: u16,
    /// How many rows the link spans, `1` for a single cell.
    pub rows: u16,
}

impl<'a> Link<'a> {
    /// A single-cell link to `url`, showing `text` in the cell.
    pub fn new(row: u16, col: u16, url: &'a str, text: &'a str) -> Self {
        Link { row, col, url, text, sub_address: "", tip: "", cols: 1, rows: 1 }
    }

    /// Jump inside the workbook instead of leaving it.
    pub fn to_sheet(mut self, sub_address: &'a str) -> Self {
        self.sub_address = sub_address;
        self
    }

    /// Show `tip` when the pointer rests on the cell.
    pub fn with_tip(mut self, tip: &'a str) -> Self {
        self.tip = tip;
        self
    }

    /// Stretch the link over `cols` columns and `rows` rows.
    pub fn spanning(mut self, cols: u16, rows: u16) -> Self {
        self.cols = cols;
        self.rows = rows;
        self
    }
}

/// One bound of a validation rule.
#[derive(Clone, Copy, Debug)]
pub enum Rule<'a> {
    /// A fixed list of choices, written as a `ptgStr` with NUL separators.
    List(&'a [&'a str]),
    /// Any other formula: `"1"`, `"=D1:D3"`, `"$A$1>5"`.
    Formula(&'a str),
}

/// One data validation rule (`Dv`, MS-XLS 2.4.95, `docs/xls.md` section 22).
#[derive(Clone, Debug)]
pub struct ValidationSpec<'a> {
    /// The range the rule covers, 0-based.
    pub first: (u16, u16),
    pub last: (u16, u16),
    pub kind: ValidationKind,
    pub operator: ValidationOperator,
    pub error_style: ErrorStyle,
    pub allow_blank: bool,
    pub show_dropdown: bool,
    pub prompt_title: &'a str,
    pub prompt: &'a str,
    pub error_title: &'a str,
    pub error: &'a str,
    pub formula1: Option<Rule<'a>>,
    pub formula2: Option<Rule<'a>>,
}

impl<'a> ValidationSpec<'a> {
    /// A rule that only accepts one of `choices`, with the in-cell drop-down.
    pub fn list(first: (u16, u16), last: (u16, u16), choices: &'a [&'a str]) -> Self {
        ValidationSpec {
            first,
            last,
            kind: ValidationKind::List,
            show_dropdown: true,
            allow_blank: true,
            formula1: Some(Rule::List(choices)),
            ..ValidationSpec::any(first, last)
        }
    }

    /// A rule that only accepts one of the values in `range` (e.g. `"D1:D3"`).
    pub fn list_from_range(first: (u16, u16), last: (u16, u16), range: &'a str) -> Self {
        ValidationSpec {
            kind: ValidationKind::List,
            show_dropdown: true,
            allow_blank: true,
            formula1: Some(Rule::Formula(range)),
            ..ValidationSpec::any(first, last)
        }
    }

    /// A whole number between `min` and `max` inclusive.
    pub fn whole_between(
        first: (u16, u16),
        last: (u16, u16),
        min: &'a str,
        max: &'a str,
    ) -> Self {
        ValidationSpec {
            kind: ValidationKind::Whole,
            operator: ValidationOperator::Between,
            allow_blank: true,
            formula1: Some(Rule::Formula(min)),
            formula2: Some(Rule::Formula(max)),
            ..ValidationSpec::any(first, last)
        }
    }

    /// A rule that accepts anything (useful as the base of the helpers above).
    pub fn any(first: (u16, u16), last: (u16, u16)) -> Self {
        ValidationSpec {
            first,
            last,
            kind: ValidationKind::Any,
            operator: ValidationOperator::Between,
            error_style: ErrorStyle::Stop,
            allow_blank: true,
            show_dropdown: true,
            prompt_title: "",
            prompt: "",
            error_title: "",
            error: "",
            formula1: None,
            formula2: None,
        }
    }

    /// The input prompt Excel shows when the cell is selected.
    pub fn prompt(mut self, title: &'a str, message: &'a str) -> Self {
        self.prompt_title = title;
        self.prompt = message;
        self
    }

    /// The alert Excel shows when a value is rejected.
    pub fn error(mut self, title: &'a str, message: &'a str) -> Self {
        self.error_title = title;
        self.error = message;
        self
    }

    /// The alert icon.
    pub fn error_style(mut self, style: ErrorStyle) -> Self {
        self.error_style = style;
        self
    }
}

/// One conditional formatting rule over a range (`docs/xls.md` §29).
#[derive(Clone, Debug)]
pub struct ConditionalSpec<'a> {
    /// The range the rule covers, 0-based.
    pub first: (u16, u16),
    pub last: (u16, u16),
    pub kind: RuleKind,
    pub operator: ConditionOperator,
    /// The value, bound or formula the rule tests.
    pub formula1: &'a str,
    /// The second bound of a between rule.
    pub formula2: &'a str,
    /// What the rule paints when it matches.
    pub format: Dxf,
}

impl<'a> ConditionalSpec<'a> {
    /// A rule that compares the cell with `value`.
    pub fn compare(
        first: (u16, u16),
        last: (u16, u16),
        operator: ConditionOperator,
        value: &'a str,
        format: Dxf,
    ) -> Self {
        ConditionalSpec {
            first,
            last,
            kind: RuleKind::CellValue,
            operator,
            formula1: value,
            formula2: "",
            format,
        }
    }

    /// A rule that paints the cells holding a value between `from` and `to`.
    pub fn between(
        first: (u16, u16),
        last: (u16, u16),
        from: &'a str,
        to: &'a str,
        format: Dxf,
    ) -> Self {
        ConditionalSpec {
            first,
            last,
            kind: RuleKind::CellValue,
            operator: ConditionOperator::Between,
            formula1: from,
            formula2: to,
            format,
        }
    }

    /// A rule that paints the cells where `formula` is true.
    pub fn formula(
        first: (u16, u16),
        last: (u16, u16),
        formula: &'a str,
        format: Dxf,
    ) -> Self {
        ConditionalSpec {
            first,
            last,
            kind: RuleKind::Formula,
            operator: ConditionOperator::Between,
            formula1: formula,
            formula2: "",
            format,
        }
    }
}

pub struct SheetData<'a> {
    pub name: &'a str,
    pub cells: &'a [Cell],
    /// Per-cell number formats: a cell's `xf` indexes this slice.
    pub formats: &'a [&'a str],
    /// A richer XF table; when non-empty it replaces `formats`.
    pub xfs: &'a [XfSpec<'a>],
    pub layout: Layout,
    /// Hyperlinks; written after the cell records (`docs/xls.md` §20).
    pub links: &'a [Link<'a>],
    /// Print setup: paper, orientation, margins, header and footer
    /// (`docs/xls.md` §24). `None` leaves the sheet with no `SETUP` record.
    pub print: Option<&'a PrintSetup>,
    /// Data validation rules (`docs/xls.md` §22).
    pub validations: &'a [ValidationSpec<'a>],
    /// The cells the sheet prints, if it should print a sub-range.
    pub print_area: Option<PrintArea>,
    /// Rows and columns repeated on every printed page.
    pub print_titles: Option<PrintTitles>,
    /// The AutoFilter range, if the sheet should show filter arrows
    /// (`docs/xls.md` §23).
    pub filter: Option<AutoFilter>,
    /// The password the sheet is protected with; `None` leaves it open
    /// (`docs/xls.md` §27).
    pub protection: Option<&'a str>,
    /// Conditional formatting rules (`docs/xls.md` §29).
    pub conditional: &'a [ConditionalSpec<'a>],
    /// Cell comments (`docs/xls.md` §32).
    pub comments: &'a [CommentSpec<'a>],
    /// Embedded charts (`docs/xls.md` §33).
    pub charts: &'a [ChartSpec<'a>],
    /// Embedded pictures (`docs/xls.md` §34).
    pub pictures: &'a [PictureSpec<'a>],
    /// Workbook-level defined names (`docs/xls.md` §35). Excel keeps them in
    /// the globals substream, so they belong to the workbook; they live here
    /// because a name has to be written next to the sheet it names.
    pub defined_names: &'a [DefinedNameSpec<'a>],
    /// Keep the sheet's tab but hide it (`BOUNDSHEET.hsState = 1`).
    pub hidden: bool,
    /// The tab's colour (`docs/xls.md` §37).
    pub tab_colour: Option<(u8, u8, u8)>,
}

impl<'a> SheetData<'a> {
    pub fn new(name: &'a str, cells: &'a [Cell]) -> Self {
        SheetData {
            name,
            cells,
            formats: &[],
            xfs: &[],
            layout: Layout::default(),
            links: &[],
            validations: &[],
            print_area: None,
            print_titles: None,
            filter: None,
            protection: None,
            print: None,
            conditional: &[],
            comments: &[],
            charts: &[],
            pictures: &[],
            defined_names: &[],
            hidden: false,
            tab_colour: None,
        }
    }

    /// Workbook-level defined names (`docs/xls.md` §35).
    pub fn with_defined_names(mut self, names: &'a [DefinedNameSpec<'a>]) -> Self {
        self.defined_names = names;
        self
    }

    /// Paint the sheet's tab. Excel shows a tab colour as a strip under the
    /// sheet name, so it is the one bit of sheet chrome a flat file still has.
    pub fn with_tab_colour(mut self, colour: (u8, u8, u8)) -> Self {
        self.tab_colour = Some(colour);
        self
    }

    /// Hide the sheet: Excel keeps the tab in the sheet list but does not show
    /// it. A hidden sheet can still be unhidden from Excel's own menu.
    pub fn hidden(mut self) -> Self {
        self.hidden = true;
        self
    }

    /// Put an AutoFilter over `first..=last`, so every column gets a dropdown.
    pub fn with_print_area(mut self, area: PrintArea) -> Self {
        self.print_area = Some(area);
        self
    }

    pub fn with_print_titles(mut self, titles: PrintTitles) -> Self {
        self.print_titles = Some(titles);
        self
    }

    pub fn with_filter(mut self, filter: AutoFilter) -> Self {
        self.filter = Some(filter);
        self
    }

    /// Protect the sheet, optionally with a password. Cells whose [`XfSpec`]
    /// is [`XfSpec::unlocked`] stay editable.
    pub fn with_protection(mut self, password: &'a str) -> Self {
        self.protection = Some(password);
        self
    }

    /// Add data validation rules to this sheet.
    pub fn with_validations(mut self, validations: &'a [ValidationSpec<'a>]) -> Self {
        self.validations = validations;
        self
    }

    /// Add conditional formatting rules to this sheet.
    pub fn with_conditional(mut self, conditional: &'a [ConditionalSpec<'a>]) -> Self {
        self.conditional = conditional;
        self
    }

    /// Add cell comments to this sheet.
    pub fn with_comments(mut self, comments: &'a [CommentSpec<'a>]) -> Self {
        self.comments = comments;
        self
    }

    /// Float charts over this sheet. Each one names the cell range it plots, so
    /// the chart and the cells stay in step.
    pub fn with_charts(mut self, charts: &'a [ChartSpec<'a>]) -> Self {
        self.charts = charts;
        self
    }

    /// Float pictures over this sheet. Each one carries the image file itself;
    /// Excel stores it in the workbook's drawing group and points at it from a
    /// frame on the sheet.
    pub fn with_pictures(mut self, pictures: &'a [PictureSpec<'a>]) -> Self {
        self.pictures = pictures;
        self
    }

    /// Attach a print setup to this sheet.
    pub fn with_print(mut self, print: &'a PrintSetup) -> Self {
        self.print = Some(print);
        self
    }

    /// Attach `links` to this sheet.
    pub fn with_links(mut self, links: &'a [Link<'a>]) -> Self {
        self.links = links;
        self
    }

    pub fn with_formats(mut self, formats: &'a [&'a str]) -> Self {
        self.formats = formats;
        self
    }

    /// Cells pick a number format *and* a font through `Cell::xf`.
    pub fn with_xfs(mut self, xfs: &'a [XfSpec<'a>]) -> Self {
        self.xfs = xfs;
        self
    }

    /// The XF table this sheet actually uses.
    fn table(&self) -> Vec<XfSpec<'a>> {
        if self.xfs.is_empty() {
            self.formats.iter().map(|f| XfSpec::format(f)).collect()
        } else {
            self.xfs.to_vec()
        }
    }

    pub fn with_layout(mut self, layout: Layout) -> Self {
        self.layout = layout;
        self
    }
}

/// The XF a cell should use: `xf` indexes this sheet's `formats`, which map
/// into the workbook-wide format table.
fn xf_for(xf: u16, map: &[u16]) -> u16 {
    match map.get(xf as usize) {
        Some(at) => CELL_XF + 1 + at,
        None => CELL_XF,
    }
}

pub fn write_workbook<'a>(sheets: &[SheetData<'a>]) -> Vec<u8> {
    write_workbook_with(sheets, None, None)
}

/// [`write_workbook`] plus the two property sets, which is where Excel keeps
/// the title, author and company that the File > Properties dialog shows.
pub fn write_workbook_with<'a>(
    sheets: &[SheetData<'a>],
    summary: Option<&office_oleps::Summary>,
    doc_summary: Option<&office_oleps::DocSummary>,
) -> Vec<u8> {
    // --- shared string table: unique texts in first-seen order --------------
    // One SST serves every sheet, so its indexes are global.
    let mut texts: Vec<&str> = Vec::new();
    let mut total = 0usize;
    // The runs of each unique text, index for index with `texts`. They are only
    // written out once the font table is known, because a run names a `FONT`.
    let mut rich: Vec<Option<&crate::RichText>> = Vec::new();
    for sheet in sheets {
        for c in sheet.cells {
            if let CellValue::Text(t) = &c.value {
                total += 1;
                let runs = c.runs.as_ref().filter(|r| !r.is_empty());
                match texts.iter().position(|x| *x == t.as_str()) {
                    Some(at) => {
                        if runs.is_some() && rich[at].is_none() {
                            rich[at] = runs;
                        }
                    }
                    None => {
                        texts.push(t);
                        rich.push(runs);
                    }
                }
            }
        }
    }

    // --- XF table: one entry per unique (number format, font) pair ----------
    let mut combos: Vec<XfSpec<'a>> = Vec::new();
    let mut maps: Vec<Vec<u16>> = Vec::new();
    for sheet in sheets {
        let mut map = Vec::new();
        for xf in sheet.table() {
            let at = match combos.iter().position(|c| *c == xf) {
                Some(at) => at,
                None => {
                    combos.push(xf);
                    combos.len() - 1
                }
            };
            map.push(at as u16);
        }
        maps.push(map);
    }
    // Number formats and fonts are numbered separately; `pairs` ties them back
    // together as the `(ifmt, ifnt)` of one XF record.
    let mut formats: Vec<&'a str> = Vec::new();
    let mut fonts: Vec<Font> = Vec::new();
    let mut pairs: Vec<(u16, u16)> = Vec::new();
    for spec in &combos {
        let code = &spec.format;
        let font = &spec.font;
        let ifmt = match code {
            Some(code) => {
                let at = match formats.iter().position(|f| f == code) {
                    Some(at) => at,
                    None => {
                        formats.push(code);
                        formats.len() - 1
                    }
                };
                FIRST_CUSTOM_IFMT + at as u16
            }
            None => 0,
        };
        let ifnt = match base_fonts().iter().position(|f| f == font) {
            Some(at) => at as u16,
            None => {
                let at = match fonts.iter().position(|f| f == font) {
                    Some(at) => at,
                    None => {
                        fonts.push(font.clone());
                        fonts.len() - 1
                    }
                };
                BASE_FONTS + FONT_PAIR * at as u16 + 1
            }
        };
        pairs.push((ifmt, ifnt));
    }
    // Rich-text runs name a font the same way an XF does. They always get a
    // custom slot (`BASE_FONTS + FONT_PAIR * i + 1`, so index 5 and up) instead
    // of reusing the four base faces: Excel ignores a *colour* on fonts 0..4 —
    // a run whose font sat at index 4 came back black in `tools/check_rich.ps1`
    // while the same face at index 8 stayed red. Bold and italic on a base face
    // do work, so this costs a few duplicate `FONT` records and nothing else.
    // Doing it after `pairs` keeps the indices already handed out for `XF`s
    // stable.
    let run_ifnts: Vec<Vec<(u16, u16)>> = rich
        .iter()
        .map(|runs| {
            runs.map_or(&[][..], |r| r.as_slice())
                .iter()
                .map(|(ich, font)| {
                    let at = match fonts.iter().position(|f| f == font) {
                        Some(at) => at,
                        None => {
                            fonts.push(font.clone());
                            fonts.len() - 1
                        }
                    };
                    (*ich, BASE_FONTS + FONT_PAIR * at as u16 + 1)
                })
                .collect()
        })
        .collect();
    // A note's styled runs name a `FONT` the same way an `XF` does, so their
    // faces have to be in the table before it is written (`docs/xls.md` §32.5).
    for sheet in sheets {
        for spec in sheet.comments {
            for (_, font) in spec.runs {
                if base_fonts().iter().any(|f| f == font) || fonts.iter().any(|f| f == font) {
                    continue;
                }
                fonts.push(font.clone());
            }
        }
    }
    let mut sst = Vec::new();
    if !texts.is_empty() {
        sst.extend_from_slice(&(total as u32).to_le_bytes()); // cstTotal
        sst.extend_from_slice(&(texts.len() as u32).to_le_bytes()); // cstUnique
        for (t, runs) in texts.iter().zip(&run_ifnts) {
            sst_string_rich(&mut sst, t, runs);
        }
    }

    // A data label's number format is a workbook-level `FORMAT` record as well:
    // the chart only carries its `ifmt`, in the 8-byte form of `0x1051`
    // (`docs/xls.md` §33.10). Custom formats share the same table as the cells'.
    let label_ifmts: Vec<Vec<Option<u16>>> = sheets
        .iter()
        .map(|sheet| {
            sheet
                .charts
                .iter()
                .map(|chart| {
                    let code = chart.label_format?;
                    let at = match formats.iter().position(|f| *f == code) {
                        Some(at) => at,
                        None => {
                            formats.push(code);
                            formats.len() - 1
                        }
                    };
                    Some(FIRST_CUSTOM_IFMT + at as u16)
                })
                .collect()
        })
        .collect();
    // Colours the default palette cannot name become `PALETTE` entries from
    // index 8 on, in first-seen order.
    let mut palette: Vec<(u8, u8, u8)> = Vec::new();
    let add_colour = |c: (u8, u8, u8), palette: &mut Vec<(u8, u8, u8)>| {
        if !palette.contains(&c) {
            palette.push(c);
        }
    };
    for font in &fonts {
        if let Some(c) = font.colour {
            if !crate::builtin_palette().contains(&c) {
                add_colour(c, &mut palette);
            }
        }
    }
    // Border colours share the same palette (`docs/xls.md` §19).
    for spec in &combos {
        for border in [
            spec.border.left,
            spec.border.right,
            spec.border.top,
            spec.border.bottom,
            spec.border.diagonal,
        ] {
            if let Some(c) = border.colour {
                if !crate::builtin_palette().contains(&c) {
                    add_colour(c, &mut palette);
                }
            }
        }
        // Fill colours live in the same palette (`docs/xls.md` §20).
        for c in [spec.fill.fore, spec.fill.back].into_iter().flatten() {
            if !crate::builtin_palette().contains(&c) {
                add_colour(c, &mut palette);
            }
        }
    }
    // A conditional format paints with the same palette (`docs/xls.md` §29).
    for sheet in sheets {
        for spec in sheet.conditional {
            let format = &spec.format;
            let borders = format.border.map(|b| [b.left, b.right, b.top, b.bottom, b.diagonal]);
            for c in [format.colour, format.fill.and_then(|f| f.fore), format.fill.and_then(|f| f.back)]
                .into_iter()
                .chain(borders.into_iter().flatten().map(|b| b.colour))
                .flatten()
            {
                if !crate::builtin_palette().contains(&c) {
                    add_colour(c, &mut palette);
                }
            }
        }
    }

    // --- one substream per sheet --------------------------------------------
    let mut substreams = Vec::new();
    for (i, sheet) in sheets.iter().enumerate() {
        let sub = sheet_substream(sheet, &texts, &maps[i], &palette, &label_ifmts[i], &fonts);
        // Chart substreams come after the sheet's own `EOF`; `BOUNDSHEET`
        // still points at the sheet, and Excel finds the chart by its `BOF`.
        substreams.push(sub);
    }

    // --- globals, whose BOUNDSHEET must point at the sheet substream --------
    //
    // Boilerplate Excel insists on: `globals.rs` holds it as Rust source, and
    // `globals_reproduce_that_workbook_byte_for_byte` keeps it honest. Records
    // whose payload depends on *our* workbook — `FONT`, `FORMAT`, `XF`, `STYLE`,
    // `SST`, `BOUNDSHEET` — are written below instead.
    let mut head = Vec::new();
    crate::globals::write_globals(&mut head);

    let has_charts = sheets.iter().any(|s| !s.charts.is_empty());
    for font in base_fonts().iter().chain(fonts.iter().flat_map(|f| [f, f])) {
        let icv = match font.colour {
            Some(c) => colour_index(c, &palette),
            None => ICV_AUTOMATIC,
        };
        write_custom_font(&mut head, font, icv);
    }
    if has_charts {
        // A chart's records carry font indices from the workbook the template
        // came from. Excel refuses the file when the index has no `FONT` entry,
        // so pad the table with copies of the first face (measured against a
        // chart written by Excel itself).
        let written = BASE_FONTS as usize + 2 * fonts.len();
        for _ in written..CHART_FONT_SLOTS {
            write_custom_font(&mut head, &base_fonts()[0], ICV_AUTOMATIC);
        }
    }
    write_xfs(&mut head, &formats, &combos, &pairs, &palette);
    if !palette.is_empty() {
        write_palette(&mut head, &palette);
    }
    // Every comment box lives in one workbook-wide drawing; Excel writes the
    // group just before the string table, so we do too.
    // Every comment box and every chart frame lives in one workbook-wide
    // drawing, so there is one group for both.
    let shape_count: usize = sheets
        .iter()
        .map(|s| s.comments.len() + s.charts.len() + s.pictures.len())
        .sum();
    if shape_count > 0 {
        let images: Vec<&[u8]> = sheets
            .iter()
            .flat_map(|s| s.pictures.iter().map(|p| p.data))
            .collect();
        write_drawing_group(&mut head, shape_count, &images);
    }
    if !texts.is_empty() {
        rec(&mut head, REC_SST, &sst);
    }
    // One BOUNDSHEET per sheet; `lbPlyPos` is patched once the substreams are
    // appended, because the globals' own length depends on these records.
    let mut sheet_at = Vec::new();
    for sheet in sheets {
        let mut bs = Vec::new();
        bs.extend_from_slice(&0u32.to_le_bytes()); // lbPlyPos, patched below
        bs.push(u8::from(sheet.hidden)); // visibility: 0 visible, 1 hidden
        bs.push(0); // dt: worksheet
        bs.push(sheet.name.chars().count() as u8); // cch
        bs.push(0x01); // fHighByte: UTF-16
        push_utf16(&mut bs, sheet.name);
        let at = head.len();
        rec(&mut head, REC_BOUNDSHEET, &bs);
        sheet_at.push(at);
    }
    // A `ptgArea3d` in a name resolves its `ixti` through the extern-sheet
    // table, so the table has to exist even though every entry points at this
    // workbook. Without it Excel drops the name without a word: the file still
    // opens, the print area is just empty (`tools/check_print.ps1`).
    // A chart's series point at cells through the same table, and without an
    // entry Excel resolves them to nothing: the chart opens with every value
    // zero (measured against a chart written by Excel itself).
    let has_names = sheets.iter().any(|s| !s.defined_names.is_empty());
    if has_charts || has_names || sheets.iter().any(|s| s.print_area.is_some() || s.filter.is_some())
    {
        // SupBook: one sheet, then 0x0401 = "this workbook".
        rec(&mut head, REC_SUPBOOK, &[0x01, 0x00, 0x01, 0x04]);
        // ExternSheet: one XTI per sheet (`iSupBook 0, itabFirst, itabLast`), so
        // a name's `ptgArea3d` can point at any sheet of this workbook. Charts
        // only ever index 0, which the first entry still covers.
        let mut xti = Vec::new();
        xti.extend_from_slice(&(sheets.len().min(0xFFFF) as u16).to_le_bytes());
        for i in 0..sheets.len().min(0xFFFF) {
            let at = i as u16;
            xti.extend_from_slice(&[0, 0]);
            xti.extend_from_slice(&at.to_le_bytes());
            xti.extend_from_slice(&at.to_le_bytes());
        }
        rec(&mut head, REC_EXTERNSHEET, &xti);
    }
    // The two built-in names a sheet can carry: `_FilterDatabase` (its filter
    // range) and `_xlnm.Print_Area`. Both are one-character built-in names
    // whose token stream is a single `ptgArea3d`, so they share a writer.
    for (i, sheet) in sheets.iter().enumerate() {
        if let Some(area) = sheet.print_area {
            write_builtin_name(&mut head, i, 0x06, false, area);
        }
        if let Some(titles) = sheet.print_titles {
            write_builtin_name(&mut head, i, 0x07, false, titles);
        }
        if let Some(filter) = sheet.filter {
            write_builtin_name(&mut head, i, 0x0D, true, filter);
        }
    }
    // User-defined names, one `NAME` per entry, pointing at the sheet the name
    // was declared on (that is what `itab` records; Excel shows the name
    // workbook-wide either way). The name table is built first because one
    // name's formula may be another (`=Rate*2`), and `ptgName` is 1-based.
    let declared: Vec<(usize, &DefinedNameSpec<'_>)> = sheets
        .iter()
        .enumerate()
        .flat_map(|(i, s)| s.defined_names.iter().map(move |d| (i, d)))
        .collect();
    let name_index = |name: &str| -> Option<u32> {
        declared
            .iter()
            .position(|(_, d)| d.name.eq_ignore_ascii_case(name))
            .map(|n| n as u32 + 1)
    };
    let sheet_lookup = |sheet_name: &str| -> Option<u16> {
        sheets
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(sheet_name))
            .map(|n| n as u16)
    };
    for (_i, spec) in &declared {
        // `itab` 0 = workbook-scoped, which is what Excel's own name box shows
        // as a bare name; a non-zero value scopes the name to that sheet and
        // Excel displays it as `Sheet1!Name`.
        let itab = 0u16;
        {
            let rgce =
                match crate::compile::compile_with(spec.formula, &sheet_lookup, &name_index) {
                Ok(rgce) => rgce,
                // A formula we cannot compile is written as its own text so the
                // name still exists and Excel shows a `#NAME?`-free constant.
                Err(_) => {
                    let mut p = vec![0x17]; // ptgStr
                    let text = spec.formula;
                    let wide = !text.is_ascii();
                    p.push(text.chars().count().min(255) as u8);
                    p.push(u8::from(wide));
                    if wide {
                        for ch in text.chars() {
                            p.extend_from_slice(&(ch as u16).to_le_bytes());
                        }
                    } else {
                        p.extend_from_slice(text.as_bytes());
                    }
                    p
                }
            };
            write_defined_name(&mut head, spec.name, &rgce, spec.hidden, itab);
        }
    }
    crate::globals::write_eof(&mut head);

    let mut stream = head;
    let mut offset = stream.len() as u32;
    for (i, sub) in substreams.iter().enumerate() {
        stream[sheet_at[i] + 4..sheet_at[i] + 8].copy_from_slice(&offset.to_le_bytes());
        stream.extend_from_slice(sub);
        offset += sub.len() as u32;
    }
    // Excel refuses a `Workbook` stream that lives in the mini stream (which is
    // where anything under 4096 bytes goes), so pad it past the cutoff.
    while stream.len() < 4096 {
        stream.push(0);
    }
    let mut streams = vec![office_cfb::OutputStream::new("Workbook", &stream)];
    let summary_stream;
    if let Some(summary) = summary {
        summary_stream = summary.to_bytes();
        streams.push(office_cfb::OutputStream::new(
            office_oleps::SUMMARY_STREAM,
            &summary_stream,
        ));
    }
    let doc_summary_stream;
    if let Some(doc_summary) = doc_summary {
        doc_summary_stream = doc_summary.to_bytes();
        streams.push(office_cfb::OutputStream::new(
            office_oleps::DOC_SUMMARY_STREAM,
            &doc_summary_stream,
        ));
    }
    office_cfb::write(&streams)
}

/// The records of one sheet substream: `BOF` … `EOF`.
fn sheet_substream<'a>(
    sheet: &SheetData<'a>,
    texts: &[&'a str],
    map: &[u16],
    palette: &[(u8, u8, u8)],
    label_ifmts: &[Option<u16>],
    fonts: &[Font],
) -> Vec<u8> {
    // --- sheet substream ----------------------------------------------------
    let mut out = Vec::new();
    bof(&mut out, 0x0010);
    // Column widths: Excel writes the default first, then one COLINFO per
    // column whose width the user set.
    if !sheet.layout.columns.is_empty()
        || !sheet.layout.hidden_columns.is_empty()
        || !sheet.layout.outlined_columns.is_empty()
    {
        rec(&mut out, REC_DEFCOLWIDTH, &8u16.to_le_bytes());
        // A hidden column needs a `COLINFO` of its own even when its width was
        // never set, so the two lists are merged: the width (or the default)
        // plus the hidden bit.
        let mut cols: Vec<(u16, u16, bool, u8, bool)> = sheet
            .layout
            .columns
            .iter()
            .map(|&(col, width)| (col, coldx(width), false, 0, false))
            .collect();
        for &col in &sheet.layout.hidden_columns {
            match cols.iter_mut().find(|(c, _, _, _, _)| *c == col) {
                Some(entry) => entry.2 = true,
                None => cols.push((col, DEFAULT_COLDX, true, 0, false)),
            }
        }
        // An outline level lives in the same `COLINFO` as the width, so an
        // outlined column that was never sized still needs its own record.
        for &(col, level, collapsed) in &sheet.layout.outlined_columns {
            let level = level.min(7);
            match cols.iter_mut().find(|(c, _, _, _, _)| *c == col) {
                Some(entry) => {
                    entry.3 = entry.3.max(level);
                    entry.4 |= collapsed;
                }
                None => cols.push((col, DEFAULT_COLDX, false, level, collapsed)),
            }
        }
        cols.sort_by_key(|&(col, _, _, _, _)| col);
        for (col, dx, hidden, level, collapsed) in cols {
            let mut outline = u16::from(level) << COLINFO_LEVEL_SHIFT;
            if collapsed {
                outline |= COLINFO_COLLAPSED;
            }
            let mut p = Vec::new();
            p.extend_from_slice(&col.to_le_bytes());
            p.extend_from_slice(&col.to_le_bytes()); // colLast: one column
            p.extend_from_slice(&dx.to_le_bytes());
            p.extend_from_slice(&CELL_XF.to_le_bytes()); // ixfe
            p.extend_from_slice(
                &(COLINFO_USER_SET | if hidden { COLINFO_HIDDEN } else { 0 } | outline).to_le_bytes(),
            );
            p.extend_from_slice(&0u16.to_le_bytes()); // reserved
            rec(&mut out, REC_COLINFO, &p);
        }
    }
    // DIMENSIONS: rwMic, rwMac (one past the last row), colMic, colMac, reserved.
    let last_row = sheet.cells.iter().map(|c| c.row).max().unwrap_or(0) as u32;
    let last_col = sheet.cells.iter().map(|c| c.col).max().unwrap_or(0);
    let mut dim = Vec::new();
    dim.extend_from_slice(&0u32.to_le_bytes());
    dim.extend_from_slice(&(last_row + 1).to_le_bytes());
    dim.extend_from_slice(&0u16.to_le_bytes());
    dim.extend_from_slice(&(last_col + 1).to_le_bytes());
    dim.extend_from_slice(&0u16.to_le_bytes());
    rec(&mut out, REC_DIMENSIONS, &dim);
    // `AutoFilterInfo` sits with the dimensions, before the cells; Excel derives
    // the range from the `_FilterDatabase` name in the globals.
    if let Some(filter) = sheet.filter {
        let columns = filter.last.1.saturating_sub(filter.first.1) + 1;
        rec(&mut out, REC_AUTOFILTERINFO, &columns.to_le_bytes());
    }
    // Row heights, before the cells they apply to. Same merge for rows: a hidden row without a height still needs a `ROW`
    // record, and one that has both keeps its height and gains the hidden bit.
    let mut rows: Vec<(u16, Option<f64>, bool, u8, bool)> = sheet
        .layout
        .rows
        .iter()
        .map(|&(row, height)| (row, Some(height), false, 0, false))
        .collect();
    for &row in &sheet.layout.hidden_rows {
        match rows.iter_mut().find(|(r, _, _, _, _)| *r == row) {
            Some(entry) => entry.2 = true,
            None => rows.push((row, None, true, 0, false)),
        }
    }
    for &(row, level, collapsed) in &sheet.layout.outlined_rows {
        let level = level.min(7);
        match rows.iter_mut().find(|(r, _, _, _, _)| *r == row) {
            Some(entry) => {
                entry.3 = entry.3.max(level);
                entry.4 |= collapsed;
            }
            None => rows.push((row, None, false, level, collapsed)),
        }
    }
    rows.sort_by_key(|&(row, _, _, _, _)| row);
    for (row, height, hidden, level, collapsed) in rows {
        let mut p = Vec::new();
        p.extend_from_slice(&row.to_le_bytes());
        p.extend_from_slice(&0u16.to_le_bytes()); // colMic
        p.extend_from_slice(&(last_col + 1).to_le_bytes()); // colMac
        // `fDyZero` means "height is zero", so a hidden row without a height of
        // its own is written as zero: Excel ignores the bit if the height is
        // not zero as well.
        let twips = match (height, hidden) {
            (Some(height), _) => miyrw(height),
            (None, true) => 0,
            (None, false) => miyrw(15.0),
        };
        p.extend_from_slice(&twips.to_le_bytes()); // miyRw, twips
        p.extend_from_slice(&0u16.to_le_bytes()); // irwMac: unused in BIFF8
        p.extend_from_slice(&0u16.to_le_bytes()); // reserved
        // Excel sets 0x0100 on every row it writes.
        let mut grbit = ROW_EXISTS;
        if height.is_some() {
            grbit |= ROW_CUSTOM_HEIGHT;
        }
        if hidden {
            grbit |= ROW_HIDDEN;
        }
        grbit |= u16::from(level);
        if collapsed {
            grbit |= ROW_COLLAPSED;
        }
        p.extend_from_slice(&grbit.to_le_bytes());
        p.extend_from_slice(&CELL_XF.to_le_bytes()); // ixfe
        rec(&mut out, REC_ROW, &p);
    }
    for c in sheet.cells {
        match &c.value {
            CellValue::Text(t) => {
                let isst = texts.iter().position(|x| *x == t.as_str()).unwrap_or(0) as u32;
                let mut p = Vec::new();
                p.extend_from_slice(&c.row.to_le_bytes());
                p.extend_from_slice(&c.col.to_le_bytes());
                p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                p.extend_from_slice(&isst.to_le_bytes());
                rec(&mut out, REC_LABELSST, &p);
            }
            CellValue::Number(n) => {
                let mut p = Vec::new();
                p.extend_from_slice(&c.row.to_le_bytes());
                p.extend_from_slice(&c.col.to_le_bytes());
                p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                p.extend_from_slice(&n.to_le_bytes());
                rec(&mut out, REC_NUMBER, &p);
            }
            CellValue::Bool(b) => {
                let mut p = Vec::new();
                p.extend_from_slice(&c.row.to_le_bytes());
                p.extend_from_slice(&c.col.to_le_bytes());
                p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                p.push(u8::from(*b)); // bBoolErr comes first...
                p.push(0); // ...then fError = 0, i.e. a boolean not an error
                rec(&mut out, REC_BOOLERR, &p);
            }
            CellValue::Blank => {}
            CellValue::Error(code) => {
                let mut p = Vec::new();
                p.extend_from_slice(&c.row.to_le_bytes());
                p.extend_from_slice(&c.col.to_le_bytes());
                p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                p.push(*code); // bBoolErr: the error code
                p.push(1); // fError = 1
                rec(&mut out, REC_BOOLERR, &p);
            }
            CellValue::Formula { cached, rgce, text } => {
                // Compile the text back into a token array, or pass through the
                // rgce we already have (e.g. a formula read from another file).
                let tokens = if !text.is_empty() {
                    crate::compile::compile(text).ok()
                } else if !rgce.is_empty() {
                    Some(rgce.clone())
                } else {
                    None
                };
                if let Some(t) = tokens.filter(|t| !t.is_empty()) {
                    let mut p = Vec::new();
                    p.extend_from_slice(&c.row.to_le_bytes());
                    p.extend_from_slice(&c.col.to_le_bytes());
                    p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                    // Only a numeric cached value is written; anything else is
                    // recomputed because grbit carries fAlwaysCalc.
                    let cached_value = match cached {
                        CachedValue::Number(n) => *n,
                        _ => 0.0,
                    };
                    p.extend_from_slice(&cached_value.to_le_bytes());
                    p.extend_from_slice(&1u16.to_le_bytes()); // grbit: fAlwaysCalc
                    p.extend_from_slice(&0u32.to_le_bytes()); // chn
                    p.extend_from_slice(&(t.len() as u16).to_le_bytes()); // cce
                    p.extend_from_slice(&t);
                    rec(&mut out, REC_FORMULA, &p);
                } else {
                // No tokens: keep the cached value as a plain cell.
                match cached {
                CachedValue::Number(n) => rk_number(&mut out, c.row, c.col, *n),
                CachedValue::Text(t) => {
                    let isst = texts.iter().position(|x| *x == t.as_str()).unwrap_or(0) as u32;
                    let mut p = Vec::new();
                    p.extend_from_slice(&c.row.to_le_bytes());
                    p.extend_from_slice(&c.col.to_le_bytes());
                    p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                    p.extend_from_slice(&isst.to_le_bytes());
                    rec(&mut out, REC_LABELSST, &p);
                }
                CachedValue::Bool(b) => {
                    let mut p = Vec::new();
                    p.extend_from_slice(&c.row.to_le_bytes());
                    p.extend_from_slice(&c.col.to_le_bytes());
                    p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                    p.push(u8::from(*b));
                    p.push(0);
                    rec(&mut out, REC_BOOLERR, &p);
                }
                CachedValue::Error(code) => {
                    let mut p = Vec::new();
                    p.extend_from_slice(&c.row.to_le_bytes());
                    p.extend_from_slice(&c.col.to_le_bytes());
                    p.extend_from_slice(&xf_for(c.xf, map).to_le_bytes());
                    p.push(*code);
                    p.push(1);
                    rec(&mut out, REC_BOOLERR, &p);
                }
                CachedValue::Blank => {}
                }
                }
            }
        }
    }
    // Comments come after the cells, with one `OBJ`/`TXO` pair and one
    // `NOTE` per note (`docs/xls.md` §32).
    if !sheet.comments.is_empty() || !sheet.pictures.is_empty() || !sheet.charts.is_empty() {
        // Comment boxes, picture frames and chart frames all live in the
        // sheet's one drawing (`docs/xls.md` §32, §33, §34).
        if let Some(tail) =
            write_sheet_shapes(
                &mut out,
                sheet.comments,
                sheet.pictures,
                sheet.charts,
                label_ifmts,
                fonts,
            )
        {
            out.extend_from_slice(&tail);
        }
    }
    // A sheet that carries a chart has no `WINDOW2` and no `EOF` of its own:
    // the chart's substream follows the `Obj` directly and its own `EOF` closes
    // the pair. Anything in between makes Excel reject the file (measured,
    // `docs/xls.md` §33).
    if !sheet.charts.is_empty() {
        return out;
    }
    // WINDOW2: flags then geometry; frozen panes add two flag bits and the
    // trailing counter Excel writes with them (measured, `docs/xls.md` §15.4).
    let frozen = sheet.layout.frozen.filter(|&(rows, cols)| rows > 0 || cols > 0);
    let mut w2 = Vec::new();
    let mut flags = match frozen {
        Some(_) => WINDOW2_FLAGS | WINDOW2_FROZEN,
        None => WINDOW2_FLAGS,
    };
    for (bit, setting) in [
        (WINDOW2_GRIDLINES, sheet.layout.gridlines),
        (WINDOW2_HEADINGS, sheet.layout.headings),
        (WINDOW2_OUTLINE, sheet.layout.outline_symbols),
    ] {
        match setting {
            Some(true) => flags |= bit,
            Some(false) => flags &= !bit,
            None => {}
        }
    }
    w2.extend_from_slice(&flags.to_le_bytes());
    w2.extend_from_slice(&[0u8; 12]);
    if let Some(zoom) = sheet.layout.zoom {
        w2[WINDOW2_ZOOM_AT..WINDOW2_ZOOM_AT + 2].copy_from_slice(&zoom.to_le_bytes());
    }
    w2.extend_from_slice(&(u32::from(frozen.is_some()) * 2).to_le_bytes());
    rec(&mut out, REC_WINDOW2, &w2);
    // `Scl` repeats the zoom as a fraction; Excel writes both.
    if let Some(zoom) = sheet.layout.zoom {
        let mut p = Vec::new();
        p.extend_from_slice(&zoom.to_le_bytes());
        p.extend_from_slice(&100u16.to_le_bytes());
        rec(&mut out, REC_SCL, &p);
    }
    // Protection: `PROTECT` alone locks the cells, `PASSWORD` (the hash of the
    // password) only follows when there is one.
    if let Some(password) = sheet.protection {
        rec(&mut out, REC_PROTECT, &1u16.to_le_bytes());
        let hash = excel_password_hash(password);
        if hash != 0 {
            rec(&mut out, REC_PASSWORD, &hash.to_le_bytes());
        }
    }
    if let Some((rows, cols)) = frozen {
        let mut p = Vec::new();
        p.extend_from_slice(&cols.to_le_bytes()); // xSplit: frozen columns
        p.extend_from_slice(&rows.to_le_bytes()); // ySplit: frozen rows
        p.extend_from_slice(&rows.to_le_bytes()); // rwTop
        p.extend_from_slice(&cols.to_le_bytes()); // colLeft
        p.extend_from_slice(&0u16.to_le_bytes()); // pnnAct: bottom-right pane
        rec(&mut out, REC_PANE, &p);
    }
    if !sheet.layout.merged.is_empty() {
        let mut p = Vec::new();
        p.extend_from_slice(&(sheet.layout.merged.len() as u16).to_le_bytes());
        for &(first_row, last_row, first_col, last_col) in &sheet.layout.merged {
            p.extend_from_slice(&first_row.to_le_bytes());
            p.extend_from_slice(&last_row.to_le_bytes());
            p.extend_from_slice(&first_col.to_le_bytes());
            p.extend_from_slice(&last_col.to_le_bytes());
        }
        rec(&mut out, REC_MERGEDCELLS, &p);
    }
    for link in sheet.links {
        write_hlink(&mut out, link);
    }
    if !sheet.validations.is_empty() {
        // The header comes first and counts the rules that follow.
        let mut header = vec![0u8; 8];
        header.extend_from_slice(&[0, 0, 1, 0, 0, 0]);
        header.extend_from_slice(&(sheet.validations.len() as u16).to_le_bytes());
        header.extend_from_slice(&[0, 0]);
        rec(&mut out, REC_DVAL_WRITE, &header);
        for rule in sheet.validations {
            write_validation(&mut out, rule);
        }
    }
    if let Some(print) = sheet.print {
        write_print(&mut out, print);
    }
    for spec in sheet.conditional {
        write_conditional(&mut out, spec, palette);
    }
    if let Some(colour) = sheet.tab_colour {
        write_sheet_layout(&mut out, colour);
    }
    rec(&mut out, REC_EOF, &[]);
    out
}

/// `SHEETLAYOUT`: the tab colour (`docs/xls.md` §37).
///
/// The record is an `FrtHeader` (`rt` + `grbit`) followed by `SheetExt`: `cb`
/// (how many bytes of the optional block follow), `icvPlain`, and a `CFColor`
/// for "the colour below the sheet name". The colour is a 16-byte `Color`
/// (`02 00 00 00` + BGR + alpha), not a palette index — the same shape `XF` and
/// `DXF` use, and the reason a tab colour survives in files that carry no
/// `PALETTE` at all.
///
/// The `38`/`b8` pair at `+0x10`/`+0x14` is what Excel writes for its own
/// sheets (`17`/`97`, `0c`/`8c`, `3b`/`bb` … vary per sheet); we keep one fixed
/// pair, which Excel accepts.
fn write_sheet_layout(out: &mut Vec<u8>, (r, g, b): (u8, u8, u8)) {
    let mut body = Vec::with_capacity(40);
    body.extend_from_slice(&REC_SHEETLAYOUT.to_le_bytes()); // rt
    body.extend_from_slice(&0u16.to_le_bytes()); // grbit
    body.extend_from_slice(&[0u8; 8]); // reserved
    body.extend_from_slice(&0x28u32.to_le_bytes()); // cb: 40 bytes of SheetExt
    body.extend_from_slice(&0x38u32.to_le_bytes()); // icvPlain
    body.extend_from_slice(&0xb8u32.to_le_bytes());
    body.extend_from_slice(&0x02u32.to_le_bytes()); // fAuto / colour group
    body.extend_from_slice(&[r, g, b, 0xFF]); // the colour itself
    body.extend_from_slice(&[0u8; 8]);
    rec(out, REC_SHEETLAYOUT, &body);
}

/// A `CondFmt` and the one `CF` that belongs to it (`docs/xls.md` §29).
fn write_conditional(out: &mut Vec<u8>, spec: &ConditionalSpec<'_>, palette: &[(u8, u8, u8)]) {
    let mut header = Vec::with_capacity(22);
    header.extend_from_slice(&1u16.to_le_bytes()); // ccf: one rule
    header.extend_from_slice(&2u16.to_le_bytes()); // fToughRecalc = 0, nID = 2
    let corners = |out: &mut Vec<u8>| {
        out.extend_from_slice(&spec.first.0.to_le_bytes());
        out.extend_from_slice(&spec.last.0.to_le_bytes());
        out.extend_from_slice(&spec.first.1.to_le_bytes());
        out.extend_from_slice(&spec.last.1.to_le_bytes());
    };
    corners(&mut header);
    header.extend_from_slice(&1u16.to_le_bytes()); // cref
    corners(&mut header);
    rec(out, crate::REC_CONDFMT, &header);

    let rgce1 = conditional_tokens(spec.formula1, spec.first);
    let rgce2 = conditional_tokens(spec.formula2, spec.first);
    let dxf = dxf_bytes(&spec.format, palette);
    let mut body = Vec::with_capacity(6 + dxf.len() + rgce1.len() + rgce2.len());
    body.push(if spec.kind == RuleKind::Formula { 2 } else { 1 });
    // A formula rule has no comparison, so `cp` is 0 (`docs/xls.md` §29).
    body.push(if spec.kind == RuleKind::Formula { 0 } else { spec.operator.code() });
    body.extend_from_slice(&(rgce1.len() as u16).to_le_bytes());
    body.extend_from_slice(&(rgce2.len() as u16).to_le_bytes());
    body.extend_from_slice(&dxf);
    body.extend_from_slice(&rgce1);
    body.extend_from_slice(&rgce2);
    rec(out, crate::REC_CF, &body);
}

/// A rule's text as a token array, with its references made relative to the
/// range's first cell the way Excel stores them.
fn conditional_tokens(text: &str, anchor: (u16, u16)) -> Vec<u8> {
    if text.is_empty() {
        return Vec::new();
    }
    let rgce = crate::compile::compile(text).unwrap_or_default();
    crate::formula::to_relative(&rgce, anchor)
}

/// A colour's `icv`: the default table first (indices 8..=63), then whatever
/// `PALETTE` entries we had to add. Excel resolves a *font* colour against the
/// default table before ours — a red run written with a custom `PALETTE` slot 8
/// came back black in `tools/check_rich.ps1`, and the same file with `icv` 10
/// came back red, because 10 is the default table's red.
fn colour_index(colour: (u8, u8, u8), palette: &[(u8, u8, u8)]) -> u16 {
    match crate::builtin_palette().iter().position(|p| *p == colour) {
        Some(at) => FIRST_PALETTE_INDEX + at as u16,
        None => {
            FIRST_CUSTOM_INDEX + palette.iter().position(|p| *p == colour).unwrap_or_default() as u16
        }
    }
}

/// A colour's index in the sheet palette, or the "automatic" index.
fn dxf_icv(colour: Option<(u8, u8, u8)>, palette: &[(u8, u8, u8)]) -> u16 {
    match colour {
        Some(c) => colour_index(c, palette),
        None => 0x40,
    }
}

/// `DXFN`: a six-byte flag word followed by only the blocks it needs.
fn dxf_bytes(format: &Dxf, palette: &[(u8, u8, u8)]) -> Vec<u8> {
    // Every attribute starts out "not changed"; a block clears its own bits.
    let mut flags: u64 = 0x003F_FFFF;
    let mut body = Vec::new();
    let font = format.bold.is_some()
        || format.italic.is_some()
        || format.underline.is_some()
        || format.strikeout.is_some()
        || format.colour.is_some();
    if font {
        flags |= 1 << 26;
        body.extend_from_slice(&dxf_font(format, palette));
    }
    if let Some(border) = format.border {
        flags |= 1 << 28;
        // A set `gl*Ninch` bit means "this edge is untouched", so all four go.
        flags &= !(0b1111 << 10);
        body.extend_from_slice(&dxf_border(&border, palette));
    }
    if let Some(fill) = format.fill {
        flags |= 1 << 29;
        flags &= !(1 << 18); // icvBNinch
        // A solid fill keeps its colour in the background slot, so the
        // foreground stays "automatic" and ignored, exactly as Excel writes it.
        if fill.fore.is_some() && fill.pattern != Pattern::Solid {
            flags &= !(1 << 17); // icvFNinch
        }
        body.extend_from_slice(&dxf_fill(&fill, palette));
    }
    flags |= 1 << 31; // iReadingOrderNinch
    flags |= 1 << 33; // unused2
    flags |= 1 << 47; // fZeroInited
    let mut out = flags.to_le_bytes()[..6].to_vec();
    out.extend_from_slice(&body);
    out
}

/// `DXFFntD`: 118 bytes when the name is empty, which is what a rule uses.
fn dxf_font(format: &Dxf, palette: &[(u8, u8, u8)]) -> Vec<u8> {
    let mut ts = 0u32;
    let mut ts_ninch = 0xFFFF_FFFCu32; // italic is stated, the rest ignored
    if let Some(italic) = format.italic {
        ts_ninch &= !0b10;
        if italic {
            ts |= 0b10;
        }
    }
    if let Some(strikeout) = format.strikeout {
        ts_ninch &= !(1 << 7);
        if strikeout {
            ts |= 1 << 7;
        }
    }
    let (bls, bls_ninch) = match format.bold {
        Some(true) => (700i16, 0u32),
        Some(false) => (400, 0),
        None => (-1, 1),
    };
    let (uls, uls_ninch) = match format.underline {
        Some(true) => (1u8, 0u32),
        Some(false) => (0, 0),
        None => (0xFF, 1),
    };
    let icv = match format.colour {
        Some(_) => dxf_icv(format.colour, palette) as i32,
        None => -1,
    };
    let mut out = Vec::with_capacity(118);
    out.push(0); // cchFont: no name
    out.extend_from_slice(&[0u8; 63]); // unused1, which pads the name field
    out.extend_from_slice(&(-1i32).to_le_bytes()); // twpHeight
    out.extend_from_slice(&ts.to_le_bytes());
    out.extend_from_slice(&bls.to_le_bytes());
    out.extend_from_slice(&(-1i16).to_le_bytes()); // sss
    out.push(uls);
    out.extend_from_slice(&[0u8; 3]); // bFamily, bCharSet, unused
    out.extend_from_slice(&icv.to_le_bytes());
    out.extend_from_slice(&0u32.to_le_bytes()); // reserved
    out.extend_from_slice(&ts_ninch.to_le_bytes());
    out.extend_from_slice(&1u32.to_le_bytes()); // fSssNinch
    out.extend_from_slice(&uls_ninch.to_le_bytes());
    out.extend_from_slice(&bls_ninch.to_le_bytes());
    out.extend_from_slice(&1u32.to_le_bytes()); // unused2
    out.extend_from_slice(&0u32.to_le_bytes()); // ich
    out.extend_from_slice(&0u32.to_le_bytes()); // cch
    out.extend_from_slice(&1u16.to_le_bytes()); // iFnt
    out
}

/// `DXFBdr`: eight bytes covering four edges.
fn dxf_border(border: &BoxBorder, palette: &[(u8, u8, u8)]) -> Vec<u8> {
    let dg = |b: Border| u64::from(b.style.code());
    let icv = |b: Border| u64::from(dxf_icv(b.colour, palette));
    let v = dg(border.left)
        | dg(border.right) << 4
        | dg(border.top) << 8
        | dg(border.bottom) << 12
        | icv(border.left) << 16
        | icv(border.right) << 23
        | icv(border.top) << 32
        | icv(border.bottom) << 39;
    v.to_le_bytes().to_vec()
}

/// `DXFPat`: four bytes, with a solid colour held in the background index.
fn dxf_fill(fill: &Fill, palette: &[(u8, u8, u8)]) -> Vec<u8> {
    let (fls, fore) = if fill.pattern == Pattern::Solid {
        // Excel stores a plain fill as "no pattern, colour in the background".
        (0u32, None)
    } else {
        (u32::from(fill.pattern.code()), fill.fore)
    };
    let back = if fill.pattern == Pattern::Solid { fill.fore } else { fill.back };
    let v = fls << 10
        | u32::from(dxf_icv(fore, palette)) << 16
        | u32::from(dxf_icv(back, palette)) << 23;
    v.to_le_bytes().to_vec()
}

/// `SETUP`, the four margin records and the header/footer.
///
/// Measured against Excel 2016's own `samples/ms/print.xls` and
/// `samples/ms/orient-{portrait,landscape}.xls`: portrait sets bit 1 of
/// `SETUP.grbit`, landscape clears it, and the margins are `f64` inches.
fn write_print(out: &mut Vec<u8>, print: &PrintSetup) {
    let mut p = Vec::with_capacity(34);
    p.extend_from_slice(&print.paper_size.to_le_bytes());
    p.extend_from_slice(&100u16.to_le_bytes()); // iScale
    p.extend_from_slice(&1u16.to_le_bytes()); // iPageStart
    p.extend_from_slice(&1u16.to_le_bytes()); // iFitWidth
    p.extend_from_slice(&1u16.to_le_bytes()); // iFitHeight
    p.extend_from_slice(&if print.landscape { 0u16 } else { 2u16 }.to_le_bytes());
    p.extend_from_slice(&600u16.to_le_bytes()); // iRes
    p.extend_from_slice(&600u16.to_le_bytes()); // iVRes
    p.extend_from_slice(&0.3f64.to_le_bytes()); // numHdr
    p.extend_from_slice(&0.3f64.to_le_bytes()); // numFtr
    p.extend_from_slice(&1u16.to_le_bytes()); // iCopies
    rec(out, REC_SETUP, &p);
    rec(out, REC_LEFTMARGIN, &print.left_margin.to_le_bytes());
    rec(out, REC_RIGHTMARGIN, &print.right_margin.to_le_bytes());
    rec(out, REC_TOPMARGIN, &print.top_margin.to_le_bytes());
    rec(out, REC_BOTTOMMARGIN, &print.bottom_margin.to_le_bytes());
    write_header_footer(out, REC_HEADER, &print.header);
    write_header_footer(out, REC_FOOTER, &print.footer);
}

/// `HEADER`/`FOOTER`: `cch` (2), flags (1), then cp1252 or UTF-16 characters.
fn write_header_footer(out: &mut Vec<u8>, kind: u16, text: &str) {
    if text.is_empty() {
        return;
    }
    let ascii = text.chars().all(|ch| (ch as u32) < 0x80);
    let mut p = Vec::new();
    p.extend_from_slice(&(text.chars().count() as u16).to_le_bytes());
    p.push(u8::from(!ascii));
    if ascii {
        p.extend(text.chars().map(|ch| ch as u8));
    } else {
        for ch in text.encode_utf16() {
            p.extend_from_slice(&ch.to_le_bytes());
        }
    }
    rec(out, kind, &p);
}

/// `HLINK`: the reference range, the display string, the address and the
/// sub-address, each behind its flag (`docs/xls.md` §20.3). Excel writes a
/// `HLinkToolTip` right after the link when the link has a tip.
fn write_hlink(out: &mut Vec<u8>, link: &Link<'_>) {
    let text = if link.text.is_empty() && !link.url.is_empty() { link.url } else { link.text };
    let mut p = Vec::new();
    // ref8: rwFirst, rwLast, colFirst, colLast — zero-based, unlike almost
    // every other BIFF row/column field.
    let last_row = link.row + link.rows.saturating_sub(1);
    let last_col = link.col + link.cols.saturating_sub(1);
    p.extend_from_slice(&link.row.to_le_bytes());
    p.extend_from_slice(&last_row.to_le_bytes());
    p.extend_from_slice(&link.col.to_le_bytes());
    p.extend_from_slice(&last_col.to_le_bytes());
    p.extend_from_slice(&CLSID_HYPERLINK);
    // A constant `2` Excel always writes, then `linkOpts` (measured on
    // `tools/links3.xls`): 0x01 an address, 0x02 "absolute", 0x04 and 0x10 a
    // display name, 0x08 a sub-address.
    p.extend_from_slice(&2u32.to_le_bytes());
    let mut opts = 0u32;
    if !link.url.is_empty() {
        opts |= 0x01 | 0x02;
    }
    if !text.is_empty() {
        opts |= 0x04 | 0x10;
    }
    if !link.sub_address.is_empty() {
        opts |= 0x08;
    }
    p.extend_from_slice(&opts.to_le_bytes());
    if !text.is_empty() {
        p.extend_from_slice(&(text.encode_utf16().count() as u32 + 1).to_le_bytes());
        for unit in text.encode_utf16() {
            p.extend_from_slice(&unit.to_le_bytes());
        }
        p.extend_from_slice(&0u16.to_le_bytes());
    }
    if !link.url.is_empty() {
        p.extend_from_slice(&CLSID_URL_MONIKER);
        let bytes = (link.url.encode_utf16().count() * 2 + HLINK_TAIL.len()) as u32;
        p.extend_from_slice(&bytes.to_le_bytes());
        for unit in link.url.encode_utf16() {
            p.extend_from_slice(&unit.to_le_bytes());
        }
        p.extend_from_slice(&HLINK_TAIL);
    }
    if !link.sub_address.is_empty() {
        p.extend_from_slice(&(link.sub_address.encode_utf16().count() as u32 + 1).to_le_bytes());
        for unit in link.sub_address.encode_utf16() {
            p.extend_from_slice(&unit.to_le_bytes());
        }
        p.extend_from_slice(&0u16.to_le_bytes());
    }
    rec(out, REC_HLINK, &p);
    if !link.tip.is_empty() {
        // `HLinkToolTip` repeats the record id, then the same `ref8`, then the
        // tip as UTF-16 (the record length covers the id).
        let mut t = Vec::new();
        t.extend_from_slice(&REC_HLINK_TOOLTIP.to_le_bytes());
        t.extend_from_slice(&link.row.to_le_bytes());
        t.extend_from_slice(&last_row.to_le_bytes());
        t.extend_from_slice(&link.col.to_le_bytes());
        t.extend_from_slice(&last_col.to_le_bytes());
        for unit in link.tip.encode_utf16() {
            t.extend_from_slice(&unit.to_le_bytes());
        }
        t.extend_from_slice(&0u16.to_le_bytes());
        rec(out, REC_HLINK_TOOLTIP, &t);
    }
}

// --- comments --------------------------------------------------------------

/// One cell comment. Excel keeps its three halves apart: a `NOTE` record, a
/// `TXO` plus two `CONTINUE` holding the text, and a drawing object the sheet
/// and the workbook's drawing group share (`docs/xls.md` §32).
#[derive(Clone, Copy, Debug)]
pub struct CommentSpec<'a> {
    /// The zero-based row of the cell the note is attached to.
    pub row: u16,
    /// The zero-based column of that cell.
    pub col: u16,
    /// The name Excel shows in the box's title.
    pub author: &'a str,
    /// The note itself; `\n` starts a new line.
    pub text: &'a str,
    /// The face a stretch of the note is drawn in, starting at the character
    /// given (`docs/xls.md` §32.5). Empty means the whole note uses the box's
    /// own default face. Characters before the first run keep that default.
    pub runs: &'a [(u16, Font)],
    /// The box's corners as `(row, column)`: the top-left corner in `from`,
    /// the bottom-right one in `to`, both landing exactly on cell edges
    /// (`docs/xls.md` §32.6). `None` keeps Excel's fresh-note box, which hangs
    /// one column to the right and four rows down.
    pub anchored: Option<((u16, u16), (u16, u16))>,
}

impl<'a> CommentSpec<'a> {
    /// A note on `(row, col)` with no author named.
    pub fn new(row: u16, col: u16, text: &'a str) -> Self {
        CommentSpec {
            row,
            col,
            author: "",
            text,
            runs: &[],
            anchored: None,
        }
    }

    /// Name the author, which is what Excel shows above the note.
    pub fn author(mut self, author: &'a str) -> Self {
        self.author = author;
        self
    }

    /// Style part of the note: a face starting at character `ich` (counted in
    /// characters of `text`, `\n` included) and lasting until the next run.
    pub fn styled(mut self, runs: &'a [(u16, Font)]) -> Self {
        self.runs = runs;
        self
    }

    /// Place the box with its top-left corner in `from` and its bottom-right
    /// corner in `to`, both `(row, column)` (`docs/xls.md` §32.6).
    pub fn anchored(mut self, from: (u16, u16), to: (u16, u16)) -> Self {
        self.anchored = Some((from, to));
        self
    }
}

/// The 84-byte property list every comment box carries. Measured from an Excel
/// file; the four bytes at offset 2 differ per shape in Excel's own output (a
/// random-looking id) and a constant is accepted (`docs/xls.md` §32.2).
const COMMENT_FOPT: [u8; 84] = [
    0x80, 0x00, 0xB0, 0xFC, 0xA7, 0x60, 0x8B, 0x00, 0x02, 0x00, 0x00, 0x00, 0xBF, 0x00, 0x08, 0x00,
    0x08, 0x00, 0x58, 0x01, 0x00, 0x00, 0x00, 0x00, 0x81, 0x01, 0x50, 0x00, 0x00, 0x08, 0x83, 0x01,
    0x50, 0x00, 0x00, 0x08, 0x85, 0x01, 0xF4, 0x00, 0x00, 0x10, 0xBF, 0x01, 0x10, 0x00, 0x10, 0x00,
    0xC0, 0x01, 0x51, 0x00, 0x00, 0x08, 0xC3, 0x01, 0xF4, 0x00, 0x00, 0x10, 0x01, 0x02, 0x51, 0x00,
    0x00, 0x08, 0x03, 0x02, 0xF4, 0x00, 0x00, 0x10, 0x3F, 0x02, 0x01, 0x00, 0x03, 0x00, 0xBF, 0x03,
    0x02, 0x00, 0x02, 0x00,
];

/// The workbook-wide group's property list and the four properties that follow
/// it. Identical in every Excel file with comments we have measured.
const GROUP_FOPT: [u8; 18] = [
    0xBF, 0x00, 0x08, 0x00, 0x08, 0x00, 0x81, 0x01, 0x41, 0x00, 0x00, 0x08, 0xC0, 0x01, 0x40, 0x00,
    0x00, 0x08,
];
const GROUP_PROPS: [u8; 16] = [
    0x0D, 0x00, 0x00, 0x08, 0x0C, 0x00, 0x00, 0x08, 0x17, 0x00, 0x00, 0x08, 0xF7, 0x00, 0x00, 0x10,
];
/// The `ft` = `0x000D` payload of an `OBJ` that draws a comment box.
const COMMENT_CLSID: [u8; 16] = [
    0x7E, 0x49, 0x64, 0x33, 0x44, 0xF9, 0x33, 0x41, 0x98, 0x42, 0x03, 0xB5, 0x36, 0xEB, 0x59, 0x28,
];

/// An `OBJ` for a comment box: the common object header and the `ft` block
/// Excel gives every note (`docs/xls.md` §32).
fn comment_obj(id: u16) -> Vec<u8> {
    let mut body = Vec::new();
    body.extend_from_slice(&0x0015u16.to_le_bytes()); // ftCmo
    body.extend_from_slice(&18u16.to_le_bytes());
    body.extend_from_slice(&0x0019u16.to_le_bytes()); // otComment
    body.extend_from_slice(&id.to_le_bytes());
    body.extend_from_slice(&0x4011u16.to_le_bytes()); // locked | printable | autofill
    body.extend_from_slice(&[0u8; 12]);
    body.extend_from_slice(&0x000Du16.to_le_bytes()); // ft
    body.extend_from_slice(&22u16.to_le_bytes());
    body.extend_from_slice(&COMMENT_CLSID);
    body.extend_from_slice(&0x0010_0000u32.to_le_bytes());
    body.extend_from_slice(&0u16.to_le_bytes());
    body.extend_from_slice(&0u16.to_le_bytes()); // ft end
    body.extend_from_slice(&0u16.to_le_bytes()); // and its empty body
    let mut out = Vec::new();
    rec(&mut out, REC_OBJ_WRITE, &body);
    out
}

/// Where a note's run finds its `FONT`. The numbering is the one an `XF` and an
/// `SST` run use (`BASE_FONTS + FONT_PAIR * i + 1`), because all three index the
/// same table; the four base faces are searched first so a note styled with the
/// plain face costs no record. `write_workbook_with` has already added every
/// note font to `fonts` before the `FONT` records are written, so this only
/// ever looks up (`docs/xls.md` §32.5`).
/// The `FONT` record number a note's run should name: comment runs count from
/// 1, so the first record is `1` (`docs/xls.md` §32.5).
fn comment_font(fonts: &[Font], font: &Font) -> u16 {
    const BOX_FACE: u16 = 0x7FFD;
    if let Some(at) = base_fonts().iter().position(|f| f == font) {
        return at as u16 + 1;
    }
    match fonts.iter().position(|f| f == font) {
        Some(at) => BASE_FONTS + FONT_PAIR * at as u16 + 1,
        None => BOX_FACE,
    }
}

/// A comment's `TXO` plus the two `CONTINUE` records holding its text and the
/// font runs that cover it.
fn comment_text(
    text: &str,
    runs: &[(u16, Font)],
    fonts: &[Font],
) -> (Vec<u8>, Vec<u8>, Vec<u8>) {
    let wide = !text.is_ascii();
    let chars = if wide {
        text.encode_utf16().count()
    } else {
        text.len()
    };
    let mut first = Vec::new();
    first.push(u8::from(wide));
    if wide {
        for unit in text.encode_utf16() {
            first.extend_from_slice(&unit.to_le_bytes());
        }
    } else {
        first.extend_from_slice(text.as_bytes());
    }
    // Excel always writes the pair "a run at 0, then a run at the end of the
    // text that goes back to the face the note ends in". Every `ifnt` names a
    // real `FONT` record — Excel's own unstyled notes point at the two faces
    // the box carries (`samples/ms/comment-boxes.xls`: runs `(0, 22)` and
    // `(cch, 23)`); a `0x7FFD` in a leading run makes Excel reject the whole
    // file. Our own runs go in between.
    let mut table = Vec::new();
    // One run is `ich | ifnt | 4 uninitialised bytes` — the `ifnt` field comes
    // straight after the character index, which is the part Excel reads.
    let push = |ich: u16, ifnt: u16, extra: u16, table: &mut Vec<u8>| {
        table.extend_from_slice(&ich.to_le_bytes());
        table.extend_from_slice(&ifnt.to_le_bytes());
        table.extend_from_slice(&extra.to_le_bytes());
        table.extend_from_slice(&0u16.to_le_bytes());
    };
    let mut sorted: Vec<(u16, Font)> = runs
        .iter()
        .map(|(ich, font)| ((*ich).min(chars as u16), font.clone()))
        .collect();
    sorted.sort_by_key(|(ich, _)| *ich);
    let plain = comment_font(fonts, &Font::default_face());
    if sorted.is_empty() {
        push(0, plain, 0, &mut table);
    } else {
        for (ich, font) in &sorted {
            push(*ich, comment_font(fonts, font), 0, &mut table);
        }
    }
    // The closing run returns to the face the note ended in — Excel's own
    // closing runs carry a real index too.
    let closing = match sorted.last() {
        Some((_, font)) => comment_font(fonts, font),
        None => plain,
    };
    push(chars as u16, closing, 0, &mut table);
    let mut txo = Vec::new();
    txo.extend_from_slice(&0x0212u16.to_le_bytes()); // grbit
    txo.extend_from_slice(&0u16.to_le_bytes()); // rot
    txo.extend_from_slice(&[0u8; 6]);
    txo.extend_from_slice(&(chars as u16).to_le_bytes()); // cchText
    txo.extend_from_slice(&(table.len() as u16).to_le_bytes()); // cbRuns
    txo.extend_from_slice(&[0u8; 4]);
    (txo, first, table)
}

/// The `NOTE` that ties a cell to its box.
fn comment_note(spec: &CommentSpec<'_>, id: u16) -> Vec<u8> {
    let mut body = Vec::new();
    body.extend_from_slice(&spec.row.to_le_bytes());
    body.extend_from_slice(&spec.col.to_le_bytes());
    body.extend_from_slice(&0u16.to_le_bytes()); // grbit
    body.extend_from_slice(&id.to_le_bytes());
    body.extend_from_slice(&(spec.author.len() as u16).to_le_bytes());
    body.push(0); // not wide
    body.extend_from_slice(spec.author.as_bytes());
    body.push(0);
    let mut out = Vec::new();
    rec(&mut out, REC_NOTE, &body);
    out
}

/// One Escher record: a `ver|instance` word, the type, a 32-bit length, then the
/// body.
/// A record whose declared length is not `body.len()` — Excel sizes a
/// container by every frame it holds, even the ones written later.
fn escher(out: &mut Vec<u8>, kind: u16, ver: u8, inst: u16, body: &[u8]) {
    out.extend_from_slice(&(((inst & 0x0FFF) << 4) | u16::from(ver & 0x0F)).to_le_bytes());
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&(body.len() as u32).to_le_bytes());
    out.extend_from_slice(body);
}

/// The `SpgrContainer`'s first child: the empty group shape that owns the
/// cluster's id range.
fn comment_root_sp() -> Vec<u8> {
    let mut body = Vec::new();
    escher(&mut body, 0xF009, 1, 0, &[0u8; 16]);
    let mut sp = Vec::new();
    sp.extend_from_slice(&0x400u32.to_le_bytes());
    sp.extend_from_slice(&5u32.to_le_bytes()); // fPatriarch | fBackground
    escher(&mut body, 0xF00A, 2, 0, &sp);
    let mut out = Vec::new();
    escher(&mut out, 0xF004, 0x0F, 0, &body);
    out
}

/// One comment's box: a `SpContainer` with its id, the property list Excel
/// gives every note, and an anchor one column to the right and five rows down.
fn escher_head(out: &mut Vec<u8>, kind: u16, ver: u8, inst: u16, len: usize) {
    out.extend_from_slice(&(((inst & 0x0FFF) << 4) | u16::from(ver & 0x0F)).to_le_bytes());
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&(len as u32).to_le_bytes());
}

fn comment_box(spid: u32, spec: &CommentSpec<'_>) -> Vec<u8> {
    let (row, col) = (spec.row, spec.col);
    // The anchor is nine `u16`s: flags, then per corner the `(column, offset-x)`
    // and `(row, offset-y)` it sits at. Excel measures the horizontal offsets
    // in 1/1024 of the column's width and the vertical ones in 1/256 of the
    // row's height (`docs/xls.md` §32.6); a box anchored to cell edges simply
    // writes zero offsets, and the fresh-note default is the byte pattern
    // Excel itself writes.
    let (anchor, offsets) = match spec.anchored {
        Some(((row_t, col_l), (row_b, col_r))) => {
            ([col_l, row_t, col_r, row_b], [0u16, 0, 0, 0])
        }
        None => (
            [col + 1, row, col + 2, row + 4],
            [120, 16, 952, 101],
        ),
    };
    let mut body = Vec::new();
    let mut sp = Vec::new();
    sp.extend_from_slice(&spid.to_le_bytes());
    sp.extend_from_slice(&0x0A00u32.to_le_bytes()); // fHaveAnchor | fHaveSpt
    escher(&mut body, 0xF00A, 2, 0x0CA, &sp); // instance 0x0CA = msoComment
    escher(&mut body, 0xF00B, 3, 0x0E, &COMMENT_FOPT);
    let mut anchor_rec = Vec::new();
    anchor_rec.extend_from_slice(&3u16.to_le_bytes()); // move and size with cells
    for (cell, offset) in anchor.into_iter().zip(offsets) {
        anchor_rec.extend_from_slice(&cell.to_le_bytes());
        anchor_rec.extend_from_slice(&offset.to_le_bytes());
    }
    escher(&mut body, 0xF010, 0, 0, &anchor_rec);
    escher(&mut body, 0xF011, 0, 0, &[]);
    // The box's `F00D` travels in its own record, but every container above it
    // counts the box as if the `F00D` were still here.
    let mut out = Vec::new();
    escher_head(&mut out, 0xF004, 0x0F, 0, body.len() + 8);
    out.extend_from_slice(&body);
    out
}

fn comment_textbox() -> Vec<u8> {
    let mut out = Vec::new();
    escher(&mut out, 0xF00D, 0, 0, &[]);
    out
}

/// The sheet's drawing, one chunk per comment. Excel's containers count every
/// box at its full length, `F00D` included, but each record stops one `F00D`
/// short: that record follows the box's `OBJ`. Readers stitch the drawing back
/// together from every `MSODRAWING` they meet, so the chunks have to interleave
/// with the objects exactly as Excel writes them.
/// The workbook-wide drawing group: the `F006` counters, the optional `F001`
/// picture store, and the two property records Excel always writes.
fn write_drawing_group(out: &mut Vec<u8>, shapes: usize, images: &[&[u8]]) {
    let shapes = shapes as u32 + 1;
    let mut fdgg = Vec::new();
    fdgg.extend_from_slice(&(0x400 + shapes).to_le_bytes()); // spidMax
    fdgg.extend_from_slice(&2u32.to_le_bytes()); // cSpidCur: Excel always writes 2
    fdgg.extend_from_slice(&shapes.to_le_bytes()); // ids issued
    fdgg.extend_from_slice(&1u32.to_le_bytes()); // one cluster
    fdgg.extend_from_slice(&1u32.to_le_bytes()); // its id
    fdgg.extend_from_slice(&shapes.to_le_bytes()); // ids used in it
    let mut body = Vec::new();
    escher(&mut body, 0xF006, 0, 0, &fdgg);
    if !images.is_empty() {
        // Every picture is a BLIP in one `F001` store; the sheet's frames point
        // at them by number (`docs/xls.md` §34).
        let mut store = Vec::new();
        for image in images {
            store.extend_from_slice(&blip_entry(image));
        }
        escher(&mut body, 0xF001, 0x0F, images.len() as u16, &store);
    }
    escher(&mut body, 0xF00B, 3, 3, &GROUP_FOPT);
    escher(&mut body, 0xF11E, 0, 4, &GROUP_PROPS);
    let mut payload = Vec::new();
    escher(&mut payload, 0xF000, 0x0F, 0, &body);
    rec(out, REC_MSODRAWINGGROUP, &payload);
}

/// The identifier Excel stamps on every BLIP it writes; readers ignore it, but
/// the field is there and copying it keeps the store byte-comparable.
const BLIP_UID: [u8; 16] = [
    0x2B, 0x0E, 0xFA, 0x72, 0xBC, 0x1B, 0x93, 0x6D, 0x44, 0x2E, 0xE6, 0xCF, 0x3B, 0x43, 0x35, 0xD2,
];

/// One `FBSE` (a picture in the store): the 36-byte header Excel writes, then
/// the BLIP record itself, whose instance says which format the bytes are.
fn blip_entry(image: &[u8]) -> Vec<u8> {
    let (bt, instance, kind) = match office_blip::PictureKind::sniff(image) {
        office_blip::PictureKind::Jpeg => (5u8, 0x046A, 0xF01Du16),
        office_blip::PictureKind::Bmp => (7, 0x07A8, 0xF01F),
        _ => (6, 0x06E0, 0xF01E),
    };
    // The BLIP repeats the UID and a tag byte in front of the pixels; the
    // `size` in the header counts the whole BLIP record (`docs/xls.md` §34).
    let mut pixels = Vec::new();
    pixels.extend_from_slice(&BLIP_UID);
    pixels.push(0xFF);
    pixels.extend_from_slice(image);
    let mut blip = Vec::new();
    escher(&mut blip, kind, 0, instance, &pixels);
    let mut body = Vec::new();
    body.extend_from_slice(&[bt, 6]); // btWin32, btMacOS: PNG in both
    body.extend_from_slice(&BLIP_UID);
    body.extend_from_slice(&[0xFF, 0x00]); // tag
    body.extend_from_slice(&((blip.len() as u32).to_le_bytes())); // size
    body.extend_from_slice(&1u32.to_le_bytes()); // cRef: one frame uses it
    body.extend_from_slice(&0u32.to_le_bytes()); // foDelay
    body.extend_from_slice(&[0; 4]);
    body.extend_from_slice(&blip);
    let mut out = Vec::new();
    escher(&mut out, 0xF007, 2, u16::from(bt), &body);
    out
}

/// The `SpContainer` of one picture, computed here: `F00A` (spid,
/// `fHaveAnchor`|`fHaveSpt`), the `F00B` property table with the `pib` and the
/// anchor in `F010`, then the empty `F011` (`docs/xls.md` §32.4).
fn picture_frame(spec: &PictureSpec<'_>, spid: u32, pib: u32) -> Vec<u8> {
    let mut sp = Vec::new();
    // `F00A`: inst 0x4B = msoPicture.
    sp.extend_from_slice(&[0xB2u8, 0x04, 0x0A, 0xF0]);
    sp.extend_from_slice(&8u32.to_le_bytes());
    sp.extend_from_slice(&spid.to_le_bytes());
    sp.extend_from_slice(&[0x00u8, 0x0A, 0x00, 0x00]); // flags + unused
    // `F00B`: eight properties (no complex entries — the template carried an
    // orphaned ten-byte name tail that nothing pointed at, dropped here).
    sp.extend_from_slice(&[0x83u8, 0x00, 0x0B, 0xF0]);
    sp.extend_from_slice(&48u32.to_le_bytes());
    let prop = |sp: &mut Vec<u8>, pid: u16, value: u32| {
        sp.extend_from_slice(&pid.to_le_bytes());
        sp.extend_from_slice(&value.to_le_bytes());
    };
    prop(&mut sp, 0x007F, 0x01FB_0000);
    prop(&mut sp, 0x4104, pib); // pib: the blip index
    prop(&mut sp, 0x013F, 0x0006_0000);
    prop(&mut sp, 0x0006, 0x0000_01BF);
    prop(&mut sp, 0x0010, 0x0000_01FF);
    prop(&mut sp, 0x0008, 0x0010_033F);
    prop(&mut sp, 0x0018, 0x000A_C380);
    prop(&mut sp, 0x0000, 0x0000_03BF);
    // `F010`: the two-cell anchor; the frame moves with the cells but does
    // not resize.
    sp.extend_from_slice(&[0x00u8, 0x00, 0x10, 0xF0]);
    sp.extend_from_slice(&18u32.to_le_bytes());
    for value in [
        2u16,                          // flags: move with cells, no resize
        spec.at.1,                     // colL
        0,                             // dxL
        spec.at.0,                     // rowT
        0,                             // dyT
        spec.at.1 + spec.span.0,       // colR
        0,                             // dxR
        spec.at.0 + spec.span.1,       // rowB
        0,                             // dyB
    ] {
        sp.extend_from_slice(&value.to_le_bytes());
    }
    // `F011`: empty client data, Excel's placeholder for the anchor.
    sp.extend_from_slice(&[0x00u8, 0x00, 0x11, 0xF0]);
    sp.extend_from_slice(&0u32.to_le_bytes());
    let mut out = Vec::new();
    out.extend_from_slice(&[0x0Fu8, 0x00, 0x04, 0xF0]);
    out.extend_from_slice(&(sp.len() as u32).to_le_bytes());
    out.extend_from_slice(&sp);
    out
}

/// The `Obj` that ties a picture frame to its BLIP, computed here: `ftCmo`
/// with `ot = 8` (picture), the two picture flag groups and `ftEnd`.
fn picture_obj(id: u16) -> Vec<u8> {
    let mut body = Vec::new();
    body.extend_from_slice(&[0x15u8, 0x00, 0x12, 0x00, 0x08, 0x00]); // ftCmo, ot=8
    body.extend_from_slice(&id.to_le_bytes());
    body.extend_from_slice(&[0x11u8, 0x60]); // grbit
    body.extend_from_slice(&[0u8; 12]); // reserved
    body.extend_from_slice(&[0x07u8, 0x00, 0x02, 0x00, 0xFF, 0xFF]); // ft07 group
    body.extend_from_slice(&[0x08u8, 0x00, 0x02, 0x00, 0x00, 0x00]); // ft08 group
    body.extend_from_slice(&[0x00u8, 0x00, 0x00, 0x00]); // ftEnd
    let mut out = Vec::new();
    rec(&mut out, REC_OBJ_WRITE, &body);
    out
}

/// The `Obj` that ties the frame to the chart substream, computed here:
/// `ftCmo` with `ot = 5` (chart) and `ftEnd`.
fn chart_obj(id: u16) -> Vec<u8> {
    let mut body = Vec::new();
    body.extend_from_slice(&[0x15u8, 0x00, 0x12, 0x00, 0x05, 0x00]); // ftCmo, ot=5
    body.extend_from_slice(&id.to_le_bytes());
    body.extend_from_slice(&[0x11u8, 0x40]); // grbit
    body.extend_from_slice(&[0u8; 12]); // reserved
    body.extend_from_slice(&[0x00u8, 0x00, 0x00, 0x00]); // ftEnd
    let mut out = Vec::new();
    rec(&mut out, REC_OBJ_WRITE, &body);
    out
}

/// Every shape on the sheet's drawing: the comment boxes first, then the
/// picture frames, then the chart frames. Excel keeps them in a *single*
/// `DgContainer` whose first record declares the length of all of them
/// (`docs/xls.md` §32, §33.7, §34).
fn write_sheet_shapes(
    out: &mut Vec<u8>,
    comments: &[CommentSpec<'_>],
    pictures: &[PictureSpec<'_>],
    charts: &[ChartSpec<'_>],
    label_ifmts: &[Option<u16>],
    fonts: &[Font],
) -> Option<Vec<u8>> {
    // A comment box sheds its `F00D` into a record of its own, so the container
    // above it counts eight bytes that are not in the chunk; a picture or chart
    // frame keeps everything it declares.
    let mut frames: Vec<(Vec<u8>, usize)> = Vec::new();
    for (i, spec) in comments.iter().enumerate() {
        frames.push((comment_box(0x401 + i as u32, spec), 8));
    }
    let mut spid = 0x401 + comments.len() as u32;
    for (n, spec) in pictures.iter().enumerate() {
        // The picture number in the frame is its position in the store, which
        // has one entry per picture and no entries for the other shapes.
        frames.push((picture_frame(spec, spid, n as u32 + 1), 0));
        spid += 1;
    }
    for spec in charts {
        frames.push((chart_frame(spec, spid), 0));
        spid += 1;
    }
    let mut fdg = Vec::new();
    fdg.extend_from_slice(&((frames.len() as u32) + 1).to_le_bytes()); // shapes
    fdg.extend_from_slice(&(spid - 1).to_le_bytes()); // spidMax
    let mut f008 = Vec::new();
    escher(&mut f008, 0xF008, 0, 1, &fdg);
    let root = comment_root_sp();
    let shapes_len =
        root.len() + frames.iter().map(|(f, extra)| f.len() + extra).sum::<usize>();
    let mut first = Vec::new();
    escher_head(&mut first, 0xF002, 15, 0, 24 + shapes_len);
    first.extend_from_slice(&f008);
    escher_head(&mut first, 0xF003, 15, 0, shapes_len);
    first.extend_from_slice(&root);
    first.extend_from_slice(&frames[0].0);
    rec(out, REC_MSODRAWING, &first);

    let mut tail: Option<Vec<u8>> = None;
    for (i, (frame, _)) in frames.iter().enumerate() {
        if i > 0 {
            rec(out, REC_MSODRAWING, frame);
        }
        // Object ids are unique across the sheet, so they run in the same order
        // as the shapes.
        let id = i as u16 + 1;
        if i < comments.len() {
            out.extend_from_slice(&comment_obj(id));
            rec(out, REC_MSODRAWING, &comment_textbox());
            let (txo, text, table) = comment_text(comments[i].text, comments[i].runs, fonts);
            rec(out, REC_TXO_WRITE, &txo);
            rec(out, REC_CONTINUE, &text);
            rec(out, REC_CONTINUE, &table);
        } else if i < comments.len() + pictures.len() {
            out.extend_from_slice(&picture_obj(id));
        } else {
            out.extend_from_slice(&chart_obj(id));
            let chart_at = i - comments.len() - pictures.len();
            let ifmt = label_ifmts.get(chart_at).copied().flatten();
            let (head, sheet_tail) = chart_substream(&charts[chart_at], ifmt);
            out.extend_from_slice(&head);
            tail = sheet_tail;
        }
    }
    for (i, spec) in comments.iter().enumerate() {
        out.extend_from_slice(&comment_note(spec, i as u16 + 1));
    }
    tail
}

/// One picture floating over a worksheet. `data` is a complete image file
/// (PNG, JPEG or BMP); Excel keeps it in the workbook's drawing group and
/// points at it from a frame on the sheet (`docs/xls.md` §34).
#[derive(Clone, Debug, PartialEq)]
pub struct PictureSpec<'a> {
    /// The image file, byte for byte as it will be stored.
    pub data: &'a [u8],
    /// The zero-based cell the frame's top-left corner sits on.
    pub at: (u16, u16),
    /// How many columns and rows the frame spans.
    pub span: (u16, u16),
}

impl<'a> PictureSpec<'a> {
    /// A picture over the cell `(row, column)`, spanning `span` cells.
    pub fn new(data: &'a [u8], at: (u16, u16), span: (u16, u16)) -> Self {
        PictureSpec { data, at, span }
    }
}

/// One embedded chart. Excel draws it from a *separate* substream (`BOF` with
/// `dt = 0x20`) that the sheet points at only through a drawing frame, so a
/// chart is written by patching a template Excel itself laid down
/// (`docs/xls.md` §33).
#[derive(Clone, Debug, PartialEq)]
pub struct ChartSpec<'a> {
    /// Which of the templates to draw.
    pub kind: ChartKind,
    /// The chart title; empty leaves the title off.
    pub title: &'a str,
    /// The name of the one series this writer draws.
    pub series: &'a str,
    /// The plotted cell range as `(first row, last row, first column, last column)`.
    /// Ignored when [`ChartSpec::inline_values`] is set.
    pub values: (u16, u16, u16, u16),
    /// Category labels; `None` numbers the points 1, 2, 3…
    pub categories: Option<(u16, u16, u16, u16)>,
    /// Literal numbers to plot instead of a cell range.
    ///
    /// Non-empty replaces `values`: the chart then carries the numbers inside
    /// its own substream (`docs/xls.md` §33.14), so it needs no cells at all.
    pub inline_values: Vec<f64>,
    /// Literal category labels, used with [`ChartSpec::inline_values`]. An
    /// empty list numbers the points 1, 2, 3…
    pub inline_categories: Vec<String>,
    /// More literal series: each entry's numbers are cached in the same
    /// literal-data group as [`ChartSpec::inline_values`], one series per
    /// entry (`docs/xls.md` §33.14). The names are the matching entries of
    /// [`ChartSpec::series_names`].
    pub inline_more: Vec<Vec<f64>>,
    /// Names for the extra series, in order; a missing name leaves the series
    /// called `Series2`, `Series3`… by Excel.
    pub extra_series_names: Vec<String>,
    /// The value axis' minimum, maximum and major unit; `None` lets Excel
    /// pick the scale.
    pub axis: Option<(f64, f64, f64)>,
    /// Whether to draw a legend (the series names in a box).
    pub legend: bool,
    /// Where that legend sits; `None` keeps the kind's usual side — right for
    /// most kinds, the corner for a pie.
    pub legend_position: Option<LegendPos>,
    /// Whether to print each point's value next to it. The label block lives
    /// inside the series, so it comes from the template like the legend does.
    pub labels: bool,
    /// The data labels' number format, e.g. `"0.0%"`. Each label format costs a
    /// workbook-level `FORMAT` record (`docs/xls.md` §33.10).
    pub label_format: Option<&'a str>,
    /// The zero-based cell the frame's top-left corner sits on.
    pub at: (u16, u16),
    /// How many columns and rows the frame spans.
    pub span: (u16, u16),
}

impl<'a> ChartSpec<'a> {
    /// A chart of `values`, floating over the cell `(row, col)`.
    pub fn new(kind: ChartKind, values: (u16, u16, u16, u16), at: (u16, u16)) -> Self {
        ChartSpec {
            kind,
            title: "",
            series: "",
            values,
            categories: None,
            inline_values: Vec::new(),
            inline_categories: Vec::new(),
            inline_more: Vec::new(),
            extra_series_names: Vec::new(),
            axis: None,
            legend: false,
            legend_position: None,
            labels: false,
            label_format: None,
            at,
            span: (8, 16),
        }
    }

    /// Print each point's value next to it.
    pub fn labels(mut self) -> Self {
        self.labels = true;
        self
    }

    /// Give the data labels a number format, e.g. `"0.0%"`. Turns the labels on,
    /// because a format without labels has nothing to format.
    pub fn label_format(mut self, code: &'a str) -> Self {
        self.labels = true;
        self.label_format = Some(code);
        self
    }

    /// Give the chart a title.
    pub fn title(mut self, title: &'a str) -> Self {
        self.title = title;
        self
    }

    /// Name the series, which is what the legend shows.
    pub fn series(mut self, series: &'a str) -> Self {
        self.series = series;
        self
    }

    /// Label the points from `first..=last` of `col`.
    pub fn categories(mut self, first: u16, last: u16, col: u16) -> Self {
        self.categories = Some((first, last, col, col));
        self
    }

    /// Plot these numbers instead of a cell range, which no sheet has to hold.
    /// The chart's own substream carries them (`docs/xls.md` §33.14).
    pub fn inline(mut self, values: &[f64]) -> Self {
        self.inline_values = values.to_vec();
        self
    }

    /// Label the inline values; ignored unless [`ChartSpec::inline`] is used.
    pub fn inline_categories<S: AsRef<str>>(mut self, labels: &[S]) -> Self {
        self.inline_categories = labels.iter().map(|l| l.as_ref().to_string()).collect();
        self
    }

    /// Plot another series of literal numbers next to [`ChartSpec::inline`]'s.
    ///
    /// All the series share the category labels and are cached in the same
    /// literal-data group, told apart by the series word each `CachedValue`
    /// carries (`docs/xls.md` §33.14).
    pub fn inline_series(mut self, name: &str, values: &[f64]) -> Self {
        self.extra_series_names.push(name.to_string());
        self.inline_more.push(values.to_vec());
        self
    }

    /// Pin the value axis to `minimum..maximum` with a `major` step, instead of
    /// letting Excel pick the scale.
    pub fn axis(mut self, minimum: f64, maximum: f64, major: f64) -> Self {
        self.axis = Some((minimum, maximum, major));
        self
    }

    /// Draw a legend, which shows the series name.
    pub fn legend(mut self) -> Self {
        self.legend = true;
        self
    }

    /// Draw the legend at one of Excel's five preset positions, instead of the
    /// kind's usual side.
    ///
    /// The box is drawn where asked and its size follows the entries, so Excel
    /// paints it there; `Legend.Position` reads the preset back for `Top` and
    /// `Bottom` only, because the other three need the layout cache Excel
    /// recomputes per screen (`docs/xls.md` §33.10).
    pub fn legend_at(mut self, position: LegendPos) -> Self {
        self.legend = true;
        self.legend_position = Some(position);
        self
    }

    /// Resize the frame to `columns` columns by `rows` rows.
    pub fn span(mut self, columns: u16, rows: u16) -> Self {
        self.span = (columns, rows);
        self
    }
}

/// A `RecordTString`: two reserved bytes, the character count, the "UTF-16"
/// flag, then the text.
fn chart_text(text: &str) -> Vec<u8> {
    let chars: Vec<u16> = text.encode_utf16().collect();
    let mut out = vec![0, 0, chars.len() as u8, 0x01];
    for ch in chars {
        out.extend_from_slice(&ch.to_le_bytes());
    }
    out
}

/// A `0x1051` link record: the link kind, then the range it points at.
fn chart_link(id: u8, range: (u16, u16, u16, u16)) -> Vec<u8> {
    let mut out = vec![id, 0x02, 0x00, 0x00, 0x00, 0x00, 0x0b, 0x00, 0x3b, 0x00, 0x00];
    out.extend_from_slice(&range.0.to_le_bytes());
    out.extend_from_slice(&range.1.to_le_bytes());
    out.extend_from_slice(&range.2.to_le_bytes());
    out.extend_from_slice(&range.3.to_le_bytes());
    out
}

/// A `0x1051` link that names no range: the literal data follows in the
/// `DataFormat` group instead. Byte 1 says whether that slot has cached
/// content at all (`0x01`) or is empty (`0x00`) — Excel writes the empty form
/// for a series whose categories were never set, and reads the cached labels
/// as numbers when a full link claims data that the group does not hold.
fn chart_inline_link(id: u8, filled: bool) -> Vec<u8> {
    vec![id, u8::from(filled), 0x00, 0x00, 0x00, 0x00, 0x00, 0x00]
}

/// The 8-byte `0x1051` slot Excel puts beside every cached text block: byte 2
/// set means the `ifmt` that follows names a `FORMAT` record, and the empty
/// form leaves the slot on General. A chart with a label format repeats the
/// real link at each of those blocks — the series, the axis labels, the title
/// and the data labels' own frame — not only at its series.
fn chart_format_link(label_ifmt: Option<u16>) -> [u8; 8] {
    match label_ifmt {
        Some(ifmt) => [0, 1, 1, 0, ifmt as u8, (ifmt >> 8) as u8, 0, 0],
        None => [0, 1, 0, 0, 0, 0, 0, 0],
    }
}

/// The header of a chart's literal-data group. It is a `Dimensions` record
/// describing the cache as a table: one row per data point, one column per
/// series.
fn chart_inline_header_series(points: usize, series: usize) -> Vec<u8> {
    let mut header = vec![0u8; 14];
    header[4..8].copy_from_slice(&(points as u32).to_le_bytes());
    header[8..10].copy_from_slice(&0u16.to_le_bytes()); // colMic
    header[10..12].copy_from_slice(&(series as u16).to_le_bytes()); // colMac
    header
}

/// The three blocks the `SIIndex` records switch between: labels (`2`), values
/// (`1`), then the end marker (`3`). Excel writes the group at the end of the
/// substream, after every other record of the chart.
/// The label and value records of a chart's literal-data group.
///
/// The cache is a table stored **one row at a time**: for every point, the
/// label and then one value per series, each record naming its point in the
/// first word and its series in the second (`docs/xls.md` §33.14). That is why
/// the category marker is written even with no labels — Excel then knows the
/// point count and falls back to 1, 2, 3.
fn chart_inline_blocks_series(labels: &[String], series: &[&[f64]]) -> Vec<u8> {
    let mut out = Vec::new();
    // Both section markers are always present, even with no labels at all:
    // a group that opens straight with the values marker makes Excel read the
    // categories as cached-but-empty instead of falling back to 1, 2, 3.
    rec(&mut out, CHART_REC_DATA_SOURCE, &2u16.to_le_bytes());
    let points = series.iter().map(|s| s.len()).max().unwrap_or(0);
    for i in 0..points {
        let Some(label) = labels.get(i) else { break };
        for (n, _) in series.iter().enumerate() {
            let mut body = vec![0u8; 6];
            body[0..2].copy_from_slice(&(i as u16).to_le_bytes());
            body[2..4].copy_from_slice(&(n as u16).to_le_bytes());
            // Excel always caches a label as 16-bit text here, even for
            // pure ASCII: the flag byte is 1 and every character is two bytes.
            body.extend_from_slice(&(label.chars().count() as u16).to_le_bytes());
            body.push(1);
            for unit in label.encode_utf16() {
                body.extend_from_slice(&unit.to_le_bytes());
            }
            rec(&mut out, CHART_REC_CACHED_LABEL, &body);
        }
    }
    rec(&mut out, CHART_REC_DATA_SOURCE, &1u16.to_le_bytes());
    for i in 0..points {
        for (n, values) in series.iter().enumerate() {
            let Some(value) = values.get(i) else { continue };
            let mut body = vec![0u8; 6];
            body[0..2].copy_from_slice(&(i as u16).to_le_bytes());
            body[2..4].copy_from_slice(&(n as u16).to_le_bytes());
            body.extend_from_slice(&value.to_le_bytes());
            rec(&mut out, CHART_REC_CACHED_VALUE, &body);
        }
    }
    rec(&mut out, CHART_REC_DATA_SOURCE, &3u16.to_le_bytes());
    out
}

/// The chart substream skeleton (`docs/xls.md` §33): the records Excel writes
/// around a standard chart, as our own constants. The dynamic series, links,
/// title and axis values are spliced in by [`chart_substream`]; the layout
/// rectangles are Excel's standard chart geometry.
const CHART_BOF: [u8; 16] = [
    0x00, 0x06, 0x20, 0x00, 0x5A, 0x4F, 0xCD, 0x07, 0xC1, 0x00, 0x02, 0x00, 0x06, 0x08, 0x00, 0x00,
];
/// The chart's own drawing: a group shape in its own cluster, inside the chart
/// substream (not the sheet's drawing group).
const CHART_ESCHER: [u8; 80] = [
    0x0F, 0x00, 0x02, 0xF0, 0x48, 0x00, 0x00, 0x00, 0x20, 0x00, 0x08, 0xF0, 0x08, 0x00, 0x00, 0x00,
    0x01, 0x00, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x0F, 0x00, 0x03, 0xF0, 0x30, 0x00, 0x00, 0x00,
    0x0F, 0x00, 0x04, 0xF0, 0x28, 0x00, 0x00, 0x00, 0x01, 0x00, 0x09, 0xF0, 0x10, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x02, 0x00, 0x0A, 0xF0, 0x08, 0x00, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x05, 0x00, 0x00, 0x00,
];
/// The `Chart` record: the chart's display rectangle.
const CHART_RECT: [u8; 16] = [
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x47, 0x92, 0x40, 0x01, 0x47, 0x92, 0xC8, 0x00,
];
/// The scatter's chart rectangle: its donor chart had a different size.
const CHART_RECT_SCATTER: [u8; 16] = [
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xB6, 0x6D, 0x2C, 0x01, 0xB6, 0x6D, 0xB4, 0x00,
];
/// The default-text block that carries a font: the `0x1007` head then the
/// `0x100A` font. Three variants appear (title, series, axis).
const CHART_TEXT_HEAD_A: [u8; 12] = [
    0x80, 0x80, 0x80, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x17, 0x00,
];
const CHART_FONT_A: [u8; 16] = [
    0xFF, 0xFF, 0xFF, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x09, 0x00, 0x4D, 0x00,
];
const CHART_TEXT_HEAD_B: [u8; 12] = [
    0x00, 0x00, 0x00, 0x00, 0x05, 0x00, 0xFF, 0xFF, 0x08, 0x00, 0x4D, 0x00,
];
const CHART_FONT_B: [u8; 16] = [
    0x00, 0x80, 0x80, 0x00, 0xFF, 0xFF, 0xFF, 0x00, 0x01, 0x00, 0x00, 0x00, 0x15, 0x00, 0x09, 0x00,
];
/// The scatter's series font: its donor kept the workbook's default colour
/// words where the others carry theirs.
const CHART_FONT_B_SCATTER: [u8; 16] = [
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x4D, 0x00, 0x4D, 0x00,
];
const CHART_FONT_C: [u8; 16] = [
    0xFF, 0xFF, 0xFF, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x4E, 0x00, 0x4D, 0x00,
];
/// The series' `0x1066` property bag: an `FOPT` blob with the series' fill and
/// line.
const CHART_SERIES_FOPT: [u8; 262] = [
    0xE3, 0x01, 0x0B, 0xF0, 0xB4, 0x00, 0x00, 0x00, 0x80, 0x01, 0x00, 0x00, 0x00, 0x00, 0x81, 0x01,
    0x15, 0x60, 0x82, 0x02, 0x82, 0x01, 0x00, 0x00, 0x01, 0x00, 0x83, 0x01, 0xFF, 0xFF, 0xFF, 0x02,
    0x84, 0x01, 0x00, 0x00, 0x01, 0x00, 0x85, 0x01, 0xF4, 0x00, 0x00, 0x10, 0x86, 0xC1, 0x00, 0x00,
    0x00, 0x00, 0x87, 0xC1, 0x00, 0x00, 0x00, 0x00, 0x88, 0x01, 0x00, 0x00, 0x00, 0x00, 0x89, 0x01,
    0x00, 0x00, 0x00, 0x00, 0x8A, 0x01, 0x00, 0x00, 0x00, 0x00, 0x8B, 0x01, 0x00, 0x00, 0x00, 0x00,
    0x8C, 0x01, 0x00, 0x00, 0x00, 0x00, 0x8D, 0x01, 0x00, 0x00, 0x00, 0x00, 0x8E, 0x01, 0x00, 0x00,
    0x00, 0x00, 0x8F, 0x01, 0x00, 0x00, 0x00, 0x00, 0x90, 0x01, 0x00, 0x00, 0x00, 0x00, 0x91, 0x01,
    0x00, 0x00, 0x00, 0x00, 0x92, 0x01, 0x00, 0x00, 0x00, 0x00, 0x93, 0x01, 0x00, 0x00, 0x00, 0x00,
    0x94, 0x01, 0x00, 0x00, 0x00, 0x00, 0x95, 0x01, 0x00, 0x00, 0x00, 0x00, 0x96, 0x01, 0x00, 0x00,
    0x00, 0x00, 0x97, 0xC1, 0x00, 0x00, 0x00, 0x00, 0x98, 0x01, 0x00, 0x00, 0x00, 0x00, 0x99, 0x01,
    0x00, 0x00, 0x00, 0x00, 0x9A, 0x01, 0x00, 0x00, 0x00, 0x00, 0x9B, 0x01, 0x00, 0x00, 0x00, 0x00,
    0x9C, 0x01, 0x03, 0x00, 0x00, 0x40, 0xBF, 0x01, 0x1C, 0x00, 0x1F, 0x00, 0xB3, 0x00, 0x22, 0xF1,
    0x42, 0x00, 0x00, 0x00, 0x9E, 0x01, 0xFF, 0xFF, 0xFF, 0xFF, 0x9F, 0x01, 0xFF, 0xFF, 0xFF, 0xFF,
    0xA0, 0x01, 0x00, 0x00, 0x00, 0x20, 0xA1, 0xC1, 0x00, 0x00, 0x00, 0x00, 0xA2, 0x01, 0xFF, 0xFF,
    0xFF, 0xFF, 0xA3, 0x01, 0xFF, 0xFF, 0xFF, 0xFF, 0xA4, 0x01, 0x00, 0x00, 0x00, 0x20, 0xA5, 0xC1,
    0x00, 0x00, 0x00, 0x00, 0xA6, 0x01, 0xFF, 0xFF, 0xFF, 0xFF, 0xA7, 0x01, 0xFF, 0xFF, 0xFF, 0xFF,
    0xBF, 0x01, 0x00, 0x00, 0x60, 0x00,
];
/// The line and radar series' own defaults: no marker and no fill behind the
/// line, where the filled kinds carry the grey area and the black outline.
const CHART_TEXT_HEAD_LINE: [u8; 12] = [
    0x00, 0x80, 0x80, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x15, 0x00,
];
const CHART_FONT_LINE: [u8; 16] = [
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x4D, 0x00, 0x4D, 0x00,
];
/// The series group's closing `0x1009`.
const CHART_AXES_INFO: [u8; 20] = [
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x01, 0x00, 0x4D, 0x00, 0x4D, 0x00,
    0x3C, 0x00, 0x00, 0x00,
];
/// The line and radar variant: Excel reads a line chart as `xlLineMarkers` when
/// this record carries the filled kinds' words instead of these.
const CHART_AXES_INFO_LINE: [u8; 20] = [
    0x00, 0x00, 0x80, 0x00, 0x00, 0x00, 0x80, 0x00, 0x00, 0x00, 0x00, 0x00, 0x20, 0x00, 0x20, 0x00,
    0x64, 0x00, 0x00, 0x00,
];
/// The scatter's own `0x1009`: its sheet-flag words differ from the others'.
const CHART_AXES_INFO_SCATTER: [u8; 20] = [
    0x00, 0x80, 0x80, 0x00, 0x00, 0x80, 0x80, 0x00, 0x02, 0x00, 0x00, 0x00, 0x15, 0x00, 0x15, 0x00,
    0xB4, 0x00, 0x00, 0x00,
];
/// The two `0x1025` frames before the axis groups.
const CHART_FRAME_TOP: [u8; 32] = [
    0x02, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0xCF, 0xFF, 0xFF, 0xFF, 0xB0, 0xFF, 0xFF, 0xFF,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x30, 0x00, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00,
];
/// The chart-area frame.
const CHART_AREA_FRAME: [u8; 18] = [
    0x00, 0x00, 0x17, 0x01, 0x00, 0x00, 0x17, 0x03, 0x00, 0x00, 0x26, 0x0E, 0x00, 0x00, 0xC4, 0x0A,
    0x00, 0x00,
];
/// The scatter's chart-area frame: two value axes give a narrower plot area;
/// a legend takes the right-hand strip, so its width differs per case.
const CHART_AREA_FRAME_SCATTER: [u8; 18] = [
    0x00, 0x00, 0x2B, 0x01, 0x00, 0x00, 0x73, 0x03, 0x00, 0x00, 0xE9, 0x0D, 0x00, 0x00, 0x32, 0x0A,
    0x00, 0x00,
];
const CHART_AREA_FRAME_SCATTER_LEGEND: [u8; 18] = [
    0x00, 0x00, 0x2B, 0x01, 0x00, 0x00, 0x73, 0x03, 0x00, 0x00, 0x59, 0x0B, 0x00, 0x00, 0x32, 0x0A,
    0x00, 0x00,
];
/// The title frame above the category axis.
const CHART_TITLE_FRAME: [u8; 20] = [
    0x02, 0x00, 0x02, 0x00, 0x29, 0x00, 0x00, 0x00, 0x6D, 0x02, 0x00, 0x00, 0x12, 0x0F, 0x00, 0x00,
    0x46, 0x0D, 0x00, 0x00,
];
/// The scatter's title frame above its axes, with and without a legend.
const CHART_TITLE_FRAME_SCATTER: [u8; 20] = [
    0x02, 0x00, 0x02, 0x00, 0x2B, 0x00, 0x00, 0x00, 0xB5, 0x02, 0x00, 0x00, 0x1F, 0x0F, 0x00, 0x00,
    0x00, 0x0D, 0x00, 0x00,
];
const CHART_TITLE_FRAME_SCATTER_LEGEND: [u8; 20] = [
    0x02, 0x00, 0x02, 0x00, 0x2B, 0x00, 0x00, 0x00, 0xB5, 0x02, 0x00, 0x00, 0x8B, 0x0C, 0x00, 0x00,
    0x00, 0x0D, 0x00, 0x00,
];
/// The category-axis extras (column, bar, line, area, radar only).
const CHART_CAT_AXIS_HEAD: [u8; 8] = [0x01, 0x00, 0x01, 0x00, 0x01, 0x00, 0x01, 0x00];
const CHART_CAT_AXIS_MID: [u8; 18] = [
    0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0xEF, 0x00,
];
const CHART_AXIS_FORMAT: [u8; 30] = [
    0x02, 0x00, 0x03, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x00,
];
/// The value axis: automatic scale, the format index at the end.
const CHART_VALUE_AXIS: [u8; 42] = [
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x1F, 0x01,
];
const CHART_AXIS_TICKS: [u8; 30] = [
    0x02, 0x00, 0x03, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x20, 0x00, 0x08, 0x00, 0x00, 0x00,
];
const CHART_TEXT_HEAD_C: [u8; 12] = [
    0x80, 0x80, 0x80, 0x00, 0x00, 0x00, 0x00, 0x00, 0x04, 0x00, 0x17, 0x00,
];
/// The type-group line format (every kind carries one after its type record).
const CHART_TYPE_LINE: [u8; 10] = [
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x0F, 0x00,
];
/// The area chart's extra `0x086B` block.
const CHART_AREA_EXTRA: [u8; 16] = [
    0x6B, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00,
];
/// The plot-area frame and the title frame above the chart title; the
/// rectangles depend on whether a legend shares the space.
const CHART_PLOT_FRAME: [u8; 32] = [
    0x02, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0xA5, 0x04, 0x00, 0x00, 0x2C, 0x00, 0x00, 0x00,
    0x45, 0x06, 0x00, 0x00, 0xBE, 0x02, 0x00, 0x00, 0x00, 0x00, 0x08, 0x00, 0x0A, 0x00, 0x00, 0x00,
];
const CHART_PLOT_FRAME_LEGEND: [u8; 32] = [
    0x02, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x0D, 0x04, 0x00, 0x00, 0x38, 0x00, 0x00, 0x00,
    0x7B, 0x07, 0x00, 0x00, 0x78, 0x03, 0x00, 0x00, 0x00, 0x00, 0x08, 0x00, 0x0A, 0x00, 0x00, 0x00,
];
/// The scatter's plot frame: its two value axes leave the plot area different
/// room, and the donor's rectangle ignores the legend.
const CHART_PLOT_FRAME_SCATTER: [u8; 32] = [
    0x02, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0xDB, 0x05, 0x00, 0x00, 0x32, 0x00, 0x00, 0x00,
    0xDE, 0x03, 0x00, 0x00, 0x10, 0x03, 0x00, 0x00, 0x00, 0x00, 0x08, 0x00, 0x0A, 0x00, 0x00, 0x00,
];
const CHART_TITLE_FRAME_2: [u8; 20] = [
    0x02, 0x00, 0x02, 0x00, 0xF5, 0xFF, 0xFF, 0xFF, 0xDC, 0xFF, 0xFF, 0xFF, 0x25, 0x01, 0x00, 0x00,
    0x4F, 0x00, 0x00, 0x00,
];
const CHART_TITLE_FRAME_LEGEND: [u8; 20] = [
    0x02, 0x00, 0x02, 0x00, 0x09, 0x00, 0x00, 0x00, 0xFE, 0x05, 0x00, 0x00, 0x5A, 0x00, 0x00, 0x00,
    0x33, 0x01, 0x00, 0x00,
];
/// The scatter's title frame above the plot, with and without a legend.
const CHART_TITLE_FRAME_2_SCATTER: [u8; 20] = [
    0x02, 0x00, 0x02, 0x00, 0xFA, 0xFF, 0xFF, 0xFF, 0xE2, 0xFF, 0xFF, 0xFF, 0xA9, 0x00, 0x00, 0x00,
    0x4F, 0x00, 0x00, 0x00,
];
/// The frame around the data labels' cached text: every chart that asks for
/// labels keeps one, whatever its kind.
const CHART_LABELS_FRAME: [u8; 32] = [
    0x02, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0xCB, 0xFF, 0xFF, 0xFF, 0xA7, 0xFF, 0xFF, 0xFF,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x14, 0x00, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00,
];
/// The legend block: the `Legend` record with its rectangle, then its text
/// block. The frame and the `0x089D` payload come with the rectangle, grouped
/// per preset position: the ordinal in that payload is the one thing Excel
/// keeps about the position that geometry cannot say (`docs/xls.md` §33.10).
/// A `0x089D` payload: the record's own id, the checksum slot, the position's
/// ordinal, then padding.
///
/// The checksum is left at a value Excel's own layout never produces, and that
/// is the point: with it wrong Excel ignores the record and judges the position
/// from the frame alone, which is what puts the top and bottom presets on the
/// map. A correct checksum makes Excel compare the four pixel fractions that
/// follow it, and those are its private layout (`docs/xls.md` §33.10).
const fn chart_legend_position(layout: u32, ordinal: u32) -> [u8; 60] {
    let mut out = [0u8; 60];
    out[0] = 0x9D;
    out[1] = 0x08;
    let l = layout.to_le_bytes();
    out[12] = l[0];
    out[13] = l[1];
    out[14] = l[2];
    out[15] = l[3];
    let o = ordinal.to_le_bytes();
    out[16] = o[0];
    out[17] = o[1];
    out[18] = o[2];
    out[19] = o[3];
    out
}

/// The size of the legend's box, in points: Excel lays out about thirty points
/// of padding plus two per character of the longest entry, and eleven points
/// per entry plus six.
fn chart_legend_size(spec: &ChartSpec<'_>) -> (i32, i32) {
    let names = std::iter::once(spec.series)
        .chain(spec.extra_series_names.iter().map(String::as_str));
    let longest = names.clone().map(|name| name.chars().count()).max();
    let entries = names.count().max(1) as i32;
    (30 + 2 * longest.unwrap_or(0) as i32, 6 + 11 * entries)
}

/// The legend's rectangle, its frame and the record naming the preset
/// position, placed against the chart area's own frame.
///
/// The rectangle is normalised: `0..4000` covers the chart's width on `x` and
/// its height on `y`, whatever the object's size is (`docs/xls.md` §33.10).
/// Left and right centre the box against the area's own height, top and
/// bottom sit over its width, the corner crosses its top-right corner.
fn chart_legend(
    spec: &ChartSpec<'_>,
    position: LegendPos,
    area: [i32; 4],
) -> ([u8; 20], [u8; 20], [u8; 60]) {
    let [ax, ay, adx, ady] = area;
    let ay2 = ay + ady;
    let (wide, tall) = chart_legend_size(spec);
    let (dx, dy) = (wide * 10, tall * 10);
    // The two horizontal presets are the ones Excel recognizes from geometry
    // alone, and only for the numbers a donor chart carries: a zero-width box
    // whose frame is a six-unit band, 107 units above the area or 266 below it.
    // The side presets pin themselves to the edge of the chart, which is
    // `4000` in the rectangle's own units: Excel keeps a 33-unit margin there
    // and leaves the box flush when it is wide.
    let (x, y, dx, dy) = match position {
        LegendPos::Top => (ax + adx / 2 - 87, ay - 107, 0, 124),
        LegendPos::Bottom => (ax + adx / 2 - 87, ay2 + 266, 0, 124),
        LegendPos::Right => (4000 - dx - 33, ay + ady / 2 - dy / 2, dx, dy),
        LegendPos::Left => (33, ay + ady / 2 - dy / 2, dx, dy),
        LegendPos::Corner => (4000 - dx - 33, ay - dy - 100, dx, dy),
    };
    let (fx, fy, fdx, fdy) = match position {
        LegendPos::Top | LegendPos::Bottom => (x - 3, y, 0, 6),
        _ => (x, y + 1, wide, tall),
    };
    // The flag word after the rectangle: the horizontal presets carry it
    // differently from the ones anchored to a side.
    let tail = match position {
        LegendPos::Top | LegendPos::Bottom => [0x07u8, 0x01, 0x02, 0x00],
        _ => [0x07, 0x01, 0x12, 0x00],
    };
    let (layout, ordinal) = match position {
        LegendPos::Right => (0x08BC, 6),
        LegendPos::Corner => (0x0D8E, 2),
        LegendPos::Bottom => (0x093B, 0),
        LegendPos::Top => (0x0572, 4),
        LegendPos::Left => (0x08F8, 8),
    };
    let mut rect = [0u8; 20];
    for (i, v) in [x, y, dx, dy].into_iter().enumerate() {
        rect[i * 4..i * 4 + 4].copy_from_slice(&v.to_le_bytes());
    }
    rect[16..20].copy_from_slice(&tail);
    let mut frame = [0u8; 20];
    frame[0..4].copy_from_slice(&[0x05, 0x00, 0x01, 0x00]);
    for (i, v) in [fx, fy, fdx, fdy].into_iter().enumerate() {
        let at = 4 + i * 4;
        frame[at..at + 4].copy_from_slice(&v.to_le_bytes());
    }
    (rect, frame, chart_legend_position(layout, ordinal))
}

/// The `x, y, dx, dy` a `0x1041` chart-area frame carries after its header.
fn chart_area_rect(frame: &[u8]) -> [i32; 4] {
    let mut out = [0i32; 4];
    for (i, slot) in out.iter_mut().enumerate() {
        let at = 2 + i * 4;
        *slot = i32::from_le_bytes([frame[at], frame[at + 1], frame[at + 2], frame[at + 3]]);
    }
    out
}

/// The legend's own text frame: the box's inner rectangle, which the column
/// family, the area and the pie share.
const CHART_LEGEND_INNER: [u8; 32] = [
    0x02, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0xCB, 0xFF, 0xFF, 0xFF, 0x9B, 0xFF, 0xFF, 0xFF,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x30, 0x00, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00,
];

/// The scatter's legend text frame sits slightly higher than the column
/// family's: the legend's own box is the same one, only its text block moves.
const CHART_LEGEND_INNER_SCATTER: [u8; 32] = [
    0x02, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0xCB, 0xFF, 0xFF, 0xFF, 0xA7, 0xFF, 0xFF, 0xFF,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x30, 0x00, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00,
];
/// The records a charted sheet ends with (after the substream's `EOF`).
const CHART_SHEET_TAIL_1: [u8; 18] = [
    0xB6, 0x06, 0x00, 0x00, 0x00, 0x00, 0x40, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xEE, 0x13,
    0x00, 0x00,
];
const CHART_SHEET_TAIL_2: [u8; 16] = [
    0x8B, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xEA, 0x13,
];
const CHART_SHEET_TAIL_3: [u8; 15] = [
    0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
];
const CHART_SHEET_TAIL_4: [u8; 6] = [0x18, 0x00, 0x37, 0x00, 0x00, 0x00];
const CHART_SHEET_TAIL_5: [u8; 23] = [
    0x67, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x01, 0xFF,
    0xFF, 0xFF, 0xFF, 0x03, 0x44, 0x00, 0x00,
];

/// The chart substream, computed here (`docs/xls.md` §33): every record from
/// the substream `BOF` to its closing `EOF`, with the series, links, title and
/// axis values from `spec`, plus the records a charted sheet ends with after
/// the `EOF`.
fn chart_substream(spec: &ChartSpec<'_>, label_ifmt: Option<u16>) -> (Vec<u8>, Option<Vec<u8>>) {
    let inline = !spec.inline_values.is_empty();
    let mut all: Vec<&[f64]> = Vec::new();
    if inline {
        all.push(&spec.inline_values);
        all.extend(spec.inline_more.iter().map(|v| v.as_slice()));
    }
    let series_count = all.len().max(1);
    let count = if inline {
        all.iter().map(|s| s.len()).max().unwrap_or(0) as u16
    } else {
        spec.values.1.saturating_sub(spec.values.0) + 1
    };
    let category_count =
        if spec.inline_categories.is_empty() { count } else { spec.inline_categories.len() as u16 };
    let cached_categories = inline && !spec.inline_categories.is_empty();
    let scatter = matches!(spec.kind, ChartKind::Scatter);
    let line = matches!(spec.kind, ChartKind::Line | ChartKind::Radar);
    let mut out: Vec<u8> = Vec::with_capacity(1400);

    // The substream head: the sheet-level records, then the chart's own.
    rec(&mut out, 0x0809, &CHART_BOF);
    rec(&mut out, 0x0014, &[]);
    rec(&mut out, 0x0015, &[]);
    rec(&mut out, 0x0083, &[0, 0]);
    rec(&mut out, 0x0084, &[0, 0]);
    for (i, inches) in [0.7f64, 0.7, 0.75, 0.75].iter().enumerate() {
        rec(&mut out, 0x0026 + i as u16, &inches.to_le_bytes());
    }
    rec(&mut out, 0x00A1, &[
        0x00, 0x00, 0x12, 0x00, 0x01, 0x00, 0x01, 0x00, 0x01, 0x00, 0x04, 0x00, 0x00, 0x00, 0x00,
        0x00, 0x33, 0x33, 0x33, 0x33, 0x33, 0x33, 0xD3, 0x3F, 0x33, 0x33, 0x33, 0x33, 0x33, 0x33,
        0xD3, 0x3F, 0x0F, 0x00,
    ]);
    rec(&mut out, 0x0033, &[0x03, 0x00]);
    rec(&mut out, 0x0012, &[0, 0]);
    rec(&mut out, 0x00EC, &CHART_ESCHER);
    rec(&mut out, 0x1001, &[0, 0]);
    rec(&mut out, 0x1002, &if scatter { CHART_RECT_SCATTER } else { CHART_RECT });

    // The chart group's head: the default text with its font.
    rec(&mut out, 0x1033, &[]);
    rec(&mut out, 0x00A0, &[1, 0, 1, 0]);
    rec(&mut out, 0x1064, &[0, 0, 1, 0, 0, 0, 1, 0]);
    rec(&mut out, 0x1032, &[0, 0, 2, 0]);
    rec(&mut out, 0x1033, &[]);
    rec(&mut out, 0x1007, &CHART_TEXT_HEAD_A);
    rec(&mut out, 0x100A, &CHART_FONT_A);
    rec(&mut out, 0x1034, &[]);

    // One series group per series.
    for ordinal in 0..series_count {
        let name = if ordinal == 0 {
            spec.series
        } else {
            spec.extra_series_names.get(ordinal - 1).map_or("", String::as_str)
        };
        rec(&mut out, 0x1003, &{
            let mut head = [0u8; 12];
            // Byte 0 says what the series caches: `0x03` with the categories,
            // `0x01` values only — Excel reads cached labels as doubles when a
            // values-only series is followed by label records.
            head[0] = if cached_categories { 0x03 } else { 0x01 };
            head[2..4].copy_from_slice(&1u16.to_le_bytes());
            head[4..6].copy_from_slice(&category_count.to_le_bytes());
            head[6..8].copy_from_slice(&count.to_le_bytes());
            head[8..10].copy_from_slice(&1u16.to_le_bytes());
            head
        });
        rec(&mut out, 0x1033, &[]);
        // The label-format link (the "none" stub, or the real format).
        rec(&mut out, 0x1051, &chart_format_link(label_ifmt));
        rec(&mut out, 0x100D, &chart_text(name));
        rec(&mut out, 0x1051, &if inline {
            chart_inline_link(0x01, true)
        } else {
            chart_link(0x01, spec.values)
        });
        rec(&mut out, 0x1051, &if inline {
            chart_inline_link(0x02, cached_categories)
        } else if let Some(range) = spec.categories {
            chart_link(0x02, range)
        } else if matches!(spec.kind, ChartKind::Scatter) {
            // A scatter's category link is its X values; Excel only accepts a
            // real range there, so the plot runs against the values' own
            // cells when the caller gave no separate X column.
            chart_link(0x02, spec.values)
        } else {
            vec![2, 0, 0, 0, 0, 0, 0, 0]
        });
        rec(&mut out, 0x1051, &[3, 1, 0, 0, 0, 0, 0, 0]);
        rec(&mut out, 0x1006, &[0xFF, 0xFF, 0, 0, 0, 0, 0, 0]);
        rec(&mut out, 0x1033, &[]);
        rec(&mut out, 0x105F, &[0, 0]);
        rec(&mut out, 0x1007, &if line { CHART_TEXT_HEAD_LINE } else { CHART_TEXT_HEAD_B });
        rec(&mut out, 0x100A, &if scatter {
            CHART_FONT_B_SCATTER
        } else if line {
            CHART_FONT_LINE
        } else {
            CHART_FONT_B
        });
        rec(&mut out, 0x100B, &[0, 0]);
        // The series' own format blob: the line chart's template has none.
        if !matches!(spec.kind, ChartKind::Line) {
            rec(&mut out, 0x1066, &CHART_SERIES_FOPT);
        }
        rec(&mut out, 0x1009, &if scatter {
            CHART_AXES_INFO_SCATTER
        } else if line {
            CHART_AXES_INFO_LINE
        } else {
            CHART_AXES_INFO
        });
        // The data-label record belongs inside this block: Excel writes
        // `1009, 100C, 1034`, not `1009, 1034, 100C`.
        if spec.labels {
            rec(&mut out, 0x100C, &[1, 0]);
        }
        rec(&mut out, 0x1034, &[]);
        rec(&mut out, 0x1045, &[0, 0]);
        rec(&mut out, 0x1034, &[]);
    }
    rec(&mut out, 0x1044, &[0x1B, 0, 0, 0]);

    // The two frames above the axis groups. A pie legend shifts their insets,
    // and a scatter's two value axes sit their frames slightly closer.
    let pie = matches!(spec.kind, ChartKind::Pie | ChartKind::Doughnut);
    let inset: [u8; 8] = if scatter {
        [0xCB, 0xFF, 0xFF, 0xFF, 0xA7, 0xFF, 0xFF, 0xFF]
    } else if pie && spec.legend {
        [0xCB, 0xFF, 0xFF, 0xFF, 0x9B, 0xFF, 0xFF, 0xFF]
    } else {
        [0xCF, 0xFF, 0xFF, 0xFF, 0xB0, 0xFF, 0xFF, 0xFF]
    };
    for (i, tail) in
        [[0x30u8, 0x00, 0x08, 0x00, 0, 0, 0, 0], [0xB1, 0x00, 0x08, 0x00, 0, 0, 0, 0]]
            .into_iter()
            .enumerate()
    {
        // The scatter numbers its two frames 2 and 3; every other kind 2 and 2.
        rec(&mut out, 0x1024, &[if scatter && i == 1 { 3 } else { 2 }, 0]);
        rec(&mut out, 0x1025, &{
            let mut frame = CHART_FRAME_TOP;
            frame[8..16].copy_from_slice(&inset);
            frame[24..32].copy_from_slice(&tail);
            frame
        });
        rec(&mut out, 0x1033, &[]);
        rec(&mut out, 0x104F, &[2, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        rec(&mut out, 0x1026, &0x16u16.to_le_bytes());
        rec(&mut out, 0x1051, &chart_format_link(label_ifmt));
        rec(&mut out, 0x1034, &[]);
    }
    rec(&mut out, 0x1046, &[1, 0]);
    // The chart-area and title frames: a pie's legend takes a corner bite out
    // of them, so the pie carries its own pair per case; the scatter's two
    // value axes give it its own pair.
    let area_frame: [u8; 18] = if scatter {
        if spec.legend { CHART_AREA_FRAME_SCATTER_LEGEND } else { CHART_AREA_FRAME_SCATTER }
    } else if pie {
        if spec.legend {
            [
                0x00, 0x00, 0x30, 0x04, 0x00, 0x00, 0xDD, 0x03, 0x00, 0x00, 0xB2, 0x05, 0x00, 0x00,
                0xEE, 0x0A, 0x00, 0x00,
            ]
        } else {
            [
                0x00, 0x00, 0x1C, 0x04, 0x00, 0x00, 0x0E, 0x03, 0x00, 0x00, 0x57, 0x07, 0x00, 0x00,
                0xE9, 0x0B, 0x00, 0x00,
            ]
        }
    } else {
        CHART_AREA_FRAME
    };
    rec(&mut out, 0x1041, &area_frame);

    // The chart title's frame with its text, then the axes (unless a pie).
    let with_axes = !pie;
    rec(&mut out, 0x1033, &[]);
    rec(&mut out, 0x104F, &if scatter {
        if spec.legend { CHART_TITLE_FRAME_SCATTER_LEGEND } else { CHART_TITLE_FRAME_SCATTER }
    } else if pie {
        if spec.legend {
            [
                0x02, 0x00, 0x02, 0x00, 0x32, 0x04, 0x00, 0x00, 0xDC, 0x03, 0x00, 0x00, 0xB4, 0x05,
                0x00, 0x00, 0xF2, 0x0A, 0x00, 0x00,
            ]
        } else {
            [
                0x02, 0x00, 0x02, 0x00, 0x1B, 0x04, 0x00, 0x00, 0x0C, 0x03, 0x00, 0x00, 0x5C, 0x07,
                0x00, 0x00, 0xED, 0x0B, 0x00, 0x00,
            ]
        }
    } else {
        CHART_TITLE_FRAME
    });
    if with_axes {
        // One axis block: the `0x101D` marker, the scale/format head (the
        // category axes of the column family carry `0x1020`+`0x1062` instead
        // of a `0x101F` scale), then the tick formats. A block carries two
        // text styles except for the first axis of a column-family chart and
        // of a scatter.
        let axis_block = |out: &mut Vec<u8>, which: u8, category: bool, two_styles: bool| {
            let mut marker = [0u8; 18];
            marker[0] = which;
            rec(out, 0x101D, &marker);
            rec(out, 0x1033, &[]);
            if category {
                rec(out, 0x1020, &CHART_CAT_AXIS_HEAD);
                rec(out, 0x1062, &CHART_CAT_AXIS_MID);
                rec(out, 0x101E, &CHART_AXIS_FORMAT);
            } else {
                rec(out, 0x101F, &match spec.axis {
                    Some((min, max, major)) if which == 1 => {
                        let mut axis = CHART_VALUE_AXIS;
                        axis[0..8].copy_from_slice(&min.to_le_bytes());
                        axis[8..16].copy_from_slice(&max.to_le_bytes());
                        axis[16..24].copy_from_slice(&major.to_le_bytes());
                        let flags = u16::from_le_bytes([axis[40], axis[41]]) & !0x0007;
                        axis[40..42].copy_from_slice(&flags.to_le_bytes());
                        axis
                    }
                    _ => CHART_VALUE_AXIS,
                });
                rec(out, 0x101E, &CHART_AXIS_TICKS);
            }
            rec(out, 0x1026, &0x16u16.to_le_bytes());
            rec(out, 0x1021, &[0, 0]);
            rec(out, 0x1007, &CHART_TEXT_HEAD_C);
            if two_styles {
                rec(out, 0x1021, &[1, 0]);
                rec(out, 0x1007, &CHART_TEXT_HEAD_A);
            }
            rec(out, 0x1034, &[]);
        };
        let radar = matches!(spec.kind, ChartKind::Radar);
        let scatter = matches!(spec.kind, ChartKind::Scatter);
        if !scatter {
            // The category axis; the radar gives it two text styles.
            axis_block(&mut out, 0, true, radar);
        } else {
            // A scatter's first value axis carries one text style.
            axis_block(&mut out, 0, false, false);
        }
        // The value axis: two text styles for every kind that has axes.
        axis_block(&mut out, 1, false, true);
        rec(&mut out, 0x1035, &[]);
    }
    rec(&mut out, 0x1032, &[0, 0, 3, 0]);
    rec(&mut out, 0x1033, &[]);
    rec(&mut out, 0x1007, &CHART_TEXT_HEAD_B);
    // The scatter's final style reuses the chart head's font.
    rec(&mut out, 0x100A, &if scatter { CHART_FONT_A } else { CHART_FONT_C });
    rec(&mut out, 0x1034, &[]);

    // Every kind carries a `0x1014` block before the type record; the pie
    // family's has its vary-colours flag set.
    {
        let mut block = [0u8; 20];
        if pie {
            block[16..20].copy_from_slice(&1u32.to_le_bytes());
        }
        rec(&mut out, 0x1014, &block);
    }
    rec(&mut out, 0x1033, &[]);
    match spec.kind {
        ChartKind::Column | ChartKind::Other => {
            rec(&mut out, 0x1017, &[0, 0, 0x96, 0, 0, 0]);
        }
        // A bar is the same `BarChart` record with `fTranspose` set.
        ChartKind::Bar => rec(&mut out, 0x1017, &[0, 0, 0x96, 0, 1, 0]),
        ChartKind::Line => rec(&mut out, 0x1018, &[0, 0]),
        ChartKind::Area => rec(&mut out, 0x101A, &[0, 0]),
        ChartKind::Scatter => rec(&mut out, 0x101B, &[0x64, 0, 1, 0, 0, 0]),
        ChartKind::Radar => rec(&mut out, 0x103E, &[0, 0, 0, 0]),
        ChartKind::Pie => rec(&mut out, 0x1019, &[0, 0, 0, 0, 0, 0]),
        ChartKind::Doughnut => rec(&mut out, 0x1019, &[0, 0, 0x32, 0, 0, 0]),
    }
    rec(&mut out, 0x1022, &CHART_TYPE_LINE);
    if matches!(spec.kind, ChartKind::Area) {
        rec(&mut out, 0x086B, &CHART_AREA_EXTRA);
    }
    if spec.legend {
        // The legend's rectangle, its frame and the record naming the preset
        // position: the column family puts it on the right, a pie or doughnut
        // in the corner, unless the spec says otherwise.
        let position = spec.legend_position.unwrap_or(if pie {
            LegendPos::Corner
        } else {
            LegendPos::Right
        });
        let (rect, frame, position_record) =
            chart_legend(spec, position, chart_area_rect(&area_frame));
        let inner = if scatter {
            CHART_LEGEND_INNER_SCATTER
        } else {
            CHART_LEGEND_INNER
        };
        rec(&mut out, 0x1015, &rect);
        rec(&mut out, 0x1033, &[]);
        rec(&mut out, 0x104F, &frame);
        rec(&mut out, 0x1025, &inner);
        rec(&mut out, 0x1033, &[]);
        rec(&mut out, 0x104F, &[2, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        rec(&mut out, 0x1026, &0x16u16.to_le_bytes());
        rec(&mut out, 0x1051, &chart_format_link(label_ifmt));
        rec(&mut out, 0x1034, &[]);
        rec(&mut out, 0x1032, &[0, 0, 2, 0]);
        rec(&mut out, 0x089D, &position_record);
        rec(&mut out, 0x1033, &[]);
        rec(&mut out, 0x1007, &CHART_TEXT_HEAD_B);
        rec(&mut out, 0x100A, &CHART_FONT_C);
        rec(&mut out, 0x1034, &[]);
        rec(&mut out, 0x1034, &[]);
    }
    rec(&mut out, 0x1034, &[]);
    rec(&mut out, 0x1034, &[]);

    // The plot area and the chart title. The pie's plot rectangle shifts when
    // a legend shares the space, exactly as the column family's does.
    let plot_frame = match (pie, spec.legend) {
        (true, true) => [0x02u8, 0x02, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x37, 0x05, 0x00, 0x00,
            0x38, 0x00, 0x00, 0x00, 0x26, 0x05, 0x00, 0x00, 0x78, 0x03, 0x00, 0x00, 0x00, 0x00,
            0x08, 0x00, 0x0A, 0x00, 0x00, 0x00],
        _ if scatter => CHART_PLOT_FRAME_SCATTER,
        _ if spec.legend => CHART_PLOT_FRAME_LEGEND,
        _ => CHART_PLOT_FRAME,
    };
    rec(&mut out, 0x1025, &plot_frame);
    rec(&mut out, 0x1033, &[]);
    rec(&mut out, 0x104F, &match (pie, spec.legend) {
        (true, true) => [
            0x02, 0x00, 0x02, 0x00, 0xFA, 0xFF, 0xFF, 0xFF, 0xEA, 0xFF, 0xFF, 0xFF, 0xE1, 0x00,
            0x00, 0x00, 0x4F, 0x00, 0x00, 0x00,
        ],
        _ if scatter => CHART_TITLE_FRAME_2_SCATTER,
        _ if spec.legend => CHART_TITLE_FRAME_LEGEND,
        _ => CHART_TITLE_FRAME_2,
    });
    rec(&mut out, 0x1026, &0x17u16.to_le_bytes());
    rec(&mut out, 0x1051, &chart_format_link(label_ifmt));
    rec(&mut out, 0x100D, &chart_text(spec.title));
    rec(&mut out, 0x1032, &[0, 0, 3, 0]);
    rec(&mut out, 0x1033, &[]);
    rec(&mut out, 0x1007, &CHART_TEXT_HEAD_B);
    rec(&mut out, 0x100A, &CHART_FONT_C);
    rec(&mut out, 0x1034, &[]);
    rec(&mut out, 0x1027, &[1, 0, 0, 0, 0, 0]);
    rec(&mut out, 0x1034, &[]);
    // The data labels' own text block: every chart that asks for labels keeps
    // one of these empty frames, whose number-format link Excel reads for the
    // labels themselves.
    if spec.labels {
        rec(&mut out, 0x1025, &CHART_LABELS_FRAME);
        rec(&mut out, 0x1033, &[]);
        rec(&mut out, 0x104F, &[2, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        rec(&mut out, 0x1026, &0x16u16.to_le_bytes());
        rec(&mut out, 0x1051, &chart_format_link(label_ifmt));
        rec(&mut out, 0x1027, &[4, 0, 0, 0, 0xFF, 0xFF]);
    }
    rec(&mut out, 0x1034, &[]);
    // The labels frame opened its own group, so it takes one more closing
    // `End` than the plain chart's plot.
    if spec.labels {
        rec(&mut out, 0x1034, &[]);
    }

    // The literal-data group: the real cache for inline series, the stub with
    // the point count otherwise.
    rec(&mut out, 0x0200, &if inline {
        chart_inline_header_series(count as usize, series_count)
    } else {
        let mut header = vec![0u8; 14];
        header[4..8].copy_from_slice(&(count as u32).to_le_bytes());
        header[10..12].copy_from_slice(&1u16.to_le_bytes());
        header
    });
    if inline {
        out.extend_from_slice(&chart_inline_blocks_series(&spec.inline_categories, &all));
    }
    rec(&mut out, 0x1065, &[2, 0]);
    rec(&mut out, 0x1065, &[1, 0]);
    rec(&mut out, 0x1065, &[3, 0]);
    rec(&mut out, 0x000A, &[]);

    // The records a charted sheet ends with — the caller writes them after
    // the sheet's other trailing records, once for the whole sheet.
    let mut tail = Vec::new();
    rec(&mut tail, 0x023E, &CHART_SHEET_TAIL_1);
    rec(&mut tail, 0x088B, &CHART_SHEET_TAIL_2);
    rec(&mut tail, 0x001D, &CHART_SHEET_TAIL_3);
    rec(&mut tail, 0x00EF, &CHART_SHEET_TAIL_4);
    rec(&mut tail, 0x0867, &CHART_SHEET_TAIL_5);
    rec(&mut tail, 0x000A, &[]);
    (out, Some(tail))
}

/// The `SpContainer` of one chart frame, computed here: `F00A` with
/// `msoChart`, the six-property `F00B`, the anchor in `F010` and the empty
/// `F011`. The frame lives in the sheet's one drawing, next to every other
/// shape, so it needs its own id.
fn chart_frame(spec: &ChartSpec<'_>, spid: u32) -> Vec<u8> {
    let mut sp = Vec::new();
    // `F00A`: inst 0xC9 = msoChart.
    sp.extend_from_slice(&[0x92u8, 0x0C, 0x0A, 0xF0]);
    sp.extend_from_slice(&8u32.to_le_bytes());
    sp.extend_from_slice(&spid.to_le_bytes());
    sp.extend_from_slice(&[0x00u8, 0x0A, 0x00, 0x00]); // flags + unused
    // `F00B`: six properties plus the ten-byte name the `0xC380` complex
    // entry points at (bit 15 set); ours, not the donor's.
    sp.extend_from_slice(&[0x63u8, 0x00, 0x0B, 0xF0]);
    sp.extend_from_slice(&46u32.to_le_bytes());
    let prop = |sp: &mut Vec<u8>, pid: u16, value: u32| {
        sp.extend_from_slice(&pid.to_le_bytes());
        sp.extend_from_slice(&value.to_le_bytes());
    };
    prop(&mut sp, 0x007F, 0x0104_0104);
    prop(&mut sp, 0x00BF, 0x0008_0008);
    prop(&mut sp, 0x0181, 0x0800_004E);
    prop(&mut sp, 0x01BF, 0x0010_0010);
    prop(&mut sp, 0xC380, 0x0A);
    prop(&mut sp, 0x03BF, 0x0002_0000);
    sp.extend_from_slice(&[0x6Fu8, 0x00, 0x62, 0x00, 0x6A, 0x00, 0x31,
        0x00, 0x00, 0x00]); // "obj1" (ours)
    // `F010`: the two-cell anchor; the chart moves and sizes with the cells.
    sp.extend_from_slice(&[0x00u8, 0x00, 0x10, 0xF0]);
    sp.extend_from_slice(&18u32.to_le_bytes());
    for value in [
        0u16,                          // flags: move and size with cells
        spec.at.1,                     // colL
        0,                             // dxL
        spec.at.0,                     // rwT
        0,                             // dyT
        spec.at.1 + spec.span.0,       // colR
        0,                             // dxR
        spec.at.0 + spec.span.1,       // rwB
        0,                             // dyB
    ] {
        sp.extend_from_slice(&value.to_le_bytes());
    }
    // `F011`: empty client data.
    sp.extend_from_slice(&[0x00u8, 0x00, 0x11, 0xF0]);
    sp.extend_from_slice(&0u32.to_le_bytes());
    let mut out = Vec::new();
    out.extend_from_slice(&[0x0Fu8, 0x00, 0x04, 0xF0]);
    out.extend_from_slice(&(sp.len() as u32).to_le_bytes());
    out.extend_from_slice(&sp);
    out
}

/// `Dv`: the option word, four strings, two bounds and one range.
fn write_validation(out: &mut Vec<u8>, rule: &ValidationSpec<'_>) {
    let mut flags = rule.kind.code() | rule.error_style.code() << 4;
    if matches!(rule.formula1, Some(Rule::List(_))) {
        flags |= 1 << 7; // fStrLookup: the list is a literal string
    }
    if rule.allow_blank {
        flags |= 1 << 8;
    }
    if !rule.show_dropdown {
        flags |= 1 << 9;
    }
    flags |= 1 << 18 | 1 << 19; // show the prompt and the error box
    flags |= rule.operator.code() << 20;
    let mut p = flags.to_le_bytes().to_vec();
    for text in [rule.prompt_title, rule.error_title, rule.prompt, rule.error] {
        push_xl_string(&mut p, text);
    }
    push_dv_formula(&mut p, rule.formula1, rule.first);
    push_dv_formula(&mut p, rule.formula2, rule.first);
    // sqref: one range, `(rwFirst, rwLast, colFirst, colLast)`.
    p.extend_from_slice(&1u16.to_le_bytes());
    p.extend_from_slice(&rule.first.0.to_le_bytes());
    p.extend_from_slice(&rule.last.0.to_le_bytes());
    p.extend_from_slice(&rule.first.1.to_le_bytes());
    p.extend_from_slice(&rule.last.1.to_le_bytes());
    rec(out, REC_DV_WRITE, &p);
}

/// `XLUnicodeString`: `cch`, a flag byte, then the characters. Excel writes an
/// empty string as one NUL character, so we do too.
fn push_xl_string(out: &mut Vec<u8>, text: &str) {
    if text.is_empty() {
        out.extend_from_slice(&1u16.to_le_bytes());
        out.push(0);
        out.push(0);
        return;
    }
    let wide = !text.is_ascii();
    out.extend_from_slice(&(text.chars().count() as u16).to_le_bytes());
    out.push(u8::from(wide));
    if wide {
        for unit in text.encode_utf16() {
            out.extend_from_slice(&unit.to_le_bytes());
        }
    } else {
        out.extend_from_slice(text.as_bytes());
    }
}

/// `DVParsedFormula`: `cce`, two unused bytes (Excel leaves garbage there, we
/// write zeros), then the token stream.
fn push_dv_formula(out: &mut Vec<u8>, rule: Option<Rule<'_>>, anchor: (u16, u16)) {
    let rgce = match rule {
        Some(Rule::List(choices)) => {
            // A list is one string constant, choices NUL-separated and the
            // whole thing wrapped in the formula's own quotes.
            let joined = format!("\"{}\"", choices.join("\u{0}"));
            let wide = !joined.is_ascii();
            let mut rgce = vec![0x17u8];
            rgce.push(joined.chars().count() as u8);
            rgce.push(u8::from(wide));
            if wide {
                for unit in joined.encode_utf16() {
                    rgce.extend_from_slice(&unit.to_le_bytes());
                }
            } else {
                rgce.extend_from_slice(joined.as_bytes());
            }
            rgce
        }
        Some(Rule::Formula(text)) => relative_rgce(text, anchor),
        None => Vec::new(),
    };
    out.extend_from_slice(&(rgce.len() as u16).to_le_bytes());
    out.extend_from_slice(&0u16.to_le_bytes());
    out.extend_from_slice(&rgce);
}

/// A `Dv` bound is evaluated relative to the validated cell, so a plain
/// `ptgRef`/`ptgArea` (`D1:D3`) must be stored as the `N` variant with offsets
/// (`docs/xls.md` section 22.3).
fn relative_rgce(text: &str, anchor: (u16, u16)) -> Vec<u8> {
    let rgce = crate::compile::compile(text).unwrap_or_default();
    let row_off = |row: u16| -> u16 { (row as i32 - anchor.0 as i32) as i16 as u16 };
    let col_off = |col: u16| -> u16 { ((col & 0xFF) as i32 - anchor.1 as i32) as i8 as u16 };
    let mut out = rgce.clone();
    match rgce.first().copied() {
        // `ptgRef` (row, col) → `ptgRefN` (row offset, col offset | flags).
        Some(kind @ (0x24 | 0x44 | 0x64)) if rgce.len() == 5 => {
            let row = u16::from_le_bytes([rgce[1], rgce[2]]);
            let col = u16::from_le_bytes([rgce[3], rgce[4]]);
            out[0] = kind | 0x08;
            out[1..3].copy_from_slice(&row_off(row).to_le_bytes());
            out[3..5].copy_from_slice(&(col_off(col) | 0xC000).to_le_bytes());
        }
        // `ptgArea` (rwFirst, rwLast, colFirst, colLast) → `ptgAreaN`.
        Some(kind @ (0x25 | 0x45 | 0x65)) if rgce.len() == 9 => {
            let rw_first = u16::from_le_bytes([rgce[1], rgce[2]]);
            let rw_last = u16::from_le_bytes([rgce[3], rgce[4]]);
            let col_first = u16::from_le_bytes([rgce[5], rgce[6]]);
            let col_last = u16::from_le_bytes([rgce[7], rgce[8]]);
            out[0] = kind | 0x08;
            out[1..3].copy_from_slice(&row_off(rw_first).to_le_bytes());
            out[3..5].copy_from_slice(&row_off(rw_last).to_le_bytes());
            // The relative flags of the whole range live in `colFirst`.
            out[5..7].copy_from_slice(&(col_off(col_first) | 0xC000).to_le_bytes());
            out[7..9].copy_from_slice(&(col_off(col_last) | 0xC000).to_le_bytes());
        }
        _ => {}
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn writes_a_workbook_the_reader_accepts() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("写出的单元格".into()), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Number(1234.5), runs: None },
            Cell { row: 2, col: 0, xf: 0, value: CellValue::Bool(true), runs: None },
            Cell { row: 3, col: 0, xf: 0, value: CellValue::Bool(false), runs: None },
        ];
        let bytes = write_minimal("Sheet1", &cells);
        let wb = crate::parse(&bytes).unwrap();
        assert_eq!(wb.sheets.len(), 1);
        assert_eq!(wb.sheets[0].name, "Sheet1");
        let s = &wb.sheets[0];
        assert_eq!(s.cells.len(), 4);
        assert!(matches!(&s.cells[0].value, CellValue::Text(t) if t == "写出的单元格"));
        assert!(matches!(s.cells[1].value, CellValue::Number(n) if (n - 1234.5).abs() < 1e-9));
        assert!(matches!(s.cells[2].value, CellValue::Bool(true)));
        assert!(matches!(s.cells[3].value, CellValue::Bool(false)));
    }

    #[test]
    fn texts_are_deduplicated_in_the_sst() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("same".into()), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("same".into()), runs: None },
            Cell { row: 2, col: 0, xf: 0, value: CellValue::Text("other".into()), runs: None },
        ];
        let bytes = write_minimal("S", &cells);
        let wb = crate::parse(&bytes).unwrap();
        assert_eq!(wb.sst.len(), 2, "two unique strings");
        assert_eq!(wb.sheets[0].cells.len(), 3);
    }

    #[test]
    fn writes_custom_number_formats() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(45356.0), runs: None },
            Cell { row: 1, col: 0, xf: 1, value: CellValue::Number(0.25), runs: None },
            Cell { row: 2, col: 0, xf: 9, value: CellValue::Number(1234.5), runs: None },
        ];
        let bytes = write_with_formats("Fmt", &cells, &["yyyy-mm-dd", "0.00%"]);
        let wb = crate::parse(&bytes).unwrap();
        let sheet = &wb.sheets[0];
        assert_eq!(sheet.cells.len(), 3);
        assert_eq!(wb.cell_text(&sheet.cells[0]), "2024-03-05");
        assert_eq!(wb.cell_text(&sheet.cells[1]), "25.00%");
        // an `xf` past the end of `formats` falls back to the default XF (General)
        assert_eq!(wb.cell_text(&sheet.cells[2]), "1234.5");
        assert_eq!(wb.format_code(sheet.cells[0].xf), Some("yyyy-mm-dd"));
    }

    #[test]
    fn writes_real_formulas() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(10.0), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Number(20.0), runs: None },
            Cell {
                row: 2,
                col: 0,
                xf: 0,
                value: CellValue::Formula {
                    cached: CachedValue::Number(30.0),
                    rgce: Vec::new(),
                    text: "SUM(A1:A2)".into(),
                }, runs: None },
            Cell {
                row: 3,
                col: 0,
                xf: 0,
                value: CellValue::Formula {
                    cached: CachedValue::Number(200.0),
                    rgce: Vec::new(),
                    text: "A1*A2".into(),
                }, runs: None },
        ];
        let bytes = write_minimal("F", &cells);
        let wb = crate::parse(&bytes).unwrap();
        let s = &wb.sheets[0];
        assert_eq!(s.cells.len(), 4);
        assert_eq!(wb.formula_text(&s.cells[2]), Some("SUM(A1:A2)"));
        assert_eq!(wb.formula_text(&s.cells[3]), Some("A1*A2"));
        assert_eq!(wb.cell_text(&s.cells[3]), "=A1*A2");
        // The cached value survives the round trip as well.
        match &s.cells[3].value {
            CellValue::Formula { cached, .. } => {
                assert!(matches!(cached, CachedValue::Number(n) if (*n - 200.0).abs() < 1e-9))
            }
            other => panic!("expected a formula, got {other:?}"),
        }
    }

    /// Excel ignores a cell XF's `ifmt` when the XF claims `fStyle` (bit 2): it
    /// treats the record as a style definition instead. Our first version set the
    /// bit and every number came out as "General".
    #[test]
    fn cell_xfs_do_not_claim_fstyle() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let bytes = write_with_formats("F", &cells, &["0.00"]);
        let wb = crate::parse(&bytes).unwrap();
        // 16 default XFs + one per format; the last one is what a formatted cell uses.
        let last = *wb.xfs.last().unwrap();
        assert_eq!(last.ifmt, FIRST_CUSTOM_IFMT);
        // XF 0 is the style XF, so it keeps fStyle; every other XF must not.
        for (i, xf) in wb.xfs.iter().enumerate().skip(1) {
            assert_eq!(xf.ifmt, if i == 16 { FIRST_CUSTOM_IFMT } else { 0 });
        }
    }

    /// `FORMAT` must appear before the `XF` that points at it — Excel resolves
    /// `ifmt` while reading and falls back to General otherwise.
    #[test]
    fn formats_precede_the_xfs_that_use_them() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let bytes = write_with_formats("F", &cells, &["0.00"]);
        let stream = office_cfb::Cfb::parse(bytes).unwrap().stream("Workbook").unwrap().to_vec();
        let fmt_at = stream
            .windows(2)
            .position(|w| w == [0x1E, 0x04])
            .expect("FORMAT record");
        let xf_at = stream
            .windows(2)
            .position(|w| w == [0xE0, 0x00])
            .expect("XF record");
        assert!(fmt_at < xf_at, "FORMAT at {fmt_at} must come before XF at {xf_at}");
    }
}

#[cfg(test)]
mod layout_tests {
    use super::*;

    fn cells() -> Vec<Cell> {
        vec![
            Cell { row: 0, col: 0, xf: 15, value: CellValue::Text("title".into()), runs: None },
            Cell { row: 2, col: 0, xf: 15, value: CellValue::Text("left".into()), runs: None },
            Cell { row: 2, col: 2, xf: 15, value: CellValue::Number(42.0), runs: None },
        ]
    }

    #[test]
    fn layout_round_trips_through_the_reader() {
        let layout = Layout::default()
            .merge(0, 0, 0, 2)
            .merge(1, 2, 1, 1)
            .column(0, 20.0)
            .column(2, 30.0)
            .row(0, 40.0)
            .row(2, 22.5)
            .freeze(1, 1);
        let bytes = write_with_layout("Layout", &cells(), &[], &layout);
        let wb = crate::parse(&bytes).expect("parse back");
        let f = &wb.sheets[0].furniture;
        assert_eq!(f.merged, vec![(0, 0, 0, 2), (1, 2, 1, 1)]);
        // coldx = width * 256 + 184, measured against Excel's read-back.
        assert_eq!(f.columns, vec![(0, 5304), (2, 7864)]);
        // miyRw = height * 20 twips.
        assert_eq!(f.rows, vec![(0, 800), (2, 450)]);
        assert_eq!(f.frozen, Some((1, 1)));
    }

    #[test]
    fn the_password_hash_matches_excel() {
        // Measured: Excel 2016 protecting a sheet with "abc" writes 0xCC1A.
        assert_eq!(excel_password_hash("abc"), 0xCC1A);
        assert_eq!(excel_password_hash(""), 0);
    }

    #[test]
    fn protection_round_trips() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("locked".into()), runs: None },
            Cell { row: 1, col: 0, xf: 1, value: CellValue::Text("open".into()), runs: None },
        ];
        let xfs = [XfSpec::plain(), XfSpec::plain().unlocked()];
        let sheet = SheetData::new("Guard", &cells)
            .with_xfs(&xfs)
            .with_protection("secret");
        let bytes = write_workbook(&[sheet]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert!(wb.sheets[0].protected);
        assert_eq!(wb.sheets[0].password_hash, Some(excel_password_hash("secret")));
        // An unprotected sheet keeps both fields clear.
        let plain = SheetData::new("Open", &cells);
        let wb = crate::parse(&write_workbook(&[plain])).expect("parse back");
        assert!(!wb.sheets[0].protected);
        assert_eq!(wb.sheets[0].password_hash, None);
    }

    #[test]
    fn hidden_rows_and_columns_round_trip() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("x".into()), runs: None }];
        let layout = Layout::default().column(1, 12.0).hide_column(1).hide_column(3).hide_row(1);
        let bytes = write_with_layout("Hidden", &cells, &[], &layout);
        let wb = crate::parse(&bytes).expect("parse back");
        let furniture = &wb.sheets[0].furniture;
        assert_eq!(furniture.hidden_columns, vec![1, 3]);
        assert_eq!(furniture.hidden_rows, vec![1]);
        // The sized-and-hidden column keeps its width.
        let width = furniture.columns.iter().find(|(col, _)| *col == 1).map(|(_, dx)| *dx);
        assert_eq!(width, Some(coldx(12.0)));
        // The hidden row got a record even though it has no height of its own.
        assert!(furniture.rows.iter().any(|(row, _)| *row == 1));
    }

    #[test]
    fn outline_levels_round_trip() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let layout = Layout::default()
            .group_rows(1, 3, 1)
            .group_rows(2, 3, 2)
            .collapse_row(4)
            .group_columns(1, 2, 1);
        let bytes = write_with_layout("Outline", &cells, &[], &layout);
        let wb = crate::parse(&bytes).expect("parse back");
        let f = &wb.sheets[0].furniture;
        assert_eq!(
            f.outlined_rows,
            vec![(1, 1, false), (2, 2, false), (3, 2, false), (4, 0, true)]
        );
        assert_eq!(f.outlined_columns, vec![(1, 1, false), (2, 1, false)]);
        // Every outlined row needs a `ROW` record of its own; without a height
        // it carries the default one, which is why the reader lists it.
        assert_eq!(f.rows.iter().map(|(row, _)| *row).collect::<Vec<_>>(), vec![1, 2, 3, 4]);
        assert_eq!(f.rows[0].1, miyrw(15.0));
    }

    #[test]
    fn the_sheet_view_round_trips() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("x".into()), runs: None }];
        let layout = Layout::default()
            .gridlines(false)
            .headings(false)
            .outline_symbols(false)
            .zoom(125);
        let bytes = write_with_layout("View", &cells, &[], &layout);
        let wb = crate::parse(&bytes).expect("parse back");
        let f = &wb.sheets[0].furniture;
        assert!(!f.gridlines);
        assert!(!f.headings);
        assert!(!f.outline_symbols);
        assert_eq!(f.zoom, 125);
        // `Scl` repeats the zoom as a fraction.
        assert!(bytes.windows(4).any(|w| w == [0xA0, 0x00, 0x04, 0x00]));
    }

    #[test]
    fn a_plain_workbook_has_no_furniture() {
        let bytes = write_minimal("Plain", &cells());
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].furniture, crate::Furniture::default());
    }
}

#[cfg(test)]
mod sheets_tests {
    use super::*;

    fn text(row: u16, s: &str) -> Cell {
        Cell { row, col: 0, xf: 0, value: CellValue::Text(s.into()), runs: None }
    }

    #[test]
    fn writes_every_sheet() {
        let a = [text(0, "first"), text(1, "shared")];
        let b = [text(0, "shared"), text(1, "second")];
        let bytes = write_workbook(&[SheetData::new("One", &a), SheetData::new("Two", &b)]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets.len(), 2);
        assert_eq!(wb.sheets[0].name, "One");
        assert_eq!(wb.sheets[1].name, "Two");
        assert_eq!(wb.cell_text(&wb.sheets[0].cells[0]), "first");
        assert_eq!(wb.cell_text(&wb.sheets[1].cells[1]), "second");
        // Both sheets index one shared string table.
        assert_eq!(wb.sst.len(), 3, "{:?}", wb.sst);
    }

    #[test]
    fn each_sheet_keeps_its_own_number_formats() {
        const DATES: &[&str] = &["yyyy-mm-dd"];
        const PCT: &[&str] = &["0.00%"];
        let dates = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(45356.0), runs: None }];
        let pct = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(0.25), runs: None }];
        let bytes = write_workbook(&[
            SheetData::new("Dates", &dates).with_formats(DATES),
            SheetData::new("Pct", &pct).with_formats(PCT),
        ]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.cell_text(&wb.sheets[0].cells[0]), "2024-03-05");
        assert_eq!(wb.cell_text(&wb.sheets[1].cells[0]), "25.00%");
        // `xf` indexes the sheet's own `formats`, not a workbook-wide table.
        assert_eq!(wb.format_code(wb.sheets[0].cells[0].xf), Some("yyyy-mm-dd"));
        assert_eq!(wb.format_code(wb.sheets[1].cells[0].xf), Some("0.00%"));
    }

    #[test]
    fn furniture_belongs_to_its_sheet() {
        let a = [text(0, "wide")];
        let b = [text(0, "narrow")];
        let bytes = write_workbook(&[
            SheetData::new("Wide", &a)
                .with_layout(Layout::default().column(0, 24.0).freeze(0, 1)),
            SheetData::new("Narrow", &b),
        ]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].furniture.columns, vec![(0, 6328)]);
        assert_eq!(wb.sheets[0].furniture.frozen, Some((0, 1)));
        assert_eq!(wb.sheets[1].furniture, crate::Furniture::default());
    }

    #[test]
    fn a_single_sheet_workbook_matches_write_minimal() {
        let cells = [text(0, "same")];
        let one = write_workbook(&[SheetData::new("Sheet1", &cells)]);
        let direct = write_minimal("Sheet1", &cells);
        assert_eq!(one, direct, "the one-sheet path must stay byte-identical");
    }
}

#[cfg(test)]
mod tab_tests {
    use super::*;

    fn one_cell(text: &str) -> Vec<Cell> {
        vec![Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text(text.into()),
            runs: None,
        }]
    }

    #[test]
    fn a_tab_colour_round_trips_through_the_reader() {
        let plain = one_cell("plain");
        let red = one_cell("red");
        let odd = one_cell("odd");
        let bytes = write_workbook(&[
            SheetData::new("Plain", &plain),
            SheetData::new("Red", &red).with_tab_colour((0xFF, 0x00, 0x00)),
            SheetData::new("Odd", &odd).with_tab_colour((0x12, 0x34, 0x56)),
        ]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].tab_colour, None, "an unpainted tab stays unpainted");
        assert_eq!(wb.sheets[1].tab_colour, Some((0xFF, 0x00, 0x00)));
        assert_eq!(wb.sheets[2].tab_colour, Some((0x12, 0x34, 0x56)));
    }

    /// The colour is a 16-byte `Color` (`02 00 00 00` + RGB + alpha) inside a
    /// 40-byte `SHEETLAYOUT`, not a palette index: Excel has no palette entry
    /// for `#123456` and still paints the tab with it (docs/xls.md §37).
    #[test]
    fn the_tab_colour_is_not_a_palette_index() {
        let cells = one_cell("odd");
        let bytes =
            write_workbook(&[SheetData::new("Odd", &cells).with_tab_colour((0x12, 0x34, 0x56))]);
        let mut out = Vec::new();
        write_sheet_layout(&mut out, (0x12, 0x34, 0x56));
        assert_eq!(out.len(), 44, "4-byte header + a 40-byte body");
        assert_eq!(&out[..4], &[0x62, 0x08, 0x28, 0x00]);
        assert_eq!(&out[4 + 24..4 + 32], &[0x02, 0, 0, 0, 0x12, 0x34, 0x56, 0xFF]);
        assert!(bytes.windows(4).any(|w| w == [0x62, 0x08, 0x28, 0x00]));
    }
}

#[cfg(test)]
mod style_tests {
    use super::*;
    use crate::chart::REC_VALUE_AXIS;

    #[test]
    fn rich_runs_land_in_the_shared_string() {
        // Two fonts inside one string: the run table is `(ich, ifnt)` pairs, and
        // the font they name has to be found again on the way back
        // (`docs/xls.md` §36).
        let plain = crate::Font::default_face();
        let bold = crate::Font { bold: true, ..plain.clone() };
        let cells = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("plain BOLD tail".into()),
            runs: Some(vec![(6, bold), (10, plain.clone())]),
        }];
        let bytes = write_workbook(&[SheetData::new("S", &cells)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let ichs: Vec<u16> = wb.sst_runs[0].iter().map(|(ich, _)| *ich).collect();
        assert_eq!(ichs, vec![6, 10]);
        let runs = wb.sheets[0].cells[0].runs.as_ref().expect("runs read back");
        assert_eq!(runs.len(), 2);
        assert_eq!(runs[0].0, 6);
        assert!(runs[0].1.bold);
        assert!(!runs[1].1.bold);
        // A run never reuses one of the four base faces: Excel ignores a colour
        // on those, so every run font gets its own slot.
        for (_, ifnt) in &wb.sst_runs[0] {
            assert!(*ifnt >= BASE_FONTS, "run font {ifnt} is a base face");
        }
    }

    #[test]
    fn defined_names_land_in_the_name_table() {
        let cells = vec![
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Number(2.0), runs: None },
        ];
        let names = [
            DefinedNameSpec::new("MyRange", "Sheet1!$A$1:$A$2"),
            DefinedNameSpec::new("Rate", "0.07"),
            DefinedNameSpec::new("Hidden1", "Sheet1!$A$1").hidden(),
        ];
        let sheets = [SheetData {
            defined_names: &names,
            ..SheetData::new("Sheet1", &cells)
        }];
        let bytes = write_workbook(&sheets);
        let wb = crate::parse(&bytes).unwrap();
        let got: Vec<(&str, &str, bool)> = wb
            .defined_names
            .iter()
            .map(|n| (n.name.as_str(), n.formula.as_str(), n.hidden))
            .collect();
        assert_eq!(
            got,
            vec![
                ("MyRange", "Sheet1!$A$1:$A$2", false),
                ("Rate", "0.07", false),
                ("Hidden1", "Sheet1!$A$1", true),
            ]
        );
        // `ptgName` in another name's formula has to resolve, and a name is
        // 1-based in that table.
        let names2 = [
            DefinedNameSpec::new("Rate", "0.07"),
            DefinedNameSpec::new("Dbl", "Rate*2"),
        ];
        let sheets = [SheetData {
            defined_names: &names2,
            ..SheetData::new("Sheet1", &cells)
        }];
        let wb = crate::parse(&write_workbook(&sheets)).unwrap();
        assert_eq!(wb.defined_names[1].formula, "Rate*2");
    }

    #[test]
    fn a_solid_fill_round_trips() {
        let xfs = [XfSpec::plain().fill(Fill::solid((0xFF, 0, 0))), XfSpec::plain()];
        let bytes = write_workbook(&[SheetData::new("S", &cells()).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let fill = wb.xfs[wb.sheets[0].cells[0].xf as usize].fill;
        assert_eq!(fill.pattern, Pattern::Solid);
        assert_eq!(fill.fore, Some((0xFF, 0, 0)));
        assert_eq!(fill.back, None);
        assert!(!wb.xfs[wb.sheets[0].cells[1].xf as usize].fill.is_set());
    }

    #[test]
    fn a_pattern_keeps_both_colours() {
        let fill = Fill {
            pattern: Pattern::DarkGrid,
            fore: Some((0xFF, 0xFF, 0)),
            back: Some((0x11, 0x22, 0x33)),
        };
        let xfs = [XfSpec::plain().fill(fill)];
        let bytes = write_workbook(&[SheetData::new("S", &cells()[..1]).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.xfs[wb.sheets[0].cells[0].xf as usize].fill, fill);
        assert_eq!(wb.palette.len(), 1, "{:?}", wb.palette);
    }

    #[test]
    fn every_pattern_keeps_its_code() {
        let all = [
            Pattern::Solid,
            Pattern::Gray50,
            Pattern::Gray75,
            Pattern::Gray25,
            Pattern::DarkHorizontal,
            Pattern::DarkVertical,
            Pattern::DarkDown,
            Pattern::DarkUp,
            Pattern::DarkGrid,
            Pattern::DarkTrellis,
            Pattern::LightHorizontal,
            Pattern::LightVertical,
            Pattern::LightDown,
            Pattern::LightUp,
            Pattern::LightGrid,
            Pattern::LightTrellis,
            Pattern::Gray125,
            Pattern::Gray625,
        ];
        let xfs: Vec<XfSpec> =
            all.iter().map(|p| XfSpec::plain().fill(Fill { pattern: *p, ..Fill::default() })).collect();
        let cells: Vec<Cell> = (0..all.len() as u16)
            .map(|i| Cell { row: 0, col: i, xf: i, value: CellValue::Text("x".into()), runs: None })
            .collect();
        let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        for (i, want) in all.iter().enumerate() {
            let got = wb.xfs[wb.sheets[0].cells[i].xf as usize].fill.pattern;
            assert_eq!(got, *want, "cell {i}");
        }
    }

    fn cells() -> Vec<Cell> {
        vec![
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("header".into()), runs: None },
            Cell { row: 1, col: 0, xf: 1, value: CellValue::Text("body".into()), runs: None },
        ]
    }

    #[test]
    fn a_bold_font_round_trips() {
        let xfs = [
            XfSpec::plain().font(Font { bold: true, ..Font::default_face() }),
            XfSpec::plain(),
        ];
        let bytes = write_workbook(&[SheetData::new("S", &cells()).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let header = wb.font(wb.sheets[0].cells[0].xf).expect("font");
        assert!(header.bold, "{header:?}");
        assert_eq!(header.name, "Arial");
        assert_eq!(header.size, 10.0);
        let body = wb.font(wb.sheets[0].cells[1].xf).expect("font");
        assert!(!body.bold);
    }

    #[test]
    fn size_italic_and_underline_round_trip() {
        let xfs = [
            XfSpec::plain().font(Font { size: 14.0, italic: true, underline: true, ..Font::default_face() }),
            XfSpec::plain().font(Font { size: 7.5, ..Font::default_face() }),
        ];
        let bytes = write_workbook(&[SheetData::new("S", &cells()).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let f = wb.font(wb.sheets[0].cells[0].xf).expect("font");
        assert_eq!(f.size, 14.0);
        assert!(f.italic && f.underline && !f.bold);
        assert_eq!(wb.font(wb.sheets[0].cells[1].xf).unwrap().size, 7.5);
    }

    #[test]
    fn a_custom_colour_becomes_a_palette_entry() {
        // Red is already default-table entry 10, so it needs no `PALETTE` entry:
        // Excel resolves a font colour against the default table first, and the
        // old writer's own colours started at 8 and shifted all of them.
        let red = Font { colour: Some((0xFF, 0x00, 0x00)), ..Font::default_face() };
        let odd = Font { colour: Some((0x11, 0x22, 0x33)), ..Font::default_face() };
        let xfs = [XfSpec::plain().font(red), XfSpec::plain().font(odd)];
        let bytes = write_workbook(&[SheetData::new("S", &cells()).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.palette.len(), 1, "{:?}", wb.palette);
        assert_eq!(wb.font(wb.sheets[0].cells[0].xf).unwrap().colour, Some((0xFF, 0, 0)));
        assert_eq!(wb.font(wb.sheets[0].cells[1].xf).unwrap().colour, Some((0x11, 0x22, 0x33)));
    }

    #[test]
    fn the_palette_stores_red_first() {
        // Excel writes a colour entry as red, green, blue, 0x00 — the bytes of
        // the little-endian u32 `0x00BBGGRR`. Getting this backwards used to
        // pass every round-trip test (both sides were flipped) while Excel
        // painted the "red" cell blue, so pin the bytes themselves.
        let red = Font { colour: Some((0xC0, 0x00, 0x11)), ..Font::default_face() };
        let xfs = [XfSpec::plain().font(red)];
        let bytes = write_workbook(&[SheetData::new("S", &cells()).with_xfs(&xfs)]);
        // `ccv = 1`: `#C00011` is not in the default table (index 10 is
        // `#FF0000`), so it is the only entry and it lands in slot 8.
        let wanted = [0x92, 0x00, 0x06, 0x00, 0x01, 0x00, 0xC0, 0x00, 0x11, 0x00];
        assert!(
            bytes.windows(wanted.len()).any(|w| w == wanted),
            "PALETTE should hold c0 00 11 00 for #C00011"
        );
    }

    #[test]
    fn one_font_record_serves_every_sheet() {
        let bold = XfSpec::plain().font(Font { bold: true, ..Font::default_face() });
        let a = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("a".into()), runs: None }];
        let b = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("b".into()), runs: None }];
        let xfs = [bold];
        let bytes = write_workbook(&[
            SheetData::new("A", &a).with_xfs(&xfs),
            SheetData::new("B", &b).with_xfs(&xfs),
        ]);
        let wb = crate::parse(&bytes).expect("parse back");
        // A bold Arial 10 face is one of the base faces, so the workbook still
        // carries four `FONT` records and both sheets share one `ifnt`
        // (`docs/xls.md` §18).
        assert_eq!(wb.fonts.len(), 4, "{:?}", wb.fonts);
        let first = wb.font(wb.sheets[0].cells[0].xf).unwrap();
        let second = wb.font(wb.sheets[1].cells[0].xf).unwrap();
        assert!(first.bold, "{first:?}");
        assert_eq!(first, second);
    }

    #[test]
    fn print_titles_round_trip() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("titles".into()), runs: None }];
        let rows = PrintTitles { rows: Some((0, 0)), cols: None };
        let bytes = write_workbook(&[SheetData::new("Print", &cells).with_print_titles(rows)]);
        assert_eq!(crate::parse(&bytes).unwrap().sheets[0].print_titles, Some(rows));
        let cols = PrintTitles { rows: None, cols: Some((0, 0)) };
        let bytes = write_workbook(&[SheetData::new("Print", &cells).with_print_titles(cols)]);
        assert_eq!(crate::parse(&bytes).unwrap().sheets[0].print_titles, Some(cols));
    }

    #[test]
    fn print_area_round_trips() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("area".into()), runs: None }];
        let area = PrintArea { first: (0, 0), last: (4, 2) };
        let bytes = write_workbook(&[SheetData::new("Print", &cells).with_print_area(area)]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].print_area, Some(area));
        // A sheet without one keeps none, and the name is not written at all.
        let plain = write_minimal("Plain", &cells);
        assert!(crate::parse(&plain).unwrap().sheets[0].print_area.is_none());
    }

    #[test]
    fn print_setup_round_trips() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("print".into()), runs: None }];
        let mut print = PrintSetup::a4();
        print.landscape = true;
        print.left_margin = 0.5;
        print.right_margin = 0.75;
        print.top_margin = 0.25;
        print.bottom_margin = 1.5;
        print.header = "&CPRINT-HEADER".into();
        print.footer = "&CPRINT-FOOTER".into();
        let bytes = write_workbook(&[SheetData::new("Print", &cells).with_print(&print)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let found = wb.sheets[0].print.as_ref().expect("a print setup");
        assert_eq!(found.paper_size, 9);
        assert!(found.landscape, "landscape clears the bit Word sets for portrait");
        assert_eq!(found.left_margin, 0.5);
        assert_eq!(found.right_margin, 0.75);
        assert_eq!(found.top_margin, 0.25);
        assert_eq!(found.bottom_margin, 1.5);
        assert_eq!(found.header, "&CPRINT-HEADER");
        assert_eq!(found.footer, "&CPRINT-FOOTER");
        // A sheet without a setup keeps none.
        let plain = write_minimal("Plain", &cells);
        assert!(crate::parse(&plain).unwrap().sheets[0].print.is_none());
    }

    #[test]
    fn hyperlinks_round_trip() {
        let cells = [Cell { row: 1, col: 1, xf: 0, value: CellValue::Text("click me".into()), runs: None }];
        let links = [
            Link::new(1, 1, "https://example.com/page", "click me"),
            Link::new(4, 1, "mailto:someone@example.com", ""),
        ];
        let bytes = write_workbook(&[SheetData::new("Links", &cells).with_links(&links)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let found = &wb.sheets[0].hyperlinks;
        assert_eq!(found.len(), 2, "{found:?}");
        assert_eq!(found[0].first, (1, 1));
        assert_eq!(found[0].last, (1, 1));
        assert_eq!(found[0].url, "https://example.com/page");
        assert_eq!(found[0].text, "click me");
        assert_eq!(found[1].first, (4, 1));
        assert_eq!(found[1].url, "mailto:someone@example.com");
        assert_eq!(found[1].text, "mailto:someone@example.com", "empty text falls back to the url");
    }

    #[test]
    fn a_link_can_carry_a_tip_and_a_sub_address() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("jump".into()), runs: None }];
        let links = [
            Link::new(0, 0, "", "jump").to_sheet("A9").with_tip("jump there"),
            Link::new(2, 0, "https://example.com/", "span").spanning(3, 2),
        ];
        let bytes = write_workbook(&[SheetData::new("Links", &cells).with_links(&links)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let found = &wb.sheets[0].hyperlinks;
        assert_eq!(found.len(), 2, "{found:?}");
        // A sub-address link has no URL, only the place it jumps to.
        assert_eq!(found[0].url, "");
        assert_eq!(found[0].sub_address, "A9");
        assert_eq!(found[0].tip, "jump there");
        assert_eq!(found[0].text, "jump");
        // A range link spans more than its anchor cell.
        assert_eq!(found[1].first, (2, 0));
        assert_eq!(found[1].last, (3, 2));
        assert_eq!(found[1].url, "https://example.com/");
        assert_eq!(found[1].tip, "");
    }

    #[test]
    fn metadata_round_trips() {
        let summary = office_oleps::Summary {
            title: "Sales ledger".into(),
            author: "Jamie Yates".into(),
            application: "some-office".into(),
            ..office_oleps::Summary::new()
        };
        let doc_summary = office_oleps::DocSummary {
            company: "Example Ltd".into(),
            ..office_oleps::DocSummary::default()
        };
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("x".into()), runs: None }];
        let bytes = write_workbook_with(
            &[SheetData::new("Sheet1", &cells)],
            Some(&summary),
            Some(&doc_summary),
        );
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.summary, Some(summary));
        assert_eq!(wb.doc_summary, Some(doc_summary));
    }

    #[test]
    fn a_workbook_without_metadata_has_no_property_streams() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("x".into()), runs: None }];
        let bytes = write_workbook(&[SheetData::new("Sheet1", &cells)]);
        let cfb = office_cfb::Cfb::parse(bytes.clone()).unwrap();
        assert!(cfb.stream(office_oleps::SUMMARY_STREAM).is_err());
        assert!(cfb.stream(office_oleps::DOC_SUMMARY_STREAM).is_err());
        let wb = crate::parse(&bytes).unwrap();
        assert!(wb.summary.is_none());
        assert!(wb.doc_summary.is_none());
    }

    #[test]
    fn autofilter_round_trips() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("name".into()), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("alpha".into()), runs: None },
        ];
        let filter = AutoFilter { first: (0, 0), last: (1, 2) };
        let bytes = write_workbook(&[SheetData::new("F", &cells).with_filter(filter)]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].filter, Some(filter));
    }

    #[test]
    fn validations_round_trip() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("red".into()), runs: None },
            Cell { row: 2, col: 0, xf: 0, value: CellValue::Number(4.0), runs: None },
        ];
        let choices = ["red", "green", "blue"];
        let rules = [
            ValidationSpec::list((0, 0), (0, 0), &choices)
                .prompt("Colour", "pick one of three")
                .error("Not a colour", "red, green or blue"),
            ValidationSpec::whole_between((2, 0), (2, 0), "1", "10"),
        ];
        let bytes = write_workbook(&[SheetData::new("V", &cells).with_validations(&rules)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let found = &wb.sheets[0].validations;
        assert_eq!(found.len(), 2, "{found:?}");
        assert_eq!(found[0].kind, ValidationKind::List);
        assert_eq!(found[0].first, (0, 0));
        assert_eq!(found[0].formula1, "red, green, blue");
        assert!(found[0].show_dropdown);
        assert!(found[0].allow_blank);
        assert_eq!(found[0].prompt_title, "Colour");
        assert_eq!(found[0].prompt, "pick one of three");
        assert_eq!(found[0].error_title, "Not a colour");
        assert_eq!(found[0].error, "red, green or blue");
        assert_eq!(found[1].kind, ValidationKind::Whole);
        assert_eq!(found[1].operator, ValidationOperator::Between);
        assert_eq!(found[1].first, (2, 0));
        assert_eq!(found[1].formula1, "1");
        assert_eq!(found[1].formula2, "10");
    }

    #[test]
    fn comments_round_trip() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("first".into()), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("second".into()), runs: None },
        ];
        let notes = [
            CommentSpec::new(0, 0, "look at this").author("bob"),
            CommentSpec::new(1, 0, "two lines
here").author("amy"),
        ];
        let sheet = SheetData::new("Notes", &cells).with_comments(&notes);
        let bytes = write_workbook(&[sheet]);
        let wb = crate::parse(&bytes).unwrap();
        let got = &wb.sheets[0].comments;
        assert_eq!(got.len(), 2, "{got:?}");
        assert_eq!(got[0].row, 0);
        assert_eq!(got[0].col, 0);
        assert_eq!(got[0].author, "bob");
        assert_eq!(got[0].text, "look at this");
        assert_eq!(got[1].row, 1);
        assert_eq!(got[1].author, "amy");
        assert_eq!(got[1].text, "two lines
here");
        // The default box hangs one column to the right and four rows down,
        // the way Excel anchors a fresh note.
        assert_eq!(got[0].at, Some((0, 1)));
        assert_eq!(got[0].to, Some((4, 2)));
    }

    #[test]
    fn a_comment_box_can_be_anchored() {
        let cells = [Cell { row: 2, col: 1, xf: 0, value: CellValue::Text("x".into()), runs: None }];
        let notes = [
            CommentSpec::new(2, 1, "wide box").anchored((0, 3), (6, 8)),
            CommentSpec::new(2, 1, "elsewhere").anchored((10, 0), (11, 1)),
        ];
        let sheet = SheetData::new("Boxes", &cells).with_comments(&notes);
        let bytes = write_workbook(&[sheet]);
        let wb = crate::parse(&bytes).unwrap();
        let got = &wb.sheets[0].comments;
        assert_eq!(got.len(), 2, "{got:?}");
        assert_eq!(got[0].text, "wide box");
        assert_eq!(got[0].at, Some((0, 3)));
        assert_eq!(got[0].to, Some((6, 8)));
        assert_eq!(got[1].at, Some((10, 0)));
        assert_eq!(got[1].to, Some((11, 1)));
    }

    #[test]
    fn a_note_keeps_the_font_of_each_run() {
        // A note's runs number `FONT` from 1, and a run that just names a face
        // the box already has is the one Excel writes for an unstyled note
        // (`docs/xls.md` §32.5). Both halves are checked here: the styled run
        // has to survive the trip, and the plain tail has to come back as a
        // face nobody styled.
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("x".into()), runs: None }];
        let bold = Font { bold: true, size: 14.0, name: "Arial".into(), ..Font::default_face() };
        let red = Font { size: 12.0, colour: Some((0xFF, 0, 0)), colour_index: 10, ..bold.clone() };
        let plain = Font::default_face();
        let runs = [(0u16, bold.clone()), (6, red.clone()), (17, plain.clone())];
        let notes = [CommentSpec::new(0, 0, "plain BOLD red tail").author("me").styled(&runs)];
        let sheet = SheetData::new("Notes", &cells).with_comments(&notes);
        let bytes = write_workbook(&[sheet]);
        let wb = crate::parse(&bytes).unwrap();
        let note = &wb.sheets[0].comments[0];
        assert_eq!(note.text, "plain BOLD red tail");
        assert_eq!(note.runs.len(), 3, "{:?}", note.runs);
        let sizes: Vec<f64> = note.runs.iter().map(|(_, f)| f.size).collect();
        assert_eq!(sizes, vec![14.0, 12.0, 10.0]);
        assert!(note.runs[0].1.bold);
        assert_eq!(note.runs[1].0, 6);
        assert_eq!(note.runs[1].1.colour, Some((0xFF, 0, 0)), "the palette is consulted");
        assert_eq!(note.runs[2].0, 17);
        assert!(!note.runs[2].1.bold);
    }

    #[test]
    fn a_sheet_without_comments_has_no_note_records() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let sheet = SheetData::new("Plain", &cells);
        let bytes = write_workbook(&[sheet]);
        let wb = crate::parse(&bytes).unwrap();
        assert!(wb.sheets[0].comments.is_empty());
    }

    #[test]
    fn conditional_formats_round_trip() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(50.0), runs: None }];
        let rules = [
            ConditionalSpec::compare(
                (0, 0),
                (5, 0),
                ConditionOperator::Greater,
                "40",
                Dxf::default().bold().background((255, 255, 0)),
            ),
            ConditionalSpec::formula((0, 1), (5, 1), "A1>30", Dxf::default().colour((255, 0, 0))),
            ConditionalSpec::between(
                (7, 0),
                (7, 2),
                "1",
                "50",
                Dxf::default().border(BoxBorder::thin_box()),
            ),
        ];
        let bytes =
            write_workbook(&[SheetData::new("C", &cells).with_conditional(&rules)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let found = &wb.sheets[0].conditional;
        assert_eq!(found.len(), 3, "{found:?}");
        assert_eq!(found[0].first, (0, 0));
        assert_eq!(found[0].last, (5, 0));
        let first = &found[0].rules[0];
        assert_eq!(first.operator, ConditionOperator::Greater);
        assert_eq!(first.formula1, "40");
        assert_eq!(first.format.bold, Some(true));
        assert_eq!(first.format.fill, Some(Fill::solid((255, 255, 0))));
        let second = &found[1].rules[0];
        assert_eq!(second.kind, RuleKind::Formula);
        assert_eq!(second.formula1, "A1>30");
        assert_eq!(second.format.colour, Some((255, 0, 0)));
        assert_eq!(second.format.bold, None);
        let third = &found[2].rules[0];
        assert_eq!(third.operator, ConditionOperator::Between);
        assert_eq!(third.formula1, "1");
        assert_eq!(third.formula2, "50");
        assert_eq!(third.format.border.map(|b| b.left.style), Some(BorderStyle::Thin));
        assert_eq!(third.format.fill, None);
    }

    #[test]
    fn a_workbook_without_conditions_has_no_condfmt_records() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let bytes = write_workbook(&[SheetData::new("N", &cells)]);
        assert!(!bytes.windows(2).any(|w| w == [0xB0, 0x01] || w == [0xB1, 0x01]));
        let wb = crate::parse(&bytes).expect("parse back");
        assert!(wb.sheets[0].conditional.is_empty());
    }

    #[test]
    fn a_chart_brings_a_drawing_group_a_frame_and_its_substream() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("Month".into()), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("Jan".into()), runs: None },
            Cell { row: 1, col: 1, xf: 0, value: CellValue::Number(10.0), runs: None },
        ];
        let charts = [ChartSpec::new(ChartKind::Line, (1, 1, 1, 1), (4, 0))
            .title("CHART-TITLE")
            .series("Sales")];
        let bytes =
            write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let stream = office_cfb::Cfb::parse(bytes.clone())
            .expect("container")
            .stream("Workbook")
            .expect("workbook");
        let has = |kind: u16| {
            stream.windows(2).any(|w| w == kind.to_le_bytes())
        };
        assert!(has(0x00EB), "no drawing group");
        assert!(has(0x00EC), "no frame");
        assert!(has(0x005D), "no object");
        // The chart's own substream is there, title and all.
        let title: Vec<u8> =
            "CHART-TITLE".encode_utf16().flat_map(|unit| unit.to_le_bytes()).collect();
        assert!(
            stream.windows(title.len()).any(|w| w == title),
            "no chart substream"
        );
        // The font table is padded so the chart's own indices resolve.
        let fonts = stream
            .windows(4)
            .filter(|w| w[0] == 0x31 && w[1] == 0x00)
            .count();
        assert!(fonts >= 24, "only {fonts} fonts");
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].cells.len(), 3);
    }

    /// Excel spreads a sheet's frames over several `MSODRAWING` records: the
    /// first one declares every frame's length, then each further frame gets a
    /// record of its own between the charts. Writing them in one record made
    /// Excel draw only the first chart (`docs/xls.md` §33.6).
    /// The link records the reader decodes: giving the chart categories turns
    /// the template's "number the points" link into a real cell range.
    #[test]
    fn a_chart_round_trips_its_cell_ranges() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let charts = [ChartSpec::new(ChartKind::Column, (1, 6, 1, 1), (2, 0))
            .categories(1, 6, 0)
            .title("RANGES")];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = wb.charts.first().expect("one chart");
        assert_eq!(chart.values.expect("values").a1(), "B2:B7");
        assert_eq!(chart.categories.expect("categories").a1(), "A2:A7");

        // Without categories the "1, 2, 3…" link stays, and no range is read.
        let charts = [ChartSpec::new(ChartKind::Pie, (1, 6, 1, 1), (2, 0))];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.charts[0].categories, None);
    }

    #[test]
    fn a_chart_can_pin_its_value_axis() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let charts =
            [ChartSpec::new(ChartKind::Column, (1, 6, 1, 1), (2, 0)).axis(7.0, 123.0, 11.0)];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let axis = wb.charts[0].value_axis.expect("a value axis");
        assert_eq!(axis.min, Some(7.0));
        assert_eq!(axis.max, Some(123.0));
        assert_eq!(axis.major, Some(11.0));
        assert_eq!(axis.minor, None, "the minor unit stays automatic");
        assert_eq!(axis.describe(), "7..123/11");

        // The record itself: the flag word drops the three automatic bits.
        let stream = office_cfb::Cfb::parse(bytes).unwrap().stream("Workbook").unwrap().to_vec();
        let rec = crate::records(&stream)
            .into_iter()
            .find(|r| r.kind == REC_VALUE_AXIS)
            .expect("a ValueAxis record");
        let flags = u16::from_le_bytes([rec.data[40], rec.data[41]]);
        assert_eq!(flags, 0x0118);
    }

    #[test]
    fn a_chart_can_draw_a_legend() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let charts = [ChartSpec::new(ChartKind::Pie, (1, 6, 1, 1), (2, 0))
            .series("Sales")
            .title("WITH-LEGEND")
            .legend()];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = &wb.charts[0];
        assert!(chart.legend, "the legend record is there");
        assert!(!chart.data_labels);
        // The template's frames decide it: a pie's donor puts the legend in the
        // corner, the column donor on the right — Excel's defaults for both.
        assert_eq!(chart.legend_pos.map(|p| p.name()), Some("corner"));
        // The legend shows the series name; the title is still the framed text.
        assert_eq!(chart.series, ["Sales"]);
        assert_eq!(chart.title.as_deref(), Some("WITH-LEGEND"));

        let stream = office_cfb::Cfb::parse(bytes).unwrap().stream("Workbook").unwrap().to_vec();
        assert!(crate::records(&stream).iter().any(|r| r.kind == crate::chart::REC_LEGEND));
    }

    #[test]
    fn a_chart_can_pin_the_legend_to_each_preset_position() {
        for position in [
            LegendPos::Bottom,
            LegendPos::Corner,
            LegendPos::Top,
            LegendPos::Right,
            LegendPos::Left,
        ] {
            let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
            let charts = [ChartSpec::new(ChartKind::Column, (1, 6, 1, 1), (2, 0))
                .series("Sales")
                .legend_at(position)];
            let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
            let wb = crate::parse(&bytes).expect("parse back");
            let chart = &wb.charts[0];
            assert!(chart.legend, "{} draws one", position.name());
            assert_eq!(chart.legend_pos, Some(position), "{} reads back", position.name());
            // The record naming the position rides right after the legend's.
            let stream = office_cfb::Cfb::parse(bytes).unwrap().stream("Workbook").unwrap().to_vec();
            let records = crate::records(&stream);
            let at = records
                .iter()
                .position(|r| r.kind == crate::chart::REC_LEGEND)
                .expect("a Legend record");
            assert!(
                records[at..].iter().any(|r| r.kind == 0x089D),
                "{} carries its position record",
                position.name()
            );
        }
    }

    #[test]
    fn a_chart_can_carry_its_own_numbers() {
        // No cells at all: the series' data rides in the trailing literal-data
        // group, so the sheet only needs the chart anchors (docs/xls.md §33.14).
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("no cells".into()), runs: None }];
        let charts = [ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (2, 0))
            .inline(&[5.0, 15.0, 25.0])
            .inline_categories(&["alpha", "beta", "gamma"])
            .series("Inline")];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = &wb.charts[0];
        assert!(chart.values.is_none(), "no cell range is named");
        assert_eq!(chart.inline_values, [5.0, 15.0, 25.0]);
        assert_eq!(chart.inline_categories, ["alpha", "beta", "gamma"]);
        // Excel reads the labels as doubles when the series does not admit to
        // caching them, so the series record has to say `0x03` (docs/xls.md §33.14).
        let stream = office_cfb::Cfb::parse(bytes).unwrap().stream("Workbook").unwrap().to_vec();
        let series = crate::records(&stream)
            .into_iter()
            .find(|r| r.kind == crate::chart::REC_SERIES)
            .expect("series record");
        assert_eq!(series.data[0], 0x03);
    }

    /// The string of a `SeriesText`-shaped record: 4 header bytes, then UTF-16.
    fn first_text(rec: &crate::Record) -> String {
        let units: Vec<u16> = rec.data[4..]
            .chunks(2)
            .filter(|c| c.len() == 2)
            .map(|c| u16::from_le_bytes([c[0], c[1]]))
            .collect();
        String::from_utf16_lossy(&units)
    }

    #[test]
    fn a_chart_can_carry_several_literal_series() {
        // Each extra series needs its own block of `Series` records beside the
        // first, and every cached point says which series it belongs to
        // (docs/xls.md §33.14).
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("no cells".into()), runs: None }];
        let charts = [ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (2, 0))
            .inline(&[5.0, 15.0])
            .inline_categories(&["alpha", "beta"])
            .inline_series("Second", &[10.0, 20.0])
            .series("First")];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = &wb.charts[0];
        assert_eq!(chart.series, ["First", "Second"]);
        assert_eq!(chart.inline_series, [vec![5.0, 15.0], vec![10.0, 20.0]]);
        assert_eq!(chart.inline_categories, ["alpha", "beta"], "the labels are shared");

        let stream = office_cfb::Cfb::parse(bytes).unwrap().stream("Workbook").unwrap().to_vec();
        let recs = crate::records(&stream);
        let blocks: Vec<_> = recs.iter().filter(|r| r.kind == crate::chart::REC_SERIES).collect();
        assert_eq!(blocks.len(), 2, "one `Series` block per series");
        for block in blocks {
            assert_eq!(block.data[0], 0x03, "each series admits to caching labels");
        }
        let names: Vec<String> = recs
            .iter()
            .filter(|r| r.kind == crate::chart::REC_SERIES_TEXT)
            .map(first_text)
            .collect();
        assert_eq!(names[..2], ["First", "Second"], "each block is named by the caller");
    }

    #[test]
    fn a_chart_can_print_its_data_labels() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let charts = [ChartSpec::new(ChartKind::Column, (1, 6, 1, 1), (2, 0))
            .series("Sales")
            .title("WITH-LABELS")
            .labels()];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = &wb.charts[0];
        assert!(chart.data_labels, "the label record is there");
        assert!(!chart.legend, "labels do not drag the legend along");
        assert_eq!(chart.title.as_deref(), Some("WITH-LABELS"));
        assert_eq!(chart.label_format, None);
    }

    #[test]
    fn a_label_format_becomes_a_format_record() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(0.125), runs: None }];
        let charts = [ChartSpec::new(ChartKind::Bar, (1, 6, 1, 1), (2, 0))
            .series("Sales")
            .legend()
            .label_format("0.0%")];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = &wb.charts[0];
        assert!(chart.data_labels && chart.legend);
        assert_eq!(chart.label_format.as_deref(), Some("0.0%"));

        // The chart only names the format; the code itself is a FORMAT record,
        // which the reader collects into `Workbook::formats`.
        assert!(wb.formats.values().any(|code| code == "0.0%"));
    }

    #[test]
    fn a_scatter_chart_plots_x_against_y() {
        // A scatter series links its Y values with `id = 1` and its X values
        // with `id = 2`, so `values`/`categories` carry them as they are.
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None },
            Cell { row: 0, col: 1, xf: 0, value: CellValue::Number(10.0), runs: None },
        ];
        let charts = [ChartSpec::new(ChartKind::Scatter, (1, 6, 1, 1), (2, 0))
            .categories(1, 6, 0)
            .series("Sales")
            .title("SCATTER")];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = &wb.charts[0];
        assert_eq!(chart.kind, Some(ChartKind::Scatter));
        assert_eq!(chart.title.as_deref(), Some("SCATTER"));
        let values = chart.values.expect("Y values");
        assert_eq!((values.first_row, values.last_row, values.first_col), (1, 6, 1));
        let cats = chart.categories.expect("X values");
        assert_eq!((cats.first_row, cats.last_row, cats.first_col), (1, 6, 0));
        assert!(!chart.legend);
    }

    #[test]
    fn a_radar_chart_round_trips() {
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("Cat".into()), runs: None },
            Cell { row: 0, col: 1, xf: 0, value: CellValue::Number(10.0), runs: None },
        ];
        let charts = [ChartSpec::new(ChartKind::Radar, (1, 6, 1, 1), (2, 0))
            .categories(1, 6, 0)
            .series("Sales")
            .title("RADAR")];
        let bytes = write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let chart = &wb.charts[0];
        assert_eq!(chart.kind, Some(ChartKind::Radar));
        assert_eq!(chart.title.as_deref(), Some("RADAR"));
        assert_eq!(chart.values.expect("values").a1(), "B2:B7");
        assert_eq!(chart.categories.expect("categories").a1(), "A2:A7");
    }

    #[test]
    fn two_charts_get_two_frames_and_two_substreams() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let charts = [
            ChartSpec::new(ChartKind::Line, (0, 0, 0, 0), (2, 0)).title("FIRST"),
            ChartSpec::new(ChartKind::Pie, (0, 0, 0, 0), (2, 4)).title("SECOND"),
        ];
        let bytes =
            write_workbook(&[SheetData::new("Data", &cells).with_charts(&charts)]);
        let stream = office_cfb::Cfb::parse(bytes.clone())
            .unwrap()
            .stream("Workbook")
            .unwrap()
            .to_vec();
        let records: Vec<(usize, u16, usize)> = {
            let mut out = Vec::new();
            let mut at = 0;
            while at + 4 <= stream.len() {
                let kind = u16::from_le_bytes([stream[at], stream[at + 1]]);
                let len = u16::from_le_bytes([stream[at + 2], stream[at + 3]]) as usize;
                out.push((at, kind, len));
                at += 4 + len;
            }
            out
        };
        let drawings: Vec<_> = records.iter().filter(|r| r.1 == 0x00EC).collect();
        // Two sheet drawings (one frame each) plus one inside each chart, in
        // the order Excel writes them: group+frame, chart 1's own drawing,
        // the second frame, chart 2's own drawing.
        assert_eq!(
            drawings.iter().map(|d| d.2).collect::<Vec<_>>(),
            vec![192, 80, 112, 80],
            "{drawings:?}"
        );
        // Both frames are declared by the first container: 24 + 48 + 112 * 2.
        let body = &stream[drawings[0].0 + 4..drawings[0].0 + 12];
        let declared = u32::from_le_bytes([body[4], body[5], body[6], body[7]]);
        assert_eq!(declared, 24 + 48 + 112 * 2);
        // Two chart substreams and two objects.
        let charts = records
            .iter()
            .filter(|r| r.1 == 0x0809 && stream[r.0 + 6] == 0x20)
            .count();
        assert_eq!(charts, 2);
        assert_eq!(records.iter().filter(|r| r.1 == 0x005D).count(), 2);
        // The sheet's `WINDOW2` and `EOF` trail the last chart, once.
        let last_chart = records
            .iter()
            .rposition(|r| r.1 == 0x0809 && stream[r.0 + 6] == 0x20)
            .unwrap();
        let after: Vec<u16> = records[last_chart..].iter().map(|r| r.1).collect();
        assert_eq!(after.iter().filter(|k| **k == 0x000A).count(), 2, "{after:?}");
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].cells.len(), 1);
    }

    #[test]
    fn a_picture_round_trips_through_the_drawing_group() {
        let image = crate::picture::tests::pixel_png();
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("p".into()), runs: None }];
        let pictures = [PictureSpec::new(&image, (2, 1), (3, 2))];
        let bytes =
            write_workbook(&[SheetData::new("Pics", &cells).with_pictures(&pictures)]);
        let stream = office_cfb::Cfb::parse(bytes.clone())
            .unwrap()
            .stream("Workbook")
            .unwrap()
            .to_vec();
        // The image lives in the drawing group, not in a stream of its own.
        let group = crate::records(&stream)
            .into_iter()
            .find(|r| r.kind == crate::picture::REC_MSODRAWINGGROUP)
            .expect("a drawing group");
        assert!(group.data.windows(2).any(|w| w == [0x01, 0xF0]), "no blip store");
        assert!(group.data.windows(2).any(|w| w == [0x07, 0xF0]), "no FBSE");
        // And it reads back as the same picture, over the same cells.
        let read = crate::picture::pictures(&stream);
        assert_eq!(read.len(), 1);
        assert_eq!(read[0].kind, office_blip::PictureKind::Png);
        assert_eq!(read[0].data, image);
        assert_eq!(read[0].at, Some((2, 1)));
        assert_eq!(read[0].to, Some((4, 4)));
    }

    #[test]
    fn two_pictures_get_two_frames_and_two_objects() {
        let image = crate::picture::tests::pixel_png();
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let pictures = [
            PictureSpec::new(&image, (0, 0), (2, 2)),
            PictureSpec::new(&image, (6, 3), (2, 2)),
        ];
        let bytes =
            write_workbook(&[SheetData::new("P", &cells).with_pictures(&pictures)]);
        let stream = office_cfb::Cfb::parse(bytes.clone())
            .unwrap()
            .stream("Workbook")
            .unwrap()
            .to_vec();
        let mut at = 0usize;
        let mut drawings = Vec::new();
        let mut objects = 0usize;
        while at + 4 <= stream.len() {
            let kind = u16::from_le_bytes([stream[at], stream[at + 1]]);
            let len = u16::from_le_bytes([stream[at + 2], stream[at + 3]]) as usize;
            if kind == 0x00EC {
                drawings.push(len);
            } else if kind == 0x005D {
                objects += 1;
            }
            at += 4 + len;
        }
        // One container holding the group and the first frame, then one record
        // per further frame.
        assert_eq!(drawings.len(), 2, "{drawings:?}");
        assert_eq!(objects, 2);
        // The first record declares both frames: 24 + 48 + 114 * 2.
        let first = crate::records(&stream)
            .into_iter()
            .find(|r| r.kind == 0x00EC)
            .unwrap();
        let declared = u32::from_le_bytes([
            first.data[4],
            first.data[5],
            first.data[6],
            first.data[7],
        ]);
        assert_eq!(declared, 24 + 48 + 114 * 2);
        let read = crate::picture::pictures(&stream);
        assert_eq!(read.len(), 2);
        assert_eq!(read[1].at, Some((6, 3)));
    }

    #[test]
    fn a_picture_and_a_chart_share_one_container() {
        // Excel keeps every shape of a sheet in one `DgContainer`; a picture in
        // a container of its own makes the file unopenable (`docs/xls.md` §34).
        let image = crate::picture::tests::pixel_png();
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let pictures = [PictureSpec::new(&image, (1, 1), (2, 2))];
        let charts = [ChartSpec::new(ChartKind::Column, (0, 3, 5, 5), (2, 6)).title("PIC")];
        let bytes = write_workbook(&[SheetData::new("M", &cells)
            .with_pictures(&pictures)
            .with_charts(&charts)]);
        let stream = office_cfb::Cfb::parse(bytes)
            .unwrap()
            .stream("Workbook")
            .unwrap()
            .to_vec();
        let drawings: Vec<usize> = crate::records(&stream)
            .into_iter()
            .filter(|r| r.kind == 0x00EC)
            .map(|r| r.data.len())
            .collect();
        // One record with the group and the picture frame, one with the chart
        // frame, then the chart's own drawing.
        assert_eq!(drawings, vec![194, 112, 80]);
        let first = crate::records(&stream)
            .into_iter()
            .find(|r| r.kind == 0x00EC)
            .unwrap();
        let declared =
            u32::from_le_bytes([first.data[4], first.data[5], first.data[6], first.data[7]]);
        assert_eq!(declared, 24 + 48 + 114 + 112);
        let read = crate::picture::pictures(&stream);
        assert_eq!(read.len(), 1);
        assert_eq!(read[0].at, Some((1, 1)));
    }

    #[test]
    fn a_hidden_sheet_says_so_in_its_boundsheet() {
        let cell = |text: &str| Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text(text.to_string()), runs: None };
        let cells = [cell("here")];
        let other = [cell("there")];
        let sheets = [
            SheetData::new("Shown", &cells),
            SheetData::new("Hidden", &other).hidden(),
        ];
        let bytes = write_workbook(&sheets);
        let wb = crate::parse(&bytes).expect("parse");
        assert_eq!(wb.sheets.len(), 2);
        assert!(!wb.sheets[0].hidden, "the first sheet keeps its tab");
        assert!(wb.sheets[1].hidden, "the second sheet is hidden");

        // The flag lives in the fourth byte of `BOUNDSHEET`, next to the type.
        let stream = office_cfb::Cfb::parse(bytes)
            .unwrap()
            .stream("Workbook")
            .unwrap()
            .to_vec();
        let visibilities: Vec<u8> = crate::records(&stream)
            .iter()
            .filter(|r| r.kind == REC_BOUNDSHEET)
            .map(|r| r.data[4])
            .collect();
        assert_eq!(visibilities, vec![0, 1]);
    }

    #[test]
    fn a_picture_next_to_a_comment_keeps_both() {
        let image = crate::picture::tests::pixel_png();
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let comments = [CommentSpec {
            row: 0,
            col: 2,
            author: "me",
            text: "note",
            runs: &[],
            anchored: None,
        }];
        let pictures = [PictureSpec::new(&image, (5, 1), (2, 2))];
        let bytes = write_workbook(&[SheetData::new("M", &cells)
            .with_comments(&comments)
            .with_pictures(&pictures)]);
        let wb = crate::parse(&bytes).expect("parse back");
        assert_eq!(wb.sheets[0].comments.len(), 1);
        let stream = office_cfb::Cfb::parse(bytes)
            .unwrap()
            .stream("Workbook")
            .unwrap()
            .to_vec();
        let read = crate::picture::pictures(&stream);
        assert_eq!(read.len(), 1);
        assert_eq!(read[0].at, Some((5, 1)));
        // The comment keeps object id 1, the picture takes the next one.
        let ids: Vec<u16> = crate::records(&stream)
            .into_iter()
            .filter(|r| r.kind == 0x005D)
            .map(|r| u16::from_le_bytes([r.data[6], r.data[7]]))
            .collect();
        assert_eq!(ids, vec![1, 2]);
    }

    #[test]
    fn a_workbook_without_a_chart_has_no_drawing_group() {
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(1.0), runs: None }];
        let bytes = write_workbook(&[SheetData::new("N", &cells)]);
        assert!(!bytes.windows(2).any(|w| w == [0xEB, 0x00]));
    }

    #[test]
    fn borders_round_trip() {
        // Red is default-table entry 10, so a red border writes no `PALETTE`.
        let red = Border::thin().colour((0xFF, 0x00, 0x00));
        let xfs = [XfSpec::plain().border(BoxBorder {
            left: red,
            top: Border::new(BorderStyle::Thick),
            bottom: Border::new(BorderStyle::Double),
            ..BoxBorder::default()
        })];
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("b".into()), runs: None }];
        let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let b = wb.xfs[wb.sheets[0].cells[0].xf as usize].border;
        assert_eq!(b.left.style, BorderStyle::Thin);
        assert_eq!(b.left.colour, Some((0xFF, 0x00, 0x00)));
        assert_eq!(b.top.style, BorderStyle::Thick);
        assert_eq!(b.top.colour, None, "automatic border colour");
        assert_eq!(b.bottom.style, BorderStyle::Double);
        assert_eq!(b.right.style, BorderStyle::None);
        assert!(wb.palette.is_empty(), "{:?}", wb.palette);
    }

    #[test]
    fn every_border_style_keeps_its_code() {
        let styles = [
            BorderStyle::Thin,
            BorderStyle::Medium,
            BorderStyle::Dashed,
            BorderStyle::Dotted,
            BorderStyle::Thick,
            BorderStyle::Double,
            BorderStyle::Hair,
        ];
        let xfs: Vec<XfSpec> = styles
            .iter()
            .map(|s| XfSpec::plain().border(BoxBorder::all(Border::new(*s))))
            .collect();
        let cells: Vec<Cell> = (0..styles.len() as u16)
            .map(|i| Cell { row: i, col: 0, xf: i, value: CellValue::Text("x".into()), runs: None })
            .collect();
        let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        for (i, style) in styles.iter().enumerate() {
            let b = wb.xfs[wb.sheets[0].cells[i].xf as usize].border;
            assert_eq!(b.left.style, *style, "left of row {i}");
            assert_eq!(b.bottom.style, *style, "bottom of row {i}");
        }
    }

    #[test]
    fn alignment_and_diagonal_round_trip() {
        let xfs = [XfSpec::plain()
            .align(Align::Centre)
            .valign(VAlign::Centre)
            .wrap(true)
            .indent(2)
            .border(BoxBorder {
                diagonal: Border::new(BorderStyle::Thin),
                diagonal_down: true,
                ..BoxBorder::default()
            })];
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("a".into()), runs: None }];
        let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let xf = wb.xfs[wb.sheets[0].cells[0].xf as usize];
        assert_eq!(xf.align, Align::Centre);
        assert_eq!(xf.valign, VAlign::Centre);
        assert!(xf.wrap);
        assert_eq!(xf.indent, 2);
        assert_eq!(xf.border.diagonal.style, BorderStyle::Thin);
        assert!(xf.border.diagonal_down);
        assert!(!xf.border.diagonal_up);
    }

    #[test]
    fn rotation_round_trips_through_the_trot_byte() {
        let xfs = [
            XfSpec::plain().rotation(45),
            XfSpec::plain().rotation(-45),
            XfSpec::plain().rotation(90),
            XfSpec::plain().rotation(-90),
            XfSpec::plain().rotation(0),
            XfSpec::plain().stacked(),
        ];
        let cells: Vec<Cell> = (0..xfs.len() as u16)
            .map(|i| Cell { row: i, col: 0, xf: i, value: CellValue::Text("x".into()), runs: None })
            .collect();
        let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let seen: Vec<u8> = wb
            .sheets[0]
            .cells
            .iter()
            .map(|c| wb.xfs[c.xf as usize].rotation)
            .collect();
        // Counter-clockwise is the stored value, clockwise is `180 - degrees`
        // and stacked text is 255, exactly what Excel writes (§19.4).
        assert_eq!(seen, [45, 135, 90, 180, 0, 255], "{seen:?}");
    }

    #[test]
    fn custom_faces_occupy_two_records() {
        let xfs = [XfSpec::plain().font(Font { size: 14.0, ..Font::default_face() })];
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("big".into()), runs: None }];
        let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        // Four base faces, then the custom face twice (`FONT_PAIR`, §18).
        assert_eq!(wb.fonts.len(), 4 + FONT_PAIR as usize, "{:?}", wb.fonts);
        assert_eq!(wb.fonts[4], wb.fonts[5]);
        assert_eq!(wb.fonts[4].size, 14.0);
        let cell = &wb.sheets[0].cells[0];
        assert_eq!(wb.font(cell.xf).unwrap().size, 14.0);
        assert_eq!(wb.xfs[cell.xf as usize].font, 5);
    }

    #[test]
    fn format_and_font_combine_in_one_xf() {
        const CODES: &[&str] = &["0.00%"];
        let xfs = [XfSpec::format(CODES[0]).font(Font { bold: true, ..Font::default_face() })];
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(0.25), runs: None }];
        let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
        let wb = crate::parse(&bytes).expect("parse back");
        let cell = &wb.sheets[0].cells[0];
        assert_eq!(wb.cell_text(cell), "25.00%");
        assert!(wb.font(cell.xf).unwrap().bold);
    }
}

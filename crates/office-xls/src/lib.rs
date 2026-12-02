//! # office-xls — Excel 97-2003 binary format (BIFF8, `.xls`)
//!
//! The `Workbook` stream is a flat sequence of **BIFF records**:
//!
//! ```text
//! u16 record id | u16 payload length | payload
//! ```
//!
//! A workbook is split into substreams, each starting with a `BOF` record
//! whose `dt` field says what it is (0x0005 globals, 0x0010 worksheet,
//! 0x0020 chart, 0x0040 macro sheet) and ending with `EOF` (0x000A):
//!
//! ```text
//! BOF(globals) CODEPAGE DATEMODE BOUNDSHEET* SST EXTSST ... EOF
//! BOF(worksheet) DIMENSIONS ROW* cell* ... EOF
//! BOF(worksheet) ... EOF
//! ```
//!
//! Shared strings live once in the `SST` record and cells reference them by
//! index (`LABELSST`); numbers are either IEEE doubles (`NUMBER`) or a packed
//! `RK` value. `SST` strings can straddle `CONTINUE` records, where the
//! character encoding flag byte is repeated at each continuation boundary.
//!
//! Verified against Excel/WPS output; see `docs/xls.md`.

use office_cfb::{Cfb, Error as CfbError};
use std::collections::HashMap;

use office_enc::decode_cp1252;

pub mod chart;
pub mod compile;
pub mod globals;
pub mod write;
pub use write::{write_minimal, write_with_formats};
pub mod formula;
pub mod numfmt;
pub mod picture;

pub use formula::Ctx as FormulaCtx;

pub type Result<T> = std::result::Result<T, Error>;

#[derive(Debug)]
pub enum Error {
    Cfb(CfbError),
    NoWorkbookStream,
    Truncated(&'static str),
    BadRecord(&'static str),
    UnsupportedBiff(u16),
    /// `FILEPASS` was found but no password was supplied.
    Encrypted,
    /// The supplied password does not match the stored verifier.
    WrongPassword,
    Crypto(office_crypto::Error),
}

impl From<office_crypto::Error> for Error {
    fn from(e: office_crypto::Error) -> Self {
        Error::Crypto(e)
    }
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Error::Cfb(e) => write!(f, "cfb: {e}"),
            Error::NoWorkbookStream => write!(f, "no Workbook/Book stream"),
            Error::Truncated(w) => write!(f, "truncated {w}"),
            Error::BadRecord(w) => write!(f, "bad record: {w}"),
            Error::UnsupportedBiff(v) => write!(f, "unsupported BIFF version 0x{v:04X}"),
            Error::Encrypted => write!(f, "workbook is encrypted; a password is required"),
            Error::WrongPassword => write!(f, "wrong password"),
            Error::Crypto(e) => write!(f, "crypto: {e}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<CfbError> for Error {
    fn from(e: CfbError) -> Self {
        Error::Cfb(e)
    }
}

// ---- record ids used below (MS-XLS §2.1.4 / [MS-XLS] record enumeration) ----
pub const REC_BOF: u16 = 0x0809;
pub const REC_EOF: u16 = 0x000A;
pub const REC_CONTINUE: u16 = 0x003C;
pub const REC_BOUNDSHEET: u16 = 0x0085;
pub const REC_SST: u16 = 0x00FC;
/// `AutoFilterInfo` (MS-XLS §2.4.19): how many columns carry a filter arrow.
pub const REC_AUTOFILTERINFO: u16 = 0x009D;
pub const REC_CODEPAGE: u16 = 0x0042;
pub const REC_DATEMODE: u16 = 0x0022;
pub const REC_DIMENSIONS: u16 = 0x0200;
/// `MERGEDCELLS` / `COLINFO` / `ROW` / `PANE` / `WINDOW2` — sheet furniture.
pub const REC_MERGEDCELLS: u16 = 0x00E5;
pub const REC_COLINFO: u16 = 0x007D;
/// `PROTECT` — 1 when the sheet's cells are protected.
pub const REC_PROTECT: u16 = 0x0012;
/// `PASSWORD` — the hash of the sheet's protection password.
pub const REC_PASSWORD: u16 = 0x0013;
/// `COLINFO.grbit` bit 0: the column is hidden.
pub const COLINFO_HIDDEN: u16 = 0x0001;
/// `ROW.grbit` bit 5: the row is hidden (`fDyZero`).
pub const ROW_HIDDEN: u16 = 0x0020;

/// `ROW.grbit`: the row is the collapsed summary of the outline above it.
pub const ROW_COLLAPSED: u16 = 0x0010;

/// `WINDOW2.grbit`: gridlines, headings and outline symbols (`docs/xls.md` §31).
pub const WINDOW2_GRIDLINES: u16 = 0x0002;
pub const WINDOW2_HEADINGS: u16 = 0x0004;
pub const WINDOW2_OUTLINE: u16 = 0x0080;

/// `WINDOW2` puts the zoom level here when it is not 100%.
pub const WINDOW2_ZOOM_AT: usize = 12;

/// `COLINFO.grbit`: the outline level lives in bits 8..=10.
pub const COLINFO_LEVEL_SHIFT: u16 = 8;

/// `COLINFO.grbit`: the column is a collapsed summary column.
pub const COLINFO_COLLAPSED: u16 = 0x1000;
pub const REC_ROW: u16 = 0x0208;
pub const REC_PANE: u16 = 0x0041;
pub const REC_WINDOW2: u16 = 0x023E;
pub const REC_LABELSST: u16 = 0x00FD;
pub const REC_LABEL: u16 = 0x0204;
pub const REC_NUMBER: u16 = 0x0203;
pub const REC_RK: u16 = 0x027E;
pub const REC_MULRK: u16 = 0x00BD;
pub const REC_FORMULA: u16 = 0x0006;
pub const REC_STRING: u16 = 0x0207;
pub const REC_BOOLERR: u16 = 0x0205;
pub const REC_BLANK: u16 = 0x0201;
pub const REC_MULBLANK: u16 = 0x00BE;
pub const REC_FORMAT: u16 = 0x041E;
pub const REC_XF: u16 = 0x00E0;
/// `FONT` — the faces the `XF` table points at.
pub const REC_FONT: u16 = 0x0031;
/// `PALETTE` — overrides the default colour table from index 8 on.
pub const REC_PALETTE: u16 = 0x0092;
/// `SHEETLAYOUT` ([MS-XLS] §2.4.208 `SheetExt`): a sheet's tab colour.
pub const REC_SHEETLAYOUT: u16 = 0x0862;
/// `Name` (MS-XLS §2.4.150): defined names, including `_FilterDatabase`.
pub const REC_NAME: u16 = 0x0018;
pub const REC_EXTERNSHEET: u16 = 0x0017;
pub const REC_SUPBOOK: u16 = 0x01AE;
/// `FILEPASS` — present exactly when the workbook is encrypted.
pub const REC_FILEPASS: u16 = 0x002F;
/// Records whose payload is never encrypted.
pub const REC_USREXCL: u16 = 0x0194;
pub const REC_FILELOCK: u16 = 0x0195;
pub const REC_INTERFACEHDR: u16 = 0x00E1;
/// Cell comment (`NOTE`).
/// `SETUP`: paper, scaling and the two header margins.
pub const REC_SETUP: u16 = 0x00A1;
/// `LEFTMARGIN`/`RIGHTMARGIN`/`TOPMARGIN`/`BOTTOMMARGIN`, each an `f64` in inches.
pub const REC_LEFTMARGIN: u16 = 0x0026;
pub const REC_RIGHTMARGIN: u16 = 0x0027;
pub const REC_TOPMARGIN: u16 = 0x0028;
pub const REC_BOTTOMMARGIN: u16 = 0x0029;
/// `HEADER`/`FOOTER`: `cch` (2), flags (1), characters.
pub const REC_HEADER: u16 = 0x0014;
pub const REC_FOOTER: u16 = 0x0015;
pub const REC_NOTE: u16 = 0x001C;
/// Drawing object (`OBJ`); comments carry one with `ot == 0x19`.
pub const REC_OBJ: u16 = 0x005D;
/// Text of the object that precedes it (`TXO`).
pub const REC_TXO: u16 = 0x01B6;
/// Hyperlink (`HLINK`).
pub const REC_HLINK: u16 = 0x01B8;
/// The tooltip that goes with the `HLINK` in front of it.
pub const REC_HLINK_TOOLTIP: u16 = 0x0800;
/// Data validation criteria (`Dv`).
pub const REC_DV: u16 = 0x01BE;
/// The header of the `Dv` list (`DVal`).
pub const REC_DVAL: u16 = 0x01B2;
/// One conditional formatting range (`CondFmt`), followed by its rules.
pub const REC_CONDFMT: u16 = 0x01B0;
/// One conditional formatting rule (`CF`).
pub const REC_CF: u16 = 0x01B1;
pub const REC_RRDINFO: u16 = 0x0196;
pub const REC_RRDHEAD: u16 = 0x0138;
/// RC4 blocks in a `.xls` stream are 1024 bytes.
pub const XLS_BLOCK_SIZE: usize = 1024;

/// Substream type from the `BOF.dt` field.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SheetKind {
    Worksheet,
    Chart,
    MacroSheet,
    Workspace,
    Unknown(u16),
}

impl SheetKind {
    fn from_dt(dt: u16) -> SheetKind {
        match dt {
            0x0005 => SheetKind::Workspace, // globals
            0x0010 => SheetKind::Worksheet,
            0x0020 => SheetKind::Chart,
            0x0040 => SheetKind::MacroSheet,
            other => SheetKind::Unknown(other),
        }
    }
}

/// A cached formula result (the value Excel shows before recalculation).
#[derive(Clone, Debug, PartialEq)]
pub enum CachedValue {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(u8),
}

#[derive(Clone, Debug, PartialEq)]
pub enum CellValue {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(u8),
    Formula {
        cached: CachedValue,
        /// Raw `rgce` tokens (formula RPN), undecoded.
        rgce: Vec<u8>,
        /// Decompiled infix text, e.g. `SUM(A1:A2)*2`. Empty when the tokens
        /// could not be decoded.
        text: String,
    },
}

/// One `XF` record: the formatting a cell points at with its `xf` index.
#[derive(Clone, Copy, Debug, Default)]
pub struct Xf {
    pub font: u16,
    /// Index into the workbook's `FORMAT` table (or the built-in table).
    pub ifmt: u16,
    /// Horizontal alignment (`alc`).
    pub align: Align,
    /// Vertical alignment (`alcV`).
    pub valign: VAlign,
    /// Text wraps inside the cell (`fWrap`).
    pub wrap: bool,
    /// Indent level, 0..=15 (`cIndent`).
    pub indent: u8,
    /// The four edges plus the two diagonals (`dg*` / `icv*`).
    pub border: BoxBorder,
    /// Background pattern and colours (`fls` / `icvFore` / `icvBack`).
    pub fill: Fill,
    /// The raw text-rotation byte (`trot`): 0 is horizontal, 1..=90 is
    /// counter-clockwise degrees, 91..=180 means clockwise `180 - trot` and
    /// 255 stacks the characters vertically (`docs/xls.md` §19.1).
    pub rotation: u8,
}

/// The eight colours every BIFF palette starts with, indices 0..=7.
const BUILTIN_COLOURS: [(u8, u8, u8); 8] = [
    (0x00, 0x00, 0x00),
    (0xFF, 0xFF, 0xFF),
    (0xFF, 0x00, 0x00),
    (0x00, 0xFF, 0x00),
    (0x00, 0x00, 0xFF),
    (0xFF, 0xFF, 0x00),
    (0xFF, 0x00, 0xFF),
    (0x00, 0xFF, 0xFF),
];

/// Horizontal alignment (`alc` in MS-XLS §3.9.11).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Align {
    #[default]
    General,
    Left,
    Centre,
    Right,
    Fill,
    Justify,
    CentreAcross,
    Distributed,
}

impl Align {
    /// The `alc` code for this alignment.
    pub fn code(self) -> u8 {
        match self {
            Align::General => 0,
            Align::Left => 1,
            Align::Centre => 2,
            Align::Right => 3,
            Align::Fill => 4,
            Align::Justify => 5,
            Align::CentreAcross => 6,
            Align::Distributed => 7,
        }
    }

    /// Decode an `alc` code; unknown codes fall back to [`Align::General`].
    pub fn from_code(code: u8) -> Self {
        match code & 0x7 {
            1 => Align::Left,
            2 => Align::Centre,
            3 => Align::Right,
            4 => Align::Fill,
            5 => Align::Justify,
            6 => Align::CentreAcross,
            7 => Align::Distributed,
            _ => Align::General,
        }
    }
}

/// Vertical alignment (`alcV`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum VAlign {
    Top,
    Centre,
    #[default]
    Bottom,
    Justify,
    Distributed,
}

impl VAlign {
    /// The `alcV` code for this alignment.
    pub fn code(self) -> u8 {
        match self {
            VAlign::Top => 0,
            VAlign::Centre => 1,
            VAlign::Bottom => 2,
            VAlign::Justify => 3,
            VAlign::Distributed => 4,
        }
    }

    /// Decode an `alcV` code; unknown codes fall back to [`VAlign::Bottom`].
    pub fn from_code(code: u8) -> Self {
        match code & 0x7 {
            0 => VAlign::Top,
            1 => VAlign::Centre,
            3 => VAlign::Justify,
            4 => VAlign::Distributed,
            _ => VAlign::Bottom,
        }
    }
}

/// A line style for one cell edge (`dgLeft` and friends). The numbers are the
/// `BorderStyle` codes of MS-XLS §2.4.272; `Hair` is 7, not 8.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum BorderStyle {
    #[default]
    None,
    Thin,
    Medium,
    Dashed,
    Dotted,
    Thick,
    Double,
    Hair,
}

impl BorderStyle {
    /// The 4-bit `dg*` code for this style.
    pub fn code(self) -> u8 {
        match self {
            BorderStyle::None => 0,
            BorderStyle::Thin => 1,
            BorderStyle::Medium => 2,
            BorderStyle::Dashed => 3,
            BorderStyle::Dotted => 4,
            BorderStyle::Thick => 5,
            BorderStyle::Double => 6,
            BorderStyle::Hair => 7,
        }
    }

    /// Decode a 4-bit `dg*` code; unknown codes fall back to
    /// [`BorderStyle::Thin`] so a border never silently disappears.
    pub fn from_code(code: u8) -> Self {
        match code & 0xF {
            0 => BorderStyle::None,
            1 => BorderStyle::Thin,
            2 => BorderStyle::Medium,
            3 => BorderStyle::Dashed,
            4 => BorderStyle::Dotted,
            5 => BorderStyle::Thick,
            6 => BorderStyle::Double,
            7 => BorderStyle::Hair,
            _ => BorderStyle::Thin,
        }
    }
}

/// One edge: a line style plus an optional colour (`None` = automatic).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Border {
    pub style: BorderStyle,
    /// `None` means "the window text colour", which is what Excel writes as
    /// `icv` 0x40 for borders (not 0x7FFF as `FONT.icv` does).
    pub colour: Option<(u8, u8, u8)>,
}

impl Border {
    /// A border of the given style in the automatic colour.
    pub fn new(style: BorderStyle) -> Self {
        Border { style, colour: None }
    }

    /// A thin border in the automatic colour.
    pub fn thin() -> Self {
        Border::new(BorderStyle::Thin)
    }

    /// Give the border an explicit colour.
    pub fn colour(self, rgb: (u8, u8, u8)) -> Self {
        Border { colour: Some(rgb), ..self }
    }

    /// Whether this edge draws anything.
    pub fn is_set(&self) -> bool {
        self.style != BorderStyle::None
    }
}

/// The four edges and two diagonals of a cell (`dgLeft` … `dgDiag`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct BoxBorder {
    pub left: Border,
    pub right: Border,
    pub top: Border,
    pub bottom: Border,
    /// Style of the diagonal line, shared by both directions.
    pub diagonal: Border,
    /// Diagonal from top-left to bottom-right (`grbitDiag` bit 0).
    pub diagonal_down: bool,
    /// Diagonal from bottom-left to top-right (`grbitDiag` bit 1).
    pub diagonal_up: bool,
}

impl BoxBorder {
    /// The same border on all four edges.
    pub fn all(border: Border) -> Self {
        BoxBorder { left: border, right: border, top: border, bottom: border, ..Self::default() }
    }

    /// The usual "box around this cell" with a thin line.
    pub fn thin_box() -> Self {
        BoxBorder::all(Border::thin())
    }

    /// Whether any edge or diagonal draws.
    pub fn is_set(&self) -> bool {
        self.left.is_set()
            || self.right.is_set()
            || self.top.is_set()
            || self.bottom.is_set()
            || self.diagonal.is_set()
    }
}

/// How the background of a cell is painted (`XF.fls`, MS-XLS `FillPattern`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Pattern {
    /// No fill at all.
    #[default]
    None,
    /// One solid colour (`fls = 1`).
    Solid,
    /// 50% grey (`fls = 2`).
    Gray50,
    /// 75% grey (`fls = 3`).
    Gray75,
    /// 25% grey (`fls = 4`).
    Gray25,
    /// Horizontal stripes, dark on light.
    DarkHorizontal,
    /// Vertical stripes, dark on light.
    DarkVertical,
    /// Diagonal stripes, dark on light.
    DarkDown,
    /// Anti-diagonal stripes, dark on light.
    DarkUp,
    /// Grid, dark on light.
    DarkGrid,
    /// Diagonal grid, dark on light.
    DarkTrellis,
    /// Horizontal stripes, light on dark.
    LightHorizontal,
    /// Vertical stripes, light on dark.
    LightVertical,
    /// Diagonal stripes, light on dark.
    LightDown,
    /// Anti-diagonal stripes, light on dark.
    LightUp,
    /// Grid, light on dark.
    LightGrid,
    /// Diagonal grid, light on dark.
    LightTrellis,
    /// 12.5% grey.
    Gray125,
    /// 6.25% grey.
    Gray625,
}

impl Pattern {
    /// The `fls` code Excel stores.
    pub fn code(self) -> u8 {
        match self {
            Pattern::None => 0,
            Pattern::Solid => 1,
            Pattern::Gray50 => 2,
            Pattern::Gray75 => 3,
            Pattern::Gray25 => 4,
            Pattern::DarkHorizontal => 5,
            Pattern::DarkVertical => 6,
            Pattern::DarkDown => 7,
            Pattern::DarkUp => 8,
            Pattern::DarkGrid => 9,
            Pattern::DarkTrellis => 10,
            Pattern::LightHorizontal => 11,
            Pattern::LightVertical => 12,
            Pattern::LightDown => 13,
            Pattern::LightUp => 14,
            Pattern::LightGrid => 15,
            Pattern::LightTrellis => 16,
            Pattern::Gray125 => 17,
            Pattern::Gray625 => 18,
        }
    }

    /// The pattern for an `fls` code; unknown codes read back as [`Pattern::None`].
    pub fn from_code(code: u8) -> Self {
        match code {
            1 => Pattern::Solid,
            2 => Pattern::Gray50,
            3 => Pattern::Gray75,
            4 => Pattern::Gray25,
            5 => Pattern::DarkHorizontal,
            6 => Pattern::DarkVertical,
            7 => Pattern::DarkDown,
            8 => Pattern::DarkUp,
            9 => Pattern::DarkGrid,
            10 => Pattern::DarkTrellis,
            11 => Pattern::LightHorizontal,
            12 => Pattern::LightVertical,
            13 => Pattern::LightDown,
            14 => Pattern::LightUp,
            15 => Pattern::LightGrid,
            16 => Pattern::LightTrellis,
            17 => Pattern::Gray125,
            18 => Pattern::Gray625,
            _ => Pattern::None,
        }
    }
}

/// A cell's background (`fls` plus `icvFore`/`icvBack`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Fill {
    pub pattern: Pattern,
    /// The pattern colour — the fill colour itself for [`Pattern::Solid`].
    pub fore: Option<(u8, u8, u8)>,
    /// The colour behind the pattern.
    pub back: Option<(u8, u8, u8)>,
}

impl Fill {
    /// A solid background of `colour`.
    pub fn solid(colour: (u8, u8, u8)) -> Self {
        Fill { pattern: Pattern::Solid, fore: Some(colour), back: None }
    }

    /// Whether anything is painted.
    pub fn is_set(&self) -> bool {
        self.pattern != Pattern::None
    }
}

/// The 56 colours a workbook uses when it writes no `PALETTE` record, indices
/// 8..=63. Excel's own files rely on this table all the time.
const DEFAULT_PALETTE: [(u8, u8, u8); 56] = [
    (0x00, 0x00, 0x00), // 8
    (0xFF, 0xFF, 0xFF), // 9
    (0xFF, 0x00, 0x00), // 10 red
    (0x00, 0xFF, 0x00), // 11 green
    (0x00, 0x00, 0xFF), // 12 blue
    (0xFF, 0xFF, 0x00), // 13 yellow
    (0xFF, 0x00, 0xFF), // 14 magenta
    (0x00, 0xFF, 0xFF), // 15 cyan
    (0x80, 0x00, 0x00), // 16
    (0x00, 0x80, 0x00), // 17
    (0x00, 0x00, 0x80), // 18
    (0x80, 0x80, 0x00), // 19
    (0x80, 0x00, 0x80), // 20
    (0x00, 0x80, 0x80), // 21
    (0xC0, 0xC0, 0xC0), // 22
    (0x80, 0x80, 0x80), // 23
    (0x99, 0x99, 0xFF), // 24
    (0x99, 0x33, 0x66), // 25
    (0xFF, 0xFF, 0xCC), // 26
    (0xCC, 0xFF, 0xFF), // 27
    (0x66, 0x00, 0x66), // 28
    (0xFF, 0x80, 0x80), // 29
    (0x00, 0x66, 0xCC), // 30
    (0xCC, 0xCC, 0xFF), // 31
    (0x00, 0x00, 0x80), // 32
    (0xFF, 0x00, 0xFF), // 33
    (0xFF, 0xFF, 0x00), // 34
    (0x00, 0xFF, 0xFF), // 35
    (0x80, 0x00, 0x80), // 36
    (0x80, 0x00, 0x00), // 37
    (0x00, 0x80, 0x80), // 38
    (0x00, 0x00, 0xFF), // 39
    (0x00, 0xCC, 0xFF), // 40
    (0xCC, 0xFF, 0xFF), // 41
    (0xCC, 0xFF, 0xCC), // 42
    (0xFF, 0xFF, 0x99), // 43
    (0x99, 0xCC, 0xFF), // 44
    (0xFF, 0x99, 0xCC), // 45
    (0xCC, 0x99, 0xFF), // 46
    (0xFF, 0xCC, 0x99), // 47
    (0x33, 0x66, 0xFF), // 48
    (0x33, 0xCC, 0xCC), // 49
    (0x99, 0xCC, 0x00), // 50
    (0xFF, 0xCC, 0x00), // 51
    (0xFF, 0x99, 0x00), // 52
    (0xFF, 0x66, 0x00), // 53
    (0x66, 0x66, 0x99), // 54
    (0x96, 0x96, 0x96), // 55
    (0x00, 0x33, 0x66), // 56
    (0x33, 0x99, 0x66), // 57
    (0x00, 0x33, 0x00), // 58
    (0x33, 0x33, 0x00), // 59
    (0x99, 0x33, 0x00), // 60
    (0x99, 0x33, 0x66), // 61
    (0x33, 0x33, 0x99), // 62
    (0x33, 0x33, 0x33), // 63
];

/// The 56 colours a workbook without a `PALETTE` record uses, indices 8..=63
/// (`docs/xls.md` §18).
pub fn builtin_palette() -> &'static [(u8, u8, u8); 56] {
    &DEFAULT_PALETTE
}

/// One `FONT` record: the face a cell's `XF` points at with its `font` index.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Font {
    pub name: String,
    /// Point size (`dyHeight / 20`).
    pub size: f64,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strikeout: bool,
    /// Index into the workbook palette; `0x7FFF` means "automatic".
    pub colour_index: u16,
    /// Resolved [`colour_index`](Self::colour_index), when the palette names it.
    pub colour: Option<(u8, u8, u8)>,
}

impl Font {
    /// The face our writer puts in `FONT` record 0: Arial 10, nothing set.
    pub fn default_face() -> Font {
        Font { name: "Arial".into(), size: 10.0, colour_index: 0x7FFF, ..Font::default() }
    }
}

impl std::fmt::Display for CachedValue {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            CachedValue::Blank => Ok(()),
            CachedValue::Number(n) => write!(f, "{}", format_number(*n)),
            CachedValue::Text(s) => f.write_str(s),
            CachedValue::Bool(b) => write!(f, "{}", if *b { "TRUE" } else { "FALSE" }),
            CachedValue::Error(c) => write!(f, "#ERR{}", c),
        }
    }
}

impl std::fmt::Display for CellValue {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            CellValue::Blank => Ok(()),
            CellValue::Number(n) => write!(f, "{}", format_number(*n)),
            CellValue::Text(s) => f.write_str(s),
            CellValue::Bool(b) => write!(f, "{}", if *b { "TRUE" } else { "FALSE" }),
            CellValue::Error(c) => write!(f, "#ERR{}", c),
            CellValue::Formula { cached, text, .. } => {
                if text.is_empty() {
                    write!(f, "{cached}")
                } else {
                    write!(f, "={text}")
                }
            }
        }
    }
}

/// Print 3.0 as `3` but keep fractional digits, the way Excel's grid does.
fn format_number(n: f64) -> String {
    if n.fract() == 0.0 && n.abs() < 1e15 {
        format!("{}", n as i64)
    } else {
        format!("{n}")
    }
}

#[derive(Clone, Debug)]
pub struct Cell {
    pub row: u16,
    pub col: u16,
    pub xf: u16,
    pub value: CellValue,
    /// Rich-text runs of that character data, for fonts
    /// (`docs/xls.md` §36). The default struct value for cells you construct
    /// yourself is none.
    pub runs: Option<RichText>,
}

/// Per-character fonts of a shared string: a `(ich, Font)` pair per run, where
/// `ich` is the character offset the font starts at (the text before the first
/// run keeps the cell's own font).
pub type RichText = Vec<(u16, Font)>;

/// How a sheet is printed.
///
/// Margins are inches, the unit the `*MARGIN` records use; `paper_size` is the
/// `iPaperSize` code from `SETUP` (9 is A4, 1 is US Letter). Excel records
/// landscape by *clearing* bit 1 of `SETUP.grbit` -- portrait is `0x0002`,
/// landscape `0x0000`, which is the opposite of what the field name suggests
/// (`docs/xls.md` §24).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct PrintSetup {
    pub landscape: bool,
    /// `iPaperSize`: 9 = A4, 1 = Letter.
    pub paper_size: u16,
    pub left_margin: f64,
    pub right_margin: f64,
    pub top_margin: f64,
    pub bottom_margin: f64,
    /// Header text; Excel stores its centring code `&C` in front.
    pub header: String,
    pub footer: String,
}

impl PrintSetup {
    /// A4, portrait, one-inch margins.
    pub fn a4() -> Self {
        PrintSetup {
            landscape: false,
            paper_size: 9,
            left_margin: 0.75,
            right_margin: 0.75,
            top_margin: 1.0,
            bottom_margin: 1.0,
            header: String::new(),
            footer: String::new(),
        }
    }
}

#[derive(Clone, Debug)]
pub struct Sheet {
    pub name: String,
    pub kind: SheetKind,
    /// Absolute offset of the sheet's `BOF` record in the workbook stream.
    pub offset: u32,
    pub cells: Vec<Cell>,
    /// Merged ranges, column widths, row heights and frozen panes.
    pub furniture: Furniture,
    /// Cell comments (`NOTE` + `OBJ` + `TXO`), in file order.
    pub comments: Vec<Comment>,
    /// Hyperlinks (`HLINK`), in file order.
    pub hyperlinks: Vec<Hyperlink>,
    /// Data validation rules (`Dv`), in file order.
    pub validations: Vec<Validation>,
    /// The AutoFilter range, if the sheet has one (`_FilterDatabase`).
    pub filter: Option<AutoFilter>,
    /// How the sheet prints: `SETUP`, the four margins and the header/footer.
    pub print: Option<PrintSetup>,
    /// The cells the sheet prints (`_xlnm.Print_Area`), 0-based and inclusive.
    pub print_area: Option<PrintArea>,
    /// Rows and columns repeated on every printed page (`_xlnm.Print_Titles`).
    pub print_titles: Option<PrintTitles>,
    /// `PROTECT` was set: the sheet's cells are protected.
    pub protected: bool,
    /// The hash stored in `PASSWORD`, when the sheet has one.
    pub password_hash: Option<u16>,
    /// Conditional formatting ranges and their rules (`CondFmt` + `CF`).
    pub conditional: Vec<ConditionalRange>,
    /// `BOUNDSHEET.hsState != 0`: Excel keeps the tab but hides it.
    pub hidden: bool,
    /// The tab's colour (`SHEETLAYOUT`), if it has one.
    pub tab_colour: Option<(u8, u8, u8)>,
}

/// One conditional formatting range (`CondFmt`) and the rules over it (`CF`).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ConditionalRange {
    /// Top-left and bottom-right corner of the range, 0-based.
    pub first: (u16, u16),
    pub last: (u16, u16),
    pub rules: Vec<ConditionalRule>,
}

/// What a conditional rule compares (`CF.ct`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum RuleKind {
    /// Compare the cell value (`ct = 1`).
    #[default]
    CellValue,
    /// Evaluate a formula (`ct = 2`).
    Formula,
}

/// The comparison a cell-value rule makes (`CF.cp`).
///
/// The codes are one higher than [`ValidationOperator`]'s because `cp` starts
/// at 1 (`docs/xls.md` §29).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum ConditionOperator {
    #[default]
    Between,
    NotBetween,
    Equal,
    NotEqual,
    Greater,
    Less,
    GreaterEqual,
    LessEqual,
}

impl ConditionOperator {
    pub fn code(self) -> u8 {
        match self {
            ConditionOperator::Between => 1,
            ConditionOperator::NotBetween => 2,
            ConditionOperator::Equal => 3,
            ConditionOperator::NotEqual => 4,
            ConditionOperator::Greater => 5,
            ConditionOperator::Less => 6,
            ConditionOperator::GreaterEqual => 7,
            ConditionOperator::LessEqual => 8,
        }
    }

    pub fn from_code(code: u8) -> Self {
        match code {
            2 => ConditionOperator::NotBetween,
            3 => ConditionOperator::Equal,
            4 => ConditionOperator::NotEqual,
            5 => ConditionOperator::Greater,
            6 => ConditionOperator::Less,
            7 => ConditionOperator::GreaterEqual,
            8 => ConditionOperator::LessEqual,
            _ => ConditionOperator::Between,
        }
    }
}

/// One conditional formatting rule (`CF`).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ConditionalRule {
    pub kind: RuleKind,
    pub operator: ConditionOperator,
    /// The value (or formula) the rule tests; empty when the file left it so.
    pub formula1: String,
    /// The second bound of a between rule.
    pub formula2: String,
    /// What the rule paints when it matches (`DXFN`).
    pub format: Dxf,
}

/// A differential format (`DXFN`): only the attributes a rule changes.
///
/// `None` in a field means "the file did not change this", which is what makes
/// a differential format different from an [`Xf`].
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Dxf {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strikeout: Option<bool>,
    /// The text colour.
    pub colour: Option<(u8, u8, u8)>,
    pub fill: Option<Fill>,
    pub border: Option<BoxBorder>,
}

impl Dxf {
    /// Make the text bold.
    pub fn bold(mut self) -> Self {
        self.bold = Some(true);
        self
    }

    /// Make the text italic.
    pub fn italic(mut self) -> Self {
        self.italic = Some(true);
        self
    }

    /// Colour the text.
    pub fn colour(mut self, rgb: (u8, u8, u8)) -> Self {
        self.colour = Some(rgb);
        self
    }

    /// Fill the cell.
    pub fn fill(mut self, fill: Fill) -> Self {
        self.fill = Some(fill);
        self
    }

    /// Fill the cell with one solid colour.
    pub fn background(mut self, rgb: (u8, u8, u8)) -> Self {
        self.fill = Some(Fill::solid(rgb));
        self
    }

    /// Draw a border.
    pub fn border(mut self, border: BoxBorder) -> Self {
        self.border = Some(border);
        self
    }
}

/// The cells a sheet prints, 0-based and inclusive.
///
/// Stored as the built-in name `_xlnm.Print_Area`, not as a sheet record: the
/// name's token stream holds a `ptgArea3d` naming the range.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct PrintArea {
    pub first: (u16, u16),
    pub last: (u16, u16),
}

/// Rows and columns repeated on every printed page.
///
/// Also a built-in name (`_xlnm.Print_Titles`). The dimension that is not
/// repeated is stored as "everything": rows `0..0xFFFF` when only columns are
/// repeated, columns `0..0xFF` when only rows are.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct PrintTitles {
    pub rows: Option<(u16, u16)>,
    pub cols: Option<(u16, u16)>,
}

/// The range an AutoFilter covers, 0-based and inclusive.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct AutoFilter {
    pub first: (u16, u16),
    pub last: (u16, u16),
}

/// One cell comment.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Comment {
    pub row: u16,
    pub col: u16,
    /// The name Excel shows in the comment box (`NOTE.stAuthor`).
    pub author: String,
    pub text: String,
    /// The font each stretch of [`text`](Self::text) is drawn in, when the
    /// note styles part of itself (`docs/xls.md` §32.5). Empty when the whole
    /// note uses the box's default face.
    pub runs: Vec<(u16, Font)>,
    /// The box's top-left corner, as the `(row, column)` it sits in
    /// (`docs/xls.md` §32.6); `None` when the sheet carries no drawing for
    /// this note.
    pub at: Option<(u16, u16)>,
    /// The box's bottom-right corner, the cell that corner sits in.
    pub to: Option<(u16, u16)>,
}

/// One hyperlink (`HLINK`, MS-XLS §2.1.7.2).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Hyperlink {
    /// Top-left and bottom-right corner of the anchored range, 0-based.
    pub first: (u16, u16),
    pub last: (u16, u16),
    /// Where the link points: a URL, a `mailto:` address or a `file:` path.
    /// Empty for a link that only jumps inside the workbook.
    pub url: String,
    /// Where the link jumps inside the workbook, e.g. `Sheet2!A1` or `A1`.
    /// Empty for a link that only names an address.
    pub sub_address: String,
    /// The tooltip Excel shows when the pointer rests on the cell.
    pub tip: String,
    /// The friendly name Excel shows instead of the address (may be empty).
    pub text: String,
}

/// What a data validation checks (`Dv.valType`, MS-XLS §2.4.95).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum ValidationKind {
    #[default]
    Any,
    Whole,
    Decimal,
    List,
    Date,
    Time,
    TextLength,
    Custom,
}

impl ValidationKind {
    pub fn code(self) -> u32 {
        match self {
            ValidationKind::Any => 0,
            ValidationKind::Whole => 1,
            ValidationKind::Decimal => 2,
            ValidationKind::List => 3,
            ValidationKind::Date => 4,
            ValidationKind::Time => 5,
            ValidationKind::TextLength => 6,
            ValidationKind::Custom => 7,
        }
    }

    pub fn from_code(code: u32) -> Self {
        match code {
            1 => ValidationKind::Whole,
            2 => ValidationKind::Decimal,
            3 => ValidationKind::List,
            4 => ValidationKind::Date,
            5 => ValidationKind::Time,
            6 => ValidationKind::TextLength,
            7 => ValidationKind::Custom,
            _ => ValidationKind::Any,
        }
    }
}

/// The relational operator of a validation (`typOperator`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum ValidationOperator {
    #[default]
    Between,
    NotBetween,
    Equal,
    NotEqual,
    Greater,
    Less,
    GreaterEqual,
    LessEqual,
}

impl ValidationOperator {
    pub fn code(self) -> u32 {
        match self {
            ValidationOperator::Between => 0,
            ValidationOperator::NotBetween => 1,
            ValidationOperator::Equal => 2,
            ValidationOperator::NotEqual => 3,
            ValidationOperator::Greater => 4,
            ValidationOperator::Less => 5,
            ValidationOperator::GreaterEqual => 6,
            ValidationOperator::LessEqual => 7,
        }
    }

    pub fn from_code(code: u32) -> Self {
        match code {
            1 => ValidationOperator::NotBetween,
            2 => ValidationOperator::Equal,
            3 => ValidationOperator::NotEqual,
            4 => ValidationOperator::Greater,
            5 => ValidationOperator::Less,
            6 => ValidationOperator::GreaterEqual,
            7 => ValidationOperator::LessEqual,
            _ => ValidationOperator::Between,
        }
    }
}

/// Which icon the error alert shows (`errStyle`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum ErrorStyle {
    #[default]
    Stop,
    Warning,
    Information,
}

impl ErrorStyle {
    pub fn code(self) -> u32 {
        match self {
            ErrorStyle::Stop => 0,
            ErrorStyle::Warning => 1,
            ErrorStyle::Information => 2,
        }
    }

    pub fn from_code(code: u32) -> Self {
        match code {
            1 => ErrorStyle::Warning,
            2 => ErrorStyle::Information,
            _ => ErrorStyle::Stop,
        }
    }
}

/// One data validation rule (`Dv`, MS-XLS §2.4.95): what a range accepts and
/// what Excel says when it does not.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Validation {
    /// The range the rule covers, 0-based.
    pub first: (u16, u16),
    pub last: (u16, u16),
    pub kind: ValidationKind,
    pub operator: ValidationOperator,
    pub error_style: ErrorStyle,
    /// Empty cells are accepted.
    pub allow_blank: bool,
    /// Show the in-cell drop-down (only meaningful for lists).
    pub show_dropdown: bool,
    /// The input prompt, shown when the cell is selected.
    pub prompt_title: String,
    pub prompt: String,
    /// The error alert, shown when the value is rejected.
    pub error_title: String,
    pub error: String,
    /// Bounds: a number, a `=range` reference, or (for lists) the choices
    /// separated by `, `.
    pub formula1: String,
    pub formula2: String,
}

/// What a sheet looks like beyond its cells: MS-XLS `MERGEDCELLS`, `COLINFO`,
/// `ROW`, `PANE` and `WINDOW2` (`docs/xls.md` §15.4、§31).
#[derive(Clone, Debug, PartialEq)]
pub struct Furniture {
    /// Merged ranges as `(first_row, last_row, first_col, last_col)`.
    pub merged: Vec<(u16, u16, u16, u16)>,
    /// `(column, coldx)`; `coldx` is the width in 1/256 of a character.
    pub columns: Vec<(u16, u16)>,
    /// `(row, miyRw)`; `miyRw` is the height in twips (1/20 point).
    pub rows: Vec<(u16, u16)>,
    /// `(rows, columns)` frozen at the top-left corner, when panes are frozen.
    pub frozen: Option<(u16, u16)>,
    /// Columns the user hid, in file order.
    pub hidden_columns: Vec<u16>,
    /// Rows the user hid, in file order.
    pub hidden_rows: Vec<u16>,
    /// `(row, level, collapsed)` outline entries, level 0 = outside the group.
    pub outlined_rows: Vec<(u16, u8, bool)>,
    /// `(column, level, collapsed)` outline entries.
    pub outlined_columns: Vec<(u16, u8, bool)>,
    /// Gridlines are shown (Excel's default).
    pub gridlines: bool,
    /// Row and column headings are shown (Excel's default).
    pub headings: bool,
    /// The outline symbols are shown in the margin (Excel's default).
    pub outline_symbols: bool,
    /// Window zoom in percent.
    pub zoom: u16,
}

impl Default for Furniture {
    fn default() -> Self {
        Furniture {
            merged: Vec::new(),
            columns: Vec::new(),
            rows: Vec::new(),
            frozen: None,
            hidden_columns: Vec::new(),
            hidden_rows: Vec::new(),
            outlined_rows: Vec::new(),
            outlined_columns: Vec::new(),
            // `WINDOW2` is written for every sheet, and these are the values a
            // plain sheet carries.
            gridlines: true,
            headings: true,
            outline_symbols: true,
            zoom: 100,
        }
    }
}

impl Sheet {
    pub fn cell(&self, row: u16, col: u16) -> Option<&Cell> {
        self.cells.iter().find(|c| c.row == row && c.col == col)
    }
    /// Cells in row-major order.
    pub fn sorted_cells(&self) -> Vec<&Cell> {
        let mut v: Vec<&Cell> = self.cells.iter().collect();
        v.sort_by_key(|c| (c.row, c.col));
        v
    }

    /// Cells grouped by row (rows and cells ascending), for grid printing.
    pub fn rows(&self) -> Vec<Vec<&Cell>> {
        let mut rows: Vec<Vec<&Cell>> = Vec::new();
        for cell in self.sorted_cells() {
            match rows.last_mut() {
                Some(r) if r[0].row == cell.row => r.push(cell),
                _ => rows.push(vec![cell]),
            }
        }
        rows
    }
}

#[derive(Clone, Debug)]
pub struct Workbook {
    pub biff_version: u16,
    pub codepage: u16,
    /// true = 1904 date system (Mac), false = 1900.
    pub date_1904: bool,
    pub sst: Vec<String>,
    /// Rich-text runs of each pool entry, index for index with [`sst`](Self::sst).
    ///
    /// A run is `(ich, ifnt)`: the character offset inside the string where a
    /// font starts, and the index into [`fonts`](Self::fonts) it uses until the
    /// next run (`docs/xls.md` §36). A string drawn in one font has no runs.
    pub sst_runs: Vec<Vec<(u16, u16)>>,
    /// `FORMAT` records: `ifmt` → format code. Overrides [`numfmt::builtin`].
    pub formats: HashMap<u16, String>,
    /// `XF` records, indexed by the `xf` field of a cell.
    pub xfs: Vec<Xf>,
    /// `FONT` records, indexed by [`Xf::font`].
    pub fonts: Vec<Font>,
    /// `PALETTE` overrides: colour index -> RGB.
    pub palette: HashMap<u16, (u8, u8, u8)>,
    /// Defined names (`NAME` records) as text, 1-based as `ptgName` indexes
    /// them. `_xlnm.Print_Area` shows up as `Print_Area`.
    pub names: Vec<String>,
    /// The same names with their formula and flags (`docs/xls.md` §35).
    pub defined_names: Vec<DefinedName>,
    /// `EXTERNSHEET` entries resolved to text (`Sheet2`, `[Book]Sheet1`, …).
    pub extern_sheets: Vec<String>,
    pub sheets: Vec<Sheet>,
    /// Charts, in stream order. A chart sheet also has an entry in `sheets`
    /// with `kind == SheetKind::Chart` and the same `offset`.
    pub charts: Vec<chart::Chart>,
    /// The encryption scheme, when the workbook was password protected.
    pub encryption: Option<office_crypto::Scheme>,
    /// The `SummaryInformation` property set: title, author, keywords and the
    /// rest of the File > Properties dialog.
    pub summary: Option<office_oleps::Summary>,
    /// The `DocumentSummaryInformation` property set: company and manager.
    pub doc_summary: Option<office_oleps::DocSummary>,
}

impl Workbook {
    pub fn sheet(&self, name: &str) -> Option<&Sheet> {
        self.sheets.iter().find(|s| s.name == name)
    }

    /// The font a cell's `xf` points at.
    pub fn font(&self, xf: u16) -> Option<&Font> {
        let xf = self.xfs.get(xf as usize)?;
        self.fonts.get(xf.font as usize)
    }

    /// The format code a cell's `xf` points at, custom records first.
    pub fn format_code(&self, xf: u16) -> Option<&str> {
        let xf = self.xfs.get(xf as usize)?;
        self.formats
            .get(&xf.ifmt)
            .map(|s| s.as_str())
            .or_else(|| numfmt::builtin(xf.ifmt))
    }

    /// What the grid shows for a cell: dates rendered as dates, percentages as
    /// percentages, formula cells as their cached result.
    pub fn cell_text(&self, cell: &Cell) -> String {
        match &cell.value {
            CellValue::Number(n) => match self.format_code(cell.xf) {
                Some(code) => numfmt::format_value(*n, code, self.date_1904),
                None => format_number(*n),
            },
            // A decompiled formula is more informative than its cached value,
            // and that is what Excel's "show formulas" mode displays too.
            CellValue::Formula { text, .. } if !text.is_empty() => format!("={text}"),
            CellValue::Formula { cached, .. } => match cached {
                CachedValue::Number(n) => match self.format_code(cell.xf) {
                    Some(code) => numfmt::format_value(*n, code, self.date_1904),
                    None => format_number(*n),
                },
                other => other.to_string(),
            },
            other => other.to_string(),
        }
    }

    /// The decompiled formula of a cell, if it has one.
    pub fn formula_text<'a>(&self, cell: &'a Cell) -> Option<&'a str> {
        match &cell.value {
            CellValue::Formula { text, .. } if !text.is_empty() => Some(text),
            _ => None,
        }
    }

    /// All sheets as tab-separated text, each prefixed by `== name ==`.
    pub fn plain_text(&self) -> String {
        let mut out = String::new();
        for sheet in &self.sheets {
            out.push_str(&format!("== {} ==\n", sheet.name));
            for row in sheet.rows() {
                let mut first = true;
                for cell in row {
                    if !first {
                        out.push('\t');
                    }
                    first = false;
                    out.push_str(&self.cell_text(cell));
                }
                out.push('\n');
            }
        }
        out
    }
}

/// One BIFF record.
#[derive(Clone, Copy, Debug)]
pub struct Record<'a> {
    pub offset: usize,
    pub kind: u16,
    pub data: &'a [u8],
}

/// Iterate records; stops at a truncated header rather than panicking.
pub fn records(data: &[u8]) -> Vec<Record<'_>> {
    let mut out = Vec::new();
    let mut pos = 0usize;
    while pos + 4 <= data.len() {
        let kind = u16::from_le_bytes([data[pos], data[pos + 1]]);
        let len = u16::from_le_bytes([data[pos + 2], data[pos + 3]]) as usize;
        let start = pos + 4;
        let end = start + len;
        if end > data.len() {
            break;
        }
        out.push(Record {
            offset: pos,
            kind,
            data: &data[start..end],
        });
        pos = end;
    }
    out
}

/// Open and parse a `.xls` file from disk.
pub fn open<P: AsRef<std::path::Path>>(path: P) -> Result<Workbook> {
    let bytes = std::fs::read(path).map_err(CfbError::Io)?;
    parse(&bytes)
}

/// Parse a `.xls` file from its raw bytes (the CFB container).
pub fn parse(bytes: &[u8]) -> Result<Workbook> {
    let cfb = Cfb::parse(bytes.to_vec())?;
    let stream = cfb
        .stream("Workbook")
        .or_else(|_| cfb.stream("Book"))
        .map_err(|_| Error::NoWorkbookStream)?;
    let mut wb = parse_stream(&stream)?;
    wb.summary = cfb
        .stream(office_oleps::SUMMARY_STREAM)
        .ok()
        .and_then(|data| office_oleps::Summary::from_bytes(&data));
    wb.doc_summary = cfb
        .stream(office_oleps::DOC_SUMMARY_STREAM)
        .ok()
        .and_then(|data| office_oleps::DocSummary::from_bytes(&data));
    Ok(wb)
}

/// Open a password protected `.xls` file from disk.
pub fn open_with_password<P: AsRef<std::path::Path>>(path: P, password: &str) -> Result<Workbook> {
    let bytes = std::fs::read(path).map_err(CfbError::Io)?;
    parse_with_password(&bytes, password)
}

/// Parse a password protected `.xls` file from its raw bytes.
pub fn parse_with_password(bytes: &[u8], password: &str) -> Result<Workbook> {
    let cfb = Cfb::parse(bytes.to_vec())?;
    let stream = cfb
        .stream("Workbook")
        .or_else(|_| cfb.stream("Book"))
        .map_err(|_| Error::NoWorkbookStream)?;
    let mut wb = parse_stream_with_password(&stream, password)?;
    // The property sets are never encrypted: they live beside the workbook
    // stream in the container.
    wb.summary = cfb
        .stream(office_oleps::SUMMARY_STREAM)
        .ok()
        .and_then(|data| office_oleps::Summary::from_bytes(&data));
    wb.doc_summary = cfb
        .stream(office_oleps::DOC_SUMMARY_STREAM)
        .ok()
        .and_then(|data| office_oleps::DocSummary::from_bytes(&data));
    Ok(wb)
}

/// Parse a raw BIFF stream, decrypting it with `password` when it is protected.
pub fn parse_stream_with_password(stream: &[u8], password: &str) -> Result<Workbook> {
    // A password supplied for an unprotected workbook is not an error: the file
    // is simply read as-is (the CLI always passes `--password` through).
    if !records(stream).iter().any(|r| r.kind == REC_FILEPASS) {
        return parse_stream_inner(stream, true);
    }
    let (plain, scheme) = decrypt_stream(stream, password)?;
    let mut wb = parse_stream_inner(&plain, true)?;
    wb.encryption = Some(scheme);
    Ok(wb)
}

/// Decrypt a `Workbook` stream and drop the `FILEPASS` record.
///
/// The whole stream is encrypted in 1024-byte RC4 blocks numbered from offset
/// 0, headers included, and then a handful of records are written back in the
/// clear so a reader can still walk the file: `BOF`, `FILEPASS`, `UsrExcl`,
/// `FileLock`, `InterfaceHdr`, `RRDInfo`, `RRDHead`, plus the first four
/// payload bytes of every `BoundSheet8` (`lbPlyPos`).
fn decrypt_stream(stream: &[u8], password: &str) -> Result<(Vec<u8>, office_crypto::Scheme)> {
    let recs = records(stream);
    let filepass = recs
        .iter()
        .find(|r| r.kind == REC_FILEPASS)
        .ok_or(Error::BadRecord("no FILEPASS record"))?;
    // FILEPASS payload: wEncryptionType (u16), then the version pair and the
    // rest of the header exactly as `.doc` stores it.
    let payload = filepass.data;
    // BIFF5 (Excel 5.0/95) writes a four-byte payload — the key and the
    // verifier, with no `wEncryptionType` field at all, because XOR was the
    // only scheme those versions had. Measured on a Microsoft-written file.
    if payload.len() == 4 {
        return decrypt_xor_stream(stream, password, &recs, filepass);
    }
    if payload.len() < 6 {
        return Err(Error::Truncated("FILEPASS"));
    }
    // `wEncryptionType` 0 selects XOR obfuscation, whose header is just the key
    // and the verifier — it does not share the RC4 layout.
    if payload[0] == 0 && payload[1] == 0 {
        return decrypt_xor_stream(stream, password, &recs, filepass);
    }
    let header = office_crypto::parse_header(&payload[2..])?;
    if !header.scheme.verify(password) {
        return Err(Error::WrongPassword);
    }

    let mut plain = office_crypto::decrypt(&header.scheme, password, stream, XLS_BLOCK_SIZE)?;

    // Restore the parts that are stored in the clear, in place: every record
    // header is plaintext (otherwise the stream could not be walked), and a
    // handful of payloads are too.
    for r in &recs {
        let body = r.offset + 4;
        let len = r.data.len();
        plain[r.offset..body].copy_from_slice(&stream[r.offset..body]);
        let keep = match r.kind {
            REC_BOF
            | REC_FILEPASS
            | REC_USREXCL
            | REC_FILELOCK
            | REC_INTERFACEHDR
            | REC_RRDINFO
            | REC_RRDHEAD => len,
            REC_BOUNDSHEET => len.min(4),
            _ => 0,
        };
        if keep > 0 {
            plain[body..body + keep].copy_from_slice(&stream[body..body + keep]);
        }
    }
    Ok((plain, header.scheme))
}

/// Decrypt an XOR-obfuscated stream (MS-OFFCRYPTO "method 1").
///
/// As with RC4 the 4-byte record headers stay readable — without them the
/// stream could not be walked at all — but XOR also keeps whole payloads in the
/// clear: `BOF`, `FilePass`, `UsrExcl`, `FileLock`, `InterfaceHdr`, `RRDInfo`
/// and `RRDHead`. `BoundSheet8` keeps its first four payload bytes (`lbPlyPos`),
/// which is why its keystream index is shifted by 4.
fn decrypt_xor_stream(
    stream: &[u8],
    password: &str,
    recs: &[Record<'_>],
    filepass: &Record<'_>,
) -> Result<(Vec<u8>, office_crypto::Scheme)> {
    let payload = filepass.data;
    // Four-byte payloads are BIFF5 and carry no type field; six-byte ones are
    // BIFF8 and start with `wEncryptionType == 0`.
    let (key, verifier) = if payload.len() == 4 {
        (
            u16::from_le_bytes([payload[0], payload[1]]),
            u16::from_le_bytes([payload[2], payload[3]]),
        )
    } else {
        (
            u16::from_le_bytes([payload[2], payload[3]]),
            u16::from_le_bytes([payload[4], payload[5]]),
        )
    };
    if !office_crypto::xor::verify(password, verifier) {
        return Err(Error::WrongPassword);
    }
    let arr = office_crypto::xor::array(password);
    let mut plain = stream.to_vec();
    for r in recs {
        let total = 4 + r.data.len();
        match r.kind {
            // The record survives as a zeroed stub so the stream length and all
            // following offsets stay valid; only its type and payload go away.
            REC_FILEPASS => {
                plain[r.offset] = 0;
                plain[r.offset + 1] = 0;
                for b in plain[r.offset + 4..r.offset + total].iter_mut() {
                    *b = 0;
                }
            }
            REC_BOF | REC_USREXCL | REC_FILELOCK | REC_INTERFACEHDR | REC_RRDINFO
            | REC_RRDHEAD => {}
            REC_BOUNDSHEET => {
                let keep = r.data.len().min(4);
                let start = r.offset + 4 + keep;
                let end = r.offset + total;
                let run = office_crypto::xor::decrypt_run(&stream[start..end], &arr, start, true);
                plain[start..end].copy_from_slice(&run);
            }
            _ => {
                // Only the payload is obfuscated; the index is anchored at the
                // payload's end offset, so it is `offset + len`.
                let start = r.offset + 4;
                let run = office_crypto::xor::decrypt_run(&stream[start..r.offset + total], &arr, start, false);
                plain[start..r.offset + total].copy_from_slice(&run);
            }
        }
    }
    Ok((plain, office_crypto::Scheme::Xor { key }))
}

/// Parse the raw BIFF stream (no CFB involved).
pub fn parse_stream(stream: &[u8]) -> Result<Workbook> {
    parse_stream_inner(stream, false)
}

fn parse_stream_inner(stream: &[u8], decrypted: bool) -> Result<Workbook> {
    let recs = records(stream);
    if recs.is_empty() || recs[0].kind != REC_BOF {
        return Err(Error::BadRecord("stream does not start with BOF"));
    }
    let bof = recs[0].data;
    if bof.len() < 4 {
        return Err(Error::Truncated("BOF"));
    }
    // Every encrypted workbook carries a FILEPASS record before any content
    // record; the payload is unreadable without the password.
    if !decrypted && recs.iter().any(|r| r.kind == REC_FILEPASS) {
        return Err(Error::Encrypted);
    }
    let biff_version = u16::from_le_bytes([bof[0], bof[1]]);
    let biff8 = biff_version >= 0x0600;
    if !(0x0500..=0x0600).contains(&biff_version) {
        return Err(Error::UnsupportedBiff(biff_version));
    }

    let mut codepage = 1252u16;
    let mut date_1904 = false;
    let mut sst: Vec<String> = Vec::new();
    let mut sst_runs: Vec<Vec<(u16, u16)>> = Vec::new();
    let mut boundsheets: Vec<(u32, SheetKind, String, bool)> = Vec::new();
    let mut formats: HashMap<u16, String> = HashMap::new();
    let mut xfs: Vec<Xf> = Vec::new();
    // Raw `icv` indices of each XF's five borders, resolved once the palette is
    // known (`docs/xls.md` §19).
    let mut xf_colours: Vec<[u16; 5]> = Vec::new();
    // `(fls, icvFore | icvBack << 7)` of each XF, resolved with the palette too.
    let mut xf_fills: Vec<(u8, u16)> = Vec::new();
    let mut fonts: Vec<Font> = Vec::new();
    let mut palette: HashMap<u16, (u8, u8, u8)> = HashMap::new();
    // `NAME` payloads, decoded into [`DefinedName`] once `EXTERNSHEET` is known
    // (a name's formula may point through it).
    let mut name_records: Vec<(u16, String, &[u8])> = Vec::new();
    // EXTERNSHEET entries as (iSupBook, itabFirst, itabLast), resolved below.
    let mut extern_raw: Vec<(u16, u16, u16)> = Vec::new();
    // SUPBOOK: Some(name) for an external workbook, None for the internal one.
    let mut supbooks: Vec<Option<String>> = Vec::new();

    // ---- globals substream: everything up to the first EOF ----------------
    let mut i = 0usize;
    // `_FilterDatabase` names live in the globals substream and point at their
    // sheet by 1-based `itab` (`docs/xls.md` section 23).
    let mut filter_names: Vec<(u16, AutoFilter)> = Vec::new();
    let mut print_areas: Vec<(u16, PrintArea)> = Vec::new();
    let mut print_titles: Vec<(u16, PrintTitles)> = Vec::new();
    while i < recs.len() {
        let r = recs[i];
        match r.kind {
            REC_EOF => break,
            REC_CODEPAGE if r.data.len() >= 2 => {
                codepage = u16::from_le_bytes([r.data[0], r.data[1]]);
            }
            REC_DATEMODE if r.data.len() >= 2 => {
                date_1904 = u16::from_le_bytes([r.data[0], r.data[1]]) == 1;
            }
            REC_BOUNDSHEET => {
                if let Some(b) = parse_boundsheet(r.data, biff8) {
                    boundsheets.push(b);
                }
            }
            REC_FORMAT if r.data.len() >= 3 => {
                if let Some((ifmt, code)) = parse_format(r.data, biff8) {
                    formats.insert(ifmt, code);
                }
            }
            REC_XF if r.data.len() >= 4 => {
                // font u16, ifmt u16, then alignment/border/fill bytes.
                let mut xf = Xf {
                    font: u16::from_le_bytes([r.data[0], r.data[1]]),
                    ifmt: u16::from_le_bytes([r.data[2], r.data[3]]),
                    ..Xf::default()
                };
                // BIFF8 XF is 20 bytes; older writers truncate, so read what is
                // there and leave the rest at its default (`docs/xls.md` §19).
                if r.data.len() >= 20 {
                    let d = r.data;
                    let u16_at = |i: usize| u16::from_le_bytes([d[i], d[i + 1]]);
                    let tail = u32::from_le_bytes([d[14], d[15], d[16], d[17]]);
                    let dg = u16_at(10);
                    let icv = u16_at(12);
                    xf.align = Align::from_code(d[6]);
                    xf.wrap = d[6] & 0x08 != 0;
                    xf.valign = VAlign::from_code(d[6] >> 4);
                    xf.indent = d[8] & 0x0F;
                    xf.rotation = d[7];
                    xf.border = BoxBorder {
                        left: Border { style: BorderStyle::from_code((dg & 0xF) as u8), colour: None },
                        right: Border {
                            style: BorderStyle::from_code((dg >> 4 & 0xF) as u8),
                            colour: None,
                        },
                        top: Border {
                            style: BorderStyle::from_code((dg >> 8 & 0xF) as u8),
                            colour: None,
                        },
                        bottom: Border {
                            style: BorderStyle::from_code((dg >> 12) as u8),
                            colour: None,
                        },
                        diagonal: Border {
                            style: BorderStyle::from_code((tail >> 21 & 0xF) as u8),
                            colour: None,
                        },
                        diagonal_down: icv >> 14 & 1 != 0,
                        diagonal_up: icv >> 15 & 1 != 0,
                    };
                    xf_colours.push([icv & 0x7F, icv >> 7 & 0x7F, tail as u16 & 0x7F, (tail >> 7) as u16 & 0x7F, (tail >> 14) as u16 & 0x7F]);
                    xf_fills.push(((tail >> 26) as u8, u16_at(18)));
                } else {
                    xf_colours.push([0; 5]);
                    xf_fills.push((0, 0));
                }
                xfs.push(xf);
            }
            REC_FONT => {
                if let Some(font) = parse_font(r.data, biff8) {
                    fonts.push(font);
                }
            }
            REC_PALETTE if r.data.len() >= 2 => {
                let n = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                for k in 0..n {
                    let o = 2 + k * 4;
                    if o + 4 > r.data.len() {
                        break;
                    }
                    // Bytes are red, green, blue, 0x00 — the little-endian u32
                    // `0x00BBGGRR` of the specification, in that order.
                    let (r_, g, b) = (r.data[o], r.data[o + 1], r.data[o + 2]);
                    palette.insert(8 + k as u16, (r_, g, b));
                }
            }
            REC_NAME => {
                if let Some(parsed) = parse_name_body(r.data, biff8) {
                    name_records.push(parsed);
                }
                // Built-in names are the only place a sheet records its
                // filter and its print area; the name itself is one byte.
                if let Some((itab, (first, last))) = parse_builtin_area(r.data, 0x0D) {
                    filter_names.push((itab, AutoFilter { first, last }));
                }
                if let Some((itab, (first, last))) = parse_builtin_area(r.data, 0x06) {
                    print_areas.push((itab, PrintArea { first, last }));
                }
                if let Some((itab, (first, last))) = parse_builtin_area(r.data, 0x07) {
                    // `first`/`last` are (row, column) corners, so the row range
                    // is `first.0..last.0` and the column range `first.1..last.1`.
                    let rows = (first.0, last.0);
                    let cols = (first.1, last.1);
                    print_titles.push((
                        itab,
                        PrintTitles {
                            rows: (rows != (0, u16::MAX)).then_some(rows),
                            cols: (cols != (0, 0x00FF)).then_some(cols),
                        },
                    ));
                }
            }
            REC_EXTERNSHEET if r.data.len() >= 2 => {
                let n = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                for k in 0..n {
                    let o = 2 + k * 6;
                    if o + 6 > r.data.len() {
                        break;
                    }
                    extern_raw.push((
                        u16::from_le_bytes([r.data[o], r.data[o + 1]]),
                        u16::from_le_bytes([r.data[o + 2], r.data[o + 3]]),
                        u16::from_le_bytes([r.data[o + 4], r.data[o + 5]]),
                    ));
                }
            }
            REC_SUPBOOK if r.data.len() >= 2 => {
                let ctab = u16::from_le_bytes([r.data[0], r.data[1]]);
                if ctab == 0x0401 || ctab == 0x3A01 {
                    supbooks.push(None); // internal / add-in
                } else {
                    // An internal SUPBOOK is written two ways: `ctab, 0x0401` or
                    // just the sheet count with no workbook name (WPS). Both mean
                    // "this workbook", so an empty name counts as internal.
                    let name = if biff8 {
                        parse_unicode_string(&r.data[2..])
                    } else {
                        let cch = *r.data.get(2).unwrap_or(&0) as usize;
                        decode_cp1252(r.data.get(3..3 + cch).unwrap_or(&[]))
                    };
                    if name.is_empty() {
                        supbooks.push(None);
                    } else {
                        supbooks.push(Some(name));
                    }
                }
            }
            REC_SST => {
                // SST payload + following CONTINUE payloads form one string pool.
                let mut segs: Vec<&[u8]> = vec![r.data];
                let mut j = i + 1;
                while j < recs.len() && recs[j].kind == REC_CONTINUE {
                    segs.push(recs[j].data);
                    j += 1;
                }
                (sst, sst_runs) = parse_sst(&segs)?;
                i = j;
                continue;
            }
            _ => {}
        }
        i += 1;
    }

    // `EXTERNSHEET` indexes into the BOUNDSHEET list; turn each entry into the
    // text a formula needs (`Sheet2`, `Sheet1:Sheet3`, `[Book.xls]Sheet1`).
    let sheet_names: Vec<String> = boundsheets.iter().map(|b| b.2.clone()).collect();
    let extern_sheets: Vec<String> = extern_raw
        .iter()
        .map(|(isup, first, last)| {
            let book = supbooks
                .get(*isup as usize)
                .and_then(|b| b.clone())
                .map(|b| format!("[{b}]"))
                .unwrap_or_default();
            let range = if first == last {
                sheet_names.get(*first as usize).cloned().unwrap_or_default()
            } else {
                format!(
                    "{}:{}",
                    sheet_names.get(*first as usize).cloned().unwrap_or_default(),
                    sheet_names.get(*last as usize).cloned().unwrap_or_default()
                )
            };
            format!("{book}{range}")
        })
        .collect();

    // Now that `EXTERNSHEET` is resolved, a name's formula can be decompiled
    // with the same context a cell uses.
    // A built-in name's "text" is the single byte that indexes it, which is
    // not a legal identifier; label it the way Excel's name box does.
    let builtin_label = |byte: u8| -> &'static str {
        match byte {
            0x00 => "Consolidate_Area",
            0x01 => "Auto_Open",
            0x02 => "Auto_Close",
            0x03 => "Extract",
            0x04 => "Database",
            0x05 => "Criteria",
            0x06 => "Print_Area",
            0x07 => "Print_Titles",
            0x08 => "Recorder",
            0x09 => "Data_Form",
            0x0A => "Auto_Activate",
            0x0B => "Auto_Deactivate",
            0x0C => "Sheet_Title",
            0x0D => "_FilterDatabase",
            _ => "",
        }
    };
    let mut texts: Vec<String> = Vec::with_capacity(name_records.len());
    let mut builtin_bytes: Vec<Option<u8>> = Vec::with_capacity(name_records.len());
    for (grbit, text, _) in &name_records {
        let builtin = (grbit & 0x20 != 0).then(|| text.bytes().next().unwrap_or(0xFF));
        texts.push(match builtin {
            Some(byte) => builtin_label(byte).to_string(),
            None => text.clone(),
        });
        builtin_bytes.push(builtin);
    }
    // Pass two: the token streams, now that the names table exists, because a
    // name's formula may itself be a `ptgName` (`=Rate*2`).
    let name_ctx = FormulaCtx {
        row: 0,
        col: 0,
        sheet: sheet_names.first().map(String::as_str).unwrap_or(""),
        names: &texts,
        extern_sheets: &extern_sheets,
        biff8,
    };
    let defined: Vec<DefinedName> = name_records
        .iter()
        .zip(texts.iter().zip(&builtin_bytes))
        .map(|((grbit, _, rgce), (text, builtin))| DefinedName {
            name: text.clone(),
            builtin: *builtin,
            hidden: grbit & 0x01 != 0,
            formula: formula::decompile(rgce, &name_ctx),
            rgce: rgce.to_vec(),
        })
        .collect();
    let names: Vec<String> = texts;

    // offset -> record index, for BOUNDSHEET-directed parsing
    let index_of: HashMap<usize, usize> =
        recs.iter().enumerate().map(|(k, r)| (r.offset, k)).collect();

    // `PALETTE` may follow the `FONT` records it colours, so resolve last — but
    // still before the first cell is parsed: a rich-text run clones its `FONT`
    // out of `fonts`, so a colour resolved afterwards would never reach
    // `Cell::runs` (`docs/xls.md` §36). A `PALETTE` entry redefines the default
    // colour of its slot, so it wins over the built-in table.
    let colour_of = |icv: u16, palette: &HashMap<u16, (u8, u8, u8)>| -> Option<(u8, u8, u8)> {
        palette
            .get(&icv)
            .copied()
            .or_else(|| icv.checked_sub(8).and_then(|n| DEFAULT_PALETTE.get(n as usize)).copied())
    };
    for font in &mut fonts {
        font.colour = colour_of(font.colour_index, &palette);
    }

    let mut sheets = Vec::new();
    for (off, kind, name, hidden) in boundsheets {
        let start = index_of.get(&(off as usize)).copied().unwrap_or(0);
        let ctx = FormulaCtx {
            row: 0,
            col: 0,
            sheet: &name,
            names: &names,
            extern_sheets: &extern_sheets,
            biff8,
        };
        let (cells, furniture) = parse_sheet_cells(&recs[start..], &sst, &sst_runs, &fonts, biff8, &ctx)?;
        let extras = parse_sheet_extras(&recs, start, biff8, &ctx, &palette, &fonts);
        sheets.push(Sheet {
            name,
            kind,
            offset: off,
            hidden,
            cells,
            furniture,
            comments: extras.comments,
            hyperlinks: extras.hyperlinks,
            validations: extras.validations,
            filter: filter_names
                .iter()
                .find(|(itab, _)| *itab as usize == sheets.len() + 1)
                .map(|(_, range)| *range),
            print: extras.print,
            print_area: print_areas
                .iter()
                .find(|(itab, _)| *itab as usize == sheets.len() + 1)
                .map(|(_, area)| *area),
            print_titles: print_titles
                .iter()
                .find(|(itab, _)| *itab as usize == sheets.len() + 1)
                .map(|(_, titles)| *titles),
            protected: extras.protected,
            password_hash: extras.password_hash,
            conditional: extras.conditional,
            tab_colour: extras.tab_colour,
        });
    }

    // Fallback for files whose BOUNDSHEET offsets are unusable: walk every
    // worksheet substream in file order.
    if sheets.is_empty() {
        for (k, r) in recs.iter().enumerate() {
            if r.kind == REC_BOF && r.data.len() >= 4 {
                let dt = u16::from_le_bytes([r.data[2], r.data[3]]);
                if dt == 0x0010 {
                    let name = format!("Sheet{}", sheets.len() + 1);
                    let ctx = FormulaCtx {
                        row: 0,
                        col: 0,
                        sheet: &name,
                        names: &names,
                        extern_sheets: &extern_sheets,
                        biff8,
                    };
                    let (cells, furniture) = parse_sheet_cells(&recs[k..], &sst, &sst_runs, &fonts, biff8, &ctx)?;
                    let extras = parse_sheet_extras(&recs, k, biff8, &ctx, &palette, &fonts);
                    sheets.push(Sheet {
                        name,
                        kind: SheetKind::from_dt(dt),
                        offset: r.offset as u32,
                        hidden: false,
                        cells,
                        furniture,
                        comments: extras.comments,
                        hyperlinks: extras.hyperlinks,
                        filter: None,
                        validations: extras.validations,
                        print: extras.print,
                        print_area: None,
                        print_titles: None,
                        protected: extras.protected,
                        password_hash: extras.password_hash,
                        conditional: extras.conditional,
                        tab_colour: extras.tab_colour,
                    });
                }
            }
        }
    }

    // Every chart lives in its own substream: a `BOF` whose `dt` is 0x0020.
    // A chart sheet's BOUNDSHEET offset points at it; an embedded chart's
    // substream sits at the end of the sheet stream, so scan all records.
    let mut charts: Vec<chart::Chart> = Vec::new();
    for (k, r) in recs.iter().enumerate() {
        if r.kind == REC_BOF && r.data.len() >= 4 {
            let dt = u16::from_le_bytes([r.data[2], r.data[3]]);
            if dt == chart::BOF_DT_CHART {
                charts.push(chart::parse_with_formats(&recs, k, &formats));
            }
        }
    }

    // Border colours are `icv` indices too, but their "automatic" value is 0x40
    // rather than 0x7FFF (`docs/xls.md` §19).
    for (xf, raw) in xfs.iter_mut().zip(&xf_colours) {
        let resolve = |icv: u16| match icv {
            0 | 0x40 => None,
            n if n < 8 => Some(BUILTIN_COLOURS[n as usize]),
            n => colour_of(n, &palette),
        };
        xf.border.left.colour = resolve(raw[0]);
        xf.border.right.colour = resolve(raw[1]);
        xf.border.top.colour = resolve(raw[2]);
        xf.border.bottom.colour = resolve(raw[3]);
        xf.border.diagonal.colour = resolve(raw[4]);
    }
    for (xf, &(fls, icv)) in xfs.iter_mut().zip(&xf_fills) {
        let resolve = |icv: u16| match icv {
            0 | 0x40 | 0x41 => None,
            n if n < 8 => Some(BUILTIN_COLOURS[n as usize]),
            n => colour_of(n, &palette),
        };
        xf.fill = Fill {
            pattern: Pattern::from_code(fls),
            fore: resolve(icv & 0x7F),
            back: resolve(icv >> 7 & 0x7F),
        };
    }

    Ok(Workbook {
        biff_version,
        codepage,
        date_1904,
        sst,
        sst_runs,
        formats,
        xfs,
        fonts,
        palette,
        names,
        defined_names: defined,
        extern_sheets,
        sheets,
        charts,
        encryption: None,
        // The property sets live in the container, not the record stream, so
        // the wrappers that see the whole file fill these in.
        summary: None,
        doc_summary: None,
    })
}

/// `FONT` (`docs/xls.md` §18): height, the `grbit` style bits, the colour index
/// and the face name.
fn parse_font(data: &[u8], biff8: bool) -> Option<Font> {
    if data.len() < 14 {
        return None;
    }
    let u16_at = |o: usize| u16::from_le_bytes([data[o], data[o + 1]]);
    let grbit = u16_at(2);
    let name = if biff8 {
        let cch = *data.get(14)? as usize;
        let high = *data.get(15)? & 1 != 0;
        let body = data.get(16..)?;
        if high {
            let bytes = body.get(..cch * 2)?;
            String::from_utf16_lossy(
                &bytes
                    .chunks_exact(2)
                    .map(|c| u16::from_le_bytes([c[0], c[1]]))
                    .collect::<Vec<_>>(),
            )
        } else {
            decode_cp1252(body.get(..cch)?)
        }
    } else {
        let cch = *data.get(14)? as usize;
        decode_cp1252(data.get(15..15 + cch)?)
    };
    Some(Font {
        name,
        size: u16_at(0) as f64 / 20.0,
        bold: grbit & 0x0001 != 0,
        italic: grbit & 0x0002 != 0,
        underline: grbit & 0x0004 != 0,
        strikeout: grbit & 0x0008 != 0,
        colour_index: u16_at(4),
        colour: None,
    })
}

fn parse_boundsheet(data: &[u8], biff8: bool) -> Option<(u32, SheetKind, String, bool)> {
    if data.len() < 7 {
        return None;
    }
    let offset = u32::from_le_bytes([data[0], data[1], data[2], data[3]]);
    // byte 4 = visibility (0 visible, 1 hidden, 2 very hidden), byte 5 = sheet
    // type (0x00 worksheet, 0x01 macro, 0x02 chart, 0x06 VBA module)
    let hidden = data[4] != 0;
    let kind = match data[5] {
        0x00 => SheetKind::Worksheet,
        0x01 => SheetKind::MacroSheet,
        0x02 => SheetKind::Chart,
        other => SheetKind::Unknown(other as u16),
    };
    let name = if biff8 {
        // XLUnicodeString: cch u8, flags u8, chars
        let cch = *data.get(6)? as usize;
        let flags = *data.get(7)?;
        let high = flags & 1 != 0;
        let body = data.get(8..)?;
        if high {
            let bytes = body.get(..cch * 2)?;
            Some(String::from_utf16_lossy(
                &bytes
                    .chunks_exact(2)
                    .map(|c| u16::from_le_bytes([c[0], c[1]]))
                    .collect::<Vec<_>>(),
            ))
        } else {
            Some(decode_cp1252(body.get(..cch)?))
        }
    } else {
        // BIFF5: cch u8, then bytes
        let cch = *data.get(6)? as usize;
        Some(decode_cp1252(data.get(7..7 + cch)?))
    };
    Some((offset, kind, name?, hidden))
}

/// Reads a BIFF8 string pool spread over SST + CONTINUE segments. When a
/// string's characters straddle a segment boundary, the continuation starts
/// with a fresh option-flags byte (MS-XLS §2.5.293).
struct SegReader<'a> {
    segs: Vec<&'a [u8]>,
    seg: usize,
    pos: usize,
}

impl<'a> SegReader<'a> {
    fn new(segs: Vec<&'a [u8]>) -> Self {
        SegReader { segs, seg: 0, pos: 0 }
    }

    fn advance(&mut self) -> bool {
        if self.seg + 1 < self.segs.len() {
            self.seg += 1;
            self.pos = 0;
            true
        } else {
            false
        }
    }

    fn u8(&mut self) -> Option<u8> {
        while self.seg < self.segs.len() {
            if let Some(&b) = self.segs[self.seg].get(self.pos) {
                self.pos += 1;
                return Some(b);
            }
            if !self.advance() {
                return None;
            }
        }
        None
    }

    fn u16(&mut self) -> Option<u16> {
        Some(u16::from_le_bytes([self.u8()?, self.u8()?]))
    }

    fn u32(&mut self) -> Option<u32> {
        Some(u32::from_le_bytes([self.u8()?, self.u8()?, self.u8()?, self.u8()?]))
    }

    fn take(&mut self, n: usize) -> Option<Vec<u8>> {
        let mut out = Vec::with_capacity(n);
        while out.len() < n {
            if self.seg >= self.segs.len() {
                return None;
            }
            let cur = self.segs[self.seg];
            if self.pos >= cur.len() {
                if !self.advance() {
                    return None;
                }
                continue;
            }
            let take = (n - out.len()).min(cur.len() - self.pos);
            out.extend_from_slice(&cur[self.pos..self.pos + take]);
            self.pos += take;
        }
        Some(out)
    }

    /// One `XLUnicodeRichExtendedString`: its characters and, when the string
    /// carries rich-text runs, the `(ich, ifnt)` pairs that start them.
    fn rich_string(&mut self) -> Option<(String, Vec<(u16, u16)>)> {
        let cch = self.u16()? as usize;
        let flags = self.u8()?;
        let mut high = flags & 0x01 != 0;
        let rich = flags & 0x08 != 0;
        let ext = flags & 0x04 != 0;
        let c_run = if rich { self.u16()? as usize } else { 0 };
        let cb_ext = if ext { self.u32()? as usize } else { 0 };

        let mut chars: Vec<char> = Vec::with_capacity(cch);
        while chars.len() < cch {
            // At a segment boundary the continuation repeats the flags byte.
            if self.pos >= self.segs[self.seg].len() {
                if !self.advance() {
                    return None;
                }
                let f = *self.segs[self.seg].first()?;
                self.pos = 1;
                high = f & 0x01 != 0;
            }
            let avail = self.segs[self.seg].len() - self.pos;
            let can = if high { avail / 2 } else { avail };
            if can == 0 {
                if !self.advance() {
                    return None;
                }
                let f = *self.segs[self.seg].first()?;
                self.pos = 1;
                high = f & 0x01 != 0;
                continue;
            }
            let take = (cch - chars.len()).min(can);
            let cur = self.segs[self.seg];
            if high {
                for k in 0..take {
                    let o = self.pos + k * 2;
                    let unit = u16::from_le_bytes([cur[o], cur[o + 1]]);
                    chars.push(char::from_u32(unit as u32).unwrap_or('\u{FFFD}'));
                }
            } else {
                for k in 0..take {
                    let b = cur[self.pos + k];
                    chars.push(if (0x80..=0x9F).contains(&b) {
                        const HIGH: [char; 32] = [
                            '\u{20AC}', '\u{0081}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}',
                            '\u{2020}', '\u{2021}', '\u{02C6}', '\u{2030}', '\u{0160}', '\u{2039}',
                            '\u{0152}', '\u{008D}', '\u{017D}', '\u{008F}', '\u{0090}', '\u{2018}',
                            '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}', '\u{2013}', '\u{2014}',
                            '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}', '\u{0153}', '\u{009D}',
                            '\u{017E}', '\u{0178}',
                        ];
                        HIGH[(b - 0x80) as usize]
                    } else {
                        b as char
                    });
                }
            }
            self.pos += take * if high { 2 } else { 1 };
        }
        // Each run is `ich u16, ifnt u16`: the character offset it starts at and
        // the `FONT` index it applies until the next run.
        let mut runs = Vec::with_capacity(c_run);
        for _ in 0..c_run {
            let ich = self.u16()?;
            let ifnt = self.u16()?;
            runs.push((ich, ifnt));
        }
        if cb_ext > 0 {
            self.take(cb_ext)?;
        }
        Some((chars.into_iter().collect(), runs))
    }
}

/// The pool's strings and, index for index, each one's rich-text runs.
///
/// A run is `(ich, ifnt)`: the character offset inside the string where a font
/// starts, and the index into `Workbook::fonts` it uses until the next run. An
/// unformatted string has no runs at all.
fn parse_sst(segs: &[&[u8]]) -> Result<(Vec<String>, Vec<Vec<(u16, u16)>>)> {
    let mut r = SegReader::new(segs.to_vec());
    // Both counters are 4 bytes wide (MS-XLS 2.4.265), not 2 — a 2-byte read
    // makes every BIFF8 pool look empty because cstUnique comes out 0.
    let _total = r.u32().ok_or(Error::Truncated("SST cstTotal"))?;
    let unique = r.u32().ok_or(Error::Truncated("SST cstUnique"))?;
    let unique = unique.min(1_000_000); // sanity cap against corrupt pools
    let mut out = Vec::with_capacity(unique as usize);
    let mut runs = Vec::with_capacity(unique as usize);
    for _ in 0..unique {
        match r.rich_string() {
            Some((s, r)) => {
                out.push(s);
                runs.push(r);
            }
            None => break, // tolerate a truncated pool rather than failing the file
        }
    }
    Ok((out, runs))
}

/// Parse cells of one substream starting at its `BOF`, together with the sheet's
/// furniture (merged ranges, widths, heights, frozen panes).
/// Comments and hyperlinks of one sheet (`docs/xls.md` §21).
///
/// Comment text lives in a `TXO` record plus the `CONTINUE`s after it, and the
/// `NOTE` that ties it to a cell comes *after* them, so this walks the whole
/// substream and matches the two up by object id.
/// What a sheet carries besides cells: comments, hyperlinks, validations.
#[derive(Default)]
struct Extras {
    print: Option<PrintSetup>,
    comments: Vec<Comment>,
    hyperlinks: Vec<Hyperlink>,
    validations: Vec<Validation>,
    protected: bool,
    password_hash: Option<u16>,
    conditional: Vec<ConditionalRange>,
    tab_colour: Option<(u8, u8, u8)>,
}

fn parse_sheet_extras(
    recs: &[Record<'_>],
    start: usize,
    biff8: bool,
    ctx: &formula::Ctx<'_>,
    palette: &HashMap<u16, (u8, u8, u8)>,
    fonts: &[Font],
) -> Extras {
    // `start` points at the sheet's `BOF`, so we are already one level deep.
    let mut depth = 1i32;
    let mut notes: Vec<(u16, u16, u16, String)> = Vec::new();
    let mut texts: Vec<(u16, String, Vec<(u16, Font)>)> = Vec::new();
    let mut last_obj: Option<u16> = None;
    // A comment's drawing chunk comes right before its `OBJ`, so the anchor it
    // carries is held back until that `OBJ` names the object it belongs to
    // (`docs/xls.md` §32.6).
    let mut pending_box: Option<((u16, u16), (u16, u16))> = None;
    let mut boxes: HashMap<u16, ((u16, u16), (u16, u16))> = HashMap::new();
    let mut links = Vec::new();
    let mut tips: Vec<((u16, u16), String)> = Vec::new();
    let mut validations = Vec::new();
    let mut print: Option<PrintSetup> = None;
    let mut protected = false;
    let mut password_hash = None;
    let mut conditional: Vec<ConditionalRange> = Vec::new();
    let mut tab_colour = None;
    let mut at = start;
    while at < recs.len() {
        let r = recs[at];
        match r.kind {
            REC_BOF if at != start => depth += 1,
            REC_EOF => {
                depth -= 1;
                if depth <= 0 {
                    break;
                }
            }
            REC_CONDFMT => {
                if let Some((first, last)) = parse_condfmt(r.data) {
                    conditional.push(ConditionalRange { first, last, rules: Vec::new() });
                }
            }
            // A `CF` belongs to the `CondFmt` in front of it.
            REC_CF => {
                let anchor = conditional.last().map_or((0, 0), |range| range.first);
                let rule = parse_cf(r.data, ctx, anchor, palette);
                if let (Some(rule), Some(range)) = (rule, conditional.last_mut()) {
                    range.rules.push(rule);
                }
            }
            REC_OBJ => {
                // ftCmo: ft (2), cb (2), ot (2), id (2). The drawing chunk in
                // front of it anchored a shape; a comment's `OBJ` claims that
                // anchor, any other kind of object releases it unused.
                if let Some(cells) = pending_box.take() {
                    if r.data.len() >= 8 {
                        let ot = u16::from_le_bytes([r.data[4], r.data[5]]);
                        if ot == 0x19 {
                            boxes.insert(u16::from_le_bytes([r.data[6], r.data[7]]), cells);
                        }
                    }
                }
                if r.data.len() >= 8 {
                    let ot = u16::from_le_bytes([r.data[4], r.data[5]]);
                    if ot == 0x19 {
                        last_obj = Some(u16::from_le_bytes([r.data[6], r.data[7]]));
                    }
                }
            }
            crate::picture::REC_MSODRAWING => {
                if let Some(cells) = crate::picture::comment_anchor(r.data) {
                    pending_box = Some(cells);
                }
            }
            REC_TXO => {
                // grbit (2), rot (2), reserved (6), cchText (2), cbRuns (2), ...
                let cch = r
                    .data
                    .get(10..12)
                    .map(|b| u16::from_le_bytes([b[0], b[1]]) as usize)
                    .unwrap_or(0);
                let cb_runs = r
                    .data
                    .get(12..14)
                    .map(|b| u16::from_le_bytes([b[0], b[1]]) as usize)
                    .unwrap_or(0);
                let mut body = Vec::new();
                let mut j = at + 1;
                while j < recs.len() && recs[j].kind == REC_CONTINUE {
                    body.extend_from_slice(recs[j].data);
                    j += 1;
                }
                if let (Some(id), Some(text)) = (last_obj, decode_txo_text(&body, cch, biff8)) {
                    let runs = decode_txo_runs(&body, cch, cb_runs, fonts, palette);
                    texts.push((id, text, runs));
                }
            }
            // `SHEETLAYOUT`: the tab colour is "the colour below the sheet
            // name". `cb` at +12 says how much of the optional block is really
            // there, and the `CFColor` at +24 is a 16-byte `Color`
            // (`02 00 00 00` + RGB + alpha) — the same shape `XF`/`DXF` use,
            // not a palette index (`docs/xls.md` §37).
            REC_SHEETLAYOUT if r.data.len() >= 32 => {
                if u32::from_le_bytes([r.data[24], r.data[25], r.data[26], r.data[27]]) != 0 {
                    tab_colour = Some((r.data[28], r.data[29], r.data[30]));
                }
            }
            // `PROTECT`: non-zero when the sheet's cells are protected.
            REC_PROTECT if r.data.len() >= 2 => {
                protected = u16::from_le_bytes([r.data[0], r.data[1]]) != 0;
            }
            // `PASSWORD`: the hash of the protection password.
            REC_PASSWORD if r.data.len() >= 2 => {
                password_hash = Some(u16::from_le_bytes([r.data[0], r.data[1]]));
            }
            REC_NOTE if r.data.len() >= 8 => {
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                let id = u16::from_le_bytes([r.data[6], r.data[7]]);
                // XLUnicodeString: cch (2), flags (1), chars.
                let cch = r
                    .data
                    .get(8..10)
                    .map(|b| u16::from_le_bytes([b[0], b[1]]) as usize)
                    .unwrap_or(0);
                let author = decode_unicode_body(r.data.get(10..).unwrap_or(&[]), cch)
                    .unwrap_or_default();
                notes.push((row, col, id, author));
            }
            REC_DV => {
                if let Some(v) = parse_dv(r.data, ctx) {
                    validations.push(v);
                }
            }
            REC_HLINK => {
                if let Some(link) = parse_hlink(r.data) {
                    links.push(link);
                }
            }
            REC_HLINK_TOOLTIP => {
                if let Some(tip) = parse_tooltip(r.data) {
                    tips.push(tip);
                }
            }
            REC_SETUP => {
                // paperSize (2), scale (2), pageStart (2), fitWidth (2),
                // fitHeight (2), grbit (2), hRes (2), vRes (2), header and
                // footer margins (f64 each), copies (2).
                if r.data.len() >= 12 {
                    let paper_size = u16::from_le_bytes([r.data[0], r.data[1]]);
                    let grbit = u16::from_le_bytes([r.data[10], r.data[11]]);
                    let entry = print.get_or_insert_with(PrintSetup::default);
                    entry.paper_size = paper_size;
                    // Excel clears this bit for landscape (measured on
                    // `samples/ms/orient-{portrait,landscape}.xls`).
                    entry.landscape = grbit & 0x0002 == 0;
                }
            }
            REC_LEFTMARGIN | REC_RIGHTMARGIN | REC_TOPMARGIN | REC_BOTTOMMARGIN
                if r.data.len() >= 8 =>
            {
                let value = f64::from_le_bytes(r.data[..8].try_into().unwrap());
                let entry = print.get_or_insert_with(PrintSetup::default);
                match r.kind {
                    REC_LEFTMARGIN => entry.left_margin = value,
                    REC_RIGHTMARGIN => entry.right_margin = value,
                    REC_TOPMARGIN => entry.top_margin = value,
                    _ => entry.bottom_margin = value,
                }
            }
            REC_HEADER | REC_FOOTER if r.data.len() >= 3 => {
                let cch = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                let text = decode_unicode_body(&r.data[2..], cch).unwrap_or_default();
                let entry = print.get_or_insert_with(PrintSetup::default);
                if r.kind == REC_HEADER {
                    entry.header = text;
                } else {
                    entry.footer = text;
                }
            }
            _ => {}
        }
        at += 1;
    }

    let comments = notes
        .into_iter()
        .map(|(row, col, id, author)| {
            let found = texts.iter().find(|(object, _, _)| *object == id);
            let box_at = boxes.get(&id);
            Comment {
                row,
                col,
                author,
                text: found.map(|(_, text, _)| text.clone()).unwrap_or_default(),
                runs: found.map(|(_, _, runs)| runs.clone()).unwrap_or_default(),
                at: box_at.map(|(at, _)| *at),
                to: box_at.map(|(_, to)| *to),
            }
        })
        .collect();
    // A tooltip belongs to the link on the same range; Excel writes the two
    // back to back but the ranges are what pair them.
    for link in links.iter_mut() {
        if let Some((_, tip)) = tips.iter().find(|(first, _)| *first == link.first) {
            link.tip = tip.clone();
        }
    }
    Extras {
        print,
        comments,
        hyperlinks: links,
        validations,
        protected,
        password_hash,
        conditional,
        tab_colour,
    }
}

/// A `Name` record holding `_FilterDatabase` (built-in name 0x0D), decoded into
/// the sheet it belongs to and the range its `ptgArea3d` covers.
fn parse_builtin_area(data: &[u8], builtin: u8) -> Option<(u16, Corners)> {
    if data.len() < 14 {
        return None;
    }
    let grbit = u16::from_le_bytes([data[0], data[1]]);
    let cch = data[3] as usize;
    let cce = u16::from_le_bytes([data[4], data[5]]) as usize;
    let itab = u16::from_le_bytes([data[8], data[9]]);
    // The name string comes before the token stream: a width flag byte, then
    // the characters. `_FilterDatabase` is built-in, so the name is the single
    // character 0x0D and the whole string is two bytes.
    // Offset 14 is the width flag, the characters start at 15.
    let name_at = 15;
    let name_len = cch * if data.get(14).copied().unwrap_or(0) & 0x01 != 0 { 2 } else { 1 };
    if grbit & 0x20 == 0 || cch != 1 || data.get(name_at).copied() != Some(builtin) {
        return None;
    }
    let rgce = data.get(name_at + name_len..name_at + name_len + cce)?;
    // `ptgArea3d`: 0x3B, ixti, rwFirst, rwLast, colFirst, colLast.
    if rgce.first().copied() != Some(0x3B) || rgce.len() < 11 {
        return None;
    }
    let at = |i: usize| u16::from_le_bytes([rgce[i], rgce[i + 1]]);
    Some((itab, ((at(3), at(7)), (at(5), at(9)))))
}

/// A range as `(rowFirst, colFirst, rowLast, colLast)`, 0-based.
type Corners = ((u16, u16), (u16, u16));

/// One `Dv` payload (`docs/xls.md` section 22).
fn parse_dv(data: &[u8], ctx: &formula::Ctx<'_>) -> Option<Validation> {
    let flags = u32::from_le_bytes(data.get(0..4)?.try_into().ok()?);
    let mut at = 4;
    let take = |at: &mut usize| -> String {
        let (text, bytes) = read_xl_string(data.get(*at..).unwrap_or(&[]));
        *at += 3 + bytes;
        text
    };
    let prompt_title = take(&mut at);
    let error_title = take(&mut at);
    let prompt = take(&mut at);
    let error = take(&mut at);
    let take_rgce = |at: &mut usize| -> &[u8] {
        let cce = data
            .get(*at..*at + 2)
            .map(|b| u16::from_le_bytes([b[0], b[1]]) as usize)
            .unwrap_or(0);
        let start = *at + 4;
        *at = start + cce;
        data.get(start..start + cce).unwrap_or(&[])
    };
    let rgce1 = take_rgce(&mut at);
    let rgce2 = take_rgce(&mut at);
    let cref = data
        .get(at..at + 2)
        .map(|b| u16::from_le_bytes([b[0], b[1]]) as usize)
        .unwrap_or(0);
    let mut first = (0, 0);
    let mut last = (0, 0);
    if cref > 0 {
        if let Some(r) = data.get(at + 2..at + 10) {
            first = (
                u16::from_le_bytes([r[0], r[1]]),
                u16::from_le_bytes([r[4], r[5]]),
            );
            last = (
                u16::from_le_bytes([r[2], r[3]]),
                u16::from_le_bytes([r[6], r[7]]),
            );
        }
    }
    // `ptgRefN`/`ptgAreaN` inside a `Dv` are offsets from the validated cell,
    // so decompile with the rule's own anchor (`docs/xls.md` section 22.3).
    let local = formula::Ctx {
        row: first.0,
        col: first.1,
        sheet: ctx.sheet,
        names: ctx.names,
        extern_sheets: ctx.extern_sheets,
        biff8: ctx.biff8,
    };
    let formula1 = dv_formula(rgce1, &local);
    let formula2 = dv_formula(rgce2, &local);
    Some(Validation {
        first,
        last,
        kind: ValidationKind::from_code(flags & 0xF),
        operator: ValidationOperator::from_code((flags >> 20) & 0xF),
        error_style: ErrorStyle::from_code((flags >> 4) & 0x7),
        allow_blank: flags & (1 << 8) != 0,
        show_dropdown: flags & (1 << 9) == 0,
        prompt_title,
        prompt,
        error_title,
        error,
        formula1,
        formula2,
    })
}

/// A `Dv` bound: a list of choices (`ptgStr`, NUL-separated) or any formula.
fn dv_formula(rgce: &[u8], ctx: &formula::Ctx<'_>) -> String {
    if rgce.is_empty() {
        return String::new();
    }
    if rgce.first() == Some(&0x17) {
        // Excel keeps the formula's quotes inside the stored string.
        let joined = rgce
            .get(3..)
            .unwrap_or(&[])
            .split(|b| *b == 0)
            .filter(|part| !part.is_empty())
            .map(|part| part.iter().map(|b| *b as char).collect::<String>())
            .collect::<Vec<_>>()
            .join(", ");
        return joined.trim_matches('"').to_string();
    }
    formula::decompile(rgce, ctx)
}

/// One `CondFmt` payload: the range its rules apply to (`docs/xls.md` section 29).
fn parse_condfmt(data: &[u8]) -> Option<Corners> {
    // ccf (2), fToughRecalc|nID (2), refBound (8), cref (2), sqref.
    let r = data.get(4..12)?;
    let at = |i: usize| u16::from_le_bytes([r[i], r[i + 1]]);
    Some(((at(0), at(4)), (at(2), at(6))))
}

/// One `CF` payload.
fn parse_cf(
    data: &[u8],
    ctx: &formula::Ctx<'_>,
    anchor: (u16, u16),
    palette: &HashMap<u16, (u8, u8, u8)>,
) -> Option<ConditionalRule> {
    let ct = *data.first()?;
    let cp = *data.get(1)?;
    let cce1 = u16::from_le_bytes(data.get(2..4)?.try_into().ok()?) as usize;
    let cce2 = u16::from_le_bytes(data.get(4..6)?.try_into().ok()?) as usize;
    let (format, used) = parse_dxfn(data.get(6..)?, palette)?;
    let rgce1 = data.get(6 + used..6 + used + cce1)?;
    let rgce2 = data.get(6 + used + cce1..6 + used + cce1 + cce2)?;
    // A rule's `ptgRefN` is an offset from the range's first cell, exactly
    // like a `Dv` bound's (`docs/xls.md` section 22.3).
    let local = formula::Ctx {
        row: anchor.0,
        col: anchor.1,
        sheet: ctx.sheet,
        names: ctx.names,
        extern_sheets: ctx.extern_sheets,
        biff8: ctx.biff8,
    };
    Some(ConditionalRule {
        kind: if ct == 2 { RuleKind::Formula } else { RuleKind::CellValue },
        operator: ConditionOperator::from_code(cp),
        formula1: dv_formula(rgce1, &local),
        formula2: dv_formula(rgce2, &local),
        format,
    })
}

/// A `DXFN` at the head of `data`: the attributes it changes and its length.
fn parse_dxfn(
    data: &[u8],
    palette: &HashMap<u16, (u8, u8, u8)>,
) -> Option<(Dxf, usize)> {
    // Six bytes of flags, not four: the upper half carries the `ibitAtr*` bits.
    let mut raw = [0u8; 8];
    raw[..6].copy_from_slice(data.get(0..6)?);
    let flags = u64::from_le_bytes(raw);
    let mut at = 6;
    let mut dxf = Dxf::default();
    if flags & 1 << 25 != 0 {
        // `DXFNum`: ifmt (2), unused (2).
        at += 4;
    }
    if flags & 1 << 26 != 0 {
        at += dxfn_font(data.get(at..)?, palette, &mut dxf);
    }
    if flags & 1 << 27 != 0 {
        // `DXFAlc`: alignment and rotation, which `Dxf` does not carry.
        at += 8;
    }
    if flags & 1 << 28 != 0 {
        at += dxfn_border(data.get(at..)?, palette, &mut dxf);
    }
    if flags & 1 << 29 != 0 {
        at += dxfn_fill(data.get(at..)?, palette, &mut dxf)?;
    }
    if flags & 1 << 30 != 0 {
        // `DXFProt`: fLocked (2), fHidden (2).
        at += 4;
    }
    Some((dxf, at))
}

/// `DXFFntD`: 118 bytes when the font has no name.
fn dxfn_font(data: &[u8], palette: &HashMap<u16, (u8, u8, u8)>, dxf: &mut Dxf) -> usize {
    let cch = data.first().copied().unwrap_or(0) as usize;
    // The name is an `XLUnicodeStringNoCch` living inside `unused1`, which pads
    // the pair out to 63 bytes. Excel leaves the padding uninitialised.
    let name_bytes = if cch == 0 { 0 } else { 1 + cch };
    // cchFont, then `unused1` (63), then `stxp`.
    let at = 1 + if name_bytes < 63 { 63 } else { name_bytes };
    let Some(stxp) = data.get(at..at + 16) else {
        return 118;
    };
    let ts = u32::from_le_bytes(stxp[4..8].try_into().unwrap());
    let bls = i16::from_le_bytes(stxp[8..10].try_into().unwrap());
    let uls = stxp[12];
    let icv = data
        .get(at + 16..at + 20)
        .map(|b| i32::from_le_bytes(b.try_into().unwrap()))
        .unwrap_or(-1);
    let ninch = |off: usize| -> u32 {
        data.get(at + off..at + off + 4)
            .map(|b| u32::from_le_bytes(b.try_into().unwrap()))
            .unwrap_or(u32::MAX)
    };
    // A set `*Ninch` bit means "this rule does not touch the attribute".
    if ninch(24) & 0b10 == 0 {
        dxf.italic = Some(ts & 0b10 != 0);
    }
    if ninch(24) & (1 << 7) == 0 {
        dxf.strikeout = Some(ts & (1 << 7) != 0);
    }
    if ninch(36) & 1 == 0 {
        dxf.bold = Some(bls >= 700);
    }
    if ninch(32) & 1 == 0 {
        dxf.underline = Some(uls != 0 && uls != 0xFF);
    }
    if icv >= 0 {
        dxf.colour = dxf_colour(icv, palette);
    }
    // stxp (16), icvFore (4), reserved (4), five `*Ninch` words, ich, cch, iFnt.
    at + 16 + 4 + 4 + 5 * 4 + 4 + 4 + 2
}

/// `DXFBdr`: eight bytes covering four edges.
fn dxfn_border(data: &[u8], palette: &HashMap<u16, (u8, u8, u8)>, dxf: &mut Dxf) -> usize {
    let Some(bytes) = data.get(0..8) else {
        return 8;
    };
    let v = u64::from_le_bytes(bytes.try_into().unwrap());
    let dg = |shift: u32| BorderStyle::from_code(((v >> shift) & 0xF) as u8);
    let icv = |shift: u32| dxf_colour(((v >> shift) & 0x7F) as i32, palette);
    let border = BoxBorder {
        left: Border { style: dg(0), colour: icv(16) },
        right: Border { style: dg(4), colour: icv(23) },
        top: Border { style: dg(8), colour: icv(32) },
        bottom: Border { style: dg(12), colour: icv(39) },
        ..BoxBorder::default()
    };
    if border.is_set() {
        dxf.border = Some(border);
    }
    8
}

/// `DXFPat`: four bytes packing the pattern and its two colours.
fn dxfn_fill(
    data: &[u8],
    palette: &HashMap<u16, (u8, u8, u8)>,
    dxf: &mut Dxf,
) -> Option<usize> {
    let v = u32::from_le_bytes(data.get(0..4)?.try_into().ok()?);
    let fls = ((v >> 10) & 0x3F) as u8;
    let fore = dxf_colour(((v >> 16) & 0x7F) as i32, palette);
    let back = dxf_colour(((v >> 23) & 0x7F) as i32, palette);
    // Excel stores a plain fill colour in the background index with pattern 0.
    dxf.fill = match (fls, fore, back) {
        (0, None, Some(back)) => Some(Fill::solid(back)),
        _ => Some(Fill { pattern: Pattern::from_code(fls), fore, back }),
    };
    Some(4)
}

/// A `DXFN` colour index, which is a palette index like any other.
fn dxf_colour(icv: i32, palette: &HashMap<u16, (u8, u8, u8)>) -> Option<(u8, u8, u8)> {
    match icv {
        i32::MIN..=-1 => None,
        0 | 0x40 => None,
        n if (1..8).contains(&n) => BUILTIN_COLOURS.get(n as usize).copied(),
        n => palette
            .get(&(n as u16))
            .copied()
            .or_else(|| DEFAULT_PALETTE.get((n - 8) as usize).copied()),
    }
}

/// An `XLUnicodeString` at the head of `data`: the text and the byte count of
/// its characters (the header is three bytes and is not counted).
fn read_xl_string(data: &[u8]) -> (String, usize) {
    let cch = data
        .get(0..2)
        .map(|b| u16::from_le_bytes([b[0], b[1]]) as usize)
        .unwrap_or(0);
    let high = data.get(2).is_some_and(|f| f & 1 != 0);
    let chars = data.get(3..).unwrap_or(&[]);
    let bytes = if high { cch * 2 } else { cch };
    let text = if high {
        chars
            .chunks_exact(2)
            .take(cch)
            .map(|c| u16::from_le_bytes([c[0], c[1]]))
            .filter_map(|u| char::from_u32(u32::from(u)))
            .filter(|c| *c != '\0')
            .collect()
    } else {
        chars
            .iter()
            .take(cch)
            .filter(|b| **b != 0)
            .map(|b| *b as char)
            .collect()
    };
    (text, bytes)
}

/// `TXO` text: the first `CONTINUE` starts with the compression flag, then the
/// characters (`cch` of them).
fn decode_txo_text(body: &[u8], cch: usize, biff8: bool) -> Option<String> {
    // The flag byte is part of the text block, not of a string header.
    let high = *body.first()? & 1 != 0;
    let chars = body.get(1..)?;
    if high && biff8 {
        let bytes = chars.get(..cch * 2)?;
        Some(String::from_utf16_lossy(
            &bytes
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect::<Vec<_>>(),
        ))
    } else {
        Some(decode_cp1252(chars.get(..cch)?))
    }
}

/// The `FontRun`s a comment's `TXO` carries, resolved against the `FONT` table.
///
/// The text block and the run block share the `CONTINUE`s of one `TXO`: the
/// text takes `1 + cch` (or `1 + 2 cch`) bytes, and the run table starts right
/// after it (`docs/xls.md` §32.5). Each run is `ich (2) | ifnt (2) | 4 junk`;
/// `ifnt` counts `FONT` records from 1, unlike a cell's `ifnt`. Excel appends
/// one closing run at `cch` that names the face the box returns to — it covers
/// no characters, so it is not reported as a stretch of text.
fn decode_txo_runs(
    body: &[u8],
    cch: usize,
    cb_runs: usize,
    fonts: &[Font],
    palette: &HashMap<u16, (u8, u8, u8)>,
) -> Vec<(u16, Font)> {
    let high = body.first().is_some_and(|b| b & 1 != 0);
    let text_len = 1 + if high { cch * 2 } else { cch };
    let table = match body.get(text_len..) {
        Some(rest) if cb_runs > 0 => rest.get(..cb_runs).unwrap_or(rest),
        _ => return Vec::new(),
    };
    let mut runs = Vec::new();
    for run in table.chunks_exact(8) {
        let ich = u16::from_le_bytes([run[0], run[1]]);
        if ich as usize >= cch {
            continue;
        }
        let ifnt = u16::from_le_bytes([run[2], run[3]]);
        let Some(font) = ifnt.checked_sub(1).and_then(|n| fonts.get(n as usize)).cloned() else {
            continue;
        };
        // Runs name a font that the palette may colour; resolve it here because
        // `fonts` is the resolved table and the reader never re-walks it.
        let font = Font { colour: font.colour.or_else(|| {
            palette.get(&font.colour_index).copied()
        }), ..font };
        runs.push((ich, font));
    }
    runs
}

/// `cch` characters of an `XLUnicodeString` body, either UTF-16 or cp1252.
fn decode_unicode_body(body: &[u8], cch: usize) -> Option<String> {
    let high = *body.first()? & 1 != 0;
    let chars = body.get(1..)?;
    if high {
        let bytes = chars.get(..cch * 2)?;
        Some(String::from_utf16_lossy(
            &bytes
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect::<Vec<_>>(),
        ))
    } else {
        Some(decode_cp1252(chars.get(..cch)?))
    }
}

/// `HLINK`: `ref8`, the hyperlink CLSID, `linkOpts`, the friendly name, the
/// address and finally the `SubAddress` — each present only when its flag says
/// so (`docs/xls.md` §20.3).
fn parse_hlink(data: &[u8]) -> Option<Hyperlink> {
    if data.len() < 8 + 16 + 8 {
        return None;
    }
    let u16_at = |o: usize| u16::from_le_bytes([data[o], data[o + 1]]);
    let u32_at = |o: usize| u32::from_le_bytes([data[o], data[o + 1], data[o + 2], data[o + 3]]);
    let first = (u16_at(0), u16_at(4));
    let last = (u16_at(2), u16_at(6));
    // A constant `2` sits in front of the flags; then `linkOpts`, measured on
    // `tools/links3.xls`: 0x01 an address, 0x02 "absolute", 0x04 a display
    // name, 0x08 a sub-address and 0x10 a display name again — Excel always
    // sets 0x10 together with 0x04.
    let opts = u32_at(8 + 16 + 4);
    let mut at = 8 + 16 + 8;
    if at > data.len() {
        return None;
    }
    let mut text = String::new();
    if opts & 0x04 != 0 {
        let cch = u32_at(at) as usize;
        at += 4;
        text = read_utf16z(data.get(at..)?, cch)?;
        // `cch` counts the terminating NUL, so the text is `cch - 1` characters.
        at += cch * 2;
    }
    let mut url = String::new();
    if opts & 0x02 != 0 {
        // A URL moniker: its CLSID, a byte size that also counts the NUL and
        // the 24-byte tail, the address, then the tail.
        at += 16;
        let size = u32_at(at) as usize;
        at += 4;
        url = read_utf16z(data.get(at..)?, size / 2)?;
        at += size;
    }
    let mut sub_address = String::new();
    if opts & 0x08 != 0 && at + 4 <= data.len() {
        let cch = u32_at(at) as usize;
        at += 4;
        sub_address = read_utf16z(data.get(at..)?, cch)?;
    }
    Some(Hyperlink { first, last, url, sub_address, tip: String::new(), text })
}

/// `HLinkToolTip`: the tooltip of the `HLINK` in front of it. Excel writes the
/// record id twice, then the same `ref8`, then the tip as UTF-16
/// (`docs/xls.md` §20.4).
fn parse_tooltip(data: &[u8]) -> Option<((u16, u16), String)> {
    if data.len() < 10 {
        return None;
    }
    let u16_at = |o: usize| u16::from_le_bytes([data[o], data[o + 1]]);
    let first = (u16_at(2), u16_at(6));
    let tip = read_utf16z(data.get(10..)?, (data.len() - 10) / 2 + 1)?;
    Some((first, tip))
}


/// `cch` UTF-16 code units including the terminating NUL.
fn read_utf16z(data: &[u8], cch: usize) -> Option<String> {
    // Callers pass an upper bound as often as an exact count, so clamp.
    let cch = cch.min(data.len() / 2);
    let bytes = data.get(..cch * 2)?;
    let units: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|c| u16::from_le_bytes([c[0], c[1]]))
        .take_while(|u| *u != 0)
        .collect();
    Some(String::from_utf16_lossy(&units))
}

fn parse_sheet_cells(
    recs: &[Record<'_>],
    sst: &[String],
    sst_runs: &[Vec<(u16, u16)>],
    fonts: &[Font],
    biff8: bool,
    ctx: &FormulaCtx<'_>,
) -> Result<(Vec<Cell>, Furniture)> {
    let mut cells = Vec::new();
    let mut furniture = Furniture::default();
    let mut frozen_flags = false;
    let mut pane: Option<(u16, u16)> = None;
    let mut pending_formula: Option<usize> = None;
    for (k, r) in recs.iter().enumerate() {
        if k == 0 {
            continue; // BOF
        }
        match r.kind {
            REC_EOF => break,
            // `COLINFO`: colFirst, colLast, coldx, ixfe, grbit, reserved.
            // `grbit` is at 8, not 6: reading `ixfe` there made every column
            // look hidden as soon as its `ixfe` had bit 0 set.
            REC_COLINFO if r.data.len() >= 10 => {
                let first = u16::from_le_bytes([r.data[0], r.data[1]]);
                let last = u16::from_le_bytes([r.data[2], r.data[3]]);
                let coldx = u16::from_le_bytes([r.data[4], r.data[5]]);
                let grbit = u16::from_le_bytes([r.data[8], r.data[9]]);
                furniture.columns.push((first, coldx));
                // One `COLINFO` can cover a whole run of columns, and the run
                // shares the width and the flags.
                let level = ((grbit >> COLINFO_LEVEL_SHIFT) & 0x7) as u8;
                let collapsed = grbit & COLINFO_COLLAPSED != 0;
                for col in first..=last.max(first) {
                    if grbit & COLINFO_HIDDEN != 0 {
                        furniture.hidden_columns.push(col);
                    }
                    if level > 0 || collapsed {
                        furniture.outlined_columns.push((col, level, collapsed));
                    }
                }
            }
            // `ROW`: rw, colMic, colMac, miyRw, ...
            REC_ROW if r.data.len() >= 16 => {
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let miyrw = u16::from_le_bytes([r.data[6], r.data[7]]);
                let grbit = u16::from_le_bytes([r.data[12], r.data[13]]);
                furniture.rows.push((row, miyrw));
                if grbit & ROW_HIDDEN != 0 {
                    furniture.hidden_rows.push(row);
                }
                let level = (grbit & 0x7) as u8;
                let collapsed = grbit & ROW_COLLAPSED != 0;
                if level > 0 || collapsed {
                    furniture.outlined_rows.push((row, level, collapsed));
                }
            }
            // `WINDOW2` decides whether a `PANE` record means "frozen", and
            // carries the sheet's view settings (`docs/xls.md` §31).
            REC_WINDOW2 if r.data.len() >= 2 => {
                let grbit = u16::from_le_bytes([r.data[0], r.data[1]]);
                frozen_flags = grbit & 0x0008 != 0;
                furniture.gridlines = grbit & WINDOW2_GRIDLINES != 0;
                furniture.headings = grbit & WINDOW2_HEADINGS != 0;
                furniture.outline_symbols = grbit & WINDOW2_OUTLINE != 0;
                if let Some(pair) = r.data.get(WINDOW2_ZOOM_AT..WINDOW2_ZOOM_AT + 2) {
                    let zoom = u16::from_le_bytes([pair[0], pair[1]]);
                    if zoom > 0 {
                        furniture.zoom = zoom;
                    }
                }
            }
            // `PANE`: xSplit, ySplit, rwTop, colLeft, pnnAct.
            REC_PANE if r.data.len() >= 4 => {
                let x = u16::from_le_bytes([r.data[0], r.data[1]]);
                let y = u16::from_le_bytes([r.data[2], r.data[3]]);
                pane = Some((y, x));
            }
            // `MERGEDCELLS`: cref then 8-byte ranges.
            REC_MERGEDCELLS if r.data.len() >= 2 => {
                let count = u16::from_le_bytes([r.data[0], r.data[1]]) as usize;
                for i in 0..count {
                    let o = 2 + i * 8;
                    if o + 8 > r.data.len() {
                        break;
                    }
                    let at = |j: usize| u16::from_le_bytes([r.data[o + j], r.data[o + j + 1]]);
                    furniture.merged.push((at(0), at(2), at(4), at(6)));
                }
            }
            REC_LABELSST => {
                if r.data.len() < 10 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                let xf = u16::from_le_bytes([r.data[4], r.data[5]]);
                let isst = u32::from_le_bytes([r.data[6], r.data[7], r.data[8], r.data[9]]);
                let text = sst.get(isst as usize).cloned().unwrap_or_default();
                let runs = sst_runs.get(isst as usize).filter(|r| !r.is_empty()).map(|r| {
                    r.iter()
                        .filter_map(|&(ich, ifnt)| Some((ich, fonts.get(ifnt as usize)?.clone())))
                        .collect::<RichText>()
                });
                cells.push(Cell {
                    row,
                    col,
                    xf,
                    runs,
                    value: CellValue::Text(text),
                });
            }
            REC_LABEL => {
                if r.data.len() < 6 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                let xf = u16::from_le_bytes([r.data[4], r.data[5]]);
                let text = if biff8 {
                    parse_unicode_string(&r.data[6..])
                } else {
                    let cch = if r.data.len() >= 8 {
                        u16::from_le_bytes([r.data[6], r.data[7]]) as usize
                    } else {
                        0
                    };
                    decode_cp1252(r.data.get(8..8 + cch).unwrap_or(&[]))
                };
                cells.push(Cell {
                    row,
                    col,
                    xf,
                    runs: None,
                    value: CellValue::Text(text),
                });
            }
            REC_NUMBER => {
                if r.data.len() < 14 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                let xf = u16::from_le_bytes([r.data[4], r.data[5]]);
                let v = f64::from_le_bytes(r.data[6..14].try_into().unwrap());
                cells.push(Cell {
                    row,
                    col,
                    xf,
                    runs: None,
                    value: CellValue::Number(v),
                });
            }
            REC_RK => {
                if r.data.len() < 10 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                let xf = u16::from_le_bytes([r.data[4], r.data[5]]);
                let rk = u32::from_le_bytes([r.data[6], r.data[7], r.data[8], r.data[9]]);
                cells.push(Cell {
                    row,
                    col,
                    xf,
                    runs: None,
                    value: CellValue::Number(decode_rk(rk)),
                });
            }
            REC_MULRK => {
                if r.data.len() < 6 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let first = u16::from_le_bytes([r.data[2], r.data[3]]);
                let n = (r.data.len().saturating_sub(6)) / 6;
                for j in 0..n {
                    let o = 4 + j * 6;
                    let xf = u16::from_le_bytes([r.data[o], r.data[o + 1]]);
                    let rk = u32::from_le_bytes([
                        r.data[o + 2],
                        r.data[o + 3],
                        r.data[o + 4],
                        r.data[o + 5],
                    ]);
                    cells.push(Cell {
                        row,
                        col: first + j as u16,
                        xf,
                        value: CellValue::Number(decode_rk(rk)),
                        runs: None,
                    });
                }
            }
            REC_BOOLERR => {
                if r.data.len() < 8 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                let xf = u16::from_le_bytes([r.data[4], r.data[5]]);
                let val = r.data[6];
                let is_err = r.data[7] != 0;
                cells.push(Cell {
                    row,
                    col,
                    xf,
                    runs: None,
                    value: if is_err {
                        CellValue::Error(val)
                    } else {
                        CellValue::Bool(val != 0)
                    },
                });
            }
            REC_BLANK => {
                if r.data.len() < 6 {
                    continue;
                }
                cells.push(Cell {
                    row: u16::from_le_bytes([r.data[0], r.data[1]]),
                    col: u16::from_le_bytes([r.data[2], r.data[3]]),
                    xf: u16::from_le_bytes([r.data[4], r.data[5]]),
                    value: CellValue::Blank,
                    runs: None,
                });
            }
            REC_MULBLANK => {
                if r.data.len() < 6 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let first = u16::from_le_bytes([r.data[2], r.data[3]]);
                let n = (r.data.len().saturating_sub(6)) / 2;
                for j in 0..n {
                    let o = 4 + j * 2;
                    cells.push(Cell {
                        row,
                        col: first + j as u16,
                        xf: u16::from_le_bytes([r.data[o], r.data[o + 1]]),
                        value: CellValue::Blank,
                        runs: None,
                    });
                }
            }
            REC_FORMULA => {
                // row u16, col u16, xf u16, result 8 B, grbit u16, chn u32,
                // cce u16, then the token array itself.
                if r.data.len() < 22 {
                    continue;
                }
                let row = u16::from_le_bytes([r.data[0], r.data[1]]);
                let col = u16::from_le_bytes([r.data[2], r.data[3]]);
                let xf = u16::from_le_bytes([r.data[4], r.data[5]]);
                let res = &r.data[6..14];
                let cce = u16::from_le_bytes([r.data[20], r.data[21]]) as usize;
                let rgce = r.data.get(22..22 + cce).unwrap_or(&[]).to_vec();
                let cached = if res[6] == 0xFF && res[7] == 0xFF {
                    match res[0] {
                        0x00 => CachedValue::Text(String::new()), // value in following STRING
                        0x01 => CachedValue::Bool(res[2] != 0),
                        0x02 => CachedValue::Error(res[2]),
                        0x03 => CachedValue::Blank,
                        _ => CachedValue::Blank,
                    }
                } else {
                    CachedValue::Number(f64::from_le_bytes(res.try_into().unwrap()))
                };
                cells.push(Cell {
                    row,
                    col,
                    xf,
                    runs: None,
                    value: CellValue::Formula {
                        cached,
                        rgce,
                        text: String::new(),
                    },
                });
                pending_formula = Some(cells.len() - 1);
            }
            REC_STRING => {
                // Only valid immediately after a FORMULA with a text result.
                if let Some(idx) = pending_formula.take() {
                    let s = if biff8 {
                        parse_unicode_string(r.data)
                    } else {
                        let cch = if r.data.len() >= 2 {
                            u16::from_le_bytes([r.data[0], r.data[1]]) as usize
                        } else {
                            0
                        };
                        decode_cp1252(r.data.get(2..2 + cch).unwrap_or(&[]))
                    };
                    if let CellValue::Formula { cached, .. } = &mut cells[idx].value {
                        *cached = CachedValue::Text(s);
                    }
                }
            }
            _ => {}
        }
    }

    // Formulas are decompiled in a second pass: a shared formula's followers
    // hold only a `ptgExp` pointer at the master cell, which may come later in
    // the record stream.
    let mut masters: HashMap<(u16, u16), Vec<u8>> = HashMap::new();
    for cell in &cells {
        if let CellValue::Formula { rgce, .. } = &cell.value {
            if formula::shared_master(rgce).is_none() && !rgce.is_empty() {
                masters.insert((cell.row, cell.col), rgce.clone());
            }
        }
    }
    for cell in &mut cells {
        let (row, col) = (cell.row, cell.col);
        if let CellValue::Formula { rgce, text, .. } = &mut cell.value {
            let effective = match formula::shared_master(rgce) {
                Some((mr, mc)) => masters
                    .get(&(mr, mc))
                    .map(|m| {
                        formula::shift_relative(
                            m,
                            row as i32 - mr as i32,
                            col as i32 - mc as i32,
                        )
                    })
                    .unwrap_or_default(),
                None => rgce.clone(),
            };
            if effective.is_empty() {
                continue;
            }
            let local = FormulaCtx {
                row,
                col,
                sheet: ctx.sheet,
                names: ctx.names,
                extern_sheets: ctx.extern_sheets,
                biff8: ctx.biff8,
            };
            *text = formula::decompile(&effective, &local);
        }
    }
    if frozen_flags {
        furniture.frozen = pane.filter(|&(rows, cols)| rows > 0 || cols > 0);
    }
    Ok((cells, furniture))
}

/// `FORMAT` record: `ifmt` u16 then the format code as a string.
fn parse_format(data: &[u8], biff8: bool) -> Option<(u16, String)> {
    if data.len() < 3 {
        return None;
    }
    let ifmt = u16::from_le_bytes([data[0], data[1]]);
    let code = if biff8 {
        parse_unicode_string(&data[2..])
    } else {
        let cch = data[2] as usize;
        decode_cp1252(data.get(3..3 + cch).unwrap_or(&[]))
    };
    Some((ifmt, code))
}

/// One workbook-level defined name (`docs/xls.md` §35).
///
/// Excel keeps three very different things in the same `NAME` record: a range
/// (`=Data!$A$1:$B$3`), a constant (`=0.07`) and a formula
/// (`=COUNTA(Data!$A$1:$A$3)`). [`DefinedName::formula`] is the decompiled
/// token stream, so which kind it is shows up in the text.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct DefinedName {
    /// The name as Excel's name box shows it. Built-in names are spelled out
    /// (`Print_Area`, `_FilterDatabase`).
    pub name: String,
    /// For a built-in name, the byte that indexes it (0x06 = `Print_Area`).
    pub builtin: Option<u8>,
    /// Hidden from the name box (`grbit` bit 0).
    pub hidden: bool,
    /// The decompiled token stream, without the leading `=`.
    pub formula: String,
    /// The raw token stream, for callers that want to re-emit it unchanged.
    pub rgce: Vec<u8>,
}

/// A defined name's `NAME` record split into its fields (MS-XLS §2.4.150).
///
/// The layout is `grbit | chKey | cch | cce | ixals | itab | cchCustMenu |
/// cchDescription | cchHelptopic | cchStatustext` (14 bytes), then the name as
/// a `ShortXLUnicodeString` — and in BIFF8 that is a width **flag byte followed
/// by** the characters, with no second count, so the characters start at 15
/// (`docs/xls.md` §35).
fn parse_name_body(data: &[u8], biff8: bool) -> Option<(u16, String, &[u8])> {
    if data.len() < 14 {
        return None;
    }
    let grbit = u16::from_le_bytes([data[0], data[1]]);
    let cch = data[3] as usize;
    let cce = u16::from_le_bytes([data[4], data[5]]) as usize;
    let (name_at, wide) = if biff8 {
        (15, data.get(14).copied().unwrap_or(0) & 0x01 != 0)
    } else {
        (14, false)
    };
    let name_len = cch * if wide { 2 } else { 1 };
    let name = data.get(name_at..name_at + name_len)?;
    let formula_at = name_at + name_len;
    let rgce = data.get(formula_at..formula_at + cce)?;
    let text = if wide {
        office_enc::decode_utf16le(name)
    } else {
        decode_cp1252(name)
    };
    Some((grbit, text, rgce))
}

/// BIFF8 `XLUnicodeString` (no CONTINUE): cch u16, flags u8, chars, runs, ext.
pub fn parse_unicode_string(data: &[u8]) -> String {
    if data.len() < 3 {
        return String::new();
    }
    let cch = u16::from_le_bytes([data[0], data[1]]) as usize;
    let flags = data[2];
    let high = flags & 0x01 != 0;
    let rich = flags & 0x08 != 0;
    let ext = flags & 0x04 != 0;
    let mut off = 3usize;
    let c_run = if rich && data.len() >= off + 2 {
        let n = u16::from_le_bytes([data[off], data[off + 1]]) as usize;
        off += 2;
        n
    } else {
        0
    };
    let cb_ext = if ext && data.len() >= off + 4 {
        let n = u32::from_le_bytes([data[off], data[off + 1], data[off + 2], data[off + 3]]) as usize;
        off += 4;
        n
    } else {
        0
    };
    let s = if high {
        let bytes = data.get(off..off + cch * 2).unwrap_or(&[]);
        String::from_utf16_lossy(
            &bytes
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect::<Vec<_>>(),
        )
    } else {
        decode_cp1252(data.get(off..off + cch).unwrap_or(&[]))
    };
    let _ = (c_run, cb_ext);
    s
}

/// Decode a 32-bit RK value: bit 1 = integer, bit 0 = divide by 100.
///
/// * integer form: `(rk as i32) >> 2`
/// * double form: the top 32 bits of an IEEE-754 double whose low 32 bits are
///   zero, i.e. `f64::from_bits((rk & 0xFFFF_FFFC) as u64) << 32)`
pub fn decode_rk(rk: u32) -> f64 {
    let mut v = if rk & 0x02 != 0 {
        ((rk as i32) >> 2) as f64
    } else {
        f64::from_bits(((rk & 0xFFFF_FFFC) as u64) << 32)
    };
    if rk & 0x01 != 0 {
        v /= 100.0;
    }
    v
}

#[cfg(test)]
mod biff5_tests {
    //! A hand-built BIFF5 (Excel 5.0/95) workbook stream.
    //!
    //! `samples/ms/excel95.xls` (written by Microsoft Excel via COM) is the real
    //! thing and is covered by the integration tests; this synthetic stream
    //! exists so the reader can be exercised without that file.
    use super::*;

    fn rec(kind: u16, body: &[u8], out: &mut Vec<u8>) {
        out.extend_from_slice(&kind.to_le_bytes());
        out.extend_from_slice(&(body.len() as u16).to_le_bytes());
        out.extend_from_slice(body);
    }

    fn bof(version: u16, dt: u16, out: &mut Vec<u8>) {
        let mut b = Vec::new();
        b.extend_from_slice(&version.to_le_bytes());
        b.extend_from_slice(&dt.to_le_bytes());
        b.extend_from_slice(&0x0E5Bu16.to_le_bytes()); // rupBuild
        b.extend_from_slice(&0x07C9u16.to_le_bytes()); // rupYear
        b.extend_from_slice(&0u32.to_le_bytes()); // flags
        b.extend_from_slice(&0x0500u32.to_le_bytes()); // lowest version
        rec(REC_BOF, &b, out);
    }

    fn label(row: u16, col: u16, text: &[u8], out: &mut Vec<u8>) {
        let mut b = Vec::new();
        b.extend_from_slice(&row.to_le_bytes());
        b.extend_from_slice(&col.to_le_bytes());
        b.extend_from_slice(&0u16.to_le_bytes()); // xf
        b.extend_from_slice(&(text.len() as u16).to_le_bytes());
        b.extend_from_slice(text); // BIFF5: no grbit, code page bytes
        rec(REC_LABEL, &b, out);
    }

    fn number(row: u16, col: u16, v: f64, out: &mut Vec<u8>) {
        let mut b = Vec::new();
        b.extend_from_slice(&row.to_le_bytes());
        b.extend_from_slice(&col.to_le_bytes());
        b.extend_from_slice(&0u16.to_le_bytes());
        b.extend_from_slice(&v.to_le_bytes());
        rec(REC_NUMBER, &b, out);
    }

    fn workbook_stream() -> Vec<u8> {
        let mut sheet = Vec::new();
        bof(0x0500, 0x0010, &mut sheet);
        label(0, 0, b"BIFF5-TEXT", &mut sheet);
        // 0xE9 is 'é' in CP1252, so the byte must be spelled out.
        label(1, 0, b"caf\xE9", &mut sheet);
        number(2, 0, 1234.5, &mut sheet);
        rec(REC_EOF, &[], &mut sheet);

        let mut s = Vec::new();
        bof(0x0500, 0x0005, &mut s);
        rec(REC_CODEPAGE, &1252u16.to_le_bytes(), &mut s);
        rec(REC_DATEMODE, &0u16.to_le_bytes(), &mut s);

        // BoundSheet8 needs the sheet offset, which depends on its own length:
        // build it with a placeholder, then patch the offset in.
        let mut boundsheet = Vec::new();
        boundsheet.extend_from_slice(&0u32.to_le_bytes());
        boundsheet.push(0); // grbit: visible
        boundsheet.push(0); // dt: worksheet
        boundsheet.push(4); // cch
        boundsheet.extend_from_slice(b"Old5");
        let sheet_at = s.len() + 4 + boundsheet.len();
        boundsheet[0..4].copy_from_slice(&(sheet_at as u32).to_le_bytes());
        rec(REC_BOUNDSHEET, &boundsheet, &mut s);

        rec(REC_EOF, &[], &mut s);
        s.extend_from_slice(&sheet);
        s
    }

    /// A chart sheet is a `BOUNDSHEET` with `dt == 2` pointing at a substream
    /// whose `BOF` has `dt == 0x0020`. Its records are chart-specific, so the
    /// sheet must still be *enumerated* (name + kind) with no cells rather than
    /// being dropped or parsed as a worksheet.
    #[test]
    fn enumerates_a_chart_sheet_without_cells() {
        let mut chart = Vec::new();
        bof(0x0600, 0x0020, &mut chart);
        rec(0x1001, &[0u8; 8], &mut chart); // Chart
        rec(0x1002, &[0u8; 4], &mut chart); // chart format-ish
        rec(REC_EOF, &[], &mut chart);

        let mut sheet = Vec::new();
        bof(0x0600, 0x0010, &mut sheet);
        label(0, 0, b"ChartSrc", &mut sheet);
        rec(REC_EOF, &[], &mut sheet);

        let mut s = Vec::new();
        bof(0x0600, 0x0005, &mut s);
        rec(REC_CODEPAGE, &1200u16.to_le_bytes(), &mut s);
        // Two BoundSheet8 records; offsets are patched once both are laid out.
        let mut bs = Vec::new();
        for (name, dt) in [("Data", 0u8), ("Chart1", 2u8)] {
            bs.push((name, dt));
        }
        let mut patches = Vec::new();
        for (name, dt) in &bs {
            let mut b = Vec::new();
            b.extend_from_slice(&0u32.to_le_bytes());
            b.push(0);
            b.push(*dt);
            b.push(name.len() as u8);
            b.push(1); // grbit: UTF-16 name
            for ch in name.encode_utf16() {
                b.extend_from_slice(&ch.to_le_bytes());
            }
            patches.push((s.len() + 4, b.len()));
            rec(REC_BOUNDSHEET, &b, &mut s);
        }
        rec(REC_EOF, &[], &mut s);
        let sheet_at = s.len() as u32;
        s.extend_from_slice(&sheet);
        let chart_at = s.len() as u32;
        s.extend_from_slice(&chart);
        // First BoundSheet8 points at the worksheet, second at the chart.
        for (k, (at, len)) in patches.iter().enumerate() {
            let off = if k == 0 { sheet_at } else { chart_at };
            s[*at..*at + 4].copy_from_slice(&off.to_le_bytes());
            let _ = len;
        }

        let wb = parse_stream(&s).expect("workbook with a chart sheet");
        assert_eq!(wb.sheets.len(), 2);
        assert_eq!(wb.sheets[0].name, "Data");
        assert_eq!(wb.sheets[0].kind, SheetKind::Worksheet);
        assert_eq!(wb.sheets[0].cells.len(), 1);
        assert_eq!(wb.sheets[1].name, "Chart1");
        assert_eq!(wb.sheets[1].kind, SheetKind::Chart);
        assert!(wb.sheets[1].cells.is_empty());
    }

    #[test]
    fn parses_a_biff5_workbook() {
        let stream = workbook_stream();
        let wb = parse_stream(&stream).expect("BIFF5 stream");
        assert_eq!(wb.biff_version, 0x0500);
        assert_eq!(wb.codepage, 1252);
        assert_eq!(wb.sheets.len(), 1);
        let sheet = &wb.sheets[0];
        assert_eq!(sheet.name, "Old5");
        assert_eq!(sheet.cells.len(), 3);
        match &sheet.cells[0].value {
            CellValue::Text(t) => assert_eq!(t, "BIFF5-TEXT"),
            other => panic!("expected text, got {other:?}"),
        }
        match &sheet.cells[1].value {
            CellValue::Text(t) => assert_eq!(t, "café"),
            other => panic!("expected text, got {other:?}"),
        }
        match &sheet.cells[2].value {
            CellValue::Number(v) => assert_eq!(*v, 1234.5),
            other => panic!("expected number, got {other:?}"),
        }
    }

    /// The token arrays below were copied byte-for-byte out of
    /// `samples/ms/excel95.xls` and `samples/ms/biff5mix.xls`, which Microsoft
    /// Excel 95 wrote. They pin the BIFF5 reference encoding: the column is one
    /// byte and the two relative flags live in the top of the row word.
    #[test]
    fn decompiles_real_biff5_token_arrays() {
        use crate::formula::{decompile, Ctx};
        let ctx = Ctx {
            row: 0,
            col: 1,
            sheet: "Sheet1",
            names: &[],
            extern_sheets: &[],
            biff8: false,
        };
        let cases: &[(&[u8], &str)] = &[
            // =A2  (row word 0xC001 = fColRel|fRwRel + row 1, column 0)
            (&[0x44, 0x01, 0xC0, 0x00], "A2"),
            // =A2+1
            (&[0x44, 0x01, 0xC0, 0x00, 0x1E, 0x01, 0x00, 0x03], "A2+1"),
            // =A2*2
            (&[0x44, 0x01, 0xC0, 0x00, 0x1E, 0x02, 0x00, 0x05], "A2*2"),
            // =B1+C1
            (&[0x44, 0x00, 0xC0, 0x01, 0x44, 0x00, 0xC0, 0x02, 0x03], "B1+C1"),
            // =SUM(A1:A3) — ptgArea then the 4-byte ptgAttr with grbit 0x10
            (
                &[0x25, 0x00, 0xC0, 0x02, 0xC0, 0x00, 0x00, 0x19, 0x10, 0x00, 0x00],
                "SUM(A1:A3)",
            ),
        ];
        for (rgce, want) in cases {
            assert_eq!(decompile(rgce, &ctx), *want, "rgce {rgce:02x?}");
        }
        // The same bytes read as BIFF8 give nonsense, which is the point: the
        // two encodings are not interchangeable.
        let biff8 = Ctx { biff8: true, ..ctx };
        assert_ne!(decompile(&[0x44, 0x01, 0xC0, 0x00], &biff8), "A2");
    }
}

#[cfg(test)]
mod xor_tests {
    //! XOR obfuscation (MS-OFFCRYPTO "method 1"), tested by *encrypting* a
    //! synthetic workbook with the inverse transform and reading it back.
    //!
    //! `samples/ms/xor.xls` is a real Microsoft-written XOR workbook (Excel 95
    //! with a write password) and is covered by the integration tests; this
    //! synthetic stream keeps the unit test independent of that file.
    use super::*;

    const PW: &str = "secret123";

    fn rec(kind: u16, body: &[u8], out: &mut Vec<u8>) {
        out.extend_from_slice(&kind.to_le_bytes());
        out.extend_from_slice(&(body.len() as u16).to_le_bytes());
        out.extend_from_slice(body);
    }

    fn bof(version: u16, dt: u16, out: &mut Vec<u8>) {
        let mut b = Vec::new();
        b.extend_from_slice(&version.to_le_bytes());
        b.extend_from_slice(&dt.to_le_bytes());
        b.extend_from_slice(&0x0E5Bu16.to_le_bytes());
        b.extend_from_slice(&0x07C9u16.to_le_bytes());
        b.extend_from_slice(&0u32.to_le_bytes());
        b.extend_from_slice(&0x0600u32.to_le_bytes());
        rec(REC_BOF, &b, out);
    }

    /// Inverse of `office_crypto::xor::decrypt_run`.
    fn encrypt_run(data: &[u8], arr: &[u8; 16], offset: usize, boundsheet: bool) -> Vec<u8> {
        let mut index = (offset + data.len()) % 16;
        if boundsheet {
            index = (index + 4) % 16;
        }
        let mut out = Vec::with_capacity(data.len());
        for byte in data {
            out.push(byte.rotate_left(5) ^ arr[index]);
            index = (index + 1) % 16;
        }
        out
    }

    /// Build a workbook whose `Workbook` stream is XOR obfuscated.
    fn xor_workbook() -> Vec<u8> {
        // 1. Plain layout, with the sheet offset left for later.
        let mut sheet = Vec::new();
        bof(0x0600, 0x0010, &mut sheet);
        let mut label = Vec::new();
        label.extend_from_slice(&0u16.to_le_bytes()); // row
        label.extend_from_slice(&0u16.to_le_bytes()); // col
        label.extend_from_slice(&0u16.to_le_bytes()); // xf
        label.extend_from_slice(&5u16.to_le_bytes()); // cch: 5 characters
        label.push(1); // grbit: UTF-16
        label.extend_from_slice(&[b'O', 0, b'B', 0, b'F', 0, b'U', 0, b'S', 0]);
        rec(REC_LABEL, &label, &mut sheet);
        let mut num = Vec::new();
        num.extend_from_slice(&1u16.to_le_bytes());
        num.extend_from_slice(&0u16.to_le_bytes());
        num.extend_from_slice(&0u16.to_le_bytes());
        num.extend_from_slice(&42.5f64.to_le_bytes());
        rec(REC_NUMBER, &num, &mut sheet);
        rec(REC_EOF, &[], &mut sheet);

        let mut s = Vec::new();
        bof(0x0600, 0x0005, &mut s);
        // The FILEPASS record is 10 bytes and goes right after the 20-byte BOF,
        // so every later offset moves by 10.
        let mut filepass = Vec::new();
        filepass.extend_from_slice(&0u16.to_le_bytes()); // wEncryptionType: XOR
        filepass.extend_from_slice(&office_crypto::xor::key(PW).to_le_bytes());
        filepass.extend_from_slice(&office_crypto::xor::verifier(PW).to_le_bytes());
        rec(REC_FILEPASS, &filepass, &mut s);
        rec(REC_CODEPAGE, &1200u16.to_le_bytes(), &mut s);
        rec(REC_DATEMODE, &0u16.to_le_bytes(), &mut s);

        let mut boundsheet = Vec::new();
        boundsheet.extend_from_slice(&0u32.to_le_bytes());
        boundsheet.push(0);
        boundsheet.push(0);
        boundsheet.push(2); // cch
        boundsheet.push(1); // grbit: UTF-16
        boundsheet.extend_from_slice(&[b'O', 0, b'B', 0]);
        let sheet_at = s.len() + 4 + boundsheet.len();
        boundsheet[0..4].copy_from_slice(&(sheet_at as u32).to_le_bytes());
        rec(REC_BOUNDSHEET, &boundsheet, &mut s);
        rec(REC_EOF, &[], &mut s);
        s.extend_from_slice(&sheet);

        // 2. Obfuscate in place, honouring the plaintext exceptions.
        let arr = office_crypto::xor::array(PW);
        let recs = records(&s);
        let mut out = s.clone();
        for r in &recs {
            let total = 4 + r.data.len();
            match r.kind {
                REC_FILEPASS
                | REC_BOF
                | REC_USREXCL
                | REC_FILELOCK
                | REC_INTERFACEHDR
                | REC_RRDINFO
                | REC_RRDHEAD => {}
                REC_BOUNDSHEET => {
                    let keep = r.data.len().min(4);
                    let start = r.offset + 4 + keep;
                    let end = r.offset + total;
                    let run = encrypt_run(&s[start..end], &arr, start, true);
                    out[start..end].copy_from_slice(&run);
                }
                _ => {
                    let start = r.offset + 4;
                    let run = encrypt_run(&s[start..r.offset + total], &arr, start, false);
                    out[start..r.offset + total].copy_from_slice(&run);
                }
            }
        }
        out
    }

    #[test]
    fn decrypts_an_xor_obfuscated_workbook() {
        let encrypted = xor_workbook();
        // The obfuscated stream must not look like a readable workbook...
        assert!(parse_stream(&encrypted).is_err());
        // ...but opens with the password.
        let wb = parse_stream_with_password(&encrypted, PW).expect("XOR workbook");
        assert_eq!(wb.biff_version, 0x0600);
        match &wb.encryption {
            Some(office_crypto::Scheme::Xor { key }) => {
                assert_eq!(*key, office_crypto::xor::key(PW))
            }
            other => panic!("expected XOR scheme, got {other:?}"),
        }
        assert_eq!(wb.sheets.len(), 1);
        let sheet = &wb.sheets[0];
        assert_eq!(sheet.name, "OB");
        assert_eq!(sheet.cells.len(), 2);
        match &sheet.cells[0].value {
            CellValue::Text(t) => assert_eq!(t, "OBFUS"),
            other => panic!("expected text, got {other:?}"),
        }
        match &sheet.cells[1].value {
            CellValue::Number(v) => assert_eq!(*v, 42.5),
            other => panic!("expected number, got {other:?}"),
        }
    }

    #[test]
    fn rejects_a_wrong_password_on_an_xor_workbook() {
        let encrypted = xor_workbook();
        assert!(matches!(
            parse_stream_with_password(&encrypted, "nope"),
            Err(Error::WrongPassword)
        ));
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn refuses_an_encrypted_workbook_without_a_password() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/encrypted.xls");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let bytes = std::fs::read(p).unwrap();
        assert!(matches!(parse(&bytes), Err(Error::Encrypted)));
        assert!(matches!(
            parse_with_password(&bytes, "wrong-password"),
            Err(Error::WrongPassword)
        ));
    }

    #[test]
    fn reads_the_sheet_view_of_the_sample() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/view-nogrid.xls");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let bytes = std::fs::read(p).unwrap();
        let wb = parse(&bytes).expect("parse");
        let f = &wb.sheets[0].furniture;
        assert!(!f.gridlines);
        assert!(f.headings);
        assert!(f.outline_symbols);
        assert_eq!(f.zoom, 100);
    }

    /// A workbook Excel wrote with four differently placed comment boxes
    /// (`tools/tmp_cmt.ps1`): the reader reports the cells each box spans
    /// (`docs/xls.md` §32.6).
    #[test]
    fn reads_the_comment_boxes_excel_anchored() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/comment-boxes.xls");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let bytes = std::fs::read(p).unwrap();
        let wb = parse(&bytes).expect("parse");
        let got = &wb.sheets[0].comments;
        assert_eq!(got.len(), 4, "{got:?}");
        let cells: Vec<_> = got.iter().map(|c| (c.at, c.to)).collect();
        assert_eq!(
            cells,
            vec![
                (Some((0, 1)), Some((4, 2))),   // a fresh note's default box
                (Some((7, 3)), Some((11, 5))),  // moved to (200, 100) points
                (Some((3, 1)), Some((9, 4))),   // resized to 160 x 80 points
                (Some((10, 5)), Some((19, 9))), // moved and resized
            ]
        );
    }

    #[test]
    fn reads_the_outline_of_the_sample() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/grouped.xls");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let bytes = std::fs::read(p).unwrap();
        let wb = parse(&bytes).expect("parse");
        let f = &wb.sheets[0].furniture;
        // Excel's sample: rows 2..4 in level 1, rows 3..4 also in level 2, row 5
        // is the collapsed summary and rows 3..4 are hidden with it.
        assert_eq!(
            f.outlined_rows,
            vec![(1, 1, false), (2, 2, false), (3, 2, false), (4, 0, true)]
        );
        assert_eq!(f.outlined_columns, vec![(1, 1, false), (2, 1, false)]);
        assert_eq!(f.hidden_rows, vec![1, 2, 3]);
        // The hidden columns of that sample are none: `B:C` is only grouped.
        assert!(f.hidden_columns.is_empty(), "{:?}", f.hidden_columns);
    }

    #[test]
    fn reads_conditional_formats_from_the_sample() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/condfmt.xls");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let bytes = std::fs::read(p).unwrap();
        let wb = parse(&bytes).expect("parse");
        let ranges = &wb.sheets[0].conditional;
        assert_eq!(ranges.len(), 2);
        assert_eq!(ranges[0].first, (0, 0));
        assert_eq!(ranges[0].last, (5, 0));
        let rule = &ranges[0].rules[0];
        assert_eq!(rule.kind, RuleKind::CellValue);
        assert_eq!(rule.operator, ConditionOperator::Equal);
        assert_eq!(rule.formula1, "40");
        assert_eq!(rule.format.bold, Some(true));
        assert_eq!(rule.format.fill, Some(Fill::solid((255, 255, 0))));
        let second = &ranges[1].rules[0];
        assert_eq!(second.kind, RuleKind::Formula);
        assert_eq!(second.formula1, "A1>30");
        assert_eq!(second.format.colour, Some((255, 0, 0)));
    }

    #[test]
    fn reads_a_border_only_condition_from_the_sample() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/cfv-bdr.xls");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let bytes = std::fs::read(p).unwrap();
        let wb = parse(&bytes).expect("parse");
        let rule = &wb.sheets[0].conditional[0].rules[0];
        let border = rule.format.border.expect("a border");
        assert_eq!(border.left.style, BorderStyle::Thin);
        assert_eq!(border.left.colour, Some((255, 0, 0)));
        assert_eq!(border.bottom.style, BorderStyle::Thin);
        assert_eq!(rule.format.bold, None);
    }

    #[test]
    fn decrypts_the_sample_workbook() {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/encrypted.xls");
        if !std::path::Path::new(p).exists() {
            return;
        }
        let bytes = std::fs::read(p).unwrap();
        let wb = parse_with_password(&bytes, "secret123").expect("decrypt");
        assert_eq!(wb.encryption.as_ref().map(|s| s.name()), Some("RC4 (legacy, v1.1)"));
        assert_eq!(wb.biff_version, 0x0600);
        let s = wb.sheets.first().expect("one sheet");
        assert!(s.cells.iter().any(|c| matches!(&c.value, CellValue::Text(t) if t.contains("ENCRYPTED"))));
    }

    #[test]
    fn rk_integer_and_double_forms() {
        assert_eq!(decode_rk(0x0000_0006), 1.0); // 1<<2 | fInt
        assert_eq!(decode_rk(0x4000_0000), 2.0); // top half of 2.0f64
        assert_eq!(decode_rk(0x4093_4A00), 1234.5);
        assert_eq!(decode_rk(0xC01C_0000), -7.0);
        // 12345 with fX100 flag -> 123.45
        assert_eq!(decode_rk((12345 << 2) | 3), 123.45);
    }

    #[test]
    fn unicode_string_roundtrip() {
        // "AB" as UTF-16LE
        let mut d = vec![2, 0, 0x01, b'A', 0, b'B', 0];
        assert_eq!(parse_unicode_string(&d), "AB");
        // "AB" compressed
        d = vec![2, 0, 0x00, b'A', b'B'];
        assert_eq!(parse_unicode_string(&d), "AB");
    }

    /// `"B12"` → `(11, 1)`.
    fn addr(a: &str) -> (u16, u16) {
        let split = a.find(|c: char| c.is_ascii_digit()).unwrap();
        let (letters, digits) = a.split_at(split);
        let mut col = 0u16;
        for c in letters.chars() {
            col = col * 26 + (c.to_ascii_uppercase() as u16 - b'A' as u16 + 1);
        }
        (digits.parse::<u16>().unwrap() - 1, col - 1)
    }

    fn sample_file(name: &str) -> Option<Workbook> {
        let p = format!("{}/../../samples/{name}", env!("CARGO_MANIFEST_DIR"));
        if !std::path::Path::new(&p).exists() {
            return None;
        }
        Some(open(&p).unwrap_or_else(|e| panic!("parse {name}: {e}")))
    }

    #[test]
    fn decompiles_real_formulas_from_the_sample() {
        let Some(wb) = sample_file("formulas.xls") else { return };
        let f = wb.sheet("F").expect("sheet F");
        // The exact text WPS/Excel put in each cell when the file was written.
        let want = [
            ("B1", "A1+A2"),
            ("B2", "A1*A2"),
            ("B3", "SUM(A1:A2)"),
            ("B4", "A1/A2"),
            ("B5", "A1^2"),
            ("B6", "IF(A1>5,\"big\",\"small\")"),
            ("B7", "AVERAGE(A1:A2)"),
            ("B8", "MAX(A1:A2)"),
            ("B9", "-A1"),
            ("B10", "A1&\"x\""),
            ("B11", "A1>5"),
            ("B12", "ROUND(A3,1)"),
            ("B13", "SUM(A1:A2)*2"),
            ("B14", "ABS(A1-A2)"),
            ("B15", "A1<>A2"),
            ("B16", "SUM(A1,A2)"),
            ("C1", "G!A1"),
            ("C2", "SUM(G!A1,3)"),
        ];
        for (a, text) in want {
            let (row, col) = addr(a);
            let cell = f.cell(row, col).unwrap_or_else(|| panic!("{a} missing"));
            assert_eq!(wb.formula_text(cell), Some(text), "formula in {a}");
        }
    }

    #[test]
    fn applies_number_formats_from_the_sample() {
        let Some(wb) = sample_file("formulas.xls") else { return };
        let f = wb.sheet("F").expect("sheet F");
        let show = |a: &str| {
            let (row, col) = addr(a);
            wb.cell_text(f.cell(row, col).expect(a))
        };
        assert_eq!(show("A3"), "1234.57");          // 0.00
        assert_eq!(show("A4"), "25.00%");           // 0.00%
        assert_eq!(show("A5"), "2024-03-05");       // yyyy-mm-dd
        assert_eq!(show("A6"), "$45,356.00");       // $#,##0.00
        assert_eq!(show("A1"), "10");               // General
        // The custom formats really came out of FORMAT records.
        assert!(wb.formats.values().any(|c| c.contains("yyyy")));
    }

    #[test]
    fn reads_comments_and_hyperlinks_from_the_sample() {
        // `samples/ms/notes-hlink.xls`: A1 comment by "ops", A4 by "qa",
        // B2 links to example.com and B5 is a mailto.
        let Some(wb) = sample_file("ms/notes-hlink.xls") else { return };
        let sheet = &wb.sheets[0];
        assert_eq!(sheet.comments.len(), 2, "{:?}", sheet.comments);
        assert_eq!(sheet.comments[0].row, 0);
        assert_eq!(sheet.comments[0].col, 0);
        assert_eq!(sheet.comments[0].author, "ops");
        assert_eq!(sheet.comments[0].text, "reviewed by ops");
        assert_eq!(sheet.comments[1].row, 3);
        assert_eq!(sheet.comments[1].author, "qa");
        assert_eq!(sheet.comments[1].text, "two lines, second line here");

        assert_eq!(sheet.hyperlinks.len(), 2, "{:?}", sheet.hyperlinks);
        assert_eq!(sheet.hyperlinks[0].first, (1, 1));
        assert_eq!(sheet.hyperlinks[0].last, (1, 1));
        assert_eq!(sheet.hyperlinks[0].url, "https://example.com/page");
        assert_eq!(sheet.hyperlinks[0].text, "click me");
        assert_eq!(sheet.hyperlinks[1].first, (4, 1));
        assert_eq!(sheet.hyperlinks[1].url, "mailto:someone@example.com");
        assert_eq!(sheet.hyperlinks[1].text, "mail us");
    }

    /// Two charts on one sheet: the writer's own output must read back with
    /// both titles, and a series name must not be mistaken for a title (the
    /// text frame `0x104F` is what tells them apart, §33).
    #[test]
    fn reads_a_hidden_sheet_from_the_written_sample() {
        let Some(wb) = sample_file("written-hidden-sheets.xls") else { return };
        assert_eq!(wb.sheets.len(), 2);
        assert_eq!(wb.sheets[0].name, "Visible");
        assert!(!wb.sheets[0].hidden);
        assert_eq!(wb.sheets[1].name, "Hidden");
        assert!(wb.sheets[1].hidden, "the second sheet is hidden");
    }

    #[test]
    fn reads_labels_and_their_format_from_the_written_sample() {
        let Some(wb) = sample_file("written-chart-labels.xls") else { return };
        assert_eq!(wb.charts.len(), 2, "{:?}", wb.charts);
        let first = &wb.charts[0];
        assert_eq!(first.kind, Some(chart::ChartKind::Column));
        assert!(first.data_labels, "the first chart prints its values");
        assert!(!first.legend, "and has no legend");
        assert_eq!(first.label_format, None, "its labels use the default format");
        let second = &wb.charts[1];
        assert_eq!(second.kind, Some(chart::ChartKind::Bar));
        assert!(second.data_labels && second.legend);
        assert_eq!(second.label_format.as_deref(), Some("0.0%"));
    }

    #[test]
    fn reads_two_charts_from_the_written_sample() {
        let Some(wb) = sample_file("written-chart.xls") else { return };
        assert_eq!(wb.charts.len(), 2, "{:?}", wb.charts);
        assert_eq!(wb.charts[0].kind, Some(chart::ChartKind::Line));
        assert_eq!(wb.charts[0].title.as_deref(), Some("WRITER-CHART"));
        assert_eq!(wb.charts[0].series, ["Sales"]);
        assert_eq!(wb.charts[1].kind, Some(chart::ChartKind::Column));
        assert_eq!(wb.charts[1].title.as_deref(), Some("WRITER-SECOND"));
        assert_eq!(wb.charts[1].series, ["Sales"]);
        // Both charts plot `B2:B7`; the first one names the categories, the
        // second leaves the template's 8-byte "number the points 1, 2, 3…".
        let values = wb.charts[0].values.expect("values range");
        assert_eq!(values.a1(), "B2:B7");
        assert_eq!(values, wb.charts[1].values.expect("values range"));
        assert_eq!(wb.charts[0].categories.expect("category range").a1(), "A2:A7");
        assert_eq!(wb.charts[1].categories, None);
    }

    /// A scatter chart links its Y values with `id = 1` and its X values with
    /// `id = 2`, so the two ranges come back as values and categories
    /// (`docs/xls.md` §33.12).
    #[test]
    fn reads_a_scatter_chart_from_the_written_sample() {
        let Some(wb) = sample_file("written-scatter.xls") else { return };
        assert_eq!(wb.charts.len(), 2, "{:?}", wb.charts);
        for chart in &wb.charts {
            assert_eq!(chart.kind, Some(chart::ChartKind::Scatter));
            assert_eq!(chart.values.expect("Y values").a1(), "B2:B7");
            assert_eq!(chart.categories.expect("X values").a1(), "A2:A7");
            assert_eq!(chart.series, ["Sales"]);
        }
        assert_eq!(wb.charts[0].title.as_deref(), Some("WRITER-SCATTER"));
        assert!(!wb.charts[0].legend);
        assert_eq!(wb.charts[1].title.as_deref(), Some("WRITER-SCATTER-LEGEND"));
        assert!(wb.charts[1].legend);
    }

    /// A radar chart is typed by its `RadarChart` record (`docs/xls.md` §33.13).
    #[test]
    fn reads_a_radar_chart_from_the_written_sample() {
        let Some(wb) = sample_file("written-radar.xls") else { return };
        assert_eq!(wb.charts.len(), 2, "{:?}", wb.charts);
        for chart in &wb.charts {
            assert_eq!(chart.kind, Some(chart::ChartKind::Radar));
            assert_eq!(chart.values.expect("values").a1(), "B2:B7");
            assert_eq!(chart.categories.expect("categories").a1(), "A2:A7");
        }
        assert_eq!(wb.charts[0].title.as_deref(), Some("WRITER-RADAR"));
        assert!(!wb.charts[0].legend);
        assert!(wb.charts[1].legend);
    }

    /// Every kind against every variant, round-tripped through our own
    /// reader: the writer picks a different record panel per kind and a
    /// different tail per legend/label switch (`docs/xls.md` §33.1, §33.10),
    /// so the eight-times-four grid is where a wrong branch shows up.
    #[test]
    fn every_chart_kind_and_variant_round_trips() {
        use crate::write::{ChartKind, ChartSpec, SheetData, write_workbook};
        let kinds = [
            (ChartKind::Line, chart::ChartKind::Line),
            (ChartKind::Column, chart::ChartKind::Column),
            (ChartKind::Bar, chart::ChartKind::Bar),
            (ChartKind::Pie, chart::ChartKind::Pie),
            (ChartKind::Area, chart::ChartKind::Area),
            (ChartKind::Doughnut, chart::ChartKind::Doughnut),
            (ChartKind::Scatter, chart::ChartKind::Scatter),
            (ChartKind::Radar, chart::ChartKind::Radar),
        ];
        let mut cells = vec![
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("Month".into()), runs: None },
            Cell { row: 0, col: 1, xf: 0, value: CellValue::Text("Sales".into()), runs: None },
        ];
        for row in 1u16..=6 {
            cells.push(Cell {
                row,
                col: 0,
                xf: 0,
                value: CellValue::Text(format!("M{row}")),
                runs: None,
            });
            cells.push(Cell {
                row,
                col: 1,
                xf: 0,
                value: CellValue::Number(f64::from(row) * 10.0),
                runs: None,
            });
        }
        for (kind, want) in kinds {
            for (variant, legend, labels) in [
                ("plain", false, false),
                ("legend", true, false),
                ("labels", false, true),
                ("legend+labels", true, true),
            ] {
                let mut spec = ChartSpec::new(kind, (1, 6, 1, 1), (8, 0))
                    .categories(1, 6, 0)
                    .title("MATRIX")
                    .series("Sales");
                if legend {
                    spec = spec.legend();
                }
                if labels {
                    spec = spec.labels().label_format("0.0%");
                }
                let charts = [spec];
                let sheet = SheetData::new("Data", &cells).with_charts(&charts);
                let bytes = write_workbook(&[sheet]);
                let wb = parse(&bytes).unwrap_or_else(|e| panic!("{want:?} {variant}: {e}"));
                let chart = wb.charts.first().expect("one chart");
                assert_eq!(chart.kind, Some(want), "{want:?} {variant}: kind");
                assert_eq!(chart.legend, legend, "{want:?} {variant}: legend");
                assert_eq!(chart.data_labels, labels, "{want:?} {variant}: labels");
                assert_eq!(
                    chart.label_format.as_deref(),
                    if labels { Some("0.0%") } else { None },
                    "{want:?} {variant}: label format"
                );
                assert_eq!(chart.title.as_deref(), Some("MATRIX"), "{want:?} {variant}");
                assert_eq!(chart.series, ["Sales"], "{want:?} {variant}");
                assert_eq!(chart.values.expect("values").a1(), "B2:B7", "{want:?} {variant}");
            }
        }
    }

    /// Excel's own chart sample: the two `Ref8U` links decode to the ranges the
    /// sheet really plots (`B2:B4` values, `A2:A4` categories).
    #[test]
    fn reads_a_chart_cell_links_from_the_excel_sample() {
        let Some(wb) = sample_file("chart.xls") else { return };
        let chart = wb.charts.first().expect("one chart");
        assert_eq!(chart.values.expect("values range").a1(), "B2:B4");
        assert_eq!(chart.categories.expect("category range").a1(), "A2:A4");
    }

#[test]
        fn reads_comments_from_the_excel_sample() {
        // `samples/ms/xlsnote.xls`: Excel 2016, two notes with two lines of text
        // in the second (docs/xls.md §32).
        let Some(wb) = sample_file("ms/xlsnote.xls") else { return };
        let sheet = &wb.sheets[0];
        assert_eq!(sheet.comments.len(), 2, "{:?}", sheet.comments);
        assert_eq!(sheet.comments[0].row, 0);
        assert_eq!(sheet.comments[0].col, 0);
        assert_eq!(sheet.comments[0].author, "bob");
        assert_eq!(sheet.comments[0].text, "first remark");
        assert_eq!(sheet.comments[1].row, 1);
        assert_eq!(sheet.comments[1].text, "second remark
line two");
    }

    #[test]
    fn reads_the_autofilter_range_from_the_sample() {
        // `samples/ms/autofilter.xls` was written by Excel 2016: an AutoFilter
        // over A1:C5, with the `kind` column filtered to "red".
        let Some(wb) = sample_file("ms/autofilter.xls") else { return };
        assert_eq!(
            wb.sheets[0].filter,
            Some(AutoFilter { first: (0, 0), last: (4, 2) }),
            "the name record carries the range"
        );
        assert_eq!(wb.sheets[0].name, "Filtered");
    }

    #[test]
    fn reads_validations_from_the_sample() {
        // `samples/ms/validation.xls` was written by Excel 2016: A1 picks from
        // a fixed list, A3 takes a whole number 1..10, A5 picks from D1:D3.
        let Some(wb) = sample_file("ms/validation.xls") else { return };
        let v = &wb.sheets[0].validations;
        assert_eq!(v.len(), 3, "{v:?}");
        assert_eq!(v[0].kind, ValidationKind::List);
        assert_eq!(v[0].first, (0, 0));
        assert_eq!(v[0].last, (0, 0));
        assert!(v[0].allow_blank);
        assert!(v[0].show_dropdown);
        assert_eq!(v[0].prompt_title, "Colour");
        assert_eq!(v[0].prompt, "pick one of three");
        assert_eq!(v[0].error_title, "Not a colour");
        assert_eq!(v[0].error, "red, green or blue");
        assert_eq!(v[0].formula1, "red, green, blue");
        assert_eq!(v[1].kind, ValidationKind::Whole);
        assert_eq!(v[1].operator, ValidationOperator::Between);
        assert_eq!(v[1].first, (2, 0));
        assert_eq!(v[1].formula1, "1");
        assert_eq!(v[1].formula2, "10");
        assert_eq!(v[2].kind, ValidationKind::List);
        assert_eq!(v[2].first, (4, 0));
        assert!(v[2].formula1.contains("D1:D3"), "{:?}", v[2].formula1);
    }

    #[test]
    fn reads_fills_from_the_sample() {
        // `samples/ms/fills.xls` was written by Excel 2016: A1 solid red,
        // A3 50% grey with two colours, A5 a dark grid, A7 solid palette red.
        let Some(wb) = sample_file("ms/fills.xls") else { return };
        let at = |row: u16, col: u16| -> Fill {
            let cell = wb.sheets[0]
                .cells
                .iter()
                .find(|c| c.row == row && c.col == col)
                .unwrap_or_else(|| panic!("no cell {row},{col}"));
            wb.xfs[cell.xf as usize].fill
        };
        assert_eq!(at(0, 0), Fill::solid((0xFF, 0, 0)));
        assert_eq!(at(2, 0).pattern, Pattern::Gray50);
        assert!(at(2, 0).fore.is_some() && at(2, 0).back.is_some());
        assert_eq!(at(4, 0).pattern, Pattern::DarkGrid);
        assert_eq!(at(4, 0).fore, Some((0, 0, 0)));
        // A7 asks for `ColorIndex = 10`, which lands on palette entry 17
        // (Excel's `ColorIndex` numbering is not the BIFF `icv` one).
        assert_eq!(at(6, 0).pattern, Pattern::Solid);
        assert_eq!(at(6, 0).fore, Some((0, 0x80, 0)));
    }

    #[test]
    fn reads_alignment_from_the_sample() {
        // `samples/ms/align.xls` was written by Excel 2016 with A1/A2/A3 aligned
        // left/centre/right and A5/A6/A7 aligned top/centre/bottom.
        let Some(wb) = sample_file("ms/align.xls") else { return };
        let aligns: Vec<Align> = wb.xfs.iter().map(|xf| xf.align).collect();
        let valigns: Vec<VAlign> = wb.xfs.iter().map(|xf| xf.valign).collect();
        for want in [Align::Left, Align::Centre, Align::Right] {
            assert!(aligns.contains(&want), "{want:?} missing from {aligns:?}");
        }
        for want in [VAlign::Top, VAlign::Centre, VAlign::Bottom] {
            assert!(valigns.contains(&want), "{want:?} missing from {valigns:?}");
        }
        assert!(wb.xfs.iter().any(|xf| xf.wrap && xf.indent == 3));
    }

    #[test]
    fn reads_rotation_from_the_sample() {
        // `samples/ms/cells-orient.xls` was written by Excel 2016: one cell each
        // turned 45° / -45° / 90° / -90°, plus one with vertical text. Excel
        // stores the angle in `trot` as 45 / 135 / 90 / 180, and 255 for
        // stacked text (`docs/xls.md` §19.4).
        let Some(wb) = sample_file("ms/cells-orient.xls") else { return };
        let rotations: Vec<u8> = wb.xfs.iter().map(|xf| xf.rotation).collect();
        for want in [45u8, 135, 90, 180, 255] {
            assert!(rotations.contains(&want), "trot {want} missing from {rotations:?}");
        }
        // Every other XF stays at the default, horizontal text.
        assert!(rotations.iter().filter(|r| **r == 0).count() > 30, "{rotations:?}");
    }

    #[test]
    fn reads_borders_from_the_sample() {
        // `samples/ms/borders.xls` was written by Excel 2016: A1 has a thin box,
        // B2 a thick one, C3 only a double bottom edge, D1 both diagonals.
        let Some(wb) = sample_file("ms/borders.xls") else { return };
        let thin_box = wb.xfs.iter().any(|xf| {
            [xf.border.left, xf.border.right, xf.border.top, xf.border.bottom]
                .iter()
                .all(|b| b.style == BorderStyle::Thin)
        });
        assert!(thin_box, "no thin box in {:?}", wb.xfs);
        assert!(wb.xfs.iter().any(|xf| xf.border.bottom.style == BorderStyle::Double));
        assert!(wb.xfs.iter().any(|xf| xf.border.diagonal_down && xf.border.diagonal_up));
        // Excel writes 0x40 ("automatic") for the cell's border colours, which
        // reads back as `None`; the built-in style XFs do name palette indices.
        let a1 = wb.sheets[0].cells.iter().find(|c| c.row == 0 && c.col == 0).expect("A1");
        let border = wb.xfs[a1.xf as usize].border;
        assert_eq!(border.left.style, BorderStyle::Thin);
        assert!(border.left.colour.is_none(), "{:?}", border);
    }

    #[test]
    fn reads_protection_from_the_sample() {
        let wb = crate::open("../../samples/ms/protected.xls").expect("open");
        assert!(wb.sheets[0].protected);
        // Excel hashed the password "abc" into 0xCC1A (`tools/tmp_protect.ps1`).
        assert_eq!(wb.sheets[0].password_hash, Some(0xCC1A));
    }

    #[test]
    fn reads_hidden_rows_and_columns_from_the_sample() {
        let wb = crate::open("../../samples/ms/hidden.xls").expect("open");
        let furniture = &wb.sheets[0].furniture;
        assert_eq!(furniture.hidden_columns, vec![1], "column B");
        assert_eq!(furniture.hidden_rows, vec![1], "row 2");
    }

    #[test]
    fn reads_sheet_furniture_from_the_sample() {
        // `samples/ms/layout.xls` was written by Excel 2016 with A1:C1 merged,
        // widths 20/5/30, heights 40 and 22.5, and panes frozen at B2.
        let Some(wb) = sample_file("ms/layout.xls") else { return };
        let f = &wb.sheets[0].furniture;
        assert_eq!(f.merged, vec![(0, 0, 0, 2)]);
        // Excel stores width * 256 + 164 with its Calibri default font.
        assert_eq!(f.columns, vec![(0, 5284), (1, 1444), (2, 7844)]);
        assert_eq!(f.rows, vec![(0, 800), (2, 450)]);
        assert_eq!(f.frozen, Some((1, 1)));
    }

    #[test]
    fn reads_the_palette_in_red_green_blue_order() {
        // `samples/ms/palette-custom.xls` was written by Excel 2016 after setting
        // `Workbook.Colors(8) = 0x030201` (BGR: R=1 G=2 B=3) and `Colors(9) =
        // 0x060504`. Excel's `Colors` is 1-based over the 56 entries, so they land
        // on `icv` 15 and 16. Index 10 has to be the built-in red: its bytes are
        // `ff 00 00 00`, which only reads as red if the entry is stored R, G, B.
        let Some(wb) = sample_file("ms/palette-custom.xls") else { return };
        assert_eq!(wb.palette.get(&10), Some(&(0xFF, 0x00, 0x00)), "index 10");
        assert_eq!(wb.palette.get(&15), Some(&(0x01, 0x02, 0x03)), "Colors(8)");
        assert_eq!(wb.palette.get(&16), Some(&(0x04, 0x05, 0x06)), "Colors(9)");
    }

    fn sample() -> Option<Workbook> {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/hello.xls");
        if !std::path::Path::new(p).exists() {
            return None;
        }
        Some(open(p).expect("parse hello.xls"))
    }

    #[test]
    fn reads_hello_xls() {
        let Some(wb) = sample() else { return };
        assert_eq!(wb.sheets.len(), 2);
        // BOUNDSHEET order is tab order; this file lists Sheet2 first.
        let data = wb.sheet("Data").expect("Data sheet");
        let a1 = data.cell(0, 0).unwrap();
        assert_eq!(a1.value, CellValue::Text("HELLO-XLS-001".into()));
        let a3 = data.cell(2, 0).unwrap();
        assert_eq!(a3.value, CellValue::Number(1234.5));
        let b3 = data.cell(2, 1).unwrap();
        match &b3.value {
            CellValue::Formula { cached, .. } => assert_eq!(*cached, CachedValue::Number(3.0)),
            other => panic!("expected formula, got {other:?}"),
        }
        assert!(wb.sst.iter().any(|s| s == "中文单元格"));
    }
}

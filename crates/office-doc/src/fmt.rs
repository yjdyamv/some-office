//! Character and paragraph formatting: the FKP pages and their property
//! modifiers (`sprm`s).
//!
//! Word does not store formatting next to the text. It stores *runs* of
//! characters in 512-byte "formatted disk pages" (FKP), each entry a list of
//! `sprm` opcodes to apply to the character properties accumulated so far.
//! A run with no `sprm`s inherits everything from the previous run, so a
//! reader has to walk the page in order and keep merging.
//!
//! Everything here is best effort: unknown `sprm`s are skipped by their
//! declared operand length (which is encoded in the opcode itself), so an
//! unknown property never desynchronises the walk.

/// Character properties (`CHPX`). Every field is `Option` because a `sprm`
/// only says "set this", never "this is the whole truth".
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct CharProps {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    /// `sprmCKul`: 0 none, 1 single, 2 word, 3 double, 4 dotted, 5 hidden,
    /// 6 thick, 7 dash, 8 dot-dash, 9 dot-dot-dash, 10 wave.
    pub underline: Option<u8>,
    pub strike: Option<bool>,
    pub double_strike: Option<bool>,
    pub size_half_points: Option<u16>,
    /// `sprmCCv`: a 0x00BBGGRR colour value.
    pub color: Option<u32>,
    /// `sprmCIco`: an index into Word's fixed 16-colour palette.
    pub color_index: Option<u8>,
    pub font_id: Option<u16>,
    /// `sprmCIss`: 0 normal, 1 superscript, 2 subscript.
    pub iss: Option<u8>,
    /// `sprmCDxaSpace`: extra space between characters, twips (negative
    /// tightens).
    pub spacing: Option<i16>,
    /// `sprmCHpsScale`: horizontal scale in percent (100 is normal).
    pub scale: Option<u16>,
    /// `sprmCHpsPos`: baseline offset in half-points (positive raises).
    pub position: Option<i16>,
    /// `sprmCHpsKern`: kerning threshold in half-points.
    pub kerning: Option<u16>,
    pub caps: Option<bool>,
    pub small_caps: Option<bool>,
    pub highlight: Option<u8>,
    /// `sprmCShd`: the fill behind the characters, the same shape a
    /// paragraph's `sprmPShd` carries.
    pub shading: Option<Shading>,
    pub style_id: Option<u16>,
    /// `sprmCPicLocation`: offset of the picture inside the `Data` stream.
    pub pic_location: Option<u32>,
    /// `sprmCFSpec`: the character is special (a picture mark, a footnote
    /// reference, ...) and is not laid out as text.
    pub spec: Option<bool>,
}

impl CharProps {
    /// Overlay `other` on top of `self`: a `sprm` set later in the same run
    /// wins, and a property the run never touches stays `None`.
    pub fn merge(&mut self, other: &CharProps) {
        macro_rules! take {
            ($($f:ident),*) => { $( if other.$f.is_some() { self.$f = other.$f; } )* };
        }
        take!(
            bold,
            italic,
            underline,
            strike,
            double_strike,
            size_half_points,
            color,
            color_index,
            font_id,
            iss,
            caps,
            small_caps,
            highlight,
            shading,
            style_id,
            spacing,
            scale,
            position,
            kerning
        );
    }
}

/// Which side of a tab stop the text lands on (`jc` in a `TBD`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TabAlignment {
    Left,
    Centre,
    Right,
    Decimal,
    Bar,
    List,
}

impl TabAlignment {
    pub fn code(self) -> u8 {
        match self {
            TabAlignment::Left => 0,
            TabAlignment::Centre => 1,
            TabAlignment::Right => 2,
            TabAlignment::Decimal => 3,
            TabAlignment::Bar => 4,
            TabAlignment::List => 5,
        }
    }

    pub fn from_code(code: u8) -> Self {
        match code & 0x7 {
            1 => TabAlignment::Centre,
            2 => TabAlignment::Right,
            3 => TabAlignment::Decimal,
            4 => TabAlignment::Bar,
            5 => TabAlignment::List,
            // 0 is left, and 6/7 are undefined: Word draws those as left.
            _ => TabAlignment::Left,
        }
    }
}

/// What fills the gap before a tab stop (`tlc` in a `TBD`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TabLeader {
    Space,
    Dots,
    Dashes,
    Lines,
    Heavy,
    MiddleDot,
}

impl TabLeader {
    pub fn code(self) -> u8 {
        match self {
            TabLeader::Space => 0,
            TabLeader::Dots => 1,
            TabLeader::Dashes => 2,
            TabLeader::Lines => 3,
            TabLeader::Heavy => 4,
            TabLeader::MiddleDot => 5,
        }
    }

    pub fn from_code(code: u8) -> Self {
        match code & 0x7 {
            1 => TabLeader::Dots,
            2 => TabLeader::Dashes,
            3 => TabLeader::Lines,
            4 => TabLeader::Heavy,
            5 => TabLeader::MiddleDot,
            _ => TabLeader::Space,
        }
    }
}

/// A custom tab stop: where it sits and how the text around it behaves.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct TabStop {
    /// Position from the left margin, twips.
    pub position: i16,
    pub alignment: TabAlignment,
    pub leader: TabLeader,
}

impl TabStop {
    pub fn new(position: i16, alignment: TabAlignment) -> Self {
        TabStop { position, alignment, leader: TabLeader::Space }
    }

    pub fn leader(mut self, leader: TabLeader) -> Self {
        self.leader = leader;
        self
    }

    /// The byte a `TBD` carries: `jc` in the low three bits, `tlc` above them.
    pub fn tbd(self) -> u8 {
        (self.leader.code() << 3) | self.alignment.code()
    }
}

/// `sprmPDyaLine`: how far apart the lines of a paragraph sit.
///
/// Word packs a value and a rule into one `LSPD` (MS-DOC 2.9.126): a negative
/// `dyaLine` means "exactly this many twips", a non-negative one is either a
/// multiple of 240 twips' worth of lines (`fMultLinespace` 1) or "at least
/// this many twips" (`fMultLinespace` 0).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum LineSpacing {
    /// `dyaLine`/240 line heights: 240 single, 360 one and a half, 480 double.
    Multiple(u16),
    /// At least this many twips.
    AtLeast(u16),
    /// Exactly this many twips, stored as a negative `dyaLine`.
    Exactly(u16),
}

impl LineSpacing {
    /// Single spacing (`240`/240).
    pub fn single() -> Self {
        LineSpacing::Multiple(240)
    }

    /// One and a half lines (`360`/240).
    pub fn one_and_a_half() -> Self {
        LineSpacing::Multiple(360)
    }

    /// Double spacing (`480`/240).
    pub fn double() -> Self {
        LineSpacing::Multiple(480)
    }

    /// The two little-endian halves of the `LSPD`: `(dyaLine, fMultLinespace)`.
    pub fn lspd(self) -> (u16, u16) {
        match self {
            LineSpacing::Multiple(value) => (value, 1),
            LineSpacing::AtLeast(twips) => (twips, 0),
            // The exact rule lives in the negative half of `dyaLine`.
            LineSpacing::Exactly(twips) => (0u16.wrapping_sub(twips), 0),
        }
    }

    /// Read an `LSPD` back into the rule Word meant.
    pub fn from_lspd(dya_line: u16, multiple: u16) -> Self {
        if (0x8440..=0xFFFF).contains(&dya_line) {
            LineSpacing::Exactly(0u16.wrapping_sub(dya_line))
        } else if multiple == 1 {
            LineSpacing::Multiple(dya_line)
        } else {
            LineSpacing::AtLeast(dya_line)
        }
    }
}

/// Paragraph properties (`PAPX`).
/// `Shd`: a paragraph's or cell's fill. `ipat` picks the pattern (0 is a solid
/// fill, so `background` is what shows) and the two colours are `0x00BBGGRR`,
/// the byte order every Office 97 colour has.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Shading {
    /// `ipat`: 0 solid, otherwise a 5%..90% pattern from the `Shd` table.
    pub pattern: u16,
    /// The colour the pattern is drawn in; `None` is "automatic".
    pub foreground: Option<(u8, u8, u8)>,
    pub background: Option<(u8, u8, u8)>,
}

impl Shading {
    /// A solid fill of one colour — the usual "paragraph shading" button.
    pub fn fill(rgb: (u8, u8, u8)) -> Self {
        Shading {
            pattern: 0,
            foreground: Some(rgb),
            background: Some(rgb),
        }
    }

    pub fn colour(self) -> Option<(u8, u8, u8)> {
        self.background.or(self.foreground)
    }
}

/// `Brc`: one side of a paragraph or table border.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Border {
    /// `brcType`: 0 none, 1 single, 3 double, 6 dotted, 7 dashed, 8 dot-dash.
    pub kind: u8,
    /// `dptLineWidth`, in eighths of a point (`8` is a 1 pt line).
    pub width: u8,
    /// `dptSpace`, the gap between the border and the text, in points.
    pub space: u8,
    pub colour: Option<(u8, u8, u8)>,
}

impl Border {
    /// A single line `eighths` eighths of a point thick.
    pub fn single(eighths: u8, rgb: (u8, u8, u8)) -> Self {
        Border {
            kind: 1,
            width: eighths,
            space: 1,
            colour: Some(rgb),
        }
    }

    pub fn double(eighths: u8, rgb: (u8, u8, u8)) -> Self {
        Border {
            kind: 3,
            width: eighths,
            space: 1,
            colour: Some(rgb),
        }
    }

    /// The gap between the line and what it surrounds, in points.
    pub fn spacing(mut self, points: u8) -> Self {
        self.space = points;
        self
    }
}

/// The six sides a paragraph can have (`sprmPBrc*`). `between` draws a line
/// between two paragraphs that share the same borders, `bar` a vertical bar in
/// the margin.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Borders {
    pub top: Option<Border>,
    pub left: Option<Border>,
    pub bottom: Option<Border>,
    pub right: Option<Border>,
    pub between: Option<Border>,
    pub bar: Option<Border>,
}

impl Borders {
    /// The same border on all four sides.
    pub fn boxed(border: Border) -> Self {
        Borders {
            top: Some(border),
            left: Some(border),
            bottom: Some(border),
            right: Some(border),
            between: None,
            bar: None,
        }
    }

    pub fn is_empty(self) -> bool {
        self.top.is_none()
            && self.left.is_none()
            && self.bottom.is_none()
            && self.right.is_none()
            && self.between.is_none()
            && self.bar.is_none()
    }
}

/// The six borders of a table, from `sprmTTableBorders` (`0xD613`).
///
/// Word keeps a table's borders on the row-end paragraph, not on the cells: the
/// `TAP` names all six edges once, and each cell may override them with its own
/// `Brc` table inside `TDefTable`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct TableBorders {
    pub top: Option<Border>,
    pub left: Option<Border>,
    pub bottom: Option<Border>,
    pub right: Option<Border>,
    pub inside_h: Option<Border>,
    pub inside_v: Option<Border>,
}

impl TableBorders {
    /// The same border on the outside only.
    pub fn boxed(border: Border) -> Self {
        TableBorders {
            top: Some(border),
            left: Some(border),
            bottom: Some(border),
            right: Some(border),
            inside_h: None,
            inside_v: None,
        }
    }

    /// The same border on every edge, inside ones included.
    pub fn all(border: Border) -> Self {
        TableBorders { inside_h: Some(border), inside_v: Some(border), ..TableBorders::boxed(border) }
    }

    pub fn is_empty(&self) -> bool {
        self.edges().iter().all(Option::is_none)
    }

    /// The six edges in the order the `TAP` stores them.
    pub fn edges(&self) -> [Option<Border>; 6] {
        [self.top, self.left, self.bottom, self.right, self.inside_h, self.inside_v]
    }
}

/// The Office 97 palette, as `ico` indices used by `Shd80` and `Brc80`.
const ICO_COLOURS: [(u8, u8, u8); 16] = [
    (0, 0, 0),
    (0, 0, 255),
    (0, 255, 255),
    (0, 255, 0),
    (255, 0, 255),
    (255, 0, 0),
    (255, 255, 0),
    (255, 255, 255),
    (0, 0, 128),
    (0, 128, 128),
    (0, 128, 0),
    (128, 0, 128),
    (128, 0, 0),
    (128, 128, 0),
    (128, 128, 128),
    (192, 192, 192),
];

/// `ico` 1..=16 to RGB: the eight bright colours, then the eight dark ones
/// (dark blue, teal, green, violet, dark red, dark yellow, gray 50%, gray 25%).
fn ico_colour(ico: u8) -> Option<(u8, u8, u8)> {
    match ico {
        1..=16 => Some(ICO_COLOURS[ico as usize - 1]),
        _ => None,
    }
}

/// The reverse map, for writing the Word 6/95 `Shd80` / `Brc80` twin records.
pub fn colour_ico(rgb: (u8, u8, u8)) -> u8 {
    ICO_COLOURS
        .iter()
        .position(|c| *c == rgb)
        .map(|i| i as u8 + 1)
        .unwrap_or(0)
}

/// Paragraph properties (`PAPX`).
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ParaProps {
    /// Index into the style sheet (`sprmPIstd` / the PAPX header).
    pub style_id: Option<u16>,
    /// `sprmPJc`: 0 left, 1 centre, 2 right, 3 both, 4 distribute.
    pub justify: Option<u8>,
    /// Twips.
    pub dxa_right: Option<i16>,
    pub dxa_left: Option<i16>,
    pub dxa_left_first: Option<i16>,
    pub dya_before: Option<u16>,
    pub dya_after: Option<u16>,
    /// `sprmPFInTable`: the paragraph sits inside a table cell.
    pub in_table: Option<bool>,
    /// `sprmPItap` (`0x6649`): which table the paragraph sits in. Word numbers
    /// the outermost table 1 and one more for every table inside it; `None`
    /// means the paragraph carries no depth of its own.
    pub itap: Option<u16>,
    /// `sprmPFTtp`: this paragraph mark ends a table **row**.
    pub ttp: Option<bool>,
    /// `sprmPFInnerTableCell` (`0x244B`): a cell of a table that sits inside
    /// another table's cell.
    pub inner_cell: Option<bool>,
    /// `sprmPFInnerTtp` (`0x244C`): a row end of such a nested table. Word
    /// writes this *instead of* `sprmPFTtp`, which is why the outer flag alone
    /// makes Word treat the inner rows as more rows of the outer table.
    pub inner_ttp: Option<bool>,
    /// `sprmTDefTable` (`0xD608`): the row's cell boundaries in twips, one
    /// more entry than there are cells.
    pub col_widths: Vec<i16>,
    /// `sprmTDyaRowHeight` (`0x9407`): the height the row asks for, in twips.
    /// Positive means "at least this tall", negative means "exactly this tall"
    /// (`-800` is Word's 40 points, "exactly"); zero and `None` mean "as tall
    /// as the text".
    pub row_height: Option<i16>,
    /// `sprmPIlvl`: list level.
    pub ilvl: Option<u8>,
    /// `sprmPIlfo`: list format override index.
    pub ilfo: Option<u16>,
    /// `sprmPOutLvl`: outline level.
    pub outline_level: Option<u8>,
    /// `sprmPDyaLine`: line spacing, a multiple of a line or a fixed height.
    pub line_spacing: Option<LineSpacing>,
    /// `sprmPChgTabs`: the custom tab stops, in ascending order. An empty
    /// list means "the default grid only".
    pub tabs: Vec<TabStop>,
    /// Keep all the lines of this paragraph on one page (`sprmPFKeep`,
    /// `0x2405`).
    pub keep_together: bool,
    /// Keep this paragraph on the same page as the one after it
    /// (`sprmPFKeepFollow`, `0x2406`).
    pub keep_with_next: bool,
    /// Start this paragraph on a new page (`sprmPFPageBreakBefore`).
    pub page_break_before: bool,
    /// `sprmPShd` (`0xC64D`) — the paragraph's fill.
    pub shading: Option<Shading>,
    /// A table's borders, on the row-end paragraph that carries the `TAP`.
    pub table_borders: Option<TableBorders>,
    /// Per-cell shading in column order, on the row-end paragraph.
    pub cell_shading: Vec<Shading>,
    /// Each cell's `TCGRF` word, from `TDefTable`: the merge flags live here.
    pub cell_merge: Vec<u16>,
    /// `sprmPBrcTop`/`Left`/`Bottom`/`Right` (`0xC64E`..`0xC651`).
    pub borders: Borders,
}

impl ParaProps {
    pub fn merge(&mut self, other: &ParaProps) {
        macro_rules! take {
            ($($f:ident),*) => { $( if other.$f.is_some() { self.$f = other.$f; } )* };
        }
        if !other.col_widths.is_empty() {
            self.col_widths = other.col_widths.clone();
        }
        take!(
            style_id,
            justify,
            dxa_right,
            dxa_left,
            dxa_left_first,
            dya_before,
            dya_after,
            in_table,
            itap,
            ttp,
            inner_cell,
            inner_ttp,
            row_height,
            ilvl,
            ilfo,
            outline_level,
            line_spacing,
            shading,
            table_borders
        );
        if !other.borders.is_empty() {
            self.borders = other.borders;
        }
        if !other.cell_merge.is_empty() {
            self.cell_merge.clone_from(&other.cell_merge);
        }
        if !other.tabs.is_empty() {
            self.tabs.clone_from(&other.tabs);
        }
        if other.keep_with_next {
            self.keep_with_next = true;
        }
        if other.keep_together {
            self.keep_together = true;
        }
        if other.page_break_before {
            self.page_break_before = true;
        }
    }
}

/// One character run: a CP range plus the properties in force over it.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct CharRun {
    /// Byte offsets into the WordDocument stream, as stored in the FKP.
    pub fc_start: u32,
    pub fc_end: u32,
    pub props: CharProps,
}

/// One paragraph run (a PAPX entry).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ParaRun {
    pub fc_start: u32,
    pub fc_end: u32,
    pub props: ParaProps,
}

/// A `Colour` operand: `0x00BBGGRR`, or `None` for automatic.
fn colour_at(data: &[u8], at: usize) -> Option<(u8, u8, u8)> {
    let word = u32_at(data, at)?;
    if word == 0 {
        return None;
    }
    Some((word as u8, (word >> 8) as u8, (word >> 16) as u8))
}

/// `Shd80`: `ipat` in bits 0..6, `icoFore` in 6..11, `icoBack` in 11..16.
fn shd80(word: u16) -> (u16, u8, u8) {
    (word & 0x3F, ((word >> 6) & 0x1F) as u8, ((word >> 11) & 0x1F) as u8)
}

/// `Brc`: `cv`(4) + `dptLineWidth`(1) + `brcType`(1) + `dptSpace`(1) + flags(1).
pub(crate) fn read_brc(data: &[u8]) -> Option<Border> {
    let kind = *data.get(5)?;
    if kind == 0 {
        return None;
    }
    Some(Border {
        kind,
        width: data[4],
        space: data[6] & 0x1F,
        colour: colour_at(data, 0),
    })
}

/// `Brc80`: `dptLineWidth`(1) + `brcType`(1) + `ico`(1) + `dptSpace`(1).
fn read_brc80(data: &[u8]) -> Option<Border> {
    let kind = *data.get(1)?;
    if kind == 0 {
        return None;
    }
    Some(Border {
        kind,
        width: data[0],
        space: data[3] & 0x1F,
        colour: ico_colour(data[2]),
    })
}

/// `Shd`: two `Colour`s and the pattern, the same shape `sprmPShd` carries.
fn read_shd(data: &[u8]) -> Shading {
    // Word writes `0xFF000000` for "automatic" in a table's `Shd`, where a
    // paragraph's `sprmPShd` writes zero: both mean no colour at all.
    let colour = |at: usize| match u32_at(data, at) {
        Some(0) | Some(0xFF00_0000) | None => None,
        Some(_) => colour_at(data, at),
    };
    Shading {
        foreground: colour(0),
        background: colour(4),
        pattern: u16_at(data, 8).unwrap_or(0),
    }
}

fn u16_at(b: &[u8], o: usize) -> Option<u16> {
    Some(u16::from_le_bytes([*b.get(o)?, *b.get(o + 1)?]))
}

fn u32_at(b: &[u8], o: usize) -> Option<u32> {
    Some(u32::from_le_bytes([
        *b.get(o)?,
        *b.get(o + 1)?,
        *b.get(o + 2)?,
        *b.get(o + 3)?,
    ]))
}

/// Operand size for a `sprm`, from the `spra` bits (13..=15).
///
/// | spra | operand                                  |
/// |------|------------------------------------------|
/// | 0,1  | 1 byte                                   |
/// | 2,4,5| 2 bytes                                  |
/// | 3    | 4 bytes                                  |
/// | 6    | 1 length byte, then that many bytes      |
/// | 7    | 3 bytes                                  |
/// Read a `PChgTabsPapxOperand` (without its leading `cb`): a list of tab
/// stops to drop, then a list to add. Only the additions matter to a reader —
/// dropping a stop just suppresses the default grid at that position.
fn read_tabs(data: &[u8]) -> Vec<TabStop> {
    let Some(&dropped) = data.first() else { return Vec::new() };
    let mut at = 1 + dropped as usize * 2;
    let Some(&added) = data.get(at) else { return Vec::new() };
    at += 1;
    let mut positions = Vec::with_capacity(added as usize);
    for _ in 0..added {
        let (Some(lo), Some(hi)) = (data.get(at), data.get(at + 1)) else { break };
        positions.push(u16::from_le_bytes([*lo, *hi]) as i16);
        at += 2;
    }
    // The `TBD` bytes follow the whole position array, one per stop.
    let mut tabs = Vec::with_capacity(positions.len());
    for (i, position) in positions.into_iter().enumerate() {
        let tbd = data.get(at + i).copied().unwrap_or(0);
        tabs.push(TabStop {
            position,
            alignment: TabAlignment::from_code(tbd),
            leader: TabLeader::from_code(tbd >> 3),
        });
    }
    tabs
}

fn operand_len(sprm: u16, data: &[u8], pos: usize) -> Option<usize> {
    match (sprm >> 13) & 0x7 {
        0 | 1 => Some(1),
        2 | 4 | 5 => Some(2),
        3 => Some(4),
        6 => Some(*data.get(pos)? as usize),
        7 => Some(3),
        _ => None,
    }
}

/// Walk a `grpprl` and hand every `(sprm, operand)` pair to `f`.
fn walk_sprms(grpprl: &[u8], mut f: impl FnMut(u16, &[u8])) {
    let mut i = 0usize;
    while i + 2 <= grpprl.len() {
        let sprm = u16::from_le_bytes([grpprl[i], grpprl[i + 1]]);
        i += 2;
        let n = match operand_len(sprm, grpprl, i) {
            Some(n) => n,
            None => break,
        };
        let start = if (sprm >> 13) & 0x7 == 6 { i + 1 } else { i };
        // Word sometimes declares a length longer than the bytes that follow
        // (the row-end `TDefTable` of samples/table.doc says 70 and ships 57).
        // Clamp instead of giving up: dropping the whole sprm loses the table.
        let end = (start + n).min(grpprl.len());
        if start >= grpprl.len() {
            break;
        }
        f(sprm, &grpprl[start..end]);
        i = end;
    }
}

fn bit(v: &[u8]) -> Option<bool> {
    // `ToggleOperand` (MS-DOC 2.6.1): 0 = off, 1 = on, 0x80 = leave unchanged,
    // 0x81 = toggle. A CHPX/PAPX entry carries the whole state of its run, so
    // "toggle" against the default (off) means on — Microsoft Word writes 0x81
    // for *every* bold run, and reading it as "off" loses all of them.
    match v.first() {
        None => None,
        Some(0x80) => None,
        Some(0) => Some(false),
        Some(_) => Some(true),
    }
}

/// Parse a `TDefTable` operand: `itcMac` (one byte), `itcMac + 1` cell
/// boundaries (`dxaCenter`, twips from the left margin), then `itcMac` 20-byte
/// `TC` structures.
///
/// Word writes one undocumented byte before `itcMac`, and it may declare more
/// bytes than it ships (the row-end `TDefTable` of `samples/table.doc` claims
/// 70 and provides 57), so the cell count is found by trying both offsets and
/// requiring the boundaries to be increasing:
/// `samples/table.doc` → `itcMac = 3`, `[-108, 2732, 5573, 8414]`.
/// The cell centres and each cell's `TCGRF` word, in one pass.
fn tdef_cells(v: &[u8]) -> (Vec<i16>, Vec<u16>) {
    for lead in 0..2usize {
        let Some(&itc) = v.get(lead) else { continue };
        let itc = itc as usize;
        if !(1..=63).contains(&itc) {
            continue;
        }
        let base = lead + 1;
        if base + (itc + 1) * 2 > v.len() {
            continue;
        }
        let bounds: Vec<i16> = (0..=itc)
            .map(|k| i16::from_le_bytes([v[base + k * 2], v[base + k * 2 + 1]]))
            .collect();
        if bounds.windows(2).all(|w| w[0] <= w[1]) {
            let cells = base + (itc + 1) * 2;
            let rgf = (0..itc)
                .map(|k| u16_at(v, cells + k * 20).unwrap_or(0))
                .collect();
            return (bounds, rgf);
        }
    }
    (Vec::new(), Vec::new())
}

/// Apply character `sprm`s to `props`.
pub fn apply_char_sprms(props: &mut CharProps, grpprl: &[u8]) {
    walk_sprms(grpprl, |sprm, v| {
        // Clamped like the paragraph side: Word truncates an operand to the
        // bytes it needs, and a short slice must not panic.
        let n2 = |v: &[u8]| {
            u16::from_le_bytes([v.first().copied().unwrap_or(0), v.get(1).copied().unwrap_or(0)])
        };
        let s2 = |v: &[u8]| {
            i16::from_le_bytes([v.first().copied().unwrap_or(0), v.get(1).copied().unwrap_or(0)])
        };
        let n4 = |v: &[u8]| {
            u32::from_le_bytes([
                v.first().copied().unwrap_or(0),
                v.get(1).copied().unwrap_or(0),
                v.get(2).copied().unwrap_or(0),
                v.get(3).copied().unwrap_or(0),
            ])
        };
        match sprm {
            0x0835 => props.bold = bit(v),
            0x0836 => props.italic = bit(v),
            0x0837 => props.strike = bit(v),
            0x083B => props.caps = bit(v),
            0x083A => props.small_caps = bit(v),
            0x2A3E => props.underline = v.first().copied(),
            0x2A42 => props.color_index = v.first().copied(),
            0x6870 => props.color = u32_at(v, 0),
            0x4A43 => props.size_half_points = Some(n2(v)),
            0x4A4F => props.font_id = Some(n2(v)),
            0x2A48 => props.iss = v.first().copied(),
            0x0855 => props.spec = v.first().map(|b| *b != 0),
            0x2A0C => props.highlight = v.first().copied(),
            0xCA71 => props.shading = Some(read_shd(v)),
            0x4866 => {
                // The Word 6/95 twin names the fill as a palette index in
                // bits 5..10 (what Word writes for a character's fill).
                let word = n2(v);
                props.shading = Some(Shading {
                    pattern: word & 0x1F,
                    foreground: None,
                    background: ico_colour(((word >> 5) & 0x1F) as u8),
                });
            }
            0x6A03 => props.pic_location = Some(n4(v)),
            0x2A53 => props.double_strike = bit(v),
            0x4A30 => props.style_id = Some(n2(v)),
            0x8840 => props.spacing = Some(s2(v)),
            0x4852 => props.scale = Some(n2(v)),
            0x4845 => props.position = Some(s2(v)),
            0x484B => props.kerning = Some(n2(v)),
            _ => {}
        }
    });
}

/// Apply paragraph `sprm`s to `props`.
pub fn apply_para_sprms(props: &mut ParaProps, grpprl: &[u8]) {
    walk_sprms(grpprl, |sprm, v| {
        // The four page-flow switches. Word writes them only when they are not
        // the default, so a missing one means "off".
        match sprm {
            0x2405 => props.keep_together = v.first().is_some_and(|b| *b != 0),
            0x2406 => props.keep_with_next = v.first().is_some_and(|b| *b != 0),
            0x2407 => props.page_break_before = v.first().is_some_and(|b| *b != 0),
            _ => {}
        }
        // Word sometimes declares a two-byte operand but ships one byte
        // (the `sprmPIlfo` in every list paragraph of samples/ms/lists.doc is
        // `0b 46 01`). Treating the short slice as zero keeps the reader going
        // instead of panicking on an index that is not there.
        let n2 = |v: &[u8]| {
            u16::from_le_bytes([v.first().copied().unwrap_or(0), v.get(1).copied().unwrap_or(0)])
        };
        let s2 = |v: &[u8]| {
            i16::from_le_bytes([v.first().copied().unwrap_or(0), v.get(1).copied().unwrap_or(0)])
        };
        match sprm {
            0x2403 => props.justify = v.first().copied(),
            0x840E => props.dxa_right = Some(s2(v)),
            0x840F => props.dxa_left = Some(s2(v)),
            0x8411 => props.dxa_left_first = Some(s2(v)),
            0xA413 => props.dya_before = Some(n2(v)),
            0xA414 => props.dya_after = Some(n2(v)),
            0xC60D => props.tabs = read_tabs(v),
            0x2416 => props.in_table = bit(v),
            0x2417 => props.ttp = bit(v),
            0x244B => props.inner_cell = bit(v),
            0x244C => props.inner_ttp = bit(v),
            0x6649 => {
                if v.len() >= 4 {
                    props.itap = Some(u32::from_le_bytes([v[0], v[1], v[2], v[3]]) as u16);
                }
            }
            0xD608 => {
                let (centres, rgf) = tdef_cells(v);
                props.col_widths = centres;
                props.cell_merge = rgf;
            }
            0x9407 => {
                let h = n2(v) as i16;
                props.row_height = (h != 0).then_some(h);
            }
            0x260A => props.ilvl = v.first().copied(),
            0x460B => props.ilfo = Some(n2(v)),
            0x2640 => props.outline_level = v.first().copied(),
            0xC64D => {
                if v.len() >= 10 {
                    props.shading = Some(Shading {
                        foreground: colour_at(v, 0),
                        background: colour_at(v, 4),
                        pattern: u16_at(v, 8).unwrap_or(0),
                    });
                }
            }
            // `sprmTTableBorders`: six `Brc` (8 bytes each) on the row-end
            // paragraph, in the order top, left, bottom, right, inside
            // horizontal, inside vertical.
            0xD613 => {
                if v.len() >= 48 {
                    let edge = |i: usize| read_brc(&v[i * 8..]);
                    props.table_borders = Some(TableBorders {
                        top: edge(0),
                        left: edge(1),
                        bottom: edge(2),
                        right: edge(3),
                        inside_h: edge(4),
                        inside_v: edge(5),
                    });
                }
            }
            // `sprmTTableBorders80`: the Word 6/95 twin, four bytes per edge.
            0xD605 => {
                if props.table_borders.is_none() && v.len() >= 24 {
                    let edge = |i: usize| read_brc80(&v[i * 4..]);
                    props.table_borders = Some(TableBorders {
                        top: edge(0),
                        left: edge(1),
                        bottom: edge(2),
                        right: edge(3),
                        inside_h: edge(4),
                        inside_v: edge(5),
                    });
                }
            }
            // `sprmTDefTableShd`: one `Shd` per cell, in column order.
            0xD670 => {
                props.cell_shading = v.chunks_exact(10).map(read_shd).collect();
            }
            // The Word 6/95 twin, which every Office 97 file also carries. It
            // only names palette indices, so it is a fallback for a file that
            // has no modern record.
            0x442D => {
                if props.shading.is_none() {
                    let (pattern, fore, back) = shd80(n2(v));
                    props.shading = Some(Shading {
                        pattern,
                        foreground: ico_colour(fore),
                        background: ico_colour(back),
                    });
                }
            }
            0xC64E => props.borders.top = read_brc(v),
            0xC64F => props.borders.left = read_brc(v),
            0xC650 => props.borders.bottom = read_brc(v),
            0xC651 => props.borders.right = read_brc(v),
            0xC652 => props.borders.between = read_brc(v),
            0xC653 => props.borders.bar = read_brc(v),
            // The 80 twins start at 0x6424, one past what a naive "modern
            // minus 0x20" guess gives.
            0x6424 => props.borders.top = props.borders.top.or_else(|| read_brc80(v)),
            0x6425 => props.borders.left = props.borders.left.or_else(|| read_brc80(v)),
            0x6426 => props.borders.bottom = props.borders.bottom.or_else(|| read_brc80(v)),
            0x6427 => props.borders.right = props.borders.right.or_else(|| read_brc80(v)),
            0x6428 => props.borders.between = props.borders.between.or_else(|| read_brc80(v)),
            0x6429 => props.borders.bar = props.borders.bar.or_else(|| read_brc80(v)),
            0x6412 => {
                if v.len() >= 4 {
                    props.line_spacing = Some(LineSpacing::from_lspd(n2(v), n2(&v[2..])));
                }
            }
            0x4600 => props.style_id = Some(n2(v)),
            _ => {}
        }
    });
}

/// Parse a `PlcfBteChpx` / `PlcfBtePapx` (a PLC of FCs followed by page
/// numbers) into the WordDocument page numbers it points at.
pub fn bte_pages(plc: &[u8]) -> Vec<u32> {
    if plc.len() < 4 {
        return Vec::new();
    }
    let n = (plc.len() - 4) / 8;
    (0..n)
        .filter_map(|k| u32_at(plc, (n + 1) * 4 + k * 4))
        .collect()
}

/// Decode one 512-byte CHPX FKP page into character runs.
///
/// Layout: `crun+1` FCs, `crun` 1-byte offsets (×2 to get the byte position),
/// then `cb`-prefixed `grpprl`s. A run whose offset is 0 has no properties of
/// its own and inherits everything.
pub fn chpx_page(page: &[u8]) -> Vec<CharRun> {
    let mut out = Vec::new();
    if page.len() < 512 {
        return out;
    }
    let crun = page[511] as usize;
    if crun == 0 || (crun + 1) * 4 + crun > 511 {
        return out;
    }
    for i in 0..crun {
        let (Some(fc_start), Some(fc_end)) = (u32_at(page, i * 4), u32_at(page, (i + 1) * 4))
        else {
            break;
        };
        // Each CHPX entry is self-contained: Word's model is "style properties,
        // then this run's sprms". Runs do *not* accumulate, which is why a
        // non-bold paragraph following a bold one carries no "bold off" sprm.
        let mut props = CharProps::default();
        let off = page[(crun + 1) * 4 + i] as usize * 2;
        if off != 0 {
            if let Some(cb) = page.get(off) {
                let cb = *cb as usize;
                if let Some(grpprl) = page.get(off + 1..off + 1 + cb) {
                    apply_char_sprms(&mut props, grpprl);
                }
            }
        }
        out.push(CharRun {
            fc_start,
            fc_end,
            props,
        });
    }
    out
}

/// Decode one 512-byte PAPX FKP page into paragraph runs.
///
/// Same shape as CHPX, except each entry starts with `cb` (0 means "the real
/// length is the next byte ×2") and the payload begins with the `istd`.
pub fn papx_page(page: &[u8]) -> Vec<ParaRun> {
    let mut out = Vec::new();
    if page.len() < 512 {
        return out;
    }
    let crun = page[511] as usize;
    // Each run has a 13-byte `BX` (one `bOffset` byte plus a 12-byte `PHE`),
    // not a one-byte offset like a CHPX page.
    if crun == 0 || (crun + 1) * 4 + crun * 13 > 511 {
        return out;
    }
    for i in 0..crun {
        let (Some(fc_start), Some(fc_end)) = (u32_at(page, i * 4), u32_at(page, (i + 1) * 4))
        else {
            break;
        };
        // Reading `+ i` instead of `+ i * 13` here silently gives every run
        // the *first* run's properties — invisible in a one-paragraph test.
        let bo = page[(crun + 1) * 4 + i * 13];
        // A zero `bOffset` means "no PAPX for this run": the run keeps the
        // previous run's properties. Word relies on this to compress runs of
        // identically formatted paragraphs, so treating it as "default
        // properties" would silently drop the style of every paragraph after
        // the first. A run that *has* a PAPX starts from scratch — the entries
        // do not accumulate, exactly like CHPX.
        let mut props = if bo == 0 {
            out.last()
                .map(|r: &ParaRun| r.props.clone())
                .unwrap_or_default()
        } else {
            ParaProps::default()
        };
        let off = bo as usize * 2;
        if off != 0 {
            if let Some(cb) = page.get(off).copied() {
                let (payload_at, cb) = if cb == 0 {
                    (off + 2, page.get(off + 1).copied().unwrap_or(0) as usize * 2)
                } else {
                    // `cb` counts 2-byte words, not bytes: reading it as bytes
                    // truncates every `grpprl` longer than a few `sprm`s, which
                    // silently drops the tail (a paragraph's tab stops, say)
                    // while the leading properties still apply.
                    (off + 1, cb as usize * 2)
                };
                if let Some(body) = page.get(payload_at..payload_at + cb) {
                    if let Some(istd) = u16_at(body, 0) {
                        props.style_id = Some(istd);
                    }
                    apply_para_sprms(&mut props, body.get(2..).unwrap_or(&[]));
                }
            }
        }
        out.push(ParaRun {
            fc_start,
            fc_end,
            props,
        });
    }
    out
}

/// One entry of the style sheet: a name plus the properties the style itself
/// carries (`STD.grupe`, the `UPX` blocks).
///
/// The `UPX` array holds one block for the paragraph properties and, for
/// paragraph styles, a second for the character properties. Rather than trust
/// that order, every block is fed to both walkers — each only reacts to the
/// `sprm` ids it knows, so a misclassification cannot corrupt the result.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct StyleDef {
    /// The style's name; `None` when the file did not write a definition.
    pub name: Option<String>,
    /// Paragraph properties carried by the style (`sprmP*`).
    pub para: ParaProps,
    /// Character properties carried by the style (`sprmC*`).
    pub char: CharProps,
}

/// Does `grpprl` parse as a complete run of `sprm` + operand pairs?
fn sprms_cover(grpprl: &[u8]) -> bool {
    if grpprl.is_empty() {
        return false;
    }
    let mut i = 0usize;
    while i + 2 <= grpprl.len() {
        let sprm = u16::from_le_bytes([grpprl[i], grpprl[i + 1]]);
        i += 2;
        let Some(n) = operand_len(sprm, grpprl, i) else {
            return false;
        };
        let start = if (sprm >> 13) & 0x7 == 6 { i + 1 } else { i };
        let end = start + n;
        if end > grpprl.len() {
            return false;
        }
        i = end;
    }
    i == grpprl.len()
}

/// Read the `grupe` array of a `STD`: a sequence of `cbUPX u16` + that many
/// bytes of `grpprl`, running to the end of the record.
///
/// Word writes a `cupx` count in front of the array, and its `grpprl`s parse
/// exactly. WPS omits the count, pads the first length by two bytes, and leaves
/// one stray byte before the next block — so the scan also accepts a block whose
/// first two bytes are not part of the `sprm` run, and resynchronises by single
/// bytes when a length field is impossible. A block is only accepted when its
/// `sprm`s cover it exactly, which is what keeps the tolerance from inventing
/// properties.
pub fn style_upx(body: &[u8]) -> Vec<&[u8]> {
    let mut out = Vec::new();
    let mut pos = 0usize;
    let mut skipped = 0usize;
    while pos + 2 <= body.len() {
        let cb = u16::from_le_bytes([body[pos], body[pos + 1]]) as usize;
        if cb == 0 {
            pos += 2;
            continue;
        }
        if pos + 2 + cb <= body.len() {
            let whole = &body[pos + 2..pos + 2 + cb];
            if sprms_cover(whole) {
                out.push(whole);
                pos += 2 + cb;
                continue;
            }
            // WPS counts two padding bytes in `cbUPX`.
            if cb > 2 {
                let trimmed = &body[pos + 4..pos + 2 + cb];
                if sprms_cover(trimmed) {
                    out.push(trimmed);
                    pos += 2 + cb;
                    continue;
                }
            }
        }
        // Impossible length: slide one byte and try again, but only for a
        // handful of bytes — a long run of garbage means this is not `grupe`.
        if skipped >= 8 {
            break;
        }
        skipped += 1;
        pos += 1;
    }
    out
}

/// One cell of a table: the paragraphs between two cell marks.
///
/// Word keeps a table as ordinary paragraphs that carry `sprmPFInTable`; the
/// paragraph mark itself is the cell mark (`U+0007`), so a cell whose text runs
/// over several paragraphs ends at the paragraph whose text carries that mark.
#[derive(Debug, Clone, PartialEq)]
pub struct TableCell {
    pub paragraphs: Vec<Paragraph>,
    /// Tables that sit inside this cell, in the order they appear. Word has no
    /// container for them: a nested table is just cell paragraphs with a
    /// deeper `sprmPItap` (`ParaProps::itap`), which is what makes it nested.
    pub tables: Vec<Table>,
}

impl TableCell {
    /// The cell's text: its paragraphs joined with `\n`, without the
    /// paragraph and cell marks.
    pub fn text(&self) -> String {
        let mut out = String::new();
        for (i, paragraph) in self.paragraphs.iter().enumerate() {
            if i > 0 {
                out.push('\n');
            }
            out.push_str(paragraph.text.trim_end_matches(['\r', '\u{7}']));
        }
        out
    }
}

/// One row of a table. The paragraph that carries `sprmPFTtp` closes the row
/// and holds the row's definition (`TDefTable`, its height, its merges), so it
/// is not a cell of its own.
#[derive(Debug, Clone, PartialEq)]
pub struct TableRow {
    /// `sprmTDyaRowHeight`: the height the row asks for, in twips. Positive
    /// means "at least", negative means "exactly" (`-800` is 40 points,
    /// "exactly"), `None` means "as tall as its text".
    pub height: Option<i16>,
    /// Each cell's `TCGRF` word, in column order, as the row-end paragraph
    /// carries it: the merge flags live here.
    pub cell_merge: Vec<u16>,
    pub cells: Vec<TableCell>,
}

/// A table in the main story.
#[derive(Debug, Clone, PartialEq)]
pub struct Table {
    /// Cell boundaries in twips (`sprmTDefTable`), one more entry than there
    /// are columns. Empty when Word wrote no `TDefTable` for the table.
    pub columns: Vec<i16>,
    pub rows: Vec<TableRow>,
}

impl Table {
    /// The cells as plain text, one vector per row.
    pub fn text_rows(&self) -> Vec<Vec<String>> {
        self.rows
            .iter()
            .map(|row| row.cells.iter().map(TableCell::text).collect())
            .collect()
    }

    /// The number of columns: `TDefTable` counts them even when a row merges
    /// cells across, so it wins over the widest row.
    pub fn column_count(&self) -> usize {
        if self.columns.len() > 1 {
            return self.columns.len() - 1;
        }
        self.rows.iter().map(|row| row.cells.len()).max().unwrap_or(0)
    }
}

/// A paragraph as the document author wrote it: its text plus the character
/// runs that cover it.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Paragraph {
    pub text: String,
    pub props: ParaProps,
    pub runs: Vec<CharSpan>,
    /// The paragraph style's name, resolved from the style sheet.
    pub style_name: Option<String>,
    /// The list the paragraph belongs to, resolved from `PlfLst`/`PlfLfo`
    /// through `sprmPIlfo`/`sprmPIlvl`. `None` for a paragraph outside a list.
    pub list: Option<ListFormat>,
}

/// What kind of marker a list level draws.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ListKind {
    /// `nfc` 0x17: a single character from the level's template (`•`, `▪`, …).
    Bullet,
    /// A numbered format (arabic, roman, letter …), with a template such as
    /// `1.` or `(a)`.
    Number,
    /// `nfc` 0xFF: the level draws no marker at all.
    None,
}

/// A paragraph's resolved list membership.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ListFormat {
    pub kind: ListKind,
    /// Zero-based level (0 = outermost).
    pub level: u8,
    /// The level's template with the placeholder code points replaced by `1`,
    /// so `"1."` for arabic numbering or the bullet character itself.
    pub text: String,
    /// `iStartAt`: the number the first item is given.
    pub start: i32,
}

/// The formatting of a slice of a [`Paragraph`]'s text (character offsets).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct CharSpan {
    pub start: usize,
    pub end: usize,
    pub props: CharProps,
}

impl CharSpan {
    /// The characters this span covers, taken from the paragraph's text.
    pub fn text<'a>(&self, paragraph: &'a str) -> &'a str {
        let byte = |want: usize| {
            paragraph
                .char_indices()
                .nth(want)
                .map(|(i, _)| i)
                .unwrap_or(paragraph.len())
        };
        &paragraph[byte(self.start)..byte(self.end)]
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sprm_operand_lengths_are_derived_from_the_opcode() {
        // spra 0 -> 1 byte, spra 2 -> 2 bytes, spra 3 -> 4 bytes, spra 6 -> length byte
        assert_eq!(operand_len(0x0835, &[], 0), Some(1)); // sprmCFBold
        assert_eq!(operand_len(0x4A43, &[], 0), Some(2)); // sprmCHps
        assert_eq!(operand_len(0x6870, &[], 0), Some(4)); // sprmCCv
        assert_eq!(operand_len(0xC615, &[3, 1, 2, 3], 0), Some(3)); // length-prefixed
    }

    #[test]
    fn char_sprms_set_bold_size_and_colour() {
        let mut p = CharProps::default();
        // sprmCFBold=1, sprmCHps=36, sprmCCv=0x000000FF
        apply_char_sprms(&mut p, &[0x35, 0x08, 1, 0x43, 0x4A, 0x24, 0x00, 0x70, 0x68, 0xFF, 0, 0, 0]);
        assert_eq!(p.bold, Some(true));
        assert_eq!(p.size_half_points, Some(36));
        assert_eq!(p.color, Some(0xFF));
    }

    #[test]
    fn unknown_sprms_do_not_desync_the_walk() {
        let mut p = CharProps::default();
        // an invented 4-byte sprm, then sprmCFItalic
        apply_char_sprms(&mut p, &[0x00, 0x60, 1, 2, 3, 4, 0x36, 0x08, 1]);
        assert_eq!(p.italic, Some(true));
    }

    #[test]
    fn paragraph_sprms_read_justification_and_indent() {
        let mut p = ParaProps::default();
        // sprmPJc=1 (centre), sprmPDxaLeft=720, sprmPDxaLeft1=360
        apply_para_sprms(&mut p, &[0x03, 0x24, 1, 0x0F, 0x84, 0xD0, 0x02, 0x11, 0x84, 0x68, 0x01]);
        assert_eq!(p.justify, Some(1));
        assert_eq!(p.dxa_left, Some(720));
        assert_eq!(p.dxa_left_first, Some(360));
    }
}

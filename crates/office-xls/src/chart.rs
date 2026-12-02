//! Chart sheet substream: a `BOF` record with `dt = 0x0020`.
//!
//! A chart carries almost no typed "type" field. MS-XLS 2.2.3.4 (Chart Group)
//! says the *chart group type* is implied by **which record is present**, so the
//! reader's job is "哪条记录出现了" rather than "读哪个枚举字段".
//!
//! | record | id | meaning |
//! |---|---|---|
//! | `Line` | `0x1018` | line chart |
//! | `Pie` | `0x1019` | pie chart (`pcDonut != 0` ⇒ doughnut) |
//! | `Bar` | `0x1017` | bar/column (`fTranspose != 0` ⇒ horizontal bar) |
//! | `Scatter` | `0x101B` / `0x103A` | XY scatter (2016 writes the first, older writers the second) |
//! | `Radar` | `0x103E` | radar |
//! | `Area` | `0x101A` | area chart |
//! | `SeriesText` | `0x100D` | one text: chart title / axis title / series name |
//! | title frame | `0x104F` | precedes the chart title's `SeriesText` |
//! | `Legend` | `0x1015` | present ⇒ the chart shows a legend |
//! | `DataLabels` | `0x100C` | present ⇒ the series show data labels |
//! | text descriptor | `0x1051` | precedes every `SeriesText` |

use crate::{Record, REC_EOF};
use office_enc::{decode_cp1252, decode_utf16le};

pub const REC_UNITS: u16 = 0x1001;
pub const REC_CHART: u16 = 0x1002;
pub const REC_SERIES: u16 = 0x1003;
pub const REC_SERIES_TEXT: u16 = 0x100D;
/// Shown only when the chart has a legend (measured: chart with `HasLegend =
/// $true` carries it, the same chart with `$false` does not).
pub const REC_LEGEND: u16 = 0x1015;
/// Shown only when the series carry data labels.
pub const REC_DATA_LABELS: u16 = 0x100C;
pub const REC_BAR: u16 = 0x1017;
pub const REC_LINE: u16 = 0x1018;
pub const REC_PIE: u16 = 0x1019;
pub const REC_AREA: u16 = 0x101A;
pub const REC_BEGIN: u16 = 0x1033;
pub const REC_END: u16 = 0x1034;
/// `ScatterChart`, as Excel 2016 writes it: an `xlXYScatter` chart carries this
/// record and no `0x1018`.
pub const REC_SCATTER: u16 = 0x101B;
/// The scatter marker older Excel versions write instead (`samples/ms/charts.xls`
/// has it, and no `0x101B`); a chart with either record is a scatter chart.
pub const REC_SCATTER_OLD: u16 = 0x103A;
/// `RadarChart`, measured: an `xlRadar` chart carries this and no `0x1018`.
pub const REC_RADAR: u16 = 0x103E;
/// The chart area's frame: `u16` flags then `x1, y1, dx, dy` (chart units).
pub const REC_CHART_AREA_FRAME: u16 = 0x1041;
/// The plot area's frame, same layout as [`REC_CHART_AREA_FRAME`].
pub const REC_PLOT_AREA_FRAME: u16 = 0x1025;
/// An `FrtHeaderOld` whose payload carries `x` and an ordinal that names the
/// preset legend position — but only for the copies whose ordinal is not zero
/// (see [`LegendPos`]; the four *bottom* families store 0, which the file also
/// uses for records that mean nothing here).
pub const REC_LEGEND_ORDINAL: u16 = 0x089D;
pub const REC_TITLE_FRAME: u16 = 0x104F;
/// `DataFormat`: the header of a literal-data block (`docs/xls.md` §33.14).
pub const REC_DATA_FORMAT: u16 = 0x0200;
/// `CachedValue`: one literal number, `f64` in the last eight bytes.
pub const REC_CACHED_VALUE: u16 = 0x0203;
/// `CachedLabel`: one literal category label, a Unicode string.
pub const REC_CACHED_LABEL: u16 = 0x0204;
/// `DataSourceType`: which of the three literal blocks follows (`1` values,
/// `2` labels, `3` end).
pub const REC_DATA_SOURCE_TYPE: u16 = 0x1065;
/// The value axis' fixed numbers (`ValueAxis`).
pub const REC_VALUE_AXIS: u16 = 0x101F;
pub const REC_TEXT_DESC: u16 = 0x1051;
/// A `0x1051`-style link from a chart to the cell range it plots.
pub const REC_CHART_LINK: u16 = REC_TEXT_DESC;
/// `BOF.dt` of a chart substream.
pub const BOF_DT_CHART: u16 = 0x0020;

/// Chart group type, implied by the records present in the substream.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ChartKind {
    Area,
    Bar,
    Column,
    Line,
    Pie,
    Doughnut,
    Scatter,
    Radar,
    Other,
}

impl ChartKind {
    pub fn name(self) -> &'static str {
        match self {
            ChartKind::Area => "area",
            ChartKind::Bar => "bar",
            ChartKind::Column => "column",
            ChartKind::Line => "line",
            ChartKind::Pie => "pie",
            ChartKind::Doughnut => "doughnut",
            ChartKind::Scatter => "scatter",
            ChartKind::Radar => "radar",
            ChartKind::Other => "other",
        }
    }
}

/// One chart, parsed from its substream.
#[derive(Debug, Clone, Default)]
pub struct Chart {
    pub kind: Option<ChartKind>,
    /// The chart title.
    pub title: Option<String>,
    /// Axis titles, in the order they appear (category axis first).
    pub axis_titles: Vec<String>,
    /// Series names.
    pub series: Vec<String>,
    /// The cells the series values are read from (`0x1051` with id 1).
    pub values: Option<CellRange>,
    /// The cells the category labels are read from (`0x1051` with id 2).
    pub categories: Option<CellRange>,
    /// Literal numbers the first series plots instead of a cell range.
    ///
    /// Excel writes these into a `DataFormat` (`0x0200`) group at the end of
    /// the substream, switched by `DataSourceType` (`0x1065`) and carried by
    /// `CachedValue` (`0x0203`) records. A chart with a cell link has neither,
    /// so this stays empty (see `docs/xls.md` §33.14).
    ///
    /// Only the first series; [`Chart::inline_series`] has them all.
    pub inline_values: Vec<f64>,
    /// Literal category labels; the `CachedLabel` (`0x0204`) twin of
    /// [`Chart::inline_values`].
    pub inline_categories: Vec<String>,
    /// Every series' literal numbers, in series order.
    ///
    /// Each `CachedValue` carries the point's index *and* its series, which is
    /// how Excel keeps several literal series apart in one group; the entries
    /// are grouped here by that series word, and a series with no cached
    /// numbers gets an empty entry so the index still matches
    /// [`Chart::series`] (`docs/xls.md` §33.14).
    pub inline_series: Vec<Vec<f64>>,
    /// Whether the chart draws a legend (a `Legend` record, `0x1015`).
    pub legend: bool,
    /// Where the legend sits; `None` when the chart has no legend.
    ///
    /// Excel stores no position field: the preset position is implied by the
    /// geometry of the frames ([`LegendPos::classify`]), so this is derived.
    pub legend_pos: Option<LegendPos>,
    /// The number format the data labels show (`0x1051` with the "has format"
    /// flag and a custom `ifmt`). Excel records nothing for a *built-in*
    /// format (`0.00` is ifmt 2), so this stays `None` for those.
    pub label_format: Option<String>,
    /// Whether the series carry data labels (a `DataLabels` record, `0x100C`).
    pub data_labels: bool,
    /// The value axis' scale; `None` on charts without a value axis (pie,
    /// doughnut).
    pub value_axis: Option<AxisScale>,
    /// Offset of this chart's `BOF` record in the workbook stream.
    pub offset: u32,
}

/// The five preset legend positions Excel offers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LegendPos {
    Bottom,
    Corner,
    Top,
    Right,
    Left,
}

impl LegendPos {
    pub fn name(self) -> &'static str {
        match self {
            LegendPos::Bottom => "bottom",
            LegendPos::Corner => "corner",
            LegendPos::Top => "top",
            LegendPos::Right => "right",
            LegendPos::Left => "left",
        }
    }

    /// The ordinal Excel 2016 writes into a `0x089D` payload for this position
    /// (`Bottom` stores zero, which is not distinguishable from unrelated
    /// records — hence the reader does not rely on it).
    fn ordinal(self) -> u32 {
        match self {
            LegendPos::Bottom => 0,
            LegendPos::Corner => 2,
            LegendPos::Top => 4,
            LegendPos::Right => 6,
            LegendPos::Left => 8,
        }
    }

    /// The ordinal a `0x089D` payload carries for this position, read back.
    fn from_ordinal(ordinal: u32) -> Option<Self> {
        [
            LegendPos::Corner,
            LegendPos::Top,
            LegendPos::Right,
            LegendPos::Left,
        ]
        .into_iter()
        .find(|p| p.ordinal() == ordinal && ordinal != 0)
    }

    /// Classify a legend by where its frame sits inside the chart area's frame.
    ///
    /// Both frames are `x, y, dx, dy` in chart units (`1/4000` of the chart
    /// area): the chart area's `dx/dy` are *offsets* from its own `x/y`, the
    /// legend's are the same kind of rectangle. Checked against every
    /// Excel-authored chart in `samples/` (16 of 16).
    pub fn classify(area: [i32; 4], legend: [i32; 4]) -> Self {
        let (ax1, ay1) = (area[0], area[1]);
        let (ax2, ay2) = (ax1 + area[2], ay1 + area[3]);
        let (lx, ly, ldx, ldy) = (legend[0], legend[1], legend[2], legend[3]);
        // A box over the area is `Top` when it straddles the middle and the
        // corner preset when it hugs the right half; a box below is `Bottom`.
        if ly + ldy <= ay1 {
            return if lx + ldx / 2 > ax1 + area[2] / 2 {
                LegendPos::Corner
            } else {
                LegendPos::Top
            };
        }
        if ly >= ay2 {
            return LegendPos::Bottom;
        }
        // `Left` is about where the box starts, not where it ends: a wide
        // legend over a wide plot still reaches into the area.
        if lx < ax1 {
            return LegendPos::Left;
        }
        if lx > ax2 {
            return LegendPos::Right;
        }
        // A legend the frames put *inside* the chart area: Excel only does that
        // for a top legend whose box overlaps the plot.
        if ly < ay1 {
            LegendPos::Top
        } else {
            LegendPos::Right
        }
    }

    /// Read a frame (`x, y, dx, dy`, little-endian `i32`) at `at`.
    fn frame(data: &[u8], at: usize) -> Option<[i32; 4]> {
        let d = data.get(at..at + 16)?;
        let mut out = [0i32; 4];
        for (i, slot) in out.iter_mut().enumerate() {
            let w = u32::from_le_bytes(d[i * 4..i * 4 + 4].try_into().ok()?);
            *slot = w as i32;
        }
        Some(out)
    }
}

/// A rectangular cell range a chart points at.
///
/// BIFF stores it as a `Ref8U`: four `u16`, all zero based —
/// `rwFirst, rwLast, colFirst, colLast`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellRange {
    pub first_row: u16,
    pub last_row: u16,
    pub first_col: u16,
    pub last_col: u16,
}

/// The numbers a value axis is pinned to, each `None` when it is automatic.
///
/// Stored as `ValueAxis` (`0x101F`): five `f64` — minimum, maximum, major
/// unit, minor unit, where the other axis crosses — then a two-byte flag word
/// whose bits 0..=4 mark the five as automatic. A completely automatic axis is
/// all zeros with the flag word `0x011f`; pinning minimum, maximum and major
/// unit gives `0x0118`.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct AxisScale {
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub major: Option<f64>,
    pub minor: Option<f64>,
}

impl AxisScale {
    /// Whether every field is left to Excel.
    pub fn is_auto(&self) -> bool {
        self.min.is_none() && self.max.is_none() && self.major.is_none() && self.minor.is_none()
    }

    fn parse(data: &[u8]) -> Option<Self> {
        if data.len() < 42 {
            return None;
        }
        let num = |at: usize| {
            let bytes: [u8; 8] = data[at..at + 8].try_into().ok()?;
            Some(f64::from_bits(u64::from_le_bytes(bytes)))
        };
        let flags = u16::from_le_bytes([data[40], data[41]]);
        let pick = |at: usize, bit: u16| {
            if flags & (1 << bit) == 0 {
                num(at)
            } else {
                None
            }
        };
        Some(Self {
            min: pick(0, 0),
            max: pick(8, 1),
            major: pick(16, 2),
            minor: pick(24, 3),
        })
    }

    /// `0..100/20` for a pinned axis, `auto` when nothing is pinned.
    pub fn describe(&self) -> String {
        if self.is_auto() {
            return "auto".to_string();
        }
        let n = |v: Option<f64>| match v {
            Some(v) => {
                if v.fract() == 0.0 {
                    format!("{v:.0}")
                } else {
                    format!("{v}")
                }
            }
            None => "auto".to_string(),
        };
        format!("{}..{}/{}", n(self.min), n(self.max), n(self.major))
    }
}

impl CellRange {
    /// Parse the eight trailing bytes of a chart link record.
    fn from_ref8u(data: &[u8]) -> Option<Self> {
        let d = data.get(data.len().checked_sub(8)?..)?;
        Some(Self {
            first_row: u16::from_le_bytes([d[0], d[1]]),
            last_row: u16::from_le_bytes([d[2], d[3]]),
            first_col: u16::from_le_bytes([d[4], d[5]]),
            last_col: u16::from_le_bytes([d[6], d[7]]),
        })
    }

    /// `B2:B7` for the range.
    pub fn a1(&self) -> String {
        let (c0, c1) = (
            crate::formula::col_name(self.first_col),
            crate::formula::col_name(self.last_col),
        );
        format!(
            "{c0}{}:{c1}{}",
            self.first_row + 1,
            self.last_row + 1
        )
    }
}

impl Chart {
    pub fn kind_name(&self) -> &'static str {
        self.kind.map(ChartKind::name).unwrap_or("other")
    }

    /// One-line summary, e.g. `line "CHART-TITLE-XLS" series=[Sales]`.
    pub fn summary(&self) -> String {
        let mut s = self.kind_name().to_string();
        if let Some(t) = &self.title {
            s.push_str(&format!(" {t:?}"));
        }
        if !self.series.is_empty() {
            s.push_str(&format!(" series={:?}", self.series));
        }
        if let Some(r) = &self.values {
            s.push_str(&format!(" data={}", r.a1()));
        }
        if let Some(r) = &self.categories {
            s.push_str(&format!(" cats={}", r.a1()));
        }
        if !self.inline_values.is_empty() {
            let joined: Vec<String> = self.inline_values.iter().map(|v| format!("{v}")).collect();
            s.push_str(&format!(" values=[{}]", joined.join(",")));
        }
        if !self.inline_categories.is_empty() {
            s.push_str(&format!(" cats={:?}", self.inline_categories));
        }
        if self.legend {
            match self.legend_pos {
                Some(pos) => s.push_str(&format!(" legend={}", pos.name())),
                None => s.push_str(" legend"),
            }
        }
        if self.data_labels {
            s.push_str(" labels");
        }
        if let Some(f) = &self.label_format {
            s.push_str(&format!(" labels={f}"));
        }
        if let Some(axis) = &self.value_axis {
            if !axis.is_auto() {
                s.push_str(&format!(" axis={}", axis.describe()));
            }
        }
        if !self.axis_titles.is_empty() {
            s.push_str(&format!(" axes={:?}", self.axis_titles));
        }
        s
    }
}

/// `CachedValue` payload: six bytes of framing, then the number as an `f64`.
fn cached_value(payload: &[u8]) -> Option<f64> {
    let d = payload.get(payload.len().checked_sub(8)?..)?;
    Some(f64::from_le_bytes(d.try_into().ok()?))
}

/// Which series a cached entry belongs to: the second word of both
/// `CachedValue` and `CachedLabel`. The first word is the point's index.
///
/// A single-series chart writes zero, so treating a missing word as series 0
/// keeps the older one-series files readable.
fn cached_series(payload: &[u8]) -> usize {
    payload.get(2..4).map_or(0, |d| u16::from_le_bytes([d[0], d[1]]) as usize)
}

/// `CachedLabel` payload: `index u16`, `series u16`, two untouched bytes,
/// `cch u16`, `grbit u8`, then the characters.
fn cached_label(payload: &[u8]) -> Option<String> {
    if payload.len() < 9 {
        return None;
    }
    let cch = u16::from_le_bytes([payload[6], payload[7]]) as usize;
    let high = payload[8] & 1 != 0;
    let body = payload.get(9..)?;
    if high {
        Some(decode_utf16le(body.get(..cch * 2)?))
    } else {
        Some(decode_cp1252(body.get(..cch)?))
    }
}

/// `SeriesText` payload: `u16 link`, `cch u8`, `grbit u8`, chars.
fn text(payload: &[u8]) -> Option<String> {
    if payload.len() < 4 {
        return None;
    }
    let cch = payload[2] as usize;
    let high = payload[3] & 1 != 0;
    let body = payload.get(4..)?;
    if high {
        if body.len() < cch * 2 {
            return None;
        }
        Some(decode_utf16le(&body[..cch * 2]))
    } else {
        if body.len() < cch {
            return None;
        }
        Some(decode_cp1252(&body[..cch]))
    }
}

/// Parse the chart whose `BOF` is `recs[start]`.
///
/// Two discriminators are measured rather than assumed:
///
/// * **nesting depth** (via `Begin`/`End`) separates the chart title from the
///   axis titles: the chart title's `SeriesText` sits at depth ≤ 2, axis titles
///   sit deeper (inside the axis sub-block). The title frame record `0x104F`
///   appears before *every* text object, including empty ones, so its presence
///   alone says nothing.
/// * a **text frame** (`0x104F`) separates series names from titles: the title
///   and the axis titles are drawn objects and come with a frame, a series name
///   does not. (An earlier rule compared the preceding `0x1051`'s length, which
///   works on some donors and fails on others — our own writer's output was read
///   back with the series name as the title.)
///
/// The kind is decided at the end by priority, because a scatter chart also
/// carries a `Bar` record (it inherits the bar-like grouping): `Scatter` >
/// `Line` > `Pie` > `Area` > `Bar`/`Column`.
pub fn parse(recs: &[Record<'_>], start: usize) -> Chart {
    parse_with_formats(recs, start, &std::collections::HashMap::new())
}

/// [`parse`], with the workbook's `FORMAT` table to resolve a label's `ifmt`.
pub fn parse_with_formats(
    recs: &[Record<'_>],
    start: usize,
    formats: &std::collections::HashMap<u16, String>,
) -> Chart {
    let mut chart = Chart {
        offset: recs.get(start).map(|r| r.offset as u32).unwrap_or(0),
        ..Chart::default()
    };
    let mut depth = 0usize;
    let mut framed = false;
    let mut bar_transpose = None;
    let mut area_frame: Option<[i32; 4]> = None;
    let mut legend_frame: Option<[i32; 4]> = None;
    let mut legend_ordinal: Option<LegendPos> = None;
    let (mut line, mut pie, mut donut, mut scatter, mut area) = (false, false, false, false, false);
    let mut radar = false;
    // Which literal-data block the `DataSourceType` record switched on: 1
    // values, 2 labels, 3 the end marker.
    let mut source = 0u16;
    for rec in &recs[start..] {
        match rec.kind {
            REC_EOF => break,
            REC_BEGIN => depth += 1,
            REC_END => depth = depth.saturating_sub(1),
            REC_TITLE_FRAME => framed = true,
            REC_LEGEND => {
                chart.legend = true;
                // The text object's `x, y, dx, dy` lead the payload; the flag
                // word follows the rectangle.
                legend_frame = LegendPos::frame(rec.data, 0);
            }
            REC_CHART_AREA_FRAME => area_frame = LegendPos::frame(rec.data, 2),
            REC_LEGEND_ORDINAL => {
                // `FrtHeader` (8 bytes) then `x: i32, ordinal: u32`.
                if let Some(d) = rec.data.get(12..20) {
                    let ordinal = u32::from_le_bytes([d[4], d[5], d[6], d[7]]);
                    legend_ordinal = LegendPos::from_ordinal(ordinal).or(legend_ordinal);
                }
            }
            REC_VALUE_AXIS => chart.value_axis = AxisScale::parse(rec.data),
            REC_DATA_LABELS => chart.data_labels = true,
            // A link to cells: id 1 is the series values, id 2 the categories,
            // id 0 the series-name descriptor (which carries no range).
            REC_CHART_LINK => {
                // The 8-byte form carries flags only — "categories are 1, 2, 3…" —
                // so a range needs the longer record that ends with a `Ref8U`.
                // One 8-byte form does carry data: byte 2 says "the labels
                // have a number format" and bytes 4..6 are its `ifmt`.
                if rec.data.len() <= 8 {
                    if rec.data.len() == 8 && rec.data[0] == 0 && rec.data[2] == 1 {
                        let ifmt = u16::from_le_bytes([rec.data[4], rec.data[5]]);
                        chart.label_format = formats
                            .get(&ifmt)
                            .cloned()
                            .or_else(|| crate::numfmt::builtin(ifmt).map(str::to_string));
                    }
                    continue;
                }
                if let Some(id @ (1 | 2)) = rec.data.first().copied() {
                    if let Some(r) = CellRange::from_ref8u(rec.data) {
                        if id == 1 {
                            chart.values = Some(r);
                        } else {
                            chart.categories = Some(r);
                        }
                    }
                }
            }
            REC_SERIES_TEXT => {
                let Some(s) = text(rec.data) else { continue };
                if !std::mem::take(&mut framed) {
                    chart.series.push(s);
                } else if depth <= 2 {
                    chart.title.get_or_insert(s);
                } else {
                    chart.axis_titles.push(s);
                }
            }
            REC_DATA_FORMAT => source = 0,
            REC_DATA_SOURCE_TYPE => {
                source = u16::from_le_bytes([rec.data.first().copied().unwrap_or(0), 0])
            }
            REC_CACHED_VALUE | REC_CACHED_LABEL => {
                // The record type says whether this box is a number or a
                // string; `SIIndex` says which series slot it belongs to.
                match source {
                    1 => {
                        if let Some(v) = cached_value(rec.data) {
                            let series = cached_series(rec.data);
                            if series == 0 {
                                chart.inline_values.push(v);
                            }
                            // Grow only: the cache is stored row by row, so a
                            // later point of series 0 must not drop the columns
                            // the first row already created.
                            if chart.inline_series.len() <= series {
                                chart.inline_series.resize(series + 1, Vec::new());
                            }
                            chart.inline_series[series].push(v);
                        }
                    }
                    2 => {
                        // Every series repeats the same labels, so only the first
                        // series' copy becomes the category list.
                        if cached_series(rec.data) != 0 {
                            continue;
                        }
                        let label = match cached_label(rec.data) {
                            Some(s) => Some(s),
                            // A numeric category axis caches its labels as numbers.
                            None => cached_value(rec.data).map(crate::format_number),
                        };
                        if let Some(s) = label {
                            chart.inline_categories.push(s);
                        }
                    }
                    _ => {}
                }
            }
            REC_BAR => bar_transpose = Some(rec.data.get(4).copied().unwrap_or(0) != 0),
            REC_LINE => line = true,
            REC_PIE => {
                pie = true;
                donut = rec.data.get(2).copied().unwrap_or(0) != 0;
            }
            REC_SCATTER | REC_SCATTER_OLD => scatter = true,
            REC_RADAR => radar = true,
            REC_AREA => area = true,
            _ => {}
        }
    }
    chart.kind = Some(if scatter {
        ChartKind::Scatter
    } else if radar {
        ChartKind::Radar
    } else if line {
        ChartKind::Line
    } else if pie {
        if donut {
            ChartKind::Doughnut
        } else {
            ChartKind::Pie
        }
    } else if area {
        ChartKind::Area
    } else if let Some(transpose) = bar_transpose {
        if transpose {
            ChartKind::Bar
        } else {
            ChartKind::Column
        }
    } else {
        ChartKind::Other
    });
    if chart.legend {
        chart.legend_pos = match (area_frame, legend_frame) {
            (Some(area), Some(legend)) => Some(LegendPos::classify(area, legend)),
            // A legend record without frames: our own older templates and a few
            // donors leave them out. `<kind>-legend` templates are right-placed.
            _ => Some(legend_ordinal.unwrap_or(LegendPos::Right)),
        };
    }
    chart
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn series_text_decodes_both_widths() {
        // "Sales" as UTF-16 (grbit bit0 set).
        let mut p = vec![0, 0, 5, 1];
        for ch in "Sales".encode_utf16() {
            p.extend_from_slice(&ch.to_le_bytes());
        }
        assert_eq!(text(&p).as_deref(), Some("Sales"));
        // 8-bit form.
        assert_eq!(text(&[0, 0, 3, 0, b'a', b'b', b'c']).as_deref(), Some("abc"));
        // Truncated.
        assert!(text(&[0, 0, 9, 0, b'a']).is_none());
    }

    #[test]
    fn value_axis_reads_the_five_numbers_and_their_automatic_bits() {
        // The bytes Excel 2016 writes for minimum 7, maximum 123, major unit 11
        // (minor unit and crossing point automatic, hence flags 0x0118).
        let mut body = Vec::new();
        for v in [7.0f64, 123.0, 11.0, 0.0, 0.0] {
            body.extend_from_slice(&v.to_le_bytes());
        }
        body.extend_from_slice(&0x0118u16.to_le_bytes());
        let scale = AxisScale::parse(&body).expect("42 bytes");
        assert_eq!(
            scale,
            AxisScale { min: Some(7.0), max: Some(123.0), major: Some(11.0), minor: None }
        );
        assert!(!scale.is_auto());
        assert_eq!(scale.describe(), "7..123/11");

        // A fully automatic axis is all zeros with every bit set.
        let mut body = vec![0u8; 40];
        body.extend_from_slice(&0x011fu16.to_le_bytes());
        let scale = AxisScale::parse(&body).expect("42 bytes");
        assert!(scale.is_auto());
        assert_eq!(scale.describe(), "auto");
        assert_eq!(AxisScale::parse(&body[..41]), None);
    }

    #[test]
    fn a_data_label_number_format_is_a_chart_link_flag() {
        // Measured on two donors that differ only in the label's number
        // format: the custom one adds byte 2 = 1 and its `ifmt` (0xB0, the
        // `FORMAT` record the same file carries) at bytes 4..6.
        let plain: &[u8] = &[0, 1, 0, 0, 0, 0, 0, 0];
        let custom: &[u8] = &[0, 1, 1, 0, 0xB0, 0, 0, 0];
        let recs = |link: &'static [u8]| {
            vec![
                Record { offset: 0, kind: REC_DATA_LABELS, data: &[] },
                Record { offset: 0, kind: REC_CHART_LINK, data: link },
                Record { offset: 0, kind: REC_EOF, data: &[] },
            ]
        };

        let bare = recs(plain);
        assert_eq!(parse(&bare, 0).label_format, None);

        let mut formats = std::collections::HashMap::new();
        formats.insert(0xB0u16, "0.0%".to_string());
        let formatted = recs(custom);
        let chart = parse_with_formats(&formatted, 0, &formats);
        assert_eq!(chart.label_format.as_deref(), Some("0.0%"));
        assert_eq!(chart.summary(), "other labels labels=0.0%");
    }

    #[test]
    fn legend_and_data_labels_are_presence_flags() {
        // Measured on a donor whose two charts differ only in these two
        // properties: `0x1015` appears with the legend, `0x100C` with labels.
        fn recs<'a>(kinds: &[u16], links: &[&'a [u8]]) -> Vec<Record<'a>> {
            let mut out: Vec<Record<'a>> = kinds
                .iter()
                .map(|&k| Record { offset: 0, kind: k, data: &[] })
                .collect();
            out.extend(links.iter().map(|&d| Record { offset: 0, kind: REC_CHART_LINK, data: d }));
            out.push(Record { offset: 0, kind: REC_EOF, data: &[] });
            out
        }
        // B2:B7 values, then the 8-byte "categories are 1, 2, 3…" link.
        let values: &[u8] = &[1, 2, 0, 0, 0, 0, 0x0b, 0, 0x3b, 0, 0, 1, 0, 6, 0, 1, 0, 1, 0];
        let auto: &[u8] = &[2, 0, 0, 0, 0, 0, 0, 0];

        let links = [values, auto];
        let bare = recs(&[], &links);
        let chart = parse(&bare, 0);
        assert!(!chart.legend && !chart.data_labels);
        assert_eq!(chart.values.expect("values").a1(), "B2:B7");
        assert_eq!(chart.categories, None);

        let decorated = recs(&[REC_LEGEND, REC_DATA_LABELS], &links);
        let chart = parse(&decorated, 0);
        assert!(chart.legend && chart.data_labels);
        assert!(chart.summary().contains("legend"));
        assert!(chart.summary().contains("labels"));
    }

    #[test]
    fn the_legend_position_is_where_its_frame_sits_in_the_chart_area() {
        // Frames taken from `tools/legend-charts.xls` (a donor built by driving
        // Excel's `Legend.Position`), one chart per preset.
        let area_bottom = [340, 791, 3555, 2507];
        let area_top = [340, 1040, 3555, 2507];
        let area_left = [504, 791, 3391, 2756];
        let area_right = [340, 791, 3385, 2756];
        let area_corner = [340, 853, 3385, 2569];
        assert_eq!(LegendPos::classify(area_bottom, [2003, 3813, 0, 124]), LegendPos::Bottom);
        assert_eq!(LegendPos::classify(area_top, [2003, 684, 0, 124]), LegendPos::Top);
        assert_eq!(LegendPos::classify(area_left, [29, 2284, 82, 62]), LegendPos::Left);
        assert_eq!(LegendPos::classify(area_right, [3883, 2284, 82, 62]), LegendPos::Right);
        assert_eq!(LegendPos::classify(area_corner, [3883, 684, 82, 62]), LegendPos::Corner);
        // A legend framed *inside* the chart area only happens with a top
        // legend whose box overlaps the plot.
        assert_eq!(LegendPos::classify(area_top, [2200, 900, 300, 200]), LegendPos::Top);
        assert_eq!(LegendPos::classify(area_right, [2200, 2000, 300, 200]), LegendPos::Right);
    }

    #[test]
    fn a_legend_record_alone_reads_as_the_right_position() {
        // The ordinal in `0x089D` is the other hint, and `Bottom` stores zero
        // there — the same value unrelated records carry — so only the non-zero
        // ordinals are trusted, and only when no frames are there to classify.
        let mut payload = vec![0u8; 20];
        payload[12..16].copy_from_slice(&2296i32.to_le_bytes());
        payload[16..20].copy_from_slice(&8u32.to_le_bytes());
        let recs = [
            Record { offset: 0, kind: REC_LEGEND, data: &[0u8; 20] },
            Record { offset: 0, kind: REC_LEGEND_ORDINAL, data: &payload },
            Record { offset: 0, kind: REC_EOF, data: &[] },
        ];
        let chart = parse(&recs, 0);
        assert!(chart.legend);
        assert_eq!(chart.legend_pos, Some(LegendPos::Left));
        assert!(chart.summary().contains("legend=left"));
    }

    #[test]
    fn a_scatter_group_is_not_a_line_group() {
        // Excel's own scatter chart carries `0x101B`; it must not fall through
        // to `Other` (the first guess, `0x103A`, is another record).
        let recs = [
            Record { offset: 0, kind: REC_SCATTER, data: &[0, 0, 0, 0, 1, 0] },
            Record { offset: 0, kind: REC_EOF, data: &[] },
        ];
        assert_eq!(parse(&recs, 0).kind, Some(ChartKind::Scatter));
        assert_eq!(ChartKind::Scatter.name(), "scatter");
        // Older Excel versions write `0x103A` instead (samples/ms/charts.xls).
        let old = [
            Record { offset: 0, kind: REC_SCATTER_OLD, data: &[0; 14] },
            Record { offset: 0, kind: REC_BAR, data: &[0, 0, 0x96, 0, 0, 0] },
            Record { offset: 0, kind: REC_EOF, data: &[] },
        ];
        assert_eq!(parse(&old, 0).kind, Some(ChartKind::Scatter));
    }

    #[test]
    fn the_literal_data_group_carries_the_numbers_themselves() {
        // The trailing `DataFormat` group: a `CachedLabel` per category while
        // `SIIndex` says 2, then a `CachedValue` per point while it says 1.
        let mut label = vec![0u8; 6];
        label.push(5);
        label.push(0);
        label.push(1);
        for ch in "alpha".encode_utf16() {
            label.extend_from_slice(&ch.to_le_bytes());
        }
        let mut value = vec![0u8; 6];
        value.extend_from_slice(&25.5f64.to_le_bytes());
        let recs = [
            Record { offset: 0, kind: REC_DATA_FORMAT, data: &[0u8; 14] },
            Record { offset: 0, kind: REC_DATA_SOURCE_TYPE, data: &2u16.to_le_bytes() },
            Record { offset: 0, kind: REC_CACHED_LABEL, data: &label },
            Record { offset: 0, kind: REC_DATA_SOURCE_TYPE, data: &1u16.to_le_bytes() },
            Record { offset: 0, kind: REC_CACHED_VALUE, data: &value },
            Record { offset: 0, kind: REC_EOF, data: &[] },
        ];
        let chart = parse(&recs, 0);
        assert_eq!(chart.inline_values, [25.5]);
        assert_eq!(chart.inline_series, [vec![25.5]]);
        assert_eq!(chart.inline_categories, ["alpha"]);
        assert!(chart.values.is_none(), "no cell range behind it");
        assert!(chart.summary().contains("values=[25.5]"));
    }

    #[test]
    fn the_literal_data_group_keeps_the_series_apart() {
        // Two series cached row by row: point 0 of series 0, point 0 of
        // series 1, then point 1 of each. Both labels are cached once per
        // series, and only series 0's copies are the category list.
        let labels_source = 2u16.to_le_bytes();
        let values_source = 1u16.to_le_bytes();
        let mut recs = vec![
            Record { offset: 0, kind: REC_DATA_FORMAT, data: &[0u8; 14] },
            Record { offset: 0, kind: REC_DATA_SOURCE_TYPE, data: &labels_source },
        ];
        let mut labels: Vec<Vec<u8>> = Vec::new();
        for point in 0..2u16 {
            for series in 0..2u16 {
                let text = if point == 0 { "alpha" } else { "beta" };
                let mut body = vec![0u8; 6];
                body[0..2].copy_from_slice(&point.to_le_bytes());
                body[2..4].copy_from_slice(&series.to_le_bytes());
                body.extend_from_slice(&((text.len() as u16).to_le_bytes()));
                body.push(1);
                for ch in text.encode_utf16() {
                    body.extend_from_slice(&ch.to_le_bytes());
                }
                labels.push(body);
            }
        }
        for body in &labels {
            recs.push(Record { offset: 0, kind: REC_CACHED_LABEL, data: body });
        }
        recs.push(Record { offset: 0, kind: REC_DATA_SOURCE_TYPE, data: &values_source });
        let mut values: Vec<Vec<u8>> = Vec::new();
        for (point, series, value) in [(0u16, 0u16, 5.0f64), (0, 1, 10.0), (1, 0, 15.0), (1, 1, 20.0)] {
            let mut body = vec![0u8; 6];
            body[0..2].copy_from_slice(&point.to_le_bytes());
            body[2..4].copy_from_slice(&series.to_le_bytes());
            body.extend_from_slice(&value.to_le_bytes());
            values.push(body);
        }
        for body in &values {
            recs.push(Record { offset: 0, kind: REC_CACHED_VALUE, data: body });
        }
        recs.push(Record { offset: 0, kind: REC_EOF, data: &[] });

        let chart = parse(&recs, 0);
        assert_eq!(chart.inline_series, [vec![5.0, 15.0], vec![10.0, 20.0]]);
        assert_eq!(chart.inline_values, [5.0, 15.0], "series 0 stays in the flat list");
        assert_eq!(chart.inline_categories, ["alpha", "beta"], "one list, not one per series");
        assert!(chart.summary().contains("cats=[\"alpha\", \"beta\"]"), "{}", chart.summary());
    }

    #[test]
    fn a_radar_group_is_its_own_kind() {
        let recs = [
            Record { offset: 0, kind: REC_RADAR, data: &[0, 0, 0, 0] },
            Record { offset: 0, kind: REC_EOF, data: &[] },
        ];
        assert_eq!(parse(&recs, 0).kind, Some(ChartKind::Radar));
        assert_eq!(ChartKind::Radar.name(), "radar");
    }

    #[test]
    fn bar_transpose_picks_bar_or_column() {
        let rec = |data: &'static [u8]| Record {
            offset: 0,
            kind: REC_BAR,
            data,
        };
        // fTranspose at offset 4: 1 = horizontal bar, 0 = column.
        let mut bar: Vec<Record> = vec![rec(&[0, 0, 0x96, 0, 1, 0])];
        bar.push(Record {
            offset: 0,
            kind: REC_EOF,
            data: &[],
        });
        assert_eq!(parse(&bar, 0).kind, Some(ChartKind::Bar));
        let mut col: Vec<Record> = vec![rec(&[0, 0, 0x96, 0, 0, 0])];
        col.push(Record {
            offset: 0,
            kind: REC_EOF,
            data: &[],
        });
        assert_eq!(parse(&col, 0).kind, Some(ChartKind::Column));
    }
}

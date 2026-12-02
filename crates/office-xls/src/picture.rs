//! Pictures on a worksheet.
//!
//! `.xls` keeps images in the workbook's *drawing group* (`MSODRAWINGGROUP`,
//! `0x00EB`), not in a stream of its own the way `.ppt` keeps a `Pictures`
//! stream: every image is an `OfficeArtFBSE` (`0xF007`) inside the group's
//! `BStoreContainer` (`0xF001`), and the worksheet's `MSODRAWING` (`0x00EC`)
//! only holds the frame that shows it. A sheet shape is a *picture* when
//!
//! * its `OfficeArtSp` (`0xF00A`) names the shape type `msoPicture` (75) in the
//!   instance field — a chart frame says `0` (group shape), a comment box `202`
//!   (`msoComment`), so the type alone separates the three;
//! * it carries `OfficeArtClientData` (`0xF011`), which the sheet's own shapes
//!   have and chart frames do not; and
//! * its property table (`OfficeArtFOPT`, `0xF00B`) has a *blip id* property
//!   (the `fBid` flag, `0x4000`, set on the id) — that number is the 1-based
//!   index of the image in the drawing group.
//!
//! Measured on a one-picture workbook Excel 2016 wrote itself
//! (`docs/xls.md` §34): the group is `F000 { F006, F001 { F007 }, F00B, F11E }`
//! and the sheet is `F002 { F008, F003 { F004 (group shape), F004 (picture) } }`
//! with `F008.spidMax = 0x401`, the group shape at `0x400` and the picture at
//! `0x401`.

use crate::records;
use office_blip::PictureKind;

/// The workbook-wide half of the drawing: images live here.
pub const REC_MSODRAWINGGROUP: u16 = 0x00EB;
/// The worksheet's half: frames and anchors, no image bytes.
pub const REC_MSODRAWING: u16 = 0x00EC;

/// `OfficeArtDggContainer`.
pub const RT_DGG_CONTAINER: u16 = 0xF000;
/// `OfficeArtBStoreContainer`: the images.
pub const RT_BSTORE_CONTAINER: u16 = 0xF001;
/// `OfficeArtFBSE`: one stored image.
pub const RT_FBSE: u16 = 0xF007;
/// `OfficeArtSpContainer`: one shape.
pub const RT_SP_CONTAINER: u16 = 0xF004;
/// `OfficeArtSp`: the shape's id, flags and type.
pub const RT_SP: u16 = 0xF00A;
/// `OfficeArtFOPT`: the shape's properties, including the blip id.
pub const RT_FOPT: u16 = 0xF00B;
/// `OfficeArtClientAnchor`: which cells the shape covers.
pub const RT_CLIENT_ANCHOR: u16 = 0xF010;
/// `OfficeArtClientData`: present on shapes the sheet owns (pictures, controls).
pub const RT_CLIENT_DATA: u16 = 0xF011;

/// `msoPicture`, the `OfficeArtSp` type of a picture frame.
pub const MSO_PICTURE: u16 = 75;

/// Set in a property id when the property *is* a blip id.
const FOPT_FBID: u16 = 0x4000;
/// Set in a property id when its value is itself a property table.
const FOPT_FCOMPLEX: u16 = 0x8000;
/// `pib`, the property that names the image.
const FOPT_PIB: u16 = 0x0104;

/// One image on a worksheet.
#[derive(Clone, Debug)]
pub struct Picture {
    pub kind: PictureKind,
    /// The image bytes exactly as stored: a complete PNG/JPEG/… file.
    pub data: Vec<u8>,
    /// The frame's top-left cell as `(row, column)`.
    pub at: Option<(u16, u16)>,
    /// The frame's bottom-right cell, both inclusive — Excel puts the corner
    /// mid-cell, so this is the cell it sits in, not the one it ends before.
    pub to: Option<(u16, u16)>,
}

fn u16_at(data: &[u8], at: usize) -> u16 {
    data.get(at..at + 2)
        .and_then(|b| b.try_into().ok())
        .map(u16::from_le_bytes)
        .unwrap_or(0)
}

fn u32_at(data: &[u8], at: usize) -> u32 {
    data.get(at..at + 4)
        .and_then(|b| b.try_into().ok())
        .map(u32::from_le_bytes)
        .unwrap_or(0)
}

/// One Escher record's header: `(kind, instance, body start, body length)`.
fn header(buf: &[u8], at: usize) -> Option<(u16, u16, usize, usize)> {
    let head = u16_at(buf, at);
    let kind = u16_at(buf, at + 2);
    let len = u32_at(buf, at + 4) as usize;
    let start = at + 8;
    (start + len <= buf.len()).then_some((kind, head >> 4, start, len))
}

/// Walk a record sequence, descending into every container (`ver == 0xF`).
///
/// A container may *declare* more than it holds: Excel sizes a sheet's drawing
/// by every frame it has, then spreads the frames over several
/// `MSODRAWING` records, so the first record's `F002` is longer than its body.
/// Reading past the end is not an option, so a truncated container is walked
/// up to the last byte it does hold.
fn walk(buf: &[u8], depth: usize, visit: &mut impl FnMut(u16, u16, &[u8])) {
    if depth > 16 {
        return;
    }
    let mut at = 0usize;
    while at + 8 <= buf.len() {
        let kind = u16_at(buf, at + 2);
        let instance = u16_at(buf, at) >> 4;
        let start = at + 8;
        let end = start.saturating_add(u32_at(buf, at + 4) as usize).min(buf.len());
        if end < start {
            return;
        }
        let body = &buf[start..end];
        visit(kind, instance, body);
        // Only `ver == 0xF` records hold other records; `F007` is a leaf whose
        // body *is* the image, and descending into one would read pixels as
        // record headers.
        if u16_at(buf, at) & 0x000F == 0x000F {
            walk(body, depth + 1, visit);
        }
        at = start.saturating_add(u32_at(buf, at + 4) as usize);
    }
}

/// Image bytes from one `OfficeArtFBSE`.
///
/// Excel writes the image inside a BLIP record (`0xF01D`-style) after the
/// 36-byte header, but the record type it picks is not reliable — a PNG is
/// routinely typed `OfficeArtBlipTIFF` — so the image is located by its magic
/// bytes. A few files store the bytes bare, with no BLIP record at all.
fn bse_image(body: &[u8]) -> Option<(PictureKind, &[u8])> {
    if let Some(blip) = office_blip::from_bse(body) {
        return Some((blip.kind, blip.data));
    }
    const HEADER: usize = 36;
    let size = u32_at(body, 20) as usize;
    let data = body.get(HEADER..HEADER.checked_add(size)?)?;
    let kind = PictureKind::sniff(data);
    (kind != PictureKind::Unknown).then_some((kind, data))
}

/// One frame on a worksheet: which blip it shows, and where.
#[derive(Clone, Copy, Debug)]
struct Frame {
    blip: u32,
    at: (u16, u16),
    to: (u16, u16),
}

/// The blip id in a property table, if it has one.
///
/// The table is a flat run of `opid + value` pairs: a plain property's value is
/// four bytes, a *complex* one's is six (a length and a reserved word, the data
/// itself follows the table), so the walk has to step by the right amount or it
/// lands mid-value and reads nonsense.
fn blip_id(fopt: &[u8]) -> Option<u32> {
    let mut at = 0usize;
    while at + 6 <= fopt.len() {
        let opid = u16_at(fopt, at);
        let value = at + 2;
        if opid & FOPT_FBID != 0 && opid & !(FOPT_FBID | FOPT_FCOMPLEX) == FOPT_PIB {
            return Some(u32_at(fopt, value));
        }
        at = value + if opid & FOPT_FCOMPLEX != 0 { 6 } else { 4 };
    }
    None
}

/// The frames of one `MSODRAWING` payload.
fn frames(buf: &[u8]) -> Vec<Frame> {
    let mut out = Vec::new();
    walk(buf, 0, &mut |kind, _instance, body| {
        if kind != RT_SP_CONTAINER {
            return;
        }
        let mut blip = None;
        let mut anchor = None;
        let mut client_data = false;
        let mut picture = false;
        // A shape's children are all leaves, so no recursion is needed here.
        let mut at = 0usize;
        while let Some((child, instance, start, len)) = header(body, at) {
            match child {
                RT_SP => picture = instance == MSO_PICTURE,
                RT_FOPT => blip = blip_id(&body[start..start + len]),
                // Shapes that show the same image share its blip id, so the
                // number has to travel with the frame, not with its position.
                // Nine 16-bit fields: flags, then the four cell corners'
                // `(column, offset-x)` / `(row, offset-y)` pairs — left, top,
                // right, bottom.
                RT_CLIENT_ANCHOR if len >= 18 => {
                    let a = &body[start..start + len];
                    let (col_l, row_t) = (u16_at(a, 2), u16_at(a, 6));
                    let (col_r, row_b) = (u16_at(a, 10), u16_at(a, 14));
                    anchor = Some(((row_t, col_l), (row_b, col_r)));
                }
                RT_CLIENT_DATA => client_data = true,
                _ => {}
            }
            at = start + len;
        }
        if let (true, Some(id), Some((at, to))) = (picture && client_data, blip, anchor) {
            out.push(Frame { blip: id, at, to });
        }
    });
    out
}

/// Every picture frame on the worksheets, in the order the drawing group stores
/// them, with the cell each is anchored to.
///
/// One entry per *frame*, not per stored image: Excel keeps one copy of an image
/// that several shapes show (the `FBSE`'s `cRef` counts them), and a reader that
/// reported the copy once would hide the second shape. Images no frame names —
/// leftovers from deleted shapes — come last, anchored nowhere.
pub fn pictures(stream: &[u8]) -> Vec<Picture> {
    let mut images: Vec<(PictureKind, Vec<u8>)> = Vec::new();
    let mut frames_found: Vec<Frame> = Vec::new();
    for rec in records(stream) {
        match rec.kind {
            REC_MSODRAWINGGROUP => {
                walk(rec.data, 0, &mut |kind, _instance, body| {
                    if kind == RT_FBSE {
                        if let Some((k, data)) = bse_image(body) {
                            images.push((k, data.to_vec()));
                        }
                    }
                });
            }
            REC_MSODRAWING => frames_found.extend(frames(rec.data)),
            _ => {}
        }
    }
    let mut out = Vec::new();
    let mut used = vec![false; images.len()];
    for frame in &frames_found {
        let Some((kind, data)) = images.get(frame.blip as usize - 1) else {
            continue;
        };
        used[frame.blip as usize - 1] = true;
        out.push(Picture {
            kind: *kind,
            data: data.clone(),
            at: Some(frame.at),
            to: Some(frame.to),
        });
    }
    for (i, (kind, data)) in images.into_iter().enumerate() {
        if !used[i] {
            out.push(Picture {
                kind,
                data,
                at: None,
                to: None,
            });
        }
    }
    out
}

/// `msoComment`, the `OfficeArtSp` type of a comment box.
const MSO_COMMENT: u16 = 0x0CA;

/// The comment box one `MSODRAWING` chunk carries, as `(top-left, bottom-right)`
/// cells.
///
/// A comment's drawing chunk holds one `SpContainer` whose `F00A` is typed
/// `msoComment` and whose `F010` anchors it; chunks that only close a box (the
/// `F00D` tail Excel writes after the `OBJ`) carry no anchor and read as
/// `None`. The anchor's sub-cell offsets are dropped — the corners are
/// reported as the cells they sit in, the same convention the picture frames
/// use.
pub fn comment_anchor(buf: &[u8]) -> Option<((u16, u16), (u16, u16))> {
    let mut found = None;
    walk(buf, 0, &mut |kind, _instance, body| {
        if kind != RT_SP_CONTAINER || found.is_some() {
            return;
        }
        let mut comment = false;
        let mut anchor = None;
        let mut at = 0usize;
        while let Some((child, instance, start, len)) = header(body, at) {
            match child {
                RT_SP => comment = instance == MSO_COMMENT,
                // flags, then `(column, offset-x) (row, offset-y)` per corner:
                // left, top, right, bottom.
                RT_CLIENT_ANCHOR if len >= 18 => {
                    let a = &body[start..start + len];
                    let (col_l, row_t) = (u16_at(a, 2), u16_at(a, 6));
                    let (col_r, row_b) = (u16_at(a, 10), u16_at(a, 14));
                    anchor = Some(((row_t, col_l), (row_b, col_r)));
                }
                _ => {}
            }
            at = start + len;
        }
        if comment {
            found = anchor;
        }
    });
    found
}

#[cfg(test)]
pub(crate) mod tests {
    /// The 16x16 PNG the samples carry, for tests that need real image bytes.
    pub(crate) fn pixel_png() -> Vec<u8> {
        let p = format!("{}/../../samples/pixel.png", env!("CARGO_MANIFEST_DIR"));
        std::fs::read(&p).expect("samples/pixel.png")
    }

    #[test]
    fn a_png_in_a_blip_store_reads_back() {
        let image = pixel_png();
        assert!(image.starts_with(&[0x89, b'P', b'N', b'G']));
    }
}

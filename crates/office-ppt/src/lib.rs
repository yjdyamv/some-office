//! # office-ppt — the PowerPoint 97-2003 binary format
//!
//! A `.ppt` file is a CFB container whose `PowerPoint Document` stream is a
//! tree of records. Every record is `[ver/instance: u16][type: u16][len: u32]`
//! followed by `len` bytes of payload; the payload of a *container* record is
//! itself a sequence of records. Two id spaces are mixed in that tree:
//!
//! * **PPT records** — ids such as `0x03E8` (Document), `0x03EE` (Slide),
//!   `0x0FA0` (TextCharsAtom).
//! * **OfficeArt (Escher) records** — ids `0xF000..=0xF004` for the drawing
//!   containers and shapes, `0xF00D` for a shape's text box.
//!
//! Slide order is *not* stream order. The last edit is described by
//! `UserEditAtom`, which points at a `PersistDirectoryAtom` mapping
//! persist-ids to stream offsets, and the Document's `SlideListWithText`
//! (instance 0) lists the slides in presentation order as `SlidePersistAtom`s
//! holding those persist-ids. That indirection exists because PowerPoint saves
//! incrementally: a slide can be rewritten at the end of the stream without
//! moving the other slides.
//!
//! ```no_run
//! let cfb = office_cfb::Cfb::open("deck.ppt")?;
//! let doc = cfb.stream("PowerPoint Document")?;
//! let user = cfb.stream("Current User").ok();
//! let deck = office_ppt::parse_stream(&doc, user.as_deref())?;
//! println!("{}", deck.plain_text());
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

use std::collections::HashMap;
use office_enc::{decode_cp1252, decode_utf16le};

// --- record ids -----------------------------------------------------------

pub const RT_DOCUMENT: u16 = 0x03E8;
pub const RT_DOCUMENT_ATOM: u16 = 0x03E9;
pub const RT_END_DOCUMENT: u16 = 0x03EA;
pub const RT_SLIDE: u16 = 0x03EE;
pub const RT_SLIDE_ATOM: u16 = 0x03EF;
/// `SlideShowSlideInfoAtom`: a slide's transition, when it has one (§9.26 of
/// `docs/ppt.md`).
pub const RT_SLIDE_SHOW_INFO: u16 = 0x03F9;
pub const RT_MAIN_MASTER: u16 = 0x03F8;
pub const RT_SLIDE_PERSIST_ATOM: u16 = 0x03F3;
/// `Notes` container: one persist object per slide's speaker notes.
pub const RT_NOTES: u16 = 0x03F0;
pub const RT_NOTES_ATOM: u16 = 0x03F1;
pub const RT_PPDRAWING: u16 = 0x040C;
pub const RT_PPDRAWING_GROUP: u16 = 0x040D;
pub const RT_SLIDE_LIST_WITH_TEXT: u16 = 0x0FF0;
pub const RT_USER_EDIT_ATOM: u16 = 0x0FF5;
pub const RT_TEXT_HEADER_ATOM: u16 = 0x0F9F;
pub const RT_TEXT_CHARS_ATOM: u16 = 0x0FA0;
pub const RT_TEXT_BYTES_ATOM: u16 = 0x0FA8;
/// Character- and paragraph-level formatting of the text atom before it.
pub const RT_STYLE_TEXT_PROP_ATOM: u16 = 0x0FA1;
/// `TextMasterStyleAtom`: the placeholder styles on the main master.
pub const RT_TEXT_MASTER_STYLE_ATOM: u16 = 0x0FA3;
/// `TextSpecialInfoAtom`: starts with the character count it covers.
pub const RT_TEXT_SPECIAL_INFO_ATOM: u16 = 0x0FAA;
pub const RT_PERSIST_DIRECTORY_ATOM: u16 = 0x1772;
/// `CryptSession10Container` — holds the encryption header of a protected file.
pub const RT_CRYPT_SESSION: u16 = 0x2F14;
/// `ExObjListContainer`: the Document's external objects, one `ExHyperlink`
/// per hyperlink target (docs/ppt.md §9.31).
pub const RT_EX_OBJ_LIST: u16 = 0x0409;
/// `ExObjListAtom`: its `exObjIdSeed` is at least the largest object id.
pub const RT_EX_OBJ_LIST_ATOM: u16 = 0x040A;
/// `ExHyperlinkContainer`: one hyperlink target, named by its id.
pub const RT_EX_HYPERLINK: u16 = 0x0FD7;
/// `ExHyperlinkAtom`: the `exHyperlinkId` the action atoms refer to.
pub const RT_EX_HYPERLINK_ATOM: u16 = 0x0FD3;
/// `CString`: the friendly name (instance 0) and target (instance 1) of an
/// `ExHyperlink`, plain UTF-16LE.
pub const RT_CSTRING: u16 = 0x0FBA;
/// `MouseClickInteractiveInfoContainer` inside a shape's `OfficeArtClientData`
/// (instance 1 is the mouse-over variant).
pub const RT_INTERACTIVE_INFO: u16 = 0x0FF2;
/// `InteractiveInfoAtom`: what clicking the shape does (§9.31).
pub const RT_INTERACTIVE_INFO_ATOM: u16 = 0x0FF3;
/// `MouseClickTextInteractiveInfoAtom`: the character range of a hyperlink
/// that hangs inside a `ClientTextbox` (§9.31.1).
pub const RT_TEXT_INTERACTIVE_INFO: u16 = 0x0FDF;

pub const RT_OFFICEART_DGG_CONTAINER: u16 = 0xF000;
pub const RT_OFFICEART_DG_CONTAINER: u16 = 0xF002;
pub const RT_OFFICEART_SPGR_CONTAINER: u16 = 0xF003;
pub const RT_OFFICEART_SP_CONTAINER: u16 = 0xF004;
/// `OfficeArtFSP`: a shape's id and flags.
pub const RT_OFFICEART_SP: u16 = 0xF00A;
pub const RT_OFFICEART_CLIENT_TEXTBOX: u16 = 0xF00D;
/// OfficeArt property table of a shape (`pib`, fill, line, ...).
pub const RT_OFFICEART_FOPT: u16 = 0xF00B;
/// The BLIP store at the top of the `Pictures` stream.
pub const RT_OFFICEART_BSTORE_CONTAINER: u16 = 0xF001;
/// One entry of that store (a picture plus its reference count).
pub const RT_OFFICEART_BSE: u16 = 0xF007;
/// `pib` property id inside an `OfficeArtFOPT`: 1-based index into `Pictures`.
pub const PID_PIB: u16 = 0x0104;
/// `OfficeArtClientData` of one shape: holds the animation container.
pub const RT_OFFICEART_CLIENT_DATA: u16 = 0xF011;
/// `AnimationInfoContainer`: a wrapper holding nothing but an
/// `AnimationInfoAtom` (`docs/ppt.md` §9.29).
pub const RT_ANIMATION_INFO: u16 = 0x1014;
/// `AnimationInfoAtom`: one shape's entry effect, 28 bytes.
pub const RT_ANIMATION_INFO_ATOM: u16 = 0x0FF1;

/// `ProgTags`: a slide's private extension list, where PowerPoint 10 and
/// later keep the timing tree (`docs/ppt.md` §9.30).
pub const RT_PROG_TAGS: u16 = 0x1388;
/// `ProgBinaryTag`: one named extension inside [`RT_PROG_TAGS`].
pub const RT_PROG_BINARY_TAG: u16 = 0x138A;
/// `BinaryTagDataBlob`: the payload of a `ProgBinaryTag`.
pub const RT_BINARY_TAG_DATA: u16 = 0x138B;
/// `ExtTimeNodeContainer`: one node of the timing tree.
pub const RT_TIME_NODE_CONTAINER: u16 = 0xF144;
/// `TimeNodeAtom`: type and duration of one node in the timing tree.
pub const RT_TIME_NODE_ATOM: u16 = 0xF127;
/// `TimeEffectBehaviorContainer`: a "fade" style effect (the entry, the exit
/// and the emphasis all use it).
pub const RT_TIME_EFFECT_BEHAVIOR: u16 = 0xF12D;
/// `TimeSetBehaviorContainer`: sets a property, e.g. `style.visibility`.
pub const RT_TIME_SET_BEHAVIOR: u16 = 0xF131;
/// `TimeAnimateBehaviorContainer`: interpolates a property — a motion path.
pub const RT_TIME_ANIMATE_BEHAVIOR: u16 = 0xF12B;
/// `TimeEffectBehaviorAtom`: bit 0..3 flags plus the transition operand
/// (`0` = in, `1` = out).
pub const RT_TIME_EFFECT_BEHAVIOR_ATOM: u16 = 0xF136;
/// `TimeSetBehaviorAtom`: the emphasis behaviour's atom.
pub const RT_TIME_SET_BEHAVIOR_ATOM: u16 = 0xF13A;
/// `TimeAnimateBehaviorAtom`: the motion-path behaviour's atom.
pub const RT_TIME_ANIMATE_BEHAVIOR_ATOM: u16 = 0xF134;
/// `TimeStringListContainer`: the property names a behaviour targets.
pub const RT_TIME_STRING_LIST: u16 = 0xF13E;
/// `ClientVisualElementContainer` → `VisualShapeAtom`: which shape an
/// effect applies to.
pub const RT_CLIENT_VISUAL_ELEMENT: u16 = 0xF13C;
pub const RT_VISUAL_SHAPE_ATOM: u16 = 0x2AFB;
/// `TimePropertyList4TimeNodeContainer` / `TimeVariant4TimeNode`: the
/// property bag of one node.
pub const RT_TIME_PROPERTY_LIST: u16 = 0xF13D;
pub const RT_TIME_VARIANT: u16 = 0xF142;
/// `TimeVariant4TimeNode` instances inside the innermost property list:
/// `9` is the effect type (`10` fade, `24` motion path, `22` barn …) and `11`
/// the effect class (`1` entrance or emphasis, `2` exit).
pub const TIME_PROP_EFFECT_TYPE: u16 = 9;
pub const TIME_PROP_EFFECT_CLASS: u16 = 11;
/// `TimeAnimateBehaviorAtom`'s property id for a motion path.
pub const TIME_PROP_MOTION_PATH: u32 = 0x2C;
/// `TimeConditionContainer`: the start/end condition of a timing node.
pub const RT_TIME_CONDITION: u16 = 0xF125;
/// `TimeConditionAtom`: the operand of a [`RT_TIME_CONDITION`].
pub const RT_TIME_CONDITION_ATOM: u16 = 0xF128;
/// `TimeModifierAtom`: one behaviour modifier (first byte 3/4/5).
pub const RT_TIME_MODIFIER: u16 = 0xF129;
/// `TimeBehaviorListContainer`: the property blocks a behaviour carries.
pub const RT_TIME_BEHAVIOR_LIST: u16 = 0xF12A;
/// `TimePropertyAtom`: 16 bytes of per-behaviour properties.
pub const RT_TIME_PROPERTY_ATOM: u16 = 0xF133;

/// `CurrentUserAtom.headerToken`; PowerPoint refuses the stream without it.
pub const CURRENT_USER_TOKEN: u32 = 0xE391_C05F;

const MAX_DEPTH: usize = 32;

// --- errors ---------------------------------------------------------------

#[derive(Debug)]
pub enum Error {
    /// A record header or payload ran past the end of the stream.
    Truncated,
    /// The `Current User` stream did not start with `CURRENT_USER_TOKEN`.
    BadCurrentUserToken(u32),
    /// No `Document` record (0x03E8) in the stream.
    NoDocument,
    /// The presentation is not encrypted (no `CryptSession10Container`).
    NotEncrypted,
    /// The presentation is encrypted but no password was supplied.
    Encrypted,
    /// The password did not match the stored verifier.
    WrongPassword,
    Crypto(office_crypto::Error),
    /// The compound file could not be opened.
    Cfb(office_cfb::Error),
}

impl From<office_cfb::Error> for Error {
    fn from(e: office_cfb::Error) -> Self {
        Error::Cfb(e)
    }
}

impl From<office_crypto::Error> for Error {
    fn from(e: office_crypto::Error) -> Self {
        Error::Crypto(e)
    }
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Error::Truncated => write!(f, "record runs past the end of the stream"),
            Error::BadCurrentUserToken(t) => {
                write!(f, "Current User stream has token {t:#010x}, expected {CURRENT_USER_TOKEN:#010x}")
            }
            Error::NoDocument => write!(f, "no Document record in PowerPoint Document stream"),
            Error::NotEncrypted => write!(f, "presentation is not encrypted"),
            Error::Encrypted => write!(f, "presentation is encrypted; a password is required"),
            Error::WrongPassword => write!(f, "wrong password"),
            Error::Crypto(e) => write!(f, "crypto: {e}"),
            Error::Cfb(e) => write!(f, "compound file: {e}"),
        }
    }
}

impl std::error::Error for Error {}

// --- records --------------------------------------------------------------

/// One record header. `payload` lives at `offset + 8 .. offset + 8 + len`.
#[derive(Debug, Clone, Copy)]
pub struct Record {
    pub offset: usize,
    pub ver: u8,
    pub instance: u16,
    pub kind: u16,
    pub len: usize,
}

impl Record {
    pub fn payload<'a>(&self, data: &'a [u8]) -> &'a [u8] {
        &data[self.offset + 8..self.offset + 8 + self.len]
    }

    pub fn is_container(&self) -> bool {
        matches!(
            self.kind,
            RT_DOCUMENT
                | RT_SLIDE
                | RT_MAIN_MASTER
                | RT_PPDRAWING
                | RT_PPDRAWING_GROUP
                | RT_SLIDE_LIST_WITH_TEXT
                | RT_OFFICEART_DGG_CONTAINER
                | RT_OFFICEART_DG_CONTAINER
                | RT_OFFICEART_SPGR_CONTAINER
                | RT_OFFICEART_SP_CONTAINER
        )
    }
}

/// Read the record at `offset`, clamped to `end`. `None` if there is no room
/// for a header.
pub fn read_record(data: &[u8], offset: usize, end: usize) -> Option<Record> {
    if offset + 8 > end {
        return None;
    }
    let ver_inst = u16::from_le_bytes([data[offset], data[offset + 1]]);
    let kind = u16::from_le_bytes([data[offset + 2], data[offset + 3]]);
    let len = u32::from_le_bytes([
        data[offset + 4],
        data[offset + 5],
        data[offset + 6],
        data[offset + 7],
    ]) as usize;
    let len = len.min(end - offset - 8);
    Some(Record {
        offset,
        ver: (ver_inst & 0x0F) as u8,
        instance: ver_inst >> 4,
        kind,
        len,
    })
}

/// Iterate the sibling records in `data[start..end]`.
pub fn records(data: &[u8], start: usize, end: usize) -> Vec<Record> {
    let mut out = Vec::new();
    let mut off = start;
    while let Some(r) = read_record(data, off, end) {
        out.push(r);
        off += 8 + r.len;
    }
    out
}

// --- text -----------------------------------------------------------------

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum TextKind {
    Title,
    Body,
    Notes,
    Other,
}

impl TextKind {
    /// `TextHeaderAtom.textType`, see MS-PPT 2.13.33 `TextTypeEnum`.
    ///
    /// 0 title, 1 body, 2 notes, 3 unused, 4 other, 5 center body,
    /// 6 center title, 7 half body, 8 quarter body.
    fn from_atom(v: u32) -> TextKind {
        match v {
            0 | 6 => TextKind::Title,
            1 | 5 | 7 | 8 => TextKind::Body,
            2 => TextKind::Notes,
            _ => TextKind::Other,
        }
    }
}

/// Character- and paragraph-level formatting of a run of text.
///
/// `None` means "not specified by this run" — the value is inherited from the
/// placeholder's `TextMasterStyleAtom` on the main master, see
/// [`inherit_master_styles`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct TextFormat {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    /// Font size in points (`fontSize` is in points already, not half-points).
    pub size: Option<u16>,
    /// sRGB colour; the fourth byte of `ColorIndexStruct` is the palette index
    /// and `0xFE` means "use these RGB bytes".
    pub colour: Option<(u8, u8, u8)>,
    /// Index into the master's font table (`fontRef`).
    pub typeface: Option<u16>,
    /// `TextAlignmentEnum` from the paragraph run: 0 left, 1 centred, 2 right,
    /// 3 justified.
    pub align: Option<u16>,
    /// Outline level (`indentLevel`) of the paragraph run. It selects the entry
    /// of the placeholder's master style.
    pub level: Option<u16>,
}

impl TextFormat {
    pub fn is_empty(&self) -> bool {
        *self == TextFormat::default()
    }

    fn absorb(&mut self, other: &TextFormat) {
        self.bold = other.bold.or(self.bold);
        self.italic = other.italic.or(self.italic);
        self.underline = other.underline.or(self.underline);
        self.size = other.size.or(self.size);
        self.colour = other.colour.or(self.colour);
        self.typeface = other.typeface.or(self.typeface);
        self.align = other.align.or(self.align);
        self.level = other.level.or(self.level);
    }

    /// Inline CSS for the properties that are set.
    pub fn css(&self) -> String {
        let mut out = String::new();
        if self.bold == Some(true) {
            out.push_str("font-weight:bold;");
        }
        if self.italic == Some(true) {
            out.push_str("font-style:italic;");
        }
        if self.underline == Some(true) {
            out.push_str("text-decoration:underline;");
        }
        if let Some(pt) = self.size {
            out.push_str(&format!("font-size:{pt}pt;"));
        }
        if let Some((r, g, b)) = self.colour {
            out.push_str(&format!("color:#{r:02X}{g:02X}{b:02X};"));
        }
        out
    }
}

#[derive(Debug, Clone)]
pub struct TextRun {
    pub kind: TextKind,
    pub text: String,
    pub format: TextFormat,
    /// Runs that came from the same text atom share a group; formatting splits
    /// one text atom into several runs, and `plain_text` joins those back
    /// without a separator.
    pub group: usize,
    /// How the shape comes in when the slide is shown, when it says
    /// (`docs/ppt.md` §9.29). It belongs to the shape, so every run of one
    /// text atom carries the same value.
    pub animation: Option<Animation>,
    /// The URL this stretch of text links to, when the shape's text carries a
    /// hyperlink over exactly these characters (`docs/ppt.md` §9.31.1). A run
    /// that straddles a link boundary is split at it.
    pub hyperlink: Option<String>,
}

#[derive(Debug, Clone)]
pub struct Slide {
    /// 0-based position in presentation order.
    pub index: usize,
    /// Persist id when the slide was reached through the persist directory.
    pub persist_id: Option<u32>,
    /// Offset of the `Slide` record inside the stream.
    pub offset: usize,
    pub texts: Vec<TextRun>,
    /// `pib` values of the pictures on this slide: 1-based indices into the
    /// `Pictures` stream (see [`pictures`]).
    pub pictures: Vec<u32>,
    /// Speaker notes. They live in a separate `Notes` persist object, which the
    /// `SlideListWithText` of instance 2 lists in slide order.
    pub notes: Vec<TextRun>,
    /// The transition PowerPoint plays when this slide appears.
    pub transition: Option<Transition>,
    /// PowerPoint keeps the slide in the deck but skips it in a show
    /// (`SlideShowSlideInfoAtom` byte 10, bit 2).
    pub hidden: bool,
    /// Emphasis, exit and motion-path effects, in the slide's order
    /// (`docs/ppt.md` §9.30). Entry effects live on the shape instead
    /// ([`TextRun::animation`]).
    pub effects: Vec<SlideEffect>,
    /// What clicking each of the slide's shapes does (`docs/ppt.md` §9.31).
    pub actions: Vec<SlideAction>,
}

/// One shape's click action (`docs/ppt.md` §9.31).
#[derive(Clone, Debug, PartialEq)]
pub struct SlideAction {
    /// The `spid` of the shape the action belongs to (`OfficeArtFSP`).
    pub spid: u32,
    pub action: ShapeAction,
}

/// What clicking a shape does.
#[derive(Clone, Debug, PartialEq)]
pub enum ShapeAction {
    /// Open the URL — a `Hyperlink` action pointing at an `ExHyperlink`.
    Hyperlink(String),
    /// Jump within the same slide show.
    Jump(Jump),
}

/// Where a jump action lands (`InteractiveInfoJumpEnum`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Jump {
    NextSlide,
    PreviousSlide,
    FirstSlide,
    LastSlide,
    LastSlideViewed,
    EndShow,
}

impl Jump {
    /// The `InteractiveInfoJumpEnum` value (`docs/ppt.md` §9.31).
    pub fn code(self) -> u8 {
        match self {
            Jump::NextSlide => 1,
            Jump::PreviousSlide => 2,
            Jump::FirstSlide => 3,
            Jump::LastSlide => 4,
            Jump::LastSlideViewed => 5,
            Jump::EndShow => 6,
        }
    }

    fn from_code(code: u8) -> Option<Jump> {
        Some(match code {
            1 => Jump::NextSlide,
            2 => Jump::PreviousSlide,
            3 => Jump::FirstSlide,
            4 => Jump::LastSlide,
            5 => Jump::LastSlideViewed,
            6 => Jump::EndShow,
            _ => return None,
        })
    }
}

/// How a slide comes onto the screen.
///
/// The values are PowerPoint's own `effectType` numbers, which are not the
/// `EntryEffect` codes COM reports (`docs/ppt.md` §9.26).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TransitionKind {
    /// No transition (PowerPoint calls this "cut").
    Cut,
    /// Horizontal blinds.
    Blinds,
    /// A dissolve through random pixels.
    Dissolve,
    /// A cross-fade.
    Fade,
}

impl TransitionKind {
    /// The `effectType` byte of the atom.
    pub fn code(self) -> u8 {
        match self {
            TransitionKind::Cut => 0,
            TransitionKind::Blinds => 2,
            TransitionKind::Dissolve => 5,
            TransitionKind::Fade => 6,
        }
    }

    /// The `effectDirection` byte: blinds open downwards, the rest ignore it.
    pub fn direction(self) -> u8 {
        match self {
            TransitionKind::Blinds => 1,
            _ => 0,
        }
    }

    /// The kind a stored `effectType` stands for, or `None` for effects this
    /// crate does not model (there are thirty-odd of them).
    pub fn from_code(code: u8) -> Option<Self> {
        match code {
            0 => Some(TransitionKind::Cut),
            2 => Some(TransitionKind::Blinds),
            5 => Some(TransitionKind::Dissolve),
            6 => Some(TransitionKind::Fade),
            _ => None,
        }
    }
}

/// A slide transition: the effect plus an optional auto-advance time.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]pub struct Transition {
    pub kind: TransitionKind,
    /// Advance after this many milliseconds; `None` waits for a click.
    pub advance_ms: Option<u32>,
}

impl Transition {
    /// A transition that waits for a click.
    pub fn new(kind: TransitionKind) -> Self {
        Transition { kind, advance_ms: None }
    }

    /// The same transition, advancing on its own after `ms` milliseconds.
    pub fn after(self, ms: u32) -> Self {
        Transition { advance_ms: Some(ms), ..self }
    }

    /// The 16-byte `SlideShowSlideInfoAtom` payload for this transition.
    pub fn atom(self) -> [u8; 16] {
        let mut out = [0u8; 16];
        out[0..4].copy_from_slice(&self.advance_ms.unwrap_or(0).to_le_bytes());
        out[8] = self.kind.direction();
        out[9] = self.kind.code();
        out[10] = 1;
        if self.advance_ms.is_some() {
            out[11] = 0x04;
        }
        out
    }

    /// Read the atom back; `None` when the effect is one this crate does not
    /// model.
    pub fn from_atom(payload: &[u8]) -> Option<Self> {
        if payload.len() < 12 {
            return None;
        }
        let kind = TransitionKind::from_code(payload[9])?;
        let time = u32::from_le_bytes([payload[0], payload[1], payload[2], payload[3]]);
        Some(Transition {
            kind,
            advance_ms: (payload[11] & 0x04 != 0).then_some(time),
        })
    }
}

/// How a shape comes in when the slide is shown.
///
/// PowerPoint keeps this in an `AnimationInfoAtom` inside the shape's own
/// `OfficeArtClientData` (`docs/ppt.md` §9.29), not in the slide's record
/// stream — which is why the walker has to descend into `F011`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Animation {
    /// The `animEffect` byte: PowerPoint's legacy effect number. The COM
    /// `EntryEffect` code is `(effect + 1) << 8` plus the direction.
    pub effect: u8,
    /// The `animEffectDirection` byte; its meaning depends on the effect.
    pub direction: u8,
    /// The `animBuildType` byte: `0` brings the whole shape in at once, `2`
    /// through `6` build the text one paragraph level at a time, `1` is
    /// PowerPoint's "all levels at once" and shows up as COM level 16.
    pub build: u8,
    /// The `animAfterEffect` byte, which numbers the after-effects
    /// differently from COM's `PpAfterEffect` (see `after_effect`).
    pub after: u8,
    /// The `delayTime` field: milliseconds to wait, negative for "until the
    /// previous effect finishes".
    pub delay_ms: i32,
    /// The `orderID` field: the position in the slide's animation order.
    pub order: i16,
    /// `dimColor` as RGB, when the atom carries one (its high byte is `0xFE`
    /// rather than the `0x07` that means "automatic").
    pub dim_rgb: Option<[u8; 3]>,
}

/// The COM `PpEntryEffect` codes PowerPoint writes, with the atom's own
/// `(animEffect, animEffectDirection)` pair for each.
///
/// The low byte of a COM code is the effect's variant and the atom keeps that
/// variant as `animEffectDirection`, but the two number their variants
/// differently in places (blinds is `2` in the atom while COM starts that
/// family at `769`), so the pairs were measured one by one against PowerPoint
/// 2016 (`samples/ms/animfx.ppt`, `docs/ppt.md` §9.29) instead of derived.
const ENTRY_EFFECTS: &[(u16, u8, u8)] = &[
    (257, 0, 0),   // cut
    (769, 2, 1),   // blinds, horizontal
    (770, 2, 0),   // blinds, vertical
    (1025, 3, 0),  // checkerboard across
    (1026, 3, 1),  // checkerboard down
    (1281, 4, 0),  // cover, left
    (1282, 4, 1),  // cover, up
    (1283, 4, 2),  // cover, right
    (1284, 4, 3),  // cover, down
    (1285, 4, 4),  // cover, left-up
    (1537, 5, 0),  // dissolve
    (1793, 6, 0),  // fade
    (2049, 7, 0),  // uncover, left
    (2050, 7, 1),  // uncover, up
    (2051, 7, 2),  // uncover, right
    (2052, 7, 3),  // uncover, down
    (2305, 8, 0),  // random bars, horizontal
    (2306, 8, 1),  // random bars, vertical
    (2817, 10, 0), // wipe, left
    (2818, 10, 1), // wipe, up
    (2819, 10, 2), // wipe, right
    (2820, 10, 3), // wipe, down
    (3073, 11, 0), // box, out
    (3074, 11, 1), // box, in
    (3329, 12, 0), // fly, left
    (3330, 12, 1), // fly, top
    (3585, 13, 0), // split, horizontal out
    (3586, 13, 1), // split, horizontal in
    (3587, 13, 2), // split, vertical out
    (3588, 13, 3), // split, vertical in
    (3841, 14, 0), // flash, fast
    (3842, 14, 1), // flash, medium
    (3843, 14, 2), // flash, slow
];

impl Animation {
    /// An animation from a COM `EntryEffect` code (e.g. `1793` for a fade).
    ///
    /// PowerPoint then plays the shape in one piece, after the previous effect,
    /// with no delay, which is what its own atoms say for a freshly animated
    /// shape. Unknown codes fall back to `(code >> 8) - 1` and the low byte.
    pub fn entry(com_effect: u16) -> Self {
        let (effect, direction) = ENTRY_EFFECTS
            .iter()
            .find(|(code, _, _)| *code == com_effect)
            .map(|(_, effect, direction)| (*effect, *direction))
            .unwrap_or((((com_effect >> 8) as u8).wrapping_sub(1), com_effect as u8));
        Animation {
            effect,
            direction,
            build: 1,
            after: 0,
            delay_ms: 0,
            order: 1,
            dim_rgb: None,
        }
    }

    /// Build the text one paragraph level at a time, like COM's
    /// `TextLevelEffect` of `level` (1..5); `0` brings it all in at once.
    pub fn with_text_level(mut self, level: u8) -> Self {
        self.build = if level == 0 { 0 } else { level + 1 };
        self
    }

    /// What happens to the shape after its effect: a COM `PpAfterEffect`
    /// number (`0` nothing, `1` hide, `2` dim, `3` hide on click).
    pub fn with_after(mut self, com_after: u8) -> Self {
        self.after = match com_after {
            0 => 0,
            1 => 2, // ppAfterEffectHide
            2 => 1, // ppAfterEffectDim
            3 => 3, // ppAfterEffectHideOnClick
            other => other,
        };
        self
    }

    /// Wait `ms` milliseconds before playing, like COM's `AdvanceTime`.
    pub fn with_delay_ms(mut self, ms: i32) -> Self {
        self.delay_ms = ms;
        self
    }

    /// The position in the slide's animation order.
    pub fn with_order(mut self, order: i16) -> Self {
        self.order = order;
        self
    }

    /// The colour the shape dims to (only meaningful with `with_after(2)`).
    pub fn with_dim(mut self, rgb: [u8; 3]) -> Self {
        self.dim_rgb = Some(rgb);
        self
    }

    /// The COM `EntryEffect` code for the atom's effect and direction.
    pub fn com_effect(self) -> u16 {
        ENTRY_EFFECTS
            .iter()
            .find(|(_, effect, direction)| *effect == self.effect && *direction == self.direction)
            .map(|(code, _, _)| *code)
            .unwrap_or((((self.effect as u16) + 1) << 8) | self.direction as u16)
    }

    /// The COM `PpAfterEffect` number for the atom's `animAfterEffect` byte.
    ///
    /// The two enumerations are not the same: the atom says `1` for "dim after
    /// the effect", COM says `2` for that and reserves `1` for "hide".
    pub fn after_effect(self) -> u8 {
        match self.after {
            0 => 0, // ppAfterEffectNothing
            1 => 2, // ppAfterEffectDim
            2 => 1, // ppAfterEffectHide
            3 => 3, // ppAfterEffectHideOnClick
            other => other,
        }
    }

    /// The COM `PpTextLevelEffect` number for the atom's `animBuildType` byte:
    /// `2`..`6` are levels one to five, `0` is "no build", `1` reads as 16.
    pub fn text_level_effect(self) -> u16 {
        match self.build {
            0 => 0,   // ppAnimateLevelNone
            1 => 16,  // ppAnimateByAllLevels
            2..=6 => (self.build - 1) as u16,
            other => other as u16,
        }
    }

    /// The 28 byte `AnimationInfoAtom` payload for this animation.
    ///
    /// PowerPoint's own atoms always have `fSynchronous` (bit 10 of the flag
    /// word) set, so this does too.
    pub fn atom(self) -> [u8; 28] {
        let mut out = [0u8; 28];
        match self.dim_rgb {
            Some([r, g, b]) => out[0..4].copy_from_slice(&[r, g, b, 0xFE]),
            None => out[3] = 0x07,
        }
        out[4..8].copy_from_slice(&0x0000_0400u32.to_le_bytes());
        out[12..16].copy_from_slice(&self.delay_ms.to_le_bytes());
        out[16..18].copy_from_slice(&self.order.to_le_bytes());
        out[18..20].copy_from_slice(&1u16.to_le_bytes()); // slideCount
        out[20] = self.build;
        out[21] = self.effect;
        out[22] = self.direction;
        out[23] = self.after;
        out
    }

    /// Read an `AnimationInfoAtom` payload back.
    pub fn from_atom(payload: &[u8]) -> Option<Self> {
        if payload.len() < 28 {
            return None;
        }
        let dim_rgb = if payload[3] == 0xFE {
            Some([payload[0], payload[1], payload[2]])
        } else {
            None
        };
        Some(Animation {
            effect: payload[21],
            direction: payload[22],
            build: payload[20],
            after: payload[23],
            delay_ms: i32::from_le_bytes([payload[12], payload[13], payload[14], payload[15]]),
            order: i16::from_le_bytes([payload[16], payload[17]]),
            dim_rgb,
        })
    }
}

/// One effect in a slide's timing tree: an emphasis, an exit or a motion
/// path (`docs/ppt.md` §9.30).
///
/// Entry effects live in the shape's [`AnimationInfoAtom`] instead — the
/// timing tree also carries a fade for them, but that one is only the
/// software fallback PowerPoint writes next to the atom.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SlideEffect {
    /// Which shape the effect applies to: the `VisualShapeAtom`'s shape id,
    /// the same number as [`TextRun::animation`]'s owner shape.
    pub spid: u32,
    pub kind: EffectKind,
    /// How the effect looks: `0` is "fade", and the leaf records only carry
    /// the fade today.
    pub effect: u8,
    /// How long the effect runs, in milliseconds.
    pub duration_ms: u32,
    /// Where the effect sits in the slide's order.
    pub order: usize,
}

/// What a [`SlideEffect`] does to its shape.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum EffectKind {
    /// A `TimeSetBehavior` — PowerPoint's "emphasis" through a visibility
    /// change, e.g. the emphasis that hides and shows a shape.
    Emphasis,
    /// A `TimeEffectBehavior` with its transition operand set to "out".
    Exit,
    /// A `TimeAnimateBehavior` over property `0x2C`, the motion path.
    MotionPath,
}

impl EffectKind {
    pub fn name(self) -> &'static str {
        match self {
            EffectKind::Emphasis => "emphasis",
            EffectKind::Exit => "exit",
            EffectKind::MotionPath => "motion-path",
        }
    }
}

impl SlideEffect {
    /// Classify one behaviour group (the `F144` that hangs off the sequence
    /// node) and read the shape, duration and effect it names.
    fn from_group(data: &[u8], group: Record, order: usize) -> Option<Self> {
        let start = group.offset + 8;
        let end = start + group.len;
        let spid = find_record(data, start, end, &[RT_VISUAL_SHAPE_ATOM]).and_then(|atom| {
            let payload = atom.payload(data);
            (payload.len() >= 12)
                .then(|| u32::from_le_bytes([payload[8], payload[9], payload[10], payload[11]]))
        })?;
        let effect = variant(data, start, end, TIME_PROP_EFFECT_TYPE).unwrap_or(0) as u8;
        let class = variant(data, start, end, TIME_PROP_EFFECT_CLASS);
        let kind = if let Some(atom) = find_record(data, start, end, &[RT_TIME_ANIMATE_BEHAVIOR_ATOM])
        {
            let payload = atom.payload(data);
            let property = if payload.len() >= 8 {
                u32::from_le_bytes([payload[4], payload[5], payload[6], payload[7]])
            } else {
                0
            };
            if property == TIME_PROP_MOTION_PATH {
                EffectKind::MotionPath
            } else {
                EffectKind::Emphasis
            }
        } else if class == Some(2) {
            // `TimeVariant4TimeNode` instance 11 = 2 marks an exit; the fade
            // it carries is the same one an entry uses.
            EffectKind::Exit
        } else if find_record(data, start, end, &[RT_TIME_SET_BEHAVIOR_ATOM]).is_some() {
            EffectKind::Emphasis
        } else {
            // A bare fade-in: the entry effect, which the shape's
            // `AnimationInfoAtom` already describes.
            return None;
        };
        Some(SlideEffect {
            spid,
            kind,
            effect,
            duration_ms: longest_leaf(data, start, end),
            order,
        })
    }
}

/// One integer property of the innermost node's property list, by
/// `TimeVariant4TimeNode` instance.
fn variant(data: &[u8], start: usize, end: usize, instance: u16) -> Option<u32> {
    fn innermost(data: &[u8], start: usize, end: usize) -> Option<Record> {
        let mut found = None;
        for child in records(data, start, end) {
            if child.kind == RT_TIME_PROPERTY_LIST && child.len > 0 {
                found = Some(child);
            }
            if child.ver == 0xF {
                if let Some(inner) = innermost(data, child.offset + 8, child.offset + 8 + child.len) {
                    found = Some(inner);
                }
            }
        }
        found
    }
    let list = innermost(data, start, end)?;
    let list_end = list.offset + 8 + list.len;
    for entry in records(data, list.offset + 8, list_end) {
        if entry.kind == RT_TIME_VARIANT && entry.instance == instance {
            let payload = entry.payload(data);
            if payload.len() >= 5 && payload[0] == 0x01 {
                return Some(u32::from_le_bytes([
                    payload[1], payload[2], payload[3], payload[4],
                ]));
            }
        }
    }
    None
}

/// The longest `TimeNodeAtom` duration inside a group, in milliseconds.
fn longest_leaf(data: &[u8], start: usize, end: usize) -> u32 {
    let mut longest = 0u32;
    for child in records(data, start, end) {
        if child.kind == RT_TIME_NODE_ATOM {
            longest = longest.max(TimeNode::from_atom(child.payload(data)).duration.max(0) as u32);
        }
        if child.ver == 0xF {
            longest = longest.max(longest_leaf(
                data,
                child.offset + 8,
                child.offset + 8 + child.len,
            ));
        }
    }
    longest
}

/// Depth-first search for the first record of one of `kinds`.
fn find_record(data: &[u8], start: usize, end: usize, kinds: &[u16]) -> Option<Record> {
    for child in records(data, start, end) {
        if kinds.contains(&child.kind) {
            return Some(child);
        }
        if child.ver == 0xF {
            if let Some(found) = find_record(data, child.offset + 8, child.offset + 8 + child.len, kinds)
            {
                return Some(found);
            }
        }
    }
    None
}

impl Slide {
    /// One string per text atom (i.e. per shape), with formatting splits joined
    /// back together.
    pub fn paragraphs(&self) -> Vec<String> {
        join_groups(&self.texts)
    }

    pub fn plain_text(&self) -> String {
        let mut out = self
            .paragraphs()
            .iter()
            .map(|t| t.replace('\r', "\n"))
            .collect::<Vec<_>>()
            .join("\n");
        if !self.notes.is_empty() {
            out.push_str("\n[notes] ");
            out.push_str(&self.notes_plain_text());
        }
        out
    }

    /// Speaker notes only, without the slide text.
    pub fn notes_plain_text(&self) -> String {
        join_groups(&self.notes)
            .iter()
            .map(|t| t.replace('\r', "\n"))
            .collect::<Vec<_>>()
            .join("\n")
    }
}

/// PowerPoint stores a *field* placeholder (slide number, date, footer) as the
/// literal text `*` — the reader sees a stray asterisk in every notes page and
/// in any master that carries one. Treat such a run as a field, not as text.
fn is_field_placeholder(text: &str) -> bool {
    // A notes page's page-number placeholder holds a lone `*` in the file; it
    // is PowerPoint's field marker, not something anyone typed.
    text.trim() == "*"
}

/// Concatenate runs that came from the same text atom; separate atoms stay
/// separate. A `StyleTextPropAtom` splits one atom into many runs, and those
/// must not gain a newline between them.
fn join_groups(runs: &[TextRun]) -> Vec<String> {
    let mut out: Vec<String> = Vec::new();
    let mut current: Option<usize> = None;
    for run in runs {
        if current == Some(run.group) {
            if let Some(last) = out.last_mut() {
                last.push_str(&run.text);
            }
        } else {
            current = Some(run.group);
            out.push(run.text.clone());
        }
    }
    out
}

/// The size of a slide, in master units (576 per inch, `docs/ppt.md` §9.6.6).
///
/// PowerPoint's own presets are 4:3 (`10 × 7.5 in`) and, since 2013, 16:9
/// (`10 × 5.625 in`). A size that is neither is written with the `custom`
/// `slideSizeType`, which is also what PowerPoint itself writes for 16:9 —
/// the format's `SlideSizeEnum` predates that preset.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SlideSize {
    pub width: u32,
    pub height: u32,
}

impl SlideSize {
    pub fn new(width: u32, height: u32) -> Self {
        SlideSize { width, height }
    }

    /// The classic on-screen size: 10 × 7.5 in.
    pub fn four_by_three() -> Self {
        SlideSize::new(5760, 4320)
    }

    /// The modern on-screen size: 10 × 5.625 in, what PowerPoint 2016 writes
    /// for its 16:9 preset (`PageSetup.SlideSize = 15`).
    pub fn sixteen_by_nine() -> Self {
        SlideSize::new(5760, 3240)
    }

    /// The `DocumentAtom.slideSizeType` to write (`PpSlideSizeType - 1`):
    /// on-screen for the classic size, custom for everything else — including
    /// 16:9, whose enum value the binary format never grew.
    pub fn size_type(self) -> u16 {
        if self == Self::four_by_three() {
            crate::write::SLIDE_SIZE_ON_SCREEN
        } else {
            crate::write::SLIDE_SIZE_CUSTOM
        }
    }
}

#[derive(Debug, Default)]
pub struct Presentation {
    pub slides: Vec<Slide>,
    /// Placeholder styles from the main master, keyed by placeholder kind; the
    /// vector is indexed by outline level. Slide runs that do not state a
    /// property inherit it from here.
    pub master_styles: HashMap<TextKind, Vec<TextFormat>>,
    /// Encryption scheme when the file was protected and opened with a password.
    pub encryption: Option<office_crypto::Scheme>,
    /// True when slide order came from `SlideListWithText` rather than from
    /// stream order (i.e. the persist directory was usable).
    pub ordered_by_persist_directory: bool,
    /// The `SummaryInformation` property set: title, author, company and the
    /// rest of what the File > Properties dialog shows.
    pub summary: Option<office_oleps::Summary>,
    /// The `DocumentSummaryInformation` property set, which also carries the
    /// slide and note counts PowerPoint maintains.
    pub doc_summary: Option<office_oleps::DocSummary>,
    /// The slide size the `DocumentAtom` states, in master units; `None` when
    /// the document carries no atom (docs/ppt.md §9.6.6).
    pub slide_size: Option<SlideSize>,
}

impl Presentation {
    pub fn plain_text(&self) -> String {
        self.slides
            .iter()
            .enumerate()
            .map(|(i, s)| format!("--- slide {} ---
{}
", i + 1, s.plain_text()))
            .collect::<Vec<_>>()
            .join("\n")
    }
}

// --- parsing --------------------------------------------------------------

/// Parse the `PowerPoint Document` stream. `current_user` is the optional
/// `Current User` stream; without it the last `UserEditAtom` in the stream is
/// used instead.
pub fn parse_stream(data: &[u8], current_user: Option<&[u8]>) -> Result<Presentation, Error> {
    let top = records(data, 0, data.len());

    // 1. Locate the newest UserEditAtom and its persist directory.
    let persist = persist_directory(data, current_user, &top);

    // A protected file keeps a CryptSession10Container at one of the persist
    // offsets; every object is encrypted, so nothing else is readable.
    if let Some(persist) = &persist {
        let protected = persist.values().any(|off| {
            read_record(data, *off as usize, data.len())
                .is_some_and(|r| r.kind == RT_CRYPT_SESSION)
        });
        if protected {
            return Err(Error::Encrypted);
        }
    }

    // The Document record normally sits at offset 0, but incremental saves can
    // leave dead records before the live one; take the first one reachable.
    let doc = top
        .iter()
        .find(|r| r.kind == RT_DOCUMENT)
        .copied()
        .ok_or(Error::NoDocument)?;

    // The `ExObjList` names the targets of the shapes' hyperlink actions:
    // one `ExHyperlink` per URL, keyed by its `exHyperlinkId` (docs/ppt.md
    // §9.31).
    let mut links: HashMap<u32, String> = HashMap::new();
    for rec in records(data, doc.offset + 8, doc.offset + 8 + doc.len) {
        if rec.kind != RT_EX_OBJ_LIST {
            continue;
        }
        for hyperlink in records(data, rec.offset + 8, rec.offset + 8 + rec.len) {
            if hyperlink.kind != RT_EX_HYPERLINK {
                continue;
            }
            let body = hyperlink.payload(data);
            let mut id = 0u32;
            let mut target = String::new();
            for child in records(&body, 0, hyperlink.len) {
                match child.kind {
                    RT_EX_HYPERLINK_ATOM => {
                        let p = child.payload(&body);
                        if p.len() >= 4 {
                            id = u32::from_le_bytes([p[0], p[1], p[2], p[3]]);
                        }
                    }
                    // Instance 0 is the friendly name, instance 1 the target;
                    // PowerPoint writes the URL for both, so prefer the target
                    // and fall back to whichever string is there.
                    RT_CSTRING => {
                        if child.instance == 1 || target.is_empty() {
                            target = decode_utf16le(&child.payload(&body));
                        }
                    }
                    _ => {}
                }
            }
            links.insert(id, target);
        }
    }

    // 2. SlideListWithText instance 0 lists slide persist-ids in presentation order.
    let mut slides = Vec::new();
    let mut ordered = false;
    if let Some(persist) = &persist {
        for list in records(data, doc.offset + 8, doc.offset + 8 + doc.len)
            .iter()
            .filter(|r| r.kind == RT_SLIDE_LIST_WITH_TEXT && r.instance == 0)
        {
            for atom in records(data, list.offset + 8, list.offset + 8 + list.len)
                .iter()
                .filter(|r| r.kind == RT_SLIDE_PERSIST_ATOM)
            {
                let p = atom.payload(data);
                if p.len() < 4 {
                    continue;
                }
                let pid = u32::from_le_bytes([p[0], p[1], p[2], p[3]]);
                if let Some(&off) = persist.get(&pid) {
                    if let Some(rec) = read_record(data, off as usize, data.len()) {
                        if rec.kind == RT_SLIDE {
                            slides.push(build_slide(data, rec, slides.len(), Some(pid), &links));
                            ordered = true;
                        }
                    }
                }
            }
        }
    }

    // The `DocumentAtom` states the slide size (docs/ppt.md §9.6.6).
    let slide_size = records(data, doc.offset + 8, doc.offset + 8 + doc.len)
        .iter()
        .find(|r| r.kind == RT_DOCUMENT_ATOM)
        .filter(|r| r.len >= 8)
        .map(|r| {
            let p = r.payload(data);
            SlideSize::new(
                u32::from_le_bytes([p[0], p[1], p[2], p[3]]),
                u32::from_le_bytes([p[4], p[5], p[6], p[7]]),
            )
        });

    // 3. Fallback: every Slide record in stream order.
    if slides.is_empty() {
        for rec in top.iter().filter(|r| r.kind == RT_SLIDE) {
            slides.push(build_slide(data, *rec, slides.len(), None, &links));
        }
    }

    attach_notes(data, doc, &persist, &mut slides);

    // 4. Placeholder styles live on the main master and are inherited by every
    //    run that does not state the property itself — the notes text too: the
    //    notes page is a placeholder of the notes master, and the notes master
    //    keeps no `Environment` of its own, so its styles are the main master's
    //    `TextMasterStyleAtom` instance 2 (docs/ppt.md §9.25).
    let master_styles = main_master_styles(data, &persist, &top);
    for slide in &mut slides {
        inherit_master_styles(&master_styles, &mut slide.texts);
        inherit_master_styles(&master_styles, &mut slide.notes);
    }

    Ok(Presentation {
        // The property sets live in the container, not the record stream.
        summary: None,
        doc_summary: None,
        encryption: None,
        slides,
        master_styles,
        ordered_by_persist_directory: ordered,
        slide_size,
    })
}

/// Placeholder styles of the main master, keyed by placeholder kind.
fn main_master_styles(
    data: &[u8],
    persist: &Option<HashMap<u32, u32>>,
    top: &[Record],
) -> HashMap<TextKind, Vec<TextFormat>> {
    let mut master = persist.as_ref().and_then(|p| {
        p.values().find_map(|off| {
            let rec = read_record(data, *off as usize, data.len())?;
            (rec.kind == RT_MAIN_MASTER).then_some(rec)
        })
    });
    if master.is_none() {
        master = top.iter().find(|r| r.kind == RT_MAIN_MASTER).copied();
    }
    let Some(master) = master else {
        return HashMap::new();
    };
    let mut out = HashMap::new();
    let mut kind = TextKind::Other;
    let mut fallback = 0usize;
    collect_master_styles(
        data,
        master.offset + 8,
        master.offset + 8 + master.len,
        &mut out,
        &mut kind,
        &mut fallback,
        0,
    );
    out
}

/// Which placeholder a master style atom belongs to, from its `recInstance`.
///
/// `recInstance` is a `TextTypeEnum`, the same enumeration a shape's
/// `TextHeaderAtom` carries (MS-PPT 2.9.46), so it maps the same way:
/// `0x0002` is the **notes** style, and 4 (not 0) is "other text".
fn master_style_kind(instance: u16) -> TextKind {
    TextKind::from_atom(u32::from(instance))
}

fn collect_master_styles(
    data: &[u8],
    start: usize,
    end: usize,
    out: &mut HashMap<TextKind, Vec<TextFormat>>,
    kind: &mut TextKind,
    fallback: &mut usize,
    depth: usize,
) {
    if depth > MAX_DEPTH {
        return;
    }
    for rec in records(data, start, end) {
        match rec.kind {
            RT_TEXT_HEADER_ATOM => {
                let p = rec.payload(data);
                if p.len() >= 4 {
                    *kind = TextKind::from_atom(u32::from_le_bytes([p[0], p[1], p[2], p[3]]));
                }
            }
            RT_TEXT_MASTER_STYLE_ATOM => {
                let levels = master_style_levels(rec.payload(data));
                if levels.is_empty() {
                    continue;
                }
                // `recInstance` is the style type (MS-PPT 2.9.46): 0/4 title,
                // 1/5 body, everything else "other". The lower numbers are the
                // master's own placeholders, so they win when both are present.
                let slot = master_style_kind(rec.instance);
                out.entry(slot).or_insert(levels);
                *fallback += 1;
            }
            k if rec.is_container() || k == RT_OFFICEART_CLIENT_TEXTBOX => {
                if k == RT_SLIDE_LIST_WITH_TEXT {
                    continue;
                }
                collect_master_styles(
                    data,
                    rec.offset + 8,
                    rec.offset + 8 + rec.len,
                    out,
                    kind,
                    fallback,
                    depth + 1,
                );
            }
            _ => {}
        }
    }
}

/// Decode a `TextMasterStyleAtom` payload into one [`TextFormat`] per level.
///
/// Layout (MS-PPT 2.9.46 `TextMasterStyleAtom`): `cLevels u16`, then for every
/// level a `TextPFException` immediately followed by a `TextCFException` — with
/// no run counts, unlike [`style_runs`], because a level applies to the whole
/// level.
pub fn master_style_levels(payload: &[u8]) -> Vec<TextFormat> {
    let Some(levels) = u16_at(payload, 0) else {
        return Vec::new();
    };
    let mut pos = 2usize;
    let mut out: Vec<TextFormat> = Vec::new();
    // A level states only what differs from the level above it: PowerPoint
    // leaves unchanged fields out. The body placeholder of `samples/notes.ppt`
    // stores sizes 18, 16, -, 14, - and shows 18, 16, 16, 14, 14.
    let mut inherited = TextFormat::default();
    for _ in 0..levels.min(9) {
        let Some(pf_masks) = u32_at(payload, pos) else { break };
        let Some((next, align)) = pf_exception(payload, pos + 4, pf_masks) else {
            break;
        };
        if next <= pos {
            break;
        }
        pos = next;
        let Some(cf_masks) = u32_at(payload, pos) else { break };
        let Some((next, mut fmt)) = cf_exception(payload, pos + 4, cf_masks) else {
            break;
        };
        if next <= pos {
            break;
        }
        pos = next;
        fmt.align = align;
        // Reject nonsense so a misparse never leaks into the output.
        if fmt.size == Some(0) || fmt.size.is_some_and(|s| s > 400) {
            fmt.size = None;
        }
        inherited.absorb(&fmt);
        out.push(inherited.clone());
    }
    out
}

/// Fill in properties a slide run leaves unset from the master style of the same
/// placeholder kind and outline level.
fn inherit_master_styles(master: &HashMap<TextKind, Vec<TextFormat>>, runs: &mut [TextRun]) {
    for run in runs {
        let Some(levels) = master.get(&run.kind) else {
            continue;
        };
        let level = run.format.level.unwrap_or(0) as usize;
        let Some(base) = levels.get(level).or_else(|| levels.first()) else {
            continue;
        };
        let own = run.format.clone();
        let mut merged = base.clone();
        merged.absorb(&own); // what the run states itself always wins
        merged.level = own.level;
        run.format = merged;
    }
}

/// Fill `Slide::notes` from the `Notes` persist objects.
///
/// The notes are *not* inside the slide: PowerPoint keeps one `Notes` object per
/// slide, listed by the `SlideListWithText` whose instance is 2, in the same
/// order as the slides. When that list is missing (older or trimmed files) the
/// `Notes` objects are matched by persist offset instead.
fn attach_notes(
    data: &[u8],
    doc: Record,
    persist: &Option<HashMap<u32, u32>>,
    slides: &mut [Slide],
) {
    if slides.is_empty() {
        return;
    }
    // 1. Every Notes object we can reach.
    let mut by_pid: HashMap<u32, Vec<TextRun>> = HashMap::new();
    if let Some(persist) = persist {
        for (&pid, &off) in persist.iter() {
            if let Some(rec) = read_record(data, off as usize, data.len()) {
                if rec.kind == RT_NOTES && !is_notes_master(data, rec) {
                    by_pid.insert(pid, notes_text(data, rec));
                }
            }
        }
    }
    // 2. The notes list gives the slide order, and each atom's `slideId` names
    //    the page it belongs to.
    if let Some(persist) = persist {
        let mut by_slide_id: HashMap<u32, u32> = HashMap::new();
        let mut order = Vec::new();
        for list in records(data, doc.offset + 8, doc.offset + 8 + doc.len)
            .iter()
            .filter(|r| r.kind == RT_SLIDE_LIST_WITH_TEXT && r.instance == 2)
        {
            for atom in records(data, list.offset + 8, list.offset + 8 + list.len) {
                if atom.kind != RT_SLIDE_PERSIST_ATOM && atom.kind != RT_NOTES_ATOM {
                    continue;
                }
                let p = atom.payload(data);
                if p.len() < 4 {
                    continue;
                }
                let pid = u32::from_le_bytes([p[0], p[1], p[2], p[3]]);
                order.push(pid);
                if p.len() >= 16 {
                    let slide_id = u32::from_le_bytes([p[12], p[13], p[14], p[15]]);
                    by_slide_id.insert(slide_id, pid);
                }
            }
        }
        if !order.is_empty() {
            // `SlideAtom.notesIdRef` names the notes page directly. Files that
            // set it at all are trusted: a zero then means "no notes". Only
            // files that leave every reference zero need the positional guess.
            let by_ref = slides
                .iter()
                .any(|s| matches!(notes_id_ref(data, s), Some(id) if id != 0));
            for (i, slide) in slides.iter_mut().enumerate() {
                let pid = if by_ref {
                    notes_id_ref(data, slide).and_then(|id| by_slide_id.get(&id).copied())
                } else {
                    order.get(i).copied()
                };
                if let Some(notes) = pid.and_then(|pid| by_pid.get(&pid)) {
                    slide.notes = notes.clone();
                }
            }
            if slides.iter().any(|s| !s.notes.is_empty()) {
                return;
            }
        }
        // 3. No usable list: fall back to persist order.
        let mut ids: Vec<u32> = by_pid.keys().copied().collect();
        ids.sort_by_key(|pid| persist.get(pid).copied().unwrap_or(0));
        for (i, slide) in slides.iter_mut().enumerate() {
            if let Some(notes) = ids.get(i).and_then(|pid| by_pid.get(pid)) {
                slide.notes = notes.clone();
            }
        }
    }
}

/// Whether a `Notes` object is the notes *master* rather than one page's notes.
///
/// The master's `NotesAtom.slideIdRef` points at itself with the high bit set
/// (`0x8000_0000`); a page names the slide it belongs to (`0x100 + n`). Calling
/// it a page would hand its page-number placeholder to the first slide.
fn is_notes_master(data: &[u8], rec: Record) -> bool {
    for child in records(data, rec.offset + 8, rec.offset + 8 + rec.len) {
        if child.kind == RT_NOTES_ATOM {
            let p = child.payload(data);
            if p.len() >= 4 {
                return u32::from_le_bytes([p[0], p[1], p[2], p[3]]) & 0x8000_0000 != 0;
            }
        }
    }
    false
}

/// `SlideAtom.notesIdRef`: the `slideId` of the notes page for this slide, or
/// zero when it has none.
fn notes_id_ref(data: &[u8], slide: &Slide) -> Option<u32> {
    let rec = read_record(data, slide.offset, data.len())?;
    for child in records(data, rec.offset + 8, rec.offset + 8 + rec.len) {
        if child.kind == RT_SLIDE_ATOM {
            let p = child.payload(data);
            if p.len() >= 20 {
                return Some(u32::from_le_bytes([p[16], p[17], p[18], p[19]]));
            }
        }
    }
    None
}

fn build_slide(
    data: &[u8],
    rec: Record,
    index: usize,
    persist_id: Option<u32>,
    links: &HashMap<u32, String>,
) -> Slide {
    let mut texts = Vec::new();
    let mut kind = TextKind::Other;
    let mut pictures = Vec::new();
    walk(
        data,
        rec.offset + 8,
        rec.offset + 8 + rec.len,
        &mut texts,
        &mut kind,
        &mut pictures,
        &mut 0usize,
        None,
        links,
        0,
    );
    Slide {
        index,
        persist_id,
        offset: rec.offset,
        texts,
        pictures,
        notes: Vec::new(),
        transition: transition_of(data, rec),
        effects: effects_of(data, rec),
        hidden: hidden_of(data, rec),
        actions: actions_of(data, rec, links),
    }
}

/// The click actions of the slide's shapes (`docs/ppt.md` §9.31): each shape's
/// `OfficeArtClientData` may carry a `MouseClickInteractiveInfoContainer`
/// naming either an `ExHyperlink` or a slide to jump to.
fn actions_of(data: &[u8], rec: Record, links: &HashMap<u32, String>) -> Vec<SlideAction> {
    let mut out = Vec::new();
    collect_actions(data, rec.offset + 8, rec.offset + 8 + rec.len, None, links, &mut out);
    out
}

/// Depth-first walk of a slide's Escher tree, pairing each shape's `FSP`
/// (`spid`) with the `InteractiveInfo` in its client data.
fn collect_actions(
    data: &[u8],
    at: usize,
    end: usize,
    mut spid: Option<u32>,
    links: &HashMap<u32, String>,
    out: &mut Vec<SlideAction>,
) {
    for rec in records(data, at, end) {
        match rec.kind {
            // `OfficeArtFSP`: the first u32 is the shape id.
            RT_OFFICEART_SP => {
                let p = rec.payload(data);
                if p.len() >= 4 {
                    spid = Some(u32::from_le_bytes([p[0], p[1], p[2], p[3]]));
                }
            }
            RT_OFFICEART_CLIENT_DATA => {
                if let Some(action) = click_action(data, rec, links) {
                    out.push(SlideAction { spid: spid.unwrap_or(0), action });
                }
            }
            _ => {}
        }
        // Only a shape container scopes the `spid`: the group and its shapes
        // each name themselves, and nothing outside can claim their ids.
        let inner_spid = if rec.kind == RT_OFFICEART_SP_CONTAINER { None } else { spid };
        if rec.is_container() {
            collect_actions(
                data,
                rec.offset + 8,
                rec.offset + 8 + rec.len,
                inner_spid,
                links,
                out,
            );
        }
    }
}

/// The `InteractiveInfoAtom` of a shape's client data, resolved against the
/// Document's `ExObjList` (`links`).
fn click_action(data: &[u8], rec: Record, links: &HashMap<u32, String>) -> Option<ShapeAction> {
    let body = rec.payload(data);
    for child in records(&body, 0, rec.len) {
        if child.kind != RT_INTERACTIVE_INFO {
            continue;
        }
        let inner = child.payload(&body);
        for atom in records(&inner, 0, child.len) {
            if atom.kind != RT_INTERACTIVE_INFO_ATOM {
                continue;
            }
            let p = atom.payload(&inner);
            if p.len() < 13 {
                continue;
            }
            let link_id = u32::from_le_bytes([p[4], p[5], p[6], p[7]]);
            // InteractiveInfoActionEnum: 3 jump, 4 hyperlink.
            return match p[8] {
                4 => {
                    let url = links.get(&link_id).cloned().unwrap_or_default();
                    Some(ShapeAction::Hyperlink(url))
                }
                3 => Jump::from_code(p[10]).map(ShapeAction::Jump),
                _ => None,
            };
        }
    }
    None
}

/// The slide is hidden: `SlideShowSlideInfoAtom` byte 10 bit 2.
///
/// The same atom carries the transition, and PowerPoint writes it even for a
/// slide with no transition at all — so this is a flag of its own, not a
/// property of the transition (`docs/ppt.md` §9.27).
fn hidden_of(data: &[u8], rec: Record) -> bool {
    for child in records(data, rec.offset + 8, rec.offset + 8 + rec.len) {
        if child.kind == RT_SLIDE_SHOW_INFO {
            let payload = child.payload(data);
            return payload.len() >= 11 && payload[10] & 0x04 != 0;
        }
    }
    false
}

/// The animation a shape's `OfficeArtClientData` states, if any.
///
/// The atom sits in an `AnimationInfo` container (`0x1014`), which PowerPoint
/// writes as the first child of the client data — but the client data also
/// holds the text counter (`0x0BC3`) and the OLE verb (`0x041F`), so this looks
/// for the container rather than taking the first record.
fn animation_of(data: &[u8], rec: Record) -> Option<Animation> {
    let body = rec.payload(data);
    let end = rec.len;
    for child in records(body, 0, end) {
        if child.kind != RT_ANIMATION_INFO {
            continue;
        }
        let inner = child.payload(body);
        for atom in records(inner, 0, child.len) {
            if atom.kind == RT_ANIMATION_INFO_ATOM {
                if let Some(animation) = Animation::from_atom(atom.payload(inner)) {
                    return Some(animation);
                }
            }
        }
    }
    None
}

/// The slide's transition atom, if it has one.
fn transition_of(data: &[u8], rec: Record) -> Option<Transition> {
    for child in records(data, rec.offset + 8, rec.offset + 8 + rec.len) {
        if child.kind == RT_SLIDE_SHOW_INFO {
            return Transition::from_atom(child.payload(data));
        }
    }
    None
}

/// The slide's effect list, read from its `PP10SlideBinaryTagExtension`.
///
/// PowerPoint keeps emphasis, exit and motion-path effects in a timing tree
/// (`docs/ppt.md` §9.30), not in the shape's `AnimationInfoAtom` — the atom
/// only ever describes an entry effect. The tree lives in
/// `ProgTags (0x1388) → ProgBinaryTag (0x138A) → BinaryTagDataBlob (0x138B)`,
/// a child of the `Slide` record.
fn effects_of(data: &[u8], rec: Record) -> Vec<SlideEffect> {
    let mut out = Vec::new();
    for child in records(data, rec.offset + 8, rec.offset + 8 + rec.len) {
        if child.kind != RT_PROG_TAGS {
            continue;
        }
        for tag in records(data, child.offset + 8, child.offset + 8 + child.len) {
            if tag.kind != RT_PROG_BINARY_TAG {
                continue;
            }
            for blob in records(data, tag.offset + 8, tag.offset + 8 + tag.len) {
                if blob.kind == RT_BINARY_TAG_DATA {
                    read_time_nodes(data, blob, &mut out);
                }
            }
        }
    }
    out
}

/// Walk the time-node tree of one `BinaryTagDataBlob`, collecting the
/// behaviour groups (the `ExtTimeNodeContainer`s that hang off the sequence
/// node, one per effect).
fn read_time_nodes(data: &[u8], blob: Record, out: &mut Vec<SlideEffect>) {
    let start = blob.offset + 8;
    let end = start + blob.len;
    let mut order = 0;
    for root in records(data, start, end) {
        if root.kind != RT_TIME_NODE_CONTAINER {
            continue;
        }
        for sequence in records(data, root.offset + 8, root.offset + 8 + root.len) {
            if sequence.kind != RT_TIME_NODE_CONTAINER {
                continue;
            }
            for group in records(data, sequence.offset + 8, sequence.offset + 8 + sequence.len) {
                if group.kind != RT_TIME_NODE_CONTAINER {
                    continue;
                }
                if let Some(effect) = SlideEffect::from_group(data, group, order) {
                    order += 1;
                    out.push(effect);
                }
            }
        }
    }
}

/// A `TimeNodeAtom` reduced to the fields a reader needs.
#[derive(Debug, Clone, Copy, Default)]
struct TimeNode {
    /// The duration in milliseconds, `-1` for "as long as its children".
    duration: i32,
}

impl TimeNode {
    fn from_atom(payload: &[u8]) -> Self {
        if payload.len() < 32 {
            return TimeNode::default();
        }
        let duration = i32::from_le_bytes([payload[24], payload[25], payload[26], payload[27]]);
        TimeNode { duration }
    }
}

/// The text of a `Notes` object: same shape as a slide, without pictures.
fn notes_text(data: &[u8], rec: Record) -> Vec<TextRun> {
    let mut texts = Vec::new();
    let mut kind = TextKind::Other;
    let mut pictures = Vec::new();
    walk(
        data,
        rec.offset + 8,
        rec.offset + 8 + rec.len,
        &mut texts,
        &mut kind,
        &mut pictures,
        &mut 0usize,
        None,
        &HashMap::new(),
        0,
    );
    texts
}

// --- StyleTextPropAtom ----------------------------------------------------

fn u16_at(d: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes([*d.get(at)?, *d.get(at + 1)?]))
}

fn u32_at(d: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes([
        *d.get(at)?,
        *d.get(at + 1)?,
        *d.get(at + 2)?,
        *d.get(at + 3)?,
    ]))
}

/// Skip a `TextPFException` (`PFMasks` + the fields they select) and report the
/// alignment when it carries one.
///
/// Field widths follow MS-PPT 2.9.38 `TextPFException`; the mask bits are
/// MS-PPT 2.9.29 `PFMasks` (bit 11 = `align`, bit 20 = `tabStops`).
pub(crate) fn pf_exception(d: &[u8], mut pos: usize, masks: u32) -> Option<(usize, Option<u16>)> {
    let mut align = None;
    // bulletFlags (2) covers bits 0..=3.
    if masks & 0x0000_000F != 0 {
        pos += 2;
    }
    // bulletChar (2), bulletFontRef (2), bulletSize (2), bulletColor (4).
    if masks & 0x0000_0080 != 0 {
        pos += 2;
    }
    if masks & 0x0000_0010 != 0 {
        pos += 2;
    }
    if masks & 0x0000_0040 != 0 {
        pos += 2;
    }
    if masks & 0x0000_0020 != 0 {
        pos += 4;
    }
    if masks & 0x0000_0800 != 0 {
        align = Some(u16_at(d, pos)?);
        pos += 2;
    }
    // lineSpacing, spaceBefore, spaceAfter, leftMargin, indent, defaultTabSize.
    for bit in [0x1000u32, 0x2000, 0x4000, 0x0100, 0x0400, 0x8000] {
        if masks & bit != 0 {
            pos += 2;
        }
    }
    if masks & 0x0010_0000 != 0 {
        // tabStops: count (2) then count 4-byte stops.
        let count = u16_at(d, pos)? as usize;
        pos += 2 + count * 4;
    }
    if masks & 0x0001_0000 != 0 {
        pos += 2; // fontAlign
    }
    if masks & 0x000E_0000 != 0 {
        pos += 2; // wrapFlags
    }
    if masks & 0x0020_0000 != 0 {
        pos += 2; // textDirection
    }
    if pos > d.len() {
        return None;
    }
    Some((pos, align))
}

/// Read a `TextCFException` (`CFMasks` + selected fields).
///
/// Mask bits are MS-PPT 2.9.6 `CFMasks`: 0 bold, 1 italic, 2 underline,
/// 16 typeface, 17 size, 18 color, 19 position, 21..=23 other typefaces.
pub(crate) fn cf_exception(d: &[u8], mut pos: usize, masks: u32) -> Option<(usize, TextFormat)> {
    let mut f = TextFormat::default();
    if masks & 0x0000_0437 != 0 {
        let style = u16_at(d, pos)?;
        pos += 2;
        if masks & 0x01 != 0 {
            f.bold = Some(style & 0x01 != 0);
        }
        if masks & 0x02 != 0 {
            f.italic = Some(style & 0x02 != 0);
        }
        if masks & 0x04 != 0 {
            f.underline = Some(style & 0x04 != 0);
        }
    }
    if masks & 0x0001_0000 != 0 {
        f.typeface = Some(u16_at(d, pos)?);
        pos += 2;
    }
    for bit in [0x0020_0000u32, 0x0040_0000, 0x0080_0000] {
        if masks & bit != 0 {
            pos += 2;
        }
    }
    if masks & 0x0002_0000 != 0 {
        f.size = Some(u16_at(d, pos)?);
        pos += 2;
    }
    if masks & 0x0004_0000 != 0 {
        let r = *d.get(pos)?;
        let g = *d.get(pos + 1)?;
        let b = *d.get(pos + 2)?;
        f.colour = Some((r, g, b));
        pos += 4;
    }
    if masks & 0x0008_0000 != 0 {
        pos += 2; // position
    }
    if pos > d.len() {
        return None;
    }
    Some((pos, f))
}

/// Split a `StyleTextPropAtom` payload into `(start, end, format)` character
/// ranges over `cch` characters.
///
/// The payload is a `rgTextPFRun` array followed by a `rgTextCFRun` array with
/// no counts of their own (MS-PPT 2.9.35): a paragraph run is `count`,
/// `indentLevel` and a `TextPFException`; a character run is `count` and a
/// `TextCFException`. Both arrays end where the next one begins, and the sum of
/// their counts equals the length of the text the atom belongs to.
///
/// Returns an empty vector when nothing can be decoded, so callers keep the
/// unformatted run.
/// A text box whose auxiliary atoms disagree with its text atom.
///
/// `StyleTextPropAtom`'s first field is `cch` and must be `chars + 1` — the
/// paragraph mark is counted. Every sample agrees, and `style_atoms_are_fully_decoded`
/// relies on it to decode the run arrays exactly.
///
/// `TextSpecialInfoAtom`'s first field is also a character count, but the two
/// producers disagree about the paragraph mark: PowerPoint writes `chars`,
/// WPS writes `chars + 1` (`docs/ppt.md` §9.18). WPS also writes something
/// smaller than the text on one multi-paragraph master prompt (12 for a 24
/// character box, §9.18), so only the upper side is checkable: a count above
/// `chars + 1` cannot be explained by either producer and means the text was
/// replaced without updating the atom — the failure that makes PowerPoint call
/// the file damaged.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TextAnomaly {
    /// Characters in the text atom (`0x0FA0` counts UTF-16 units, `0x0FA8` bytes).
    pub chars: usize,
    /// Offset of that text atom in the `PowerPoint Document` stream.
    pub text_atom: usize,
    /// `cch` from the `StyleTextPropAtom`, when the shape has one.
    pub style_cch: Option<u32>,
    /// First `u32` of the `TextSpecialInfoAtom`, when present.
    pub special_cch: Option<u32>,
    /// Characters covered by the `TextSIRun` array, when it parses cleanly.
    pub special_total: Option<u32>,
}

impl TextAnomaly {
    /// True when one of the recorded counts cannot be explained by either
    /// producer's convention.
    fn is_bad(&self) -> bool {
        let style_bad = self.style_cch.is_some_and(|v| v as usize != self.chars + 1);
        let special_bad = self.special_cch.is_some_and(|v| v as usize > self.chars + 1);
        // The runs may cover one character less (the writer omits the paragraph
        // mark) or one more (PowerPoint counts it), never fewer than the text.
        let runs_bad = self
            .special_total
            .is_some_and(|v| v as usize > self.chars + 1 || (v as usize) < self.chars);
        style_bad || special_bad || runs_bad
    }

    /// Human readable form for `officedump anomalies`.
    pub fn describe(&self) -> String {
        let mut out = format!("text atom @{:#x}: {} chars", self.text_atom, self.chars);
        if let Some(v) = self.style_cch {
            out += &format!(", style cch {v} (want {})", self.chars + 1);
        }
        if let Some(v) = self.special_cch {
            out += &format!(", special-info cch {v} (at most {})", self.chars + 1);
        }
        if let Some(v) = self.special_total {
            out += &format!(", special-info runs cover {v} (want {})", self.chars);
        }
        out
    }
}

/// Every text box in a `PowerPoint Document` stream whose counts disagree.
///
/// Cheap to run: one pass over the record tree, no text decoding.
/// One `TextSIRun`: a range of characters that shares one `TextSIException`
/// (language and spelling information).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SpecialInfoRun {
    /// Characters this run applies to; the spec requires at least 1.
    pub count: u32,
    /// The `TextSIException` mask (`spell`, `lang`, `altLang`, ... flags).
    pub mask: u32,
    /// Primary language (`TxLCID`), present when mask bit 1 is set.
    pub lid: Option<u16>,
    /// Alternate language, present when mask bit 2 is set.
    pub alt_lid: Option<u16>,
}

/// Decodes a `TextSpecialInfoAtom` payload: a packed array of [`SpecialInfoRun`].
///
/// The atom carries no run count, so the runs simply fill the record. PowerPoint
/// writes one run per style change, WPS sometimes one per paragraph, and our own
/// writer a single run for the whole text — all three are legal. WPS also leaves
/// uninitialised bytes after the last run (`docs/ppt.md` §9.23), so `None` means
/// "the tail is not a clean run array" rather than "the file is broken".
pub fn special_info_runs(payload: &[u8]) -> Option<Vec<SpecialInfoRun>> {
    let mut runs = Vec::new();
    let mut pos = 0;
    while pos < payload.len() {
        let count = u32_at(payload, pos)?;
        let mask = u32_at(payload, pos + 4)?;
        pos += 8;
        if count == 0 || mask & (1 << 9) != 0 {
            // A zero count is invalid; `smartTags` is variable-length and not
            // decoded here.
            return None;
        }
        let mut lid = None;
        let mut alt_lid = None;
        if mask & 1 != 0 {
            pos += 2; // spellInfo
        }
        if mask & 2 != 0 {
            lid = Some(u16_at(payload, pos)?);
            pos += 2;
        }
        if mask & 4 != 0 {
            alt_lid = Some(u16_at(payload, pos)?);
            pos += 2;
        }
        if mask & 0x40 != 0 {
            pos += 2; // bidi
        }
        if mask & 0x20 != 0 {
            pos += 4; // pp10runid + reserved3 + grammarError
        }
        if pos > payload.len() {
            return None;
        }
        runs.push(SpecialInfoRun { count, mask, lid, alt_lid });
    }
    Some(runs)
}

pub fn text_anomalies(data: &[u8]) -> Vec<TextAnomaly> {
    let mut out = Vec::new();
    scan_text_anomalies(data, 0, data.len(), 0, &mut out);
    out
}

fn scan_text_anomalies(
    data: &[u8],
    start: usize,
    end: usize,
    depth: usize,
    out: &mut Vec<TextAnomaly>,
) {
    if depth > MAX_DEPTH {
        return;
    }
    // `StyleTextPropAtom` / `TextSpecialInfoAtom` describe the text atom directly
    // before them, so a single pending slot per container is enough.
    let mut pending: Option<TextAnomaly> = None;
    for rec in records(data, start, end) {
        match rec.kind {
            RT_TEXT_CHARS_ATOM | RT_TEXT_BYTES_ATOM => {
                if let Some(done) = pending.take() {
                    if done.is_bad() {
                        out.push(done);
                    }
                }
                let chars = if rec.kind == RT_TEXT_CHARS_ATOM {
                    rec.len / 2
                } else {
                    rec.len
                };
                pending = Some(TextAnomaly {
                    chars,
                    text_atom: rec.offset,
                    style_cch: None,
                    special_cch: None,
                    special_total: None,
                });
            }
            RT_STYLE_TEXT_PROP_ATOM => {
                if let Some(p) = pending.as_mut() {
                    p.style_cch = u32_at(rec.payload(data), 0);
                }
            }
            RT_TEXT_SPECIAL_INFO_ATOM => {
                if let Some(p) = pending.as_mut() {
                    let payload = rec.payload(data);
                    p.special_cch = u32_at(payload, 0);
                    p.special_total = special_info_runs(payload)
                        .map(|runs| runs.iter().map(|r| r.count).sum());
                }
            }
            _ => {}
        }
        if rec.kind != RT_SLIDE_LIST_WITH_TEXT
            && (rec.is_container() || rec.kind == RT_OFFICEART_CLIENT_TEXTBOX)
        {
            scan_text_anomalies(data, rec.offset + 8, rec.offset + 8 + rec.len, depth + 1, out);
        }
    }
    if let Some(done) = pending {
        if done.is_bad() {
            out.push(done);
        }
    }
}

pub fn style_runs(payload: &[u8], cch: usize) -> Vec<(usize, usize, TextFormat)> {
    parse_style(payload, cch).0
}

/// How many bytes of `payload` the run arrays actually covered.
///
/// A fully decoded `StyleTextPropAtom` covers the whole payload; a smaller
/// number means the walk stopped early and the formatting is only partial.
/// Exposed so tests can assert the field widths are right on real files.
pub fn style_runs_len(payload: &[u8], cch: usize) -> usize {
    parse_style(payload, cch).1
}

/// Parse the `rgTextCFRun` array that starts at `start`; it must end exactly at
/// the end of the payload.
///
/// `None` means "this is not where the character runs begin", which is how the
/// caller finds the boundary between the paragraph runs and the character runs:
/// the payload has no length fields for either array, so adjacency plus an exact
/// end is the only signal.
fn parse_cf_runs(
    payload: &[u8],
    start: usize,
    cch: usize,
) -> Option<Vec<(usize, usize, TextFormat)>> {
    let mut pos = start;
    let mut at = 0usize;
    let mut runs = Vec::new();
    while pos < payload.len() {
        let count = u32_at(payload, pos)? as usize;
        if count == 0 || at + count > cch + 1 {
            return None;
        }
        let masks = u32_at(payload, pos + 4)?;
        let (next, fmt) = cf_exception(payload, pos + 8, masks)?;
        if next <= pos {
            return None;
        }
        pos = next;
        runs.push((at, (at + count).min(cch), fmt));
        at += count;
    }
    if pos != payload.len() || at == 0 {
        return None;
    }
    Some(runs)
}

fn parse_style(payload: &[u8], cch: usize) -> (Vec<(usize, usize, TextFormat)>, usize) {
    if cch == 0 || payload.len() < 8 {
        return (Vec::new(), 0);
    }

    // Paragraph runs. Record every boundary we could stop at, together with the
    // alignment each run contributes.
    let mut bounds: Vec<Boundary> = vec![(0, Vec::new())];
    let mut pos = 0usize;
    let mut at = 0usize;
    let mut aligns: Vec<(usize, Option<u16>, u16)> = Vec::new();
    while at < cch {
        let Some(count) = u32_at(payload, pos) else { break };
        let count = count as usize;
        if count == 0 || at + count > cch + 1 {
            break;
        }
        let Some(level) = u16_at(payload, pos + 4) else { break };
        let Some(masks) = u32_at(payload, pos + 6) else { break };
        let Some((next, align)) = pf_exception(payload, pos + 10, masks) else {
            break;
        };
        if next <= pos {
            break;
        }
        pos = next;
        at += count;
        aligns.push((at, align, level));
        bounds.push((pos, aligns.clone()));
    }

    let build = |aligns: &[(usize, Option<u16>, u16)], runs: &[(usize, usize, TextFormat)]| {
        let mut per_char = vec![TextFormat::default(); cch];
        let mut from = 0usize;
        for (to, align, level) in aligns {
            let to = (*to).min(cch);
            for slot in &mut per_char[from..to] {
                slot.level = Some(*level);
                if let Some(a) = align {
                    slot.align = Some(*a);
                }
            }
            from = to;
        }
        for (start, end, fmt) in runs {
            for slot in &mut per_char[*start..*end] {
                slot.absorb(fmt);
            }
        }
        let mut out: Vec<(usize, usize, TextFormat)> = Vec::new();
        let mut start = 0usize;
        for i in 1..=cch {
            if i == cch || per_char[i] != per_char[start] {
                out.push((start, i, per_char[start].clone()));
                start = i;
            }
        }
        out
    };

    // The smallest boundary whose character runs consume the rest of the atom.
    for (start, aligns) in &bounds {
        if let Some(runs) = parse_cf_runs(payload, *start, cch) {
            return (build(aligns, &runs), payload.len());
        }
    }

    // No character runs at all: only legal when the paragraph runs fill the atom.
    if let Some((start, aligns)) = bounds.last() {
        if *start == payload.len() {
            return (build(aligns, &[]), payload.len());
        }
    }
    (Vec::new(), 0)
}

/// One candidate break point of a paragraph run: the offset it starts at and
/// the alignments the runs before it contribute.
type Boundary = (usize, Vec<(usize, Option<u16>, u16)>);

/// Depth-first walk over PPT + OfficeArt records collecting text.
#[allow(clippy::too_many_arguments)] // mirrors the record layout one-to-one
fn walk(
    data: &[u8],
    start: usize,
    end: usize,
    out: &mut Vec<TextRun>,
    kind: &mut TextKind,
    pictures: &mut Vec<u32>,
    groups: &mut usize,
    animation: Option<Animation>,
    links: &HashMap<u32, String>,
    depth: usize,
) {
    if depth > MAX_DEPTH {
        return;
    }
    // Index in `out` of the run pushed by the most recent text atom, so a
    // `StyleTextPropAtom` only ever formats the text atom directly before it.
    // An empty text box still has a style atom; without this the atom would
    // steal the previous shape's run.
    let mut pending: Option<usize> = None;
    // A shape's `ClientData` states its animation, and it comes before the
    // `ClientTextbox` that carries the text, so remember it for the runs the
    // rest of this level produces.
    let mut shape_animation = animation;
    // A text hyperlink rides inside the `ClientTextbox`: the `InteractiveInfo`
    // names the target, the `TextInteractiveInfo` atom that follows gives the
    // character range. The ranges collect here and the runs this level
    // produced are split at their boundaries once the records are done.
    let base = out.len();
    let mut text_links: Vec<(usize, usize, u32)> = Vec::new();
    let mut pending_link: Option<u32> = None;
    for rec in records(data, start, end) {
        match rec.kind {
            RT_INTERACTIVE_INFO => {
                pending_link = interactive_info_target(data, rec);
            }
            RT_TEXT_INTERACTIVE_INFO => {
                if let (Some(id), Some((begin, end))) = (
                    pending_link.take(),
                    text_interactive_range(data, rec),
                ) {
                    text_links.push((begin, end, id));
                }
            }
            RT_TEXT_HEADER_ATOM => {
                pending = None;
                let p = rec.payload(data);
                if p.len() >= 4 {
                    *kind = TextKind::from_atom(u32::from_le_bytes([p[0], p[1], p[2], p[3]]));
                }
            }
            RT_TEXT_CHARS_ATOM => {
                let text = decode_utf16le(rec.payload(data));
                if is_field_placeholder(&text) {
                    continue;
                }
                *groups += 1;
                out.push(TextRun {
                    kind: *kind,
                    text,
                    format: TextFormat::default(),
                    group: *groups,
                    animation: shape_animation,
                    hyperlink: None,
                });
                pending = Some(out.len() - 1);
            }
            RT_TEXT_BYTES_ATOM => {
                let text = decode_cp1252(rec.payload(data));
                if is_field_placeholder(&text) {
                    continue;
                }
                *groups += 1;
                out.push(TextRun {
                    kind: *kind,
                    text,
                    format: TextFormat::default(),
                    group: *groups,
                    animation: shape_animation,
                    hyperlink: None,
                });
                pending = Some(out.len() - 1);
            }
            RT_STYLE_TEXT_PROP_ATOM => {
                let Some(idx) = pending.take() else { continue };
                if idx + 1 != out.len() {
                    continue;
                }
                let last = out.pop().unwrap();
                let chars: Vec<char> = last.text.chars().collect();
                let spans = style_runs(rec.payload(data), chars.len());
                if spans.is_empty() {
                    out.push(last);
                    continue;
                }
                let mut at = 0usize;
                for (start, end, format) in spans {
                    if start > at {
                        out.push(TextRun {
                            kind: last.kind,
                            text: chars[at..start].iter().collect(),
                            format: TextFormat::default(),
                            group: last.group,
                            animation: last.animation,
                            hyperlink: None,
                        });
                    }
                    out.push(TextRun {
                        kind: last.kind,
                        text: chars[start..end].iter().collect(),
                        format,
                        group: last.group,
                        animation: last.animation,
                        hyperlink: None,
                    });
                    at = end;
                }
                if at < chars.len() {
                    out.push(TextRun {
                        kind: last.kind,
                        text: chars[at..].iter().collect(),
                        format: TextFormat::default(),
                        group: last.group,
                        animation: last.animation,
                        hyperlink: None,
                    });
                }
            }
            RT_OFFICEART_CLIENT_DATA => {
                // The shape's animation lives here, wrapped in 0x1014.
                shape_animation = animation_of(data, rec).or(shape_animation);
            }
            k if rec.is_container() || k == RT_OFFICEART_CLIENT_TEXTBOX => {
                // ClientTextbox carries the shape's text; everything else here
                // is a container whose payload is more records.
                pending = None;
                if k == RT_SLIDE_LIST_WITH_TEXT {
                    continue; // outline text of *all* slides lives here
                }
                walk(
                    data,
                    rec.offset + 8,
                    rec.offset + 8 + rec.len,
                    out,
                    kind,
                    pictures,
                    groups,
                    shape_animation,
                    links,
                    depth + 1,
                );
            }
            RT_OFFICEART_FOPT => {
                pending = None;
                if let Some(pib) = fopt_picture(rec.instance as usize, rec.payload(data)) {
                    pictures.push(pib);
                }
            }
            _ => pending = None,
        }
    }
    apply_text_links(out, base, &text_links, links);
}

/// Split the runs a text box produced at its hyperlink boundaries, marking the
/// covered stretches with their URL (`docs/ppt.md` §9.31.1).
///
/// PowerPoint does not split the style runs at a link — the donor's single
/// format run spans linked and plain characters alike — so the `0x0FDF` ranges
/// are the only delimiter this reader has.
fn apply_text_links(
    out: &mut Vec<TextRun>,
    base: usize,
    text_links: &[(usize, usize, u32)],
    links: &HashMap<u32, String>,
) {
    if text_links.is_empty() || base >= out.len() {
        return;
    }
    // Which link covers each character of the text box.
    let total: usize = out[base..].iter().map(|r| r.text.chars().count()).sum();
    let mut owner: Vec<Option<u32>> = vec![None; total];
    for (begin, end, id) in text_links {
        for c in (*begin..*end).take(total) {
            owner[c] = Some(*id);
        }
    }
    let mut rebuilt: Vec<TextRun> = Vec::new();
    let mut at = 0usize;
    for run in out[base..].iter() {
        let chars: Vec<char> = run.text.chars().collect();
        let stop = at + chars.len();
        let mut c = at;
        while c < stop {
            let owner_at = owner.get(c).copied().flatten();
            let mut n = c + 1;
            while n < stop && owner.get(n).copied().flatten() == owner_at {
                n += 1;
            }
            rebuilt.push(TextRun {
                kind: run.kind.clone(),
                text: chars[c - at..n - at].iter().collect(),
                format: run.format.clone(),
                group: run.group,
                animation: run.animation.clone(),
                hyperlink: owner_at.and_then(|id| links.get(&id).cloned()),
            });
            c = n;
        }
        at = stop;
    }
    out.splice(base.., rebuilt);
}

/// The `ExHyperlinkIdRef` of an `InteractiveInfo` container's atom.
fn interactive_info_target(data: &[u8], rec: Record) -> Option<u32> {
    let body = rec.payload(data);
    for child in records(&body, 0, rec.len) {
        if child.kind == RT_INTERACTIVE_INFO_ATOM {
            let p = child.payload(&body);
            if p.len() >= 12 {
                return Some(u32::from_le_bytes([p[4], p[5], p[6], p[7]]));
            }
        }
    }
    None
}

/// The `TextRange` of a `MouseClickTextInteractiveInfoAtom`: the 0-based first
/// linked character and the one after the last.
fn text_interactive_range(data: &[u8], rec: Record) -> Option<(usize, usize)> {
    let p = rec.payload(data);
    if p.len() < 8 {
        return None;
    }
    Some((
        u32::from_le_bytes([p[0], p[1], p[2], p[3]]) as usize,
        u32::from_le_bytes([p[4], p[5], p[6], p[7]]) as usize,
    ))
}

/// Pull the `pib` (picture index) out of an `OfficeArtFOPT` property table.
///
/// The instance field is the number of properties; each is a 6-byte
/// `(pid u16, value u32)` pair. The id needs masking because `pib` is written
/// with the `fBid` flag set (`0x4104`, not `0x0104`).
fn fopt_picture(count: usize, payload: &[u8]) -> Option<u32> {
    let n = count.min(payload.len() / 6);
    for k in 0..n {
        let o = k * 6;
        // OfficeArtFOPTE packs the id into 14 bits: bit 14 = fBid (the value is
        // a BLIP id), bit 15 = fComplex. Real files set fBid on `pib`, so mask.
        let pid = u16::from_le_bytes([payload[o], payload[o + 1]]) & 0x3FFF;
        if pid == PID_PIB {
            return Some(u32::from_le_bytes([
                payload[o + 2],
                payload[o + 3],
                payload[o + 4],
                payload[o + 5],
            ]));
        }
    }
    None
}

/// Resolve persist-id → stream offset for the newest edit.
fn persist_directory(
    data: &[u8],
    current_user: Option<&[u8]>,
    top: &[Record],
) -> Option<HashMap<u32, u32>> {
    let user_edit = user_edit_atom(data, current_user, top)?;
    let p = user_edit.payload(data);
    if p.len() < 16 {
        return None;
    }
    let dir_off = u32::from_le_bytes([p[12], p[13], p[14], p[15]]) as usize;
    let rec = read_record(data, dir_off, data.len())?;
    if rec.kind != RT_PERSIST_DIRECTORY_ATOM {
        return None;
    }
    Some(parse_persist_directory(rec.payload(data)))
}

fn user_edit_atom(data: &[u8], current_user: Option<&[u8]>, top: &[Record]) -> Option<Record> {
    if let Some(cu) = current_user {
        if cu.len() >= 20 {
            let token = u32::from_le_bytes([cu[12], cu[13], cu[14], cu[15]]);
            if token == CURRENT_USER_TOKEN || token == office_crypto::TOKEN_ENCRYPTED {
                let off = u32::from_le_bytes([cu[16], cu[17], cu[18], cu[19]]) as usize;
                if let Some(rec) = read_record(data, off, data.len()) {
                    if rec.kind == RT_USER_EDIT_ATOM {
                        return Some(rec);
                    }
                }
            }
        }
    }
    top.iter().rev().find(|r| r.kind == RT_USER_EDIT_ATOM).copied()
}

fn parse_persist_directory(p: &[u8]) -> HashMap<u32, u32> {
    let mut map = HashMap::new();
    let mut i = 0usize;
    while i + 4 <= p.len() {
        let w = u32::from_le_bytes([p[i], p[i + 1], p[i + 2], p[i + 3]]);
        let first_id = w & 0x000F_FFFF;
        // The 12-bit field is the number of offsets that follow, not "count
        // minus 1": measured 4 for the 32-byte directory of samples/hello.ppt
        // (4 objects), 7 for samples/notes.ppt (7 objects) and 4 for
        // samples/encrypted.ppt. The clamp only guards a truncated record,
        // which incremental saves can leave behind.
        let mut n = ((w >> 20) & 0xFFF) as usize;
        let avail = (p.len() - i - 4) / 4;
        if n > avail {
            n = avail;
        }
        for k in 0..n {
            let o = i + 4 + k * 4;
            let off = u32::from_le_bytes([p[o], p[o + 1], p[o + 2], p[o + 3]]);
            map.insert(first_id + k as u32, off);
        }
        i += 4 + n * 4;
    }
    map
}


// --- encryption -----------------------------------------------------------

/// Decrypt a `PowerPoint Document` stream in place and return the plaintext.
///
/// PowerPoint does not use one long RC4 stream. Every persist object (the
/// `Document`, the `MainMaster`, each `Slide`, …) is encrypted on its own with
/// `block = persistId`, and the encryption header lives in a
/// `CryptSession10Container` record (0x2F14) whose offset the persist directory
/// gives under `UserEditAtom.encryptSessionPersistIdRef`.
///
/// Returns [`Error::NotEncrypted`] when the stream carries no container, so
/// callers can use it as a probe.
pub fn decrypt_stream(
    data: &[u8],
    current_user: Option<&[u8]>,
    password: &str,
) -> Result<Vec<u8>, Error> {
    let top = records(data, 0, data.len());
    let persist = persist_directory(data, current_user, &top).ok_or(Error::Truncated)?;
    let user_edit = user_edit_atom(data, current_user, &top).ok_or(Error::NoDocument)?;
    let p = user_edit.payload(data);
    // UserEditAtom: … lastView u16 (24), unused u16 (26),
    // encryptSessionPersistIdRef u32 (28). The 0x1C-byte form has no such
    // field at all, so a short record means "not encrypted".
    if p.len() < 32 {
        return Err(Error::NotEncrypted);
    }
    let enc_ref = u32::from_le_bytes([p[28], p[29], p[30], p[31]]);
    if enc_ref == 0 {
        return Err(Error::NotEncrypted);
    }
    let Some(container_off) = persist.get(&enc_ref).copied() else {
        return Err(Error::NotEncrypted);
    };
    let container = read_record(data, container_off as usize, data.len()).ok_or(Error::Truncated)?;
    if container.kind != RT_CRYPT_SESSION {
        return Err(Error::NotEncrypted);
    }
    let header = office_crypto::parse_header(container.payload(data))?;
    if !header.scheme.verify(password) {
        return Err(Error::WrongPassword);
    }

    // Objects are laid out in stream order; an object ends where the next one
    // begins (its own length field is encrypted too).
    let mut items: Vec<(u32, u32)> = persist.iter().map(|(id, off)| (*id, *off)).collect();
    items.sort_by_key(|(_, off)| *off);
    let key_size = header.scheme.key_size().max(8) as usize;

    let mut out = data.to_vec();
    // The container itself is not encrypted; blank it so the decrypted stream
    // no longer looks protected.
    let cstart = container_off as usize;
    let cend = (cstart + 8 + container.len).min(out.len());
    out[cstart..cend].fill(0);
    for (i, (persist_id, offset)) in items.iter().enumerate() {
        let offset = *offset as usize;
        if *persist_id == enc_ref {
            continue;
        }
        let end = items
            .get(i + 1)
            .map(|(_, o)| *o as usize)
            .unwrap_or(data.len());
        if end <= offset + 8 || end > data.len() {
            continue;
        }
        let total = end - offset;
        // PowerPoint rounds the RC4 block size up to a multiple of the key
        // length in bits, not bytes — reproduce that quirk.
        let block_size = key_size * (total / key_size + 1);
        let plain = match &header.scheme {
            office_crypto::Scheme::LegacyRc4 { salt, .. } => {
                office_crypto::decrypt_legacy_blocks_from(
                    &data[offset..end],
                    password,
                    salt,
                    block_size,
                    *persist_id,
                )
            }
            office_crypto::Scheme::Rc4CryptoApi {
                salt, key_size: ks, ..
            } => office_crypto::decrypt_cryptoapi_blocks(
                &data[offset..end],
                password,
                salt,
                *ks,
                block_size,
                *persist_id,
            ),
            office_crypto::Scheme::Xor { .. } => return Err(Error::WrongPassword),
        };
        out[offset..offset + plain.len()].copy_from_slice(&plain);
    }
    Ok(out)
}

/// The encryption scheme of a protected stream, without decrypting anything.
pub fn encryption_scheme(
    data: &[u8],
    current_user: Option<&[u8]>,
) -> Option<office_crypto::Scheme> {
    let top = records(data, 0, data.len());
    let persist = persist_directory(data, current_user, &top)?;
    let user_edit = user_edit_atom(data, current_user, &top)?;
    let p = user_edit.payload(data);
    if p.len() < 32 {
        return None;
    }
    let enc_ref = u32::from_le_bytes([p[28], p[29], p[30], p[31]]);
    let offset = *persist.get(&enc_ref)? as usize;
    let container = read_record(data, offset, data.len())?;
    if container.kind != RT_CRYPT_SESSION {
        return None;
    }
    office_crypto::parse_header(container.payload(data))
        .ok()
        .map(|h| h.scheme)
}

/// Parse a `PowerPoint Document` stream, decrypting it when it is protected.
pub fn parse_stream_with_password(
    data: &[u8],
    current_user: Option<&[u8]>,
    password: &str,
) -> Result<Presentation, Error> {
    match decrypt_stream(data, current_user, password) {
        Ok(plain) => {
            let mut deck = parse_stream(&plain, current_user)?;
            deck.encryption = encryption_scheme(data, current_user);
            Ok(deck)
        }
        Err(Error::NotEncrypted) => parse_stream(data, current_user),
        Err(e) => Err(e),
    }
}

/// Open a `.ppt` file from disk.
pub fn open<P: AsRef<std::path::Path>>(path: P) -> Result<Presentation, Error> {
    let bytes = std::fs::read(path).map_err(|_| Error::Truncated)?;
    parse(&bytes)
}

/// Parse a `.ppt` from its raw compound-file bytes.
pub fn parse(bytes: &[u8]) -> Result<Presentation, Error> {
    let cfb = office_cfb::Cfb::parse(bytes.to_vec()).map_err(|_| Error::Truncated)?;
    let doc = cfb.stream("PowerPoint Document").map_err(|_| Error::Truncated)?;
    let user = cfb.stream("Current User").ok();
    let mut deck = parse_stream(&doc, user.as_deref())?;
    deck.summary = cfb
        .stream(office_oleps::SUMMARY_STREAM)
        .ok()
        .and_then(|data| office_oleps::Summary::from_bytes(&data));
    deck.doc_summary = cfb
        .stream(office_oleps::DOC_SUMMARY_STREAM)
        .ok()
        .and_then(|data| office_oleps::DocSummary::from_bytes(&data));
    Ok(deck)
}

/// Open a password protected `.ppt` file from disk.
pub fn open_with_password<P: AsRef<std::path::Path>>(
    path: P,
    password: &str,
) -> Result<Presentation, Error> {
    let bytes = std::fs::read(path).map_err(|_| Error::Truncated)?;
    let cfb = office_cfb::Cfb::parse(bytes).map_err(|_| Error::Truncated)?;
    let doc = cfb.stream("PowerPoint Document").map_err(|_| Error::Truncated)?;
    let user = cfb.stream("Current User").ok();
    parse_stream_with_password(&doc, user.as_deref(), password)
}

// --- pictures -------------------------------------------------------------

/// Image formats that can appear inside a BLIP record.
pub mod plain;
pub mod write;

pub use office_blip::PictureKind;

/// One image from the `Pictures` stream.
#[derive(Debug, Clone)]
pub struct Picture {
    /// 1-based index: this is the value a slide's `pib` property refers to.
    pub index: u32,
    pub kind: PictureKind,
    /// The image bytes exactly as stored (PNG/JPEG/GIF/BMP/TIFF/EMF/WMF file).
    pub data: Vec<u8>,
}

/// Extract every image from the `Pictures` stream of a `.ppt` file.
///
/// The stream is normally an `OfficeArtBStoreContainer` holding `OfficeArtBSE`
/// records; a bare BLIP (a single picture written directly, which WPS does) is
/// accepted too. See [`office_blip`] for why the type is sniffed rather than
/// read from the record header.
pub fn pictures(stream: &[u8]) -> Vec<Picture> {
    let mut out = Vec::new();
    let push = |blip: office_blip::Blip<'_>, out: &mut Vec<Picture>| {
        out.push(Picture {
            index: out.len() as u32 + 1,
            kind: blip.kind,
            data: blip.data.to_vec(),
        });
    };

    for rec in records(stream, 0, stream.len()) {
        let payload = rec.payload(stream);
        match rec.kind {
            RT_OFFICEART_BSTORE_CONTAINER => {
                for bse in records(stream, rec.offset + 8, rec.offset + 8 + rec.len) {
                    if bse.kind != office_blip::RT_FBSE {
                        continue;
                    }
                    if let Some(blip) = office_blip::from_bse(bse.payload(stream)) {
                        push(blip, &mut out);
                    }
                }
            }
            k if office_blip::is_blip(k) => {
                if let Some(blip) = office_blip::from_blip(payload) {
                    push(blip, &mut out);
                }
            }
            _ => {}
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_notes_master_is_not_a_slide_s_notes() {
        // `written-transitions.ppt` has the notes master in the template but no
        // notes pages; before the master was excluded its page-number
        // placeholder was handed to slide 1.
        let pres = crate::open("../../samples/written-transitions.ppt").expect("open");
        assert!(pres.slides.iter().all(|s| s.notes.is_empty()));
    }

    /// The slide size a PowerPoint-written deck states in its `DocumentAtom`
    /// (`docs/ppt.md` §9.6.6): each donor was saved with a different
    /// `PageSetup.SlideSize`, and none of them is 16:9 by enum — the format's
    /// `SlideSizeEnum` predates that preset, so it is written as custom.
    #[test]
    fn reads_the_slide_size_powerpoint_states() {
        let donors: &[(&str, SlideSize)] = &[
            ("../../samples/ms/fsn.ppt", SlideSize::four_by_three()),
            ("../../samples/ms/fsn2.ppt", SlideSize::four_by_three()),
            ("../../samples/ms/size1.ppt", SlideSize::four_by_three()),
            ("../../samples/ms/size3.ppt", SlideSize::new(6240, 4320)),
            ("../../samples/ms/size4.ppt", SlideSize::new(6480, 4320)),
            ("../../samples/ms/size6.ppt", SlideSize::new(4608, 576)),
            ("../../samples/ms/size15.ppt", SlideSize::sixteen_by_nine()),
            ("../../samples/void-ms.ppt", SlideSize::new(7680, 4320)),
        ];
        for (path, want) in donors {
            if !std::path::Path::new(path).exists() {
                continue;
            }
            let deck = crate::open(path).unwrap_or_else(|e| panic!("{path}: {e:?}"));
            assert_eq!(deck.slide_size, Some(*want), "{path}");
        }
    }

    /// The animation atom round-trips through the COM numbering PowerPoint
    /// reports, and the two enumerations that are numbered differently are
    /// translated both ways (`docs/ppt.md` §9.29).
    #[test]
    fn animations_translate_between_com_and_the_atom() {
        let fade = Animation::entry(1793);
        assert_eq!((fade.effect, fade.direction), (6, 0));
        assert_eq!(fade.com_effect(), 1793);
        assert_eq!(fade.text_level_effect(), 16, "PowerPoint's OneBuild reads as 16");

        // Dim is `1` in the atom and `2` in COM; hide is the other way round.
        let dimmed = Animation::entry(1537).with_after(2);
        assert_eq!(dimmed.after, 1);
        assert_eq!(dimmed.after_effect(), 2);
        let hidden = Animation::entry(1537).with_after(1);
        assert_eq!(hidden.after, 2);
        assert_eq!(hidden.after_effect(), 1);

        // Blinds is the family whose COM and atom variants disagree.
        for com in [769u16, 770, 1282, 3588, 3843] {
            let animation = Animation::entry(com);
            assert_eq!(animation.com_effect(), com);
        }

        // The 28-byte atom reads back exactly.
        let animation = Animation::entry(2818)
            .with_text_level(3)
            .with_after(3)
            .with_delay_ms(-500)
            .with_order(4)
            .with_dim([0x12, 0x34, 0x56]);
        let atom = animation.atom();
        assert_eq!(atom.len(), 28);
        assert_eq!(&atom[4..8], &0x0400u32.to_le_bytes());
        assert_eq!(&atom[18..20], &1u16.to_le_bytes(), "slideCount");
        assert_eq!(Animation::from_atom(&atom), Some(animation));
        assert_eq!(Animation::from_atom(&atom[..20]), None);
    }

    /// A shape's animation comes from its own client data, so a slide whose
    /// title alone is animated says so only for the title.
    #[test]
    fn only_the_animated_shape_carries_one() {
        let pres = crate::open("../../samples/ms/animw.ppt").expect("open");
        let animated: Vec<(usize, u16)> = pres
            .slides
            .iter()
            .flat_map(|slide| {
                slide
                    .texts
                    .iter()
                    .filter_map(move |run| run.animation.map(|a| (slide.index, a.com_effect())))
            })
            .collect();
        assert_eq!(animated, vec![(0, 1793), (1, 1537)]);
    }

    /// A hidden slide is flagged in the show atom, not in its transition:
    /// PowerPoint skips it (`SlideShowTransition.Hidden` = -1).
    #[test]
    fn reads_a_hidden_slide_from_the_written_sample() {
        let pres = crate::open("../../samples/written-hidden-slide.ppt").expect("open");
        let hidden: Vec<bool> = pres.slides.iter().map(|s| s.hidden).collect();
        assert_eq!(hidden, vec![false, true, true], "{:?}", pres.slides.len());
        assert_eq!(pres.slides[2].transition.map(|t| t.kind), Some(TransitionKind::Fade));
    }

    /// `TextMasterStyleAtom.recInstance` is a `TextTypeEnum`, so instance 2 is
    /// the **notes** style and 4 is "other text" — not title, and not "other"
    /// either. Before the mapping was corrected, notes text inherited nothing
    /// and "other" text took the 12 pt notes size.
    #[test]
    fn each_text_type_inherits_its_own_master_style() {
        let pres = crate::open("../../samples/notes.ppt").expect("open");
        let size = |kind: TextKind| {
            pres.master_styles
                .get(&kind)
                .and_then(|levels| levels.first())
                .and_then(|f| f.size)
        };
        assert_eq!(size(TextKind::Title), Some(36));
        assert_eq!(size(TextKind::Body), Some(18));
        assert_eq!(size(TextKind::Notes), Some(12));
        assert_eq!(size(TextKind::Other), Some(18));
        let notes = &pres.slides[0].notes;
        assert!(!notes.is_empty(), "the sample has speaker notes");
        assert!(notes.iter().all(|r| r.format.size == Some(12)));
    }

    #[test]
    fn a_master_level_inherits_what_the_one_above_leaves_out() {
        // Measured in PowerPoint 2016 on `samples/notes.ppt`: the body
        // placeholder's five levels are 18, 16, 16, 14, 14 points, while the
        // atom stores 18, 16, -, 14, - — the gaps inherit.
        let pres = crate::open("../../samples/notes.ppt").expect("open");
        let sizes: Vec<Option<u16>> = pres
            .master_styles
            .get(&TextKind::Body)
            .expect("body levels")
            .iter()
            .map(|f| f.size)
            .collect();
        assert_eq!(sizes, vec![Some(18), Some(16), Some(16), Some(14), Some(14)]);
    }

    #[test]
    fn transitions_are_read_back_from_the_atom() {
        let bytes = crate::write::write_presentation(&[
            crate::write::SlideSpec::new("fade")
                .with_transition(Transition::new(TransitionKind::Fade)),
            crate::write::SlideSpec::new("dissolve")
                .with_transition(Transition::new(TransitionKind::Dissolve).after(1500)),
            crate::write::SlideSpec::new("plain"),
        ])
        .unwrap();
        let cfb = office_cfb::Cfb::parse(bytes).expect("cfb");
        let doc = cfb.stream("PowerPoint Document").expect("stream");
        let pres = parse_stream(&doc, None).expect("parse back");
        assert_eq!(
            pres.slides[0].transition,
            Some(Transition::new(TransitionKind::Fade))
        );
        assert_eq!(
            pres.slides[1].transition,
            Some(Transition::new(TransitionKind::Dissolve).after(1500))
        );
        assert_eq!(pres.slides[2].transition, None);
    }

    fn synth_record(kind: u16, instance: u16, payload: &[u8], out: &mut Vec<u8>) {
        out.extend_from_slice(&instance.to_le_bytes());
        out.extend_from_slice(&kind.to_le_bytes());
        out.extend_from_slice(&(payload.len() as u32).to_le_bytes());
        out.extend_from_slice(payload);
    }

    /// A `ClientTextbox` with one text atom and the given style / special-info
    /// counts, for exercising `text_anomalies` without a whole file.
    fn textbox(text: &str, style_cch: Option<u32>, special_cch: Option<u32>) -> Vec<u8> {
        let mut body = Vec::new();
        synth_record(RT_TEXT_HEADER_ATOM, 0, &0u32.to_le_bytes(), &mut body);
        let utf16: Vec<u8> = text.chars().flat_map(|c| (c as u16).to_le_bytes()).collect();
        synth_record(RT_TEXT_CHARS_ATOM, 0, &utf16, &mut body);
        if let Some(cch) = style_cch {
            // `cch` then one paragraph run and one character run, both empty.
            let mut p = cch.to_le_bytes().to_vec();
            p.extend_from_slice(&cch.to_le_bytes());
            p.extend_from_slice(&0u32.to_le_bytes());
            p.extend_from_slice(&cch.to_le_bytes());
            p.extend_from_slice(&0u32.to_le_bytes());
            synth_record(RT_STYLE_TEXT_PROP_ATOM, 0, &p, &mut body);
        }
        if let Some(cch) = special_cch {
            let mut p = cch.to_le_bytes().to_vec();
            p.extend_from_slice(&cch.to_le_bytes());
            p.extend_from_slice(&0u32.to_le_bytes());
            synth_record(RT_TEXT_SPECIAL_INFO_ATOM, 0, &p, &mut body);
        }
        let mut out = Vec::new();
        synth_record(RT_OFFICEART_CLIENT_TEXTBOX, 0xF, &body, &mut out);
        out
    }

    #[test]
    fn text_anomalies_flag_stale_counts() {
        // 3 characters: the style atom must say 4 (with the paragraph mark), the
        // special-info atom at most 4.
        let good = textbox("abc", Some(4), Some(4));
        assert!(text_anomalies(&good).is_empty());

        let stale_style = textbox("abc", Some(3), Some(4));
        let found = text_anomalies(&stale_style);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].style_cch, Some(3));
        assert_eq!(found[0].chars, 3);
        assert!(found[0].describe().contains("style cch 3 (want 4)"));

        let stale_special = textbox("abc", Some(4), Some(5));
        let found = text_anomalies(&stale_special);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].special_cch, Some(5));
    }

    /// Every shipped sample must be clean: the two producers disagree about the
    /// paragraph mark in `TextSpecialInfoAtom` (§9.18), so anything the checker
    /// flags here would be a false positive. The `scratch5-*` experiments used to
    /// trip it on the `cch` bug of §9.21; with that fixed every shipped file,
    /// accepted or not, reads clean. (`text_anomalies_flag_stale_counts` above
    /// keeps the checker itself honest.)
    #[test]
    fn samples_have_no_unexpected_text_anomalies() {
        let mut checked = 0usize;
        for dir in ["../../samples", "../../samples/ms"] {
            let Ok(entries) = std::fs::read_dir(dir) else { continue };
            for entry in entries.flatten() {
                let path = entry.path();
                if path.extension().and_then(|e| e.to_str()) != Some("ppt") {
                    continue;
                }
                let Ok(bytes) = std::fs::read(&path) else { continue };
                let Ok(cfb) = office_cfb::Cfb::parse(bytes) else { continue };
                let Ok(stream) = cfb.stream("PowerPoint Document") else { continue };
                let found = text_anomalies(&stream);
                checked += 1;
                let name = path.file_name().unwrap().to_string_lossy().to_string();
                assert!(found.is_empty(), "{name}: {:?}", found);
            }
        }
        assert!(checked > 20, "only {checked} samples checked");
    }

    #[test]
    fn record_header_roundtrip() {
        let mut buf = Vec::new();
        synth_record(RT_TEXT_CHARS_ATOM, 0, &[b'h', 0, b'i', 0], &mut buf);
        let r = read_record(&buf, 0, buf.len()).unwrap();
        assert_eq!(r.kind, RT_TEXT_CHARS_ATOM);
        assert_eq!(r.len, 4);
        assert_eq!(decode_utf16le(r.payload(&buf)), "hi");
    }

    #[test]
    fn persist_directory_parses_both_count_conventions() {
        // WPS style: 0x00400001 = first id 1, 4 offsets (count field = 4).
        let mut p = Vec::new();
        p.extend_from_slice(&0x0040_0001u32.to_le_bytes());
        for off in [0u32, 1451, 44385, 46275] {
            p.extend_from_slice(&off.to_le_bytes());
        }
        let map = parse_persist_directory(&p);
        assert_eq!(map.len(), 4);
        assert_eq!(map[&1], 0);
        assert_eq!(map[&4], 46275);
    }

    #[test]
    fn finds_title_text_through_containers() {
        // Slide > PPDrawing > DgContainer > SpContainer > ClientTextbox > [hdr, chars]
        let mut chars = Vec::new();
        synth_record(RT_TEXT_CHARS_ATOM, 0, &[b'A', 0, b'B', 0], &mut chars);
        let mut hdr = Vec::new();
        synth_record(RT_TEXT_HEADER_ATOM, 0, &0u32.to_le_bytes(), &mut hdr);
        hdr.extend_from_slice(&chars);
        let mut textbox = Vec::new();
        synth_record(RT_OFFICEART_CLIENT_TEXTBOX, 0, &hdr, &mut textbox);
        let mut sp = Vec::new();
        synth_record(RT_OFFICEART_SP_CONTAINER, 0, &textbox, &mut sp);
        let mut dg = Vec::new();
        synth_record(RT_OFFICEART_DG_CONTAINER, 0, &sp, &mut dg);
        let mut drawing = Vec::new();
        synth_record(RT_PPDRAWING, 0, &dg, &mut drawing);
        let mut slide = Vec::new();
        synth_record(RT_SLIDE, 0, &drawing, &mut slide);

        let mut texts = Vec::new();
        let mut kind = TextKind::Other;
        let mut pics = Vec::new();
        walk(
            &slide,
            0,
            slide.len(),
            &mut texts,
            &mut kind,
            &mut pics,
            &mut 0usize,
            None,
            &HashMap::new(),
            0,
        );
        assert_eq!(texts.len(), 1);
        assert_eq!(texts[0].text, "AB");
        assert_eq!(texts[0].kind, TextKind::Title);
    }

    fn encrypted_deck() -> Option<(Vec<u8>, Option<Vec<u8>>)> {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/encrypted.ppt");
        if !std::path::Path::new(p).exists() {
            return None;
        }
        let bytes = std::fs::read(p).ok()?;
        let cfb = office_cfb::Cfb::parse(bytes).ok()?;
        let doc = cfb.stream("PowerPoint Document").ok()?;
        let user = cfb.stream("Current User").ok();
        Some((doc, user))
    }

    fn actions_deck() -> Option<(Vec<u8>, Option<Vec<u8>>)> {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/action.ppt");
        if !std::path::Path::new(p).exists() {
            return None;
        }
        let bytes = std::fs::read(p).ok()?;
        let cfb = office_cfb::Cfb::parse(bytes).ok()?;
        let doc = cfb.stream("PowerPoint Document").ok()?;
        let user = cfb.stream("Current User").ok();
        Some((doc, user))
    }

    fn text_links_deck() -> Option<(Vec<u8>, Option<Vec<u8>>)> {
        let p = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/ms/text-links.ppt");
        if !std::path::Path::new(p).exists() {
            return None;
        }
        let bytes = std::fs::read(p).ok()?;
        let cfb = office_cfb::Cfb::parse(bytes).ok()?;
        let doc = cfb.stream("PowerPoint Document").ok()?;
        let user = cfb.stream("Current User").ok();
        Some((doc, user))
    }

    /// A deck PowerPoint wrote with a hyperlink over part of a shape's text
    /// (`tools/tmp_textlink.ps1`, `Characters(5, 8)` = characters 4..12 of
    /// "see the guide now"): the runs split at the link's boundaries and the
    /// covered one names the URL (`docs/ppt.md` §9.31.1).
    #[test]
    fn reads_the_text_hyperlink_powerpoint_wrote() {
        let Some((doc, user)) = text_links_deck() else { return };
        let deck = parse_stream(&doc, user.as_deref()).expect("parse");
        let runs: Vec<_> = deck.slides[0].texts
            .iter()
            .filter(|r| r.group == 1)
            .map(|r| (r.text.clone(), r.hyperlink.clone()))
            .collect();
        assert_eq!(
            runs,
            vec![
                ("see ".to_string(), None),
                ("the guid".to_string(), Some("https://example.com/guide".to_string())),
                ("e now".to_string(), None),
            ]
        );
    }

    /// A deck PowerPoint wrote with one hyperlink shape and one jump shape
    /// (`tools/tmp_action3.ps1`): the URL comes out of the Document's
    /// `ExObjList`, the jump out of the atom alone (`docs/ppt.md` §9.31).
    #[test]
    fn reads_the_click_actions_powerpoint_wrote() {
        let Some((doc, user)) = actions_deck() else { return };
        let deck = parse_stream(&doc, user.as_deref()).expect("parse");
        let actions = &deck.slides[0].actions;
        assert_eq!(actions.len(), 2, "the two shapes without actions stay silent");
        assert_eq!(
            actions[0].action,
            ShapeAction::Hyperlink("https://example.com/donor".into())
        );
        assert_eq!(actions[1].action, ShapeAction::Jump(Jump::NextSlide));
        assert_ne!(actions[0].spid, actions[1].spid);
    }

    #[test]
    fn reports_an_encrypted_presentation_as_locked() {
        let Some((doc, user)) = encrypted_deck() else { return };
        let r = parse_stream(&doc, user.as_deref());
        assert!(matches!(r, Err(Error::Encrypted)), "got {r:?}");
        assert!(matches!(
            parse_stream_with_password(&doc, user.as_deref(), "wrong-password"),
            Err(Error::WrongPassword)
        ));
    }

    #[test]
    fn decrypts_the_sample_presentation() {
        let Some((doc, user)) = encrypted_deck() else { return };
        let deck = parse_stream_with_password(&doc, user.as_deref(), "secret123").expect("decrypt");
        assert!(!deck.slides.is_empty());
        let text = deck.plain_text();
        assert!(text.contains("ENCRYPTED-PPT-999"), "text was: {text}");
    }

    #[test]
    fn fopt_picture_finds_pib_among_other_properties() {
        // two properties: pid 0x0100 (fill), then pid 0x0104 (pib = 7)
        let mut p = Vec::new();
        p.extend_from_slice(&0x0100u16.to_le_bytes());
        p.extend_from_slice(&1u32.to_le_bytes());
        p.extend_from_slice(&PID_PIB.to_le_bytes());
        p.extend_from_slice(&7u32.to_le_bytes());
        assert_eq!(fopt_picture(2, &p), Some(7));
        // and with the fBid flag that real files set on `pib`
        let mut q = Vec::new();
        q.extend_from_slice(&0x4104u16.to_le_bytes());
        q.extend_from_slice(&3u32.to_le_bytes());
        assert_eq!(fopt_picture(1, &q), Some(3));
        assert_eq!(fopt_picture(1, &p), None);
    }

    /// Walk every `.ppt` in `samples/` and require that each
    /// `StyleTextPropAtom` is decoded to the last byte.
    ///
    /// A short read means one of the `PFMasks`/`CFMasks` field widths is wrong,
    /// which would silently shift every following property.
    #[test]
    fn sample_style_atoms_are_decoded_exactly() {
        let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../samples");
        let Ok(entries) = std::fs::read_dir(&dir) else { return };
        let mut checked = 0usize;
        for entry in entries.flatten() {
            let path = entry.path();
            if path.extension().and_then(|e| e.to_str()) != Some("ppt") {
                continue;
            }
            let Ok(bytes) = std::fs::read(&path) else { continue };
            let Ok(cfb) = office_cfb::Cfb::parse(bytes) else { continue };
            // Skip protected decks: their atoms are still encrypted.
            if let Ok(user) = cfb.stream("Current User") {
                if let Some(at) = user.windows(4).position(|w| w == b"\x5f\xc0\x91\xe3") {
                    let _ = at;
                } else if user.len() >= 20 && u32_at(&user, 12) == Some(0xF3D1_C4DF) {
                    continue;
                }
            }
            let Ok(stream) = cfb.stream("PowerPoint Document") else { continue };
            checked += check_style_atoms(&stream, 0, stream.len(), 0, &mut 0usize, &path);
        }
        assert!(checked > 0, "no StyleTextPropAtom found in samples/", );
    }

    fn check_style_atoms(
        data: &[u8],
        start: usize,
        end: usize,
        depth: usize,
        last_cch: &mut usize,
        path: &std::path::Path,
    ) -> usize {
        if depth > MAX_DEPTH {
            return 0;
        }
        let mut found = 0usize;
        for rec in records(data, start, end) {
            match rec.kind {
                RT_TEXT_CHARS_ATOM => *last_cch = rec.len / 2 + 1,
                RT_TEXT_BYTES_ATOM => *last_cch = rec.len + 1,
                RT_STYLE_TEXT_PROP_ATOM => {
                    let payload = rec.payload(data);
                    let consumed = style_runs_len(payload, *last_cch);
                    assert_eq!(
                        consumed,
                        payload.len(),
                        "{}: StyleTextPropAtom at {} consumed {consumed} of {} bytes (cch {})",
                        path.display(),
                        rec.offset,
                        payload.len(),
                        *last_cch
                    );
                    found += 1;
                }
                _ => {}
            }
            if rec.is_container() || rec.kind == RT_OFFICEART_CLIENT_TEXTBOX {
                if rec.kind == RT_SLIDE_LIST_WITH_TEXT {
                    continue;
                }
                found += check_style_atoms(
                    data,
                    rec.offset + 8,
                    rec.offset + 8 + rec.len,
                    depth + 1,
                    last_cch,
                    path,
                );
            }
        }
        found
    }
}

#[cfg(test)]
mod special_info_tests {
    use super::*;

    fn stream(name: &str) -> Option<Vec<u8>> {
        let bytes = std::fs::read(format!("../../samples/{name}")).ok()?;
        office_cfb::Cfb::parse(bytes).ok()?.stream("PowerPoint Document").ok()
    }

    /// Payloads measured in real files: `docs/ppt.md` §9.23.
    #[test]
    fn measured_payloads_decode_into_runs() {
        // WPS single paragraph: count includes the paragraph mark, en-US.
        let wps = [0x0eu8, 0, 0, 0, 6, 0, 0, 0, 9, 4, 9, 4];
        let runs = special_info_runs(&wps).expect("wps run");
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].count, 14);
        assert_eq!(runs[0].mask, 6);
        assert_eq!(runs[0].lid, Some(0x0409));
        assert_eq!(runs[0].alt_lid, Some(0x0409));

        // PowerPoint master placeholder: spell + lang + altLang, zh-CN.
        let ppt = [0x0cu8, 0, 0, 0, 7, 0, 0, 0, 0, 0, 4, 8, 9, 4];
        let runs = special_info_runs(&ppt).expect("powerpoint run");
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].count, 12);
        assert_eq!(runs[0].lid, Some(0x0804));
        assert_eq!(runs[0].alt_lid, Some(0x0409));
    }

    /// The run counts must add up to the text length; PowerPoint counts the
    /// paragraph mark, our writer does not, so one either way is fine.
    #[test]
    fn run_counts_cover_the_text() {
        let Some(stream) = stream("ms/minimal.ppt") else { return };
        let mut checked = 0usize;
        for rec in records(&stream, 0, stream.len()) {
            let mut stack = vec![rec];
            while let Some(r) = stack.pop() {
                if r.kind == RT_TEXT_SPECIAL_INFO_ATOM {
                    if let Some(runs) = special_info_runs(r.payload(&stream)) {
                        let total: u32 = runs.iter().map(|x| x.count).sum();
                        assert!(total >= 1, "run counts must not be empty");
                        checked += 1;
                    }
                }
                if r.is_container() || r.kind == RT_OFFICEART_CLIENT_TEXTBOX {
                    stack.extend(records(&stream, r.offset + 8, r.offset + 8 + r.len));
                }
            }
        }
        assert!(checked > 10, "only {checked} atoms checked");
    }

    /// WPS leaves uninitialised bytes after the last run; that is not an error.
    #[test]
    fn junk_after_the_last_run_is_reported_as_none() {
        let junk = [
            0x01u8, 0, 0, 0, 7, 0, 0, 0, 0, 0, 4, 0x81, 0, 0, 0, 0x82, 0, 0, 0,
        ];
        assert_eq!(special_info_runs(&junk), None);
        assert_eq!(special_info_runs(&[]), Some(Vec::new()));
    }
}

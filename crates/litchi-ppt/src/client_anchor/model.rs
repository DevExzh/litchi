//! Typed values for an MS-PPT `OfficeArtClientAnchor` record.

use crate::package::Result;

use super::validation;

pub(super) const SMALL_RECT_LEN: usize = 8;
pub(super) const RECT_LEN: usize = 16;

/// Resource limits for parsing an anchor record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Limits {
    /// Maximum accepted payload size, excluding the eight-byte `OfficeArt` header.
    pub max_payload_bytes: usize,
}

impl Default for Limits {
    fn default() -> Self {
        Self {
            max_payload_bytes: RECT_LEN,
        }
    }
}

/// Exact rectangle representation carried on the wire.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Encoding {
    /// Eight-byte `SmallRectStruct` with signed 16-bit coordinates.
    Small,
    /// Sixteen-byte `RectStruct` with signed 32-bit coordinates, stored left,
    /// top, right, bottom as `PowerPoint` writes it.
    Full,
}

/// Compact `SmallRectStruct` coordinates in `PowerPoint` master units.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SmallRect {
    pub(super) top: i16,
    pub(super) left: i16,
    pub(super) right: i16,
    pub(super) bottom: i16,
}

impl SmallRect {
    /// Construct checked bounds in geometric order.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn new(left: i16, top: i16, right: i16, bottom: i16) -> Result<Self> {
        validation::bounds(left.into(), top.into(), right.into(), bottom.into())?;
        Ok(Self {
            top,
            left,
            right,
            bottom,
        })
    }

    #[must_use]
    pub const fn left(self) -> i16 {
        self.left
    }

    #[must_use]
    pub const fn top(self) -> i16 {
        self.top
    }

    #[must_use]
    pub const fn right(self) -> i16 {
        self.right
    }

    #[must_use]
    pub const fn bottom(self) -> i16 {
        self.bottom
    }
}

/// Full-width `RectStruct` coordinates in `PowerPoint` master units.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Rect {
    pub(super) top: i32,
    pub(super) left: i32,
    pub(super) right: i32,
    pub(super) bottom: i32,
}

impl Rect {
    /// Construct checked bounds in geometric order.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn new(left: i32, top: i32, right: i32, bottom: i32) -> Result<Self> {
        validation::bounds(left, top, right, bottom)?;
        Ok(Self {
            top,
            left,
            right,
            bottom,
        })
    }

    #[must_use]
    pub const fn left(self) -> i32 {
        self.left
    }

    #[must_use]
    pub const fn top(self) -> i32 {
        self.top
    }

    #[must_use]
    pub const fn right(self) -> i32 {
        self.right
    }

    #[must_use]
    pub const fn bottom(self) -> i32 {
        self.bottom
    }
}

/// Variable MS-PPT anchor payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Data {
    Small(SmallRect),
    Full(Rect),
}

impl Data {
    #[must_use]
    pub const fn encoding(self) -> Encoding {
        match self {
            Self::Small(_) => Encoding::Small,
            Self::Full(_) => Encoding::Full,
        }
    }

    #[must_use]
    pub const fn encoded_len(self) -> usize {
        match self {
            Self::Small(_) => SMALL_RECT_LEN,
            Self::Full(_) => RECT_LEN,
        }
    }

    #[must_use]
    pub const fn left(self) -> i32 {
        match self {
            Self::Small(value) => value.left() as i32,
            Self::Full(value) => value.left(),
        }
    }

    #[must_use]
    pub const fn top(self) -> i32 {
        match self {
            Self::Small(value) => value.top() as i32,
            Self::Full(value) => value.top(),
        }
    }

    #[must_use]
    pub const fn right(self) -> i32 {
        match self {
            Self::Small(value) => value.right() as i32,
            Self::Full(value) => value.right(),
        }
    }

    #[must_use]
    pub const fn bottom(self) -> i32 {
        match self {
            Self::Small(value) => value.bottom() as i32,
            Self::Full(value) => value.bottom(),
        }
    }

    #[must_use]
    pub fn width(self) -> i64 {
        i64::from(self.right()) - i64::from(self.left())
    }

    #[must_use]
    pub fn height(self) -> i64 {
        i64::from(self.bottom()) - i64::from(self.top())
    }
}

/// One complete typed `OfficeArtClientAnchor` record.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Anchor {
    data: Data,
}

impl Anchor {
    #[must_use]
    pub const fn new(data: Data) -> Self {
        Self { data }
    }

    /// Construct an anchor with compact `SmallRectStruct` coordinates.
    ///
    /// # Errors
    ///
    /// Returns an error if `left` exceeds `right` or `top` exceeds `bottom`.
    pub fn small(left: i16, top: i16, right: i16, bottom: i16) -> Result<Self> {
        Ok(Self::new(Data::Small(SmallRect::new(
            left, top, right, bottom,
        )?)))
    }

    /// Construct an anchor with full `RectStruct` coordinates.
    ///
    /// # Errors
    ///
    /// Returns an error if `left` exceeds `right` or `top` exceeds `bottom`.
    pub fn full(left: i32, top: i32, right: i32, bottom: i32) -> Result<Self> {
        Ok(Self::new(Data::Full(Rect::new(left, top, right, bottom)?)))
    }

    /// Whether the client rectangle of a shape at this clockwise rotation, in
    /// signed 16.16 degrees, has the width and height of its frame exchanged.
    #[must_use]
    pub fn is_transposed(angle: i32) -> bool {
        (45 << 16..135 << 16).contains(&angle.rem_euclid(180 << 16))
    }

    /// Convert a PPT client rectangle between two clockwise OfficeArt
    /// rotations in signed 16.16 degrees. Use zero for the logical rectangle.
    ///
    /// # Errors
    ///
    /// Refuses a half-unit shift or endpoints outside the signed coordinate
    /// range. A compact anchor expands to full coordinates only when needed.
    pub fn for_rotation(self, before: i32, after: i32) -> Result<Self> {
        if Self::is_transposed(before) == Self::is_transposed(after) {
            return Ok(self);
        }
        // PowerPoint stores the transposed box in the two vertical sectors.
        // The centre and the group's internal coordinate system stay fixed.
        let difference = self.width() - self.height();
        if difference % 2 != 0 {
            return Err(crate::package::Error::InvalidFormat(
                "rotated anchor requires half-unit coordinates".into(),
            ));
        }
        let shift = difference / 2;
        let convert = |v: i32, delta: i64| {
            i32::try_from(i64::from(v) + delta).map_err(|_| {
                crate::package::Error::InvalidFormat(
                    "rotated anchor exceeds signed coordinates".into(),
                )
            })
        };
        let left = convert(self.left(), shift)?;
        let top = convert(self.top(), -shift)?;
        let right = convert(self.right(), -shift)?;
        let bottom = convert(self.bottom(), shift)?;
        if self.encoding() == Encoding::Small
            && let (Ok(l), Ok(t), Ok(r), Ok(b)) = (
                i16::try_from(left),
                i16::try_from(top),
                i16::try_from(right),
                i16::try_from(bottom),
            )
        {
            return Self::small(l, t, r, b);
        }
        Self::full(left, top, right, bottom)
    }

    #[must_use]
    pub const fn data(self) -> Data {
        self.data
    }

    #[must_use]
    pub const fn encoding(self) -> Encoding {
        self.data.encoding()
    }

    #[must_use]
    pub const fn left(self) -> i32 {
        self.data.left()
    }

    #[must_use]
    pub const fn top(self) -> i32 {
        self.data.top()
    }

    #[must_use]
    pub const fn right(self) -> i32 {
        self.data.right()
    }

    #[must_use]
    pub const fn bottom(self) -> i32 {
        self.data.bottom()
    }

    #[must_use]
    pub fn width(self) -> i64 {
        self.data.width()
    }

    #[must_use]
    pub fn height(self) -> i64 {
        self.data.height()
    }

    #[must_use]
    pub const fn encoded_len(self) -> usize {
        super::codec::HEADER_LEN + self.data.encoded_len()
    }
}

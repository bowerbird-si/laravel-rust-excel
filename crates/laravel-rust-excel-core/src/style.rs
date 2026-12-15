use crate::{ExcelError, Result};

/// An OpenSpout color stored as a six-digit RGB value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Color(u32);

impl Color {
    /// OpenSpout black (`000000`).
    pub const BLACK: Self = Self(0x000000);
    /// OpenSpout white (`FFFFFF`).
    pub const WHITE: Self = Self(0xFFFFFF);
    /// OpenSpout red (`FF0000`).
    pub const RED: Self = Self(0xFF0000);
    /// OpenSpout dark red (`C00000`).
    pub const DARK_RED: Self = Self(0xC00000);
    /// OpenSpout orange (`FFC000`).
    pub const ORANGE: Self = Self(0xFFC000);
    /// OpenSpout yellow (`FFFF00`).
    pub const YELLOW: Self = Self(0xFFFF00);
    /// OpenSpout light green (`92D050`).
    pub const LIGHT_GREEN: Self = Self(0x92D050);
    /// OpenSpout green (`00B050`).
    pub const GREEN: Self = Self(0x00B050);
    /// OpenSpout light blue (`00B0F0`).
    pub const LIGHT_BLUE: Self = Self(0x00B0F0);
    /// OpenSpout blue (`0070C0`).
    pub const BLUE: Self = Self(0x0070C0);
    /// OpenSpout dark blue (`002060`).
    pub const DARK_BLUE: Self = Self(0x002060);
    /// OpenSpout purple (`7030A0`).
    pub const PURPLE: Self = Self(0x7030A0);
    /// Makes an OpenSpout RGB color, for example `Color::rgb(30, 64, 175)`.
    pub const fn rgb(r: u8, g: u8, b: u8) -> Self {
        Self((r as u32) << 16 | (g as u32) << 8 | b as u32)
    }

    /// Validates a six-digit RGB string or an eight-digit OOXML ARGB string.
    pub fn from_hex(hex: &str) -> Result<Self> {
        if !matches!(hex.len(), 6 | 8) || !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
            return Err(ExcelError::InvalidColor(hex.into()));
        }
        let value = u32::from_str_radix(hex, 16).map_err(|_| ExcelError::InvalidColor(hex.into()))?;
        Ok(Self(value & 0x00ff_ffff))
    }

    /// Converts RGB to OpenSpout's opaque ARGB notation.
    pub fn to_argb(rgb: impl Into<Self>) -> String {
        format!("FF{}", rgb.into())
    }
}

impl std::fmt::Display for Color {
    fn fmt(&self, out: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(out, "{:06X}", self.0)
    }
}

impl std::str::FromStr for Color {
    type Err = ExcelError;
    fn from_str(s: &str) -> Result<Self> {
        Self::from_hex(s)
    }
}

/// OpenSpout border edge.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum BorderName {
    /// The `left` setting.
    Left,
    /// The `right` setting.
    Right,
    /// The `top` setting.
    Top,
    /// The `bottom` setting.
    Bottom,
    /// The `diagonal` setting.
    Diagonal,
}
impl BorderName {
    pub(crate) fn xml(self) -> &'static str {
        match self {
            Self::Left => "left",
            Self::Right => "right",
            Self::Top => "top",
            Self::Bottom => "bottom",
            Self::Diagonal => "diagonal",
        }
    }
    pub(crate) fn from_xml(value: &str) -> Option<Self> {
        match value {
            "left" => Some(Self::Left),
            "right" => Some(Self::Right),
            "top" => Some(Self::Top),
            "bottom" => Some(Self::Bottom),
            "diagonal" => Some(Self::Diagonal),
            _ => None,
        }
    }
}

/// OpenSpout border stroke.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum BorderStyle {
    /// The `none` setting.
    None,
    /// The `solid` setting.
    Solid,
    /// The `dashed` setting.
    Dashed,
    /// The `dotted` setting.
    Dotted,
    /// The `double` setting.
    Double,
    /// The `dashDot` setting.
    DashDot,
    /// The `dashDotDot` setting.
    DashDotDot,
    /// The `slantDashDot` setting.
    SlantDashDot,
}

/// OpenSpout border weight.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum BorderWidth {
    /// The `thin` setting.
    Thin,
    /// The `medium` setting.
    Medium,
    /// The `thick` setting.
    Thick,
    /// The `hair` setting.
    Hair,
}

/// OpenSpout horizontal cell alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum CellAlignment {
    /// The `general` setting.
    General,
    /// The `left` setting.
    Left,
    /// The `center` setting.
    Center,
    /// The `right` setting.
    Right,
    /// The `fill` setting.
    Fill,
    /// The `justify` setting.
    Justify,
    /// The `centerContinuous` setting.
    CenterContinuous,
    /// The `distributed` setting.
    Distributed,
}
impl CellAlignment {
    pub(crate) fn xml(self) -> &'static str {
        match self {
            Self::General => "general",
            Self::Left => "left",
            Self::Center => "center",
            Self::Right => "right",
            Self::Fill => "fill",
            Self::Justify => "justify",
            Self::CenterContinuous => "centerContinuous",
            Self::Distributed => "distributed",
        }
    }
    pub(crate) fn from_xml(value: &str) -> Option<Self> {
        match value {
            "general" => Some(Self::General),
            "left" => Some(Self::Left),
            "center" => Some(Self::Center),
            "right" => Some(Self::Right),
            "fill" => Some(Self::Fill),
            "justify" => Some(Self::Justify),
            "centerContinuous" => Some(Self::CenterContinuous),
            "distributed" => Some(Self::Distributed),
            _ => None,
        }
    }
}

/// OpenSpout vertical cell alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum CellVerticalAlignment {
    /// The `top` setting.
    Top,
    /// The `center` setting.
    Center,
    /// The `bottom` setting.
    Bottom,
    /// The `justify` setting.
    Justify,
    /// The `distributed` setting.
    Distributed,
}
impl CellVerticalAlignment {
    pub(crate) fn xml(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Center => "center",
            Self::Bottom => "bottom",
            Self::Justify => "justify",
            Self::Distributed => "distributed",
        }
    }
    pub(crate) fn from_xml(value: &str) -> Option<Self> {
        match value {
            "top" => Some(Self::Top),
            "center" => Some(Self::Center),
            "bottom" => Some(Self::Bottom),
            "justify" => Some(Self::Justify),
            "distributed" => Some(Self::Distributed),
            _ => None,
        }
    }
}

/// OpenSpout border edge settings.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct BorderPart {
    /// Edge to paint.
    pub name: BorderName,
    /// Stroke color.
    pub color: Color,
    /// Stroke pattern.
    pub style: BorderStyle,
    /// Stroke weight.
    pub width: BorderWidth,
}

impl BorderPart {
    /// Creates an OpenSpout `BorderPart`.
    pub fn new(name: BorderName, color: Color, style: BorderStyle, width: BorderWidth) -> Self {
        Self {
            name,
            color,
            style,
            width,
        }
    }

    pub(crate) fn xml_style(&self) -> &'static str {
        use BorderStyle as S;
        use BorderWidth as W;
        match (self.style, self.width) {
            (S::None, _) => "none",
            (S::Solid, W::Thin) => "thin",
            (S::Solid, W::Medium) => "medium",
            (S::Solid, W::Thick) => "thick",
            (S::Solid, W::Hair) => "hair",
            (S::Dashed, W::Medium) => "mediumDashed",
            (S::DashDot, W::Medium) => "mediumDashDot",
            (S::DashDotDot, W::Medium) => "mediumDashDotDot",
            (S::Dashed, _) => "dashed",
            (S::Dotted, _) => "dotted",
            (S::Double, _) => "double",
            (S::DashDot, _) => "dashDot",
            (S::DashDotDot, _) => "dashDotDot",
            (S::SlantDashDot, _) => "slantDashDot",
        }
    }

    pub(crate) fn from_xml(name: BorderName, value: &str) -> Self {
        use BorderStyle as S;
        use BorderWidth as W;
        let (style, width) = match value {
            "thin" => (S::Solid, W::Thin),
            "medium" => (S::Solid, W::Medium),
            "thick" => (S::Solid, W::Thick),
            "hair" => (S::Solid, W::Hair),
            "mediumDashed" => (S::Dashed, W::Medium),
            "mediumDashDot" => (S::DashDot, W::Medium),
            "mediumDashDotDot" => (S::DashDotDot, W::Medium),
            "dashed" => (S::Dashed, W::Thin),
            "dotted" => (S::Dotted, W::Thin),
            "double" => (S::Double, W::Thin),
            "dashDot" => (S::DashDot, W::Thin),
            "dashDotDot" => (S::DashDotDot, W::Thin),
            "slantDashDot" => (S::SlantDashDot, W::Thin),
            _ => (S::None, W::Thin),
        };
        Self::new(name, Color::BLACK, style, width)
    }
}

/// OpenSpout cell border, with at most one part per edge.
#[derive(Debug, Default, Clone, PartialEq, Eq, Hash)]
pub struct Border {
    parts: Vec<BorderPart>,
}

impl Border {
    /// Creates a border from OpenSpout border parts.
    pub fn new(parts: impl IntoIterator<Item = BorderPart>) -> Self {
        let mut border = Self::default();
        for part in parts {
            border = border.with_part(part);
        }
        border
    }

    /// Replaces the part for the given edge.
    pub fn with_part(mut self, part: BorderPart) -> Self {
        self.parts.retain(|p| p.name != part.name);
        self.parts.push(part);
        self.parts.sort_by_key(|p| p.name as u8);
        self
    }

    /// Returns configured edges.
    pub fn parts(&self) -> &[BorderPart] {
        &self.parts
    }
}

/// Cell style, equivalent to OpenSpout's `Style`.
#[derive(Debug, Default, Clone, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub struct Style {
    /// Configured font weight.
    pub font_bold: Option<bool>,
    /// Configured font slant.
    pub font_italic: Option<bool>,
    /// Configured font underline.
    pub font_underline: Option<bool>,
    /// Configured font strikethrough.
    pub font_strikethrough: Option<bool>,
    /// Configured font size in points.
    pub font_size: Option<u32>,
    /// Configured font family.
    pub font_name: Option<String>,
    /// Configured font color.
    pub font_color: Option<Color>,
    /// Configured fill color.
    pub background_color: Option<Color>,
    /// Configured horizontal alignment.
    pub alignment: Option<CellAlignment>,
    /// Configured vertical alignment.
    pub vertical_alignment: Option<CellVerticalAlignment>,
    /// Configured text wrapping.
    pub wrap_text: Option<bool>,
    /// Configured rotation angle in degrees.
    pub text_rotation: Option<i16>,
    /// Configured shrink to fit.
    pub shrink_to_fit: Option<bool>,
    /// Configured cell borders.
    pub border: Option<Border>,
    /// Configured Excel number format.
    pub format: Option<String>,
}

impl Style {
    /// Sets font weight like OpenSpout's `setFontBold`.
    pub fn with_font_bold(mut self, value: bool) -> Self {
        self.font_bold = Some(value);
        self
    }
    /// Sets font slant like OpenSpout's `setFontItalic`.
    pub fn with_font_italic(mut self, value: bool) -> Self {
        self.font_italic = Some(value);
        self
    }
    /// Sets font underline like OpenSpout's `setFontUnderline`.
    pub fn with_font_underline(mut self, value: bool) -> Self {
        self.font_underline = Some(value);
        self
    }
    /// Sets font strikethrough like OpenSpout's `setFontStrikethrough`.
    pub fn with_font_strikethrough(mut self, value: bool) -> Self {
        self.font_strikethrough = Some(value);
        self
    }
    /// Sets font size in points like OpenSpout's `setFontSize`.
    pub fn with_font_size(mut self, value: u32) -> Self {
        self.font_size = Some(value);
        self
    }
    /// Sets font family like OpenSpout's `setFontName`.
    pub fn with_font_name(mut self, value: impl Into<String>) -> Self {
        self.font_name = Some(value.into());
        self
    }
    /// Sets font color like OpenSpout's `setFontColor`.
    pub fn with_font_color(mut self, value: Color) -> Self {
        self.font_color = Some(value);
        self
    }
    /// Sets fill color like OpenSpout's `setBackgroundColor`.
    pub fn with_background_color(mut self, value: Color) -> Self {
        self.background_color = Some(value);
        self
    }
    /// Sets horizontal alignment like OpenSpout's `setCellAlignment`.
    pub fn with_alignment(mut self, value: CellAlignment) -> Self {
        self.alignment = Some(value);
        self
    }
    /// Sets vertical alignment like OpenSpout's `setCellVerticalAlignment`.
    pub fn with_vertical_alignment(mut self, value: CellVerticalAlignment) -> Self {
        self.vertical_alignment = Some(value);
        self
    }
    /// Sets text wrapping like OpenSpout's `setShouldWrapText`.
    pub fn with_wrap_text(mut self, value: bool) -> Self {
        self.wrap_text = Some(value);
        self
    }
    /// Sets rotation angle in degrees like OpenSpout's `setTextRotation`.
    pub fn with_text_rotation(mut self, value: i16) -> Self {
        self.text_rotation = Some(value);
        self
    }
    /// Sets shrink to fit like OpenSpout's `setShouldShrinkToFit`.
    pub fn with_shrink_to_fit(mut self, value: bool) -> Self {
        self.shrink_to_fit = Some(value);
        self
    }
    /// Sets cell borders like OpenSpout's `setBorder`.
    pub fn with_border(mut self, value: Border) -> Self {
        self.border = Some(value);
        self
    }
    /// Sets Excel number format like OpenSpout's `setFormat`.
    pub fn with_format(mut self, value: impl Into<String>) -> Self {
        self.format = Some(value.into());
        self
    }
    /// Returns whether any font setting was explicitly supplied (OpenSpout `shouldApplyFont`).
    pub fn should_apply_font(&self) -> bool {
        self.font_bold.is_some()
            || self.font_italic.is_some()
            || self.font_underline.is_some()
            || self.font_strikethrough.is_some()
            || self.font_size.is_some()
            || self.font_name.is_some()
            || self.font_color.is_some()
    }
    pub(crate) fn overlay(mut self, over: &Self) -> Self {
        self.font_bold = over.font_bold.or(self.font_bold);
        self.font_italic = over.font_italic.or(self.font_italic);
        self.font_underline = over.font_underline.or(self.font_underline);
        self.font_strikethrough = over.font_strikethrough.or(self.font_strikethrough);
        self.font_size = over.font_size.or(self.font_size);
        self.font_name = over.font_name.clone().or(self.font_name);
        self.font_color = over.font_color.or(self.font_color);
        self.background_color = over.background_color.or(self.background_color);
        self.alignment = over.alignment.or(self.alignment);
        self.vertical_alignment = over.vertical_alignment.or(self.vertical_alignment);
        self.wrap_text = over.wrap_text.or(self.wrap_text);
        self.text_rotation = over.text_rotation.or(self.text_rotation);
        self.shrink_to_fit = over.shrink_to_fit.or(self.shrink_to_fit);
        self.border = over.border.clone().or(self.border);
        self.format = over.format.clone().or(self.format);
        self
    }
}

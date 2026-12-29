//! View-only WCAG 2.1 contrast mapper (`CellInkMap`), Warm Stone Light/Dark theme presets,
//! and 12-slot Peer Presence color tokens.
//!
//! Faithful 1:1 port of `unvell.ReoGrid.Rendering.CellInkMap` (`CellInkMap.cs`) synchronized
//! with `docs/DESIGN.md` §3.1–§3.5. Operates strictly at render time in View Mode; stored
//! cell styles, `.xlsx` exports, clipboard payloads, undo history, and print/PDF pagination
//! never observe mapped colors.

use std::collections::HashMap;

/// Maximum entries retained per internal color cache before automatic reset (bounds memory to O(1)).
const MAX_COLOR_CACHE_ENTRIES: usize = 65_536;

/// Theme palette tokens (`0xAARRGGBB`) synchronized with `CanvasThemeTokens` in `docs/DESIGN.md` §3.1 & §3.3.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct ThemePalette {
    pub dark_mode: bool,
    pub page_bg: u32,
    pub cell_back: u32,
    pub header_bg: u32,
    pub footer_bg: u32,
    pub cell_text: u32,
    pub header_text: u32,
    pub grid_line: u32,
    pub head_border: u32,
    pub border_strong: u32,
    pub control_border: u32,
    pub accent: u32,
    pub accent_strong: u32,
    pub accent_text: u32,
    pub selected_header_bg: u32,
    pub selection_fill: u32,
    pub fill_handle_border: u32,
    pub marching_ants: u32,
    pub marching_ants_gap: u32,
    pub frozen_shadow: u32,
    pub error_ink: u32,
    pub warning_ink: u32,
    pub find_match_wash: u32,
    pub find_match_active_wash: u32,
    pub find_match_border: u32,
    pub ink_on_light_fill: u32,
    pub ink_on_dark_fill: u32,
}

impl ThemePalette {
    /// Default Crisp Neutral Studio Light Mode palette (`docs/DESIGN.md` §3.1 & §3.3).
    pub const LIGHT: Self = Self {
        dark_mode: false,
        page_bg: 0xFFF8_F9FA,
        cell_back: 0xFFFF_FFFF,
        header_bg: 0xFFF8_F9FA,
        footer_bg: 0xFFF8_F9FA,
        cell_text: 0xFF1F_1F1F,
        header_text: 0xFF3C_4043,
        grid_line: 0xFFDC_DFE4,
        head_border: 0xFFC7_CBD1,
        border_strong: 0xFFB8_BEC6,
        control_border: 0xFF74_7775,
        accent: 0xFF1A_73E8,
        accent_strong: 0xFF15_57B0,
        accent_text: 0xFF0B_57D0,
        selected_header_bg: 0xFFD3_E3FD,
        selection_fill: 0x1C1A_73E8, // rgba(26, 115, 232, 0.11)
        fill_handle_border: 0xFFFF_FFFF,
        marching_ants: 0xFF1F_1F1F,
        marching_ants_gap: 0xFFFF_FFFF,
        frozen_shadow: 0x241F_1F1F, // rgba(31, 31, 31, 0.14)
        error_ink: 0xFFC5_221F,
        warning_ink: 0xFF8C_5E08,
        find_match_wash: 0x30F5_9E0B,
        find_match_active_wash: 0x57F5_9E0B,
        find_match_border: 0xFFD9_7706,
        ink_on_light_fill: 0xFF1F_1F1F,
        ink_on_dark_fill: 0xFFF1_F3F5,
    };

    /// Default Crisp Neutral Charcoal Dark Mode palette (`docs/DESIGN.md` §3.1 & §3.3).
    pub const DARK: Self = Self {
        dark_mode: true,
        page_bg: 0xFF18_1A1D,
        cell_back: 0xFF1E_2024,
        header_bg: 0xFF26_292E,
        footer_bg: 0xFF1B_1D21,
        cell_text: 0xFFF1_F3F5,
        header_text: 0xFFC4_C7CE,
        grid_line: 0xFF32_363E,
        head_border: 0xFF38_3D47,
        border_strong: 0xFF48_4E5A,
        control_border: 0xFF82_8894,
        accent: 0xFF4C_8DF6,
        accent_strong: 0xFF15_57B0,
        accent_text: 0xFF8A_B4F8,
        selected_header_bg: 0xFF1F_3047,
        selection_fill: 0x2E4C_8DF6, // rgba(76, 141, 246, 0.18)
        fill_handle_border: 0xFF1E_2024,
        marching_ants: 0xFFF1_F3F5,
        marching_ants_gap: 0xFF1E_2024,
        frozen_shadow: 0x7000_0000, // rgba(0, 0, 0, 0.44)
        error_ink: 0xFFF2_8B82,
        warning_ink: 0xFFE2_B93B,
        find_match_wash: 0x38FD_D663,
        find_match_active_wash: 0x61FD_D663,
        find_match_border: 0xFFFD_D663,
        ink_on_light_fill: 0xFF1F_1F1F,
        ink_on_dark_fill: 0xFFF1_F3F5,
    };

    /// Selects [`Self::DARK`] when `dark_mode` is `true`, otherwise [`Self::LIGHT`].
    #[inline]
    pub const fn for_mode(dark_mode: bool) -> Self {
        if dark_mode {
            Self::DARK
        } else {
            Self::LIGHT
        }
    }
}

impl Default for ThemePalette {
    fn default() -> Self {
        Self::LIGHT
    }
}

/// WCAG-calibrated collaborator cursor/selection color slot (`docs/DESIGN.md` §3.5).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct PeerColorTokens {
    pub slot: u8,
    pub name: &'static str,
    pub base_argb: u32,
    /// `2px` border on Light surface (`#FFFFFF`), WCAG >= 3.05:1.
    pub border_light_argb: u32,
    /// `2px` border on Dark surface (`#2B2724`), WCAG >= 3.50:1.
    pub border_dark_argb: u32,
    /// Name tag background paired with `#FFFFFF` text, WCAG >= 4.55:1.
    pub tag_fill_argb: u32,
    /// Name tag foreground text (`#FFFFFF`).
    pub tag_text_argb: u32,
    /// Translucent multi-cell selection wash (`alpha = 0.14` -> `0x24`).
    pub selection_fill_argb: u32,
}

impl PeerColorTokens {
    /// Returns the active `2px` cursor/selection border color for `dark_mode`.
    #[inline]
    pub const fn border_for_mode(&self, dark_mode: bool) -> u32 {
        if dark_mode {
            self.border_dark_argb
        } else {
            self.border_light_argb
        }
    }
}

/// 12 WCAG-calibrated Peer Presence colors (`docs/DESIGN.md` §3.5).
pub const PEER_PRESENCE_PALETTE: [PeerColorTokens; 12] = [
    PeerColorTokens {
        slot: 0,
        name: "Red",
        base_argb: 0xFFE5_3935,
        border_light_argb: 0xFFE5_3935,
        border_dark_argb: 0xFFE5_3935,
        tag_fill_argb: 0xFFDB_3733,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x24E5_3935,
    },
    PeerColorTokens {
        slot: 1,
        name: "Blue",
        base_argb: 0xFF1E_88E5,
        border_light_argb: 0xFF1E_88E5,
        border_dark_argb: 0xFF1E_88E5,
        tag_fill_argb: 0xFF1B_78CB,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x241E_88E5,
    },
    PeerColorTokens {
        slot: 2,
        name: "Green",
        base_argb: 0xFF43_A047,
        border_light_argb: 0xFF43_A047,
        border_dark_argb: 0xFF43_A047,
        tag_fill_argb: 0xFF38_853B,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x2443_A047,
    },
    PeerColorTokens {
        slot: 3,
        name: "Amber",
        base_argb: 0xFFFB_8C00,
        border_light_argb: 0xFFDC_7B00,
        border_dark_argb: 0xFFFB_8C00,
        tag_fill_argb: 0xFFB0_6200,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x24FB_8C00,
    },
    PeerColorTokens {
        slot: 4,
        name: "Purple",
        base_argb: 0xFF8E_24AA,
        border_light_argb: 0xFF8E_24AA,
        border_dark_argb: 0xFFAA_5BBF,
        tag_fill_argb: 0xFF8E_24AA,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x248E_24AA,
    },
    PeerColorTokens {
        slot: 5,
        name: "Cyan",
        base_argb: 0xFF00_ACC1,
        border_light_argb: 0xFF00_A2B6,
        border_dark_argb: 0xFF00_ACC1,
        tag_fill_argb: 0xFF00_8292,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x2400_ACC1,
    },
    PeerColorTokens {
        slot: 6,
        name: "Indigo",
        base_argb: 0xFF39_49AB,
        border_light_argb: 0xFF39_49AB,
        border_dark_argb: 0xFF6A_76C0,
        tag_fill_argb: 0xFF39_49AB,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x2439_49AB,
    },
    PeerColorTokens {
        slot: 7,
        name: "DeepOrange",
        base_argb: 0xFFF4_511E,
        border_light_argb: 0xFFF4_511E,
        border_dark_argb: 0xFFF4_511E,
        tag_fill_argb: 0xFFD1_451A,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x24F4_511E,
    },
    PeerColorTokens {
        slot: 8,
        name: "Brown",
        base_argb: 0xFF6D_4C41,
        border_light_argb: 0xFF6D_4C41,
        border_dark_argb: 0xFF8F_766D,
        tag_fill_argb: 0xFF6D_4C41,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x246D_4C41,
    },
    PeerColorTokens {
        slot: 9,
        name: "Teal",
        base_argb: 0xFF00_897B,
        border_light_argb: 0xFF00_897B,
        border_dark_argb: 0xFF03_8B7D,
        tag_fill_argb: 0xFF00_8477,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x2400_897B,
    },
    PeerColorTokens {
        slot: 10,
        name: "Olive",
        base_argb: 0xFF7C_B342,
        border_light_argb: 0xFF70_A13C,
        border_dark_argb: 0xFF7C_B342,
        tag_fill_argb: 0xFF5A_8130,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x247C_B342,
    },
    PeerColorTokens {
        slot: 11,
        name: "Magenta",
        base_argb: 0xFFD8_1B60,
        border_light_argb: 0xFFD8_1B60,
        border_dark_argb: 0xFFDD_3B76,
        tag_fill_argb: 0xFFD8_1B60,
        tag_text_argb: 0xFFFF_FFFF,
        selection_fill_argb: 0x24D8_1B60,
    },
];

/// Looks up one of the 12 [`PEER_PRESENCE_PALETTE`] slots (`slot % 12`).
#[inline]
pub const fn peer_presence_color(slot: u8) -> PeerColorTokens {
    PEER_PRESENCE_PALETTE[(slot as usize) % PEER_PRESENCE_PALETTE.len()]
}

/// Deterministically hashes a peer identity key (e.g. `"user_42:session_7"`) to a slot `0..11`
/// using 32-bit FNV-1a (matching `@rspreadsheet/theme`'s `getPeerPresenceColor`).
pub fn hash_peer_color_slot(identity_key: &str) -> u8 {
    let mut hash: u32 = 0x811C_9DC5;
    for unit in identity_key.encode_utf16() {
        hash ^= unit as u32;
        hash = hash.wrapping_mul(0x0100_0193);
    }
    (hash % (PEER_PRESENCE_PALETTE.len() as u32)) as u8
}

/// Packs 8-bit `(a, r, g, b)` channels into an unsigned `0xAARRGGBB` `u32`.
#[inline]
pub const fn pack_argb(a: u8, r: u8, g: u8, b: u8) -> u32 {
    ((a as u32) << 24) | ((r as u32) << 16) | ((g as u32) << 8) | (b as u32)
}

/// Unpacks an unsigned `0xAARRGGBB` `u32` into `(a, r, g, b)`.
#[inline]
pub const fn unpack_argb(argb: u32) -> (u8, u8, u8, u8) {
    (
        ((argb >> 24) & 0xFF) as u8,
        ((argb >> 16) & 0xFF) as u8,
        ((argb >> 8) & 0xFF) as u8,
        (argb & 0xFF) as u8,
    )
}

/// Forces the alpha channel of `argb` to `0xFF` (`255`).
#[inline]
pub const fn opaque_argb(argb: u32) -> u32 {
    0xFF00_0000 | (argb & 0x00FF_FFFF)
}

/// Display-only cell color mapper following the grid's theme (100% port of `CellInkMap.cs`).
///
/// - Only active in View Mode; print/PDF pagination always bypasses `CellInkMap` and uses Light paper.
/// - On a light cell background (`dark_background == false`), explicit inks, fills without explicit ink,
///   and borders render identically to raw colors without lifting.
/// - On a dark cell background (`dark_background == true`):
///   - Cell without fill and without explicit ink renders `cell_back` / `cell_text`.
///   - Cell with fill and without explicit ink (`auto_ink`) keeps `cell_text` when contrast >= `3.0:1`,
///     otherwise picks whichever of `dark_ink` or `light_ink` has higher contrast on the composited fill.
///   - Cell without fill and with explicit ink (`readable_ink`) reading below `3.0:1` maps to `cell_text`
///     when HSL saturation `< 0.12` (black/neutral grey), or lifts HSL lightness via 24-step binary search
///     (+ `0.002` byte-rounding step-up) to reach `>= 4.5:1`.
///   - Cell border (`resolve_border_argb`) not matching `grid_line` and reading below `3.0:1` lifts HSL
///     lightness to reach `>= 3.0:1`.
#[derive(Clone, Debug)]
pub struct CellInkMap {
    cell_back: u32,
    cell_text: u32,
    dark_ink: u32,
    light_ink: u32,
    grid_line: u32,
    dark_background: bool,
    auto_ink_cache: HashMap<u32, u32>,
    lifted_text_cache: HashMap<u32, u32>,
    lifted_border_cache: HashMap<u32, u32>,
}

impl Default for CellInkMap {
    fn default() -> Self {
        Self::light_default()
    }
}

impl CellInkMap {
    /// Theme ink kept on a fill while it reads at least this well (`3.0:1`).
    pub const KEEP_INK_CONTRAST: f64 = 3.0;

    /// Explicit ink (or border) on a dark cell background is lifted when below this (`3.0:1`).
    pub const LIFT_BELOW_CONTRAST: f64 = 3.0;

    /// Minimum WCAG 2 contrast ratio reached by a lifted text ink (`4.5:1`).
    pub const LIFTED_TEXT_CONTRAST: f64 = 4.5;

    /// Minimum WCAG 2 contrast ratio reached by a lifted border (`3.0:1`).
    pub const LIFTED_BORDER_CONTRAST: f64 = 3.0;

    /// Below this HSL saturation an ink has no hue to preserve: blacks and greys lift directly to `cell_text`.
    pub const NEUTRAL_SATURATION: f64 = 0.12;

    /// Constructs a new `CellInkMap` for the given palette colors (`0xAARRGGBB`).
    ///
    /// `grid_line` identifies the grid's ambient gridline color (`0` = transparent/none): any border drawn
    /// in `grid_line` is treated as a decorative gridline and is never lifted.
    pub fn new(
        cell_back: u32,
        cell_text: u32,
        dark_ink: u32,
        light_ink: u32,
        grid_line: u32,
    ) -> Self {
        let opaque_back = opaque_argb(cell_back);
        let dark_background =
            Self::luminance(opaque_back) < Self::luminance(opaque_argb(cell_text));
        Self {
            cell_back: opaque_back,
            cell_text,
            dark_ink,
            light_ink,
            grid_line,
            dark_background,
            auto_ink_cache: HashMap::new(),
            lifted_text_cache: HashMap::new(),
            lifted_border_cache: HashMap::new(),
        }
    }

    /// 4-argument constructor matching `new CellInkMap(cellBack, cellText, darkInk, lightInk)` in C#
    /// (with `grid_line = 0x0000_0000` transparent).
    #[inline]
    pub fn without_grid_line(
        cell_back: u32,
        cell_text: u32,
        dark_ink: u32,
        light_ink: u32,
    ) -> Self {
        Self::new(cell_back, cell_text, dark_ink, light_ink, 0)
    }

    /// Constructs a `CellInkMap` from a [`ThemePalette`].
    #[inline]
    pub fn from_palette(palette: &ThemePalette) -> Self {
        Self::new(
            palette.cell_back,
            palette.cell_text,
            palette.ink_on_light_fill,
            palette.ink_on_dark_fill,
            palette.grid_line,
        )
    }

    /// Default Warm Stone Light Mode `CellInkMap` (`cell_back=#FFFFFF`, `cell_text=#22252A`, `grid_line=#EFECE7`).
    #[inline]
    pub fn light_default() -> Self {
        Self::from_palette(&ThemePalette::LIGHT)
    }

    /// Default Warm Stone Dark Mode `CellInkMap` (`cell_back=#2B2724`, `cell_text=#EDE9E4`, `grid_line=#3B362F`).
    #[inline]
    pub fn dark_default() -> Self {
        Self::from_palette(&ThemePalette::DARK)
    }

    /// Opaque background of a cell without an explicit fill.
    #[inline]
    pub const fn cell_back(&self) -> u32 {
        self.cell_back
    }

    /// Default foreground text color of a cell without an explicit ink.
    #[inline]
    pub const fn cell_text(&self) -> u32 {
        self.cell_text
    }

    /// Dark ink candidate for light fills (`#22252A`).
    #[inline]
    pub const fn dark_ink(&self) -> u32 {
        self.dark_ink
    }

    /// Light ink candidate for dark fills (`#EDE9E4`).
    #[inline]
    pub const fn light_ink(&self) -> u32 {
        self.light_ink
    }

    /// Gridline color exempt from border contrast lifting.
    #[inline]
    pub const fn grid_line(&self) -> u32 {
        self.grid_line
    }

    /// `true` when `luminance(cell_back) < luminance(opaque(cell_text))` (Dark Mode).
    #[inline]
    pub const fn is_dark_background(&self) -> bool {
        self.dark_background
    }

    /// Clears all three internal per-ARGB color lookup caches.
    pub fn clear_caches(&mut self) {
        self.auto_ink_cache.clear();
        self.lifted_text_cache.clear();
        self.lifted_border_cache.clear();
    }

    /// Total cached color entries across `auto_ink`, `lifted_text`, and `lifted_border`.
    #[inline]
    pub fn cached_entry_count(&self) -> usize {
        self.auto_ink_cache.len() + self.lifted_text_cache.len() + self.lifted_border_cache.len()
    }

    /// Resolves the view-only text foreground color for a cell (`CellInkMap.TextColor` in C#).
    ///
    /// - `fill_argb`: the cell's explicit or conditional fill (`alpha == 0` means no cell fill).
    /// - `has_explicit_ink`: `true` if the cell style, SSF section, or conditional format specifies `ink_argb`.
    /// - `ink_argb`: explicit foreground color (`0xAARRGGBB`) when `has_explicit_ink == true`.
    pub fn resolve_text_argb(
        &mut self,
        fill_argb: u32,
        has_explicit_ink: bool,
        ink_argb: u32,
    ) -> u32 {
        let has_fill = (fill_argb >> 24) > 0;
        if has_explicit_ink {
            return if has_fill {
                ink_argb
            } else {
                self.readable_ink(ink_argb)
            };
        }
        // Light theme: keep palette ink on any fill (pixel-identical); dark theme: auto-select readable ink.
        if has_fill && self.dark_background {
            self.auto_ink(fill_argb)
        } else {
            self.cell_text
        }
    }

    /// Resolves the view-only foreground ink for an error cell (`#REF!`, `#DIV/0!`, etc.) that has
    /// no explicit text color override.
    ///
    /// Keeps `error_ink_argb` when there is no cell fill or when `error_ink_argb` maintains WCAG AA
    /// `>= 4.5:1` contrast against the composited cell fill; otherwise falls back to the higher-contrast
    /// readable ink (`dark_ink` / `light_ink`, or pure black/white on mid-tone red fills like `#BE3B3B`)
    /// so error codes never become invisible (`1.00:1`) on red backgrounds.
    pub fn resolve_error_ink_argb(&self, fill_argb: u32, error_ink_argb: u32) -> u32 {
        if (fill_argb >> 24) == 0 {
            return error_ink_argb;
        }
        let back = Self::composite_over(fill_argb, self.cell_back);
        if Self::contrast(opaque_argb(error_ink_argb), back) >= Self::LIFTED_TEXT_CONTRAST {
            return error_ink_argb;
        }
        let dark_c = Self::contrast(opaque_argb(self.dark_ink), back);
        let light_c = Self::contrast(opaque_argb(self.light_ink), back);
        let (best_theme_ink, best_theme_c) = if dark_c >= light_c {
            (self.dark_ink, dark_c)
        } else {
            (self.light_ink, light_c)
        };
        if best_theme_c >= Self::LIFTED_TEXT_CONTRAST {
            return best_theme_ink;
        }
        if Self::contrast(0xFF00_0000, back) >= Self::contrast(0xFFFF_FFFF, back) {
            0xFF00_0000
        } else {
            0xFFFF_FFFF
        }
    }

    /// Ink for a fill without an explicit text color on a dark cell background (`CellInkMap.AutoInk` in C#):
    /// keeps `cell_text` while contrast >= `3.0:1`, otherwise picks the higher-contrast of `dark_ink` / `light_ink`.
    pub fn auto_ink(&mut self, fill_argb: u32) -> u32 {
        if let Some(&hit) = self.auto_ink_cache.get(&fill_argb) {
            return hit;
        }
        let back = Self::composite_over(fill_argb, self.cell_back);
        let mut ink = self.cell_text;
        if Self::contrast(self.cell_text, back) < Self::KEEP_INK_CONTRAST {
            ink = if Self::contrast(self.dark_ink, back) >= Self::contrast(self.light_ink, back) {
                self.dark_ink
            } else {
                self.light_ink
            };
        }
        if self.auto_ink_cache.len() >= MAX_COLOR_CACHE_ENTRIES {
            self.auto_ink_cache.clear();
        }
        self.auto_ink_cache.insert(fill_argb, ink);
        ink
    }

    /// Explicit ink without a cell fill (`CellInkMap.ReadableInk` in C#):
    /// unchanged on a light background or when transparent; on a dark background, lifted when contrast < `3.0:1`.
    pub fn readable_ink(&mut self, ink_argb: u32) -> u32 {
        let alpha = (ink_argb >> 24) & 0xFF;
        if !self.dark_background || alpha == 0 {
            return ink_argb;
        }
        if let Some(&hit) = self.lifted_text_cache.get(&ink_argb) {
            return hit;
        }
        let mut shown = ink_argb;
        if Self::contrast(opaque_argb(ink_argb), self.cell_back) < Self::LIFT_BELOW_CONTRAST {
            shown = if Self::saturation(ink_argb) < Self::NEUTRAL_SATURATION {
                self.cell_text
            } else {
                Self::lift(ink_argb, self.cell_back, Self::LIFTED_TEXT_CONTRAST)
            };
        }
        if self.lifted_text_cache.len() >= MAX_COLOR_CACHE_ENTRIES {
            self.lifted_text_cache.clear();
        }
        self.lifted_text_cache.insert(ink_argb, shown);
        shown
    }

    /// Resolves a cell border color (`CellInkMap.BorderColor` in C#):
    /// unchanged on a light background, when transparent, or when matching `grid_line`;
    /// on a dark background, lifted to `>= 3.0:1` when below `3.0:1`.
    pub fn resolve_border_argb(&mut self, border_argb: u32) -> u32 {
        let alpha = (border_argb >> 24) & 0xFF;
        let grid_alpha = (self.grid_line >> 24) & 0xFF;
        if !self.dark_background || alpha == 0 || (grid_alpha > 0 && border_argb == self.grid_line)
        {
            return border_argb;
        }
        if let Some(&hit) = self.lifted_border_cache.get(&border_argb) {
            return hit;
        }
        let shown = if Self::contrast(opaque_argb(border_argb), self.cell_back)
            < Self::LIFT_BELOW_CONTRAST
        {
            Self::lift(border_argb, self.cell_back, Self::LIFTED_BORDER_CONTRAST)
        } else {
            border_argb
        };
        if self.lifted_border_cache.len() >= MAX_COLOR_CACHE_ENTRIES {
            self.lifted_border_cache.clear();
        }
        self.lifted_border_cache.insert(border_argb, shown);
        shown
    }

    /// WCAG 2.1 contrast ratio of two opaque colors in `[1.0, 21.0]` (`CellInkMap.Contrast` in C#).
    #[inline]
    pub fn contrast(a_argb: u32, b_argb: u32) -> f64 {
        let x = Self::luminance(a_argb);
        let y = Self::luminance(b_argb);
        (x.max(y) + 0.05) / (x.min(y) + 0.05)
    }

    /// Relative WCAG 2.1 sRGB luminance in `[0.0, 1.0]` (`CellInkMap.Luminance` in C#).
    #[inline]
    pub fn luminance(argb: u32) -> f64 {
        let (_, r, g, b) = unpack_argb(argb);
        0.2126 * srgb_linear(r) + 0.7152 * srgb_linear(g) + 0.0722 * srgb_linear(b)
    }

    /// Finds the color with the same HSL hue and saturation and the minimum HSL lightness
    /// reaching `target` contrast against the darker `back_argb` (white at most), preserving alpha
    /// (`CellInkMap.Lift` in C#: 24 binary-search iterations + `+0.002` byte-quantization step-up).
    pub fn lift(color_argb: u32, back_argb: u32, target: f64) -> u32 {
        let (a, _, _, _) = unpack_argb(color_argb);
        let (h, s, l) = to_hsl(color_argb);
        let mut lo = l;
        let mut hi = 1.0_f64;
        let top = from_hsl(a, h, s, hi);
        if Self::contrast(top, back_argb) < target {
            return top;
        }
        for _ in 0..24 {
            let mid = (lo + hi) / 2.0;
            if Self::contrast(from_hsl(a, h, s, mid), back_argb) >= target {
                hi = mid;
            } else {
                lo = mid;
            }
        }
        let mut result = from_hsl(a, h, s, hi);
        // Rounding channels to bytes may land slightly under target: step lightness up until it holds.
        while Self::contrast(result, back_argb) < target && hi < 1.0 {
            hi = (hi + 0.002).min(1.0);
            result = from_hsl(a, h, s, hi);
        }
        result
    }

    /// Alpha-composites `top_argb` over `under_argb` (`CellInkMap.Over` in C#).
    #[inline]
    pub fn composite_over(top_argb: u32, under_argb: u32) -> u32 {
        let (ta, tr, tg, tb) = unpack_argb(top_argb);
        if ta == 255 {
            return top_argb;
        }
        if ta == 0 {
            return opaque_argb(under_argb);
        }
        let (_, ur, ug, ub) = unpack_argb(under_argb);
        let a = (ta as f64) / 255.0;
        pack_argb(
            255,
            mix_channel(tr, ur, a),
            mix_channel(tg, ug, a),
            mix_channel(tb, ub, a),
        )
    }

    #[inline]
    fn saturation(argb: u32) -> f64 {
        let (_, s, _) = to_hsl(argb);
        s
    }
}

/// Round-half-to-even (banker's rounding) for non-negative `f64`, matching C# `Math.Round(double)`
/// while maintaining compatibility with `rust-version = "1.75"`.
#[inline]
fn round_ties_even_nonneg(v: f64) -> f64 {
    let floor = v.floor();
    let diff = v - floor;
    if diff < 0.5 {
        floor
    } else if diff > 0.5 {
        floor + 1.0
    } else if (floor as u64) % 2 == 0 {
        floor
    } else {
        floor + 1.0
    }
}

#[inline]
fn mix_channel(x: u8, y: u8, a: f64) -> u8 {
    let mixed = (x as f64) * a + (y as f64) * (1.0 - a);
    round_ties_even_nonneg(mixed.clamp(0.0, 255.0)) as u8
}

#[inline]
fn srgb_linear(v: u8) -> f64 {
    let s = (v as f64) / 255.0;
    if s <= 0.03928 {
        s / 12.92
    } else {
        ((s + 0.055) / 1.055).powf(2.4)
    }
}

/// Converts `0xAARRGGBB` to normalized HSL `(h, s, l)` each in `[0.0, 1.0]` (`CellInkMap.ToHsl` in C#).
pub fn to_hsl(argb: u32) -> (f64, f64, f64) {
    let (_, r8, g8, b8) = unpack_argb(argb);
    let r = (r8 as f64) / 255.0;
    let g = (g8 as f64) / 255.0;
    let b = (b8 as f64) / 255.0;
    let max = r.max(g.max(b));
    let min = r.min(g.min(b));
    let l = (max + min) / 2.0;
    let d = max - min;
    if d <= 0.0 {
        return (0.0, 0.0, l);
    }
    let s = if l > 0.5 {
        d / (2.0 - max - min)
    } else {
        d / (max + min)
    };
    let mut h = if max == r {
        (g - b) / d + if g < b { 6.0 } else { 0.0 }
    } else if max == g {
        (b - r) / d + 2.0
    } else {
        (r - g) / d + 4.0
    };
    h /= 6.0;
    (h, s, l)
}

/// Converts normalized HSL `(h, s, l)` + alpha byte `a` back to `0xAARRGGBB` (`CellInkMap.FromHsl` in C#).
pub fn from_hsl(a: u8, h: f64, s: f64, l: f64) -> u32 {
    let (r, g, b) = if s <= 0.0 {
        (l, l, l)
    } else {
        let q = if l < 0.5 {
            l * (1.0 + s)
        } else {
            l + s - l * s
        };
        let p = 2.0 * l - q;
        (
            hue_to_rgb(p, q, h + 1.0 / 3.0),
            hue_to_rgb(p, q, h),
            hue_to_rgb(p, q, h - 1.0 / 3.0),
        )
    };
    pack_argb(a, unit_to_byte(r), unit_to_byte(g), unit_to_byte(b))
}

#[inline]
fn hue_to_rgb(p: f64, q: f64, mut t: f64) -> f64 {
    if t < 0.0 {
        t += 1.0;
    }
    if t > 1.0 {
        t -= 1.0;
    }
    if t < 1.0 / 6.0 {
        return p + (q - p) * 6.0 * t;
    }
    if t < 0.5 {
        return q;
    }
    if t < 2.0 / 3.0 {
        return p + (q - p) * (2.0 / 3.0 - t) * 6.0;
    }
    p
}

#[inline]
fn unit_to_byte(v: f64) -> u8 {
    round_ties_even_nonneg(v.clamp(0.0, 1.0) * 255.0) as u8
}

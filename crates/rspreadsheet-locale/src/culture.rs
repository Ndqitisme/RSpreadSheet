//! Locale-pinned number parsing and formatting inspired by ReoGrid's `NumberCulture` architecture.
//!
//! Numbers typed and shown in cells use `vi-VN` on every machine (decimal comma `,`, dot thousands `.`),
//! falling back to dot-decimal (`.`, `,`) only when the string cannot be read as a valid `vi-VN` number.

use std::fmt;

use crate::math::round_15_significant;

/// Built-in spreadsheet locale profile controlling separators, currency, and date/weekday names
/// across the 32 supported global languages (including Vietnamese `vi-VN`).
///
/// The default locale for pure-Rust `LocaleId::default()` remains [`LocaleId::ViVn`] (`"vi-VN"`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum LocaleId {
    /// Vietnamese (`vi-VN`, LCID `0x042A`): decimal `','`, thousands `'.'`, list `';'`, currency `'₫'`, date `dd/mm/yyyy`.
    #[default]
    ViVn,
    /// English (United States) (`en-US`, LCID `0x0409`): decimal `'.'`, thousands `','`, list `','`, currency `'$'`, date `mm/dd/yyyy`.
    EnUs,
    /// Simplified Chinese (`zh-CN`, LCID `0x0804`): decimal `'.'`, thousands `','`, list `','`, currency `'¥'`, date `yyyy/m/d`.
    ZhCn,
    /// Traditional Chinese (`zh-TW`, LCID `0x0404`): decimal `'.'`, thousands `','`, list `','`, currency `'NT$'`, date `yyyy/m/d`.
    ZhTw,
    /// Spanish (`es-ES`, LCID `0x0C0A`): decimal `','`, thousands `'.'`, list `';'`, currency `'€'`, date `dd/mm/yyyy`.
    EsEs,
    /// Hindi (`hi-IN`, LCID `0x0439`): decimal `'.'`, thousands `','`, list `','`, currency `'₹'`, date `dd/mm/yyyy`.
    HiIn,
    /// Arabic (`ar-SA`, LCID `0x0401`, RTL): decimal `'.'`, thousands `','`, list `','`, currency `'﷼'`, date `dd/mm/yyyy`.
    ArSa,
    /// French (`fr-FR`, LCID `0x040C`): decimal `','`, thousands `' '`, list `';'`, currency `'€'`, date `dd/mm/yyyy`.
    FrFr,
    /// Bengali (`bn-BD`, LCID `0x0845`): decimal `'.'`, thousands `','`, list `','`, currency `'৳'`, date `dd/mm/yyyy`.
    BnBd,
    /// Portuguese (Brazil) (`pt-BR`, LCID `0x0416`): decimal `','`, thousands `'.'`, list `';'`, currency `'R$'`, date `dd/mm/yyyy`.
    PtBr,
    /// Russian (`ru-RU`, LCID `0x0419`): decimal `','`, thousands `' '`, list `';'`, currency `'₽'`, date `dd.mm.yyyy`.
    RuRu,
    /// Urdu (`ur-PK`, LCID `0x0420`, RTL): decimal `'.'`, thousands `','`, list `','`, currency `'Rs'`, date `dd/mm/yyyy`.
    UrPk,
    /// Indonesian (`id-ID`, LCID `0x0421`): decimal `','`, thousands `'.'`, list `';'`, currency `'Rp'`, date `dd/mm/yyyy`.
    IdId,
    /// German (`de-DE`, LCID `0x0407`): decimal `','`, thousands `'.'`, list `';'`, currency `'€'`, date `dd.mm.yyyy`.
    DeDe,
    /// Japanese (`ja-JP`, LCID `0x0411`): decimal `'.'`, thousands `','`, list `','`, currency `'¥'`, date `yyyy/mm/dd`.
    JaJp,
    /// Turkish (`tr-TR`, LCID `0x041F`): decimal `','`, thousands `'.'`, list `';'`, currency `'₺'`, date `dd.mm.yyyy`.
    TrTr,
    /// Korean (`ko-KR`, LCID `0x0412`): decimal `'.'`, thousands `','`, list `','`, currency `'₩'`, date `yyyy-mm-dd`.
    KoKr,
    /// Italian (`it-IT`, LCID `0x0410`): decimal `','`, thousands `'.'`, list `';'`, currency `'€'`, date `dd/mm/yyyy`.
    ItIt,
    /// Thai (`th-TH`, LCID `0x041E`): decimal `'.'`, thousands `','`, list `','`, currency `'฿'`, date `dd/mm/yyyy`.
    ThTh,
    /// Persian (`fa-IR`, LCID `0x0429`, RTL): decimal `'.'`, thousands `','`, list `','`, currency `'﷼'`, date `yyyy/mm/dd`.
    FaIr,
    /// Polish (`pl-PL`, LCID `0x0415`): decimal `','`, thousands `' '`, list `';'`, currency `'zł'`, date `dd.mm.yyyy`.
    PlPl,
    /// Ukrainian (`uk-UA`, LCID `0x0422`): decimal `','`, thousands `' '`, list `';'`, currency `'₴'`, date `dd.mm.yyyy`.
    UkUa,
    /// Dutch (`nl-NL`, LCID `0x0413`): decimal `','`, thousands `'.'`, list `';'`, currency `'€'`, date `dd-mm-yyyy`.
    NlNl,
    /// Malay (`ms-MY`, LCID `0x043E`): decimal `'.'`, thousands `','`, list `','`, currency `'RM'`, date `dd/mm/yyyy`.
    MsMy,
    /// Filipino / Tagalog (`fil-PH`, LCID `0x0464`): decimal `'.'`, thousands `','`, list `','`, currency `'₱'`, date `mm/dd/yyyy`.
    FilPh,
    /// Romanian (`ro-RO`, LCID `0x0418`): decimal `','`, thousands `'.'`, list `';'`, currency `'lei'`, date `dd.mm.yyyy`.
    RoRo,
    /// Czech (`cs-CZ`, LCID `0x0405`): decimal `','`, thousands `' '`, list `';'`, currency `'Kč'`, date `dd.mm.yyyy`.
    CsCz,
    /// Greek (`el-GR`, LCID `0x0408`): decimal `','`, thousands `'.'`, list `';'`, currency `'€'`, date `dd/mm/yyyy`.
    ElGr,
    /// Swedish (`sv-SE`, LCID `0x041D`): decimal `','`, thousands `' '`, list `';'`, currency `'kr'`, date `yyyy-mm-dd`.
    SvSe,
    /// Hungarian (`hu-HU`, LCID `0x040E`): decimal `','`, thousands `' '`, list `';'`, currency `'Ft'`, date `yyyy.mm.dd`.
    HuHu,
    /// Hebrew (`he-IL`, LCID `0x040D`, RTL): decimal `'.'`, thousands `','`, list `','`, currency `'₪'`, date `dd/mm/yyyy`.
    HeIl,
    /// Danish (`da-DK`, LCID `0x0406`): decimal `','`, thousands `'.'`, list `';'`, currency `'kr'`, date `dd-mm-yyyy`.
    DaDk,
}

impl LocaleId {
    /// All 32 built-in locales in canonical registry order.
    pub const ALL: &'static [Self] = &[
        Self::EnUs,
        Self::ZhCn,
        Self::HiIn,
        Self::EsEs,
        Self::FrFr,
        Self::ArSa,
        Self::BnBd,
        Self::PtBr,
        Self::RuRu,
        Self::UrPk,
        Self::IdId,
        Self::DeDe,
        Self::JaJp,
        Self::ViVn,
        Self::TrTr,
        Self::KoKr,
        Self::ZhTw,
        Self::ItIt,
        Self::ThTh,
        Self::FaIr,
        Self::PlPl,
        Self::UkUa,
        Self::NlNl,
        Self::MsMy,
        Self::FilPh,
        Self::RoRo,
        Self::CsCz,
        Self::ElGr,
        Self::SvSe,
        Self::HuHu,
        Self::HeIl,
        Self::DaDk,
    ];

    /// Parses a BCP-47 locale tag (`"vi-VN"`, `"en-US"`, `"zh-CN"`, `"zh-TW"`, `"ja-JP"`, `"fil-PH"`, etc.)
    /// into one of the 32 built-in [`LocaleId`]s, returning `None` for unrecognized tags.
    pub fn from_locale_tag(tag: &str) -> Option<Self> {
        let trimmed = tag.trim();
        if trimmed.len() < 2 || !trimmed.is_ascii() {
            return None;
        }
        let lower = trimmed.to_ascii_lowercase().replace('_', "-");
        let mut parts = lower.split('-');
        let primary = parts.next()?;
        let second = parts.next().unwrap_or("");
        let third = parts.next().unwrap_or("");

        match primary {
            "vi" => Some(Self::ViVn),
            "en" => Some(Self::EnUs),
            "zh" => {
                if matches!(second, "tw" | "hk" | "mo" | "hant")
                    || matches!(third, "tw" | "hk" | "mo")
                {
                    Some(Self::ZhTw)
                } else {
                    Some(Self::ZhCn)
                }
            }
            "es" => Some(Self::EsEs),
            "hi" => Some(Self::HiIn),
            "ar" => Some(Self::ArSa),
            "fr" => Some(Self::FrFr),
            "bn" => Some(Self::BnBd),
            "pt" => Some(Self::PtBr),
            "ru" => Some(Self::RuRu),
            "ur" => Some(Self::UrPk),
            "id" | "in" => Some(Self::IdId),
            "de" => Some(Self::DeDe),
            "ja" => Some(Self::JaJp),
            "tr" => Some(Self::TrTr),
            "ko" => Some(Self::KoKr),
            "it" => Some(Self::ItIt),
            "th" => Some(Self::ThTh),
            "fa" => Some(Self::FaIr),
            "pl" => Some(Self::PlPl),
            "uk" => Some(Self::UkUa),
            "nl" => Some(Self::NlNl),
            "ms" => Some(Self::MsMy),
            "fil" | "tl" => Some(Self::FilPh),
            "ro" => Some(Self::RoRo),
            "cs" => Some(Self::CsCz),
            "el" => Some(Self::ElGr),
            "sv" => Some(Self::SvSe),
            "hu" => Some(Self::HuHu),
            "he" | "iw" => Some(Self::HeIl),
            "da" => Some(Self::DaDk),
            _ => None,
        }
    }

    /// Parses a BCP-47 locale tag into a [`LocaleId`], falling back to [`LocaleId::EnUs`] for
    /// unrecognized non-empty tags and [`LocaleId::ViVn`] when empty.
    pub fn from_locale_tag_lossy(tag: &str) -> Self {
        let trimmed = tag.trim();
        if trimmed.is_empty() {
            return Self::ViVn;
        }
        Self::from_locale_tag(trimmed).unwrap_or(Self::EnUs)
    }

    /// Maps an Excel Windows LCID (low 16 bits of `[$-XXXX]`) to a built-in [`LocaleId`].
    pub const fn from_lcid(lcid: u16) -> Option<Self> {
        match lcid {
            0x042A => Some(Self::ViVn),
            0x0409 | 0x0809 | 0x0C09 | 0x1009 | 0x1409 | 0x1809 | 0x4009 => Some(Self::EnUs),
            0x0804 | 0x1004 => Some(Self::ZhCn),
            0x0404 | 0x0C04 | 0x1404 => Some(Self::ZhTw),
            0x040A | 0x080A | 0x0C0A | 0x2C0A | 0x240A => Some(Self::EsEs),
            0x0439 => Some(Self::HiIn),
            0x0401 | 0x0801 | 0x0C01 | 0x3801 => Some(Self::ArSa),
            0x040C | 0x080C | 0x0C0C | 0x100C => Some(Self::FrFr),
            0x0445 | 0x0845 => Some(Self::BnBd),
            0x0416 | 0x0816 => Some(Self::PtBr),
            0x0419 => Some(Self::RuRu),
            0x0420 | 0x0820 => Some(Self::UrPk),
            0x0421 => Some(Self::IdId),
            0x0407 | 0x0807 | 0x0C07 => Some(Self::DeDe),
            0x0411 => Some(Self::JaJp),
            0x041F => Some(Self::TrTr),
            0x0412 => Some(Self::KoKr),
            0x0410 | 0x0810 => Some(Self::ItIt),
            0x041E => Some(Self::ThTh),
            0x0429 => Some(Self::FaIr),
            0x0415 => Some(Self::PlPl),
            0x0422 => Some(Self::UkUa),
            0x0413 | 0x0813 => Some(Self::NlNl),
            0x043E | 0x083E => Some(Self::MsMy),
            0x0464 => Some(Self::FilPh),
            0x0418 => Some(Self::RoRo),
            0x0405 => Some(Self::CsCz),
            0x0408 => Some(Self::ElGr),
            0x041D | 0x081D => Some(Self::SvSe),
            0x040E => Some(Self::HuHu),
            0x040D => Some(Self::HeIl),
            0x0406 => Some(Self::DaDk),
            _ => None,
        }
    }

    /// Canonical BCP-47 tag (e.g. `"en-US"`, `"vi-VN"`, `"zh-CN"`, `"ja-JP"`).
    pub const fn tag(self) -> &'static str {
        match self {
            Self::ViVn => "vi-VN",
            Self::EnUs => "en-US",
            Self::ZhCn => "zh-CN",
            Self::ZhTw => "zh-TW",
            Self::EsEs => "es-ES",
            Self::HiIn => "hi-IN",
            Self::ArSa => "ar-SA",
            Self::FrFr => "fr-FR",
            Self::BnBd => "bn-BD",
            Self::PtBr => "pt-BR",
            Self::RuRu => "ru-RU",
            Self::UrPk => "ur-PK",
            Self::IdId => "id-ID",
            Self::DeDe => "de-DE",
            Self::JaJp => "ja-JP",
            Self::TrTr => "tr-TR",
            Self::KoKr => "ko-KR",
            Self::ItIt => "it-IT",
            Self::ThTh => "th-TH",
            Self::FaIr => "fa-IR",
            Self::PlPl => "pl-PL",
            Self::UkUa => "uk-UA",
            Self::NlNl => "nl-NL",
            Self::MsMy => "ms-MY",
            Self::FilPh => "fil-PH",
            Self::RoRo => "ro-RO",
            Self::CsCz => "cs-CZ",
            Self::ElGr => "el-GR",
            Self::SvSe => "sv-SE",
            Self::HuHu => "hu-HU",
            Self::HeIl => "he-IL",
            Self::DaDk => "da-DK",
        }
    }

    /// Primary Windows LCID for Excel SSF `[$-XXXX]` tags.
    pub const fn lcid(self) -> u16 {
        match self {
            Self::ViVn => 0x042A,
            Self::EnUs => 0x0409,
            Self::ZhCn => 0x0804,
            Self::ZhTw => 0x0404,
            Self::EsEs => 0x0C0A,
            Self::HiIn => 0x0439,
            Self::ArSa => 0x0401,
            Self::FrFr => 0x040C,
            Self::BnBd => 0x0845,
            Self::PtBr => 0x0416,
            Self::RuRu => 0x0419,
            Self::UrPk => 0x0420,
            Self::IdId => 0x0421,
            Self::DeDe => 0x0407,
            Self::JaJp => 0x0411,
            Self::TrTr => 0x041F,
            Self::KoKr => 0x0412,
            Self::ItIt => 0x0410,
            Self::ThTh => 0x041E,
            Self::FaIr => 0x0429,
            Self::PlPl => 0x0415,
            Self::UkUa => 0x0422,
            Self::NlNl => 0x0413,
            Self::MsMy => 0x043E,
            Self::FilPh => 0x0464,
            Self::RoRo => 0x0418,
            Self::CsCz => 0x0405,
            Self::ElGr => 0x0408,
            Self::SvSe => 0x041D,
            Self::HuHu => 0x040E,
            Self::HeIl => 0x040D,
            Self::DaDk => 0x0406,
        }
    }

    /// Whether this locale uses right-to-left script direction.
    pub const fn is_rtl(self) -> bool {
        matches!(self, Self::ArSa | Self::UrPk | Self::FaIr | Self::HeIl)
    }

    /// Whether this locale prefers year-first date order (`yyyy/m/d` or `yyyy-mm-dd`).
    pub const fn is_ymd_date(self) -> bool {
        matches!(
            self,
            Self::ZhCn | Self::ZhTw | Self::JaJp | Self::KoKr | Self::FaIr | Self::SvSe | Self::HuHu
        )
    }

    /// Whether this locale prefers day-first date order (`dd/mm/yyyy` or `dd.mm.yyyy`).
    pub const fn is_dmy_date(self) -> bool {
        !self.is_ymd_date() && !matches!(self, Self::EnUs | Self::FilPh)
    }

    /// Number separator culture for this locale.
    pub const fn culture(self) -> NumberCulture {
        match self {
            Self::ViVn => NumberCulture::VI_VN_PINNED,
            Self::EnUs => NumberCulture::EN_US,
            Self::ZhCn => NumberCulture::ZH_CN,
            Self::EsEs
            | Self::PtBr
            | Self::IdId
            | Self::DeDe
            | Self::TrTr
            | Self::ItIt
            | Self::NlNl
            | Self::RoRo
            | Self::ElGr
            | Self::DaDk => NumberCulture {
                decimal_sep: ',',
                group_sep: '.',
                list_sep: ';',
                locale: self,
            },
            Self::FrFr
            | Self::RuRu
            | Self::PlPl
            | Self::UkUa
            | Self::CsCz
            | Self::SvSe
            | Self::HuHu => NumberCulture {
                decimal_sep: ',',
                group_sep: ' ',
                list_sep: ';',
                locale: self,
            },
            Self::ZhTw
            | Self::HiIn
            | Self::ArSa
            | Self::BnBd
            | Self::UrPk
            | Self::JaJp
            | Self::KoKr
            | Self::ThTh
            | Self::FaIr
            | Self::MsMy
            | Self::FilPh
            | Self::HeIl => NumberCulture {
                decimal_sep: '.',
                group_sep: ',',
                list_sep: ',',
                locale: self,
            },
        }
    }

    /// Default currency symbol.
    pub const fn currency_symbol(self) -> &'static str {
        match self {
            Self::ViVn => "₫",
            Self::EnUs => "$",
            Self::ZhCn | Self::JaJp => "¥",
            Self::ZhTw => "NT$",
            Self::EsEs | Self::FrFr | Self::DeDe | Self::ItIt | Self::NlNl | Self::ElGr => "€",
            Self::HiIn => "₹",
            Self::ArSa | Self::FaIr => "﷼",
            Self::BnBd => "৳",
            Self::PtBr => "R$",
            Self::RuRu => "₽",
            Self::UrPk => "Rs",
            Self::IdId => "Rp",
            Self::TrTr => "₺",
            Self::KoKr => "₩",
            Self::ThTh => "฿",
            Self::PlPl => "zł",
            Self::UkUa => "₴",
            Self::MsMy => "RM",
            Self::FilPh => "₱",
            Self::RoRo => "lei",
            Self::CsCz => "Kč",
            Self::SvSe | Self::DaDk => "kr",
            Self::HuHu => "Ft",
            Self::HeIl => "₪",
        }
    }

    /// Default Excel currency SSF format string.
    pub const fn currency_format(self) -> &'static str {
        match self {
            Self::ViVn => "#,##0\\ \"₫\"",
            Self::EnUs => "\"$\"#,##0.00",
            Self::ZhCn => "\"¥\"#,##0.00",
            Self::ZhTw => "\"NT$\"#,##0",
            Self::JaJp => "\"¥\"#,##0",
            Self::KoKr => "\"₩\"#,##0",
            Self::HiIn => "\"₹\"#,##0.00",
            Self::BnBd => "\"৳\"#,##0.00",
            Self::PtBr => "\"R$\"#,##0.00",
            Self::IdId => "\"Rp\"#,##0",
            Self::ThTh => "\"฿\"#,##0.00",
            Self::MsMy => "\"RM\"#,##0.00",
            Self::FilPh => "\"₱\"#,##0.00",
            Self::HeIl => "\"₪\"#,##0.00",
            Self::UrPk => "\"Rs\"#,##0.00",
            Self::ArSa | Self::FaIr => "#,##0.00\\ \"﷼\"",
            Self::EsEs | Self::FrFr | Self::DeDe | Self::ItIt | Self::NlNl | Self::ElGr => {
                "#,##0.00\\ \"€\""
            }
            Self::RuRu => "#,##0.00\\ \"₽\"",
            Self::TrTr => "\"₺\"#,##0.00",
            Self::PlPl => "#,##0.00\\ \"zł\"",
            Self::UkUa => "#,##0.00\\ \"₴\"",
            Self::RoRo => "#,##0.00\\ \"lei\"",
            Self::CsCz => "#,##0.00\\ \"Kč\"",
            Self::SvSe | Self::DaDk => "#,##0.00\\ \"kr\"",
            Self::HuHu => "#,##0\\ \"Ft\"",
        }
    }

    /// Default Excel short date SSF format string.
    pub const fn short_date_format(self) -> &'static str {
        match self {
            Self::EnUs | Self::FilPh => "mm/dd/yyyy",
            Self::ZhCn | Self::ZhTw | Self::JaJp | Self::FaIr => "yyyy/m/d",
            Self::KoKr | Self::SvSe => "yyyy-mm-dd",
            Self::HuHu => "yyyy.mm.dd",
            Self::RuRu | Self::DeDe | Self::TrTr | Self::PlPl | Self::UkUa | Self::RoRo
            | Self::CsCz => "dd.mm.yyyy",
            Self::NlNl | Self::DaDk => "dd-mm-yyyy",
            Self::ViVn | Self::EsEs | Self::HiIn | Self::ArSa | Self::FrFr | Self::BnBd
            | Self::PtBr | Self::UrPk | Self::IdId | Self::ItIt | Self::ThTh | Self::MsMy
            | Self::ElGr | Self::HeIl => "dd/mm/yyyy",
        }
    }

    /// Default Excel short date + time SSF format string.
    pub const fn short_datetime_format(self) -> &'static str {
        match self {
            Self::EnUs | Self::FilPh => "mm/dd/yyyy h:mm",
            Self::ZhCn | Self::ZhTw | Self::JaJp | Self::FaIr => "yyyy/m/d h:mm",
            Self::KoKr | Self::SvSe => "yyyy-mm-dd h:mm",
            Self::HuHu => "yyyy.mm.dd h:mm",
            Self::RuRu | Self::DeDe | Self::TrTr | Self::PlPl | Self::UkUa | Self::RoRo
            | Self::CsCz => "dd.mm.yyyy h:mm",
            Self::NlNl | Self::DaDk => "dd-mm-yyyy h:mm",
            Self::ViVn | Self::EsEs | Self::HiIn | Self::ArSa | Self::FrFr | Self::BnBd
            | Self::PtBr | Self::UrPk | Self::IdId | Self::ItIt | Self::ThTh | Self::MsMy
            | Self::ElGr | Self::HeIl => "dd/mm/yyyy h:mm",
        }
    }

    /// Prefix used when generating default worksheet names.
    pub const fn default_sheet_prefix(self) -> &'static str {
        match self {
            Self::ViVn => "Trang tính ",
            Self::EnUs | Self::FilPh => "Sheet",
            Self::ZhCn => "工作表",
            Self::ZhTw => "工作表",
            Self::EsEs => "Hoja",
            Self::HiIn => "शीट",
            Self::ArSa => "ورقة",
            Self::FrFr => "Feuille",
            Self::BnBd => "শিট",
            Self::PtBr => "Planilha",
            Self::RuRu => "Лист",
            Self::UrPk => "شیٹ",
            Self::IdId => "Lembar",
            Self::DeDe => "Blatt",
            Self::JaJp => "シート",
            Self::TrTr => "Sayfa",
            Self::KoKr => "시트",
            Self::ItIt => "Foglio",
            Self::ThTh => "แผ่นงาน",
            Self::FaIr => "برگه",
            Self::PlPl => "Arkusz",
            Self::UkUa => "Аркуш",
            Self::NlNl => "Blad",
            Self::MsMy => "Helaian",
            Self::RoRo => "Foaie",
            Self::CsCz => "List",
            Self::ElGr => "Φύλλο",
            Self::SvSe => "Blad",
            Self::HuHu => "Munka",
            Self::HeIl => "גיליון",
            Self::DaDk => "Ark",
        }
    }
}

impl fmt::Display for LocaleId {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.tag())
    }
}

/// Target cell data format category for [`NumberCulture::normalize_input`], mirroring
/// ReoGrid's `CellDataFormatFlag`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum CellFormatKind {
    #[default]
    General,
    Number,
    Percent,
    Currency,
    Text,
    DateTime,
}

/// Locale separators governing number display, formula argument separators, and pinned `vi-VN` input parsing.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct NumberCulture {
    /// Decimal separator (`','` for `vi-VN`, `'.'` for `en-US` and `zh-CN`).
    pub decimal_sep: char,
    /// Thousands group separator (`'.'` for `vi-VN`, `','` for `en-US` and `zh-CN`).
    pub group_sep: char,
    /// Formula argument separator (`';'` for `vi-VN` display, `','` for `en-US`, `zh-CN`, and OpenXML storage).
    pub list_sep: char,
    /// Built-in locale profile for date/weekday/month/currency formatting.
    pub locale: LocaleId,
}

impl Default for NumberCulture {
    fn default() -> Self {
        Self::VI_VN_PINNED
    }
}

impl NumberCulture {
    /// Pinned `vi-VN` culture (`decimal_sep: ','`, `group_sep: '.'`, `list_sep: ';'`).
    pub const VI_VN_PINNED: Self = Self {
        decimal_sep: ',',
        group_sep: '.',
        list_sep: ';',
        locale: LocaleId::ViVn,
    };

    /// Standard `en-US` / invariant OpenXML culture (`decimal_sep: '.'`, `group_sep: ','`, `list_sep: ','`).
    pub const EN_US: Self = Self {
        decimal_sep: '.',
        group_sep: ',',
        list_sep: ',',
        locale: LocaleId::EnUs,
    };

    /// Simplified Chinese `zh-CN` culture (`decimal_sep: '.'`, `group_sep: ','`, `list_sep: ','`).
    pub const ZH_CN: Self = Self {
        decimal_sep: '.',
        group_sep: ',',
        list_sep: ',',
        locale: LocaleId::ZhCn,
    };

    /// Resolves a BCP-47 locale tag (`"vi-VN"`, `"en-US"`, `"zh-CN"`, ...) into a [`NumberCulture`].
    pub fn from_locale_id(locale_id: &str) -> Self {
        LocaleId::from_locale_tag_lossy(locale_id).culture()
    }

    /// Strict bare-number parser matching `NumberCulture.TryParseInput` in `NumberCulture.cs`
    /// (does NOT strip trailing `'%'`; tries `vi-VN` `(dec=',', grp='.')` first, then `(dec='.', grp=',')`).
    ///
    /// Examples:
    /// - `"1234,5"` -> `Some(1234.5)`
    /// - `"1.234,5"` -> `Some(1234.5)`
    /// - `"1.234"` -> `Some(1234.0)` (`vi-VN` thousands group of 3 digits!)
    /// - `"1,234"` -> `Some(1.234)` (`vi-VN` decimal comma!)
    /// - `"1234.5"`, `"3.14"`, `"0.123"`, `"1,234.5"` -> fallback dot-decimal (`1234.5`, `3.14`, `0.123`, `1234.5`)
    pub fn try_parse_number(text: &str) -> Option<f64> {
        let s = text.trim();
        if s.is_empty() {
            return None;
        }
        try_read_strict(s, ',', '.').or_else(|| try_read_strict(s, '.', ','))
    }

    /// Parses user-typed cell text using pinned `vi-VN` priority, supporting optional trailing `'%'`.
    ///
    /// - Ignores empty strings and formula inputs starting with `'='`.
    /// - When a trailing `'%'` is present (e.g. `"12,5%"`), returns `(0.125, true)` with the value
    ///   already divided by `100.0` (rounded to 15 significant digits) ready for `CellValue::Number`,
    ///   plus `is_percent = true` so callers can auto-assign a percentage display format on General cells.
    pub fn try_parse_pinned_input(text: &str) -> Option<(f64, bool)> {
        if text.is_empty() || text.starts_with('=') || text.trim_start().starts_with('=') {
            return None;
        }
        let (core, is_percent) = try_split_percent(text)?;
        let raw = Self::try_parse_number(core)?;
        let value = if is_percent {
            round_15_significant(raw / 100.0)
        } else {
            raw
        };
        Some((value, is_percent))
    }

    /// Detects when typed text is a valid number whose pinned `vi-VN` reading differs from the
    /// host machine's convention (`(machine_dec, machine_grp)`), matching `NumberCulture.TryGetMachineConflict`.
    ///
    /// For example, `"1,000"` on an `en-US` machine (`machine_dec = '.'`, `machine_grp = ','`)
    /// returns `Some((1.0, 1000.0))` (`pinned = 1.0`, `machine = 1000.0`).
    pub fn detect_machine_conflict(
        text: &str,
        machine_dec: char,
        machine_grp: char,
    ) -> Option<(f64, f64)> {
        if text.is_empty()
            || text.starts_with('=')
            || text.trim_start().starts_with('=')
            || machine_dec == machine_grp
        {
            return None;
        }
        let (core, _) = try_split_percent(text)?;
        let pinned = Self::try_parse_number(core)?;
        let machine = try_read_strict(core, machine_dec, machine_grp)?;
        if machine != pinned {
            Some((pinned, machine))
        } else {
            None
        }
    }

    /// Formats a number into the pinned `vi-VN` edit string opened in the cell editor
    /// (`NumberCulture.EditText`): decimal comma `','`, no grouping dots, 15-digit clean representation
    /// so committing without edits reads back the exact same `f64`.
    pub fn format_edit_text(value: f64) -> String {
        if !value.is_finite() {
            return value.to_string();
        }
        let clean = round_15_significant(value);
        if clean == 0.0 {
            return "0".to_string();
        }
        let mut s = format_invariant_plain_or_exp(clean);
        if let Some(dot_idx) = s.find('.') {
            s.replace_range(dot_idx..dot_idx + 1, ",");
        }
        s
    }

    /// Converts pinned `vi-VN` formatted number text (`shown`) to the host machine's separators
    /// (`(machine_dec, machine_grp)`) for clipboard interoperability with external apps such as Excel,
    /// matching `NumberCulture.ToMachineText`.
    pub fn to_machine_clipboard_text(
        shown: &str,
        machine_dec: char,
        machine_grp: char,
    ) -> String {
        if shown.is_empty()
            || (machine_dec == ',' && machine_grp == '.')
            || machine_dec == machine_grp
        {
            return shown.to_string();
        }
        let mut out = String::with_capacity(shown.len());
        for ch in shown.chars() {
            if ch == ',' {
                out.push(machine_dec);
            } else if ch == '.' {
                out.push(machine_grp);
            } else {
                out.push(ch);
            }
        }
        out
    }

    /// Port of `NumberCulture.CopyText`: converts `selected` editor text to machine separators
    /// ONLY if `selected` is actually a valid `vi-VN` number (with optional `%`); leaves arbitrary prose untouched.
    pub fn copy_text(selected: &str, machine_dec: char, machine_grp: char) -> String {
        let Some((core, _)) = try_split_percent(selected) else {
            return selected.to_string();
        };
        if try_read_strict(core, ',', '.').is_none() {
            return selected.to_string();
        }
        Self::to_machine_clipboard_text(selected, machine_dec, machine_grp)
    }

    /// Port of `NumberCulture.NormalizeInput`: rewrites typed text into the machine's number form
    /// when `try_parse_number` reads it differently from the machine culture:
    /// - Formulas starting with `'='` are returned verbatim.
    /// - `Text` and `DateTime` cells keep `text` verbatim (preserving leading zeros like `"0518431563"`).
    /// - Trailing `'%'` is rewritten only for `General` and `Percent` cells.
    pub fn normalize_input(
        text: &str,
        cell_format: CellFormatKind,
        machine_dec: char,
        machine_grp: char,
    ) -> String {
        if text.is_empty() || text.starts_with('=') {
            return text.to_string();
        }
        if matches!(cell_format, CellFormatKind::Text | CellFormatKind::DateTime) {
            return text.to_string();
        }
        let Some((core, percent)) = try_split_percent(text) else {
            return text.to_string();
        };
        if percent
            && !matches!(
                cell_format,
                CellFormatKind::General | CellFormatKind::Percent
            )
        {
            return text.to_string();
        }
        let Some(value) = Self::try_parse_number(core) else {
            return text.to_string();
        };

        // If the machine culture already reads `core` as the exact same number, keep `text` as typed.
        if machine_dec != machine_grp {
            if let Some(old) = try_read_machine_lenient(core, machine_dec, machine_grp) {
                if old == value {
                    return text.to_string();
                }
            }
        }

        let mut rewritten = format_invariant_plain_or_exp(value);
        if machine_dec != '.' {
            if let Some(dot_idx) = rewritten.find('.') {
                let mut dec_buf = [0u8; 4];
                let dec_str = machine_dec.encode_utf8(&mut dec_buf);
                rewritten.replace_range(dot_idx..dot_idx + 1, dec_str);
            }
        }

        if !is_plain_number_text(&rewritten, machine_dec) {
            return text.to_string();
        }
        if machine_dec != machine_grp {
            let Some(back) = try_read_machine_lenient(&rewritten, machine_dec, machine_grp) else {
                return text.to_string();
            };
            if back != value {
                return text.to_string();
            }
        }

        if percent {
            rewritten.push('%');
        }
        rewritten
    }
}

fn format_invariant_plain_or_exp(value: f64) -> String {
    if value == 0.0 {
        return "0".to_string();
    }
    let abs = value.abs();
    // Use uppercase 'E' scientific notation for extreme magnitudes so `IsPlainNumberText`
    // (which allows digits, decimal sep, '-', '+', 'E') accepts it identically to C# `"R"`.
    if !(1e-15..1e16).contains(&abs) {
        let raw = format!("{:E}", value);
        return raw;
    }
    value.to_string()
}

fn try_split_percent(text: &str) -> Option<(&str, bool)> {
    let trimmed = text.trim();
    let percent = trimmed.len() > 1 && trimmed.ends_with('%');
    let core = if percent {
        trimmed[..trimmed.len() - 1].trim_end()
    } else {
        trimmed
    };
    if core.is_empty() {
        None
    } else {
        Some((core, percent))
    }
}

fn is_plain_number_text(s: &str, dec: char) -> bool {
    for ch in s.chars() {
        if ch == dec {
            continue;
        }
        if !ch.is_ascii_digit() && ch != '-' && ch != '+' && ch != 'E' {
            return false;
        }
    }
    true
}

/// Strict number reader ported 1-to-1 from `NumberCulture.TryReadStrict`:
/// - Optional leading `'-'` or `'+'`.
/// - Optional exponent `'e'`/`'E'` followed by optional sign and `>= 1` ASCII digits.
/// - At most one `dec` separator.
/// - If `grp` appears in the integer part:
///   - First group has `1..=3` ASCII digits and **does NOT start with `'0'`**.
///   - Every subsequent group has **exact length `3`** of ASCII digits.
/// - Cannot have both empty integer and empty fractional parts.
pub fn try_read_strict(s: &str, dec: char, grp: char) -> Option<f64> {
    if s.is_empty() || dec == grp {
        return None;
    }
    let bytes = s.as_bytes();
    let (negative, start) = match bytes[0] {
        b'-' => (true, 1usize),
        b'+' => (false, 1usize),
        _ => (false, 0usize),
    };
    if start >= s.len() {
        return None;
    }

    let rest = &s[start..];
    let (mantissa, exponent) = match rest.find(['e', 'E']) {
        Some(e_rel) => {
            let exp = &rest[e_rel + 1..];
            if !is_exponent(exp) {
                return None;
            }
            (&rest[..e_rel], Some(exp))
        }
        None => (rest, None),
    };

    let invariant_mantissa = try_read_mantissa(mantissa, dec, grp)?;

    let mut canonical =
        String::with_capacity(invariant_mantissa.len() + exponent.map_or(0, |e| e.len() + 1) + 1);
    if negative {
        canonical.push('-');
    }
    canonical.push_str(&invariant_mantissa);
    if let Some(exp) = exponent {
        canonical.push('E');
        canonical.push_str(exp);
    }

    let val = canonical.parse::<f64>().ok()?;
    if !val.is_finite() {
        return None;
    }
    Some(if val == 0.0 { 0.0 } else { val })
}

/// Simulates `double.TryParse(core, NumberStyles.Float | NumberStyles.AllowThousands, machine)` for `normalize_input`.
fn try_read_machine_lenient(s: &str, machine_dec: char, machine_grp: char) -> Option<f64> {
    try_read_strict(s.trim(), machine_dec, machine_grp)
}

fn is_exponent(exponent: &str) -> bool {
    if exponent.is_empty() {
        return false;
    }
    let digits = match exponent.as_bytes()[0] {
        b'+' | b'-' => &exponent[1..],
        _ => exponent,
    };
    !digits.is_empty() && all_ascii_digits(digits)
}

fn try_read_mantissa(m: &str, dec: char, grp: char) -> Option<String> {
    if m.is_empty() {
        return None;
    }
    let (whole_raw, frac) = match m.find(dec) {
        Some(d_pos) => {
            let after = &m[d_pos + dec.len_utf8()..];
            if after.contains(dec) {
                return None;
            }
            (&m[..d_pos], after)
        }
        None => (m, ""),
    };

    if !all_ascii_digits(frac) {
        return None;
    }

    let whole_clean = if whole_raw.contains(grp) {
        let mut out = String::with_capacity(whole_raw.len());
        let mut iter = whole_raw.split(grp);
        let first = iter.next()?;
        if first.is_empty()
            || first.len() > 3
            || first.as_bytes()[0] == b'0'
            || !all_ascii_digits(first)
        {
            return None;
        }
        out.push_str(first);
        let mut saw_second = false;
        for group in iter {
            saw_second = true;
            if group.len() != 3 || !all_ascii_digits(group) {
                return None;
            }
            out.push_str(group);
        }
        if !saw_second {
            return None;
        }
        out
    } else {
        if !all_ascii_digits(whole_raw) {
            return None;
        }
        whole_raw.to_string()
    };

    if whole_clean.is_empty() && frac.is_empty() {
        return None;
    }

    let mut invariant = String::with_capacity(whole_clean.len().max(1) + frac.len() + 1);
    if whole_clean.is_empty() {
        invariant.push('0');
    } else {
        invariant.push_str(&whole_clean);
    }
    if !frac.is_empty() {
        invariant.push('.');
        invariant.push_str(frac);
    }
    Some(invariant)
}

#[inline]
fn all_ascii_digits(s: &str) -> bool {
    s.bytes().all(|b| b.is_ascii_digit())
}

/// Returns `true` when `s` is a signed or unsigned ASCII digit sequence with a significant leading
/// zero (such as `"0518431563"`, `"00123"`, `"00"`), whereas `"0"`, `"0,5"`, and `"0.5"` return `false`.
#[inline]
pub fn has_significant_leading_zero(s: &str) -> bool {
    let trimmed = s.trim();
    let bytes = trimmed.as_bytes();
    let digits = match bytes.first() {
        Some(b'+' | b'-') => &bytes[1..],
        _ => bytes,
    };
    digits.len() >= 2 && digits[0] == b'0' && digits.iter().all(u8::is_ascii_digit)
}

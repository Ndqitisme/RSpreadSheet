//! Excel Engineering `CONVERT(number, from_unit, to_unit)` with static zero-allocation unit
//! tables covering all 13 physical measurement systems plus SI decimal and IEC binary prefixes.

use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::value::EvalValue;

use super::{arg_num_no_bool, arg_text, finite_or_num};

#[derive(Clone, Copy, PartialEq, Eq)]
enum UnitGroup {
    Weight,
    Distance,
    Time,
    Pressure,
    Force,
    Energy,
    Power,
    Magnetism,
    Temperature,
    Volume,
    Area,
    Information,
    Speed,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum PrefixScale {
    None,
    Linear,
    Squared,
    Cubed,
}

#[derive(Clone, Copy)]
struct UnitSpec {
    symbol: &'static str,
    group: UnitGroup,
    /// Conversion factor to the canonical base unit of `group` (1.0 for temperature).
    factor: f64,
    prefix: PrefixScale,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum TempUnit {
    Celsius,
    Fahrenheit,
    Kelvin,
    Rankine,
    Reaumur,
}

impl TempUnit {
    #[inline]
    fn from_symbol(sym: &str) -> Option<Self> {
        match sym {
            "C" | "cel" => Some(Self::Celsius),
            "F" | "fah" => Some(Self::Fahrenheit),
            "K" | "kel" => Some(Self::Kelvin),
            "Rank" => Some(Self::Rankine),
            "Reau" => Some(Self::Reaumur),
            _ => None,
        }
    }

    #[inline]
    const fn is_absolute(self) -> bool {
        matches!(self, Self::Kelvin | Self::Rankine)
    }
}

/// Converts temperatures cleanly without introducing 273.15 round-trip cancellation drift
/// when staying within the freezing-point family (`C`, `F`, `Reau`).
fn convert_temperature(value: f64, from: TempUnit, to: TempUnit) -> f64 {
    if from == to {
        return value;
    }
    if from.is_absolute() || to.is_absolute() {
        let kelvin = match from {
            TempUnit::Kelvin => value,
            TempUnit::Rankine => value * 5.0 / 9.0,
            TempUnit::Celsius => value + 273.15,
            TempUnit::Fahrenheit => (value - 32.0) * 5.0 / 9.0 + 273.15,
            TempUnit::Reaumur => value * 5.0 / 4.0 + 273.15,
        };
        match to {
            TempUnit::Kelvin => kelvin,
            TempUnit::Rankine => kelvin * 9.0 / 5.0,
            TempUnit::Celsius => kelvin - 273.15,
            TempUnit::Fahrenheit => (kelvin - 273.15) * 9.0 / 5.0 + 32.0,
            TempUnit::Reaumur => (kelvin - 273.15) * 4.0 / 5.0,
        }
    } else {
        let celsius = match from {
            TempUnit::Fahrenheit => (value - 32.0) * 5.0 / 9.0,
            TempUnit::Reaumur => value * 5.0 / 4.0,
            TempUnit::Celsius | TempUnit::Kelvin | TempUnit::Rankine => value,
        };
        match to {
            TempUnit::Fahrenheit => celsius * 9.0 / 5.0 + 32.0,
            TempUnit::Reaumur => celsius * 4.0 / 5.0,
            TempUnit::Celsius | TempUnit::Kelvin | TempUnit::Rankine => celsius,
        }
    }
}

/// Looks up an SI decimal or IEC binary unit prefix multiplier, returning `(multiplier, is_binary)`.
/// Per Excel `CONVERT`, IEC binary prefixes (`ki`..`Yi`) are valid only on `Information` units.
fn lookup_prefix(prefix: &str) -> Option<(f64, bool)> {
    let val = match prefix {
        // SI decimal prefixes
        "Y" => (1e24, false),
        "Z" => (1e21, false),
        "E" => (1e18, false),
        "P" => (1e15, false),
        "T" => (1e12, false),
        "G" => (1e9, false),
        "M" => (1e6, false),
        "k" => (1e3, false),
        "h" => (1e2, false),
        "da" | "e" => (1e1, false),
        "d" => (1e-1, false),
        "c" => (1e-2, false),
        "m" => (1e-3, false),
        "u" => (1e-6, false),
        "n" => (1e-9, false),
        "p" => (1e-12, false),
        "f" => (1e-15, false),
        "a" => (1e-18, false),
        "z" => (1e-21, false),
        "y" => (1e-24, false),
        // IEC binary prefixes (Excel uses lowercase "ki" and restricts them to Information units)
        "Yi" => (1_208_925_819_614_629_174_706_176.0, true), // 2^80
        "Zi" => (1_180_591_620_717_411_303_424.0, true),     // 2^70
        "Ei" => (1_152_921_504_606_846_976.0, true),         // 2^60
        "Pi" => (1_125_899_906_842_624.0, true),             // 2^50
        "Ti" => (1_099_511_627_776.0, true),                 // 2^40
        "Gi" => (1_073_741_824.0, true),                     // 2^30
        "Mi" => (1_048_576.0, true),                         // 2^20
        "ki" => (1_024.0, true),                             // 2^10
        _ => return None,
    };
    Some(val)
}

const fn u(symbol: &'static str, group: UnitGroup, factor: f64, prefix: PrefixScale) -> UnitSpec {
    UnitSpec {
        symbol,
        group,
        factor,
        prefix,
    }
}

/// Complete static Excel `CONVERT` unit specification table.
const UNITS: &[UnitSpec] = &[
    // Weight & mass (base: gram)
    u("g", UnitGroup::Weight, 1.0, PrefixScale::Linear),
    u("sg", UnitGroup::Weight, 14593.902937206365, PrefixScale::None),
    u("lbm", UnitGroup::Weight, 453.592_37, PrefixScale::None),
    u("u", UnitGroup::Weight, 1.660_538_782e-24, PrefixScale::Linear),
    u("ozm", UnitGroup::Weight, 28.349_523_125, PrefixScale::None),
    u("grain", UnitGroup::Weight, 0.064_798_91, PrefixScale::None),
    u("cwt", UnitGroup::Weight, 45_359.237, PrefixScale::None),
    u("shweight", UnitGroup::Weight, 45_359.237, PrefixScale::None),
    u("uk_cwt", UnitGroup::Weight, 50_802.345_44, PrefixScale::None),
    u("lcwt", UnitGroup::Weight, 50_802.345_44, PrefixScale::None),
    u("hweight", UnitGroup::Weight, 50_802.345_44, PrefixScale::None),
    u("stone", UnitGroup::Weight, 6_350.293_18, PrefixScale::None),
    u("ton", UnitGroup::Weight, 907_184.74, PrefixScale::None),
    u("brton", UnitGroup::Weight, 1_016_046.908_8, PrefixScale::None),
    u("LTON", UnitGroup::Weight, 1_016_046.908_8, PrefixScale::None),
    u("uk_ton", UnitGroup::Weight, 1_016_046.908_8, PrefixScale::None),
    // Distance (base: meter)
    u("m", UnitGroup::Distance, 1.0, PrefixScale::Linear),
    u("mi", UnitGroup::Distance, 1_609.344, PrefixScale::None),
    u("Nmi", UnitGroup::Distance, 1_852.0, PrefixScale::None),
    u("in", UnitGroup::Distance, 0.0254, PrefixScale::None),
    u("ft", UnitGroup::Distance, 0.3048, PrefixScale::None),
    u("yd", UnitGroup::Distance, 0.9144, PrefixScale::None),
    u("ang", UnitGroup::Distance, 1e-10, PrefixScale::Linear),
    u("ell", UnitGroup::Distance, 1.143, PrefixScale::None),
    u("ly", UnitGroup::Distance, 9_460_730_472_580_800.0, PrefixScale::Linear),
    u("parsec", UnitGroup::Distance, 3.085_677_581_281_553_2e16, PrefixScale::Linear),
    u("pc", UnitGroup::Distance, 3.085_677_581_281_553_2e16, PrefixScale::Linear),
    u("Picapt", UnitGroup::Distance, 0.00035277777777777776, PrefixScale::None),
    u("Pica", UnitGroup::Distance, 0.00035277777777777776, PrefixScale::None),
    u("pica", UnitGroup::Distance, 0.004233333333333334, PrefixScale::None),
    u("survey_mi", UnitGroup::Distance, 1609.3472186944373, PrefixScale::None),
    // Time (base: second)
    u("yr", UnitGroup::Time, 31_557_600.0, PrefixScale::None),
    u("day", UnitGroup::Time, 86_400.0, PrefixScale::None),
    u("d", UnitGroup::Time, 86_400.0, PrefixScale::None),
    u("hr", UnitGroup::Time, 3_600.0, PrefixScale::None),
    u("mn", UnitGroup::Time, 60.0, PrefixScale::None),
    u("min", UnitGroup::Time, 60.0, PrefixScale::None),
    u("sec", UnitGroup::Time, 1.0, PrefixScale::Linear),
    u("s", UnitGroup::Time, 1.0, PrefixScale::Linear),
    // Pressure (base: Pascal)
    u("Pa", UnitGroup::Pressure, 1.0, PrefixScale::Linear),
    u("p", UnitGroup::Pressure, 1.0, PrefixScale::Linear),
    u("atm", UnitGroup::Pressure, 101_325.0, PrefixScale::Linear),
    u("at", UnitGroup::Pressure, 101_325.0, PrefixScale::Linear),
    u("mmHg", UnitGroup::Pressure, 133.322, PrefixScale::Linear),
    u("psi", UnitGroup::Pressure, 6894.757293168362, PrefixScale::None),
    u("Torr", UnitGroup::Pressure, 133.32236842105263, PrefixScale::None),
    // Force (base: Newton)
    u("N", UnitGroup::Force, 1.0, PrefixScale::Linear),
    u("dyn", UnitGroup::Force, 1e-5, PrefixScale::Linear),
    u("dy", UnitGroup::Force, 1e-5, PrefixScale::Linear),
    u("lbf", UnitGroup::Force, 4.448_221_615_260_5, PrefixScale::None),
    u("pond", UnitGroup::Force, 0.009_806_65, PrefixScale::Linear),
    // Energy (base: Joule)
    u("J", UnitGroup::Energy, 1.0, PrefixScale::Linear),
    u("e", UnitGroup::Energy, 1e-7, PrefixScale::Linear),
    u("c", UnitGroup::Energy, 4.184, PrefixScale::Linear),
    u("cal", UnitGroup::Energy, 4.1868, PrefixScale::Linear),
    u("eV", UnitGroup::Energy, 1.602_176_487e-19, PrefixScale::Linear),
    u("ev", UnitGroup::Energy, 1.602_176_487e-19, PrefixScale::Linear),
    u("HPh", UnitGroup::Energy, 2684519.537696173, PrefixScale::None),
    u("hh", UnitGroup::Energy, 2684519.537696173, PrefixScale::None),
    u("Wh", UnitGroup::Energy, 3_600.0, PrefixScale::Linear),
    u("wh", UnitGroup::Energy, 3_600.0, PrefixScale::Linear),
    u("flb", UnitGroup::Energy, 1.3558179483314003, PrefixScale::None),
    u("BTU", UnitGroup::Energy, 1_055.055_852_62, PrefixScale::None),
    u("btu", UnitGroup::Energy, 1_055.055_852_62, PrefixScale::None),
    // Power (base: Watt)
    u("HP", UnitGroup::Power, 745.6998715822702, PrefixScale::None),
    u("h", UnitGroup::Power, 745.6998715822702, PrefixScale::None),
    u("PS", UnitGroup::Power, 735.498_75, PrefixScale::None),
    u("W", UnitGroup::Power, 1.0, PrefixScale::Linear),
    u("w", UnitGroup::Power, 1.0, PrefixScale::Linear),
    // Magnetism (base: Tesla)
    u("T", UnitGroup::Magnetism, 1.0, PrefixScale::Linear),
    u("ga", UnitGroup::Magnetism, 1e-4, PrefixScale::Linear),
    // Temperature (handled by convert_temperature)
    u("C", UnitGroup::Temperature, 1.0, PrefixScale::None),
    u("cel", UnitGroup::Temperature, 1.0, PrefixScale::None),
    u("F", UnitGroup::Temperature, 1.0, PrefixScale::None),
    u("fah", UnitGroup::Temperature, 1.0, PrefixScale::None),
    u("K", UnitGroup::Temperature, 1.0, PrefixScale::Linear),
    u("kel", UnitGroup::Temperature, 1.0, PrefixScale::Linear),
    u("Rank", UnitGroup::Temperature, 1.0, PrefixScale::None),
    u("Reau", UnitGroup::Temperature, 1.0, PrefixScale::None),
    // Volume (base: cubic meter)
    u("tsp", UnitGroup::Volume, 0.000_004_928_921_593_75, PrefixScale::None),
    u("tspm", UnitGroup::Volume, 0.000_005, PrefixScale::None),
    u("tbs", UnitGroup::Volume, 0.000_014_786_764_781_25, PrefixScale::None),
    u("oz", UnitGroup::Volume, 0.000_029_573_529_562_5, PrefixScale::None),
    u("cup", UnitGroup::Volume, 0.000_236_588_236_5, PrefixScale::None),
    u("pt", UnitGroup::Volume, 0.000_473_176_473, PrefixScale::None),
    u("us_pt", UnitGroup::Volume, 0.000_473_176_473, PrefixScale::None),
    u("uk_pt", UnitGroup::Volume, 0.000_568_261_25, PrefixScale::Linear),
    u("qt", UnitGroup::Volume, 0.000_946_352_946, PrefixScale::None),
    u("uk_qt", UnitGroup::Volume, 0.001_136_522_5, PrefixScale::None),
    u("gal", UnitGroup::Volume, 0.003_785_411_784, PrefixScale::None),
    u("uk_gal", UnitGroup::Volume, 0.004_546_09, PrefixScale::None),
    u("l", UnitGroup::Volume, 0.001, PrefixScale::Linear),
    u("L", UnitGroup::Volume, 0.001, PrefixScale::Linear),
    u("lt", UnitGroup::Volume, 0.001, PrefixScale::Linear),
    u("ang3", UnitGroup::Volume, 1e-30, PrefixScale::Cubed),
    u("ang^3", UnitGroup::Volume, 1e-30, PrefixScale::Cubed),
    u("barrel", UnitGroup::Volume, 0.158_987_294_928, PrefixScale::None),
    u("bushel", UnitGroup::Volume, 0.035_239_070_166_88, PrefixScale::None),
    u("ft3", UnitGroup::Volume, 0.028_316_846_592, PrefixScale::None),
    u("ft^3", UnitGroup::Volume, 0.028_316_846_592, PrefixScale::None),
    u("in3", UnitGroup::Volume, 0.000_016_387_064, PrefixScale::None),
    u("in^3", UnitGroup::Volume, 0.000_016_387_064, PrefixScale::None),
    u("ly3", UnitGroup::Volume, 8.467866646237152e47, PrefixScale::None),
    u("ly^3", UnitGroup::Volume, 8.467866646237152e47, PrefixScale::None),
    u("m3", UnitGroup::Volume, 1.0, PrefixScale::Cubed),
    u("m^3", UnitGroup::Volume, 1.0, PrefixScale::Cubed),
    u("mi3", UnitGroup::Volume, 4168181825.4405794, PrefixScale::None),
    u("mi^3", UnitGroup::Volume, 4168181825.4405794, PrefixScale::None),
    u("yd3", UnitGroup::Volume, 0.764_554_857_984, PrefixScale::None),
    u("yd^3", UnitGroup::Volume, 0.764_554_857_984, PrefixScale::None),
    u("Nmi3", UnitGroup::Volume, 6_352_182_208.0, PrefixScale::None),
    u("Nmi^3", UnitGroup::Volume, 6_352_182_208.0, PrefixScale::None),
    u("Picapt3", UnitGroup::Volume, 4.390395661865569e-11, PrefixScale::None),
    u("Picapt^3", UnitGroup::Volume, 4.390395661865569e-11, PrefixScale::None),
    u("Pica3", UnitGroup::Volume, 4.390395661865569e-11, PrefixScale::None),
    u("Pica^3", UnitGroup::Volume, 4.390395661865569e-11, PrefixScale::None),
    u("GRT", UnitGroup::Volume, 2.831_684_659_2, PrefixScale::None),
    u("regton", UnitGroup::Volume, 2.831_684_659_2, PrefixScale::None),
    u("MTON", UnitGroup::Volume, 1.132_673_863_68, PrefixScale::None),
    // Area (base: square meter)
    u("uk_acre", UnitGroup::Area, 4_046.856_422_4, PrefixScale::None),
    u("us_acre", UnitGroup::Area, 4046.872609874252, PrefixScale::None),
    u("ang2", UnitGroup::Area, 1e-20, PrefixScale::Squared),
    u("ang^2", UnitGroup::Area, 1e-20, PrefixScale::Squared),
    u("ar", UnitGroup::Area, 100.0, PrefixScale::Linear),
    u("ft2", UnitGroup::Area, 0.092_903_04, PrefixScale::None),
    u("ft^2", UnitGroup::Area, 0.092_903_04, PrefixScale::None),
    u("ha", UnitGroup::Area, 10_000.0, PrefixScale::None),
    u("in2", UnitGroup::Area, 0.000_645_16, PrefixScale::None),
    u("in^2", UnitGroup::Area, 0.000_645_16, PrefixScale::None),
    u("ly2", UnitGroup::Area, 8.950542107481893e31, PrefixScale::None),
    u("ly^2", UnitGroup::Area, 8.950542107481893e31, PrefixScale::None),
    u("m2", UnitGroup::Area, 1.0, PrefixScale::Squared),
    u("m^2", UnitGroup::Area, 1.0, PrefixScale::Squared),
    u("Morgen", UnitGroup::Area, 2_500.0, PrefixScale::None),
    u("mi2", UnitGroup::Area, 2_589_988.110_336, PrefixScale::None),
    u("mi^2", UnitGroup::Area, 2_589_988.110_336, PrefixScale::None),
    u("Nmi2", UnitGroup::Area, 3_429_904.0, PrefixScale::None),
    u("Nmi^2", UnitGroup::Area, 3_429_904.0, PrefixScale::None),
    u("Picapt2", UnitGroup::Area, 1.244_521_604_938_271_6e-7, PrefixScale::None),
    u("Picapt^2", UnitGroup::Area, 1.244_521_604_938_271_6e-7, PrefixScale::None),
    u("Pica2", UnitGroup::Area, 1.244_521_604_938_271_6e-7, PrefixScale::None),
    u("Pica^2", UnitGroup::Area, 1.244_521_604_938_271_6e-7, PrefixScale::None),
    u("yd2", UnitGroup::Area, 0.836_127_36, PrefixScale::None),
    u("yd^2", UnitGroup::Area, 0.836_127_36, PrefixScale::None),
    // Information (base: bit)
    u("bit", UnitGroup::Information, 1.0, PrefixScale::Linear),
    u("byte", UnitGroup::Information, 8.0, PrefixScale::Linear),
    // Speed (base: m/s)
    u("admkn", UnitGroup::Speed, 0.5147733333333333, PrefixScale::None),
    u("kn", UnitGroup::Speed, 0.5144444444444445, PrefixScale::None),
    u("m/h", UnitGroup::Speed, 2.777_777_777_777_778e-4, PrefixScale::Linear),
    u("m/hr", UnitGroup::Speed, 2.777_777_777_777_778e-4, PrefixScale::Linear),
    u("m/s", UnitGroup::Speed, 1.0, PrefixScale::Linear),
    u("m/sec", UnitGroup::Speed, 1.0, PrefixScale::Linear),
    u("mph", UnitGroup::Speed, 0.447_04, PrefixScale::Linear),
];

struct ResolvedUnit {
    group: UnitGroup,
    symbol: &'static str,
    total_scale: f64,
}

/// Resolves a unit string with exact-match precedence before prefix+unit matching
/// (so `"pc"` resolves to parsec, not pico-calorie, and `"ha"` resolves to hectare).
fn resolve_unit(name: &str) -> Option<ResolvedUnit> {
    for spec in UNITS {
        if spec.symbol == name {
            return Some(ResolvedUnit {
                group: spec.group,
                symbol: spec.symbol,
                total_scale: spec.factor,
            });
        }
    }
    for spec in UNITS {
        if spec.prefix == PrefixScale::None {
            continue;
        }
        if let Some(prefix_str) = name.strip_suffix(spec.symbol) {
            if let Some((mult, is_binary)) = lookup_prefix(prefix_str) {
                if is_binary && spec.group != UnitGroup::Information {
                    continue;
                }
                let scaled_mult = match spec.prefix {
                    PrefixScale::None => continue,
                    PrefixScale::Linear => mult,
                    PrefixScale::Squared => mult * mult,
                    PrefixScale::Cubed => mult * mult * mult,
                };
                return Some(ResolvedUnit {
                    group: spec.group,
                    symbol: spec.symbol,
                    total_scale: scaled_mult * spec.factor,
                });
            }
        }
    }
    None
}

pub(super) fn fn_convert(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let value = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let from_str = match arg_text(session, &args[1]) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };
    let to_str = match arg_text(session, &args[2]) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };

    let (Some(from_u), Some(to_u)) = (resolve_unit(&from_str), resolve_unit(&to_str)) else {
        return EvalValue::error(CellError::NA);
    };
    if from_u.group != to_u.group {
        return EvalValue::error(CellError::NA);
    }

    if from_u.group == UnitGroup::Temperature {
        let (Some(ft), Some(tt)) = (
            TempUnit::from_symbol(from_u.symbol),
            TempUnit::from_symbol(to_u.symbol),
        ) else {
            return EvalValue::error(CellError::NA);
        };
        let converted =
            convert_temperature(value * from_u.total_scale, ft, tt) / to_u.total_scale;
        return finite_or_num(converted);
    }

    finite_or_num(value * from_u.total_scale / to_u.total_scale)
}

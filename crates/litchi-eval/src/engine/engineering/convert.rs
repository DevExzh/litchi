use crate::engine::{EvalCtx, evaluate_expression, to_number, to_text};
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

struct UnitInfo {
    category: &'static str,
    factor: f64,
}

fn unit(name: &str) -> Option<UnitInfo> {
    let (category, factor) = match name {
        "g" => ("weight", 1.0),
        "kg" => ("weight", 1000.0),
        "mg" => ("weight", 0.001),
        "lbm" => ("weight", 453.59237),
        "ozm" => ("weight", 28.349523125),
        "m" => ("distance", 1.0),
        "km" => ("distance", 1000.0),
        "cm" => ("distance", 0.01),
        "mm" => ("distance", 0.001),
        "in" => ("distance", 0.0254),
        "ft" => ("distance", 0.3048),
        "yd" => ("distance", 0.9144),
        "mi" => ("distance", 1609.344),
        "yr" => ("time", 31536000.0),
        "day" => ("time", 86400.0),
        "hr" => ("time", 3600.0),
        "mn" => ("time", 60.0),
        "sec" => ("time", 1.0),
        "Pa" => ("pressure", 1.0),
        "atm" => ("pressure", 101325.0),
        "mmHg" => ("pressure", 133.322368),
        "N" => ("force", 1.0),
        "dyn" => ("force", 0.00001),
        "lbf" => ("force", 4.4482216152605),
        "J" => ("energy", 1.0),
        "e" => ("energy", 1e-7),
        "cal" => ("energy", 4.1868),
        "BTU" => ("energy", 1055.05585),
        "W" => ("power", 1.0),
        "HP" => ("power", 745.69987158227),
        "T" => ("magnetism", 1.0),
        "ga" => ("magnetism", 0.0001),
        "C" | "F" | "K" => ("temp", 1.0),
        "l" | "L" => ("volume", 0.001),
        "gal" => ("volume", 0.003785411784),
        "qt" => ("volume", 0.000946352946),
        "pt" => ("volume", 0.000473176473),
        _ => return None,
    };
    Some(UnitInfo { category, factor })
}

pub(crate) fn eval_convert(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 3 {
        return Ok(CellValue::Error("CONVERT expects 3 arguments".to_string()));
    }

    let number = match to_number(&evaluate_expression(ctx, current_sheet, &args[0])?) {
        Some(n) => n,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };

    let from_unit = to_text(&evaluate_expression(ctx, current_sheet, &args[1])?);
    let to_unit = to_text(&evaluate_expression(ctx, current_sheet, &args[2])?);

    let from_info = match unit(&from_unit) {
        Some(i) => i,
        None => return Ok(CellValue::Error("#N/A".to_string())),
    };

    let to_info = match unit(&to_unit) {
        Some(i) => i,
        None => return Ok(CellValue::Error("#N/A".to_string())),
    };

    if from_info.category != to_info.category {
        return Ok(CellValue::Error("#N/A".to_string()));
    }

    if from_info.category == "temp" {
        let result = convert_temp(number, &from_unit, &to_unit);
        return Ok(CellValue::Float(result));
    }

    let result = number * (from_info.factor / to_info.factor);
    Ok(CellValue::Float(result))
}

fn convert_temp(val: f64, from: &str, to: &str) -> f64 {
    let kelvin = match from {
        "C" => val + 273.15,
        "F" => (val + 459.67) * 5.0 / 9.0,
        "K" => val,
        _ => val,
    };
    match to {
        "C" => kelvin - 273.15,
        "F" => kelvin * 9.0 / 5.0 - 459.67,
        "K" => kelvin,
        _ => kelvin,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser::Expr;

    fn num_expr(n: f64) -> Expr {
        if n == n.floor() {
            Expr::Literal(CellValue::Int(n as i64))
        } else {
            Expr::Literal(CellValue::Float(n))
        }
    }

    fn str_expr(s: &str) -> Expr {
        Expr::Literal(CellValue::String(s.to_string()))
    }

    #[test]
    fn test_eval_convert_weight() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 1 kg to grams
        let args = vec![num_expr(1.0), str_expr("kg"), str_expr("g")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 1000.0).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_distance() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 1 mile to meters
        let args = vec![num_expr(1.0), str_expr("mi"), str_expr("m")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 1609.344).abs() < 0.001),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_time() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 1 hour to seconds
        let args = vec![num_expr(1.0), str_expr("hr"), str_expr("sec")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 3600.0).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_temperature_c_to_f() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 0°C to Fahrenheit (32°F)
        let args = vec![num_expr(0.0), str_expr("C"), str_expr("F")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 32.0).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_temperature_f_to_c() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 212°F to Celsius (100°C)
        let args = vec![num_expr(212.0), str_expr("F"), str_expr("C")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 100.0).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_temperature_c_to_k() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 0°C to Kelvin (273.15K)
        let args = vec![num_expr(0.0), str_expr("C"), str_expr("K")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 273.15).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0), str_expr("kg")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3 arguments")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_convert_invalid_unit() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.0), str_expr("kg"), str_expr("invalid")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("#N/A")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_convert_incompatible_units() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Can't convert weight to distance
        let args = vec![num_expr(1.0), str_expr("kg"), str_expr("m")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("#N/A")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_convert_pressure() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 1 atm to Pa
        let args = vec![num_expr(1.0), str_expr("atm"), str_expr("Pa")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 101325.0).abs() < 1.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_force() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 1 lbf to Newtons
        let args = vec![num_expr(1.0), str_expr("lbf"), str_expr("N")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 4.448).abs() < 0.01),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_power() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 1 HP to Watts
        let args = vec![num_expr(1.0), str_expr("HP"), str_expr("W")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 745.7).abs() < 1.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_volume() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Convert 1 gallon to liters
        let args = vec![num_expr(1.0), str_expr("gal"), str_expr("l")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 3.785).abs() < 0.01),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_convert_non_numeric() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("not a number"), str_expr("kg"), str_expr("g")];
        let result = eval_convert(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("#VALUE!")),
            _ => panic!("Expected Error"),
        }
    }
}

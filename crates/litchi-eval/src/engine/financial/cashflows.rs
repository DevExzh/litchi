use crate::engine::{
    EvalCtx, evaluate_expression, flatten_range_expr, for_each_value_in_expr, numeric_inputs,
    to_bool, to_number,
};
use crate::parser::Expr;
use litchi_core::sheet::CellValue;
use litchi_core::sheet::Result;

use super::helpers::{
    future_value, number_arg, present_value, solve_irr, solve_rate, solve_xirr, xnpv,
};

pub(crate) fn eval_ddb(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 4 || args.len() > 5 {
        return Ok(CellValue::Error(
            "DDB expects 4 or 5 arguments (cost, salvage, life, period, [factor])".to_string(),
        ));
    }

    let cost = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("DDB cost is not numeric".to_string())),
    };
    let salvage = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("DDB salvage is not numeric".to_string())),
    };
    let life = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("DDB life is not numeric".to_string())),
    };
    let period = match number_arg(ctx, current_sheet, &args[3])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("DDB period is not numeric".to_string())),
    };
    let factor = if args.len() == 5 {
        match number_arg(ctx, current_sheet, &args[4])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("DDB factor is not numeric".to_string())),
        }
    } else {
        2.0
    };

    if cost <= 0.0 {
        return Ok(CellValue::Error(
            "DDB cost must be greater than 0".to_string(),
        ));
    }
    if salvage < 0.0 {
        return Ok(CellValue::Error("DDB salvage must be >= 0".to_string()));
    }
    if salvage > cost {
        return Ok(CellValue::Error("DDB salvage must be <= cost".to_string()));
    }
    if life <= 0.0 {
        return Ok(CellValue::Error(
            "DDB life must be greater than 0".to_string(),
        ));
    }
    if period <= 0.0 || period > life {
        return Ok(CellValue::Error(
            "DDB period must be > 0 and <= life".to_string(),
        ));
    }
    if factor <= 0.0 {
        return Ok(CellValue::Error(
            "DDB factor must be greater than 0".to_string(),
        ));
    }

    fn depreciation_step(book_value: f64, factor: f64, life: f64, salvage: f64) -> f64 {
        let mut depreciation = book_value * factor / life;
        let max_allowed = book_value - salvage;
        if depreciation > max_allowed {
            depreciation = max_allowed;
        }
        depreciation
    }

    let mut book_value = cost;
    let full_periods = period.floor();
    let fractional = period - full_periods;
    let mut depreciation = 0.0;

    if full_periods > 0.0 {
        for _ in 0..full_periods as i64 {
            depreciation = depreciation_step(book_value, factor, life, salvage);
            book_value -= depreciation;
        }
    }

    if fractional > 0.0 {
        let mut partial = depreciation_step(book_value, factor, life, salvage);
        partial *= fractional;
        let max_allowed = book_value - salvage;
        if partial > max_allowed {
            partial = max_allowed;
        }
        depreciation = partial;
    } else if full_periods == 0.0 {
        // Period less than 1: compute proportional first period only.
        let mut partial = depreciation_step(book_value, factor, life, salvage);
        partial *= period;
        let max_allowed = book_value - salvage;
        if partial > max_allowed {
            partial = max_allowed;
        }
        depreciation = partial;
    }

    Ok(CellValue::Float(depreciation))
}

pub(crate) fn eval_pv(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 5 {
        return Ok(CellValue::Error(
            "PV expects 3 to 5 arguments (rate, nper, pmt, [fv], [type])".to_string(),
        ));
    }

    let rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("PV rate is not numeric".to_string())),
    };
    let nper = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("PV nper is not numeric".to_string())),
    };
    let pmt = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("PV pmt is not numeric".to_string())),
    };

    let fv = if args.len() >= 4 {
        match number_arg(ctx, current_sheet, &args[3])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("PV fv is not numeric".to_string())),
        }
    } else {
        0.0
    };

    let typ = if args.len() == 5 {
        match number_arg(ctx, current_sheet, &args[4])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("PV type is not numeric".to_string())),
        }
    } else {
        0.0
    };

    let pv = present_value(rate, nper, pmt, fv, typ);
    Ok(CellValue::Float(pv))
}

pub(crate) fn eval_fv(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 5 {
        return Ok(CellValue::Error(
            "FV expects 3 to 5 arguments (rate, nper, pmt, [pv], [type])".to_string(),
        ));
    }

    let rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("FV rate is not numeric".to_string())),
    };
    let nper = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("FV nper is not numeric".to_string())),
    };
    let pmt = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("FV pmt is not numeric".to_string())),
    };

    let pv = if args.len() >= 4 {
        match number_arg(ctx, current_sheet, &args[3])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("FV pv is not numeric".to_string())),
        }
    } else {
        0.0
    };

    let typ = if args.len() == 5 {
        match number_arg(ctx, current_sheet, &args[4])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("FV type is not numeric".to_string())),
        }
    } else {
        0.0
    };

    let fv = future_value(rate, nper, pmt, pv, typ);
    Ok(CellValue::Float(fv))
}

pub(crate) fn eval_rate(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 6 {
        return Ok(CellValue::Error(
            "RATE expects 3 to 6 arguments (nper, pmt, pv, [fv], [type], [guess])".to_string(),
        ));
    }

    let nper = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("RATE nper is not numeric".to_string())),
    };
    let pmt = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("RATE pmt is not numeric".to_string())),
    };
    let pv = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("RATE pv is not numeric".to_string())),
    };

    let fv = if args.len() >= 4 {
        match number_arg(ctx, current_sheet, &args[3])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("RATE fv is not numeric".to_string())),
        }
    } else {
        0.0
    };

    let typ = if args.len() >= 5 {
        match number_arg(ctx, current_sheet, &args[4])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("RATE type is not numeric".to_string())),
        }
    } else {
        0.0
    };

    let guess = if args.len() == 6 {
        match number_arg(ctx, current_sheet, &args[5])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("RATE guess is not numeric".to_string())),
        }
    } else {
        0.1
    };

    let rate = solve_rate(nper, pmt, pv, fv, typ, guess);
    match rate {
        Some(r) => Ok(CellValue::Float(r)),
        None => Ok(CellValue::Error("RATE failed to converge".to_string())),
    }
}

pub(crate) fn eval_pduration(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 3 {
        return Ok(CellValue::Error(
            "PDURATION expects 3 arguments (rate, pv, fv)".to_string(),
        ));
    }

    let rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let pv = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let fv = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };

    if rate <= 0.0 || pv <= 0.0 || fv <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    let ratio = fv / pv;
    if ratio <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    let denom = (1.0 + rate).ln();
    if denom == 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    let periods = ratio.ln() / denom;
    if !periods.is_finite() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    Ok(CellValue::Float(periods))
}

pub(crate) fn eval_npv(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 2 {
        return Ok(CellValue::Error(
            "NPV expects at least 2 arguments (rate, value1, [value2], ...)".to_string(),
        ));
    }

    let rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("NPV rate is not numeric".to_string())),
    };

    let mut total = 0.0f64;
    let mut period = 1.0f64;

    for expr in &args[1..] {
        let range = flatten_range_expr(ctx, current_sheet, expr)?;
        for v in range.values {
            if let Some(cf) = to_number(&v) {
                let denom = (1.0 + rate).powf(period);
                total += cf / denom;
                period += 1.0;
            }
        }
    }

    Ok(CellValue::Float(total))
}

pub(crate) fn eval_irr(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.is_empty() || args.len() > 2 {
        return Ok(CellValue::Error(
            "IRR expects 1 or 2 arguments (values, [guess])".to_string(),
        ));
    }

    let range = flatten_range_expr(ctx, current_sheet, &args[0])?;
    let mut cash_flows = Vec::new();
    for v in range.values {
        if let Some(n) = to_number(&v) {
            cash_flows.push(n);
        }
    }

    if cash_flows.is_empty() {
        return Ok(CellValue::Error(
            "IRR requires at least one cash flow".to_string(),
        ));
    }

    let has_pos = cash_flows.iter().any(|v| *v > 0.0);
    let has_neg = cash_flows.iter().any(|v| *v < 0.0);
    if !has_pos || !has_neg {
        return Ok(CellValue::Error(
            "IRR requires at least one positive and one negative cash flow".to_string(),
        ));
    }

    let guess = if args.len() == 2 {
        match number_arg(ctx, current_sheet, &args[1])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("IRR guess is not numeric".to_string())),
        }
    } else {
        0.1
    };

    let irr = solve_irr(&cash_flows, guess);
    match irr {
        Some(r) => Ok(CellValue::Float(r)),
        None => Ok(CellValue::Error("IRR failed to converge".to_string())),
    }
}

pub(crate) fn eval_rri(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 3 {
        return Ok(CellValue::Error(
            "RRI expects 3 arguments (nper, pv, fv)".to_string(),
        ));
    }

    let nper = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let pv = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let fv = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };

    if nper <= 0.0 || pv <= 0.0 || fv <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    let growth = fv / pv;
    if growth <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    let rate = growth.powf(1.0 / nper) - 1.0;
    if !rate.is_finite() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    Ok(CellValue::Float(rate))
}

pub(crate) fn eval_xnpv(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 3 {
        return Ok(CellValue::Error(
            "XNPV expects 3 arguments (rate, values, dates)".to_string(),
        ));
    }

    let rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("XNPV rate is not numeric".to_string())),
    };

    let values_range = flatten_range_expr(ctx, current_sheet, &args[1])?;
    let dates_range = flatten_range_expr(ctx, current_sheet, &args[2])?;

    if values_range.values.len() != dates_range.values.len() || values_range.values.is_empty() {
        return Ok(CellValue::Error(
            "XNPV requires values and dates ranges of the same non-zero length".to_string(),
        ));
    }

    let mut cash_flows = Vec::new();
    let mut dates = Vec::new();

    for v in values_range.values {
        match v {
            CellValue::Error(_) => return Ok(v),
            CellValue::String(_) => return Ok(CellValue::Error("#VALUE!".into())),
            _ => cash_flows.push(to_number(&v).unwrap_or(0.0)),
        }
    }

    for v in dates_range.values {
        if let Some(n) = to_number(&v) {
            let n = n.trunc();
            if dates.first().is_some_and(|first| n < *first) {
                return Ok(CellValue::Error("#NUM!".into()));
            }
            dates.push(n);
        } else {
            return Ok(CellValue::Error(
                "XNPV dates must be numeric serials".to_string(),
            ));
        }
    }

    let npv = xnpv(rate, &cash_flows, &dates);
    Ok(CellValue::Float(npv))
}

pub(crate) fn eval_sln(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 3 {
        return Ok(CellValue::Error(
            "SLN expects 3 arguments (cost, salvage, life)".to_string(),
        ));
    }
    let cost = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let salvage = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let life = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) if v > 0.0 => v,
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    Ok(CellValue::Float((cost - salvage) / life))
}

pub(crate) fn eval_syd(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 4 {
        return Ok(CellValue::Error(
            "SYD expects 4 arguments (cost, salvage, life, per)".to_string(),
        ));
    }
    let cost = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let salvage = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let life = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) if v > 0.0 => v,
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let per = match number_arg(ctx, current_sheet, &args[3])? {
        Some(v) if v >= 1.0 && v <= life => v,
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let syd = ((cost - salvage) * (life - per + 1.0) * 2.0) / (life * (life + 1.0));
    Ok(CellValue::Float(syd))
}

pub(crate) fn eval_db(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 4 || args.len() > 5 {
        return Ok(CellValue::Error(
            "DB expects 4 or 5 arguments (cost, salvage, life, period, [month])".to_string(),
        ));
    }
    let cost = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let salvage = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let life = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) if v > 0.0 => v,
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let period = match number_arg(ctx, current_sheet, &args[3])? {
        Some(v) if v >= 1.0 && v <= life + 1.0 => v,
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let month = if args.len() == 5 {
        match number_arg(ctx, current_sheet, &args[4])? {
            Some(v) if (1.0..=12.0).contains(&v) => v,
            Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
            None => 12.0,
        }
    } else {
        12.0
    };

    if salvage < 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    let rate = ((1.0 - (salvage / cost).powf(1.0 / life)) * 1000.0).round() / 1000.0;

    let mut book_value = cost;
    let mut depreciation = 0.0;

    for p in 1..=(period.trunc() as i32) {
        if p == 1 {
            depreciation = cost * rate * month / 12.0;
        } else {
            depreciation = book_value * rate;
        }
        book_value -= depreciation;
    }

    if period.trunc() < period {
        // Handle fractional period if necessary, though Excel DB usually works on discrete periods
    }

    if period > life && month < 12.0 {
        // Last partial year if applicable
        let last_year_depr = book_value * rate * (12.0 - month) / 12.0;
        if period as i32 == (life as i32 + 1) {
            depreciation = last_year_depr;
        }
    }

    Ok(CellValue::Float(depreciation))
}

pub(crate) fn eval_nominal(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error(
            "NOMINAL expects 2 arguments (effect_rate, npery)".to_string(),
        ));
    }
    let effect_rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) if v > 0.0 => v,
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let npery = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) if v >= 1.0 => v.trunc(),
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let nominal = npery * ((1.0 + effect_rate).powf(1.0 / npery) - 1.0);
    Ok(CellValue::Float(nominal))
}

pub(crate) fn eval_effect(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error(
            "EFFECT expects 2 arguments (nominal_rate, npery)".to_string(),
        ));
    }
    let nominal_rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) if v > 0.0 => v,
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let npery = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) if v >= 1.0 => v.trunc(),
        Some(_) => return Ok(CellValue::Error("#NUM!".to_string())),
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let effect = (1.0 + nominal_rate / npery).powf(npery) - 1.0;
    Ok(CellValue::Float(effect))
}

pub(crate) fn eval_xirr(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 2 || args.len() > 3 {
        return Ok(CellValue::Error(
            "XIRR expects 2 or 3 arguments (values, dates, [guess])".to_string(),
        ));
    }

    let values_range = flatten_range_expr(ctx, current_sheet, &args[0])?;
    let dates_range = flatten_range_expr(ctx, current_sheet, &args[1])?;

    if values_range.values.len() != dates_range.values.len() || values_range.values.is_empty() {
        return Ok(CellValue::Error(
            "XIRR requires values and dates ranges of the same non-zero length".to_string(),
        ));
    }

    let mut cash_flows = Vec::new();
    let mut dates = Vec::new();

    for v in values_range.values {
        if let Some(n) = to_number(&v) {
            cash_flows.push(n);
        } else {
            cash_flows.push(0.0);
        }
    }

    for v in dates_range.values {
        if let Some(n) = to_number(&v) {
            dates.push(n);
        } else {
            return Ok(CellValue::Error(
                "XIRR dates must be numeric serials".to_string(),
            ));
        }
    }

    let has_pos = cash_flows.iter().any(|v| *v > 0.0);
    let has_neg = cash_flows.iter().any(|v| *v < 0.0);
    if !has_pos || !has_neg {
        return Ok(CellValue::Error(
            "XIRR requires at least one positive and one negative cash flow".to_string(),
        ));
    }

    let guess = if args.len() == 3 {
        match number_arg(ctx, current_sheet, &args[2])? {
            Some(v) => v,
            None => return Ok(CellValue::Error("XIRR guess is not numeric".to_string())),
        }
    } else {
        0.1
    };

    let irr = solve_xirr(&cash_flows, &dates, guess);
    match irr {
        Some(r) => Ok(CellValue::Float(r)),
        None => Ok(CellValue::Error("XIRR failed to converge".to_string())),
    }
}

fn payment(rate: f64, periods: f64, present: f64, future: f64, due: f64) -> f64 {
    if rate == 0.0 {
        return -(present + future) / periods;
    }
    let growth = if rate > -1.0 {
        (periods * rate.ln_1p()).exp_m1()
    } else {
        (1.0 + rate).powf(periods) - 1.0
    };
    -(present * (growth + 1.0) + future) * rate / growth / (1.0 + rate * due)
}

pub(crate) fn eval_pmt(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 5 {
        return Ok(CellValue::Error(
            "PMT expects 3 to 5 arguments (rate, nper, pv, [fv], [type])".to_string(),
        ));
    }

    numeric_inputs(
        ctx,
        current_sheet,
        args,
        |[rate, periods, present, future, typ]| {
            // Zero periods divide by zero without interest; with interest
            // Excel reports #NUM!.
            if periods == 0.0 {
                return CellValue::Error(if rate == 0.0 { "#DIV/0!" } else { "#NUM!" }.into());
            }
            CellValue::Float(payment(
                rate,
                periods,
                present,
                future,
                f64::from(typ != 0.0),
            ))
        },
    )
}

pub(crate) fn eval_ipmt(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 4 || args.len() > 6 {
        return Ok(CellValue::Error(
            "IPMT expects 4 to 6 arguments (rate, per, nper, pv, [fv], [type])".to_string(),
        ));
    }

    payment_part(ctx, current_sheet, args, false)
}

pub(crate) fn eval_ppmt(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 4 || args.len() > 6 {
        return Ok(CellValue::Error(
            "PPMT expects 4 to 6 arguments (rate, per, nper, pv, [fv], [type])".to_string(),
        ));
    }

    payment_part(ctx, current_sheet, args, true)
}

fn payment_part(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    principal: bool,
) -> Result<CellValue> {
    // IPMT and PPMT insert the current period before the total number
    // of periods. Both portions must use the same scheduled payment.
    numeric_inputs(
        ctx,
        current_sheet,
        args,
        |[rate, period, periods, present, future, typ]| {
            if period < 1.0 || period > periods {
                return CellValue::Error("#NUM!".into());
            }
            let due = f64::from(typ != 0.0);
            let pmt = payment(rate, periods, present, future, due);
            let interest = if period == 1.0 && due == 1.0 {
                0.0
            } else {
                let balance = future_value(rate, period - 1.0, pmt, present, due);
                balance * rate / (1.0 + rate * due)
            };
            CellValue::Float(if principal { pmt - interest } else { interest })
        },
    )
}

pub(crate) fn eval_ispmt(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 4 {
        return Ok(CellValue::Error(
            "ISPMT expects 4 arguments (rate, per, nper, pv)".to_string(),
        ));
    }

    let rate = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let per = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let nper = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let pv = match number_arg(ctx, current_sheet, &args[3])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };

    // ISPMT calculates interest for a loan with even principal payments
    let interest = -pv * rate * (1.0 - per / nper);
    Ok(CellValue::Float(interest))
}

pub(crate) fn eval_nper(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 5 {
        return Ok(CellValue::Error(
            "NPER expects 3 to 5 arguments (rate, pmt, pv, [fv], [type])".to_string(),
        ));
    }

    numeric_inputs(ctx, current_sheet, args, |[rate, pmt, pv, fv, typ]| {
        if rate == 0.0 {
            return if pmt == 0.0 {
                CellValue::Error("#DIV/0!".into())
            } else {
                CellValue::Float(-(pv + fv) / pmt)
            };
        }
        let amount = pmt * (1.0 + rate * f64::from(typ != 0.0));
        // Either sign convention is valid when the ratio is positive.
        let ratio = (amount - fv * rate) / (amount + pv * rate);
        if ratio <= 0.0 || rate <= -1.0 {
            return CellValue::Error("#NUM!".into());
        }
        CellValue::Float(ratio.ln() / rate.ln_1p())
    })
}

pub(crate) fn eval_mirr(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 3 {
        return Ok(CellValue::Error(
            "MIRR expects 3 arguments (values, finance_rate, reinvest_rate)".to_string(),
        ));
    }

    let mut rates = [0.0; 2];
    for (arg, slot) in args[1..].iter().zip(&mut rates) {
        let value = evaluate_expression(ctx, current_sheet, arg)?;
        if matches!(value, CellValue::Error(_)) {
            return Ok(value);
        }
        let Some(rate) = crate::engine::bin_op::arithmetic(&value, ctx.into())? else {
            return Ok(CellValue::Error("#VALUE!".into()));
        };
        *slot = rate;
    }
    let [finance_rate, reinvest_rate] = rates;
    // Each numeric cell advances the period, including a zero cash flow.
    // The first outflow is already at the start and receives no discount.
    let mut periods = 0_usize;
    let mut discount = 1.0;
    let mut present_cost = 0.0;
    let mut future_income = 0.0;
    let mut error = None;
    for_each_value_in_expr(ctx, current_sheet, &args[0], |value| {
        if let Some(flow) = to_number(value) {
            future_income *= 1.0 + reinvest_rate;
            if flow < 0.0 {
                present_cost -= flow / discount;
            } else {
                future_income += flow;
            }
            discount *= 1.0 + finance_rate;
            periods += 1;
        } else if matches!(value, CellValue::Error(_)) && error.is_none() {
            error = Some(value.clone());
        }
        Ok(())
    })?;
    if let Some(error) = error {
        return Ok(error);
    }
    if periods < 2 || present_cost == 0.0 || finance_rate == -1.0 || reinvest_rate == -1.0 {
        return Ok(CellValue::Error("#DIV/0!".into()));
    }
    let result = (future_income / present_cost).powf(1.0 / (periods - 1) as f64) - 1.0;
    if !result.is_finite() {
        return Ok(CellValue::Error("#NUM!".into()));
    }
    Ok(CellValue::Float(result))
}

pub(crate) fn eval_fvschedule(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error(
            "FVSCHEDULE expects 2 arguments (principal, schedule)".to_string(),
        ));
    }

    let mut result = 0.0;
    if let Some(error) = crate::engine::fill_numeric_inputs(
        ctx,
        current_sheet,
        &args[..1],
        std::slice::from_mut(&mut result),
        false,
    )? {
        return Ok(error);
    }
    let error =
        crate::engine::aggregate::sum::series_numbers(ctx, current_sheet, &args[1], |rate| {
            result *= 1.0 + rate
        })?;
    Ok(error.unwrap_or(CellValue::Float(result)))
}

pub(crate) fn eval_dollarde(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error("DOLLARDE expects 2 arguments".to_string()));
    }
    let dollar = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let fraction = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v.trunc() as i32,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };

    if fraction < 0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    if fraction == 0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }

    let int_part = dollar.trunc();
    let rem = (dollar - int_part).abs();

    let digits = (fraction as f64).log10().ceil() as i32;
    let result = int_part + (rem * 10.0f64.powi(digits)) / fraction as f64;

    Ok(CellValue::Float(result))
}

pub(crate) fn eval_dollarfr(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error("DOLLARFR expects 2 arguments".to_string()));
    }
    let dollar = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let fraction = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v.trunc() as i32,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };

    if fraction < 0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    if fraction == 0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }

    let int_part = dollar.trunc();
    let rem = (dollar - int_part).abs();
    let digits = (fraction as f64).log10().ceil() as i32;
    let result = int_part + (rem * fraction as f64) / 10.0f64.powi(digits);
    Ok(CellValue::Float(result))
}

pub(crate) fn eval_vdb(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() < 5 || args.len() > 7 {
        return Ok(CellValue::Error(
            "VDB expects 5 to 7 arguments (cost, salvage, life, start_period, end_date, [factor], [no_switch])"
                .to_string(),
        ));
    }

    let cost = match number_arg(ctx, current_sheet, &args[0])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let salvage = match number_arg(ctx, current_sheet, &args[1])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let life = match number_arg(ctx, current_sheet, &args[2])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let start_period = match number_arg(ctx, current_sheet, &args[3])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let end_period = match number_arg(ctx, current_sheet, &args[4])? {
        Some(v) => v,
        None => return Ok(CellValue::Error("#VALUE!".to_string())),
    };

    let factor = if args.len() >= 6 {
        (number_arg(ctx, current_sheet, &args[5])?).unwrap_or(2.0)
    } else {
        2.0
    };

    let no_switch = if args.len() == 7 {
        to_bool(&evaluate_expression(ctx, current_sheet, &args[6])?)
    } else {
        false
    };

    if cost < 0.0
        || salvage < 0.0
        || life <= 0.0
        || start_period < 0.0
        || end_period < start_period
        || end_period > life
        || factor <= 0.0
    {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    // Simplified VDB implementation: variable declining balance
    // This is a complex function involving potential switch to SLN.
    // For now, implementing a basic version.
    let rate = factor / life;
    let mut current_value = cost;
    let mut total_depreciation = 0.0;

    for i in 0..(end_period.ceil() as i32) {
        let period_start = i as f64;
        let period_end = (i + 1) as f64;

        let p_start = start_period.max(period_start);
        let p_end = end_period.min(period_end);

        if p_start < p_end {
            let period_depr = if !no_switch
                && (current_value - salvage) < (current_value / (life - period_start))
            {
                // Switch to SLN
                (current_value - salvage) / (life - period_start)
            } else {
                current_value * rate
            };

            let fraction = p_end - p_start;
            let amount = (period_depr * fraction).min(current_value - salvage);
            total_depreciation += amount;
        }

        let full_period_depr =
            if !no_switch && (current_value - salvage) < (current_value / (life - period_start)) {
                (current_value - salvage) / (life - period_start)
            } else {
                current_value * rate
            };
        current_value -= full_period_depr.min(current_value - salvage);
    }

    Ok(CellValue::Float(total_depreciation))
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

    #[test]
    fn test_eval_pv() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // PV of $1000 payments for 5 years at 5%
        let args = vec![num_expr(0.05), num_expr(5.0), num_expr(-1000.0)];
        let result = eval_pv(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 4329.48).abs() < 1.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_fv() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // FV of $1000 payments for 5 years at 5%
        let args = vec![num_expr(0.05), num_expr(5.0), num_expr(-1000.0)];
        let result = eval_fv(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 5525.63).abs() < 1.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_pmt() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // PMT to pay off $10000 over 5 years at 5%
        let args = vec![num_expr(0.05), num_expr(5.0), num_expr(10000.0)];
        let result = eval_pmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - (-2309.75)).abs() < 1.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_nper() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // NPER to pay off $10000 loan with $2309.75 payments at 5%
        // PV is negative (loan received), PMT is positive (payment made)
        let args = vec![num_expr(0.05), num_expr(2309.75), num_expr(-10000.0)];
        let result = eval_nper(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 5.0).abs() < 0.1),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_sln() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Straight-line depreciation: cost=10000, salvage=1000, life=5
        let args = vec![num_expr(10000.0), num_expr(1000.0), num_expr(5.0)];
        let result = eval_sln(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 1800.0).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_syd() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Sum of years' digits depreciation: cost=10000, salvage=1000, life=5, period=1
        let args = vec![
            num_expr(10000.0),
            num_expr(1000.0),
            num_expr(5.0),
            num_expr(1.0),
        ];
        let result = eval_syd(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 3000.0).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_ddb() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Double declining balance: cost=10000, salvage=1000, life=5, period=1
        let args = vec![
            num_expr(10000.0),
            num_expr(1000.0),
            num_expr(5.0),
            num_expr(1.0),
        ];
        let result = eval_ddb(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 4000.0).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_nominal() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // NOMINAL rate from 5% effective rate with 4 periods/year
        let args = vec![num_expr(0.05), num_expr(4.0)];
        let result = eval_nominal(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 0.049089).abs() < 1e-5),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_effect() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // EFFECT rate from 5% nominal rate with 4 periods/year
        let args = vec![num_expr(0.05), num_expr(4.0)];
        let result = eval_effect(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 0.050945).abs() < 1e-5),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_rri() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // RRI for 10000 growing to 15000 over 5 periods
        let args = vec![num_expr(5.0), num_expr(10000.0), num_expr(15000.0)];
        let result = eval_rri(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 0.084472).abs() < 1e-5),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_pduration() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // PDURATION for 10000 growing to 15000 at 8.4472%
        let args = vec![num_expr(0.084472), num_expr(10000.0), num_expr(15000.0)];
        let result = eval_pduration(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 5.0).abs() < 0.1),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_npv() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // NPV with 10% rate and cash flows -1000, 300, 400, 500
        // NPV = -1000/(1.1)^1 + 300/(1.1)^2 + 400/(1.1)^3 + 500/(1.1)^4
        // NPV = -909.09 + 247.93 + 300.53 + 341.51 = -19.12
        let args = vec![
            num_expr(0.10),
            num_expr(-1000.0),
            num_expr(300.0),
            num_expr(400.0),
            num_expr(500.0),
        ];
        let result = eval_npv(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - (-19.12)).abs() < 1.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_ispmt() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // ISPMT for a loan at 10% rate, period 1 of 4, PV=10000
        let args = vec![
            num_expr(0.10),
            num_expr(1.0),
            num_expr(4.0),
            num_expr(10000.0),
        ];
        let result = eval_ispmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - (-750.0)).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_fvschedule() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // FVSCHEDULE with principal 10000 and single rate 0.05
        // Note: Multi-rate schedules require range expressions which need
        // full sheet context; testing with single rate value here.
        let args = vec![num_expr(10000.0), num_expr(0.05)];
        let result = eval_fvschedule(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => {
                // 10000 * 1.05 = 10500
                assert!((v - 10500.0).abs() < 0.01)
            },
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_dollarde() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // DOLLARDE: 1.02 with fraction 16 = 1 + 2/16 = 1.125
        let args = vec![num_expr(1.02), num_expr(16.0)];
        let result = eval_dollarde(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 1.125).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_dollarfr() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // DOLLARFR: 1.125 with fraction 16 = 1.02
        let args = vec![num_expr(1.125), num_expr(16.0)];
        let result = eval_dollarfr(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 1.02).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    // Additional tests for uncovered functions

    #[test]
    fn test_eval_db() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // DB: cost=10000, salvage=1000, life=5, period=1, month=12
        let args = vec![
            num_expr(10000.0),
            num_expr(1000.0),
            num_expr(5.0),
            num_expr(1.0),
            num_expr(12.0),
        ];
        let result = eval_db(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => {
                // DB uses fixed declining balance
                assert!(v > 0.0 && v < 5000.0);
            },
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_db_default_month() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // DB with default month=12
        let args = vec![
            num_expr(10000.0),
            num_expr(1000.0),
            num_expr(5.0),
            num_expr(1.0),
        ];
        let result = eval_db(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!(v > 0.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_db_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(10000.0), num_expr(1000.0)];
        let result = eval_db(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 4 or 5")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_ipmt() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // IPMT for period 1 of 5-year loan at 5% with PV=10000
        let args = vec![
            num_expr(0.05),
            num_expr(1.0),
            num_expr(5.0),
            num_expr(10000.0),
        ];
        let result = eval_ipmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => {
                // Interest portion should be negative and around -500 for first period
                assert!(v < 0.0 && v > -600.0);
            },
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_ipmt_with_fv() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // IPMT with FV and type (beginning of period)
        let args = vec![
            num_expr(0.05),
            num_expr(1.0),
            num_expr(5.0),
            num_expr(10000.0),
            num_expr(0.0),
            num_expr(1.0),
        ];
        let result = eval_ipmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!(v.is_finite()),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn principal_and_interest_add_up_to_the_payment() {
        use crate::parser::parse_expression;
        let engine = crate::engine::test_helpers::TestEngine::new();
        engine.set_cell("Sheet1", 1, 1, CellValue::Error("#N/A".into()));
        let calculate = |formula: &str| {
            let expr = parse_expression("Sheet1", formula).unwrap();
            evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap()
        };
        for (formula, expected) in [
            ("PPMT(1.1,2,2,4)", -2.7096774193548385),
            ("PPMT(0,2,4,100,20,1)", -30.0),
            ("IPMT(0.04,1,10,100,0,TRUE)", 0.0),
            (r#"PMT("0.01","12","200","-300",TRUE)"#, 5.82661274042987),
            (r#"NPER("0.01",TRUE,"10",-20)"#, 8.744571238244413),
            ("NPER(0.01,PMT(0.01,12,200),200)", 12.0),
        ] {
            let result = calculate(formula);
            let n = to_number(&result).unwrap_or_else(|| panic!("{formula}: {result:?}"));
            assert!((n - expected).abs() < 1e-10, "{formula}: {n}");
        }
        for due in [0, 1] {
            for period in 1..=4 {
                let part = format!("0.07,{period},4,100,10,{due}");
                let check = format!("PPMT({part})+IPMT({part})-PMT(0.07,4,100,10,{due})");
                assert!(
                    to_number(&calculate(&check)).unwrap().abs() < 1e-10,
                    "{check}"
                );
            }
        }
        for (formula, error) in [
            ("PMT(0,0,20)", "#DIV/0!"),
            ("PMT(0.1,0,100)", "#NUM!"),
            ("PPMT(0,0,4,20)", "#NUM!"),
            ("IPMT(0,5,4,20)", "#NUM!"),
            ("NPER(0.01,A1,-200,300)", "#N/A"),
            (r#"PMT(0.01,12,200,-300,"TRUE")"#, "#VALUE!"),
        ] {
            assert_eq!(
                calculate(formula),
                CellValue::Error(error.into()),
                "{formula}"
            );
        }
    }

    #[test]
    fn test_eval_ppmt() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // PPMT for period 1 of 5-year loan at 5% with PV=10000
        let args = vec![
            num_expr(0.05),
            num_expr(1.0),
            num_expr(5.0),
            num_expr(10000.0),
        ];
        let result = eval_ppmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => {
                // Principal portion should be negative
                assert!(v < 0.0);
            },
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_rate() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // RATE for 5-year loan with payments of 2309.75 and PV=10000
        let args = vec![num_expr(5.0), num_expr(-2309.75), num_expr(10000.0)];
        let result = eval_rate(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => {
                // Rate should be around 5%
                assert!((v - 0.05).abs() < 0.01);
            },
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_rate_with_fv() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // RATE with FV and guess
        let args = vec![
            num_expr(5.0),
            num_expr(-2309.75),
            num_expr(10000.0),
            num_expr(0.0),
            num_expr(0.0),
            num_expr(0.1),
        ];
        let result = eval_rate(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!(v > 0.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_irr_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // IRR with no args
        let args: Vec<Expr> = vec![];
        let result = eval_irr(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 or 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_mirr_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // MIRR with no args
        let args: Vec<Expr> = vec![];
        let result = eval_mirr(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_xirr_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // XIRR with 1 arg
        let args = vec![num_expr(-1000.0)];
        let result = eval_xirr(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2 or 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_xnpv_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // XNPV with 2 args
        let args = vec![num_expr(0.05), num_expr(-1000.0)];
        let result = eval_xnpv(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_vdb() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // VDB: cost=10000, salvage=1000, life=5, start_period=0, end_period=1
        let args = vec![
            num_expr(10000.0),
            num_expr(1000.0),
            num_expr(5.0),
            num_expr(0.0),
            num_expr(1.0),
        ];
        let result = eval_vdb(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => {
                // VDB depreciation should be positive
                assert!(v > 0.0);
            },
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_vdb_full() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // VDB with all optional arguments
        let args = vec![
            num_expr(10000.0),
            num_expr(1000.0),
            num_expr(5.0),
            num_expr(0.0),
            num_expr(1.0),
            num_expr(2.0), // factor
            num_expr(0.0), // no_switch
        ];
        let result = eval_vdb(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!(v > 0.0),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_vdb_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(10000.0), num_expr(1000.0), num_expr(5.0)];
        let result = eval_vdb(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 5 to 7")),
            _ => panic!("Expected Error"),
        }
    }

    // Error case tests

    #[test]
    fn test_eval_pv_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_pv(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3 to 5")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_fv_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_fv(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3 to 5")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_pmt_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_pmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3 to 5")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_npv_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_npv(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects at least 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_sln_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(10000.0)];
        let result = eval_sln(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_syd_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(10000.0), num_expr(1000.0)];
        let result = eval_syd(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 4")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_ddb_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(10000.0)];
        let result = eval_ddb(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 4 or 5")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_nominal_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_nominal(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_effect_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_effect(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_rri_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(5.0)];
        let result = eval_rri(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_pduration_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_pduration(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_dollarde_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.02)];
        let result = eval_dollarde(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_dollarfr_invalid_fraction() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(1.125), num_expr(0.0)]; // Invalid fraction
        let result = eval_dollarfr(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("#DIV/0!")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_fvschedule_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(10000.0)];
        let result = eval_fvschedule(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 2")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_ipmt_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_ipmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 4 to 6")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_ppmt_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(0.05)];
        let result = eval_ppmt(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 4 to 6")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_rate_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(5.0)];
        let result = eval_rate(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 3 to 6")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_irr_requires_mixed_cash_flows() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Set up cells with all positive cash flows
        engine.set_cell("Sheet1", 0, 0, CellValue::Float(1000.0));
        engine.set_cell("Sheet1", 1, 0, CellValue::Float(100.0));
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 1,
            end_col: 0,
        });
        let result = eval_irr(ctx, "Sheet1", &[range]).unwrap();
        match result {
            CellValue::Error(e) => {
                assert!(e.contains("requires at least one positive and one negative"))
            },
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn mirr_discounts_from_the_first_period_and_reinvests_through_the_last() {
        use crate::parser::parse_expression;
        let engine = crate::engine::test_helpers::TestEngine::new();
        engine.add_range(
            "Sheet1",
            1,
            1,
            4,
            1,
            [-100, 40, 70, 0].into_iter().map(CellValue::Int).collect(),
        );
        engine.set_cell("Sheet1", 5, 1, CellValue::Error("#N/A".into()));
        for (formula, expected) in [
            ("MIRR(A1:A4,0.1,0.12)", 0.087_393_260_321_242_4),
            ("MIRR(A1:A4,0.5,0.12)", 0.087_393_260_321_242_4),
            ("MIRR(A1:A3,0.1,0.12)", (114.8_f64 / 100.0).sqrt() - 1.0),
        ] {
            let expr = parse_expression("Sheet1", formula).unwrap();
            let value = evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap();
            assert!(
                (to_number(&value).unwrap() - expected).abs() < 1e-12,
                "{formula}"
            );
        }
        let expr = parse_expression("Sheet1", "MIRR(A1:A5,0.1,0.12)").unwrap();
        assert_eq!(
            evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
            CellValue::Error("#N/A".into())
        );
    }

    #[test]
    fn mirr_without_a_positive_flow_is_minus_one() {
        // Excel compounds no income, so the rate is -100%.
        use crate::parser::parse_expression;
        let engine = crate::engine::test_helpers::TestEngine::new();
        engine.add_range(
            "Sheet1",
            1,
            1,
            3,
            1,
            [-100, -50, 0].into_iter().map(CellValue::Int).collect(),
        );
        for formula in ["MIRR(A1:A2,0.1,0.1)", "MIRR(A1:A3,0.1,0.1)"] {
            let expr = parse_expression("Sheet1", formula).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                CellValue::Float(-1.0),
                "{formula}"
            );
        }
    }

    #[test]
    fn test_eval_mirr_requires_an_outflow() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Set up cells with all positive cash flows
        engine.set_cell("Sheet1", 0, 0, CellValue::Float(1000.0));
        engine.set_cell("Sheet1", 1, 0, CellValue::Float(100.0));
        let range = Expr::Range(crate::parser::RangeRef {
            sheet: "Sheet1".to_string(),
            start_row: 0,
            start_col: 0,
            end_row: 1,
            end_col: 0,
        });
        let result = eval_mirr(ctx, "Sheet1", &[range, num_expr(0.08), num_expr(0.06)]).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("#DIV/0!")),
            _ => panic!("Expected Error"),
        }
    }
}

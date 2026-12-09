use super::{Token, Write, fmt};

pub(super) fn general(out: &mut impl Write, number: f64) -> fmt::Result {
    if number == 0.0 {
        return out.write_char('0');
    }
    if !number.is_finite() {
        return write!(out, "{number}");
    }
    // Excel's General switches to scientific notation for twelve or more
    // integer digits and then shows at most six significant digits, so the
    // text fits eleven characters (`1.23457E+15`).
    let exp = number.abs().log10().floor() as i32;
    if !(-9..11).contains(&exp) {
        let scientific = format!("{number:.5E}");
        if let Some((mantissa, exponent)) = scientific.split_once('E') {
            return write!(
                out,
                "{}E{:+03}",
                mantissa.trim_end_matches('0').trim_end_matches('.'),
                exponent.parse::<i32>().unwrap_or(exp)
            );
        }
    }
    let precision = (14 - exp).clamp(0, 30) as usize;
    let fixed = format!("{number:.precision$}");
    out.write_str(if precision == 0 {
        &fixed
    } else {
        fixed.trim_end_matches('0').trim_end_matches('.')
    })
}

fn literals(out: &mut impl Write, tokens: &[Token<'_>], number: f64) -> fmt::Result {
    for t in tokens {
        if matches!(t, Token::General | Token::Symbol('@')) {
            general(out, number)?
        } else {
            t.literal(out)?
        }
    }
    Ok(())
}

pub(super) fn write(out: &mut impl Write, tokens: &[Token<'_>], number: f64) -> fmt::Result {
    let Some(first_digit) = tokens.iter().position(|t| t.digit()) else {
        return literals(out, tokens, number);
    };
    let first = first_digit.saturating_sub(usize::from(
        first_digit > 0 && tokens[first_digit - 1] == Token::Symbol('.'),
    ));
    let mut last = tokens.iter().rposition(|t| t.digit()).unwrap_or(first);
    let slash = tokens.iter().position(|t| *t == Token::Symbol('/'));
    if let Some(slash) = slash
        && slash >= first
    {
        last = last.max(
            slash
                + tokens[slash + 1..]
                    .iter()
                    .take_while(|t| matches!(t, Token::Symbol('0'..='9')))
                    .count(),
        );
    }
    if tokens.get(last + 1) == Some(&Token::Symbol('.')) {
        last += 1
    }
    let commas = tokens[last + 1..]
        .iter()
        .take_while(|t| **t == Token::Symbol(','))
        .count();
    let percent = tokens.iter().filter(|t| **t == Token::Symbol('%')).count();
    let scale = 2 * percent.min(512) as i32 - 3 * commas.min(512) as i32;
    let n = if scale == 0 {
        number.abs()
    } else {
        number.abs() * 10f64.powi(scale)
    };
    let mask = &tokens[first..=last];
    if !n.is_finite() {
        return out.write_str("###");
    }
    if number < 0.0 {
        let special = mask
            .iter()
            .any(|t| matches!(t, Token::Symbol('E' | 'e' | '/')));
        let precision = split_decimal(mask)
            .1
            .iter()
            .filter(|t| t.digit())
            .count()
            .min(30);
        if special || rounded(n, precision) != 0.0 {
            out.write_char('-')?;
        }
    }
    literals(out, &tokens[..first], number)?;
    if let Some(pos) = mask
        .iter()
        .position(|t| matches!(t, Token::Symbol('E' | 'e')))
    {
        scientific(out, n, &mask[..pos], &mask[pos + 1..])?;
    } else if let Some(pos) = mask.iter().position(|t| *t == Token::Symbol('/')) {
        fraction(out, n, &mask[..pos], &mask[pos + 1..])?;
    } else {
        decimal(out, n, mask)?;
    }
    literals(out, &tokens[last + 1 + commas..], number)
}

fn split_decimal<'a>(mask: &'a [Token<'a>]) -> (&'a [Token<'a>], &'a [Token<'a>]) {
    let point = mask
        .iter()
        .position(|t| *t == Token::Symbol('.'))
        .unwrap_or(mask.len());
    (&mask[..point], mask.get(point + 1..).unwrap_or_default())
}

fn rounded(n: f64, precision: usize) -> f64 {
    let scale = 10f64.powi(precision as i32);
    let scaled = n * scale;
    if scaled < (1_u64 << 52) as f64 {
        // Excel rounds the displayed decimal even when the binary value is
        // one representable step below its decimal half.
        let round = if scaled.fract() < 0.5 && scaled.next_up().fract() == 0.5 {
            scaled.next_up().round()
        } else {
            scaled.round()
        };
        round / scale
    } else {
        n
    }
}

/// `n` with `precision` decimals, keeping at most the 15 significant digits
/// Excel stores and showing zeros after them.
fn fixed(n: f64, precision: usize) -> String {
    let fixed = format!("{:.*}", precision, rounded(n, precision));
    let significant = fixed
        .bytes()
        .filter(u8::is_ascii_digit)
        .skip_while(|digit| *digit == b'0')
        .count();
    if significant <= 15 {
        return fixed;
    }
    let scientific = format!("{n:.14e}");
    let (mantissa, exponent) = scientific.split_once('e').unwrap_or((&scientific, "0"));
    let digits: Vec<u8> = mantissa.bytes().filter(u8::is_ascii_digit).collect();
    let exponent: i64 = exponent.parse().unwrap_or(0);
    // The digit of the 10^place column.
    let digit = |place: i64| {
        usize::try_from(exponent - place)
            .ok()
            .and_then(|index| digits.get(index))
            .map_or('0', |digit| char::from(*digit))
    };
    let mut text: String = (0..=exponent.max(0)).rev().map(digit).collect();
    if precision > 0 {
        text.push('.');
        text.extend((1..=precision as i64).map(|place| digit(-place)));
    }
    text
}

fn decimal(out: &mut impl Write, n: f64, mask: &[Token<'_>]) -> fmt::Result {
    let (whole, decimal) = split_decimal(mask);
    let precision = decimal.iter().filter(|t| t.digit()).count().min(30);
    let fixed = fixed(n, precision);
    let (digits, decimals) = fixed.split_once('.').unwrap_or((&fixed, ""));
    integer(out, whole, digits, true)?;
    if decimal.len() + whole.len() == mask.len() {
        return Ok(());
    }
    let significant = decimals.trim_end_matches('0').len();
    let required = decimal
        .iter()
        .rposition(|t| *t == Token::Symbol('0'))
        .map_or(0, |i| i + 1);
    let visible = required.max(significant);
    // Excel keeps the point even when optional digits show nothing: `0.##`
    // displays 5 as `5.`.
    out.write_char('.')?;
    let mut i = 0;
    for token in decimal {
        if token.digit() {
            if i < visible {
                out.write_char(char::from(*decimals.as_bytes().get(i).unwrap_or(&b'0')))?;
            } else if *token == Token::Symbol('?') {
                out.write_char(' ')?;
            }
            i += 1;
        } else {
            token.literal(out)?;
        }
    }
    Ok(())
}

fn integer(out: &mut impl Write, mask: &[Token<'_>], digits: &str, grouping: bool) -> fmt::Result {
    let digits = if digits == "0" { "" } else { digits };
    let slots = mask.iter().filter(|t| t.digit()).count();
    let grouped = grouping && mask.contains(&Token::Symbol(','));
    let mut remaining = digits.len().max(slots);
    let push = |c: char, remaining: &mut usize, out: &mut dyn Write| -> fmt::Result {
        *remaining -= 1;
        out.write_char(c)?;
        if grouped && c.is_ascii_digit() && *remaining > 0 && remaining.is_multiple_of(3) {
            out.write_char(',')?
        }
        Ok(())
    };
    let mut leading = digits.len().saturating_sub(slots);
    let mut digits = digits.bytes();
    while leading > 0 {
        if let Some(c) = digits.next() {
            push(char::from(c), &mut remaining, out)?
        }
        leading -= 1;
    }
    for t in mask {
        if t.digit() {
            if digits.len() >= remaining {
                push(
                    char::from(digits.next().unwrap_or(b'0')),
                    &mut remaining,
                    out,
                )?;
            } else {
                let c = match t {
                    Token::Symbol('0') => '0',
                    Token::Symbol('?') => ' ',
                    _ => '\0',
                };
                if c != '\0' {
                    push(c, &mut remaining, out)?;
                } else {
                    remaining -= 1;
                }
            }
        } else if *t != Token::Symbol(',') {
            t.literal(out)?;
        }
    }
    Ok(())
}

fn scientific(
    out: &mut impl Write,
    n: f64,
    mantissa: &[Token<'_>],
    exponent: &[Token<'_>],
) -> fmt::Result {
    let (whole, decimals) = split_decimal(mantissa);
    let step = whole.iter().filter(|t| t.digit()).count().clamp(1, 15) as i32;
    let exp = if n == 0.0 {
        0
    } else {
        (n.log10().floor() as i32).div_euclid(step) * step
    };
    // Parsing the scientific representation also handles subnormal inputs.
    let normalized = format!("{n:e}");
    let (coefficient, actual_exp) = normalized.split_once('e').unwrap_or(("0", "0"));
    let mut value = coefficient.parse::<f64>().unwrap_or(0.0)
        * 10f64.powi(actual_exp.parse::<i32>().unwrap_or(0) - exp);
    let mut exp = exp;
    if rounded(value, decimals.len().min(30)) >= 10f64.powi(step) {
        value /= 10f64.powi(step);
        exp += step;
    }
    decimal(out, value, mantissa)?;
    out.write_char('E')?;
    if exp < 0 {
        out.write_char('-')?;
    } else if exponent.first() == Some(&Token::Symbol('+')) {
        out.write_char('+')?;
    }
    let width = exponent
        .iter()
        .filter(|t| **t == Token::Symbol('0'))
        .count();
    let digits = exp.unsigned_abs().to_string();
    for _ in digits.len()..width {
        out.write_char('0')?;
    }
    out.write_str(&digits)
}

// Best rational with a bounded denominator, including the last admissible
// semiconvergent when the next continued-fraction convergent is too large.
fn approximate(value: f64, limit: u64) -> (u64, u64) {
    let (mut a, mut b, mut c, mut d) = (0u64, 1u64, 1u64, 0u64);
    let mut x = value;
    loop {
        let k = x.floor() as u64;
        if d != 0 && k > (limit - b) / d {
            break;
        }
        (a, c) = (c, a + k * c);
        (b, d) = (d, b + k * d);
        if x.fract() == 0.0 {
            return (c, d);
        }
        x = 1.0 / x.fract();
    }
    let k = (limit - b) / d;
    let (p, q) = (a + k * c, b + k * d);
    if (value - p as f64 / q as f64).abs() < (value - c as f64 / d as f64).abs() {
        (p, q)
    } else {
        (c, d)
    }
}

fn fraction(
    out: &mut impl Write,
    n: f64,
    left: &[Token<'_>],
    denominator: &[Token<'_>],
) -> fmt::Result {
    let start = left.iter().rposition(|t| !t.digit()).map_or(0, |i| i + 1);
    let (whole, numerator) = left.split_at(start);
    let fixed: Option<u64> = denominator.iter().try_fold(0u64, |n, t| match t {
        Token::Symbol(c @ '0'..='9') => n.checked_mul(10)?.checked_add(u64::from(c.to_digit(10)?)),
        _ => None,
    });
    let (p, q) = if let Some(q) = fixed.filter(|q| *q != 0) {
        ((n.fract() * q as f64).round() as u64, q)
    } else {
        let places = denominator.iter().filter(|t| t.digit()).count().clamp(1, 9);
        approximate(n.fract(), 10u64.pow(places as u32) - 1)
    };
    let integral = n.floor() + (p / q) as f64;
    let p = p % q;
    if !whole.is_empty() {
        let gap = whole.iter().rposition(|t| t.digit()).map_or(0, |i| i + 1);
        if integral == 0.0 && p == 0 && !whole[..gap].contains(&Token::Symbol('0')) {
            out.write_char('0')?;
        } else {
            integer(out, &whole[..gap], &format!("{integral:.0}"), true)?;
        }
        literals(out, &whole[gap..], n)?;
        if p == 0 && !numerator.contains(&Token::Symbol('0')) {
            for _ in numerator.iter().filter(|t| **t == Token::Symbol('?')) {
                out.write_char(' ')?;
            }
            out.write_char(' ')?;
            for _ in denominator.iter().filter(|t| **t == Token::Symbol('?')) {
                out.write_char(' ')?;
            }
            return Ok(());
        }
    }
    let num = if whole.is_empty() {
        integral * q as f64 + p as f64
    } else {
        p as f64
    };
    if num == 0.0 && !numerator.contains(&Token::Symbol('0')) {
        for _ in 1..numerator
            .iter()
            .filter(|t| **t == Token::Symbol('?'))
            .count()
        {
            out.write_char(' ')?;
        }
        out.write_char('0')?;
    } else {
        integer(out, numerator, &format!("{num:.0}"), false)?;
    }
    out.write_char('/')?;
    if fixed.is_some() {
        write!(out, "{q}")
    } else if denominator
        .iter()
        .all(|t| matches!(t, Token::Symbol('?' | '#')))
    {
        let digits = q.to_string();
        out.write_str(&digits)?;
        for token in denominator.iter().skip(digits.len()) {
            if *token == Token::Symbol('?') {
                out.write_char(' ')?;
            }
        }
        Ok(())
    } else {
        integer(out, denominator, &q.to_string(), false)
    }
}

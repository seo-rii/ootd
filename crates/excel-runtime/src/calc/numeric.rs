//! Rounding and special-function helpers: error function, gamma, beta, and t/F distributions.

use super::*;

pub(super) fn round_half_away_from_zero(value: f64) -> f64 {
    value.round()
}

pub(super) fn round_away_from_zero(value: f64) -> f64 {
    if value.is_sign_negative() {
        value.floor()
    } else {
        value.ceil()
    }
}

pub(super) fn round_toward_zero(value: f64) -> f64 {
    if value.is_sign_negative() {
        value.ceil()
    } else {
        value.floor()
    }
}

pub(super) fn formula_checked_numeric_result(value: f64) -> Result<f64, FormulaEvalError> {
    if value.is_finite() {
        Ok(value)
    } else {
        Err(FormulaEvalError::Num)
    }
}

pub(super) fn formula_gamma_ln_value(value: f64) -> f64 {
    const COEFFICIENTS: [f64; 9] = [
        0.9999999999998099,
        676.5203681218851,
        -1259.1392167224028,
        771.3234287776531,
        -176.6150291621406,
        12.507343278686905,
        -0.13857109526572012,
        0.000009984369578019572,
        0.00000015056327351493116,
    ];
    let lanczos = |input: f64| {
        let z = input - 1.0;
        let mut x = COEFFICIENTS[0];
        for (index, coefficient) in COEFFICIENTS.iter().enumerate().skip(1) {
            x += coefficient / (z + index as f64);
        }
        let t = z + 7.5;
        0.5 * (2.0 * std::f64::consts::PI).ln() + (z + 0.5) * t.ln() - t + x.ln()
    };
    if value < 0.5 {
        std::f64::consts::PI.ln() - (std::f64::consts::PI * value).sin().ln() - lanczos(1.0 - value)
    } else {
        lanczos(value)
    }
}

pub(super) fn formula_beta_fraction(
    alpha: f64,
    beta: f64,
    x: f64,
) -> Result<f64, FormulaEvalError> {
    const EPSILON: f64 = 1e-14;
    const FLOOR: f64 = 1e-300;
    const MAX_ITERATIONS: usize = 200;
    let qab = alpha + beta;
    let qap = alpha + 1.0;
    let qam = alpha - 1.0;
    let mut c = 1.0;
    let mut d = 1.0 - qab * x / qap;
    if d.abs() < FLOOR {
        d = FLOOR;
    }
    d = 1.0 / d;
    let mut h = d;
    for m in 1..=MAX_ITERATIONS {
        let m_f = m as f64;
        let m2 = 2.0 * m_f;
        let mut aa = m_f * (beta - m_f) * x / ((qam + m2) * (alpha + m2));
        d = 1.0 + aa * d;
        if d.abs() < FLOOR {
            d = FLOOR;
        }
        c = 1.0 + aa / c;
        if c.abs() < FLOOR {
            c = FLOOR;
        }
        d = 1.0 / d;
        h *= d * c;
        aa = -(alpha + m_f) * (qab + m_f) * x / ((alpha + m2) * (qap + m2));
        d = 1.0 + aa * d;
        if d.abs() < FLOOR {
            d = FLOOR;
        }
        c = 1.0 + aa / c;
        if c.abs() < FLOOR {
            c = FLOOR;
        }
        d = 1.0 / d;
        let delta = d * c;
        h *= delta;
        if (delta - 1.0).abs() <= EPSILON {
            return formula_checked_numeric_result(h);
        }
    }
    formula_checked_numeric_result(h)
}

pub(super) fn formula_regularized_beta(
    x: f64,
    alpha: f64,
    beta: f64,
) -> Result<f64, FormulaEvalError> {
    if ![x, alpha, beta].iter().all(|value| value.is_finite()) {
        return Err(FormulaEvalError::Value);
    }
    if alpha <= 0.0 || beta <= 0.0 || !(0.0..=1.0).contains(&x) {
        return Err(FormulaEvalError::Num);
    }
    if x == 0.0 || x == 1.0 {
        return Ok(x);
    }
    let log_beta = formula_gamma_ln_value(alpha) + formula_gamma_ln_value(beta)
        - formula_gamma_ln_value(alpha + beta);
    let front = (alpha * x.ln() + beta * (-x).ln_1p() - log_beta).exp();
    if x < (alpha + 1.0) / (alpha + beta + 2.0) {
        formula_checked_numeric_result(
            (front * formula_beta_fraction(alpha, beta, x)? / alpha).clamp(0.0, 1.0),
        )
    } else {
        formula_checked_numeric_result(
            (1.0 - front * formula_beta_fraction(beta, alpha, 1.0 - x)? / beta).clamp(0.0, 1.0),
        )
    }
}

pub(super) fn formula_student_t_cdf(x: f64, degrees: f64) -> Result<f64, FormulaEvalError> {
    if !x.is_finite() || !degrees.is_finite() {
        return Err(FormulaEvalError::Value);
    }
    if degrees < 1.0 {
        return Err(FormulaEvalError::Num);
    }
    let degrees = degrees.trunc();
    let beta_x = degrees / (degrees + x * x);
    let tail = 0.5 * formula_regularized_beta(beta_x, degrees / 2.0, 0.5)?;
    Ok(if x >= 0.0 { 1.0 - tail } else { tail })
}

pub(super) fn formula_student_t_right_tail_from_abs(
    t: f64,
    degrees: f64,
) -> Result<f64, FormulaEvalError> {
    formula_student_t_cdf(t.abs(), degrees).map(|value| (1.0 - value).clamp(0.0, 1.0))
}

pub(super) fn formula_f_right_tail(
    x: f64,
    degrees1: f64,
    degrees2: f64,
) -> Result<f64, FormulaEvalError> {
    if ![x, degrees1, degrees2]
        .iter()
        .all(|value| value.is_finite())
    {
        return Err(FormulaEvalError::Value);
    }
    if x < 0.0 || degrees1 < 1.0 || degrees2 < 1.0 {
        return Err(FormulaEvalError::Num);
    }
    let degrees1 = degrees1.trunc();
    let degrees2 = degrees2.trunc();
    let transformed = degrees1 * x / (degrees1 * x + degrees2);
    formula_regularized_beta(transformed, degrees1 / 2.0, degrees2 / 2.0)
        .map(|value| (1.0 - value).clamp(0.0, 1.0))
}

pub(super) fn formula_sample_mean_and_variance(
    values: &[f64],
) -> Result<(f64, f64), FormulaEvalError> {
    if values.len() < 2 {
        return Err(FormulaEvalError::Div0);
    }
    if values.iter().any(|value| !value.is_finite()) {
        return Err(FormulaEvalError::Value);
    }
    let mean = values.iter().sum::<f64>() / values.len() as f64;
    let deviation_sum = values
        .iter()
        .map(|value| {
            let deviation = value - mean;
            deviation * deviation
        })
        .sum::<f64>();
    formula_checked_numeric_result(deviation_sum / (values.len() - 1) as f64)
        .map(|variance| (mean, variance))
}

/// `value` with its decimal point moved `digits` places to the right, computed on its decimal
/// digits. Multiplying by a power of ten instead would make 1.15 times 100 less than 115.
fn shift_decimal_point(text: &str, digits: i32) -> f64 {
    let (mantissa, exponent) = text.split_once('e').unwrap_or((text, "0"));
    let exponent = exponent.parse::<i64>().unwrap_or(0) + i64::from(digits);
    format!("{mantissa}e{exponent}").parse().unwrap_or(f64::NAN)
}

/// The number of decimal places an argument asks for.
fn decimal_places(digits: f64) -> Result<i32, FormulaEvalError> {
    if !digits.is_finite() {
        return Err(FormulaEvalError::Value);
    }
    if digits.abs() > f64::from(i32::MAX) {
        return Err(FormulaEvalError::Num);
    }
    Ok((digits.trunc() as i32).clamp(-400, 400))
}

/// The direction of a rounding to decimal places.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum DecimalRounding {
    Nearest,
    AwayFromZero,
    TowardZero,
}

impl DecimalRounding {
    /// Rounds the decimal number Excel shows, not the binary one: `ROUND(2.675,2)` is 2.68.
    pub(super) fn apply(self, value: f64, digits: f64) -> Result<f64, FormulaEvalError> {
        let digits = decimal_places(digits)?;
        if !value.is_finite() {
            return Err(FormulaEvalError::Num);
        }
        let text = match self {
            // The 15 significant digits a cell holds decide a tie.
            Self::Nearest => format!("{value:.14e}"),
            Self::AwayFromZero | Self::TowardZero => format!("{value:e}"),
        };
        let scaled = shift_decimal_point(&text, digits);
        if !(scaled.abs() < 1e15) {
            return Ok(value);
        }
        let rounded = match self {
            Self::Nearest => scaled.round(),
            Self::AwayFromZero => round_away_from_zero(scaled),
            Self::TowardZero => round_toward_zero(scaled),
        };
        formula_checked_numeric_result(shift_decimal_point(&format!("{rounded:e}"), -digits))
    }
}

/// How many times `multiple` goes into `value`, without the last binary digits that make 1.1
/// more than 11 times 0.1.
pub(super) fn formula_multiples(value: f64, multiple: f64) -> f64 {
    let quotient = value / multiple;
    format!("{quotient:.14e}").parse().unwrap_or(quotient)
}

/// The complementary error function, to double precision.
pub(super) fn formula_erfc(x: f64) -> f64 {
    if x < 2.0 {
        return 1.0 - formula_erf(x);
    }
    // The continued fraction of `erfc`, evaluated from its tail.
    let fraction = (1..=120)
        .rev()
        .fold(x, |tail, k| x + f64::from(k) / 2.0 / tail);
    (-x * x).exp() / (std::f64::consts::PI.sqrt() * fraction)
}

/// The error function, to double precision.
pub(super) fn formula_erf(x: f64) -> f64 {
    if x.abs() >= 2.0 {
        return (1.0 - formula_erfc(x.abs())).copysign(x);
    }
    let mut term = x;
    let mut sum = x;
    for n in 1..200 {
        term *= 2.0 * x * x / f64::from(2 * n + 1);
        sum += term;
        if term.abs() <= sum.abs() * f64::EPSILON / 4.0 {
            break;
        }
    }
    std::f64::consts::FRAC_2_SQRT_PI * (-x * x).exp() * sum
}

/// The standard normal cumulative distribution.
pub(super) fn formula_normal_cdf(z: f64) -> f64 {
    0.5 * formula_erfc(-z / std::f64::consts::SQRT_2)
}

/// The inverse of the standard normal cumulative distribution.
pub(super) fn formula_normal_inverse(probability: f64) -> Result<f64, FormulaEvalError> {
    if !probability.is_finite() {
        return Err(FormulaEvalError::Value);
    }
    if probability <= 0.0 || probability >= 1.0 {
        return Err(FormulaEvalError::Num);
    }
    if probability > 0.5 {
        return formula_normal_inverse(1.0 - probability).map(|z| -z);
    }
    // Acklam's rational approximation of the lower half, refined to double precision.
    const A: [f64; 6] = [
        -3.969683028665376e1,
        2.209460984245205e2,
        -2.759285104469687e2,
        1.383577518672690e2,
        -3.066479806614716e1,
        2.506628277459239,
    ];
    const B: [f64; 6] = [
        -5.447609879822406e1,
        1.615858368580409e2,
        -1.556989798598866e2,
        6.680131188771972e1,
        -1.328068155288572e1,
        1.0,
    ];
    const C: [f64; 6] = [
        -7.784894002430293e-3,
        -3.223964580411365e-1,
        -2.400758277161838,
        -2.549732539343734,
        4.374664141464968,
        2.938163982698783,
    ];
    const D: [f64; 5] = [
        7.784695709041462e-3,
        3.224671290700398e-1,
        2.445134137142996,
        3.754408661907416,
        1.0,
    ];
    let polynomial = |coefficients: &[f64], x: f64| {
        coefficients
            .iter()
            .fold(0.0, |total, coefficient| total * x + coefficient)
    };
    let mut z = if probability < 0.02425 {
        let q = (-2.0 * probability.ln()).sqrt();
        polynomial(&C, q) / polynomial(&D, q)
    } else {
        let q = probability - 0.5;
        polynomial(&A, q * q) * q / polynomial(&B, q * q)
    };
    for _ in 0..2 {
        let density = (-0.5 * z * z).exp() / (2.0 * std::f64::consts::PI).sqrt();
        if density == 0.0 {
            break;
        }
        let step = (formula_normal_cdf(z) - probability) / density;
        z -= step / (1.0 + z * step / 2.0);
    }
    formula_checked_numeric_result(z)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rounding_follows_the_decimal_digits() {
        use DecimalRounding::{AwayFromZero, Nearest, TowardZero};
        for (rounding, value, digits, expected) in [
            (Nearest, 2.675, 2.0, 2.68),
            (Nearest, 1.005, 2.0, 1.01),
            (Nearest, -2.5, 0.0, -3.0),
            (Nearest, 0.049999999999999996, 1.0, 0.1),
            (Nearest, 1234.5, -2.0, 1200.0),
            (Nearest, 1e300, 2.0, 1e300),
            (Nearest, 5.0, -400.0, 0.0),
            (TowardZero, 1.15, 2.0, 1.15),
            (TowardZero, -1.159, 2.0, -1.15),
            (AwayFromZero, 0.07, 2.0, 0.07),
            (AwayFromZero, 1.01, 1.0, 1.1),
            (AwayFromZero, 101.0, -2.0, 200.0),
        ] {
            assert_eq!(rounding.apply(value, digits), Ok(expected), "{value}");
        }
        assert_eq!(formula_multiples(1.1, 0.1), 11.0);
        assert_eq!(formula_multiples(0.3, 0.1), 3.0);
    }

    #[test]
    fn normal_distribution_has_double_precision() {
        let close = |value: f64, expected: f64| {
            assert!(
                (value - expected).abs() <= expected.abs() * 1e-14,
                "{value} is not {expected}"
            );
        };
        close(formula_erf(0.5), 0.520_499_877_813_046_5);
        close(formula_erf(-1.0), -0.842_700_792_949_714_9);
        close(formula_erfc(2.5), 4.069_520_174_449_589e-4);
        close(formula_erfc(5.0), 1.537_459_794_428_034_8e-12);
        close(formula_normal_cdf(1.96), 0.975_002_104_851_779_5);
        close(formula_normal_cdf(-6.0), 9.865_876_450_376_98e-10);
        for probability in [1e-12, 0.01, 0.3, 0.5, 0.9, 0.975] {
            let z = formula_normal_inverse(probability).expect("inverse");
            assert!((formula_normal_cdf(z) - probability).abs() <= probability * 1e-13);
        }
    }
}

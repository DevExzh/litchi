//! Display and query values shared by the binary and XML presentation adapters.

#[cfg(any(feature = "ppt", feature = "pptx"))]
use crate::value::Tokens;

/// Paragraph alignment, as OfficeCLI's `MapTextAlignToFriendly` prints it.
#[cfg(any(feature = "ppt", feature = "pptx"))]
pub(crate) static ALIGN: Tokens = Tokens::new(
    "alignment",
    &[
        "left", "center", "right", "justify", "justLow", "dist", "thaiDist",
    ],
    &[
        ("ctr", 1),
        ("distributed", 5),
        ("just", 3),
        ("l", 0),
        ("r", 2),
    ],
);

/// `value` with at most `places` decimals and no trailing zeros, as .NET's
/// `0.##` format writes it.
pub(crate) fn decimal(value: f64, places: usize) -> String {
    let mut text = format!("{value:.places$}");
    if text.contains('.') {
        while text.ends_with('0') {
            text.pop();
        }
        if text.ends_with('.') {
            text.pop();
        }
    }
    if text == "-0" {
        text.remove(0);
    }
    text
}

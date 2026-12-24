pub(crate) const fn encoded_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

pub(crate) fn canonical_bool(value: u64) -> Option<bool> {
    match value {
        0 => Some(false),
        1 => Some(true),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn boolean_rejects_nonbinary_values() {
        assert_eq!(canonical_bool(2), None);
        assert_eq!(canonical_bool(u64::MAX), None);
    }
}

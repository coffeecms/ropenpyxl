//! Small spreadsheet coordinate helpers shared by native modules.

/// Convert a zero-based column index into Excel column letters (`0 -> "A"`).
pub fn column_letter(mut col: u32) -> String {
    let mut letters = Vec::with_capacity(3);
    loop {
        letters.push(b'A' + (col % 26) as u8);
        if col < 26 {
            break;
        }
        col = col / 26 - 1;
    }
    letters.reverse();
    String::from_utf8(letters).unwrap_or_else(|_| String::from("A"))
}

/// Convert a zero-based `(row, col)` pair into an A1 coordinate.
pub fn cell_name(row: u32, col: u32) -> String {
    format!("{}{}", column_letter(col), row + 1)
}

/// Convert a zero-based inclusive rectangle into an A1 range string.
pub fn range_name(first_row: u32, first_col: u32, last_row: u32, last_col: u32) -> String {
    if first_row == last_row && first_col == last_col {
        cell_name(first_row, first_col)
    } else {
        format!(
            "{}:{}",
            cell_name(first_row, first_col),
            cell_name(last_row, last_col)
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn column_letters_cover_edges() {
        assert_eq!(column_letter(0), "A");
        assert_eq!(column_letter(25), "Z");
        assert_eq!(column_letter(26), "AA");
        assert_eq!(column_letter(701), "ZZ");
        assert_eq!(column_letter(702), "AAA");
        assert_eq!(column_letter(16_383), "XFD");
    }

    #[test]
    fn range_names_are_canonical() {
        assert_eq!(cell_name(0, 0), "A1");
        assert_eq!(range_name(0, 0, 0, 0), "A1");
        assert_eq!(range_name(0, 0, 2, 3), "A1:D3");
    }
}

//! Escaping text for XML, shared by the writers that produce it.

/// Escapes text for XML content and attribute values.
///
/// Excel refuses control characters outright, so they are dropped rather than
/// escaped - a file carrying them would not open at all.
pub fn escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    escape_into(&mut out, s);
    out
}

/// [`escape`] onto the end of `out`. Text with nothing to escape, most of
/// what a sheet holds, goes in as one piece.
pub fn escape_into(out: &mut String, s: &str) {
    // Everything replaced or dropped is ASCII, so a byte that is not one of
    // them never splits a character, and the runs between them are whole.
    let special = |b: u8| {
        matches!(b, b'&' | b'<' | b'>' | b'"' | b'\'' | b'\r')
            || (b < 0x20 && b != b'\t' && b != b'\n')
    };
    let mut run = 0;
    for (i, b) in s.bytes().enumerate() {
        if !special(b) {
            continue;
        }
        out.push_str(&s[run..i]);
        run = i + 1;
        match b {
            b'&' => out.push_str("&amp;"),
            b'<' => out.push_str("&lt;"),
            b'>' => out.push_str("&gt;"),
            b'"' => out.push_str("&quot;"),
            b'\'' => out.push_str("&apos;"),
            // Tab, newline and carriage return are the only control characters
            // XML 1.0 permits. A carriage return has to be written as a
            // reference: left literal, XML line-ending normalization folds it
            // away in whatever reads the file back.
            b'\r' => out.push_str("&#13;"),
            _ => {}
        }
    }
    out.push_str(&s[run..]);
}

//! The order in which Excel sorts text and compares it with the criteria of a filter.
//!
//! Symbols come before digits and digits before letters, a letter with an accent goes next to the
//! one without, and hyphens and apostrophes count only between texts that are the same otherwise.

/// The symbols in their order.
const SYMBOLS: &str = " !\"#$%&()*,./:;?@[\\]^_`{|}~+<=>";

/// The letters without accents that `À` (U+00C0) to `ſ` (U+017F) are sorted with. A character
/// that stands for itself has no such letter.
const UNACCENTED: &str = concat!(
    "aaaaaaæceeeeiiiiðnooooo×ouuuuyþßaaaaaaæceeeeiiiiðnooooo÷ouuuuyþy",
    "aaaaaaccccccccddddeeeeeeeeeegggggggghhhhiiiiiiiiiiĳĳjjkkĸllllllllllnnnnnnnŋŋoooooo",
    "œœrrrrrrssssssssttttttuuuuuuuuuuuuwwyyyzzzzzzs",
);

/// A text as it is compared, the parts that matter most first.
#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct TextKey {
    letters: Vec<u32>,
    accents: Vec<char>,
    /// Where the capitals are, if they count.
    capitals: Vec<bool>,
    ignored: Vec<(usize, char)>,
}

impl TextKey {
    pub(crate) fn new(text: &str, case_sensitive: bool) -> Self {
        let mut key = Self {
            letters: Vec::with_capacity(text.len()),
            accents: Vec::new(),
            capitals: Vec::new(),
            ignored: Vec::new(),
        };
        for (index, ch) in text.chars().enumerate() {
            if matches!(ch, '-' | '\'') {
                key.ignored.push((index, ch));
                continue;
            }
            let lower = ch.to_lowercase().next().unwrap_or(ch);
            if case_sensitive {
                key.capitals.push(lower != ch);
            }
            let base = unaccented(lower);
            match base {
                'æ' => key.letters.extend(['a', 'e'].map(weight)),
                'œ' => key.letters.extend(['o', 'e'].map(weight)),
                'ß' => key.letters.extend(['s', 's'].map(weight)),
                _ => key.letters.push(weight(base)),
            }
            if base != lower || matches!(base, 'æ' | 'œ' | 'ß') {
                key.accents.resize(key.letters.len(), '\0');
                key.accents.push(lower);
            }
        }
        key
    }
}

fn unaccented(ch: char) -> char {
    const FIRST: usize = 0xC0;
    const LAST: usize = 0x17F;
    let code = ch as usize;
    if !(FIRST..=LAST).contains(&code) {
        return ch;
    }
    UNACCENTED.chars().nth(code - FIRST).unwrap_or(ch)
}

fn weight(ch: char) -> u32 {
    const DIGITS: u32 = 0x100;
    const LETTERS: u32 = 0x200;
    const OTHERS: u32 = 0x1000;
    match ch {
        '0'..='9' => DIGITS + (ch as u32 - '0' as u32),
        'a'..='z' => LETTERS + (ch as u32 - 'a' as u32),
        _ => match SYMBOLS.chars().position(|symbol| symbol == ch) {
            Some(position) => position as u32 + 1,
            None if ch.is_ascii() || ch.is_whitespace() => 0,
            None => OTHERS + ch as u32,
        },
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sorted(texts: &[&'static str], case_sensitive: bool) -> Vec<&'static str> {
        let mut texts = texts.to_vec();
        texts.sort_by_cached_key(|text| TextKey::new(text, case_sensitive));
        texts
    }

    #[test]
    fn symbols_digits_letters_and_accents_have_their_places() {
        assert_eq!(UNACCENTED.chars().count(), 0x17F - 0xC0 + 1);
        let order = [
            "_x",
            "=x",
            "1",
            "10",
            "2",
            "a",
            "a b",
            "a1",
            "ab",
            "âb",
            "AC",
            "coop",
            "co-op",
            "coopt",
            "Straße",
            "strasse t",
            "zebra",
            "가",
            "나",
        ];
        let mut mixed = order;
        mixed.reverse();
        assert_eq!(sorted(&mixed, false), order);
    }

    #[test]
    fn capitals_count_only_when_asked() {
        assert_eq!(sorted(&["B", "b", "A", "a"], false), ["A", "a", "B", "b"]);
        assert_eq!(sorted(&["B", "b", "A", "a"], true), ["a", "A", "b", "B"]);
        assert_eq!(TextKey::new("Ab", false), TextKey::new("aB", false));
    }
}

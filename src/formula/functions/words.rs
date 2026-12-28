//! `AMOUNTINWORDS`: a sum of money written out, as invoices and contracts
//! want it.
//!
//! Not an Excel function; Excel has only `BAHTTEXT`, which does this for baht
//! in Thai.

use super::Arg;
use super::extra::units;
use crate::error::CellError;
use crate::formula::value::Value;

/// The amount past which a double no longer holds the hundredths.
const LIMIT: u64 = 10_000_000_000_000;

/// The Russian forms after 1, after 2 to 4, and after the rest.
type Forms = [&'static str; 3];

struct Currency {
    code: &'static str,
    /// One and many, for the unit and its hundredth.
    english: [&'static str; 2],
    english_cent: [&'static str; 2],
    russian: Forms,
    /// Whether the Russian unit is feminine: `одна гривна`.
    feminine: bool,
    russian_cent: Forms,
}

const KOPECK: Forms = ["копейка", "копейки", "копеек"];
const CENT: Forms = ["цент", "цента", "центов"];

const CURRENCIES: [Currency; 7] = [
    Currency {
        code: "RUB",
        english: ["Russian ruble", "Russian rubles"],
        english_cent: ["kopeck", "kopecks"],
        russian: ["рубль", "рубля", "рублей"],
        feminine: false,
        russian_cent: KOPECK,
    },
    Currency {
        code: "USD",
        english: ["US dollar", "US dollars"],
        english_cent: ["cent", "cents"],
        russian: ["доллар США", "доллара США", "долларов США"],
        feminine: false,
        russian_cent: CENT,
    },
    Currency {
        code: "EUR",
        english: ["euro", "euros"],
        english_cent: ["cent", "cents"],
        russian: ["евро", "евро", "евро"],
        feminine: false,
        russian_cent: CENT,
    },
    Currency {
        code: "GBP",
        english: ["pound sterling", "pounds sterling"],
        english_cent: ["penny", "pence"],
        russian: ["фунт стерлингов", "фунта стерлингов", "фунтов стерлингов"],
        feminine: false,
        russian_cent: ["пенс", "пенса", "пенсов"],
    },
    Currency {
        code: "BYN",
        english: ["Belarusian ruble", "Belarusian rubles"],
        english_cent: ["kopeck", "kopecks"],
        russian: [
            "белорусский рубль",
            "белорусских рубля",
            "белорусских рублей",
        ],
        feminine: false,
        russian_cent: KOPECK,
    },
    Currency {
        code: "KZT",
        english: ["tenge", "tenge"],
        english_cent: ["tiyn", "tiyn"],
        russian: ["тенге", "тенге", "тенге"],
        feminine: false,
        russian_cent: ["тиын", "тиына", "тиынов"],
    },
    Currency {
        code: "UAH",
        english: ["hryvnia", "hryvnias"],
        english_cent: ["kopiyka", "kopiykas"],
        russian: ["гривна", "гривны", "гривен"],
        feminine: true,
        russian_cent: KOPECK,
    },
];

/// `AMOUNTINWORDS(amount, currency, [language])` - the whole units in words
/// and the hundredths in two digits: `Two US dollars and 50 cents`, `Два
/// рубля 50 копеек`.
///
/// `currency` is an ISO code from the table above, `language` is `"en"` (the
/// default) or `"ru"`; any other is `#VALUE!`. The amount is rounded to
/// hundredths, and from ten trillion up it is `#NUM!`.
pub fn amountinwords(args: &[Arg]) -> Value {
    let ([amount, code] | [amount, code, _]) = args else {
        return Value::Error(CellError::Value);
    };
    let language = match args.get(2).filter(|a| !a.missing()).map(Arg::text) {
        None => "en".to_owned(),
        Some(Ok(language)) => language.trim().to_ascii_lowercase(),
        Some(Err(e)) => return Value::Error(e),
    };
    let russian = match language.as_str() {
        "en" => false,
        "ru" => true,
        _ => return Value::Error(CellError::Value),
    };
    let code = match code.text() {
        Ok(code) => code,
        Err(e) => return Value::Error(e),
    };
    let Some(currency) = CURRENCIES
        .iter()
        .find(|c| c.code.eq_ignore_ascii_case(code.trim()))
    else {
        return Value::Error(CellError::Value);
    };
    each(&amount.value, currency, russian)
}

/// The amount in words, or every amount of an array.
fn each(value: &Value, currency: &Currency, russian: bool) -> Value {
    match value {
        Value::Array(rows) => Value::array(
            rows.iter()
                .map(|row| row.iter().map(|v| each(v, currency, russian)).collect())
                .collect(),
        ),
        other => match other.number().and_then(|n| spell(n, currency, russian)) {
            Ok(text) => Value::Text(text),
            Err(e) => Value::Error(e),
        },
    }
}

fn spell(amount: f64, currency: &Currency, russian: bool) -> Result<String, CellError> {
    let hundredths = units(amount, 100.0).ok_or(CellError::Num)?;
    #[expect(
        clippy::cast_possible_truncation,
        clippy::cast_sign_loss,
        reason = "`units` answers a whole number no larger than 9e15, taken without its sign"
    )]
    let total = hundredths.abs() as u64;
    let (whole, cents) = (total / 100, total % 100);
    if whole >= LIMIT {
        return Err(CellError::Num);
    }
    let text = if russian {
        format!(
            "{}{} {} {cents:02} {}",
            if hundredths < 0.0 { "минус " } else { "" },
            russian_number(whole, currency.feminine),
            russian_form(whole, &currency.russian),
            russian_form(cents, &currency.russian_cent),
        )
    } else {
        format!(
            "{}{} {} and {cents:02} {}",
            if hundredths < 0.0 { "minus " } else { "" },
            english_number(whole),
            currency.english[usize::from(whole != 1)],
            currency.english_cent[usize::from(cents != 1)],
        )
    };
    let mut letters = text.chars();
    Ok(letters
        .next()
        .map(|first| first.to_uppercase().chain(letters).collect())
        .unwrap_or_default())
}

/// The digits of a number in threes, the highest first, each with its power
/// of a thousand; the groups that are zero are left out.
fn groups(n: u64) -> impl Iterator<Item = (usize, usize)> {
    (0..5_u32).rev().filter_map(move |power| {
        let group = usize::try_from(n / 1000_u64.pow(power) % 1000).ok()?;
        (group > 0).then_some((group, power as usize))
    })
}

fn english_number(n: u64) -> String {
    const SMALL: [&str; 20] = [
        "zero",
        "one",
        "two",
        "three",
        "four",
        "five",
        "six",
        "seven",
        "eight",
        "nine",
        "ten",
        "eleven",
        "twelve",
        "thirteen",
        "fourteen",
        "fifteen",
        "sixteen",
        "seventeen",
        "eighteen",
        "nineteen",
    ];
    const TENS: [&str; 10] = [
        "", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety",
    ];
    const SCALES: [&str; 5] = ["", "thousand", "million", "billion", "trillion"];
    if n == 0 {
        return SMALL[0].to_owned();
    }
    let mut words = Vec::new();
    for (group, power) in groups(n) {
        if group >= 100 {
            words.push(SMALL[group / 100].to_owned());
            words.push("hundred".to_owned());
        }
        match group % 100 {
            0 => {}
            small @ 1..=19 => words.push(SMALL[small].to_owned()),
            tens if tens % 10 == 0 => words.push(TENS[tens / 10].to_owned()),
            both => words.push(format!("{}-{}", TENS[both / 10], SMALL[both % 10])),
        }
        if power > 0 {
            words.push(SCALES[power].to_owned());
        }
    }
    words.join(" ")
}

fn russian_number(n: u64, feminine: bool) -> String {
    const SMALL: [&str; 20] = [
        "ноль",
        "один",
        "два",
        "три",
        "четыре",
        "пять",
        "шесть",
        "семь",
        "восемь",
        "девять",
        "десять",
        "одиннадцать",
        "двенадцать",
        "тринадцать",
        "четырнадцать",
        "пятнадцать",
        "шестнадцать",
        "семнадцать",
        "восемнадцать",
        "девятнадцать",
    ];
    const TENS: [&str; 10] = [
        "",
        "",
        "двадцать",
        "тридцать",
        "сорок",
        "пятьдесят",
        "шестьдесят",
        "семьдесят",
        "восемьдесят",
        "девяносто",
    ];
    const HUNDREDS: [&str; 10] = [
        "",
        "сто",
        "двести",
        "триста",
        "четыреста",
        "пятьсот",
        "шестьсот",
        "семьсот",
        "восемьсот",
        "девятьсот",
    ];
    const SCALES: [Forms; 5] = [
        ["", "", ""],
        ["тысяча", "тысячи", "тысяч"],
        ["миллион", "миллиона", "миллионов"],
        ["миллиард", "миллиарда", "миллиардов"],
        ["триллион", "триллиона", "триллионов"],
    ];
    if n == 0 {
        return SMALL[0].to_owned();
    }
    let mut words = Vec::new();
    for (group, power) in groups(n) {
        words.push(HUNDREDS[group / 100]);
        let rest = group % 100;
        let ones = if rest < 20 {
            rest
        } else {
            words.push(TENS[rest / 10]);
            rest % 10
        };
        // A thousand is feminine whatever the currency: `одна тысяча`.
        let feminine = power == 1 || (power == 0 && feminine);
        words.push(match ones {
            0 => "",
            1 if feminine => "одна",
            2 if feminine => "две",
            _ => SMALL[ones],
        });
        words.push(russian_form(group as u64, &SCALES[power]));
    }
    words.retain(|w| !w.is_empty());
    words.join(" ")
}

/// The form a Russian noun takes after a number.
const fn russian_form(n: u64, forms: &Forms) -> &'static str {
    match (n % 100, n % 10) {
        (11..=14, _) => forms[2],
        (_, 1) => forms[0],
        (_, 2..=4) => forms[1],
        _ => forms[2],
    }
}

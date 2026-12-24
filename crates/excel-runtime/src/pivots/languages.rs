//! The words that Excel puts into pivot tables in the languages of its user interface.
//!
//! A pivot table keeps the word for "Values" of the Excel that made it, which tells its language.
//! What a table shows already always comes first; these words are for what it did not have yet.

use excel_model::PivotFunction;

pub(super) struct Language {
    /// The words for "Values" and for "Data", which Excel had before, as `dataCaption` has them.
    values: [&'static str; 2],
    pub(super) row_labels: &'static str,
    pub(super) column_labels: &'static str,
    pub(super) grand_total: &'static str,
    pub(super) total: &'static str,
    pub(super) all_items: &'static str,
    pub(super) several_items: &'static str,
    pub(super) blank: &'static str,
    /// What the names of new data fields begin with.
    names: &'static [(PivotFunction, &'static str)],
}

const ENGLISH: Language = Language {
    values: ["Values", "Data"],
    row_labels: "Row Labels",
    column_labels: "Column Labels",
    grand_total: "Grand Total",
    total: "Total",
    all_items: "(All)",
    several_items: "(Multiple Items)",
    blank: "(blank)",
    names: &[
        (PivotFunction::Sum, "Sum of "),
        (PivotFunction::Count, "Count of "),
        (PivotFunction::CountNumbers, "Count of "),
        (PivotFunction::Average, "Average of "),
        (PivotFunction::Max, "Max of "),
        (PivotFunction::Min, "Min of "),
        (PivotFunction::Product, "Product of "),
        (PivotFunction::StdDev, "StdDev of "),
        (PivotFunction::StdDevP, "StdDevp of "),
        (PivotFunction::Var, "Var of "),
        (PivotFunction::VarP, "Varp of "),
    ],
};

/// Words that are not known for a language are the English ones.
const LANGUAGES: [Language; 4] = [
    Language {
        values: ["값", "데이터"],
        row_labels: "행 레이블",
        column_labels: "열 레이블",
        grand_total: "총합계",
        total: "요약",
        all_items: "(모두)",
        several_items: "(다중 항목)",
        blank: "(비어 있음)",
        names: &[
            (PivotFunction::Sum, "합계 : "),
            (PivotFunction::Count, "개수 : "),
            (PivotFunction::Average, "평균 : "),
        ],
    },
    Language {
        values: ["Werte", "Daten"],
        row_labels: "Zeilenbeschriftungen",
        column_labels: "Spaltenbeschriftungen",
        grand_total: "Gesamtergebnis",
        total: "Ergebnis",
        all_items: "(Alle)",
        several_items: "(Mehrere Elemente)",
        blank: "(Leer)",
        names: &[
            (PivotFunction::Sum, "Summe von "),
            (PivotFunction::Count, "Anzahl von "),
            (PivotFunction::Average, "Mittelwert von "),
        ],
    },
    Language {
        values: ["Értékek", "Adatok"],
        row_labels: "Sorcímkék",
        column_labels: "Oszlopcímkék",
        grand_total: "Végösszeg",
        ..ENGLISH
    },
    Language {
        values: ["Значения", "Данные"],
        row_labels: "Названия строк",
        column_labels: "Названия столбцов",
        grand_total: "Общий итог",
        total: "Итог",
        ..ENGLISH
    },
];

/// The word for the values of a new pivot table: that of the language that the others of the
/// workbook have.
pub(crate) fn data_caption<'c>(
    mut others: impl Iterator<Item = &'c str>,
    is_classic: bool,
) -> &'static str {
    let known = others.find_map(|own| {
        let mut languages = LANGUAGES.iter();
        languages.find(|language| language.values.contains(&own))
    });
    known.unwrap_or(&ENGLISH).values[usize::from(is_classic)]
}

impl Language {
    /// The language of a pivot table with this word for its values.
    pub(super) fn of(values: Option<&str>) -> &'static Self {
        let mut languages = LANGUAGES.iter();
        let found = languages.find(|language| {
            let mut words = language.values.iter();
            words.any(|word| Some(*word) == values)
        });
        found.unwrap_or(&ENGLISH)
    }

    /// The name of a new data field.
    pub(super) fn data_name(&self, function: PivotFunction, field: &str) -> String {
        let names = self.names.iter().chain(ENGLISH.names);
        let mut names = names.filter(|(own, _)| *own == function);
        format!("{}{field}", names.next().map_or("", |(_, start)| start))
    }
}

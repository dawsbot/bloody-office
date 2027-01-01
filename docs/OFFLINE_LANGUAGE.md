# Language formulas in Sheets

Sheets evaluates `DETECTLANGUAGE` and `TRANSLATE` on the local machine. Neither formula sends workbook content to a service. Microsoft Excel uses [a detection service](https://support.microsoft.com/en-us/excel/functions/detectlanguage-function) and [a translation service](https://support.microsoft.com/en-us/excel/functions/translate-function). Excel can therefore produce different results after opening and recalculating a saved workbook. Check Excel's connected experiences settings before sharing sensitive workbooks.

## Set up a translation memory

Create an Excel table named `Translations` in the workbook. Give it four headers named `Source`, `Target`, `Text`, and `Translation` in any order. Each row supplies an approved translation for one complete phrase.

| Source | Target | Text | Translation |
|---|---|---|---|
| en | fr | Workshop | Atelier |
| en | ja | Heading | 題名 |

With that table, `=TRANSLATE("Workshop","en","fr")` returns `Atelier`. Editing the translation in the table changes the result. Words, punctuation, whitespace, and capitalization of the input must match the Text cell exactly. Sheets cannot generate translations for new phrases.

- Omit the source with `=TRANSLATE(A1,,"fr")` to use a unique matching source in the table. Ambiguous or unknown sources go through the local detector.
- Omit the target with `=TRANSLATE(A1,"fr")` to use the language configured at startup. Sheets checks `SHEETS_LANGUAGE`, `LC_ALL`, `LC_CTYPE`, then `LANG`, with English as the fallback.
- Language tags are case-insensitive. Use a two- or three-letter language code, optionally followed by a script or region. For Chinese, use `zh-Hans` or `zh-Hant`.
- Missing and contradictory translations return `#N/A`. Matching source and target languages return the input unchanged. Keep formulas that query the translation memory outside its four data columns to avoid circular references.

## Language detection

`=DETECTLANGUAGE("Hola mundo!")` returns `es`. For a range such as `=DETECTLANGUAGE(A1:A8)`, Sheets returns one result for each input. Each function accepts up to 5,000 Unicode characters per text value. Empty strings and non-text values return `#VALUE!`.

The detector weighs whole words and three-character sequences from small language profiles. Less common sequences carry more weight. A weak or ambiguous result returns `#N/A`. Profiles cover English, Spanish, French, German, Portuguese, Italian, Dutch, Swedish, Danish, Norwegian Bokmål, Finnish, Polish, Czech, Turkish, Vietnamese, Indonesian, Romanian, Hungarian, Russian, Ukrainian and Bulgarian.

For other scripts, the detector uses Unicode ranges and selected distinguishing characters. It can return `ja`, `ko`, `zh-Hans`, `zh-Hant`, `ar`, `fa`, `ur`, `he`, `el`, `hi`, `bn`, `pa`, `gu`, `ta`, `te`, `kn`, `ml`, `si`, `th`, `lo`, `bo`, `my`, `ka`, `hy` and `km`.

Short strings, names, mixed languages and unsupported languages that share a script may be misidentified. Han text without kana, Hangul, or distinctive traditional forms defaults to Simplified Chinese. Devanagari defaults to Hindi. Specify a source language when accuracy matters.

The local fixture exercises the detector, errors and identity translations. Separate workbook tests cover translation memory edits, arrays and XLSX reopening. These checks do not establish agreement with Microsoft's online services.

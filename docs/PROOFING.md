# Spelling and Thesaurus data

Review → Spelling (F7) and Review → Thesaurus (Shift+F7) use two word lists
that are compiled into the app. Nothing is downloaded at run time. The lists
live in `src/proofing_data.blood`, which `scripts/proofing-data.py` writes.
`src/lexicon.blood` unpacks them the first time a window uses them.

## Sources and licences

| List | Source | Licence |
|---|---|---|
| Spelling dictionary | [SCOWL](http://wordlist.aspell.net/) 2020.12.07 (Spell Checker Oriented Word Lists) by Kevin Atkinson: `english-words`, `american-words` and `english-contractions` up to size 60, with `english-upper`, `american-upper` and the proper-name lists up to size 50. Abbreviation lists are left out | SCOWL's permissive licence: use, copy, modify, distribute and sell are allowed if the copyright and permission notice go with it. The underlying lists are public domain or under similar notices |
| Thesaurus | `th_en_US_v2.dat` from the [LibreOffice English dictionaries](https://github.com/LibreOffice/dictionaries/tree/master/en), which is built from [Princeton WordNet](https://wordnet.princeton.edu/) | The WordNet licence: use, copy, modify and distribute are allowed if the copyright notice, statements and disclaimer go with it |

The full notices are in `assets/THIRD_PARTY_NOTICES.txt`. The Mac app
bundle has them under `Contents/Resources`, and every build prints them
with `--third-party-notices`.

## What is kept

- **Spelling:** 120,839 American English words, about the size most
  spelling checkers ship (SCOWL recommends size 60). Words up to size 35
  are marked common, and suggestions list them first. British spellings
  such as "colour" are not in the list.
- **Thesaurus:** about 6,000 common words (SCOWL size 20) that the
  thesaurus has. Each keeps up to eight meanings, each with up to six
  single-word synonyms from SCOWL size 50 and up to two antonyms. Phrases,
  rare senses and WordNet's broader terms are dropped to keep the app
  small. A word that is not in the thesaurus gets spelling suggestions.

## Format and size

Both lists are sorted and front-coded. Each line starts with one byte: 48
plus the number of bytes it shares with the word above. Then comes the rest
of the word. The spelling list marks common words with a trailing `*`. After
a thesaurus word come tab-separated meanings: a part-of-speech letter (`n`,
`v`, `a`, `r`), the synonyms and `!` before any antonyms. Each list is
zlib-compressed and stored as base64 in a string constant.

| List | Front-coded | Compressed (base64) |
|---|---:|---:|
| Spelling | 571 KB | 235 KB |
| Thesaurus | 286 KB | 165 KB |

## Rebuilding

Download `scowl-2020.12.07.tar.gz` from the SCOWL site and `en/th_en_US_v2.dat`
from the LibreOffice dictionaries repository, then run from the repository
root:

```sh
python3 scripts/proofing-data.py path/to/scowl-2020.12.07/final path/to/th_en_US_v2.dat
```

The custom dictionary is not part of this data. Add to Dictionary writes it
to `custom-dictionary-v1.txt` beside the Sheets preferences, one word per
line. The three Spelling options go in `spelling-options-v1.txt`. Neither is
saved in a workbook.

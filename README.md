# Dutch Vocabulary

A Dutch vocabulary course in 40 themes, from first words (A1) to advanced (B2). It was made for an adult learner whose first language is Amharic, so every word has:

- **de / het** (colour-coded: de = blue, het = red)
- the **plural** (nouns) or **past forms** and **hebben / zijn** (verbs)
- **How to say it**: pronunciation in simple English letters
- **በአማርኛ ፊደል**: pronunciation in Amharic letters
- the **English** meaning
- a short **example sentence** with its translation
- a 🔊 button that plays the word or sentence in Dutch

Each theme also has useful phrases, tips (de/het rules, Dutch habits) and practice questions with answers.

## How to use it

Open one of these files:

| File | What it is |
|------|------------|
| `Dutch_Vocabulary_Level_A.html` | Level A, themes 1–12, everyday basics (A1) |
| `Dutch_Vocabulary_Level_B.html` | Level B, themes 13–24, elementary (A2) |
| `Dutch_Vocabulary_Level_C.html` | Level C, themes 25–32, intermediate (B1) |
| `Dutch_Vocabulary_Level_D.html` | Level D, themes 33–40, advanced (B2) |
| `Dutch_Vocabulary.xlsx` | All levels in one Excel workbook (one sheet per theme) |

Start with the **Start Here** sheet: it explains the pronunciation keys. The **Woordenlijst** sheet is an A–Z list of every word.

Keep the `audio/` folder next to the HTML and Excel files: the 🔊 buttons play the `.m4a` files from there. In a browser, if a file can't be played, the page falls back to the browser's own Dutch voice.

## Themes

| Level | Themes |
|-------|--------|
| **A** (A1) | 1 Greetings · 2 Numbers and time · 3 Family · 4 Body · 5 Food and drink · 6 House · 7 Clothes and colours · 8 City and directions · 9 Transport · 10 Shopping and money · 11 Daily routine · 12 Weather and seasons |
| **B** (A2) | 13 Work · 14 School · 15 Health · 16 Hobbies and sport · 17 Nature and animals · 18 Cooking · 19 Feelings · 20 Holidays · 21 Phone, internet and post · 22 Restaurant · 23 Appointments and offices · 24 Most-used verbs |
| **C** (B1) | 25 Renting and housing · 26 Applying and contracts · 27 News and media · 28 Society and politics · 29 Environment · 30 Law and police · 31 Healthcare and insurance · 32 Opinions and connectors |
| **D** (B2) | 33 Abstract nouns · 34 Business · 35 Science and technology · 36 Idioms · 37 Formal Dutch · 38 Verbs + prepositions · 39 False friends · 40 Final review |

## Building from source

Everything is generated from the Python files in `_build/content/` (one file per theme, plus `a00_start.py` for the Start Here sheet).

Requirements: Python 3 with `openpyxl`, and **macOS** for the audio (it uses the `say` command with the Dutch voice *Xander*).

```bash
pip install openpyxl
python3 _build/build.py              # Excel + audio + HTML
python3 _build/build.py --no-audio   # skip making sound files
python3 _build/build.py --no-html    # skip the HTML pages
python3 _build/to_html.py            # only rebuild the HTML from the Excel file
```

Audio files that already exist are not made again, so a rebuild only creates sound for new or changed text.

### Project layout

```
_build/
  build.py        builds Dutch_Vocabulary.xlsx and the audio/ folder, then calls to_html.py
  to_html.py      turns the workbook into one HTML page per level
  show.py         prints a theme file compactly for proofreading
  content/        the course content: a01_…a12 (Level A), b13_… (B), c25_… (C), d33_… (D)
  BRIEF.md        writing guide and quality rules for theme files
  used_words.txt  words already used, to avoid repeats across themes
audio/            generated .m4a files, one folder per theme
```

### Adding or editing a theme

1. Read `_build/BRIEF.md`. It describes the file format (`TOPICS` with nouns, verbs, words, phrases, tips, practice) and the quality rules.
2. Use `_build/content/a01_greetings.py` as the model.
3. Proofread with `python3 _build/show.py _build/content/<file>.py`.
4. Run `python3 _build/build.py`.

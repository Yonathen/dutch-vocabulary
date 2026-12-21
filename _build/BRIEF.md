# Brief for writing Dutch vocabulary theme files

The learner: adult, native Amharic speaker, low English-grammar knowledge, learning Dutch (probably living in the Netherlands). They already have a Dutch grammar course. This is the VOCABULARY course.

## Read first
- `_build/content/a01_greetings.py` — THE MODEL. Copy its structure, tone and quality exactly.
- `_build/content/a00_start.py` — the English-letters key ("How to say it") and the FIDEL key (በአማርኛ ፊደል). Follow both keys strictly.
- `_build/build.py` — how every key is rendered.

## File format: one file per theme in `_build/content/`, defining `TOPICS = [ {...} ]`
- `num`, `sheet` (exact name given to you, ≤31 chars), `title` ("English — Dutch"), `cefr` ("A1"/"A2"/"B1"/"B2"), `subtitle` (one line), `intro` (1–2 short simple-English paragraphs).
- `nouns`: 25–35 tuples `(article, word, plural, how_to_say, fidel, English, "Dutch example.\n(English translation.)")`. article is exactly "de" or "het" (for plural-only words use "de" and put "(plural)" in the plural column). If no plural exists, write "—".
- `verbs`: 10–15 tuples `(aux, infinitive, "past singular · past participle", how_to_say, fidel, English, example)`. aux is exactly "hebben" or "zijn" (the auxiliary for the perfect). If a verb can take both, use the usual one and mention it in the English column. Separable verbs: write the infinitive normally (opstaan) and show the split in the example (Ik sta om 7 uur op).
- `words`: 10–18 tuples `(type, word, opposite_or_forms, how_to_say, fidel, English, example)`. type is a short label: "adjective", "adverb", "preposition", "number", "word", "question word"… For adjectives put the opposite as "↔ klein".
- `phrases`: 10–15 tuples `(Dutch, how_to_say, fidel, English)` — real, natural, everyday phrases for the theme.
- `tips`: 3–5 items; strings or `("key", text)` / `("tip", text)`. Include de/het tips that fit the theme (e.g. "-je words are het", "all plurals are de"), and practical/cultural tips (e.g. Dutch habits).
- `practice`: 8–10 `(question, answer)` — always include 2 "de or het?" questions and a plural question.

## Quality rules (very important)
1. de/het MUST be correct. Double-check every article and every plural. If you are not 100% sure of a word's article, choose a different word.
2. Verb forms: correct past and past participle, and correct hebben/zijn.
3. Example sentences: short (5–9 words), natural, everyday Dutch, A1–A2 grammar for levels A/B. Level B (themes 13–24) is A2: slightly longer sentences are fine (perfect tense, 'omdat', modal verbs), still simple. Level C (themes 25–32) is B1: example sentences may be 6–12 words, with subordinate clauses (omdat, als, dat, die), passive and perfect; still clear and natural. Explanations in the tips stay in SIMPLE English. Level D (themes 33–40) is B2: example sentences may be 8–15 words, natural adult Dutch (as in a newspaper or at work), but the English explanations, tips and translations stay SIMPLE and clear for a learner whose English is basic. The English translation goes on the second line in brackets. The Dutch line is spoken by the computer voice, so write it as normal Dutch.
4. "How to say it": use ONLY the key letters from a00_start (kh, skh, ah, a, ay, e, uh, ee, i, oh, o, oo, ew, eu, ü, ey, ow, oy, y, sh, v, w, r …) with the stressed syllable in CAPITALS, syllables separated by "-". Final -en → "uh" (lopen = LOH-puh). Final d → t (hond = HONT).
5. Fidel column: follow the fidel key exactly: a/aa → 4th order; e/ee → 5th order; weak e (de, -en, -el, -er) → 1st order; i/ie → 3rd; o/oo → 7th; oe → 2nd; short u → 1st order; g/ch → ኸ series (ኽ when no vowel); sch → ስኸ…; v → ቨ series; w → ወ series; j → የ series; ij/ei → 5th order + ይ (ቴይት); ou/au → 4th order + ው (ካውት); final d → ት; final -en → 1st order and no ን (ሎፐ); sj → ሸ series; consonants without a vowel → 6th order; a word starting with a vowel uses the አ series (ኣ ኤ ኢ ኦ ኡ, schwa ኧ). Words containing uu/long u (ዩ), eu (5th order) or ui (4th order + ው) get " ✱" at the end. No stress marks in fidel. Consonant clusters: the first consonant is 6th order, e.g. groen → ኽሩን (NOT ኹሩን), school → ስኾል, brood → ብሮት, vlees → ቭሌስ.
6. Read `_build/used_words.txt` (all words already used in earlier themes). Do NOT repeat those words unless they are truly central to your theme. Stay inside your theme. Avoid words that another theme obviously owns (the theme list is: 1 greetings, 2 numbers & time, 3 family & people, 4 body, 5 food & drink, 6 house & furniture, 7 clothes & colours, 8 city & directions, 9 transport & travel, 10 shopping & money, 11 daily routine, 12 weather & seasons; LEVEL B (A2): 13 work & jobs, 14 school & studying, 15 health & the doctor, 16 hobbies & sport, 17 nature & animals, 18 cooking & the kitchen, 19 feelings & character, 20 holidays & celebrations, 21 phone, internet & post, 22 restaurant & café, 23 appointments & offices (gemeente, bank, IND, huisarts-assistant), 24 most-used verbs; LEVEL C (B1): 25 renting & housing, 26 applying & contracts, 27 news & media, 28 society & politics, 29 environment & climate, 30 law & police, 31 healthcare & insurance, 32 opinions & connectors; LEVEL D (B2): 33 abstract nouns, 34 business & economy, 35 science & technology, 36 idioms, 37 formal Dutch, 38 verbs with fixed prepositions, 39 false friends, 40 final review).
7. Use English for all explanations (simple English, short sentences).

## Check your file (do NOT run build.py — other writers work at the same time)
```
cd /Users/yonathenmekbibhailemariam/Documents/Study/Dutch_Vocabulary/_build && python3 -c "
import importlib.util,sys
for p in sys.argv[1:]:
    s=importlib.util.spec_from_file_location('m',p);m=importlib.util.module_from_spec(s);s.loader.exec_module(m)
    for t in m.TOPICS:
        assert all(len(n)==7 and n[0] in ('de','het') for n in t['nouns']), 'nouns'
        assert all(len(v)==7 and v[0] in ('hebben','zijn') for v in t['verbs']), 'verbs'
        assert all(len(w)==7 for w in t['words']) and all(len(p)==4 for p in t['phrases']) and all(len(q)==2 for q in t['practice'])
        assert len(t['sheet'])<=31
        print(t['num'],t['sheet'],'ok:',len(t['nouns']),'nouns',len(t['verbs']),'verbs',len(t['words']),'words',len(t['phrases']),'phrases')
" content/YOURFILE.py
```

## Report back
List the files you wrote and any words whose article, plural or verb form you were not fully sure of.

## Repeat check (run before reporting; must print nothing for your files)
```
cd /Users/yonathenmekbibhailemariam/Documents/Study/Dutch_Vocabulary/_build && python3 -c "
import importlib.util,sys,re
used=set()
for line in open('used_words.txt'):
    for w in line.split(':',1)[1].split(','): used.add(re.sub(r'^(de|het) ','',w.strip()).lower())
for p in sys.argv[1:]:
    s=importlib.util.spec_from_file_location('m',p);m=importlib.util.module_from_spec(s);s.loader.exec_module(m)
    for t in m.TOPICS:
        for k in ('nouns','verbs','words'):
            for e in t[k]:
                if e[1].lower() in used: print(p,'REPEAT:',e[1])
" content/YOURFILE.py
```

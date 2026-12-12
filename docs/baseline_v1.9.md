# Baseline of conversion_ppt.py v1.9 before any change (12 December 2026)

`tests/regress_all.sh` on the 15 decks in `tests/decks/`, each LibreOffice version inside its own
Ubuntu root (tests/setup_lo_versions.sh), Fira Sans + Inter installed everywhere.
Only lines other than "font not installed" warnings are listed.

| Version (Ubuntu, Python) | CHECK 1 | CHECK 2 | CHECK 3 warnings (slide: % pixels) | Other |
|---|---|---|---|---|
| 6.4.7 (20.04, Py 3.8.10) | pass | **deck1, deck1a: slide 5 'tb_autogrow' off by 3.30 mm** | deck1/1a 3: 9.18, 4: 1.38; rich 1: 5.29, 4: 2.04; rich2 1: 0.31, 2: 9.13, 3: 0.40; shapes 4, 16, 53, 54, 57, 58 | "Inter" (CFF font) not embedded: python3-fonttools 4.5 has no cu2quPen |
| 7.3.7 (22.04, Py 3.10) | pass | pass | deck1/1a 3: 0.48, 4: 1.36; shapes 16: 5.89 | - |
| 24.2.7 (24.04, Py 3.13) | pass | pass | deck1/1a 4: 0.33; shapes 4: 18.15, 16: 5.89, 54: 18.15, 57: 10.83 | - |
| 26.8.2 (26.10, Py 3.14) | pass | pass | deck1/1a 3: 1.12, 4: 0.76; rich2 2: 0.85; shapes 4, 16, 54 | - |

Open XML SDK 3.5.1 (Microsoft365 rules) on the 24.2 outputs: deck1 and deck1a have 1 error each
(chart1.xml: c:plotArea holds no chart type - the empty test chart). All other files: 0 errors.

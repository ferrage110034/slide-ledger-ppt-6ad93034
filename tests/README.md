# Core tests

From the Skill root:

```bash
python -m unittest discover -s tests -v
```

Coverage (37 tests):

- `test_core.py` - normalization/width helpers, contract detection, evidence entries, a two-slide build, deck diffing.
- `test_strict.py` - strict quote/page location, numeric token rules, skipped checks, contract recursion/enum/nullable, edit-target ambiguity, publish failure paths.
- `test_units_integrity.py` - declared units, derived-number recomputation (including rejected unsafe formulas), wrong formula, missing extract, stale-render and stale-plan integrity, unfilled placeholders, unit passthrough into evidence.
- `test_stress_i18n.py` - localized layout names with bilingual aliases, long CJK titles, readable-minimum font floor, dense 12-row table.

All tests use synthetic data in temporary directories. They need python-pptx, Pillow, lxml; no network or Office is required. Rendering (PDF/PNG) is exercised by `example/README.md` on a machine with LibreOffice or PowerPoint.

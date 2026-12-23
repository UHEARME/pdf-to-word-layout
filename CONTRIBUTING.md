# Contributing to PDF to Word Layout

Contributions — especially new academic journal LaTeX template profiles, font mappings, and conversion test fixtures — are warmly welcome!

## Local Setup

```bash
git clone https://github.com/UHEARME/pdf-to-word-layout.git
cd pdf-to-word-layout
pip install -e ".[dev]"
python -m unittest discover -s tests -v
```

## Adding a New Journal Profile

1. Add the template metadata and heuristics in `scripts/journal_profiles.py`.
2. Add any new LaTeX/publisher font mapping rules in `scripts/font_resolver.py`.
3. Document the template's page geometry and conversion pitfalls in `references/journal-templates.md`.
4. Add an automated regression test in `tests/test_pdf_to_word.py` using synthetic PyMuPDF fixtures (do not commit copyrighted third-party papers).

# Agent notes

## Do NOT leak private data in git

This tool reads a form export full of **real applicants' personal data**: names,
email addresses, matriculation numbers, and free-text answers about their
circumstances. Publishing any of it is a data-protection incident, and this repo
exists partly because it already happened once — real rows were copied into
documentation examples and pushed to a public repo.

Rules, in order of importance:

- **Never put a real row in an example, doctest, README, test fixture or commit
  message.** Invent names (`Ada Lovelace`, `Ayşe Öztürk`), invent matriculation
  numbers, invent emails at `example.com`. If an example needs to demonstrate
  Unicode folding or a parsing quirk, construct a fabricated value with that
  quirk rather than reaching for a real one.
- **Never commit the xlsx export or generated org output.** `.gitignore` refuses
  `*.xlsx` and `*.org` for this reason; do not add exceptions.
- Write scratch output to a temp directory, never inside the repo.
- The only real names in the source are the two `SUPERVISOR_ALIASES` short forms
  and the university names in `UNIVERSITY_RULES`. Those are public institutional
  and lab-staff information, and they are functionally required. Applicant data
  is never required.

## Style

Follows the same conventions as the rest of the author's Python:

- At most two positional arguments; force the rest keyword-only with
  `(pos1, ..., *, kwarg)`.
- Return dataclasses, not tuples.
- Enum-like conditionals: explicit branches, `raise` in the `else`.
- Boolean flags use `argparse.BooleanOptionalAction`.
- Interpolate defaults into help strings with `%(default)s`.
- Doctests live in the docstrings; run them with
  `uv run --group dev pytest --doctest-modules src/ -q`. (`python -m doctest`
  cannot load these files — they use relative imports.)

## Layout

- `model.py` — sheet reading, classification tables, `enrich`, `Filters`.
- `render.py` — org escaping, the grouping engine, `OrgWriter`, emission.
- `cli.py` — argparse and `main`.

`load_applications` stays a pure reader and `enrich` runs on the *unfiltered*
list, so no derived value (anchors, locations, mentions) can shift depending on
which flags were passed. Keep it that way: stable anchors are what let links
into this file survive regeneration.

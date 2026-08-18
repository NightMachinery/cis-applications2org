# cis-applications2org

Turns the xlsx export of the Schütze Lab (CIS) thesis/internship application form
into a browsable org-mode tree — applicants grouped by supervisor, filtered down
to the ones worth reading.

## Install

```zsh
uv tool install 'git+https://github.com/NightMachinery/cis-applications2org.git'
```

Or run it without installing:

```zsh
uvx --from 'git+https://github.com/NightMachinery/cis-applications2org.git' cis-applications2org
```

From a local checkout, and to upgrade:

```zsh
cd ~/code/python/cis-applications2org && uv tool install .
uv tool install --reinstall 'git+https://github.com/NightMachinery/cis-applications2org.git'
```

## Usage

The input defaults to the form export in `~/Downloads`; override it with a path
argument or `$CIS_APPLICATIONS_XLSX`.

```zsh
cis-applications2org                          # last year, English-capable
cis-applications2org --since '3 months'
cis-applications2org --since none -o ~/tmp/apps.org
cis-applications2org --msc --supervisor 'ş?enel' --include-unspecified-supervisor
cis-applications2org --location iran --since none --structure=level,type
```

A bare run shows applicants from **the last year who can write in English** —
the working set for triage. Widen it with `--since none` and `--no-english-only`.

## Output

```org
* Ada Lovelace (9)
** MSc (5)
*** Thesis (5)
**** Grace Hopper | MSc:4 | LMU | [2026-07-06]              :msc:thesis:munich:germany:
:PROPERTIES:
:CUSTOM_ID: grace-hopper-20260706T143950
:DATE: [2026-07-06 Mon]
:EMAIL: [[mailto:grace.hopper@example.com][grace.hopper@example.com]]
:UNIVERSITY: LMU
:COUNTRY: Germany
:SKILL_PYTHON: 4
:SUPERVISOR_1: Ada Lovelace
:CV: [[https://drive.google.com/open?id=...][CV]]
:END:

***** Research topic
...
***** Relevant experience
...
```

Headlines are pipe-separated and **omit whatever is already an ancestor
heading** — under `Ada Lovelace / MSc / Thesis` there is no point repeating the
supervisor and type. The level is the exception and always renders as `MSc:4`,
since a bare semester number means nothing. `--structure=none` shows every field.

Group headings carry a recursive count. `(11+5)` means eleven real entries plus
five mirrors; `(0+1)` is a supervisor who only ever appears as someone's
additional choice.

Each entry has a `:CUSTOM_ID:` derived only from the applicant's name and
submission timestamp, so it is identical across runs, across different filter
flags, and when the sheet gains rows. Links written into an entry keep resolving
after a regeneration: `[[file:apps.org::#grace-hopper-20260706T143950]]`.

The preamble sets `#+STARTUP: overview` so the file opens folded, `#+OPTIONS: H:9`
so exports do not flatten the deeper levels, a `#+COLUMNS:` line for `C-c C-x C-c`
column view, and a `#+TAGS:` line declaring the location hierarchy so a tag search
for `west` also matches `munich`.

## Mirrors — people who named several supervisors

Someone who names more than one supervisor gets their full entry under the first
and a **mirror** under each of the others: a heading tagged `:mirror:` whose body
links back to the real entry. A supervisor browsing their own group therefore
sees everyone who named them, not only those who named them first.

Two sources feed this. The form's "2nd Preference of Supervisor" column was
dropped after 2021, so on its own it is a dead signal; since then applicants name
additional supervisors in the free text, listing ranked topics from the lab's
public proposals page and crediting each one. Those mentions are tagged
`:mentioned:` and collected in `:SUPERVISORS_MENTIONED:`. Only full names count —
matching a lone surname pulls in people who are not supervisors at all.

A mention never moves an applicant's real entry: someone who answered "Uncertain
yet" stays under `Unspecified`, because their stated preference genuinely is
uncertain.

## Filters

All filters AND together; repeated `--level`, `--type-preset` and `--location`
OR among themselves.

- `--msc`, `--bsc`, `--level {msc,bsc}`
- `--type-preset {thesis,internship,idp}` — built-in rules absorbing the form's
  spelling variants (`Summer Intern`, `internship/working student`, `IDP (TUM)`,
  `6-12 ECTS practical`…)
- `--type-regex`, `--supervisor`, `--grep` — Python regexes, case-insensitive
- `--include-unspecified-supervisor` — with `--supervisor`, also keep applicants
  who named nobody
- `--location {munich,germany,eu,west,iran,world}` — buckets nest, so
  `--location west` also keeps Munich, Germany and the EU
- `--since`, `--until` — an ISO date, a relative date (`3 months`, `2 weeks ago`),
  or `none`. `--since` defaults to `1 year`
- `--english-only` / `--no-english-only` — on by default

`--supervisor` selects **applicants, not groups**: someone who named the pattern
as an additional choice still has their real entry under their first, so the tree
can contain groups the pattern does not match.

## Structure

`--structure` takes any comma-separated subset of `supervisor`, `level`, `type`,
`location`, `university`, `year`, in any order, or `none`. The default is
`supervisor,level,type`.

Group order is fixed per key rather than alphabetical everywhere: supervisors
with `Unspecified` first then alphabetically (folding diacritics, so `Şenel` does
not land after `Z`); levels by seniority; types by duration, longest first;
locations innermost first. `year` is the only key that follows `--sort`.

Supervisor names are normalized before grouping — `Dr.`/`Prof.` stripped, a small
alias table resolving short forms, and blank plus "Uncertain yet" merged into one
`Unspecified` group. Raw answers stay verbatim in `:SUPERVISOR_1:`/`:SUPERVISOR_2:`.

## At-tags

`--at-tags` prefixes headlines with `@Tag` words. Off by default; takes `origin`,
`status`, or `none`.

`status` is read straight from the form: `@CIS` for the LMU Computational
Linguistics program, `@LMU` for other LMU students, nothing for outside
applicants.

`origin` is an **inference** — the form never asks nationality. It is the demonym
of the country of the applicant's *university*, emitted only for the `iran` and
`world` buckets where domestic students dominate. It is withheld for Munich,
Germany and the rest of Western Europe, whose student bodies are too
international for the guess to hold. Even where emitted it can be wrong. The org
tags record where someone studies, which is a fact; only the at-tag guesses at
where they are from.

## Data quirks handled

The form was revised repeatedly since 2021, so the sheet carries several
generations of columns:

- The CV, grade sheet and email questions each appear twice, and no response
  fills both copies of a pair. Columns are addressed by **header text**, not
  index, taking the first non-empty match — so reordering the sheet is harmless
  while renaming a question fails loudly instead of silently reading the wrong
  column.
- Skill self-assessments are a bare number in some years (`4.0`) and a label in
  others (`5 Very Good`); both normalize to the leading integer.
- Matriculation numbers and semesters arrive as floats. The matriculation is only
  emitted when it looks like a real ID — outside applicants write `-` or `NA`.
- Rows are ragged and the export ends with blank rows; both are skipped.
- Country matching folds Unicode first: one university name carries a leading
  Arabic combining mark, and the dotless ı in `Yıldız` defeats case-insensitive
  matching.

## Privacy

This tool reads and writes **real applicants' personal data** — names, emails,
matriculation numbers and free-text answers. Neither the xlsx export nor the
generated org file belongs in version control; `.gitignore` refuses `*.xlsx` and
`*.org` for that reason. See `AGENTS.md` before adding an example anywhere.

"""Command-line entry point."""
from __future__ import annotations

import argparse
import datetime
import os
import re
import sys
from typing import List, Optional, Tuple

from .model import (
    AT_TAG_KINDS,
    DEFAULT_SHEET,
    DEFAULT_XLSX,
    LEVEL_TAGS,
    LOCATION_BUCKETS,
    ORIGIN_AT_TAG_BUCKETS,
    TYPE_PRESETS,
    Filters,
    enrich,
    load_applications,
    warn,
)
from .render import GROUP_KEYS, build_placements, build_tree, render_org

DEFAULT_SINCE = "1 year"


def compile_pattern(
    pattern: Optional[str], *, flag_name: str, parser
) -> Optional[re.Pattern]:
    if pattern is None:
        return None
    try:
        return re.compile(pattern, re.IGNORECASE)
    except re.error as e:
        parser.error(f"{flag_name}: invalid regex {pattern!r}: {e}")


def parse_date(
    value: Optional[str], *, flag_name: str, parser
) -> Optional[datetime.date]:
    """An ISO date, the literal `none`, or a natural-language relative date.

    ISO is tried first so it is exact and locale-free; anything else is handed
    to dateparser, anchored to today and biased to the past, which accepts
    forms like "3 months", "2 weeks ago", "18 months" and "yesterday".
    """
    if value is None:
        return None
    text = value.strip()
    if not text or text.lower() == "none":
        return None
    try:
        return datetime.date.fromisoformat(text)
    except ValueError:
        pass

    import dateparser  # imported late: it is slow and only needed off the ISO path

    today = datetime.datetime.combine(datetime.date.today(), datetime.time())
    parsed = dateparser.parse(
        text,
        settings={
            "PREFER_DATES_FROM": "past",
            "RELATIVE_BASE": today,
            "RETURN_AS_TIMEZONE_AWARE": False,
        },
    )
    if parsed is None:
        parser.error(
            f"{flag_name}: could not read {value!r}; expected an ISO date such as "
            f"2025-01-01, a relative date such as '3 months' or '2 weeks ago', "
            f"or 'none'"
        )
    return parsed.date()


def parse_token_list(
    value: str, *, flag_name: str, valid: Tuple[str, ...], parser
) -> List[str]:
    """Comma-separated subset of `valid`, or the literal `none` for an empty list."""
    tokens = [t.strip() for t in value.split(",") if t.strip()]
    if not tokens:
        parser.error(f"{flag_name}: expected a comma-separated list or 'none'")
    if "none" in tokens:
        if len(tokens) > 1:
            parser.error(f"{flag_name}: 'none' cannot be combined with other values")
        return []
    seen = []
    for token in tokens:
        if token not in valid:
            parser.error(
                f"{flag_name}: unknown value {token!r}; valid: {', '.join(valid)}, none"
            )
        if token in seen:
            parser.error(f"{flag_name}: {token!r} listed more than once")
        seen.append(token)
    return seen


def describe_filters(filters: Filters, *, args) -> str:
    """Human summary of what is actually filtering, defaults included."""
    parts = []
    if filters.levels:
        parts.append("level=" + "|".join(filters.levels))
    if filters.type_presets:
        parts.append("type-preset=" + "|".join(filters.type_presets))
    if args.type_regex:
        parts.append(f"type-regex={args.type_regex}")
    if args.supervisor:
        parts.append(f"supervisor={args.supervisor}")
        if filters.include_unspecified_supervisor:
            parts.append("+unspecified-supervisor")
    if filters.locations:
        parts.append("location=" + "|".join(filters.locations))
    if args.grep:
        parts.append(f"grep={args.grep}")
    if filters.since:
        parts.append(f"since={filters.since.isoformat()}")
    if filters.until:
        parts.append(f"until={filters.until.isoformat()}")
    parts.append("english-only" if filters.english_only else "all-languages")
    return ", ".join(parts)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="cis-applications2org",
        description=(
            "Convert the Schuetze Lab (CIS) thesis/internship application form "
            "export to org-mode."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Filters combine with AND; repeated --level/--type-preset/--location\n"
            "combine with OR. Regex flags take Python regular expressions, matched\n"
            "case-insensitively.\n"
            "\n"
            "--supervisor selects applicants, not groups, so the tree can contain\n"
            "supervisor groups the pattern does not match (someone who named the\n"
            "pattern as an additional choice still sits under their first).\n"
            "\n"
            "Group order is fixed per key (unspecified supervisor first, then\n"
            "alphabetical; levels by seniority; types by duration) except 'year',\n"
            "which follows --sort.\n"
            "\n"
            "Examples:\n"
            "  cis-applications2org                      # last year, English-capable\n"
            "  cis-applications2org --since '3 months'\n"
            "  cis-applications2org --since none -o ~/tmp/apps.org\n"
            "  cis-applications2org --msc --supervisor 'ş?enel' --include-unspecified-supervisor\n"
            "  cis-applications2org --location iran --since none --structure=level,type\n"
        ),
    )
    parser.add_argument(
        "xlsx",
        nargs="?",
        default=DEFAULT_XLSX,
        help="Form responses xlsx export; $CIS_APPLICATIONS_XLSX overrides the "
             "built-in default (default: %(default)s)",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=argparse.FileType("w", encoding="utf-8"),
        default=sys.stdout,
        help="Where to write the org output (default: stdout)",
    )
    parser.add_argument(
        "--sheet",
        default=DEFAULT_SHEET,
        help="Worksheet to read (default: %(default)s)",
    )
    parser.add_argument(
        "--sort",
        choices=("newest", "oldest"),
        default="newest",
        help="Order of applicants within a group (default: %(default)s)",
    )
    parser.add_argument(
        "--structure",
        default="supervisor,level,type",
        help=(
            "Comma-separated heading levels to group by, or 'none' for a flat list. "
            "Valid: " + ", ".join(GROUP_KEYS) + " (default: %(default)s)"
        ),
    )
    parser.add_argument(
        "--at-tags",
        dest="at_tags",
        default="none",
        help=(
            "Comma-separated @tags to prefix headlines with, or 'none'. "
            "'origin' is inferred from the country of the applicant's university "
            "and is emitted only where domestic students dominate ("
            + "/".join(ORIGIN_AT_TAG_BUCKETS) + "); 'status' is @CIS/@LMU "
            "(default: %(default)s)"
        ),
    )

    group = parser.add_argument_group("filters")
    group.add_argument(
        "--level",
        dest="levels",
        action="append",
        choices=sorted(set(LEVEL_TAGS.values())),
        help="Keep only this level of studies; repeatable",
    )
    group.add_argument(
        "--msc", dest="levels", action="append_const", const="msc",
        help="Shorthand for --level msc",
    )
    group.add_argument(
        "--bsc", dest="levels", action="append_const", const="bsc",
        help="Shorthand for --level bsc",
    )
    group.add_argument(
        "--type-preset",
        dest="type_presets",
        action="append",
        choices=sorted(TYPE_PRESETS),
        help=(
            "Keep only this kind of application, using built-in rules that absorb the"
            " form's spelling variants; repeatable"
        ),
    )
    group.add_argument(
        "--type-regex",
        help="Keep applications whose raw 'Type of Application' answer matches this regex",
    )
    group.add_argument(
        "--supervisor",
        help=(
            "Keep applications whose supervisor preferences match this regex, "
            "matched against both the raw and the normalized names"
        ),
    )
    group.add_argument(
        "--include-unspecified-supervisor",
        action="store_true",
        help=(
            "With --supervisor, also keep applicants who named no supervisor. "
            "Has no effect on its own"
        ),
    )
    group.add_argument(
        "--location",
        dest="locations",
        action="append",
        choices=LOCATION_BUCKETS,
        help=(
            "Keep only applicants in this location bucket; buckets nest "
            "(munich < germany < eu < west < world), so --location west also keeps "
            "Munich. Repeatable"
        ),
    )
    group.add_argument(
        "--grep",
        help="Keep applications where this regex matches anywhere in the response",
    )
    group.add_argument(
        "--since",
        default=DEFAULT_SINCE,
        help=(
            "Keep applications submitted on or after this date. Accepts an ISO date, "
            "a relative date such as '3 months' or '2 weeks ago', or 'none' "
            "(default: %(default)s)"
        ),
    )
    group.add_argument(
        "--until",
        help="Keep applications submitted on or before this date; same formats as --since",
    )
    group.add_argument(
        "--english-only",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Keep only applicants who can write the thesis in English (default: %(default)s)",
    )
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    structure = parse_token_list(
        args.structure, flag_name="--structure", valid=tuple(GROUP_KEYS), parser=parser
    )
    keys = [GROUP_KEYS[name] for name in structure]
    at_tag_kinds = frozenset(
        parse_token_list(
            args.at_tags, flag_name="--at-tags", valid=AT_TAG_KINDS, parser=parser
        )
    )

    filters = Filters(
        levels=sorted(set(args.levels)) if args.levels else None,
        type_presets=args.type_presets,
        type_regex=compile_pattern(args.type_regex, flag_name="--type-regex", parser=parser),
        supervisor=compile_pattern(args.supervisor, flag_name="--supervisor", parser=parser),
        include_unspecified_supervisor=args.include_unspecified_supervisor,
        locations=sorted(set(args.locations)) if args.locations else None,
        grep=compile_pattern(args.grep, flag_name="--grep", parser=parser),
        since=parse_date(args.since, flag_name="--since", parser=parser),
        until=parse_date(args.until, flag_name="--until", parser=parser),
        english_only=args.english_only,
    )
    if args.include_unspecified_supervisor and not args.supervisor:
        warn("--include-unspecified-supervisor has no effect without --supervisor")

    if not os.path.exists(args.xlsx):
        parser.error(f"no such file: {args.xlsx}")
    applications = load_applications(args.xlsx, sheet=args.sheet)
    enrich(applications)
    total = len(applications)

    selected = [app for app in applications if filters.matches(app)]
    descending = args.sort == "newest"
    if args.sort == "newest":
        selected.sort(key=lambda app: app.timestamp, reverse=True)
    elif args.sort == "oldest":
        selected.sort(key=lambda app: app.timestamp)
    else:
        raise ValueError(f"unknown sort order: {args.sort}")

    placements = build_placements(selected, keys=keys)
    emitted_ids = frozenset(
        p.application.cls.custom_id for p in placements if p.kind == "real"
    )
    tree = build_tree(placements, keys=keys)

    render_org(
        tree,
        out=args.output,
        shown=len(selected),
        total=total,
        filter_description=describe_filters(filters, args=args),
        source=os.path.basename(args.xlsx),
        keys=keys,
        at_tag_kinds=at_tag_kinds,
        emitted_ids=emitted_ids,
        descending=descending,
    )


def run() -> None:
    """Console-script wrapper that stays quiet when piped into head/less."""
    try:
        main()
    except BrokenPipeError:
        os.dup2(os.open(os.devnull, os.O_WRONLY), sys.stdout.fileno())
        sys.exit(0)


if __name__ == "__main__":
    run()

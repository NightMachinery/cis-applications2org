"""Grouping applications into a heading tree and emitting org-mode."""
from __future__ import annotations

import datetime
import re
import sys
from dataclasses import dataclass, field
from typing import Callable, Dict, FrozenSet, List, Optional, TextIO, Tuple

from .model import (
    COUNTRY_LABELS,
    LOCATION_BUCKETS,
    LOCATION_LABELS,
    LOCATION_PARENT,
    UNSPECIFIED_GROUP_LABEL,
    Application,
    ascii_fold,
    looks_like_matriculation,
)

##
# Group sort orders.
LEVEL_GROUP_ORDER = {"MSc": 0, "BSc": 1}
# Duration, longest first. Deliberately different from TYPE_PRESETS dict order
# in model.py, which is tag precedence -- do not "fix" one to match the other.
TYPE_GROUP_ORDER = {"thesis": 0, "idp": 1, "internship": 2}
LOCATION_GROUP_ORDER = {name: i for i, name in enumerate(LOCATION_BUCKETS)}

HEADLINE_TAG_COLUMN = 110
UNIVERSITY_HEADLINE_MAXLEN = 40


##
# Escaping.


def org_title_escape(s: str) -> str:
    """Escape a string for use inside an org headline or link description.

    Example:
        >>> org_title_escape("Ada [LMU]")
        'Ada {LMU}'
    """
    return re.sub(r"(?<!\\)\[", "{", re.sub(r"(?<!\\)\]", "}", s))


def org_property_escape(s: str) -> str:
    """Flatten a value onto one line so it is legal inside a property drawer."""
    return re.sub(r"\s*[\r\n]+\s*", "; ", s).strip()


def org_body_escape(s: str) -> str:
    """Comma-escape body lines that would otherwise become headings or keywords.

    Example:
        >>> org_body_escape("* not a heading")
        ',* not a heading'
    """
    out = []
    for line in re.split(r"\r\n|\r|\n", s):
        line = re.sub(r"^(\s*)(\*|#)", r"\1,\2", line, count=1)
        out.append(line.rstrip())
    return "\n".join(out).strip("\n")


def org_mailto(address: str) -> str:
    """Render an email address as a clickable org link.

    The description looks redundant but is what makes org display the bare
    address; without it the `mailto:` prefix shows.

    Example:
        >>> org_mailto("ada@example.com")
        '[[mailto:ada@example.com][ada@example.com]]'
    """
    return f"[[mailto:{address}][{org_title_escape(address)}]]"


def location_group_tags() -> str:
    """The `#+TAGS:` line that teaches org the bucket hierarchy.

    Emitting only the innermost bucket per entry keeps headlines short; this
    line is what makes a search for `west` also match `munich`.

    Example:
        >>> location_group_tags()
        '#+TAGS: [ world : west iran ] [ west : eu ] [ eu : germany ] [ germany : munich ]'
    """
    children: Dict[str, List[str]] = {}
    for child, parent in LOCATION_PARENT.items():
        children.setdefault(parent, []).append(child)
    groups = []
    for parent in sorted(
        children, key=lambda b: LOCATION_GROUP_ORDER.get(b, 99), reverse=True
    ):
        kids = sorted(children[parent], key=lambda b: LOCATION_GROUP_ORDER.get(b, 99))
        groups.append(f"[ {parent} : {' '.join(kids)} ]")
    return "#+TAGS: " + " ".join(groups)


##
# Grouping.


@dataclass
class Placement:
    """One appearance of an application in the tree."""

    application: Application
    supervisor: str  # the normalized supervisor governing THIS placement
    kind: str = "real"  # "real" | "mirror" | "mention"
    target_id: str = ""  # non-real only: CUSTOM_ID of the real entry
    via: str = ""  # non-real only: the supervisor the real entry sits under


@dataclass(frozen=True)
class GroupKey:
    """A `--structure` token: how to bucket, label and order a level of the tree."""

    name: str
    extract: Callable[[Placement], str]
    label: Callable[[str], str]
    order: Callable[[str], tuple]
    suppresses: Optional[str] = None  # headline segment made redundant by this group
    follows_sort: bool = False  # reverse group order with --sort


def _supervisor_order(value: str) -> tuple:
    return (0, "") if not value else (1, ascii_fold(value))


GROUP_KEYS: Dict[str, GroupKey] = {
    "supervisor": GroupKey(
        name="supervisor",
        extract=lambda p: p.supervisor,
        label=lambda v: v or UNSPECIFIED_GROUP_LABEL,
        order=_supervisor_order,
        suppresses="supervisor",
    ),
    "level": GroupKey(
        name="level",
        extract=lambda p: p.application.level_abbrev or p.application.level,
        label=lambda v: v or "Unknown level",
        order=lambda v: (LEVEL_GROUP_ORDER.get(v, len(LEVEL_GROUP_ORDER)), ascii_fold(v)),
        # deliberately no `suppresses`: the headline shows MSc:4, and a bare
        # semester number would be meaningless.
    ),
    "type": GroupKey(
        name="type",
        extract=lambda p: p.application.type_tag or "other",
        label=lambda v: v.capitalize(),
        order=lambda v: (TYPE_GROUP_ORDER.get(v, len(TYPE_GROUP_ORDER)), v),
        suppresses="type",
    ),
    "location": GroupKey(
        name="location",
        extract=lambda p: p.application.cls.bucket,
        label=lambda v: LOCATION_LABELS.get(v, v.capitalize()),
        order=lambda v: (LOCATION_GROUP_ORDER.get(v, len(LOCATION_GROUP_ORDER)), v),
    ),
    "university": GroupKey(
        name="university",
        extract=lambda p: p.application.university,
        label=lambda v: v or "Unknown university",
        order=lambda v: (0 if v else 1, ascii_fold(v)),
        suppresses="university",
    ),
    "year": GroupKey(
        name="year",
        extract=lambda p: str(p.application.timestamp.year),
        label=lambda v: v,
        order=lambda v: (int(v),),
        follows_sort=True,
    ),
}


@dataclass
class GroupNode:
    key: Optional[GroupKey] = None
    value: str = ""
    children: Dict[str, "GroupNode"] = field(default_factory=dict)
    placements: List[Placement] = field(default_factory=list)

    def counts(self) -> Tuple[int, int]:
        """(real, mirror) placements in this subtree."""
        reals = sum(1 for p in self.placements if p.kind == "real")
        mirrors = len(self.placements) - reals
        for child in self.children.values():
            child_reals, child_mirrors = child.counts()
            reals += child_reals
            mirrors += child_mirrors
        return reals, mirrors


def build_placements(
    applications: List[Application], *, keys: List[GroupKey]
) -> List[Placement]:
    """Real placements for every application, plus mirrors under the other
    supervisors it names.

    Two sources feed the mirrors: the "2nd Preference of Supervisor" column
    (2021 only -- the question was dropped afterwards) and full names written
    into the free-text answers, which is how applicants have expressed interest
    in several people ever since.

    Mirrors are derived from the already-filtered list, so a mirror can never
    point at an entry that is not in the file. They are only produced when the
    tree actually groups by supervisor -- otherwise a mirror would land in the
    same position as its target and be a verbatim duplicate.
    """
    grouped_by_supervisor = any(k.name == "supervisor" for k in keys)
    placements = []
    for app in applications:
        cls = app.cls
        placements.append(Placement(application=app, supervisor=cls.supervisor_1))
        if not grouped_by_supervisor:
            continue
        secondary = []
        if cls.supervisor_2 and cls.supervisor_2 != cls.supervisor_1:
            secondary.append((cls.supervisor_2, "mirror"))
        secondary += [(name, "mention") for name in cls.mentioned]
        for supervisor, kind in secondary:
            placements.append(
                Placement(
                    application=app,
                    supervisor=supervisor,
                    kind=kind,
                    target_id=cls.custom_id,
                    via=cls.supervisor_1 or UNSPECIFIED_GROUP_LABEL,
                )
            )
    return placements


def build_tree(placements: List[Placement], *, keys: List[GroupKey]) -> GroupNode:
    """Bucket placements into a tree. Input order is preserved within each leaf."""
    root = GroupNode()
    for placement in placements:
        node = root
        for key in keys:
            value = key.extract(placement)
            child = node.children.get(value)
            if child is None:
                child = GroupNode(key=key, value=value)
                node.children[value] = child
            node = child
        node.placements.append(placement)
    return root


##
# Emission.


@dataclass
class OrgWriter:
    """Writes org, inserting a blank line before every heading except the first
    child of the heading directly above it.

    Example:
        >>> w = OrgWriter(sys.stdout)
        >>> w.heading(1, "Parent")
        * Parent
        >>> w.heading(2, "Child")
        ** Child
        >>> w.line(":PROPERTIES:")
        :PROPERTIES:
        >>> w.line(":END:")
        :END:
        >>> w.heading(3, "Section")
        <BLANKLINE>
        *** Section
        >>> w.heading(2, "Sibling")
        <BLANKLINE>
        ** Sibling
    """

    out: TextIO
    _prev_heading_level: Optional[int] = None
    _prev_blank: bool = False
    _started: bool = False

    def line(self, text: str = "") -> None:
        print(text, file=self.out)
        self._prev_heading_level = None
        self._prev_blank = text == ""
        self._started = True

    def lines(self, text: str) -> None:
        for one in text.split("\n"):
            self.line(one)

    def heading(self, level: int, text: str) -> None:
        needs_blank = self._prev_heading_level != level - 1
        if self._started and needs_blank and not self._prev_blank:
            print("", file=self.out)
        print("*" * level + " " + text, file=self.out)
        self._prev_heading_level = level
        self._prev_blank = False
        self._started = True


def headline_tags(app: Application, *, extra: Tuple[str, ...] = ()) -> List[str]:
    """Org tags for an entry, deduped and order-preserving."""
    cls = app.cls
    candidates = [app.level_tag, app.type_tag, cls.bucket, cls.country, *extra]
    tags: List[str] = []
    for tag in candidates:
        if tag and tag not in tags:
            tags.append(tag)
    return tags


def render_headline(
    app: Application,
    *,
    suppressed: FrozenSet[str],
    at_tag_kinds: FrozenSet[str],
    extra_tags: Tuple[str, ...] = (),
) -> str:
    """The pipe-separated headline text, minus the leading stars."""
    cls = app.cls
    prefix = []
    if "origin" in at_tag_kinds and cls.origin_at_tag:
        prefix.append(f"@{cls.origin_at_tag}")
    if "status" in at_tag_kinds and cls.status_at_tag:
        prefix.append(f"@{cls.status_at_tag}")

    segments = [app.name or "(no name)", app.level_segment()]
    if "type" not in suppressed:
        segments.append(app.type_tag or app.application_type or "?")
    if "university" not in suppressed and app.university:
        university = app.university
        if len(university) > UNIVERSITY_HEADLINE_MAXLEN:
            university = university[: UNIVERSITY_HEADLINE_MAXLEN - 1].rstrip() + "…"
        segments.append(university)
    if "supervisor" not in suppressed and cls.supervisor_1:
        segments.append(cls.supervisor_1)

    # Escape the free-form fields, then append the date -- its brackets are an
    # intentional org timestamp and must survive.
    body = org_title_escape(" | ".join(segments))
    body += f" | [{app.timestamp.strftime('%Y-%m-%d')}]"
    # at-tags are space-separated words before the name; fields are pipe-separated
    text = " ".join(prefix + [body])
    tags = headline_tags(app, extra=extra_tags)
    if not tags:
        return text
    tag_text = ":" + ":".join(tags) + ":"
    padding = max(1, HEADLINE_TAG_COLUMN - len(text) - len(tag_text))
    return text + " " * padding + tag_text


def entry_properties(app: Application) -> List[Tuple[str, str]]:
    cls = app.cls
    items: List[Tuple[str, str]] = [
        ("CUSTOM_ID", cls.custom_id),
        ("DATE", app.timestamp.strftime("[%Y-%m-%d %a]")),
        ("EMAIL", org_mailto(app.email) if app.email else ""),
        (
            "MATRICULATION-ID",
            app.matriculation if looks_like_matriculation(app.matriculation) else "",
        ),
        ("UNIVERSITY", app.university),
        ("COUNTRY", COUNTRY_LABELS.get(cls.country or "", "")),
        ("LEVEL", app.level),
        ("TYPE", app.application_type),
        ("SEMESTER", app.semester),
        ("STATUS", app.status),
        ("ENGLISH", app.english),
        ("MINOR", app.minor),
    ]
    items += [
        (f"SKILL_{label}", "" if score is None else str(score))
        for label, score in app.skills.items()
    ]
    items += [
        ("FRAMEWORK", app.framework),
        ("GPU", app.gpu),
        ("SUPERVISOR_1", app.supervisor_1),
        ("SUPERVISOR_2", app.supervisor_2),
        ("SUPERVISORS_MENTIONED", "; ".join(cls.mentioned)),
    ]
    if app.cv_url:
        items.append(("CV", f"[[{app.cv_url}][CV]]"))
    if app.grades_url:
        items.append(("GRADES", f"[[{app.grades_url}][grades]]"))
    return [(key, org_property_escape(value)) for key, value in items if value]


def render_real(
    placement: Placement,
    *,
    level: int,
    writer: OrgWriter,
    suppressed: FrozenSet[str],
    at_tag_kinds: FrozenSet[str],
) -> None:
    app = placement.application
    writer.heading(
        level, render_headline(app, suppressed=suppressed, at_tag_kinds=at_tag_kinds)
    )
    writer.line(":PROPERTIES:")
    for key, value in entry_properties(app):
        writer.line(f":{key}: {value}")
    writer.line(":END:")

    for title, body in (
        ("Research topic", app.topic),
        ("Relevant experience", app.experience),
        ("Anything else", app.extra),
    ):
        if body.strip():
            writer.heading(level + 1, title)
            writer.lines(org_body_escape(body))


def render_mirror(
    placement: Placement,
    *,
    level: int,
    writer: OrgWriter,
    suppressed: FrozenSet[str],
    at_tag_kinds: FrozenSet[str],
    emitted_ids: FrozenSet[str],
) -> None:
    app = placement.application
    extra = ("mirror",) if placement.kind == "mirror" else ("mirror", "mentioned")
    writer.heading(
        level,
        render_headline(
            app, suppressed=suppressed, at_tag_kinds=at_tag_kinds, extra_tags=extra
        ),
    )
    description = f"full entry under {placement.via}"
    if placement.target_id in emitted_ids:
        writer.line(f"[[#{placement.target_id}][{org_title_escape(description)}]]")
    else:  # unreachable while mirrors derive from the filtered list
        writer.line(f"{description} (not shown)")


def render_node(
    node: GroupNode,
    *,
    level: int,
    writer: OrgWriter,
    suppressed: FrozenSet[str],
    at_tag_kinds: FrozenSet[str],
    emitted_ids: FrozenSet[str],
    descending: bool,
) -> None:
    for placement in node.placements:
        if placement.kind == "real":
            render_real(
                placement,
                level=level,
                writer=writer,
                suppressed=suppressed,
                at_tag_kinds=at_tag_kinds,
            )
        elif placement.kind in ("mirror", "mention"):
            render_mirror(
                placement,
                level=level,
                writer=writer,
                suppressed=suppressed,
                at_tag_kinds=at_tag_kinds,
                emitted_ids=emitted_ids,
            )
        else:
            raise ValueError(f"unknown placement kind: {placement.kind}")

    if not node.children:
        return
    key = next(iter(node.children.values())).key
    assert key is not None
    reverse = descending if key.follows_sort else False
    for value in sorted(node.children, key=key.order, reverse=reverse):
        child = node.children[value]
        reals, mirrors = child.counts()
        count = f"{reals}+{mirrors}" if mirrors else str(reals)
        writer.heading(level, f"{org_title_escape(key.label(value))} ({count})")
        render_node(
            child,
            level=level + 1,
            writer=writer,
            suppressed=suppressed | ({key.suppresses} if key.suppresses else frozenset()),
            at_tag_kinds=at_tag_kinds,
            emitted_ids=emitted_ids,
            descending=descending,
        )


def render_org(
    tree: GroupNode,
    *,
    out: TextIO,
    shown: int,
    total: int,
    filter_description: str,
    source: str,
    keys: List[GroupKey],
    at_tag_kinds: FrozenSet[str],
    emitted_ids: FrozenSet[str],
    descending: bool,
) -> None:
    writer = OrgWriter(out)
    writer.line("#+TITLE: Schütze Lab (CIS) Thesis/Internship Applications")
    writer.line("#+STARTUP: overview")
    # Without H:9 an export flattens everything below level 3 into plain lists,
    # and three grouping keys already put free text at level 5.
    writer.line("#+OPTIONS: H:9")
    writer.line(
        "#+COLUMNS: %70ITEM %8LEVEL %10TYPE %SKILL_PYTHON %SKILL_ML %SKILL_DL"
        " %SKILL_TRANSFORMERS %SUPERVISOR_1"
    )
    writer.line(location_group_tags())
    writer.line(
        f"# generated by cis-applications2org on "
        f"{datetime.date.today().isoformat()} from {source}"
    )
    writer.line(f"# {shown} of {total} shown; filters: {filter_description}")
    writer.line("# structure: " + (",".join(k.name for k in keys) if keys else "none"))
    render_node(
        tree,
        level=1,
        writer=writer,
        suppressed=frozenset(),
        at_tag_kinds=at_tag_kinds,
        emitted_ids=emitted_ids,
        descending=descending,
    )

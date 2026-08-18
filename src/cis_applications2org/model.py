"""Reading the form export and deriving everything the renderer needs.

`load_applications` is a pure sheet reader; `enrich` attaches every derived
value. Both run on the full sheet, before any filtering, so nothing they
produce can shift with command-line flags.
"""
from __future__ import annotations

import datetime
import os
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import openpyxl

DEFAULT_XLSX = os.environ.get("CIS_APPLICATIONS_XLSX") or os.path.expanduser(
    "~/Downloads/Application for MSc_BSc thesis at Schuetze Lab (CIS) (Responses).xlsx"
)
DEFAULT_SHEET = "Form Responses 1"

##
# Header keys, normalized by `normalize_header`. "Email address"/"Email Address"
# and the twice-present upload questions collapse to a single key each; the
# loader then takes the first non-empty occurrence.
H_TIMESTAMP = "timestamp"
H_NAME = "full name"
H_EMAIL = "email address"
H_MATRICULATION = "matriculation number"
H_UNIVERSITY = "your university"
H_LEVEL = "level of studies"
H_TYPE = "type of application"
H_SEMESTER = "which semester is it of your studies?"
H_ENGLISH = "can you do your entire thesis in english?"
H_STATUS = "please select your status"
H_MINOR = "minor area"
H_EXPERIENCE = (
    "please list courses, project work or other experience relevant to above areas"
)
H_FRAMEWORK = "preferred deep learning framework"
H_GPU = "do you have access to gpu(s)? if so, please state the type and number?"
H_TOPIC = "if you have a research topic you want to work on, please describe it briefly."
H_SUPERVISOR_1 = "preference of supervisor"
H_SUPERVISOR_2 = "2nd preference of supervisor"
H_EXTRA = "anything else you want to say?"
H_CV = "please upload your cv (pdf only)"
H_GRADES = "please upload your grade sheet (pdf only)"

# property-drawer suffix -> header key
SKILL_HEADERS = {
    "PYTHON": "self assessment of skills [programming in python]",
    "ML": "self assessment of skills [machine learning]",
    "DL": "self assessment of skills [deep learning]",
    "TRANSFORMERS": "self assessment of skills [transformer models of nlp]",
}

LEVEL_TAGS = {"masters": "msc", "bachelors": "bsc"}
LEVEL_ABBREVS = {"masters": "MSc", "bachelors": "BSc"}

# Hardcoded rules for `--type-preset`. The raw answers are free-form; these
# catch the spelling variants actually present in the sheet (e.g. "Summer
# Intern", "internship/working student", "IDP (TUM)", "6-12 ECTS practical").
# Dict order doubles as tag precedence for answers naming several kinds, such
# as "Internship/Thesis/Collaboration". This is NOT the same as
# TYPE_GROUP_ORDER in render.py, which orders groups by duration -- do not
# "fix" one to match the other.
TYPE_PRESETS: Dict[str, re.Pattern] = {
    "thesis": re.compile(r"thesis", re.IGNORECASE),
    "internship": re.compile(
        r"intern|working\s*student|practical|daad-wise", re.IGNORECASE
    ),
    "idp": re.compile(r"\bidp\b|interdisciplinary", re.IGNORECASE),
}

##
# Location. Country slugs are used verbatim as org tags, so they must stay
# within org's tag charset ([A-Za-z0-9_@#%]).

# (pattern matched against an ascii-folded university name, country, bucket override)
UNIVERSITY_RULES: List[Tuple[re.Pattern, str, Optional[str]]] = [
    (re.compile(r"\blmu\b|ludwig|munich|munchen|\btum\b|technische universitat munchen"), "germany", "munich"),
    (re.compile(r"saarland|saarlandes|rwth|aachen|hamburg|konstanz|potsdam|koblenz"
                r"|karlsruhe|\bkit\b|tubingen|erlangen|friedrich-alexander|heidelberg"
                r"|stuttgart|\bbonn\b|gottingen|darmstadt|bielefeld|wurzburg|freiburg"
                r"|mannheim|leipzig|dresden|jena|trier|passau|regensburg"), "germany", None),
    (re.compile(r"eindhoven|groningen|vrije universiteit|amsterdam|utrecht|delft|leiden|tilburg"), "netherlands", None),
    (re.compile(r"telecom|polytechnique|lorraine|sorbonne|\bparis\b|inria|grenoble|toulouse"), "france", None),
    (re.compile(r"bologna|torino|turin|milano|sapienza|padova|trento|pisa"), "italy", None),
    (re.compile(r"uppsala|\bkth\b|chalmers|\blund\b|stockholm|gothenburg"), "sweden", None),
    (re.compile(r"copenhagen|kobenhavn|aarhus|\bdtu\b"), "denmark", None),
    (re.compile(r"czech technical|charles university|masaryk|cerge"), "czechia", None),
    (re.compile(r"barcelona|madrid|pompeu fabra|politecnica de catalunya"), "spain", None),
    (re.compile(r"\bku leuven\b|leuven|ghent|antwerp|brussels"), "belgium", None),
    (re.compile(r"vienna|wien|\btu graz\b|graz|innsbruck|salzburg"), "austria", None),
    (re.compile(r"helsinki|aalto|tampere"), "finland", None),
    (re.compile(r"warsaw|krakow|jagiellonian|poznan"), "poland", None),
    (re.compile(r"athens|thessaloniki|crete"), "greece", None),
    (re.compile(r"lisbon|porto|coimbra"), "portugal", None),
    (re.compile(r"budapest|eotvos"), "hungary", None),
    (re.compile(r"bucharest|cluj"), "romania", None),
    (re.compile(r"ljubljana|zagreb|belgrade|sofia"), "eu_other", None),
    (re.compile(r"\beth\b|epfl|zurich|lausanne|\bbasel\b|\bbern\b|geneva|\busi\b"), "switzerland", None),
    (re.compile(r"\boslo\b|\bntnu\b|bergen|trondheim"), "norway", None),
    (re.compile(r"oxford|cambridge|imperial college|edinburgh|\bucl\b"
                r"|university college london|manchester|\bkcl\b|king's college"
                r"|sheffield|warwick|\bbath\b|glasgow"), "uk", None),
    (re.compile(r"stanford|princeton|harvard|\bmit\b|berkeley|carnegie|george washington"
                r"|arizona|columbia|cornell|\bnyu\b|university of california|caltech"
                r"|michigan|illinois|texas|washington|georgia tech|johns hopkins"
                r"|massachusetts institute"), "usa", None),
    (re.compile(r"toronto|mcgill|waterloo|british columbia|montreal|alberta"), "canada", None),
    (re.compile(r"melbourne|sydney|australian national|monash|queensland"), "australia", None),
    (re.compile(r"tehran|sharif|amirkabir|isfahan|shiraz|\biran\b|khaje|khajeh"
                r"|ferdowsi|tarbiat|shahid beheshti|\biust\b|urmia|tabriz"), "iran", None),
    (re.compile(r"\biit\b|indian institute|\bbits\b|birla|\biiit\b"
                r"|international institute of information technology|manipal|vellore"
                r"|\bvit\b|jadavpur|delhi technological|\bnit\b|amrita|anna university"
                r"|\bisi\b|jawaharlal"), "india", None),
    (re.compile(r"bogazici|sabanci|yildiz|hacettepe|gebze|bilkent|\bkoc\b"
                r"|middle east technical|\bodtu\b|\bmetu\b|istanbul|ankara|ozyegin"
                r"|\bitu\b|turkey|turkiye"), "turkey", None),
    (re.compile(r"nanyang|national university of singapore|\bntu\b|\bnus\b|\bsmu\b"), "singapore", None),
    (re.compile(r"tokyo|kyoto|osaka|waseda|keio|tohoku|nagoya|\bjaist\b|\bnaist\b"), "japan", None),
    (re.compile(r"hanyang|seoul|\bkaist\b|yonsei|korea university|postech|sungkyunkwan"), "south_korea", None),
    (re.compile(r"mohamed bin zayed|khalifa university|\bmbzuai\b|\bnyu abu dhabi\b"), "uae", None),
    (re.compile(r"tsinghua|peking|fudan|zhejiang|shanghai jiao|nanjing|wuhan"
                r"|harbin|\bustc\b|renmin|beihang|\bcuhk\b|hong kong"), "china", None),
    (re.compile(r"african institute|\baims\b|makerere|nairobi|cape town|witwatersrand"
                r"|addis ababa|\bknust\b"), "africa", None),
    (re.compile(r"\bcairo\b|\bauc\b|alexandria|ain shams"), "egypt", None),
    (re.compile(r"\bkfupm\b|king abdullah|\bkaust\b|king saud"), "saudi_arabia", None),
    (re.compile(r"tel aviv|technion|hebrew university|ben-gurion|weizmann"), "israel", None),
    (re.compile(r"\bnust\b|lahore|\blums\b|karachi|islamabad"), "pakistan", None),
    (re.compile(r"\bbuet\b|dhaka|bangladesh"), "bangladesh", None),
    (re.compile(r"\bhcmut\b|vietnam|hanoi"), "vietnam", None),
    (re.compile(r"chulalongkorn|mahidol|thailand"), "thailand", None),
    (re.compile(r"\bitb\b|indonesia|gadjah mada"), "indonesia", None),
    (re.compile(r"\bunam\b|tecnologico de monterrey|mexico"), "mexico", None),
    (re.compile(r"\busp\b|unicamp|\bufmg\b|brazil|brasil"), "brazil", None),
    (re.compile(r"buenos aires|\buba\b|argentina"), "argentina", None),
    (re.compile(r"moscow|\bhse\b|saint petersburg|novosibirsk|russia"), "russia", None),
    (re.compile(r"kyiv|kiev|kharkiv|ukraine"), "ukraine", None),
    (re.compile(r"minsk|belarus"), "belarus", None),
    (re.compile(r"yerevan|armenia"), "armenia", None),
    (re.compile(r"tbilisi|georgia tech state"), "georgia_country", None),
]

# Institutional email domains, checked before the bare TLD and longest-first.
DOMAIN_COUNTRIES: Dict[str, str] = {
    "lmu.de": "germany",
    "campus.lmu.de": "germany",
    "tum.de": "germany",
    "mytum.de": "germany",
    "in.tum.de": "germany",
    "ethz.ch": "switzerland",
    "mbzuai.ac.ae": "uae",
}

# Bare TLD fallback. Deliberately excludes com/org/net and the free-mail hosts.
TLD_COUNTRIES: Dict[str, str] = {
    "de": "germany", "at": "austria", "ch": "switzerland", "nl": "netherlands",
    "fr": "france", "it": "italy", "es": "spain", "be": "belgium", "se": "sweden",
    "dk": "denmark", "no": "norway", "fi": "finland", "cz": "czechia", "pl": "poland",
    "gr": "greece", "pt": "portugal", "hu": "hungary", "ro": "romania",
    "uk": "uk", "ie": "ireland", "ir": "iran", "in": "india", "tr": "turkey",
    "sg": "singapore", "jp": "japan", "kr": "south_korea", "cn": "china",
    "ae": "uae", "sa": "saudi_arabia", "il": "israel", "pk": "pakistan",
    "bd": "bangladesh", "vn": "vietnam", "th": "thailand", "id": "indonesia",
    "mx": "mexico", "br": "brazil", "ar": "argentina", "ru": "russia",
    "ua": "ukraine", "by": "belarus", "am": "armenia", "eg": "egypt",
    "ca": "canada", "au": "australia", "nz": "new_zealand", "edu": "usa",
    "gov": "usa",
}

FREE_MAIL_DOMAINS = {
    "gmail.com", "googlemail.com", "yahoo.com", "yahoo.de", "outlook.com",
    "outlook.de", "hotmail.com", "hotmail.de", "protonmail.com", "proton.me",
    "icloud.com", "web.de", "gmx.de", "gmx.net", "yandex.com", "aol.com",
    "mail.com", "live.com", "qq.com", "163.com", "me.com", "msn.com",
}

LOCATION_BUCKETS = ("munich", "germany", "eu", "west", "iran", "world")

LOCATION_LABELS = {
    "munich": "Munich", "germany": "Germany", "eu": "EU",
    "west": "West", "iran": "Iran", "world": "World",
}

# bucket -> enclosing bucket; "world" is the root.
LOCATION_PARENT: Dict[str, str] = {
    "munich": "germany",
    "germany": "eu",
    "eu": "west",
    "west": "world",
    "iran": "world",
}

COUNTRY_BUCKETS: Dict[str, str] = {
    "germany": "germany",
    "netherlands": "eu", "france": "eu", "italy": "eu", "sweden": "eu",
    "denmark": "eu", "czechia": "eu", "spain": "eu", "belgium": "eu",
    "austria": "eu", "finland": "eu", "poland": "eu", "greece": "eu",
    "portugal": "eu", "hungary": "eu", "romania": "eu", "ireland": "eu",
    "eu_other": "eu",
    "switzerland": "west", "norway": "west", "uk": "west", "usa": "west",
    "canada": "west", "australia": "west", "new_zealand": "west",
    "iran": "iran",
}

COUNTRY_LABELS: Dict[str, str] = {
    "germany": "Germany", "netherlands": "Netherlands", "france": "France",
    "italy": "Italy", "sweden": "Sweden", "denmark": "Denmark",
    "czechia": "Czechia", "spain": "Spain", "belgium": "Belgium",
    "austria": "Austria", "finland": "Finland", "poland": "Poland",
    "greece": "Greece", "portugal": "Portugal", "hungary": "Hungary",
    "romania": "Romania", "ireland": "Ireland", "eu_other": "Europe (other)",
    "switzerland": "Switzerland", "norway": "Norway", "uk": "United Kingdom",
    "usa": "United States", "canada": "Canada", "australia": "Australia",
    "new_zealand": "New Zealand", "iran": "Iran", "india": "India",
    "turkey": "Turkey", "singapore": "Singapore", "japan": "Japan",
    "south_korea": "South Korea", "china": "China", "uae": "United Arab Emirates",
    "saudi_arabia": "Saudi Arabia", "israel": "Israel", "pakistan": "Pakistan",
    "bangladesh": "Bangladesh", "vietnam": "Vietnam", "thailand": "Thailand",
    "indonesia": "Indonesia", "mexico": "Mexico", "brazil": "Brazil",
    "argentina": "Argentina", "russia": "Russia", "ukraine": "Ukraine",
    "belarus": "Belarus", "armenia": "Armenia", "georgia_country": "Georgia",
    "africa": "Africa", "egypt": "Egypt",
}

# Buckets whose applicants get an `origin` at-tag. The form never asks
# nationality, so the tag infers it from where someone studies -- which only
# holds where domestic students dominate. Munich was excluded from the start
# for this reason, and the rest of Western Europe turns out to be just as
# international: the sheet has a Polish name at a Dutch university, an Iranian
# name at an Italian one, a Chinese name at a French one. Location is still
# recorded factually by the org tags; only the inferred adjective is withheld.
ORIGIN_AT_TAG_BUCKETS = ("iran", "world")

# Adjective used for the `origin` at-tag. This is the country of the
# applicant's *university*, not self-reported nationality.
COUNTRY_DEMONYMS: Dict[str, str] = {
    "iran": "Iranian", "india": "Indian", "turkey": "Turkish",
    "singapore": "Singaporean", "japan": "Japanese", "south_korea": "Korean",
    "china": "Chinese", "uae": "Emirati", "saudi_arabia": "Saudi",
    "israel": "Israeli", "pakistan": "Pakistani", "bangladesh": "Bangladeshi",
    "vietnam": "Vietnamese", "thailand": "Thai", "indonesia": "Indonesian",
    "mexico": "Mexican", "brazil": "Brazilian", "argentina": "Argentine",
    "russia": "Russian", "ukraine": "Ukrainian", "belarus": "Belarusian",
    "armenia": "Armenian", "georgia_country": "Georgian", "africa": "African",
    "egypt": "Egyptian", "usa": "American", "canada": "Canadian",
    "uk": "British", "australia": "Australian", "new_zealand": "NewZealander",
    "switzerland": "Swiss", "norway": "Norwegian", "netherlands": "Dutch",
    "france": "French", "italy": "Italian", "sweden": "Swedish",
    "denmark": "Danish", "czechia": "Czech", "spain": "Spanish",
    "belgium": "Belgian", "austria": "Austrian", "finland": "Finnish",
    "poland": "Polish", "greece": "Greek", "portugal": "Portuguese",
    "hungary": "Hungarian", "romania": "Romanian", "ireland": "Irish",
}

##
# Supervisors.
SUPERVISOR_TITLE_RE = re.compile(r"^(?:dr|prof|professor|herr|frau)\.?\s+", re.IGNORECASE)
UNSPECIFIED_SUPERVISOR_RE = re.compile(
    r"^(?:uncertain|unsure|not\s+sure|no\s+preference|any|anyone|none|n/?a|-+)\b",
    re.IGNORECASE,
)
# Short forms that unambiguously denote one person in this sheet. Kept explicit
# on purpose: resolving first names against the corpus would make group labels
# depend on which rows survive filtering. These are the only real names in the
# source; they are public lab-staff names, not applicant data.
SUPERVISOR_ALIASES: Dict[str, str] = {
    "haris": "Haris Jabbar",
    "leonie": "Leonie Weissweiler",
}

UNSPECIFIED_GROUP_LABEL = "Unspecified"

##
# At-tags.
AT_TAG_KINDS = ("origin", "status")
STATUS_AT_TAGS: Dict[str, Optional[str]] = {
    "lmu computational linguistics program (bsc/msc)": "CIS",
    "other lmu student": "LMU",
    # "Outside LMU" is the default assumption and gets no tag. "Yes" is a
    # leftover from the differently-worded 2021 question -- known data, not an
    # unknown value, so it maps to None rather than raising.
    "outside lmu": None,
    "yes": None,
}

_WARNED: set = set()


def warn(message: str) -> None:
    """Print a one-off warning to stderr; repeats of the same text are dropped."""
    if message not in _WARNED:
        _WARNED.add(message)
        print(f"cis-applications2org: warning: {message}", file=sys.stderr)


##
# Text helpers.

_FOLD_EXTRA = str.maketrans(
    {"ı": "i", "İ": "i", "ß": "ss", "ø": "o", "đ": "d", "ł": "l", "æ": "ae", "œ": "oe"}
)


def ascii_fold(s: str) -> str:
    """Casefold and strip diacritics so matching and sorting behave.

    Needed for real values in this sheet: one university name carries a leading
    Arabic combining mark, and the dotless i in "Yıldız" defeats re.IGNORECASE.

    Example:
        >>> ascii_fold("Yıldız Teknik University")
        'yildiz teknik university'
        >>> ascii_fold("Ayşe Öztürk")
        'ayse ozturk'
    """
    decomposed = unicodedata.normalize("NFKD", s)
    stripped = "".join(c for c in decomposed if not unicodedata.combining(c))
    return stripped.casefold().translate(_FOLD_EXTRA)


def ascii_slug(s: str) -> str:
    """Reduce a string to `[a-z0-9-]` for use in a CUSTOM_ID.

    Example:
        >>> ascii_slug("Ayşe Öztürk")
        'ayse-ozturk'
    """
    folded = ascii_fold(s).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]+", "-", folded).strip("-")


def normalize_header(s: str) -> str:
    """Casefold and collapse whitespace so header lookups survive cosmetic edits.

    Example:
        >>> normalize_header("  Email   Address ")
        'email address'
    """
    return re.sub(r"\s+", " ", str(s)).strip().lower()


def cell_str(value) -> str:
    """Render a cell as a trimmed string, undoing xlsx's float-ification of integers.

    Example:
        >>> cell_str(10203040.0)
        '10203040'
    """
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_skill(value) -> Optional[int]:
    """Normalize a skill self-assessment to its leading integer.

    The form used a numeric scale in some years and labels like "3 Comfortable"
    in others.

    Example:
        >>> parse_skill("5 Very Good"), parse_skill(4.0), parse_skill(None)
        (5, 4, None)
    """
    s = cell_str(value)
    m = re.match(r"\s*(\d+)", s)
    return int(m.group(1)) if m else None


def looks_like_matriculation(value: str) -> bool:
    """Whether a matriculation answer is a real ID rather than a placeholder.

    Applicants from outside LMU routinely answer "-", "NA" or "n/a".

    Example:
        >>> looks_like_matriculation("10203040"), looks_like_matriculation("N/A")
        (True, False)
    """
    return len(value) >= 5 and sum(c.isdigit() for c in value) >= 4


##
# Classification.


def location_ancestors(bucket: str) -> List[str]:
    """A bucket plus every bucket enclosing it, innermost first.

    Example:
        >>> location_ancestors("munich")
        ['munich', 'germany', 'eu', 'west', 'world']
        >>> location_ancestors("iran")
        ['iran', 'world']
    """
    chain = [bucket]
    while chain[-1] in LOCATION_PARENT:
        chain.append(LOCATION_PARENT[chain[-1]])
    return chain


def classify_country(university: str, email: str) -> Optional[str]:
    """Country slug for an applicant, from the university name then the email domain.

    Example:
        >>> classify_country("Sharif University of Technology", "x@example.com")
        'iran'
        >>> classify_country("NA", "x@gmail.com") is None
        True
    """
    folded = ascii_fold(university)
    if folded:
        for pattern, country, _bucket in UNIVERSITY_RULES:
            if pattern.search(folded):
                return country

    domain = email.rsplit("@", 1)[-1].strip().lower()
    if not domain or domain in FREE_MAIL_DOMAINS:
        return None
    for candidate in sorted(DOMAIN_COUNTRIES, key=len, reverse=True):
        if domain == candidate or domain.endswith("." + candidate):
            return DOMAIN_COUNTRIES[candidate]
    for part in reversed(domain.split(".")):
        if part in TLD_COUNTRIES:
            return TLD_COUNTRIES[part]
    return None


def classify_bucket(university: str, country: Optional[str]) -> str:
    """Location bucket, honouring the Munich override on the university rules."""
    folded = ascii_fold(university)
    if folded:
        for pattern, _country, bucket in UNIVERSITY_RULES:
            if bucket and pattern.search(folded):
                return bucket
    if country is None:
        return "world"
    return COUNTRY_BUCKETS.get(country, "world")


def normalize_supervisor(raw: str) -> str:
    """Canonical supervisor name; empty string means no preference was given.

    Example:
        >>> normalize_supervisor("Dr. Ada Lovelace")
        'Ada Lovelace'
        >>> normalize_supervisor("Uncertain yet")
        ''
    """
    value = re.sub(r"\s+", " ", raw).strip()
    if not value:
        return ""
    value = SUPERVISOR_TITLE_RE.sub("", value).strip()
    if not value or UNSPECIFIED_SUPERVISOR_RE.match(value):
        return ""
    alias = SUPERVISOR_ALIASES.get(ascii_fold(value))
    if alias:
        return alias
    if " " not in value:
        warn(
            f"supervisor {value!r} is a single name with no SUPERVISOR_ALIASES entry; "
            f"it will form its own group"
        )
    return value


def custom_id_for(name: str, timestamp: datetime.datetime) -> str:
    """Stable, readable anchor for an application.

    Derived only from the name and submission time, both immutable per
    submission, so the anchor survives regeneration, different filter flags and
    new rows being added. Name plus *date* alone is not enough -- applicants
    re-submit the form on the same day.

    Example:
        >>> custom_id_for("Ayşe Öztürk", datetime.datetime(2023, 2, 15, 14, 32, 7))
        'ayse-ozturk-20230215T143207'
    """
    return f"{ascii_slug(name) or 'applicant'}-{timestamp.strftime('%Y%m%dT%H%M%S')}"


def detect_mentioned_supervisors(text: str, *, names: List[str]) -> List[str]:
    """Supervisor names written out in full somewhere in an applicant's free text.

    The form dropped its "2nd Preference of Supervisor" question after 2021, so
    applicants now express interest in several people by listing the lab's
    public thesis proposals and naming who proposed each. Only full names
    count: matching on a lone surname pulls in people who are not supervisors
    at all.

    Example:
        >>> detect_mentioned_supervisors(
        ...     "Topic 3: pragmatic categories (Ada Lovelace)",
        ...     names=["Ada Lovelace", "Grace Hopper"])
        ['Ada Lovelace']
    """
    folded = ascii_fold(text)
    found = []
    for full in names:
        parts = [p for p in ascii_fold(full).split() if len(p) > 1]
        if len(parts) < 2:
            continue
        if re.search(r"\b" + r"\s+".join(map(re.escape, parts)) + r"\b", folded):
            found.append(full)
    return sorted(found)


##


@dataclass
class Classification:
    """Everything derived from a row rather than read from it."""

    custom_id: str
    country: Optional[str]
    bucket: str
    supervisor_1: str
    supervisor_2: str
    origin_at_tag: Optional[str]
    status_at_tag: Optional[str]
    mentioned: List[str] = field(default_factory=list)


@dataclass
class Application:
    timestamp: datetime.datetime
    name: str
    email: str
    matriculation: str
    university: str
    level: str
    application_type: str
    semester: str
    english: str
    status: str
    minor: str
    skills: Dict[str, Optional[int]]
    experience: str
    framework: str
    gpu: str
    topic: str
    supervisor_1: str
    supervisor_2: str
    extra: str
    cv_url: str
    grades_url: str
    raw_text: str = ""
    sheet_row: int = 0
    classification: Optional[Classification] = None

    @property
    def level_tag(self) -> Optional[str]:
        return LEVEL_TAGS.get(self.level.lower())

    @property
    def level_abbrev(self) -> Optional[str]:
        return LEVEL_ABBREVS.get(self.level.lower())

    @property
    def type_tag(self) -> Optional[str]:
        for name, pattern in TYPE_PRESETS.items():
            if pattern.search(self.application_type):
                return name
        return None

    @property
    def cls(self) -> Classification:
        if self.classification is None:
            raise RuntimeError("enrich() must run before the classification is used")
        return self.classification

    @property
    def supervisor_texts(self) -> List[str]:
        """Raw and normalized supervisor values, for filter matching."""
        values = [self.supervisor_1, self.supervisor_2]
        if self.classification is not None:
            values += [self.cls.supervisor_1, self.cls.supervisor_2]
        return [v for v in values if v]

    def level_segment(self) -> str:
        """`MSc:4` -- the level with its semester, never a bare semester number."""
        level = self.level_abbrev or self.level or "?"
        return f"{level}:{self.semester}" if self.semester else level


class SheetReader:
    """Header-name based access to a row, coalescing duplicated columns."""

    def __init__(self, header_row) -> None:
        self.columns: Dict[str, List[int]] = {}
        for index, raw in enumerate(header_row):
            key = normalize_header(raw) if raw is not None else ""
            if not key:
                continue
            self.columns.setdefault(key, []).append(index)

    def get(self, row, header_key: str) -> str:
        """First non-empty value among the columns carrying `header_key`."""
        if header_key not in self.columns:
            raise KeyError(
                f"column {header_key!r} not found in the sheet; "
                f"the form questions may have been renamed"
            )
        for index in self.columns[header_key]:
            value = cell_str(row[index])
            if value:
                return value
        return ""

    def get_raw(self, row, header_key: str):
        for index in self.columns.get(header_key, ()):
            if row[index] is not None:
                return row[index]
        return None


def load_applications(path: str, *, sheet: str = DEFAULT_SHEET) -> List[Application]:
    """Read the sheet. Pure reader: everything derived happens in `enrich`."""
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet not in workbook.sheetnames:
        raise SystemExit(
            f"{path}: no sheet named {sheet!r} (have: {', '.join(workbook.sheetnames)})"
        )
    rows = workbook[sheet].iter_rows(values_only=True)
    header = next(rows)
    width = len(header)
    reader = SheetReader(header)

    applications = []
    for number, row in enumerate(rows, start=2):
        # Google exports are ragged; pad so positional access is always safe.
        row = tuple(row) + (None,) * (width - len(row))
        cells = [cell_str(v) for v in row]
        if not any(cells):
            continue

        timestamp = reader.get_raw(row, H_TIMESTAMP)
        if not isinstance(timestamp, (datetime.datetime, datetime.date)):
            continue
        if not isinstance(timestamp, datetime.datetime):
            timestamp = datetime.datetime.combine(timestamp, datetime.time())

        applications.append(
            Application(
                timestamp=timestamp,
                name=reader.get(row, H_NAME),
                email=reader.get(row, H_EMAIL),
                matriculation=reader.get(row, H_MATRICULATION),
                university=reader.get(row, H_UNIVERSITY),
                level=reader.get(row, H_LEVEL),
                application_type=reader.get(row, H_TYPE),
                semester=reader.get(row, H_SEMESTER),
                english=reader.get(row, H_ENGLISH),
                status=reader.get(row, H_STATUS),
                minor=reader.get(row, H_MINOR),
                skills={
                    label: parse_skill(reader.get_raw(row, key))
                    for label, key in SKILL_HEADERS.items()
                },
                experience=reader.get(row, H_EXPERIENCE),
                framework=reader.get(row, H_FRAMEWORK),
                gpu=reader.get(row, H_GPU),
                topic=reader.get(row, H_TOPIC),
                supervisor_1=reader.get(row, H_SUPERVISOR_1),
                supervisor_2=reader.get(row, H_SUPERVISOR_2),
                extra=reader.get(row, H_EXTRA),
                cv_url=reader.get(row, H_CV),
                grades_url=reader.get(row, H_GRADES),
                raw_text="\n".join(c for c in cells if c),
                sheet_row=number,
            )
        )
    return applications


def enrich(applications: List[Application]) -> None:
    """Attach a `Classification` to every application.

    Runs on the unfiltered list, so nothing it produces depends on which flags
    were passed.
    """
    for app in applications:
        country = classify_country(app.university, app.email)
        bucket = classify_bucket(app.university, country)
        origin = None
        if country and bucket in ORIGIN_AT_TAG_BUCKETS:
            origin = COUNTRY_DEMONYMS.get(country)
        app.classification = Classification(
            custom_id=custom_id_for(app.name, app.timestamp),
            country=country,
            bucket=bucket,
            supervisor_1=normalize_supervisor(app.supervisor_1),
            supervisor_2=normalize_supervisor(app.supervisor_2),
            origin_at_tag=origin,
            status_at_tag=STATUS_AT_TAGS.get(ascii_fold(app.status)),
        )

    # The vocabulary of real supervisor names comes from the whole corpus, so
    # it does not depend on which rows survive filtering.
    known = sorted(
        {s for app in applications for s in (app.cls.supervisor_1, app.cls.supervisor_2) if s}
    )
    for app in applications:
        cls = app.cls
        already = {cls.supervisor_1, cls.supervisor_2}
        cls.mentioned = [
            name
            for name in detect_mentioned_supervisors(
                "\n".join([app.topic, app.experience, app.extra]), names=known
            )
            if name not in already
        ]

    seen: Dict[str, List[Application]] = {}
    for app in applications:
        seen.setdefault(app.cls.custom_id, []).append(app)
    for custom_id, group in seen.items():
        if len(group) == 1:
            continue
        warn(
            f"{len(group)} rows share the CUSTOM_ID {custom_id!r}; "
            f"disambiguating with numeric suffixes"
        )
        for index, app in enumerate(
            sorted(group, key=lambda a: (a.timestamp, a.sheet_row))[1:], start=2
        ):
            app.cls.custom_id = f"{custom_id}-{index}"


@dataclass
class Filters:
    """Compiled filter state; every unset field passes everything."""

    levels: Optional[List[str]] = None
    type_presets: Optional[List[str]] = None
    type_regex: Optional[re.Pattern] = None
    supervisor: Optional[re.Pattern] = None
    include_unspecified_supervisor: bool = False
    locations: Optional[List[str]] = None
    grep: Optional[re.Pattern] = None
    since: Optional[datetime.date] = None
    until: Optional[datetime.date] = None
    english_only: bool = True

    def matches(self, app: Application) -> bool:
        if self.levels is not None and app.level_tag not in self.levels:
            return False
        if self.type_presets is not None:
            if not any(
                TYPE_PRESETS[name].search(app.application_type)
                for name in self.type_presets
            ):
                return False
        if self.type_regex is not None and not self.type_regex.search(
            app.application_type
        ):
            return False
        if self.supervisor is not None:
            matched = any(self.supervisor.search(s) for s in app.supervisor_texts)
            unspecified = not app.cls.supervisor_1 and not app.cls.supervisor_2
            if not matched and not (self.include_unspecified_supervisor and unspecified):
                return False
        if self.locations is not None:
            if not set(location_ancestors(app.cls.bucket)) & set(self.locations):
                return False
        if self.english_only and not app.english.lower().startswith("y"):
            return False
        if self.grep is not None and not self.grep.search(app.raw_text):
            return False
        if self.since is not None and app.timestamp.date() < self.since:
            return False
        if self.until is not None and app.timestamp.date() > self.until:
            return False
        return True

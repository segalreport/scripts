#!/usr/bin/env python3
"""
flock_flag.py
=============
Scans Flock Safety audit log exports for immigration-related and potentially
concerning searches. Accepts both CSV (.csv) and Excel (.xlsx) files — Flock
hands audit results back in either format.

By default it writes a formatted Excel workbook (.xlsx) with two tabs:

  "Flagged Searches" — every flagged row, with all original columns preserved
                       verbatim, presented as a native Excel Table (a frozen
                       header row with filter dropdowns on every column, so you
                       can filter by Flag_Category, agency, etc.) with two
                       prepended columns:
                         Source_File   — filename the row came from
                         Flag_Category — pipe-separated matched category labels

  "Run Summary"      — statistics from the scan: rows reviewed, files/sheets
                       scanned, match rate, warnings, errors, a per-file
                       breakdown, and the category breakdown.

Pass --output NAME.csv to get a plain CSV instead (the legacy format); the
output format is chosen from the --output extension.

Usage
-----
    python flock_flag.py                        # scan . and completed/
    python flock_flag.py --input dir1 dir2      # scan specific directories
    python flock_flag.py --output results.xlsx  # custom output filename
    python flock_flag.py --output results.csv   # plain CSV instead of xlsx
    python flock_flag.py --all-rows             # include unflagged rows too

Expected input format
---------------------
Flock Safety 13-column audit export, as either a .csv or an .xlsx file. Column
headers must include 'Reason' (case-insensitive). The 'Time Frame' field spans
multiple lines; both the CSV reader (multi-line quoted field) and the xlsx
reader (embedded newline) handle this correctly — do not pre-process with
grep/awk.

Excel (.xlsx) files are read with a small built-in parser (stdlib only — no
openpyxl/pandas needed); only the first worksheet is read. If a workbook has
more than one worksheet, or a file's columns differ from the others, the run
reports it as a warning so unread tabs / odd layouts don't pass silently.
Legacy .xls (the old binary format) is NOT supported — re-save as .xlsx or
.csv first.

Files without a 'Reason' header column are silently skipped.

Category logic
--------------
IMMIGRATION: Mutually exclusive — first matching pattern wins. This prevents
double-counting when a reason matches multiple immigration patterns.

IFFY: Allows multiple matches — a single row can be flagged under several
categories simultaneously (e.g., a protest search that also contains PII).

Notes on specific patterns
--------------------------
- \\bice\\b catches standalone "ice"/"ICE" as the reason. In Flock data this
  almost always means the federal agency, but review matches if your data
  includes other uses (icy roads, ice pack, etc.).

- The custody pattern uses negative lookaheads to exclude legitimate phrases
  like "took custody of suspect" or "custody of prisoner."

- Immigration - Structured Dropdown must appear BEFORE Immigration - General
  in the category list. Flock's 2026 dropdown generates reasons like
  "Immigration (civil/administrative)" which contain "immigra" and would
  mislabel as General if the order were reversed.

- The non-reason categories ("because", placeholders like TBD/idk, keyboard
  mashing, joke and insult entries) and the Roma/Traveller and
  mission-creep categories come from EFF's audit-log investigations
  (Nov 2025 - Dec 2026). "Because" and placeholder reasons only match when
  they are the ENTIRE reason, so "fled because..." or "case # TBD" are not
  flagged. Because, mashing, joke and insult checks also run on the Case #
  column (EFF found "LOL" typed as a case number).
"""

import argparse
import csv
import datetime
import io
import os
import re
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter

# =============================================================================
# IMMIGRATION CATEGORIES
# Mutually exclusive — first match wins. More specific patterns first.
# =============================================================================
IMMIGRATION_CATEGORIES = [
    # ICE's Unaccompanied Alien Children (UAC) Safety Verification Initiative
    # pays 287(g) partner police to find and interview immigrant children who
    # crossed the border alone and live with a sponsor. FinePrint found
    # Robstown, TX police logging Flock searches as "UAC SVI" and Florida's
    # wildlife agency typing "UAC" as the case number (with "ICE" as the
    # reason). Checked first, and against the Case # column too, so those
    # searches get this label instead of the generic ICE one. Bare "SVI" is
    # not matched (it is also a Special Victims unit abbreviation).
    (
        "Immigration - UAC Child Checks (UAC SVI)",
        re.compile(
            r"\buac\b|unaccompanied\s*(alien\s*)?(child|children|minors?|juveniles?|kids?)\b|"
            r"safety\s*verification",
            re.IGNORECASE,
        ),
    ),
    # Specific ICE phrases before bare \bice\b so "ice detainer" gets the
    # more descriptive label rather than the generic ICE one.
    (
        "Immigration - ICE Hold / Detainer",
        re.compile(
            r"ice\s*(hold|detainer|warrant|pick.?up|pickup|administrative)",
            re.IGNORECASE,
        ),
    ),
    (
        "Immigration - ICE",
        re.compile(r"\bice\b", re.IGNORECASE),
    ),
    (
        "Immigration - HSI",
        re.compile(
            r"\bhsi\b|homeland\s*security\s*investigations?",
            re.IGNORECASE,
        ),
    ),
    (
        "Immigration - ERO",
        re.compile(
            r"\bero\b|enforcement\s*(and|&|of)\s*removal",
            re.IGNORECASE,
        ),
    ),
    (
        "Immigration - CBP / Border Patrol / USBP",
        re.compile(
            r"\bcbp\b|\busbp\b|border\s*patrol|"
            r"customs\s*[&]+\s*border|customs\s*and\s*border|"
            r"u\.?s\.?\s*border\s*patrol",
            re.IGNORECASE,
        ),
    ),
    (
        "Immigration - Deportation / Removal",
        re.compile(
            r"deportat|removal\s*order|order\s*of\s*removal",
            re.IGNORECASE,
        ),
    ),
    (
        "Immigration - DHS",
        re.compile(
            r"\bdhs\b|dept\.?\s*of\s*homeland\s*security|"
            r"department\s*of\s*homeland",
            re.IGNORECASE,
        ),
    ),
    (
        "Immigration - USCIS",
        re.compile(r"\buscis\b", re.IGNORECASE),
    ),
    # MUST precede Immigration - General.
    # Flock's 2026 dropdown produces "Immigration (civil/administrative)" which
    # contains "immigra" — if General ran first it would grab these entries.
    (
        "Immigration - Structured Dropdown",
        re.compile(r"immigration\s*\(", re.IGNORECASE),
    ),
    (
        "Immigration - General",
        re.compile(r"immigra", re.IGNORECASE),
    ),
]

# =============================================================================
# KEYBOARD-MASHING DETECTOR
# EFF (Sept 2026) documented officers satisfying the mandatory reason field by
# mashing keys: "asdfga", "lkjhg", "HJHJKLHLKHJK", "nbvcxcvbn", "loiuiou",
# "gyghkkghghjkghjk", and one officer's run of "Investigatafy",
# "investigatafyfdlhji", ... No single regex catches these, so this is a small
# set of deterministic rules. It exposes .search() like a compiled regex, so it
# drops into the category list unchanged.
#
#   1. Four keys in a row on one keyboard row, either direction (asdf, hjkl,
#      lkjh, zxcv, nbvc, uiop, ...). "erty", "wert", "trew" and "ytre" are left
#      out: they occur in property, liberty, Ewert, strewn.
#   2. Six or more consonants in a row (y counts as a vowel) using at least
#      three different letters. The distinct-letter rule keeps redaction
#      strings like "XXXXXX" out.
#   3. A 6+ letter word typed only with the right hand (h j k l u i o p n m
#      y) that is either all home-cluster keys (h j k l u i o) or has four
#      consonants in a row: "uiokjk", "loiuiou", "HJKNUILH". Real words like
#      "million", "opinion", "pumpkin" and "Honolulu" pass both tests.
#   4. One letter held down: five or more in a row (x excluded, it is a
#      common redaction character).
#   5. "investigata..." - "investigat" running on into garbage.
#
# Tested against all 53 EFF mashing examples (all caught) and a 255,000-word
# English dictionary (only ~20 obscure words such as "latchstring" or
# "bergschrund" trip it).
# =============================================================================
class _KeyboardMashDetector:
    _ROWS = ("qwertyuiop", "asdfghjkl", "zxcvbnm")
    _EXCLUDED_RUNS = {"erty", "wert", "trew", "ytre"}

    def __init__(self):
        runs = set()
        for row in self._ROWS:
            for seq in (row, row[::-1]):
                for i in range(len(seq) - 3):
                    runs.add(seq[i:i + 4])
        # Plain substring tests: ~4x faster than one big regex alternation,
        # which matters on multi-million-row runs.
        self._row_runs = tuple(sorted(runs - self._EXCLUDED_RUNS))
        # The patterns below run on lowercased text, so no IGNORECASE.
        self._consonants = re.compile(r"[bcdfghjklmnpqrstvwxz]{6,}")
        self._right_hand = re.compile(r"(?<![a-z])[hjkluiopnmy]{6,}(?![a-z])")
        self._right_hand_cons4 = re.compile(r"[hjklpnm]{4}")
        self._held_key = re.compile(r"([a-wyz])\1{4,}")
        self._investigata = re.compile(r"investigata(?!ble)")

    def search(self, text):
        text = text.lower()
        if any(run in text for run in self._row_runs):
            return True
        for m in self._consonants.finditer(text):
            if len(set(m.group())) >= 3:
                return True
        for m in self._right_hand.finditer(text):
            word = m.group()
            if set(word) <= set("hjkluio") or self._right_hand_cons4.search(word):
                return True
        if self._held_key.search(text):
            return True
        return bool(self._investigata.search(text))


# Words that stand in for a reason without giving one. Used by the
# "Placeholder / Don't Know" category, which matches a reason made up ONLY of
# these (separated by spaces/punctuation, optionally with "lol"). Each token
# starts and ends with a letter or digit, so there is exactly one way to split
# a reason into tokens - this keeps the regex linear-time on long junk input.
# A lone letter or digit is a token, which also covers "n/a", "t.b.d." and "x".
_PLACEHOLDER = (
    r"tbd|tba|to\s*be\s*determined|idk|don'?t\s*know|do\s*not\s*know|"
    r"dunno|no\s*idea|not\s*sure|unknown|unk|na|none|nothing|"
    r"no\s*reason|null|nil|pending|whatever|blah+|[a-z0-9]"
)


# =============================================================================
# IFFY CATEGORIES
# Multiple matches allowed per row — all labels joined with " | ".
# =============================================================================
IFFY_CATEGORIES = [

    # -------------------------------------------------------------------------
    # PROTEST / POLITICAL SURVEILLANCE
    # -------------------------------------------------------------------------
    # "No Kings" (June/Oct 2025 nationwide protests) is matched on its own:
    # EFF found agencies logging just "no kings" / "no king" with no other
    # protest word. Plural forms matter - "protests" and "Portland Riots"
    # appear verbatim in EFF's published examples.
    (
        "Protest / Political Surveillance",
        re.compile(
            r"\bprotest(s|ers?|ors?|ing|ed)?\b|"
            r"\bdemonstrat(ions?|ors?|ing|s)?\b|\bDxE\b|"
            r"political\s*sign|political\s*shoot|"
            r"animal\s*rights?\s*activ|activist\s*vehicle|"
            r"\bno\s*kings?\b|"
            r"\brall(y|ies|ying)\b|\bpicket(s|ing|ers?)?\b|\bsit-?ins?\b",
            re.IGNORECASE,
        ),
    ),
    (
        "Civil Unrest / Riot Response",
        re.compile(
            r"\briot(s|ing|ers?)?\b|\bunrest\b|civil\s*disturbance|"
            r"looting|mob\s*(action|violence)",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # POLITICAL / EXTREMIST GROUP TRACKING
    # -------------------------------------------------------------------------
    (
        "Political / Extremist Group Tracking",
        re.compile(
            r"proud\s*boys?|oath\s*keeper|three\s*percent(er)?|3%er|"
            r"boogaloo|antifa\b|sovereign\s*citizen|"
            r"white\s*nationalist|neo.?nazi|\bkkk\b|"
            r"militia\s*(group|member)|extremist\s*(group|activ|suspect)",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # RACIAL / ETHNIC TARGETING
    # -------------------------------------------------------------------------
    (
        "Racial/Ethnic - Officer Noted No PC or Not Wanted",
        re.compile(
            r"\bnot\s*pc\b|not\s*wanted.*suspect|"
            r"\bno\s*pc\b|no\s*probable\s*cause",
            re.IGNORECASE,
        ),
    ),
    # Ethnicity used as the primary search descriptor rather than a
    # named suspect or specific crime. Expand this list for your data.
    (
        "Racial/Ethnic - Ethnicity as Primary Descriptor",
        re.compile(
            # Romanian-linked patterns
            r"romanian\s*(crew|gang|group|suspect|burglar|crime|ring|skimmer|violin|jewelry|church|solicit)|"
            r"virginia\s*romanians|"
            # Asian-linked patterns
            r"asian\s*(burg|burglary|gang|crew|home|fraud|gambling|mart|pac|scam|crime)|"
            r"locating\s*chinese|chinese\s*(gang|crew|suspect|national)|"
            # Other nationality/ethnicity-as-descriptor patterns
            r"haitian\s*(gang|crew|suspect)|"
            r"jamaican\s*(gang|posse|suspect|crew)|"
            r"cuban\s*(gang|crew|suspect)|"
            r"armenian\s*(gang|crew|mob|suspect)|"
            r"korean\s*(gang|crew|suspect)|"
            r"vietnamese\s*(gang|crew|suspect)|"
            r"somali\s*(gang|crew|suspect|youth|national)|"
            r"hispanic\s*(gang|crew|burglary|crime\s*ring)|"
            r"latin[oax]\s*(gang|cartel|crew)|"
            r"african\s*(national|gang|crew)|"
            # Generic: race word + crime group type as primary descriptor
            r"(black|white|asian|hispanic|latino|african)\s*(gang|crew|crime\s*ring)",
            re.IGNORECASE,
        ),
    ),
    # Anti-Roma / Traveller profiling. EFF (Nov 2025) found 80+ agencies
    # running hundreds of searches with reasons like "g*psy", "G*PSY Scam.",
    # "g*psy concrete vehicle", "roma", "roma traveler", "roma crew
    # burglaries" - often with no crime named at all - plus ~400 more
    # targeting Irish Travellers. EFF censors the slur with an asterisk; the
    # raw logs spell it out, so both forms are matched. "Romanian" stays in
    # the ethnicity category above. Bare "traveler" is NOT matched (EFF also
    # excluded it); it needs an ethnic modifier or a crew/scam noun.
    # "Roma St/Ave/Rd..." and "Roma, TX" (a border town) are excluded; still
    # review hits, since "Roma" can be a person's name.
    (
        "Racial/Ethnic - Roma / Traveller Targeting",
        re.compile(
            r"\bg[y*i1]ps(y|ey|ies|ie)\b|\bgyp(p?o)s?\b|"
            r"\broma(ni|ny|nies)?\b"
            r"(?![.,]?\s*(st|street|ave|avenue|rd|road|blvd|dr|drive|ln|lane|way|ct|pl|tx|texas)\b)|"
            r"\b(irish|scottish|english|roma(ni)?)\s*travel+ers?\b|"
            r"\btravel+ers?\s*(crew|gang|scam|communit(y|ies)|famil(y|ies)|camp|clan)s?\b|"
            r"\bpavee\b",
            re.IGNORECASE,
        ),
    ),
    # Race/gender shorthand codes entered in reason field:
    # B/M = Black Male, W/F = White Female, H/M = Hispanic Male, etc.
    (
        "Sensitive PII - Race/Gender Codes in Reason",
        re.compile(
            r"\b[BWHAOINU]/[MF]\b",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # CIVIL / NON-CRIMINAL USE
    # -------------------------------------------------------------------------
    (
        "Civil Use - Child / Family Custody",
        re.compile(
            # Negative lookaheads exclude legitimate law enforcement phrases
            r"custody(?!\s+of\s+(fugitive|suspect|prisoner|escapee|offender|subject))"
            r"(?!\s+escape)(?!\s+in\s+custody)|"
            r"parental\s*custody|custody\s*(dispute|paper|order|case|battle|issue)|"
            r"child\s*custody|visitation\s*(dispute|order|issue)|"
            r"parental\s*(abduction|kidnapping)",
            re.IGNORECASE,
        ),
    ),
    (
        "Civil Use - Restraining Order / Civil Matter",
        re.compile(
            r"restraining\s*order|\bTPO\b|\bDVPO\b|\bOFP\b|\bHRO\b|\bNCPO\b|"
            r"\bcivil\s*matter\b|\bcivil\s*case\b|"
            r"order\s*of\s*protection(?!\s*(violation|arrest|warrant|viol))",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # REPRODUCTIVE HEALTHCARE SURVEILLANCE
    # -------------------------------------------------------------------------
    # In May 2025 a Texas sheriff's office searched ~83,000 Flock cameras
    # nationwide for a woman who self-managed an abortion - the logged reason
    # was "had an abortion, search for female" (reported by 404 Media; the
    # search reached cameras in Illinois and Washington). Post-Dobbs,
    # interstate ALPR searches tied to reproductive healthcare are a
    # documented abuse vector. Zero hits here is the good outcome — check
    # every time. Some matches may be legitimate (e.g. a crime at a clinic);
    # review before citing.
    (
        "Reproductive Healthcare - Abortion-Related Search",
        re.compile(
            r"\babortions?\b|planned\s*parenthood|"
            r"reproductive\s*(health|clinic|care|rights)|"
            r"\bmiscarriage\b|\bmifepristone\b|\bmisoprostol\b|"
            r"abortion\s*(clinic|pill|provider)|fetal\s*remains",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # RELIGIOUS / PRESS / GENDER-IDENTITY TARGETING, PRIVATE BAIL RECOVERY
    # -------------------------------------------------------------------------
    # These four were validated against a 1.8M-row Minnesota dataset. Three had
    # zero hits - which is the point: zero is the good outcome, check every
    # time. The religion pattern deliberately EXCLUDES the bare words "church"
    # and "temple": in test data every church hit was the church as a
    # burglary/theft VICTIM (plus an officer surnamed Church), and "temple"
    # collides with place names like Temple, TX. If your data may phrase
    # faith-surveillance via "church", review those rows manually.
    (
        "Religious Targeting - Faith-Based Search Descriptor",
        re.compile(
            r"\bmosque\b|\bmuslim\b|\bislamic\b|\bsynagogue\b|\bjewish\b|"
            r"\bsikh\b|\bhindu\b|\bimam\b|\brabbi\b|"
            r"(jewish|buddhist|hindu|sikh)\s*temple",
            re.IGNORECASE,
        ),
    ),
    # Bare "press" is excluded — "press charges" is everywhere in police logs.
    (
        "Press Freedom - Journalist / Media Targeting",
        re.compile(
            r"\bjournalist\b|\breporter\b|news\s*media|\bnewsroom\b|"
            r"press\s*(pass|credential|conference)|media\s*(crew|vehicle)",
            re.IGNORECASE,
        ),
    ),
    # Same interstate abuse vector as the abortion case: several states
    # criminalize gender-affirming care for minors; refuge-state camera
    # networks are searchable by agencies from those states. Bare "trans",
    # "drag", and "pride" are excluded ("transport", "transient",
    # "drag racing", etc.).
    (
        "Gender Identity - Trans / LGBTQ+ / Gender-Affirming Care",
        re.compile(
            r"\btransgender\b|\btrans\s*(woman|man|male|female|kid|child|youth|person|people)\b|"
            r"gender[- ]affirming|gender\s*(clinic|transition)|"
            r"\blgbtq?\b|drag\s*(show|queen)|pride\s*(parade|event|fest)",
            re.IGNORECASE,
        ),
    ),
    # Bounty hunters and bail bondsmen are private commercial actors, not law
    # enforcement. NOTE: "bail jumping" is itself a crime and is deliberately
    # NOT matched — police searching for a bail jumper with a warrant is
    # legitimate.
    (
        "Private Use - Bail Bond / Bounty Recovery",
        re.compile(
            r"\bbounty\b|bail\s*bond(sman)?|bail\s*recovery|"
            r"fugitive\s*recovery\s*agent",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # PERSONAL USE
    # -------------------------------------------------------------------------
    (
        "Personal Use of System",
        re.compile(
            r"\bmy\s*(vehicle|car|truck|plate|suv|van)\b|"
            r"test\s*my\s*(car|vehicle|plate|truck)|"
            r"personal\s*vehicle.*train|train.*personal\s*vehicle|"
            r"\bmy\s*own\s*(car|vehicle)|officer.{0,15}personal",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # NO-PURPOSE / OPEN-ENDED SEARCHES
    # -------------------------------------------------------------------------
    (
        "No-Purpose / Open-Ended Search",
        re.compile(
            r"daytime\s*search\s*for\s*best\s*result",
            re.IGNORECASE,
        ),
    ),
    # EFF (Dec 2026): at least 33 agencies answered the mandatory "why?" with
    # "because" - "Because", "BECAUSE", "just because", "JUST BECAUSE",
    # "because i want to", "BECAUSE I SAID SO", "because+", and one San
    # Joaquin County deputy's "becasue" (34 searches). Matched only when it is
    # the ENTIRE reason (punctuation aside) so "stopped because of ..." is not
    # caught; "because I said so" / "because I felt like it" match anywhere.
    (
        "No-Purpose - Because / Just Because",
        re.compile(
            r"^[\W_]*(just\s*)?"
            r"(because|becasue|becuase|beacuse|becaus|bcause|becuz|bcuz|cuz|coz)"
            r"(\s+(i\s+(said\s+so|want(ed)?(\s+to)?|can|could|felt\s+like\s+it|"
            r"need(ed)?\s+to)|why\s+not|reasons?))?[\W_]*$|"
            r"\bbecause\s+i\s+(said\s+so|felt\s+like\s+it)",
            re.IGNORECASE,
        ),
    ),
    # EFF (Sept 2026, "Don't Know, Don't Care"): "idk", "idk lol", "blah",
    # "TBD" (6,300+ searches by 30+ agencies; one Alabama department alone
    # logged 1,954), and "robbery i don't remember the case number leave me
    # alone". A placeholder only counts when it is the whole reason, so
    # "burglary - case # TBD" is not caught. Also catches reasons that are a
    # single character or nothing but punctuation ("?", ".", "-"); a reason
    # of only asterisks is treated as redaction and skipped.
    (
        "No-Purpose - Placeholder / Don't Know (TBD, idk, blah)",
        re.compile(
            r"^[\W_]*(" + _PLACEHOLDER + r")([\W_]+(" + _PLACEHOLDER + r"|lol|lmao))*[\W_]*$|"
            r"^((?!\*)[\W_])+$|"
            r"\bidk\b|don'?t\s*remember\s*the\s*case|leave\s*me\s*alone",
            re.IGNORECASE,
        ),
    ),
    (
        "No-Purpose - Keyboard Mashing / Gibberish",
        _KeyboardMashDetector(),
    ),

    # -------------------------------------------------------------------------
    # UNPROFESSIONAL / MOCKING ENTRIES
    # -------------------------------------------------------------------------
    # EFF (Sept 2026, "Surveillance as a Joke"): "LOL"/"lol" (Barberton OH;
    # Harris County TX typed it as the CASE NUMBER), "LMAO", "Hehe", "Haha".
    (
        "Unprofessional - Joke / Mocking (LOL, LMAO, Haha)",
        re.compile(
            r"\bl(o+l)+z?\b|\blmf?ao+\b|\brofl\b|\bha(ha)+h?\b|\bhe(he)+\b|"
            r"\blulz\b|for\s*the\s*lols?\b|"
            # Laughing / shrugging emoji. Written as an alternation rather
            # than a [...] class so the web version (tools/export_rules.py ->
            # JavaScript) matches them the same way.
            "\U0001F602|\U0001F923|\U0001F606|\U0001F605|\U0001F61C|"
            "\U0001F92A|\U0001F643|\U0001F937",
            re.IGNORECASE,
        ),
    ),
    # EFF (Sept 2026, "Insults and Inappropriate Searches"): "d*ckhead",
    # "sh*thead", "Sexy.", "weird", "WEIRD KID", "driving around being weird",
    # "idiot.", "f*ck this new search engine." EFF printed the asterisks;
    # both the censored and spelled-out forms are matched. A reason that
    # quotes a suspect's threat can land here too - review before citing.
    (
        "Unprofessional - Insult / Profanity / Sexualized",
        re.compile(
            r"\bd[i*!1]ck\s*-?heads?\b|\bsh[i*!1]t\s*-?heads?\b|"
            r"\b(bull)?sh[i*!1]t(ty)?\b|\bf[u*]ck|\bf\*+k|"
            r"\bidiots?\b|\bmorons?\b|\bdumb\s*-?ass|\bjack\s*-?ass|\bass\s*-?holes?\b|"
            r"\bdouche|\bbitch|\bretard(s|ed)?\b|\bsexy\b|\bweird",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # MISSION CREEP — NON-CRIMINAL MUNICIPAL USE
    # -------------------------------------------------------------------------
    (
        "Mission Creep - Non-Criminal Use",
        re.compile(
            r"city\s*planning|traffic\s*analysis|urban\s*planning|"
            r"traffic\s*study|pedestrian\s*(count|study|analysis)|"
            r"parking\s*study|event\s*planning(?!\s*(vehicle|suspect))",
            re.IGNORECASE,
        ),
    ),
    # The three below come from EFF's May 2026 network-audit review. A school
    # police department (Buford City Schools, GA) ran 375+ searches - more
    # than half its total - logged as "residency verification" or just "RV".
    # A bare "RV" reason is matched ONLY when it is the entire field, since
    # "stolen RV" is a real vehicle crime; still review those rows.
    (
        "Mission Creep - School Residency Verification",
        re.compile(
            r"^[\W_]*rv[\W_]*$|^[\W_]*residency[\W_]*$|"
            r"\bresidency\s*(verif\w*|inv\w*|check|confirm\w*|fraud|issue|audit)|"
            r"\bschool\s*(residency|enrollment|district\s*residency)|"
            r"\benrollment\s*(verif\w*|check|fraud|inv\w*)|"
            r"\bproof\s*of\s*residen",
            re.IGNORECASE,
        ),
    ),
    # EFF found "employment", "EMPLOYMENT", "employment background inv",
    # "pre employment background", "Employee Background" and "Employment
    # Background" - hiring checks run through a criminal-investigation
    # network. "background check" is also matched; EFF notes it can mean a
    # weapons-permit check, which is likewise not a criminal investigation.
    (
        "Mission Creep - Employment / Background Check",
        re.compile(
            r"^[\W_]*employment[\W_]*$|\bpre[-\s]*employment\b|"
            r"\bemploy(ment|ee)\s*(background|screening|check|verif)|"
            r"\bbackground\s*(investigation|inv|check|chk)s?\b|"
            r"\bhiring\s*(check|background)",
            re.IGNORECASE,
        ),
    ),
    # EFF found 26 agencies using the national network for noise complaints
    # (house parties, loud exhausts, subwoofers), some logged as just "music".
    (
        "Mission Creep - Noise Complaint",
        re.compile(
            r"\bnoise\s*(complaint|violation|ordinance|disturbance|nuisance)s?\b|"
            r"\bexcessive\s*noise|\bexhaust\s*noise|"
            r"\bloud\s*(music|exhaust|stereo|bass|subwoofer|radio)\b|"
            r"\bsubwoofers?\b|^[\W_]*(loud\s*)?music[\W_]*$",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # SENSITIVE PII IN REASON FIELD
    # -------------------------------------------------------------------------
    (
        "Sensitive PII - DOB in Reason",
        re.compile(
            r"\bdob\b|\bdate\s*of\s*birth\b",
            re.IGNORECASE,
        ),
    ),
    (
        "Sensitive PII - ID / License Number in Reason",
        re.compile(
            r"\bssn\b|\bsocial\s*security\b|"
            r"\bdl\s*[#:]?\s*\d{5,}|"
            r"driver.{0,10}license.{0,15}\d{5,}",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # CI / UNDERCOVER OPERATIONS
    # -------------------------------------------------------------------------
    (
        "CI / Controlled Buy Operation",
        re.compile(
            r"buy.?walk|controlled\s*buy|drug\s*buy\b|"
            r"meth.*controlled\s*buy|controlled\s*buy.*meth|"
            r"\bci\s*(vehicle|op|run|plate)\b|"
            r"confidential\s*informant.*vehicle|"
            r"undercover\s*(buy|vehicle|op)",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # HIGHWAY INTERDICTION / TRAVEL PROFILING
    # -------------------------------------------------------------------------
    (
        "Highway Interdiction / Travel Profiling",
        re.compile(
            r"travel\s*pattern|interdiction\s*check|"
            r"suspicious\s*traveler|highway\s*interdiction|"
            r"drug\s*interdiction(?!\s*(unit|task\s*force))",
            re.IGNORECASE,
        ),
    ),

    # -------------------------------------------------------------------------
    # JUVENILE SUPPRESSION
    # -------------------------------------------------------------------------
    (
        "Juvenile Suppression Detail",
        re.compile(r"juvenile\s*suppression", re.IGNORECASE),
    ),
]


# =============================================================================
# INPUT READERS
# Support both .csv and .xlsx. The xlsx reader is pure stdlib (an .xlsx is a
# zip of XML) so the script keeps zero third-party dependencies.
# =============================================================================

# Extensions we know how to read. Everything else is ignored during discovery.
SUPPORTED_EXTENSIONS = (".csv", ".xlsx")

# OOXML spreadsheet namespaces.
_NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_NS_PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _col_to_index(cell_ref):
    """Convert a cell reference like 'AB12' to a zero-based column index."""
    letters = ""
    for ch in cell_ref:
        if ch.isalpha():
            letters += ch
        else:
            break
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def xlsx_sheet_names(filepath):
    """Return the list of worksheet names (tab names) in an .xlsx workbook,
    in workbook order. Used to warn when a file has more than one tab (only
    the first is scanned). Returns [] if it can't be read."""
    try:
        with zipfile.ZipFile(filepath) as zf:
            workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    except Exception:
        return []
    sheets_el = workbook.find(_NS_MAIN + "sheets")
    if sheets_el is None:
        return []
    return [s.get("name", "") for s in sheets_el.findall(_NS_MAIN + "sheet")]


def _xlsx_shared_strings(zf):
    """Return the shared-strings table as a list, or [] if absent."""
    try:
        data = zf.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    strings = []
    for _, el in ET.iterparse(io.BytesIO(data)):
        if el.tag == _NS_MAIN + "si":
            # An <si> may hold plain text or several rich-text <r><t> runs;
            # concatenate every <t> so formatted cells read as one string.
            strings.append("".join(t.text or "" for t in el.iter(_NS_MAIN + "t")))
            el.clear()
    return strings


def _xlsx_first_sheet_path(zf):
    """Resolve the archive path of the workbook's first worksheet."""
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    first = workbook.find(_NS_MAIN + "sheets").find(_NS_MAIN + "sheet")
    rid = first.get(_NS_REL + "id") if first is not None else None

    if rid is not None:
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels:
            if rel.get("Id") == rid:
                target = rel.get("Target")
                if target.startswith("/"):
                    return target.lstrip("/")
                return "xl/" + target
    # Fall back to the conventional path if the relationship is missing.
    return "xl/worksheets/sheet1.xml"


def iter_xlsx_rows(filepath):
    """
    Yield rows from the first worksheet of an .xlsx file as lists of strings,
    mirroring csv.reader's output. Cell values are resolved through the
    shared-strings table; trailing empty cells are omitted (as in a CSV), and
    gaps between sparse cells are filled with empty strings.
    """
    with zipfile.ZipFile(filepath) as zf:
        shared = _xlsx_shared_strings(zf)
        sheet_data = zf.read(_xlsx_first_sheet_path(zf))

    for _, row_el in ET.iterparse(io.BytesIO(sheet_data)):
        if row_el.tag != _NS_MAIN + "row":
            continue
        cells = {}
        max_idx = -1
        prev_idx = -1
        for c in row_el.findall(_NS_MAIN + "c"):
            ref = c.get("r") or ""
            idx = _col_to_index(ref) if ref else prev_idx + 1
            prev_idx = idx
            ctype = c.get("t")
            if ctype == "inlineStr":
                is_el = c.find(_NS_MAIN + "is")
                value = (
                    "".join(t.text or "" for t in is_el.iter(_NS_MAIN + "t"))
                    if is_el is not None
                    else ""
                )
            else:
                v_el = c.find(_NS_MAIN + "v")
                raw = v_el.text if v_el is not None else None
                if ctype == "s":
                    value = shared[int(raw)] if raw is not None else ""
                else:
                    # Numbers, booleans, formula strings: use the literal value.
                    value = raw if raw is not None else ""
            cells[idx] = value
            if idx > max_idx:
                max_idx = idx
        row = [cells.get(i, "") for i in range(max_idx + 1)]
        row_el.clear()
        yield row


def iter_rows(filepath):
    """
    Yield rows (lists of strings) from a .csv or .xlsx file. Dispatches on the
    file extension so callers can treat both formats identically.
    """
    if filepath.lower().endswith(".xlsx"):
        yield from iter_xlsx_rows(filepath)
    else:
        with open(filepath, "r", encoding="utf-8-sig", errors="replace") as f:
            yield from csv.reader(f)


# =============================================================================
# XLSX WRITER
# Pure stdlib (an .xlsx is a zip of XML) so the script keeps zero third-party
# dependencies for writing, exactly as it does for reading. Produces a workbook
# with a native Table (ListObject) — whose header row carries Excel's filter
# dropdowns, so you can filter by Flag_Category, agency, etc. — and a second
# "Run Summary" tab. Deliberately kept to standard, widely-supported OOXML
# (no slicers) so the file opens cleanly in Excel, LibreOffice, and Sheets.
# =============================================================================

# Strip characters that are illegal in XML 1.0 (control chars other than
# tab/newline/carriage-return) so messy audit data can't corrupt the output.
_ILLEGAL_XML = dict.fromkeys(
    list(range(0x00, 0x09)) + [0x0B, 0x0C] + list(range(0x0E, 0x20))
)


def _xesc(value):
    """Escape a value for XML text/attribute content."""
    return (
        str(value)
        .translate(_ILLEGAL_XML)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _col_letter(idx):
    """0-based column index -> Excel column letters (0 -> 'A')."""
    s = ""
    idx += 1
    while idx:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def _text_cell(col, row, value):
    ref = f"{_col_letter(col)}{row}"
    if value is None or value == "":
        return f'<c r="{ref}"/>'
    return (
        f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">'
        f"{_xesc(value)}</t></is></c>"
    )


def _unique_headers(headers):
    """
    Excel Tables require every column header to be non-empty and unique, or the
    whole table is rejected (and the sheet can render blank). Because the output
    columns are the union of headers seen across files — which vary in the wild —
    defensively rename blanks and duplicates ("Column", "Reason", "Reason_2" ...).
    Only the table/display header is adjusted; the data itself is untouched.
    """
    seen = {}
    result = []
    for h in headers:
        name = (h or "").strip() or "Column"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        result.append(name)
    return result


# Style indices defined in _STYLES below.
_ST_DEFAULT = 0
_ST_BOLD = 1
_ST_TITLE = 2
_ST_HEADER = 3

_CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
    "</Types>"
)

_ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    "</Relationships>"
)

_WORKBOOK = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<sheets>'
    '<sheet name="Flagged Searches" sheetId="1" r:id="rId1"/>'
    '<sheet name="Run Summary" sheetId="2" r:id="rId2"/>'
    '</sheets>'
    "</workbook>"
)

_WORKBOOK_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
    "</Relationships>"
)

_STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="3">'
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
    '<font><b/><sz val="14"/><color theme="1"/><name val="Calibri"/></font>'
    "</fonts>"
    '<fills count="3">'
    '<fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>'
    "</fills>"
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="4">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    "</cellXfs>"
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '<dxfs count="0"/>'
    '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
    "</styleSheet>"
)

_THEME = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">'
    "<a:themeElements><a:clrScheme name=\"Office\">"
    "<a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1>"
    "<a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>"
    "<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>"
    "<a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1><a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2>"
    "<a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3><a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4>"
    "<a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5><a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>"
    "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink>"
    "</a:clrScheme>"
    "<a:fontScheme name=\"Office\"><a:majorFont><a:latin typeface=\"Calibri Light\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>"
    "<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme>"
    "<a:fmtScheme name=\"Office\">"
    "<a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>"
    "<a:lnStyleLst><a:ln><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>"
    "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
    "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst>"
    "</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>"
)


def _build_sheet1(headers, rows):
    """Data sheet: native Table starting at A1 with a frozen header row."""
    ncols = len(headers)
    last_col = _col_letter(ncols - 1)
    last_row = 1 + len(rows)  # header + data rows
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>']
    out.append(
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    )
    out.append(f'<dimension ref="A1:{last_col}{last_row}"/>')
    out.append(
        '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '<selection pane="bottomLeft"/>'
        "</sheetView></sheetViews>"
    )
    out.append('<sheetFormatPr defaultRowHeight="15"/>')
    out.append("<sheetData>")
    out.append(
        '<row r="1">'
        + "".join(_text_cell(i, 1, headers[i]) for i in range(ncols))
        + "</row>"
    )
    for ri, row in enumerate(rows):
        rr = 2 + ri
        out.append(
            f'<row r="{rr}">'
            + "".join(
                _text_cell(i, rr, row[i] if i < len(row) else "")
                for i in range(ncols)
            )
            + "</row>"
        )
    out.append("</sheetData>")
    out.append('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')
    out.append("</worksheet>")
    return "".join(out)


_SHEET1_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>'
    "</Relationships>"
)


def _build_table_xml(headers, nrows):
    ncols = len(headers)
    ref = f"A1:{_col_letter(ncols - 1)}{1 + nrows}"
    cols = "".join(
        f'<tableColumn id="{i + 1}" name="{_xesc(headers[i])}"/>' for i in range(ncols)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'id="1" name="FlaggedSearches" displayName="FlaggedSearches" ref="{ref}" '
        'totalsRowShown="0">'
        f'<autoFilter ref="{ref}"/>'
        f'<tableColumns count="{ncols}">{cols}</tableColumns>'
        '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" '
        'showRowStripes="1" showColumnStripes="0"/>'
        "</table>"
    )


def _build_grid_sheet(grid, colwidths):
    """grid: list of rows; each row is a list of (value, is_number, style)."""
    ncols = max((len(r) for r in grid), default=1)
    nrows = max(len(grid), 1)
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>']
    out.append(
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    )
    out.append(f'<dimension ref="A1:{_col_letter(ncols - 1)}{nrows}"/>')
    out.append('<sheetViews><sheetView workbookViewId="0"/></sheetViews>')
    out.append('<sheetFormatPr defaultRowHeight="15"/>')
    if colwidths:
        cols = "".join(
            f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>'
            for i, w in enumerate(colwidths)
        )
        out.append(f"<cols>{cols}</cols>")
    out.append("<sheetData>")
    for ri, row in enumerate(grid, start=1):
        cells = []
        for ci, (value, is_num, style) in enumerate(row):
            ref = f"{_col_letter(ci)}{ri}"
            sattr = f' s="{style}"' if style else ""
            if value is None or value == "":
                cells.append(f'<c r="{ref}"{sattr}/>')
            elif is_num:
                cells.append(f'<c r="{ref}"{sattr}><v>{_xesc(value)}</v></c>')
            else:
                cells.append(
                    f'<c r="{ref}"{sattr} t="inlineStr"><is><t xml:space="preserve">'
                    f"{_xesc(value)}</t></is></c>"
                )
        out.append(f'<row r="{ri}">' + "".join(cells) + "</row>")
    out.append("</sheetData>")
    out.append("</worksheet>")
    return "".join(out)


def write_xlsx(path, headers, rows, summary_grid, summary_colwidths):
    """
    Write the flagged rows as a native Excel Table on the "Flagged Searches"
    tab (header row frozen, with filter dropdowns) and the stats grid on the
    "Run Summary" tab. Standard OOXML only — no slicers — so it opens cleanly
    everywhere.

    headers          : list of column names for the data table
    rows             : list of row lists aligned to headers
    summary_grid     : grid for the Run Summary sheet (see _build_grid_sheet)
    """
    table_headers = _unique_headers(headers)

    parts = {
        "[Content_Types].xml": _CONTENT_TYPES,
        "_rels/.rels": _ROOT_RELS,
        "xl/workbook.xml": _WORKBOOK,
        "xl/_rels/workbook.xml.rels": _WORKBOOK_RELS,
        "xl/styles.xml": _STYLES,
        "xl/theme/theme1.xml": _THEME,
        "xl/worksheets/sheet1.xml": _build_sheet1(table_headers, rows),
        "xl/worksheets/_rels/sheet1.xml.rels": _SHEET1_RELS,
        "xl/worksheets/sheet2.xml": _build_grid_sheet(summary_grid, summary_colwidths),
        "xl/tables/table1.xml": _build_table_xml(table_headers, len(rows)),
    }

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)


# =============================================================================
# CORE LOGIC
# =============================================================================

def find_input_files(directories, exclude_names=None):
    """
    Yield .csv and .xlsx file paths from all given directories, sorted by name.
    Skips files whose basenames are in exclude_names (e.g. the output file).
    Deduplicates by basename so the same filename in multiple directories
    is only processed once (first directory wins).
    """
    exclude_names = set(exclude_names or [])
    seen_basenames = set()
    for d in directories:
        if not os.path.isdir(d):
            continue
        for fname in sorted(os.listdir(d)):
            if not fname.lower().endswith(SUPPORTED_EXTENSIONS):
                continue
            if fname in exclude_names:
                continue
            if fname in seen_basenames:
                continue
            seen_basenames.add(fname)
            yield os.path.join(d, fname)


def col_index(headers, name):
    """Return index of first header matching name (case-insensitive), or None."""
    name_lower = name.lower()
    for i, h in enumerate(headers):
        if h.strip().lower() == name_lower:
            return i
    return None


# Categories that are also checked against the Case # column. EFF found
# Harris County, TX typing "LOL" as the case number rather than the reason,
# and FinePrint found a Florida agency typing "UAC" there. Placeholders
# ("TBD", "N/A") are NOT checked there - a pending case number is normal.
CASE_FIELD_CATEGORIES = {
    "Immigration - UAC Child Checks (UAC SVI)",
    "No-Purpose - Because / Just Because",
    "No-Purpose - Keyboard Mashing / Gibberish",
    "Unprofessional - Joke / Mocking (LOL, LMAO, Haha)",
    "Unprofessional - Insult / Profanity / Sexualized",
}


def categorize(reason, moderation=None, case_number=None):
    """
    Return list of category labels for a reason string.

    Immigration categories are mutually exclusive (first match wins).
    Iffy categories allow multiple matches.
    The categories in CASE_FIELD_CATEGORIES also fire when the Case # field
    (if given) matches; for immigration, the first match in priority order
    across both fields wins.
    A non-empty Moderation field always adds 'Vendor Moderation Note'.
    """
    cats = []

    for label, pattern in IMMIGRATION_CATEGORIES:
        if pattern.search(reason) or (
            case_number
            and label in CASE_FIELD_CATEGORIES
            and pattern.search(case_number)
        ):
            cats.append(label)
            break

    for label, pattern in IFFY_CATEGORIES:
        if pattern.search(reason) or (
            case_number
            and label in CASE_FIELD_CATEGORIES
            and pattern.search(case_number)
        ):
            cats.append(label)

    if moderation and moderation.strip():
        cats.append("Vendor Moderation Note")

    return cats


def _fmt_mtime(path):
    try:
        ts = os.path.getmtime(path)
        return datetime.datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M")
    except OSError:
        return ""


def _human_secs(seconds):
    if seconds < 90:
        return f"{seconds:.1f} s"
    m, s = divmod(int(seconds), 60)
    if m < 90:
        return f"{m}m {s}s"
    h, m = divmod(m, 60)
    return f"{h}h {m}m"


def build_summary_grid(stats):
    """Assemble the Run Summary sheet grid and the terminal readout lines."""

    def txt(v, style=0):
        return (v, False, style)

    def num(v, style=0):
        return (v, True, style)

    grid = []
    grid.append([txt("Flock Audit Log Scan — Run Summary", _ST_TITLE)])
    grid.append([txt("")])

    # ---- headline key/value block ----
    reviewed = stats["rows_reviewed"]
    flagged = stats["flagged_rows"]
    rate = (flagged / reviewed * 100) if reviewed else 0.0
    runtime = stats["runtime_s"]
    rps = (reviewed / runtime) if runtime > 0 else 0.0

    kv = [
        ("Run date", stats["run_date"]),
        ("Started", stats["started"]),
        ("Finished", stats["finished"]),
        ("Runtime", _human_secs(runtime)),
        ("Throughput", f"{rps:,.0f} rows/sec"),
        ("Files scanned", num(stats["files_ok"])),
        ("Files skipped", num(stats["files_skipped"])),
        ("Worksheets seen", num(stats["sheets_seen"])),
        ("Total rows reviewed", num(reviewed)),
        ("Total flagged rows", num(flagged)),
        ("Match rate", f"{rate:.2f}%  ({flagged:,} / {reviewed:,})"),
        ("Warnings", num(len(stats["warnings"]))),
        ("Errors", num(len(stats["errors"]))),
    ]
    for label, value in kv:
        if isinstance(value, tuple):
            grid.append([txt(label, _ST_BOLD), value])
        else:
            grid.append([txt(label, _ST_BOLD), txt(value)])

    # ---- coverage ----
    grid.append([txt("")])
    grid.append([txt("Coverage", _ST_BOLD)])
    if stats["per_file"]:
        grid.append([txt("Rows per file (min / avg / max)"),
                     txt(f'{stats["rows_min"]:,} / {stats["rows_avg"]:,.0f} / {stats["rows_max"]:,}')])
        grid.append([txt("Largest file"),
                     txt(f'{stats["biggest_file"]} ({stats["rows_max"]:,} rows)')])

    # ---- warnings ----
    grid.append([txt("")])
    grid.append([txt(f'Warnings ({len(stats["warnings"])})', _ST_BOLD)])
    if stats["warnings"]:
        for w in stats["warnings"]:
            grid.append([txt("  • " + w)])
    else:
        grid.append([txt("  none")])

    # ---- errors ----
    grid.append([txt("")])
    grid.append([txt(f'Errors ({len(stats["errors"])})', _ST_BOLD)])
    if stats["errors"]:
        for fname, msg in stats["errors"]:
            grid.append([txt("  • " + fname), txt(msg)])
    else:
        grid.append([txt("  none")])

    # ---- per-file breakdown table ----
    grid.append([txt("")])
    grid.append([txt("Per-file breakdown", _ST_BOLD)])
    grid.append([
        txt("File", _ST_HEADER), txt("Tabs", _ST_HEADER),
        txt("Rows reviewed", _ST_HEADER), txt("Flagged", _ST_HEADER),
        txt("Status", _ST_HEADER), txt("Last modified", _ST_HEADER),
    ])
    for pf in stats["per_file"]:
        grid.append([
            txt(pf["fname"]),
            num(pf["sheet_count"]) if pf["sheet_count"] else txt(""),
            num(pf["rows"]),
            num(pf["flagged"]),
            txt(pf["status"]),
            txt(pf["mtime"]),
        ])

    # ---- category breakdown table ----
    grid.append([txt("")])
    grid.append([txt("Category breakdown (rows can appear in multiple categories)", _ST_BOLD)])
    grid.append([txt("Category", _ST_HEADER), txt("Flagged rows", _ST_HEADER)])
    for cat, count in sorted(stats["category_counts"].items(), key=lambda x: -x[1]):
        grid.append([txt(cat), num(count)])

    colwidths = [46, 8, 15, 10, 26, 16]
    return grid, colwidths


def print_readout(stats):
    """Condensed terminal version of the Run Summary."""
    reviewed = stats["rows_reviewed"]
    flagged = stats["flagged_rows"]
    rate = (flagged / reviewed * 100) if reviewed else 0.0
    runtime = stats["runtime_s"]
    rps = (reviewed / runtime) if runtime > 0 else 0.0

    print(f"\n{'=' * 60}")
    print("RUN SUMMARY")
    print(f"{'=' * 60}")
    print(f"Files scanned:     {stats['files_ok']:,}   |  Skipped: {stats['files_skipped']:,}")
    print(f"Worksheets seen:   {stats['sheets_seen']:,}")
    print(f"Rows reviewed:     {reviewed:,}")
    print(f"Flagged rows:      {flagged:,}")
    print(f"Match rate:        {rate:.2f}%")
    print(f"Runtime:           {_human_secs(runtime)}  ({rps:,.0f} rows/sec)")
    print(f"Warnings:          {len(stats['warnings'])}")
    print(f"Errors:            {len(stats['errors'])}")

    if stats["warnings"]:
        print("\nWarnings:")
        for w in stats["warnings"]:
            print(f"  ! {w}")
    if stats["errors"]:
        print("\nErrors:")
        for fname, msg in stats["errors"]:
            print(f"  x {fname}: {msg}")

    if stats["category_counts"]:
        print("\nCategory breakdown (rows can appear in multiple categories):")
        for cat, count in sorted(stats["category_counts"].items(), key=lambda x: -x[1]):
            print(f"  {count:7,d}  {cat}")


def main():
    parser = argparse.ArgumentParser(
        description=(
            "Flag immigration-related and concerning searches in "
            "Flock Safety audit logs (.csv or .xlsx)."
        )
    )
    parser.add_argument(
        "--input",
        nargs="+",
        default=[".", "completed"],
        metavar="DIR",
        help="Directories to scan (default: . and completed/)",
    )
    parser.add_argument(
        "--output",
        default="FLAGGED_SEARCHES.xlsx",
        help=(
            "Output filename. Extension picks the format: .xlsx (default) "
            "writes a formatted workbook with a filterable table and a Run "
            "Summary tab; .csv writes a plain CSV."
        ),
    )
    parser.add_argument(
        "--all-rows",
        action="store_true",
        help="Write all rows, not just flagged ones (Flag_Category blank if no match)",
    )
    args = parser.parse_args()

    start_perf = time.perf_counter()
    start_dt = datetime.datetime.now()

    input_dirs = [d for d in args.input if os.path.isdir(d)]
    if not input_dirs:
        print(f"ERROR: No valid input directories: {args.input}", file=sys.stderr)
        sys.exit(1)

    output_basename = os.path.basename(args.output)
    is_xlsx_output = args.output.lower().endswith(".xlsx")
    input_files = list(
        find_input_files(
            input_dirs,
            exclude_names=[output_basename, "FLAGGED_SEARCHES.csv", "FLAGGED_SEARCHES.xlsx"],
        )
    )
    if not input_files:
        print(f"No .csv or .xlsx files found in: {input_dirs}", file=sys.stderr)
        sys.exit(1)

    print(f"Scanning {len(input_files)} file(s) ...")

    output_rows = []          # list of dicts (union of columns)
    output_headers = None     # ["Source_File", "Flag_Category"] + union headers
    category_counts = Counter()
    files_ok = 0
    files_skipped = 0
    sheets_seen = 0
    total_rows_reviewed = 0
    warnings = []
    errors = []
    per_file = []
    header_signatures = Counter()  # to detect odd column layouts

    for filepath in input_files:
        fname = os.path.basename(filepath)
        mtime = _fmt_mtime(filepath)
        sheet_count = 1

        try:
            reader = iter_rows(filepath)
            raw_headers = next(reader, None)
            if raw_headers is None:
                sheets_seen += 1
                files_skipped += 1
                per_file.append({
                    "fname": fname, "sheet_count": sheet_count, "rows": 0,
                    "flagged": 0, "status": "skipped (empty)", "mtime": mtime,
                })
                continue

            headers = [h.strip() for h in raw_headers]

            # Skip our own previous output files, even if renamed: they carry a
            # Flag_Category column. Prevents re-ingesting one run's results into
            # the next. (Silent — these were never intended as inputs.)
            if col_index(headers, "Flag_Category") is not None:
                continue

            # Count worksheets and warn on multi-tab workbooks — only for files
            # we're actually going to scan.
            if filepath.lower().endswith(".xlsx"):
                names = xlsx_sheet_names(filepath)
                sheet_count = len(names) if names else 1
                if sheet_count > 1:
                    warnings.append(
                        f"{fname} has {sheet_count} worksheets "
                        f"({', '.join(names)}); only the first (\"{names[0]}\") was scanned."
                    )
            sheets_seen += sheet_count

            reason_col = col_index(headers, "reason")
            mod_col = col_index(headers, "moderation")
            case_col = next(
                (
                    i
                    for name in ("case #", "case#", "case number", "case no", "case no.", "case")
                    for i in [col_index(headers, name)]
                    if i is not None
                ),
                None,
            )

            if reason_col is None:
                print(f"  SKIP (no Reason column): {fname}")
                files_skipped += 1
                warnings.append(f"{fname} has no 'Reason' column and was skipped.")
                per_file.append({
                    "fname": fname, "sheet_count": sheet_count, "rows": 0,
                    "flagged": 0, "status": "skipped (no Reason col)", "mtime": mtime,
                })
                continue

            header_signatures[tuple(headers)] += 1

            if output_headers is None:
                output_headers = ["Source_File", "Flag_Category"] + headers
            else:
                # Extend the union with any columns this file introduces.
                for h in headers:
                    if h not in output_headers:
                        output_headers.append(h)

            files_ok += 1
            flagged_in_file = 0
            rows_in_file = 0

            for row in reader:
                rows_in_file += 1
                if len(row) <= reason_col:
                    continue
                reason = row[reason_col].strip()
                moderation = (
                    row[mod_col].strip()
                    if mod_col is not None and len(row) > mod_col
                    else None
                )
                case_number = (
                    row[case_col].strip()
                    if case_col is not None and len(row) > case_col
                    else ""
                )
                has_reason = bool(reason) and reason != "***"
                has_mod = bool(moderation and moderation.strip())
                has_case = bool(case_number) and case_number != "***"

                # A redacted/blank reason has nothing to match; such a row can
                # still be flagged by its vendor moderation note or a junk
                # entry in the Case # field, and is kept under --all-rows.
                if not (has_reason or has_mod or has_case or args.all_rows):
                    continue

                cats = categorize(
                    reason if has_reason else "",
                    moderation,
                    case_number if has_case else None,
                )

                if cats or args.all_rows:
                    padded = list(row) + [""] * max(0, len(headers) - len(row))
                    out = {
                        "Source_File": fname,
                        "Flag_Category": " | ".join(cats),
                    }
                    for i, h in enumerate(headers):
                        out[h] = padded[i]
                    output_rows.append(out)
                    for cat in cats:
                        category_counts[cat] += 1
                    flagged_in_file += 1

            total_rows_reviewed += rows_in_file
            per_file.append({
                "fname": fname, "sheet_count": sheet_count, "rows": rows_in_file,
                "flagged": flagged_in_file, "status": "ok", "mtime": mtime,
            })
            print(f"  {fname}: {flagged_in_file} flagged  ({rows_in_file:,} rows)")

        except Exception as exc:
            print(f"  ERROR reading {fname}: {exc}", file=sys.stderr)
            files_skipped += 1
            errors.append((fname, str(exc)))
            per_file.append({
                "fname": fname, "sheet_count": sheet_count, "rows": 0,
                "flagged": 0, "status": "error", "mtime": mtime,
            })

    # Detect odd column layouts: files whose header set differs from the
    # most common ("standard") layout across all readable files.
    if len(header_signatures) > 1:
        standard = header_signatures.most_common(1)[0][0]
        for sig, count in header_signatures.items():
            if sig != standard:
                warnings.append(
                    f"{count} file(s) have a different column layout than the "
                    f"majority ({len(sig)} columns vs {len(standard)}); "
                    "columns were merged by name into the output."
                )

    # Coverage stats.
    row_counts = [pf["rows"] for pf in per_file if pf["status"] == "ok"]
    if row_counts:
        rows_min = min(row_counts)
        rows_max = max(row_counts)
        rows_avg = sum(row_counts) / len(row_counts)
        biggest = max(
            (pf for pf in per_file if pf["status"] == "ok"),
            key=lambda p: p["rows"],
        )["fname"]
    else:
        rows_min = rows_max = 0
        rows_avg = 0.0
        biggest = "-"

    end_perf = time.perf_counter()
    end_dt = datetime.datetime.now()

    stats = {
        "run_date": start_dt.strftime("%Y-%m-%d"),
        "started": start_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "finished": end_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "runtime_s": end_perf - start_perf,
        "files_ok": files_ok,
        "files_skipped": files_skipped,
        "sheets_seen": sheets_seen,
        "rows_reviewed": total_rows_reviewed,
        "flagged_rows": len(output_rows),
        "warnings": warnings,
        "errors": errors,
        "per_file": per_file,
        "category_counts": category_counts,
        "rows_min": rows_min,
        "rows_max": rows_max,
        "rows_avg": rows_avg,
        "biggest_file": biggest,
    }

    if not output_rows:
        print_readout(stats)
        print("\nNo flagged rows found — no output file written.")
        return

    # ---- write output ----
    if is_xlsx_output:
        rows_as_lists = [
            [r.get(h, "") for h in output_headers] for r in output_rows
        ]
        summary_grid, colwidths = build_summary_grid(stats)
        write_xlsx(
            args.output,
            output_headers,
            rows_as_lists,
            summary_grid,
            colwidths,
        )
    else:
        with open(args.output, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(
                f, fieldnames=output_headers, extrasaction="ignore"
            )
            writer.writeheader()
            writer.writerows(output_rows)

    print_readout(stats)
    print(f"\nOutput:            {args.output}")
    if is_xlsx_output:
        print("  Tabs:     Flagged Searches, Run Summary")
        print("  Filter:   use the droparrows on the table header (row 1)")


if __name__ == "__main__":
    main()

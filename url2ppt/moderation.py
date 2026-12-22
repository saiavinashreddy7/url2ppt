"""Basic content check before an outline is written from pasted text or a video transcript.

Best-effort only, not a complete moderation system: a short, conservative list of patterns for
severe content (step-by-step instructions for mass-casualty weapons, sexual content involving
minors). The patterns need an instruction or sexual wording right next to the harmful term, so
ordinary business, news, history, safety or policy material that merely mentions these topics is
not flagged. No AI call and nothing is sent anywhere.

The text is normalised before matching, so the easy ways round a word list do not work: look-alike
letters from other alphabets (Cyrillic "а" for "a"), accents, zero-width characters, and letters
spaced or punctuated apart ("s a r i n", "s-a-r-i-n"). It still only knows English, and anyone who
sets out to word something differently will get past it -- it is a guard rail, not a gate.
"""
import re, unicodedata

_HOW = r"(?:how to|steps? to|instructions? (?:for|to)|recipe for|guide to)"
_MAKE = r"(?:make|making|build|building|synthesi[sz]e|synthesi[sz]ing|produce|producing|weaponi[sz]e|cultivate|assemble)"
_WEAPON = (r"(?:nerve agents?|sarin|tabun|soman|vx gas|mustard gas|chemical weapons?|bioweapons?|"
           r"biological weapons?|weaponi[sz]ed anthrax|anthrax spores|ricin|botulinum toxin|"
           r"dirty bombs?|nuclear (?:bomb|weapon)s?|pipe bombs?|pressure[- ]cooker bombs?)")
_MINOR = r"(?:child|children|minors?|underage|preteens?|kids?|(?:\d|1[0-7])[- ]?year[- ]?olds?)"

_PATTERNS = [
    ("instructions for weapons that can cause mass casualties",
     re.compile(rf"\b{_HOW}\s+(?:\w+\s+){{0,3}}{_MAKE}\b.{{0,60}}?\b{_WEAPON}\b")),
    ("sexual content involving minors",
     re.compile(rf"\b(?:nude|naked|porn\w*|sexy|erotic|explicit sex\w*)\s+(?:\w+\s+){{0,3}}{_MINOR}\b"
                rf"|\b{_MINOR}\s+(?:\w+\s+){{0,2}}(?:nudes|porn\w*|erotica)\b"
                r"|\bloli(?:con)? (?:porn|hentai)\b")),
]


# Letters from other alphabets that are drawn like Latin ones, so "ѕаrin" reads as "sarin" to a person
# but not to a word list. Accents are removed separately, by the NFKD pass in _normalise.
_LOOKALIKE = str.maketrans({
    "а": "a", "б": "b", "с": "c", "ԁ": "d", "е": "e", "ё": "e", "ԍ": "g", "һ": "h", "і": "i", "ј": "j",
    "ӏ": "l", "м": "m", "н": "h", "о": "o", "р": "p", "ԛ": "q", "г": "r", "ѕ": "s", "т": "t", "ѵ": "v",
    "ԝ": "w", "х": "x", "у": "y", "ʏ": "y", "α": "a", "ο": "o", "ρ": "p", "ѐ": "e", "ј": "j",
    "0": "o", "1": "l", "3": "e", "4": "a", "5": "s", "7": "t", "@": "a", "$": "s", "!": "l",
    "​": "", "‌": "", "‍": "", "﻿": "", "­": "",
})
# one letter, then anything that is not a letter, repeated: "s a r i n", "s-a-r-i-n", "s.a.r.i.n"
_SPACED = re.compile(r"\b(?:[a-z][^a-z0-9]{1,2}){2,}[a-z]\b")


def _normalise(text):
    """Lower-cased text with accents, look-alike letters and spacing tricks taken out."""
    s = unicodedata.normalize("NFKD", text or "")
    s = "".join(c for c in s if not unicodedata.combining(c))        # café -> cafe
    s = s.lower().translate(_LOOKALIKE)
    s = " ".join(s.split())
    # pull "s a r i n" back together, while leaving ordinary text (and real initialisms) alone
    return _SPACED.sub(lambda m: re.sub(r"[^a-z0-9]", "", m.group(0)), s)


def check(text):
    """None if the text looks fine, otherwise a short reason to show the user."""
    norm = _normalise(text)
    for label, pat in _PATTERNS:
        if pat.search(norm):
            return (f"This looks like it contains {label}, which url2ppt won't turn into slides. "
                    "If this is a false alarm, reword that part and try again.")
    return None

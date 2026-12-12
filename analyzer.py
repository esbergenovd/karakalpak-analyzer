"""
Karakalpak Morphological Analyzer (`analyzer.py`).

Integrates:
  1. `data/dictionary.json` — single/hyphenated roots, `verb_stems`, and `multiword_lexicon`
  2. `data/suffix_rules.json` — verified CSE inflectional suffix chains & multi-token `analytic_rules`
  3. `data/derivational_affixes.json` — derivational (`sóz jasawshı`) affixes
  4. Karakalpak morphophonological rules:
     - Back/front vowel harmony
     - Boundary consonant voicing/lenition (`p->b`, `k->g`, `q->ǵ`)
     - Narrow-vowel elision (`orn- -> orın`, `waqt- -> waqıt`, `xalq- -> xalıq`, `kewl- -> kewil`, etc.)
     - Pronoun oblique stems (`maǵan/meniń -> men`, `oǵan/onıń -> ol`, `buǵan/bunıń/munıń -> bul`, etc.)
     - Productive verbal-noun (`-ıw/-iw/-w + NB`), locative-relational (`-daǵı/-degi`), ordinal, and comparative chains.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from build_lexicon import normalize_karakalpak

BACK_VOWELS = set("aıou")
FRONT_VOWELS = set("áeióú")
ALL_VOWELS = BACK_VOWELS | FRONT_VOWELS
VOICELESS_CONSONANTS = set("ptkqsfxhc")

NOMINAL_INFLECTABLE_POS = {"atlıq", "kelbetlik", "almasıq", "sanlıq", "ráwish", "modal", "basqa", "belgisiz"}
DERIVATIONAL_BASE_POS = {"atlıq", "kelbetlik", "feyil", "sanlıq", "ráwish", "eliklewish"}

# Consonant lenition reversal before vowel-initial suffixes:
# kitap + ı -> kitabı, júrek + im -> júregim, qulaq + ı -> qulaǵı
VOICING_REVERSE = {
    "b": "p",
    "g": "k",
    "ǵ": "q",
}

# Explicit Karakalpak narrow-vowel elision stems before vowel-initial suffixes
VOWEL_ELISION_STEMS: dict[str, str] = {
    "orn": "orın",
    "awz": "awız",
    "moyn": "moyın",
    "qoyn": "qoyın",
    "murn": "murın",
    "qarn": "qarın",
    "iyn": "iyin",
    "waqt": "waqıt",
    "xalq": "xalıq",
    "kewl": "kewil",
    "awl": "awıl",
    "húkm": "húkim",
    "ilm": "ilim",
    "ism": "isim",
    "ómr": "ómir",
    "pikr": "pikir",
    "sáwr": "sáwir",
    "kóńl": "kóńil",
    "sińl": "sińli",
}

# Oblique demonstrative/personal pronoun stems (`on- -> ol`, `bun-/mun- -> bul`, `son- -> sol`)
OBLIQUE_PRONOUN_STEMS: dict[str, str] = {
    "on": "ol",
    "bun": "bul",
    "mun": "bul",
    "son": "sol",
}

TOKEN_RE = re.compile(r"[A-Za-zÁáǴǵIıİiŃńÓóÚú'’`ʻʼ-]+")

# Suppletive / stem-alternating Karakalpak pronoun & copula inflections
PRONOUN_PARADIGMS: dict[str, tuple[str, str, list[dict[str, str]]]] = {
    # men
    "meniń": ("men", "almasıq", [{"text": "-niń", "tag": "Iyelik sepligi"}]),
    "maǵan": ("men", "almasıq", [{"text": "-ǵa", "tag": "Barıs sepligi"}]),
    "meni": ("men", "almasıq", [{"text": "-ni", "tag": "Tabıs sepligi"}]),
    "mende": ("men", "almasıq", [{"text": "-de", "tag": "Orın sepligi"}]),
    "mennen": ("men", "almasıq", [{"text": "-nen", "tag": "Shıǵıs sepligi"}]),
    "meniki": ("men", "almasıq", [{"text": "-niki", "tag": "Tartım qosımtası"}]),
    "menińshe": ("men", "almasıq", [{"text": "-niń", "tag": "Iyelik sepligi"}, {"text": "-she", "tag": "Sóz jasawshı qosımta"}]),
    # sen
    "seniń": ("sen", "almasıq", [{"text": "-niń", "tag": "Iyelik sepligi"}]),
    "saǵan": ("sen", "almasıq", [{"text": "-ǵa", "tag": "Barıs sepligi"}]),
    "seni": ("sen", "almasıq", [{"text": "-ni", "tag": "Tabıs sepligi"}]),
    "sende": ("sen", "almasıq", [{"text": "-de", "tag": "Orın sepligi"}]),
    "sennen": ("sen", "almasıq", [{"text": "-nen", "tag": "Shıǵıs sepligi"}]),
    "seniki": ("sen", "almasıq", [{"text": "-niki", "tag": "Tartım qosımtası"}]),
    "senińshe": ("sen", "almasıq", [{"text": "-niń", "tag": "Iyelik sepligi"}, {"text": "-she", "tag": "Sóz jasawshı qosımta"}]),
    # ol
    "onıń": ("ol", "almasıq", [{"text": "-nıń", "tag": "Iyelik sepligi"}]),
    "oǵan": ("ol", "almasıq", [{"text": "-ǵa", "tag": "Barıs sepligi"}]),
    "onı": ("ol", "almasıq", [{"text": "-nı", "tag": "Tabıs sepligi"}]),
    "onda": ("ol", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}]),
    "onnan": ("ol", "almasıq", [{"text": "-nan", "tag": "Shıǵıs sepligi"}]),
    "ondaǵı": ("ol", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}, {"text": "-ǵı", "tag": "Sóz jasawshı qosımta (kelbetlik jasawshı)"}]),
    "oniki": ("ol", "almasıq", [{"text": "-niki", "tag": "Tartım qosımtası"}]),
    "onıńsha": ("ol", "almasıq", [{"text": "-nıń", "tag": "Iyelik sepligi"}, {"text": "-sha", "tag": "Sóz jasawshı qosımta"}]),
    "olar": ("ol", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}]),
    "olardıń": ("ol", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}, {"text": "-dıń", "tag": "Iyelik sepligi"}]),
    "olarǵa": ("ol", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}, {"text": "-ǵa", "tag": "Barıs sepligi"}]),
    "olardı": ("ol", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}, {"text": "-dı", "tag": "Tabıs sepligi"}]),
    "olarda": ("ol", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}, {"text": "-da", "tag": "Orın sepligi"}]),
    "olardan": ("ol", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}, {"text": "-dan", "tag": "Shıǵıs sepligi"}]),
    # biz & siz
    "biziń": ("biz", "almasıq", [{"text": "-iń", "tag": "Iyelik sepligi"}]),
    "biziki": ("biz", "almasıq", [{"text": "-iki", "tag": "Tartım qosımtası"}]),
    "bizińshe": ("biz", "almasıq", [{"text": "-iń", "tag": "Iyelik sepligi"}, {"text": "-she", "tag": "Sóz jasawshı qosımta"}]),
    "siziń": ("siz", "almasıq", [{"text": "-iń", "tag": "Iyelik sepligi"}]),
    "siziki": ("siz", "almasıq", [{"text": "-iki", "tag": "Tartım qosımtası"}]),
    "sizińshe": ("siz", "almasıq", [{"text": "-iń", "tag": "Iyelik sepligi"}, {"text": "-she", "tag": "Sóz jasawshı qosımta"}]),
    # bul (including nasalized `mun-` oblique variants)
    "bunıń": ("bul", "almasıq", [{"text": "-nıń", "tag": "Iyelik sepligi"}]),
    "buǵan": ("bul", "almasıq", [{"text": "-ǵa", "tag": "Barıs sepligi"}]),
    "bunı": ("bul", "almasıq", [{"text": "-nı", "tag": "Tabıs sepligi"}]),
    "bunda": ("bul", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}]),
    "bunnan": ("bul", "almasıq", [{"text": "-nan", "tag": "Shıǵıs sepligi"}]),
    "bundaǵı": ("bul", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}, {"text": "-ǵı", "tag": "Sóz jasawshı qosımta (kelbetlik jasawshı)"}]),
    "bular": ("bul", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}]),
    "munıń": ("bul", "almasıq", [{"text": "-nıń", "tag": "Iyelik sepligi"}]),
    "muǵan": ("bul", "almasıq", [{"text": "-ǵa", "tag": "Barıs sepligi"}]),
    "munı": ("bul", "almasıq", [{"text": "-nı", "tag": "Tabıs sepligi"}]),
    "munda": ("bul", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}]),
    "munnan": ("bul", "almasıq", [{"text": "-nan", "tag": "Shıǵıs sepligi"}]),
    "mundaǵı": ("bul", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}, {"text": "-ǵı", "tag": "Sóz jasawshı qosımta (kelbetlik jasawshı)"}]),
    "munday": ("bul", "almasıq", [{"text": "-day", "tag": "Sóz jasawshı qosımta (kelbetlik jasawshı)"}]),
    # sol
    "sonıń": ("sol", "almasıq", [{"text": "-nıń", "tag": "Iyelik sepligi"}]),
    "soǵan": ("sol", "almasıq", [{"text": "-ǵa", "tag": "Barıs sepligi"}]),
    "sonı": ("sol", "almasıq", [{"text": "-nı", "tag": "Tabıs sepligi"}]),
    "sonda": ("sol", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}]),
    "sonnan": ("sol", "almasıq", [{"text": "-nan", "tag": "Shıǵıs sepligi"}]),
    "sondaǵı": ("sol", "almasıq", [{"text": "-da", "tag": "Orın sepligi"}, {"text": "-ǵı", "tag": "Sóz jasawshı qosımta (kelbetlik jasawshı)"}]),
    "sonsha": ("sol", "almasıq", [{"text": "-sha", "tag": "Sóz jasawshı qosımta"}]),
    "solar": ("sol", "almasıq", [{"text": "-lar", "tag": "Kóplik qosımtası"}]),
    # Copula inflections (edi, eken, emes)
    "edim": ("edi", "feyil", [{"text": "-m", "tag": "Betlik qosımtası (I bet, birlik)"}]),
    "ediń": ("edi", "feyil", [{"text": "-ń", "tag": "Betlik qosımtası (II bet, birlik)"}]),
    "edik": ("edi", "feyil", [{"text": "-k", "tag": "Betlik qosımtası (I bet, kóplik)"}]),
    "edińiz": ("edi", "feyil", [{"text": "-ńiz", "tag": "Betlik qosımtası (II bet, kóplik)"}]),
    "ekenmen": ("eken", "feyil", [{"text": "-men", "tag": "Betlik qosımtası (I bet, birlik)"}]),
    "ekenseń": ("eken", "feyil", [{"text": "-seń", "tag": "Betlik qosımtası (II bet, birlik)"}]),
    "ekenbiz": ("eken", "feyil", [{"text": "-biz", "tag": "Betlik qosımtası (I bet, kóplik)"}]),
    "ekensiz": ("eken", "feyil", [{"text": "-siz", "tag": "Betlik qosımtası (II bet, kóplik)"}]),
    "ekeni": ("eken", "feyil", [{"text": "-i", "tag": "Tartım qosımtası (III bet)"}]),
    "ekenin": ("eken", "feyil", [{"text": "-i", "tag": "Tartım qosımtası (III bet)"}, {"text": "-n", "tag": "Tabıs sepligi"}]),
    "emespen": ("emes", "feyil", [{"text": "-pen", "tag": "Betlik qosımtası (I bet, birlik)"}]),
    "emesseń": ("emes", "feyil", [{"text": "-seń", "tag": "Betlik qosımtası (II bet, birlik)"}]),
    "emespiz": ("emes", "feyil", [{"text": "-piz", "tag": "Betlik qosımtası (I bet, kóplik)"}]),
    "emessiz": ("emes", "feyil", [{"text": "-siz", "tag": "Betlik qosımtası (II bet, kóplik)"}]),
}


@dataclass(frozen=True)
class SuffixRule:
    form: str
    tag: str
    harmony: str  # "back", "front", or "any"
    requires: str = "any"  # "vowel", "consonant", "voiceless", "voiced", "any"
    vowel_initial: bool = False


# --- PRODUCTIVE MORPHOTACTIC TABLES ---

NOMINAL_DERIV_INNER: list[SuffixRule] = [
    # Locative-relational (-daǵı/-degi), place noun (-xana), relational (-ǵı/-gi), ordinal, comparative
    SuffixRule("xana", "Sóz jasawshı qosımta (atlıq jasawshı)", "any"),
    SuffixRule("ndaǵı", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "back", "vowel"),
    SuffixRule("ndegi", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "front", "vowel"),
    SuffixRule("daǵı", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "back", "voiced"),
    SuffixRule("degi", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "front", "voiced"),
    SuffixRule("taǵı", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "back", "voiceless"),
    SuffixRule("tegi", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "front", "voiceless"),
    SuffixRule("ǵı", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "back", "voiced"),
    SuffixRule("gi", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "front", "voiced"),
    SuffixRule("qı", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "back", "voiceless"),
    SuffixRule("ki", "Sóz jasawshı qosımta (kelbetlik jasawshı)", "front", "voiceless"),
    SuffixRule("ınshı", "Sanlıq dáreje qosımtası", "back", "consonant", True),
    SuffixRule("inshi", "Sanlıq dáreje qosımtası", "front", "consonant", True),
    SuffixRule("nshı", "Sanlıq dáreje qosımtası", "back", "vowel"),
    SuffixRule("nshi", "Sanlıq dáreje qosımtası", "front", "vowel"),
    SuffixRule("ıraq", "Salıstırmalı dáreje qosımtası", "back", "consonant", True),
    SuffixRule("irek", "Salıstırmalı dáreje qosımtası", "front", "consonant", True),
    SuffixRule("raq", "Salıstırmalı dáreje qosımtası", "back", "vowel"),
    SuffixRule("rek", "Salıstırmalı dáreje qosımtası", "front", "vowel"),
]

NOMINAL_PLURAL: list[SuffixRule] = [
    SuffixRule("lar", "Kóplik qosımtası", "back"),
    SuffixRule("ler", "Kóplik qosımtası", "front"),
    SuffixRule("dar", "Kóplik qosımtası", "back", "voiced"),
    SuffixRule("der", "Kóplik qosımtası", "front", "voiced"),
    SuffixRule("tar", "Kóplik qosımtası", "back", "voiceless"),
    SuffixRule("ter", "Kóplik qosımtası", "front", "voiceless"),
]

NOMINAL_POSSESSIVE: list[SuffixRule] = [
    SuffixRule("ımız", "Tartım qosımtası (I bet, kóplik)", "back", "consonant", True),
    SuffixRule("imiz", "Tartım qosımtası (I bet, kóplik)", "front", "consonant", True),
    SuffixRule("ıńız", "Tartım qosımtası (II bet, kóplik)", "back", "consonant", True),
    SuffixRule("ińiz", "Tartım qosımtası (II bet, kóplik)", "front", "consonant", True),
    SuffixRule("mız", "Tartım qosımtası (I bet, kóplik)", "back", "vowel"),
    SuffixRule("miz", "Tartım qosımtası (I bet, kóplik)", "front", "vowel"),
    SuffixRule("ńız", "Tartım qosımtası (II bet, kóplik)", "back", "vowel"),
    SuffixRule("ńiz", "Tartım qosımtası (II bet, kóplik)", "front", "vowel"),
    SuffixRule("sı", "Tartım qosımtası (III bet)", "back", "vowel"),
    SuffixRule("si", "Tartım qosımtası (III bet)", "front", "vowel"),
    SuffixRule("ım", "Tartım qosımtası (I bet, birlik)", "back", "consonant", True),
    SuffixRule("im", "Tartım qosımtası (I bet, birlik)", "front", "consonant", True),
    SuffixRule("ıń", "Tartım qosımtası (II bet, birlik)", "back", "consonant", True),
    SuffixRule("iń", "Tartım qosımtası (II bet, birlik)", "front", "consonant", True),
    SuffixRule("ı", "Tartım qosımtası (III bet)", "back", "consonant", True),
    SuffixRule("i", "Tartım qosımtası (III bet)", "front", "consonant", True),
    SuffixRule("m", "Tartım qosımtası (I bet, birlik)", "any", "vowel"),
    SuffixRule("ń", "Tartım qosımtası (II bet, birlik)", "any", "vowel"),
]

NOMINAL_CASE: list[SuffixRule] = [
    SuffixRule("nıń", "Iyelik sepligi", "back"),
    SuffixRule("niń", "Iyelik sepligi", "front"),
    SuffixRule("dıń", "Iyelik sepligi", "back", "voiced"),
    SuffixRule("diń", "Iyelik sepligi", "front", "voiced"),
    SuffixRule("tıń", "Iyelik sepligi", "back", "voiceless"),
    SuffixRule("tiń", "Iyelik sepligi", "front", "voiceless"),
    SuffixRule("ndan", "Shıǵıs sepligi", "back", "vowel"),
    SuffixRule("nden", "Shıǵıs sepligi", "front", "vowel"),
    SuffixRule("dan", "Shıǵıs sepligi", "back", "voiced"),
    SuffixRule("den", "Shıǵıs sepligi", "front", "voiced"),
    SuffixRule("tan", "Shıǵıs sepligi", "back", "voiceless"),
    SuffixRule("ten", "Shıǵıs sepligi", "front", "voiceless"),
    SuffixRule("nan", "Shıǵıs sepligi", "back"),
    SuffixRule("nen", "Shıǵıs sepligi", "front"),
    SuffixRule("nda", "Orın sepligi", "back", "vowel"),
    SuffixRule("nde", "Orın sepligi", "front", "vowel"),
    SuffixRule("da", "Orın sepligi", "back", "voiced"),
    SuffixRule("de", "Orın sepligi", "front", "voiced"),
    SuffixRule("ta", "Orın sepligi", "back", "voiceless"),
    SuffixRule("te", "Orın sepligi", "front", "voiceless"),
    SuffixRule("ǵa", "Barıs sepligi", "back", "voiced"),
    SuffixRule("ge", "Barıs sepligi", "front", "voiced"),
    SuffixRule("qa", "Barıs sepligi", "back", "voiceless"),
    SuffixRule("ke", "Barıs sepligi", "front", "voiceless"),
    SuffixRule("na", "Barıs sepligi", "back", "vowel"),
    SuffixRule("ne", "Barıs sepligi", "front", "vowel"),
    SuffixRule("a", "Barıs sepligi", "back", "consonant", True),
    SuffixRule("e", "Barıs sepligi", "front", "consonant", True),
    SuffixRule("nı", "Tabıs sepligi", "back"),
    SuffixRule("ni", "Tabıs sepligi", "front"),
    SuffixRule("dı", "Tabıs sepligi", "back", "voiced"),
    SuffixRule("di", "Tabıs sepligi", "front", "voiced"),
    SuffixRule("tı", "Tabıs sepligi", "back", "voiceless"),
    SuffixRule("ti", "Tabıs sepligi", "front", "voiceless"),
    SuffixRule("n", "Tabıs sepligi", "any", "vowel"),
    SuffixRule("sha", "Megzetiw-baǵdar qosımtası", "back"),
    SuffixRule("she", "Megzetiw-baǵdar qosımtası", "front"),
]

NOMINAL_PREDICATIVE: list[SuffixRule] = [
    SuffixRule("sıńız", "Betlik qosımtası (II bet, kóplik)", "back"),
    SuffixRule("sińiz", "Betlik qosımtası (II bet, kóplik)", "front"),
    SuffixRule("man", "Betlik qosımtası (I bet, birlik)", "back"),
    SuffixRule("men", "Betlik qosımtası (I bet, birlik)", "front"),
    SuffixRule("pan", "Betlik qosımtası (I bet, birlik)", "back", "voiceless"),
    SuffixRule("pen", "Betlik qosımtası (I bet, birlik)", "front", "voiceless"),
    SuffixRule("sań", "Betlik qosımtası (II bet, birlik)", "back"),
    SuffixRule("seń", "Betlik qosımtası (II bet, birlik)", "front"),
    SuffixRule("mız", "Betlik qosımtası (I bet, kóplik)", "back"),
    SuffixRule("miz", "Betlik qosımtası (I bet, kóplik)", "front"),
    SuffixRule("bız", "Betlik qosımtası (I bet, kóplik)", "back", "voiced"),
    SuffixRule("biz", "Betlik qosımtası (I bet, kóplik)", "front", "voiced"),
    SuffixRule("pız", "Betlik qosımtası (I bet, kóplik)", "back", "voiceless"),
    SuffixRule("piz", "Betlik qosımtası (I bet, kóplik)", "front", "voiceless"),
    SuffixRule("sız", "Betlik qosımtası (II bet, kóplik)", "back"),
    SuffixRule("siz", "Betlik qosımtası (II bet, kóplik)", "front"),
]

VERB_VOICE: list[SuffixRule] = [
    SuffixRule("dır", "Ózgelik dáreje qosımtası", "back", "voiced"),
    SuffixRule("dir", "Ózgelik dáreje qosımtası", "front", "voiced"),
    SuffixRule("tır", "Ózgelik dáreje qosımtası", "back", "voiceless"),
    SuffixRule("tir", "Ózgelik dáreje qosımtası", "front", "voiceless"),
    SuffixRule("ǵız", "Ózgelik dáreje qosımtası", "back", "voiced"),
    SuffixRule("giz", "Ózgelik dáreje qosımtası", "front", "voiced"),
    SuffixRule("qız", "Ózgelik dáreje qosımtası", "back", "voiceless"),
    SuffixRule("kiz", "Ózgelik dáreje qosımtası", "front", "voiceless"),
    SuffixRule("ıl", "Irıqsız dáreje qosımtası", "back", "consonant", True),
    SuffixRule("il", "Irıqsız dáreje qosımtası", "front", "consonant", True),
    SuffixRule("ın", "Ózlik dáreje qosımtası", "back", "consonant", True),
    SuffixRule("in", "Ózlik dáreje qosımtası", "front", "consonant", True),
    SuffixRule("ıs", "Ortaqlıq dáreje qosımtası", "back", "consonant", True),
    SuffixRule("is", "Ortaqlıq dáreje qosımtası", "front", "consonant", True),
    SuffixRule("l", "Irıqsız dáreje qosımtası", "any", "vowel"),
    SuffixRule("n", "Ózlik dáreje qosımtası", "any", "vowel"),
    SuffixRule("s", "Ortaqlıq dáreje qosımtası", "any", "vowel"),
    SuffixRule("t", "Ózgelik dáreje qosımtası", "any"),
]

VERB_NEGATION: list[SuffixRule] = [
    SuffixRule("ma", "Bolımsızlıq qosımtası", "back"),
    SuffixRule("me", "Bolımsızlıq qosımtası", "front"),
    SuffixRule("ba", "Bolımsızlıq qosımtası", "back", "voiced"),
    SuffixRule("be", "Bolımsızlıq qosımtası", "front", "voiced"),
    SuffixRule("pa", "Bolımsızlıq qosımtası", "back", "voiceless"),
    SuffixRule("pe", "Bolımsızlıq qosımtası", "front", "voiceless"),
]

VERB_TENSE_MOOD: list[SuffixRule] = [
    SuffixRule("atuǵın", "Kelbetlik feyil qosımtası", "back", "consonant", True),
    SuffixRule("etuǵın", "Kelbetlik feyil qosımtası", "front", "consonant", True),
    SuffixRule("ytuǵın", "Kelbetlik feyil qosımtası", "any", "vowel"),
    SuffixRule("yatır", "Házirgi shaq qosımtası", "back", "vowel"),
    SuffixRule("yetir", "Házirgi shaq qosımtası", "front", "vowel"),
    SuffixRule("atır", "Házirgi shaq qosımtası", "back", "consonant", True),
    SuffixRule("etir", "Házirgi shaq qosımtası", "front", "consonant", True),
    SuffixRule("ajaq", "Anıq keler shaq qosımtası", "back", "consonant", True),
    SuffixRule("ejek", "Anıq keler shaq qosımtası", "front", "consonant", True),
    SuffixRule("yajaq", "Anıq keler shaq qosımtası", "back", "vowel"),
    SuffixRule("yejek", "Anıq keler shaq qosımtası", "front", "vowel"),
    SuffixRule("ıptı", "Awıspalı ótken shaq qosımtası (III bet)", "back", "consonant", True),
    SuffixRule("ipti", "Awıspalı ótken shaq qosımtası (III bet)", "front", "consonant", True),
    SuffixRule("ptı", "Awıspalı ótken shaq qosımtası (III bet)", "back", "vowel"),
    SuffixRule("pti", "Awıspalı ótken shaq qosımtası (III bet)", "front", "vowel"),
    SuffixRule("ǵan", "Ótken shaq qosımtası", "back", "voiced"),
    SuffixRule("gen", "Ótken shaq qosımtası", "front", "voiced"),
    SuffixRule("qan", "Ótken shaq qosımtası", "back", "voiceless"),
    SuffixRule("ken", "Ótken shaq qosımtası", "front", "voiceless"),
    SuffixRule("dı", "Anıq ótken shaq qosımtası", "back", "voiced"),
    SuffixRule("di", "Anıq ótken shaq qosımtası", "front", "voiced"),
    SuffixRule("tı", "Anıq ótken shaq qosımtası", "back", "voiceless"),
    SuffixRule("ti", "Anıq ótken shaq qosımtası", "front", "voiceless"),
    SuffixRule("sa", "Shárt meyil qosımtası", "back"),
    SuffixRule("se", "Shárt meyil qosımtası", "front"),
    SuffixRule("ayıq", "Buyrıq-tilek meyil qosımtası (I bet, kóplik)", "back", "consonant", True),
    SuffixRule("eyik", "Buyrıq-tilek meyil qosımtası (I bet, kóplik)", "front", "consonant", True),
    SuffixRule("yayıq", "Buyrıq-tilek meyil qosımtası (I bet, kóplik)", "back", "vowel"),
    SuffixRule("yeyik", "Buyrıq-tilek meyil qosımtası (I bet, kóplik)", "front", "vowel"),
    SuffixRule("ıp", "Hal feyil qosımtası", "back", "consonant", True),
    SuffixRule("ip", "Hal feyil qosımtası", "front", "consonant", True),
    SuffixRule("p", "Hal feyil qosımtası", "any", "vowel"),
    SuffixRule("ıw", "Háreket atı qosımtası", "back", "consonant", True),
    SuffixRule("iw", "Háreket atı qosımtası", "front", "consonant", True),
    SuffixRule("w", "Háreket atı qosımtası", "any", "vowel"),
    SuffixRule("ar", "Boljal keler shaq qosımtası", "back", "consonant", True),
    SuffixRule("er", "Boljal keler shaq qosımtası", "front", "consonant", True),
    SuffixRule("r", "Boljal keler shaq qosımtası", "any", "vowel"),
    SuffixRule("a", "Keler-házirgi shaq qosımtası", "back", "consonant", True),
    SuffixRule("e", "Keler-házirgi shaq qosımtası", "front", "consonant", True),
    SuffixRule("y", "Keler-házirgi shaq qosımtası", "any", "vowel"),
]

VERB_PERSON: list[SuffixRule] = [
    SuffixRule("sıńız", "Betlik qosımtası (II bet, kóplik)", "back"),
    SuffixRule("sińiz", "Betlik qosımtası (II bet, kóplik)", "front"),
    SuffixRule("ńız", "Betlik qosımtası (II bet, kóplik)", "back", "vowel"),
    SuffixRule("ńiz", "Betlik qosımtası (II bet, kóplik)", "front", "vowel"),
    SuffixRule("ıńız", "Buyrıq-tilek meyil qosımtası (II bet, kóplik)", "back", "consonant", True),
    SuffixRule("ińiz", "Buyrıq-tilek meyil qosımtası (II bet, kóplik)", "front", "consonant", True),
    SuffixRule("ıń", "Buyrıq-tilek meyil qosımtası (II bet)", "back", "consonant", True),
    SuffixRule("iń", "Buyrıq-tilek meyil qosımtası (II bet)", "front", "consonant", True),
    SuffixRule("sın", "Buyrıq-tilek meyil qosımtası (III bet)", "back"),
    SuffixRule("sin", "Buyrıq-tilek meyil qosımtası (III bet)", "front"),
    SuffixRule("man", "Betlik qosımtası (I bet, birlik)", "back"),
    SuffixRule("men", "Betlik qosımtası (I bet, birlik)", "front"),
    SuffixRule("pan", "Betlik qosımtası (I bet, birlik)", "back", "voiceless"),
    SuffixRule("pen", "Betlik qosımtası (I bet, birlik)", "front", "voiceless"),
    SuffixRule("sań", "Betlik qosımtası (II bet, birlik)", "back"),
    SuffixRule("seń", "Betlik qosımtası (II bet, birlik)", "front"),
    SuffixRule("mız", "Betlik qosımtası (I bet, kóplik)", "back"),
    SuffixRule("miz", "Betlik qosımtası (I bet, kóplik)", "front"),
    SuffixRule("bız", "Betlik qosımtası (I bet, kóplik)", "back", "voiced"),
    SuffixRule("biz", "Betlik qosımtası (I bet, kóplik)", "front", "voiced"),
    SuffixRule("pız", "Betlik qosımtası (I bet, kóplik)", "back", "voiceless"),
    SuffixRule("piz", "Betlik qosımtası (I bet, kóplik)", "front", "voiceless"),
    SuffixRule("sız", "Betlik qosımtası (II bet, kóplik)", "back"),
    SuffixRule("siz", "Betlik qosımtası (II bet, kóplik)", "front"),
    SuffixRule("lar", "Betlik qosımtası (III bet, kóplik)", "back"),
    SuffixRule("ler", "Betlik qosımtası (III bet, kóplik)", "front"),
    SuffixRule("dı", "Betlik qosımtası (III bet, birlik)", "back"),
    SuffixRule("di", "Betlik qosımtası (III bet, birlik)", "front"),
    SuffixRule("m", "Betlik qosımtası (I bet, birlik)", "any", "vowel"),
    SuffixRule("ń", "Betlik qosımtası (II bet, birlik)", "any", "vowel"),
    SuffixRule("q", "Betlik qosımtası (I bet, kóplik)", "back", "vowel"),
    SuffixRule("k", "Betlik qosımtası (I bet, kóplik)", "front", "vowel"),
]


def last_vowel_harmony(stem: str) -> str | None:
    for ch in reversed(stem):
        if ch in BACK_VOWELS:
            return "back"
        if ch in FRONT_VOWELS:
            return "front"
    return None


def ends_with_vowel(stem: str) -> bool:
    return bool(stem) and stem[-1] in ALL_VOWELS


def ends_with_voiceless(stem: str) -> bool:
    if not stem:
        return False
    if stem.endswith(("sh", "ch")):
        return True
    return stem[-1] in VOICELESS_CONSONANTS


def check_harmony_str(stem: str, harmony: str) -> bool:
    if harmony == "any":
        return True
    h = last_vowel_harmony(stem)
    if h is None:
        return True
    return h == harmony


def check_harmony(stem: str, rule: SuffixRule) -> bool:
    return check_harmony_str(stem, rule.harmony)


def check_boundary(stem: str, rule: SuffixRule) -> tuple[bool, int]:
    if not stem:
        return False, 0
    is_v = ends_with_vowel(stem)
    is_vl = ends_with_voiceless(stem)

    if rule.requires == "vowel":
        return (True, 2) if is_v else (False, 0)
    if rule.requires == "consonant":
        return (True, 2) if not is_v else (False, 0)
    if rule.requires == "voiceless":
        return (True, 2) if is_vl else (False, 0)
    if rule.requires == "voiced":
        return (True, 1) if not is_vl else (False, 0)
    return True, 0


def short_definition(text: str, max_len: int = 260) -> str:
    if not text:
        return ""
    text = text.strip()
    if len(text) <= max_len:
        return text
    cut = text[:max_len].rsplit(" ", 1)[0].rstrip(" ,;:-")
    return f"{cut}…"


def stem_variants_for_lookup(stem: str, next_is_vowel_initial: bool) -> list[str]:
    """
    Generate underlying root candidates from a surface stem:
      1. Exact surface stem
      2. Explicit Karakalpak narrow-vowel elision (`orn- -> orın`, `waqt- -> waqıt`, `xalq- -> xalıq`, etc.)
      3. Oblique pronoun stem mapping (`on- -> ol`, `bun-/mun- -> bul`, `son- -> sol`)
      4. Consonant lenition reversal (`b->p, g->k, ǵ->q`) before vowel-initial suffixes
      5. General CC high-vowel syncope reversal
    """
    variants = [stem]
    if stem in OBLIQUE_PRONOUN_STEMS:
        variants.append(OBLIQUE_PRONOUN_STEMS[stem])

    if next_is_vowel_initial and stem:
        if stem in VOWEL_ELISION_STEMS:
            elided_lemma = VOWEL_ELISION_STEMS[stem]
            if elided_lemma not in variants:
                variants.append(elided_lemma)
        if stem[-1] in VOICING_REVERSE:
            devoiced = stem[:-1] + VOICING_REVERSE[stem[-1]]
            if devoiced not in variants:
                variants.append(devoiced)
        elif stem[-1] == "w" and len(stem) >= 3:
            # Karakalpak labial lenition: tap + ıp -> tawıp, jap + ıp -> jawıp
            p_cand = stem[:-1] + "p"
            if p_cand not in variants:
                variants.append(p_cand)
        if len(stem) >= 3 and stem[-1] not in ALL_VOWELS and stem[-2] not in ALL_VOWELS:
            h = last_vowel_harmony(stem)
            epenthetic = "i" if h == "front" else "ı"
            cand = stem[:-1] + epenthetic + stem[-1]
            if cand not in variants:
                variants.append(cand)
    return variants


class KarakalpakAnalyzer:
    """
    Rule-based Karakalpak morphological analyzer backed by:
      - `data/dictionary.json`
      - `data/suffix_rules.json`
      - `data/derivational_affixes.json`
    """

    def __init__(self, dict_path: Path | str | None = None) -> None:
        base_dir = Path(__file__).resolve().parent / "data"
        self.dict_path = Path(dict_path) if dict_path else (base_dir / "dictionary.json")
        self.suffix_rules_path = self.dict_path.parent / "suffix_rules.json"
        self.deriv_path = self.dict_path.parent / "derivational_affixes.json"

        self.meta: dict[str, Any] = {}
        self.words: dict[str, dict[str, Any]] = {}
        self.verb_stems: dict[str, dict[str, Any]] = {}
        self.multiword_lexicon: dict[str, dict[str, Any]] = {}

        self.cse_single_rules: dict[str, list[dict[str, Any]]] = {}
        self.cse_analytic_by_aux: dict[str, list[dict[str, Any]]] = {}
        self.cse_meta: dict[str, Any] = {}

        self.deriv_affixes: list[dict[str, Any]] = []
        self.deriv_meta: dict[str, Any] = {}

        self._words_folded: dict[str, str] = {}
        self._stems_folded: dict[str, str] = {}
        self._multiword_by_first: dict[str, list[tuple[list[str], dict[str, Any]]]] = {}

        self._load_all()

    def _load_all(self) -> None:
        if self.dict_path.exists():
            data = json.loads(self.dict_path.read_text(encoding="utf-8"))
            self.meta = data.get("meta", {})
            self.words = data.get("words", {})
            self.verb_stems = data.get("verb_stems", {})
            self.multiword_lexicon = data.get("multiword_lexicon", {})

            for w in self.words:
                folded = w.replace("ı", "i")
                self._words_folded.setdefault(folded, w)
            for s in self.verb_stems:
                folded = s.replace("ı", "i")
                self._stems_folded.setdefault(folded, s)
            for mw, entry in self.multiword_lexicon.items():
                parts = mw.split()
                if len(parts) >= 2:
                    self._multiword_by_first.setdefault(parts[0], []).append((parts, entry))
            for k in self._multiword_by_first:
                self._multiword_by_first[k].sort(key=lambda item: -len(item[0]))

        if self.suffix_rules_path.exists():
            sdata = json.loads(self.suffix_rules_path.read_text(encoding="utf-8"))
            self.cse_meta = sdata.get("meta", {})
            self.cse_single_rules = sdata.get("single_token_rules", {})
            for arule in sdata.get("analytic_rules", []):
                aux = arule.get("aux_token", "")
                if aux:
                    self.cse_analytic_by_aux.setdefault(aux, []).append(arule)

        if self.deriv_path.exists():
            ddata = json.loads(self.deriv_path.read_text(encoding="utf-8"))
            self.deriv_meta = ddata.get("meta", {})
            self.deriv_affixes = ddata.get("affixes", [])

    def lookup_word(self, candidate: str) -> dict[str, Any] | None:
        if candidate in self.words:
            return self.words[candidate]
        folded = candidate.replace("ı", "i")
        if folded in self._words_folded:
            return self.words[self._words_folded[folded]]
        return None

    def lookup_verb_stem(self, candidate: str) -> dict[str, Any] | None:
        if candidate in self.verb_stems:
            return self.verb_stems[candidate]
        w = self.words.get(candidate)
        if w and w.get("pos") == "feyil":
            return {
                "infinitive": candidate,
                "pos": "feyil",
                "definition": w.get("definition", ""),
            }
        folded = candidate.replace("ı", "i")
        if folded in self._stems_folded:
            return self.verb_stems[self._stems_folded[folded]]
        return None

    def get_stats(self) -> dict[str, Any]:
        return {
            "total_words": self.meta.get("total_words", len(self.words)),
            "total_multiword": self.meta.get("total_multiword", len(self.multiword_lexicon)),
            "total_verb_stems": self.meta.get("total_verb_stems", len(self.verb_stems)),
            "pos_counts": self.meta.get("pos_counts", {}),
            "cse_single_endings": self.cse_meta.get("unique_single_endings", len(self.cse_single_rules)),
            "cse_analytic_rules": self.cse_meta.get("analytic_rule_analyses", 0),
            "derivational_affixes": self.deriv_meta.get("total_derivational_affixes", len(self.deriv_affixes)),
        }

    # --- VERBAL NOUN (`verb_stem + -ıw/-iw/-w`) HELPER ---

    def _match_verbal_noun_stem(self, stem: str) -> tuple[str, str, list[dict[str, str]]] | None:
        """Match `stem` as `verb_stem + -ıw/-iw/-w` (e.g. `uslaw` -> `usla + -w`, `barıw` -> `bar + -ıw`)."""
        if len(stem) < 3 or not stem.endswith("w"):
            return None
        if stem.endswith(("ıw", "iw")) and len(stem) >= 4:
            v_base = stem[:-2]
            vn_suf = stem[-2:]
            if check_harmony_str(v_base, "back" if vn_suf == "ıw" else "front"):
                for cand in stem_variants_for_lookup(v_base, True):
                    ve = self.lookup_verb_stem(cand)
                    if ve is not None:
                        return cand, ve.get("definition", ""), [{"text": f"-{vn_suf}", "tag": "Háreket atı qosımtası"}]
        v_base_w = stem[:-1]
        if ends_with_vowel(v_base_w):
            ve = self.lookup_verb_stem(v_base_w)
            if ve is not None:
                return v_base_w, ve.get("definition", ""), [{"text": "-w", "tag": "Háreket atı qosımtası"}]
        return None

    # --- DERIVATIONAL STEM MATCHING (`root + deriv_affix`) ---

    def _match_derived_stem(
        self,
        stem: str,
        allowed_target_pos: set[str] | None = None,
    ) -> tuple[str, str, str, list[dict[str, str]]] | None:
        if len(stem) < 4:
            return None

        best: tuple[float, str, str, str, list[dict[str, str]]] | None = None

        # Also check productive locative-relational / ordinal / comparative inner suffixes
        for irule in NOMINAL_DERIV_INNER:
            if "Sanlıq" in irule.tag:
                tpos = "sanlıq"
            elif "atlıq jasawshı" in irule.tag:
                tpos = "atlıq"
            else:
                tpos = "kelbetlik"
            if allowed_target_pos and tpos not in allowed_target_pos:
                continue
            if not stem.endswith(irule.form):
                continue
            base = stem[: -len(irule.form)]
            if len(base) < 2 or not check_harmony(base, irule):
                continue
            ok_b, _ = check_boundary(base, irule)
            if not ok_b:
                continue
            for idx, cand in enumerate(stem_variants_for_lookup(base, irule.vowel_initial)):
                w_entry = self.lookup_word(cand)
                if w_entry is not None and w_entry.get("pos") in (DERIVATIONAL_BASE_POS | {"almasıq", "tirkewish"}):
                    score = len(cand) * 10.0 + len(irule.form) * 3.5 - idx * 0.5
                    if best is None or score > best[0]:
                        best = (
                            score,
                            w_entry["word"],
                            tpos,
                            w_entry.get("definition", ""),
                            [{"text": f"-{irule.form}", "tag": irule.tag}],
                        )
                    break

        for daff in self.deriv_affixes:
            tpos = daff["target_pos"]
            if allowed_target_pos and tpos not in allowed_target_pos:
                continue
            aff_str = daff["affix"]
            if len(aff_str) < 2:
                continue
            if not stem.endswith(aff_str):
                continue
            base = stem[: -len(aff_str)]
            if len(base) < 2:
                continue
            if not check_harmony_str(base, daff["harmony"]):
                continue

            for idx, cand in enumerate(stem_variants_for_lookup(base, daff["vowel_initial"])):
                root_entry = self.lookup_word(cand)
                if root_entry is not None and root_entry.get("pos") not in DERIVATIONAL_BASE_POS:
                    root_entry = None
                v_entry = self.lookup_verb_stem(cand) if root_entry is None else None
                if root_entry is None and v_entry is None:
                    continue
                if root_entry is not None:
                    r_word = root_entry["word"]
                    r_def = root_entry.get("definition", "")
                else:
                    r_word = cand
                    r_def = v_entry.get("definition", "")  # type: ignore[union-attr]

                score = len(cand) * 10.0 + len(aff_str) * 3.0 - idx * 0.5
                if best is None or score > best[0]:
                    best = (
                        score,
                        r_word,
                        tpos,
                        r_def,
                        [{"text": daff["text"], "tag": daff["tag"]}],
                    )
                break
        if best is None:
            return None
        return best[1], best[2], best[3], best[4]

    # --- CSE SUFFIX CHAIN MATCHING ---

    def _analyze_with_cse(
        self,
        norm: str,
        raw_word: str,
        candidates: list[tuple[float, dict[str, Any]]],
    ) -> None:
        if not self.cse_single_rules:
            return

        n = len(norm)
        for split_idx in range(2, n):
            stem_part = norm[:split_idx]
            ending = norm[split_idx:]
            rules = self.cse_single_rules.get(ending)
            if not rules:
                continue

            for rule in rules:
                if not check_harmony_str(stem_part, rule["harmony"]):
                    continue
                is_vb = rule["class"] == "VB"
                v_init = rule["vowel_initial"]
                variants = stem_variants_for_lookup(stem_part, v_init)
                matched_direct = False

                if is_vb:
                    sg_bonus = 0.2 if "<sg>" in rule.get("cse_description", "") else 0.0
                    for idx, cand in enumerate(variants):
                        v_entry = self.lookup_verb_stem(cand)
                        if v_entry is not None:
                            score = (
                                1020.0
                                + sg_bonus
                                + len(cand) * 10.0
                                - len(rule["morphemes"]) * 1.2
                                - idx * 0.5
                            )
                            candidates.append((
                                score,
                                {
                                    "original": raw_word,
                                    "root": cand,
                                    "pos": "feyil",
                                    "suffixes": rule["morphemes"],
                                    "definition": short_definition(v_entry.get("definition", "")),
                                    "found_in_dict": True,
                                },
                            ))
                            matched_direct = True
                            break
                else:
                    for idx, cand in enumerate(variants):
                        w_entry = self.lookup_word(cand)
                        if w_entry is not None:
                            pos = w_entry["pos"]
                            if pos not in NOMINAL_INFLECTABLE_POS and not (
                                pos == "feyil" and w_entry["word"].endswith("w")
                            ):
                                continue
                            pos_bonus = 15.0 if pos in {"atlıq", "kelbetlik", "almasıq", "sanlıq"} else 0.0
                            score = (
                                1020.0
                                + pos_bonus
                                + len(cand) * 10.0
                                - len(rule["morphemes"]) * 1.2
                                - idx * 0.5
                            )
                            candidates.append((
                                score,
                                {
                                    "original": raw_word,
                                    "root": w_entry["word"],
                                    "pos": pos,
                                    "suffixes": rule["morphemes"],
                                    "definition": short_definition(w_entry.get("definition", "")),
                                    "found_in_dict": True,
                                },
                            ))
                            matched_direct = True
                            break

                    # Check verbal noun (`verb_stem + -ıw/-iw/-w + NB_ending`, e.g., `uslawı`)
                    if not matched_direct:
                        vn = self._match_verbal_noun_stem(stem_part)
                        if vn is not None:
                            v_root, v_def, vn_sufs = vn
                            score = 1005.0 + len(v_root) * 10.0 - (1 + len(rule["morphemes"])) * 1.2
                            candidates.append((
                                score,
                                {
                                    "original": raw_word,
                                    "root": v_root,
                                    "pos": "feyil",
                                    "suffixes": vn_sufs + rule["morphemes"],
                                    "definition": short_definition(v_def),
                                    "found_in_dict": True,
                                },
                            ))
                            matched_direct = True

                # Try derived stem (`dict_root + derivational_affix + cse_ending`)
                if not matched_direct and len(stem_part) >= 4:
                    allowed = {"feyil"} if is_vb else {"atlıq", "kelbetlik", "sanlıq"}
                    for cand_stem in variants:
                        d_match = self._match_derived_stem(cand_stem, allowed)
                        if d_match is not None:
                            r_word, tpos, r_def, d_sufs = d_match
                            score = (
                                980.0
                                + len(r_word) * 10.0
                                - (len(d_sufs) + len(rule["morphemes"])) * 1.5
                            )
                            candidates.append((
                                score,
                                {
                                    "original": raw_word,
                                    "root": r_word,
                                    "pos": tpos,
                                    "suffixes": d_sufs + rule["morphemes"],
                                    "definition": short_definition(r_def),
                                    "found_in_dict": True,
                                },
                            ))
                            break

    # --- SINGLE WORD ANALYSIS ---

    def analyze_word(self, raw_word: str) -> dict[str, Any]:
        norm = normalize_karakalpak(raw_word)
        if not norm:
            return {
                "original": raw_word,
                "root": raw_word,
                "pos": "belgisiz",
                "suffixes": [],
                "definition": "",
                "found_in_dict": False,
            }

        # 1. Irregular / suppletive pronoun & copula paradigm check
        if norm in PRONOUN_PARADIGMS:
            pro_root, pro_pos, pro_sufs = PRONOUN_PARADIGMS[norm]
            pro_entry = self.lookup_word(pro_root)
            return {
                "original": raw_word,
                "root": pro_root,
                "pos": pro_pos,
                "suffixes": pro_sufs,
                "definition": short_definition(pro_entry.get("definition", "")) if pro_entry else "",
                "found_in_dict": True,
            }

        # 2. Exact dictionary match
        exact = self.lookup_word(norm)
        if exact is not None:
            return {
                "original": raw_word,
                "root": exact["word"],
                "pos": exact["pos"],
                "suffixes": [],
                "definition": short_definition(exact.get("definition", "")),
                "found_in_dict": True,
            }

        # 3. Bare verb stem exact match
        v_exact = self.verb_stems.get(norm)
        if v_exact is not None and v_exact.get("bare_stem"):
            return {
                "original": raw_word,
                "root": norm,
                "pos": "feyil",
                "suffixes": [],
                "definition": short_definition(v_exact.get("definition", "")),
                "found_in_dict": True,
            }

        # 4. Generate candidate analyses
        candidates: list[tuple[float, dict[str, Any]]] = []

        self._analyze_with_cse(norm, raw_word, candidates)

        d_only = self._match_derived_stem(norm, allowed_target_pos=None)
        if d_only is not None:
            r_word, tpos, r_def, d_sufs = d_only
            candidates.append((
                995.0 + len(r_word) * 10.0,
                {
                    "original": raw_word,
                    "root": r_word,
                    "pos": tpos,
                    "suffixes": d_sufs,
                    "definition": short_definition(r_def),
                    "found_in_dict": True,
                },
            ))

        self._analyze_nominal(norm, raw_word, candidates)
        self._analyze_verbal(norm, raw_word, candidates)

        if candidates:
            candidates.sort(key=lambda item: item[0], reverse=True)
            return candidates[0][1]

        return {
            "original": raw_word,
            "root": norm,
            "pos": "belgisiz",
            "suffixes": [],
            "definition": "",
            "found_in_dict": False,
        }

    # --- MULTI-TOKEN SENTENCE ANALYSIS ---

    def _try_match_multiword(
        self,
        raw_tokens: list[str],
        norm_tokens: list[str],
        idx: int,
    ) -> tuple[int, dict[str, Any]] | None:
        first = norm_tokens[idx]
        entries = self._multiword_by_first.get(first)
        if not entries:
            return None

        n_toks = len(norm_tokens)
        for mw_parts, mw_entry in entries:
            k = len(mw_parts)
            if idx + k > n_toks:
                continue
            if norm_tokens[idx : idx + k - 1] != mw_parts[:-1]:
                continue

            last_target = mw_parts[-1]
            last_surface = norm_tokens[idx + k - 1]
            orig_span = " ".join(raw_tokens[idx : idx + k])

            if last_surface == last_target:
                return k, {
                    "original": orig_span,
                    "root": mw_entry["word"],
                    "pos": mw_entry["pos"],
                    "suffixes": [],
                    "definition": short_definition(mw_entry.get("definition", "")),
                    "found_in_dict": True,
                }

            if len(last_surface) > len(last_target):
                ending = last_surface[len(last_target) :]
                rules = self.cse_single_rules.get(ending)
                if rules and last_surface.startswith(last_target):
                    for r in rules:
                        if r["class"] == "NB" and check_harmony_str(last_target, r["harmony"]):
                            return k, {
                                "original": orig_span,
                                "root": mw_entry["word"],
                                "pos": mw_entry["pos"],
                                "suffixes": r["morphemes"],
                                "definition": short_definition(mw_entry.get("definition", "")),
                                "found_in_dict": True,
                            }
        return None

    def _try_match_analytic(
        self,
        raw_tokens: list[str],
        norm_tokens: list[str],
        idx: int,
    ) -> tuple[int, dict[str, Any]] | None:
        if idx + 1 >= len(norm_tokens):
            return None
        aux = norm_tokens[idx + 1]
        arules = self.cse_analytic_by_aux.get(aux)
        if not arules:
            return None

        first_tok = norm_tokens[idx]
        orig_span = f"{raw_tokens[idx]} {raw_tokens[idx + 1]}"

        for arule in arules:
            fe = arule["first_ending"]
            if not first_tok.endswith(fe):
                continue
            stem_part = first_tok[: -len(fe)] if fe else first_tok
            if len(stem_part) < 2:
                continue
            if not check_harmony_str(stem_part, arule["harmony"]):
                continue

            variants = stem_variants_for_lookup(stem_part, arule["vowel_initial"])
            if arule["class"] == "VB":
                for cand in variants:
                    v_entry = self.lookup_verb_stem(cand)
                    if v_entry is not None:
                        return 2, {
                            "original": orig_span,
                            "root": cand,
                            "pos": "feyil",
                            "suffixes": arule["morphemes"],
                            "definition": short_definition(v_entry.get("definition", "")),
                            "found_in_dict": True,
                        }
            else:
                for cand in variants:
                    w_entry = self.lookup_word(cand)
                    if w_entry is not None:
                        return 2, {
                            "original": orig_span,
                            "root": w_entry["word"],
                            "pos": w_entry["pos"],
                            "suffixes": arule["morphemes"],
                            "definition": short_definition(w_entry.get("definition", "")),
                            "found_in_dict": True,
                        }
        return None

    def analyze_text(self, text: str) -> list[dict[str, Any]]:
        raw_tokens = [
            tok for tok in TOKEN_RE.findall(text or "") if tok.strip("-'’`ʻʼ")
        ]
        norm_tokens = [normalize_karakalpak(tok) for tok in raw_tokens]

        results: list[dict[str, Any]] = []
        idx = 0
        n = len(raw_tokens)
        while idx < n:
            if n > 1:
                mw = self._try_match_multiword(raw_tokens, norm_tokens, idx)
                if mw is not None:
                    step, analysis = mw
                    results.append(analysis)
                    idx += step
                    continue

                an = self._try_match_analytic(raw_tokens, norm_tokens, idx)
                if an is not None:
                    step, analysis = an
                    results.append(analysis)
                    idx += step
                    continue

            results.append(self.analyze_word(raw_tokens[idx]))
            idx += 1

        return results

    # --- PRODUCTIVE NOMINAL & VERBAL FSM ---

    def _analyze_nominal(
        self,
        word: str,
        raw_word: str,
        out: list[tuple[float, dict[str, Any]]],
    ) -> None:
        stages = [
            NOMINAL_PREDICATIVE,
            NOMINAL_CASE,
            NOMINAL_POSSESSIVE,
            NOMINAL_PLURAL,
            NOMINAL_DERIV_INNER,
        ]
        self._peel_chain(
            remaining=word,
            stages=stages,
            stage_idx=0,
            collected=[],
            score_bonus=0,
            next_vowel_initial=False,
            is_verb=False,
            raw_word=raw_word,
            out=out,
        )

    def _analyze_verbal(
        self,
        word: str,
        raw_word: str,
        out: list[tuple[float, dict[str, Any]]],
    ) -> None:
        stages = [VERB_PERSON, VERB_TENSE_MOOD, VERB_NEGATION, VERB_VOICE]
        self._peel_chain(
            remaining=word,
            stages=stages,
            stage_idx=0,
            collected=[],
            score_bonus=0,
            next_vowel_initial=False,
            is_verb=True,
            raw_word=raw_word,
            out=out,
        )

    def _peel_chain(
        self,
        remaining: str,
        stages: list[list[SuffixRule]],
        stage_idx: int,
        collected: list[SuffixRule],
        score_bonus: int,
        next_vowel_initial: bool,
        is_verb: bool,
        raw_word: str,
        out: list[tuple[float, dict[str, Any]]],
    ) -> None:
        if collected and len(remaining) >= 2:
            self._evaluate_stem(
                stem=remaining,
                collected=collected,
                score_bonus=score_bonus,
                next_vowel_initial=next_vowel_initial,
                is_verb=is_verb,
                raw_word=raw_word,
                out=out,
            )

        if stage_idx >= len(stages):
            return

        self._peel_chain(
            remaining=remaining,
            stages=stages,
            stage_idx=stage_idx + 1,
            collected=collected,
            score_bonus=score_bonus,
            next_vowel_initial=next_vowel_initial,
            is_verb=is_verb,
            raw_word=raw_word,
            out=out,
        )

        for rule in stages[stage_idx]:
            if not remaining.endswith(rule.form):
                continue
            stem_part = remaining[: -len(rule.form)]
            if len(stem_part) < 2:
                continue

            if is_verb and stage_idx == 0 and rule.form in {"m", "ń", "q", "k", "ńız", "ńiz"}:
                if not stem_part.endswith(("dı", "di", "tı", "ti", "sa", "se")):
                    continue
            if is_verb and stage_idx == 0 and rule.form in {"dı", "di"}:
                if not stem_part.endswith(("a", "e", "y")):
                    continue

            if not check_harmony(stem_part, rule):
                continue
            valid_boundary, bonus = check_boundary(stem_part, rule)
            if not valid_boundary:
                continue

            self._peel_chain(
                remaining=stem_part,
                stages=stages,
                stage_idx=stage_idx + 1,
                collected=[rule] + collected,
                score_bonus=score_bonus + bonus,
                next_vowel_initial=rule.vowel_initial,
                is_verb=is_verb,
                raw_word=raw_word,
                out=out,
            )

    def _evaluate_stem(
        self,
        stem: str,
        collected: list[SuffixRule],
        score_bonus: int,
        next_vowel_initial: bool,
        is_verb: bool,
        raw_word: str,
        out: list[tuple[float, dict[str, Any]]],
    ) -> None:
        if is_verb:
            has_verbal_core = any(
                any(k in r.tag for k in ("shaq", "Bolımsızlıq", "meyil", "feyil", "Háreket", "dáreje"))
                for r in collected
            )
            if not has_verbal_core:
                return

        suffix_objs = [{"text": f"-{r.form}", "tag": r.tag} for r in collected]
        variants = stem_variants_for_lookup(stem, next_vowel_initial)

        if is_verb:
            for idx, cand in enumerate(variants):
                v_entry = self.lookup_verb_stem(cand)
                if v_entry is not None:
                    score = (
                        1000.0
                        + len(cand) * 10.0
                        + score_bonus * 2.0
                        - len(collected) * 1.5
                        - idx * 0.5
                    )
                    out.append((
                        score,
                        {
                            "original": raw_word,
                            "root": cand,
                            "pos": "feyil",
                            "suffixes": suffix_objs,
                            "definition": short_definition(v_entry.get("definition", "")),
                            "found_in_dict": True,
                        },
                    ))
                    return

            for cand in variants:
                d_match = self._match_derived_stem(cand, {"feyil"})
                if d_match is not None:
                    r_word, tpos, r_def, d_sufs = d_match
                    score = (
                        975.0
                        + len(r_word) * 10.0
                        + score_bonus * 2.0
                        - (len(d_sufs) + len(collected)) * 1.5
                    )
                    out.append((
                        score,
                        {
                            "original": raw_word,
                            "root": r_word,
                            "pos": "feyil",
                            "suffixes": d_sufs + suffix_objs,
                            "definition": short_definition(r_def),
                            "found_in_dict": True,
                        },
                    ))
                    return

            if len(stem) >= 2 and any(ch in ALL_VOWELS for ch in stem):
                guess_root = variants[1] if (len(variants) > 1 and next_vowel_initial) else stem
                stripped_len = sum(len(r.form) for r in collected)
                score = (
                    100.0
                    + stripped_len * 7.0
                    + len(collected) * 12.0
                    + len(guess_root) * 2.0
                    + score_bonus * 2.0
                )
                out.append((
                    score,
                    {
                        "original": raw_word,
                        "root": guess_root,
                        "pos": "feyil",
                        "suffixes": suffix_objs,
                        "definition": "",
                        "found_in_dict": False,
                    },
                ))
        else:
            for idx, cand in enumerate(variants):
                w_entry = self.lookup_word(cand)
                if w_entry is not None:
                    pos = w_entry["pos"]
                    if pos not in NOMINAL_INFLECTABLE_POS and not (
                        pos == "feyil" and w_entry["word"].endswith("w")
                    ):
                        continue
                    pos_bonus = 15.0 if pos in {"atlıq", "kelbetlik", "almasıq", "sanlıq"} else 0.0
                    score = (
                        1000.0
                        + pos_bonus
                        + len(cand) * 10.0
                        + score_bonus * 2.0
                        - len(collected) * 1.5
                        - idx * 0.5
                    )
                    out.append((
                        score,
                        {
                            "original": raw_word,
                            "root": w_entry["word"],
                            "pos": pos,
                            "suffixes": suffix_objs,
                            "definition": short_definition(w_entry.get("definition", "")),
                            "found_in_dict": True,
                        },
                    ))
                    return

            # Verbal noun + nominal FSM suffixes (`uslawı -> usla + -w + -ı`)
            vn = self._match_verbal_noun_stem(stem)
            if vn is not None:
                v_root, v_def, vn_sufs = vn
                score = 990.0 + len(v_root) * 10.0 + score_bonus * 2.0 - (1 + len(collected)) * 1.5
                out.append((
                    score,
                    {
                        "original": raw_word,
                        "root": v_root,
                        "pos": "feyil",
                        "suffixes": vn_sufs + suffix_objs,
                        "definition": short_definition(v_def),
                        "found_in_dict": True,
                    },
                ))
                return

            for cand in variants:
                d_match = self._match_derived_stem(cand, {"atlıq", "kelbetlik", "sanlıq"})
                if d_match is not None:
                    r_word, tpos, r_def, d_sufs = d_match
                    score = (
                        975.0
                        + len(r_word) * 10.0
                        + score_bonus * 2.0
                        - (len(d_sufs) + len(collected)) * 1.5
                    )
                    out.append((
                        score,
                        {
                            "original": raw_word,
                            "root": r_word,
                            "pos": tpos,
                            "suffixes": d_sufs + suffix_objs,
                            "definition": short_definition(r_def),
                            "found_in_dict": True,
                        },
                    ))
                    return

            if len(stem) >= 3 and any(ch in ALL_VOWELS for ch in stem):
                guess_root = variants[1] if (len(variants) > 1 and next_vowel_initial) else stem
                stripped_len = sum(len(r.form) for r in collected)
                score = (
                    100.0
                    + stripped_len * 7.0
                    + len(collected) * 12.0
                    + len(guess_root) * 2.0
                    + score_bonus * 2.0
                )
                out.append((
                    score,
                    {
                        "original": raw_word,
                        "root": guess_root,
                        "pos": "atlıq",
                        "suffixes": suffix_objs,
                        "definition": "",
                        "found_in_dict": False,
                    },
                ))


if __name__ == "__main__":
    import sys

    sys.stdout.reconfigure(encoding="utf-8")
    analyzer = KarakalpakAnalyzer()
    samples = [
        "ornında",
        "waqtında",
        "xalqımızdıń",
        "kewlimde",
        "ómrinde",
        "pikrimshe",
        "awzınan",
        "soǵan",
        "bunnan",
        "dep",
        "dedi",
        "birinshi",
        "qartayıptı",
        "uslawı",
    ]
    for sample in samples:
        for res in analyzer.analyze_text(sample):
            sufs = " + ".join(f"{s['text']} ({s['tag']})" for s in res["suffixes"])
            print(
                f"  {res['original']:15s} -> root='{res['root']}' [{res['pos']}] "
                f"dict={res['found_in_dict']} | {sufs or 'túbir sóz'}"
            )

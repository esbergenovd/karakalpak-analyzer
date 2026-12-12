"""
Build Karakalpak linguistic knowledge bases from root Excel dictionaries and `new_data/`:
  1. `data/dictionary.json` — deduplicated single/hyphenated lexicon, verb stems, and `multiword_lexicon`
     (integrates original 25 `.xlsx`/`.xls` files, 10 `.docx` lexicons, `new_data/db_morphemes.xlsx`,
     and the curated high-frequency Karakalpak closed-class & core lexicon)
  2. `data/suffix_rules.json` — verified inflectional suffix chains & `analytic_rules` from `CSE FINAL`
  3. `data/derivational_affixes.json` — cleaned derivational (`sóz jasawshı`) affixes

Strictly excludes all red-highlighted rows across `.xlsx` and `.docx` sources,
and ignores the Cyrillic `.txt` corpus dumps and intermediate CSE stage workbooks.
"""

from __future__ import annotations

import json
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path
from typing import Any

import docx
import openpyxl
import pandas as pd

sys.stdout.reconfigure(encoding="utf-8")

# Full Karakalpak Cyrillic -> modern 2016 Karakalpak Latin mapping
CYR_TO_KAA_LATIN: dict[str, str] = {
    "а": "a",
    "ә": "á",
    "б": "b",
    "в": "v",
    "г": "g",
    "ғ": "ǵ",
    "д": "d",
    "е": "e",
    "ё": "yo",
    "ж": "j",
    "з": "z",
    "и": "i",
    "й": "y",
    "к": "k",
    "қ": "q",
    "л": "l",
    "м": "m",
    "н": "n",
    "ң": "ń",
    "о": "o",
    "ө": "ó",
    "п": "p",
    "р": "r",
    "с": "s",
    "т": "t",
    "у": "u",
    "ү": "ú",
    "ў": "w",
    "ұ": "u",
    "ф": "f",
    "х": "x",
    "ҳ": "h",
    "һ": "h",
    "ц": "c",
    "ч": "ch",
    "ш": "sh",
    "щ": "sh",
    "ъ": "",
    "ы": "ı",
    "і": "i",
    "ь": "",
    "э": "e",
    "ю": "yu",
    "я": "ya",
}

APOSTROPHES = r"['’`ʻʼʹ]"

HEADER_MARKERS = {
    "sózlik",
    "sozlik",
    "sóz",
    "soz",
    "sózler dizimi",
    "sozler dizimi",
    "sózlar royxati",
    "so'zlar ro'yxati",
    "sozlar royxati",
    "sóz shaqabı",
    "soz shaqabi",
    "sóz turkumi",
    "so'z turkumi",
    "túsindirmesi",
    "mazmunı",
    "izoh",
    "mánisi",
    "№",
    "no",
    "#",
    "stems",
    "stem",
    "lemma",
    "root",
    "pos",
    "столбец1",
}

ROMAN_SUFFIX_RE = re.compile(r"\s+(?:I|II|III|IV|V|VI)$")
PAREN_RE = re.compile(r"\(([^)]+)\)")
CYRILLIC_DETECT_RE = re.compile(r"[А-Яа-яЁёҚқҒғҮүҰұҢңӘәӨөҺһҲҳЎўІі]")

BACK_VOWELS = set("aıou")
FRONT_VOWELS = set("áeióú")
ALL_VOWELS = BACK_VOWELS | FRONT_VOWELS

DOCX_LEXICON_MAP: dict[str, str] = {
    "atlıqtıń barlıq túrleri.docx": "atlıq",
    "QQ Jer-suw atamaları.docx": "atlıq",
    "Kelbetlikler.docx": "kelbetlik",
    "Kelbetlik túbir.docx": "kelbetlik",
    "Feyil.docx": "feyil",
    "Almasıqlar.docx": "almasıq",
    "Tirkewishler.docx": "tirkewish",
    "Tańlaqlar.docx": "tańlaq",
    "Janapaylar.docx": "janapay",
    "Eliklewishler.docx": "eliklewish",
}

DB_MORPHEMES_POS_MAP: dict[str, str] = {
    "NOUN": "atlıq",
    "PROPN": "atlıq",
    "PROPN_R": "atlıq",
    "LOCN": "atlıq",
    "NOUN_LOCATION": "atlıq",
    "NP": "atlıq",
    "ABBR": "atlıq",
    "ABBR_N": "atlıq",
    "VERB": "feyil",
    "ADJECTIVE": "kelbetlik",
    "ADVERB": "ráwish",
    "PRONOUN": "almasıq",
    "NUMERAL": "sanlıq",
}

# Curated high-frequency Karakalpak closed-class & essential core lexicon
# (Covers numerals, conjunctions, particles, pronouns, postpositions, auxiliaries/copulas,
# vowel-elision nouns, and core everyday verbs/nouns/adjectives absent from student Excel slices.)
CORE_KARAKALPAK_LEXICON: list[tuple[str, str, str]] = [
    # 1. Numbers (sanlıq)
    ("bir", "sanlıq", "1 sanı; birinshi muǵdar sanlıq."),
    ("eki", "sanlıq", "2 sanı; muǵdar sanlıq."),
    ("úsh", "sanlıq", "3 sanı; muǵdar sanlıq."),
    ("tórt", "sanlıq", "4 sanı; muǵdar sanlıq."),
    ("bes", "sanlıq", "5 sanı; muǵdar sanlıq."),
    ("altı", "sanlıq", "6 sanı; muǵdar sanlıq."),
    ("jeti", "sanlıq", "7 sanı; muǵdar sanlıq."),
    ("segiz", "sanlıq", "8 sanı; muǵdar sanlıq."),
    ("toǵız", "sanlıq", "9 sanı; muǵdar sanlıq."),
    ("on", "sanlıq", "10 sanı; muǵdar sanlıq."),
    ("jigirma", "sanlıq", "20 sanı; muǵdar sanlıq."),
    ("otız", "sanlıq", "30 sanı; muǵdar sanlıq."),
    ("qırıq", "sanlıq", "40 sanı; muǵdar sanlıq."),
    ("eliw", "sanlıq", "50 sanı; muǵdar sanlıq."),
    ("alpıs", "sanlıq", "60 sanı; muǵdar sanlıq."),
    ("jetpis", "sanlıq", "70 sanı; muǵdar sanlıq."),
    ("seksen", "sanlıq", "80 sanı; muǵdar sanlıq."),
    ("toqsan", "sanlıq", "90 sanı; muǵdar sanlıq."),
    ("júz", "sanlıq", "100 sanı; muǵdar sanlıq."),
    ("mıń", "sanlıq", "1000 sanı; muǵdar sanlıq."),
    ("million", "sanlıq", "1 000 000 sanı; muǵdar sanlıq."),
    ("milliard", "sanlıq", "1 000 000 000 sanı; muǵdar sanlıq."),
    ("ekew", "sanlıq", "Jıynaqlaw sanlıǵı (eki adam yamasa zat)."),
    ("úshew", "sanlıq", "Jıynaqlaw sanlıǵı (úsh adam yamasa zat)."),
    ("tórtew", "sanlıq", "Jıynaqlaw sanlıǵı."),
    ("besew", "sanlıq", "Jıynaqlaw sanlıǵı."),
    ("altaw", "sanlıq", "Jıynaqlaw sanlıǵı."),
    ("jetew", "sanlıq", "Jıynaqlaw sanlıǵı."),
    ("jarım", "sanlıq", "Bólindili sanlıq; bir pútinniń teń yarımı."),
    ("yarım", "sanlıq", "Bir pútinniń teń yarımı."),

    # 2. Conjunctions (dáneker) & Particles (janapay)
    ("hám", "dáneker", "Teńleslik dáneker (baylanıstırıwshı)."),
    ("biraq", "dáneker", "Qarsılaslıq dáneker."),
    ("lekin", "dáneker", "Qarsılaslıq dáneker."),
    ("yamasa", "dáneker", "Ayırıwshı dáneker."),
    ("yaki", "dáneker", "Ayırıwshı dáneker."),
    ("sebebi", "dáneker", "Sebep-saldar dáneker."),
    ("eger", "dáneker", "Shárt dáneker."),
    ("bolmasa", "dáneker", "Qarsılaslıq yamasa shárt dáneker."),
    ("bolsa", "dáneker", "Salıstırıw hám shárt mánisindegi baylanıstırıwshı sóz."),
    ("yaǵnıy", "dáneker", "Túsindiriwshi dáneker."),
    ("bálki", "dáneker", "Qarsılaslıq-ayırıwshı dáneker."),
    ("sonıńday-aq", "dáneker", "Qosımshalawshı dáneker."),
    ("da", "janapay", "Kúsheytiwshi hám baylanıstırıwshı janapay."),
    ("de", "janapay", "Kúsheytiwshi hám baylanıstırıwshı janapay."),
    ("ta", "janapay", "Kúsheytiwshi janapay."),
    ("te", "janapay", "Kúsheytiwshi janapay."),
    ("ma", "janapay", "Soraw janapayı."),
    ("me", "janapay", "Soraw janapayı."),
    ("ba", "janapay", "Soraw janapayı."),
    ("be", "janapay", "Soraw janapayı."),
    ("pa", "janapay", "Soraw janapayı."),
    ("pe", "janapay", "Soraw janapayı."),
    ("ǵoy", "janapay", "Tastıyıqlaw-kúsheytiw janapayı."),
    ("ǵo", "janapay", "Tastıyıqlaw-kúsheytiw janapayı (awızeki túri)."),
    ("qoy", "janapay", "Tastıyıqlaw-kúsheytiw janapayı."),
    ("ǵana", "janapay", "Sheklewshi janapay."),
    ("qana", "janapay", "Sheklewshi janapay."),
    ("tek", "janapay", "Sheklewshi janapay."),
    ("hátte", "janapay", "Kúsheytiwshi janapay."),
    ("hátteki", "janapay", "Kúsheytiwshi janapay."),
    ("aq", "janapay", "Kúsheytiwshi janapay (-aq)."),
    ("aw", "janapay", "Kúsheytiwshi-emocional janapay (-aw)."),
    ("ay", "janapay", "Emocional janapay (-ay)."),
    ("she", "janapay", "Soraw-kúsheytiw janapayı."),

    # 3. Copulas & Auxiliaries + High-Frequency Verbs (feyil)
    ("edi", "feyil", "Tolıqsız kómekshi feyil (ótken shaq)."),
    ("eken", "feyil", "Tolıqsız kómekshi feyil (awıspalı/esitilgen ótken shaq)."),
    ("emes", "feyil", "Bolımsızlıq kómekshi feyili."),
    ("dew", "feyil", "Aytıw, sóylew (túbiri: de-; dep, dedi, degen, deydi)."),
    ("etiw", "feyil", "Islew, orınlaw, qılıw হám kómekshi feyil."),
    ("bolıw", "feyil", "Júz beriw, payda bolıw hám kómekshi feyil."),
    ("qılıw", "feyil", "Islew, atqarıw, etiw."),
    ("alıw", "feyil", "Qolǵa alıw, iyelew hám baǵdar kómekshi feyili."),
    ("beriw", "feyil", "Usınıw, tapsırıw hám baǵdar kómekshi feyili."),
    ("keliw", "feyil", "Bir jerden jetip keliw hám kómekshi feyil."),
    ("ketiw", "feyil", "Bir jerden júrip ketiw hám kómekshi feyil."),
    ("turıw", "feyil", "Tik turıw, jasaw hám dawamlılıq kómekshi feyili."),
    ("jatıw", "feyil", "Jatıw hám қалып kómekshi feyili."),
    ("júriw", "feyil", "Hárеket etiw, barıw hám dawamlılıq kómekshi feyili."),
    ("otırıw", "feyil", "Jaylasıp otırıw hám dawamlılıq kómekshi feyili."),
    ("barıw", "feyil", "Belgili bir jerge qaray júriw."),
    ("biliw", "feyil", "Xabardar bolıw, túsiniw, úyreniw."),
    ("baslaw", "feyil", "Bir istiń dáslepki qádemin qoyıw, kirisiw."),
    ("qalıw", "feyil", "Bir jerde toqtap qalıw hám kómekshi feyil."),
    ("qaraw", "feyil", "Kóz salıw, názer awdarıw, baqlaw."),
    ("qoyıw", "feyil", "Ornalastırıw hám tamamlanǵanlıq kómekshi feyili."),
    ("qaytıw", "feyil", "Izge burılıp keliw."),
    ("qorqıw", "feyil", "Qáwip-qáterden seskeniw."),
    ("qosıw", "feyil", "Biriktiriw, aralastırıw."),
    ("kóriw", "feyil", "Kóz benen bayqaw, ushıratıw hám sınaw kómekshi feyili."),
    ("kórsetiw", "feyil", "Kóriwge múmkinshilik beriw, dálillew."),
    ("kútiw", "feyil", "Keliwin yamasa bolıwın tosıw."),
    ("kiriw", "feyil", "Ishkerige eniw."),
    ("keltiriw", "feyil", "Alıp keliw, payda etiw."),
    ("aytıw", "feyil", "Pikirin sóz benen bildiriw, bayanlaw."),
    ("ashıw", "feyil", "Jabıq nárseni ashıq halǵa keltiriw."),
    ("soraw", "feyil", "Soraw beriw, ótinish etiw."),
    ("sóylew", "feyil", "Sóz aytıw, pikir bildiriw."),
    ("salıw", "feyil", "Ishine jaylastırıw, qurıw."),
    ("satıw", "feyil", "Pulǵa ótkeriw, sawdalaw."),
    ("súyiw", "feyil", "Jaqsı kóriw, muhabbat qoyıw."),
    ("shıǵıw", "feyil", "Ishkeriden sırtqa yamasa joqarıǵa háreket etiw (túbiri: shıq-)."),
    ("shıǵarıw", "feyil", "Sırtqa shıǵarıw, basıp shıǵarıw, óndiriw."),
    ("shaqırıw", "feyil", "Dawıslap keliwin soraw, mirát etiw."),
    ("túsiw", "feyil", "Joqarıdan tómenge háreket etiw."),
    ("túsiniw", "feyil", "Mánisin ańlaw, uǵıw."),
    ("túsindiriw", "feyil", "Mánisin ashıp beriw, uqtırıw."),
    ("tabıw", "feyil", "Izlep joq nárseni ushıratıw (túbiri: tap-)."),
    ("tartıw", "feyil", "Ózine qaray súyrew, تارتıw."),
    ("taslaw", "feyil", "Ílaqtırıw, qaldırıp ketiw."),
    ("tutıw", "feyil", "Uslaw, qolda saqlaw."),
    ("tuwıw", "feyil", "Dúnyaǵa keltiriw, payda bolıw."),
    ("tuwılıw", "feyil", "Dúnyaǵa keliw."),
    ("toqtaw", "feyil", "Háreketti tamam etiw, irkiliw."),
    ("oqıw", "feyil", "Jazılǵandı oqıw, bilim alıw."),
    ("oylaw", "feyil", "Pikir júritiw, esaplaw."),
    ("oynaw", "feyil", "Oyın menen shuǵıllanıw."),
    ("ótiw", "feyil", "Bir tárepten ekinshi tárepke keship júriw."),
    ("ósiw", "feyil", "Úlkeyiw, rawajlanıw."),
    ("óliw", "feyil", "Ómiri tamam bolıw."),
    ("óshiw", "feyil", "Janıp turǵan ottıń yamasa jarıqtıń toqtawı."),
    ("óshiriw", "feyil", "Ottı yamasa jazıwdı ketiriw."),
    ("jazıw", "feyil", "Háripler menen qaǵazǵa túsiriw."),
    ("jasaw", "feyil", "Ómir súriw, tirishilik etiw."),
    ("jabıw", "feyil", "Ashıq nárseni bekitiw (túbiri: jap-)."),
    ("jetiw", "feyil", "Mánzilge barıp tiyiw, jetkilikli bolıw."),
    ("jiberiw", "feyil", "Jollaw, baǵdarlaw hám kómekshi feyil."),
    ("jıynaw", "feyil", "Bir jerge toplaw."),
    ("juwıw", "feyil", "Suw menen tazalaw."),
    ("jew", "feyil", "Awqatlanıw (túbiri: je-)."),
    ("jılaw", "feyil", "Kóz jasın tógiw."),
    ("ishiw", "feyil", "Suyıqlıqtı jutıw."),
    ("islew", "feyil", "Miynet etiw, jumıs atqarıw."),
    ("iseniw", "feyil", "Isenim bildiriw."),
    ("uslaw", "feyil", "Qol menen tutıw."),
    ("uqsaw", "feyil", "Bir-birine megzew."),
    ("umıtıw", "feyil", "Esten shıǵarıw."),
    ("úyreniw", "feyil", "Bilim yamasa kónlikpe iyelew."),
    ("úyretiw", "feyil", "Bilim beriw, tálim beriw."),
    ("paydalanıw", "feyil", "Kerekke jaratıw, qollanıw."),
    ("qollanıw", "feyil", "Paydalanıw, iske asırıw."),
    ("pitiw", "feyil", "Tamam bolıw, juwmaqlanıw."),
    ("pitkeriw", "feyil", "Tamamlaw, orınlap shıǵıw."),
    ("esitiw", "feyil", "Qulaq penen sesti qabıllaw."),
    ("eslew", "feyil", "Yadqa alıw."),
    ("tanıw", "feyil", "Biliw, ajıratıw."),
    ("tanısıw", "feyil", "Óz-ara biliw."),
    ("tańlaw", "feyil", "Ishinen saylap alıw."),
    ("kóshiw", "feyil", "Bir ornınan ekinshi jerge jaylasıw."),
    ("kúliw", "feyil", "Quwanıshın kúлки menen bildiriw."),
    ("qashıw", "feyil", "Juwırıp uzaqlasıw."),
    ("qutılıw", "feyil", "Azat bolıw."),
    ("baǵıw", "feyil", "Tárbiyalaw, qaraw (túbiri: baq-)."),
    ("buzıw", "feyil", "Pútin nárseniń qálpin ózgertiw."),
    ("dúziw", "feyil", "Qurastırıw, tártipke salıw."),
    ("sińiw", "feyil", "Ishine taralıp eniw."),
    ("qartayıw", "feyil", "Jası úlkeyiw."),
    ("tayınlaw", "feyil", "Azirlew, lawazımǵa belgilew."),
    ("uzaqlasıw", "feyil", "Qashıqlasıw."),
    ("rawajlanıw", "feyil", "Ósiw, ilgerilew."),
    ("qatnasıw", "feyil", "Bir iske aralasip qatnasıw."),
    ("jaratıw", "feyil", "Payda etiw, dóretiw."),
    ("saqlaw", "feyil", "Qorǵaw, aman alıp qalıw."),
    ("soranıw", "feyil", "Ótinish etiw."),
    ("ańlaw", "feyil", "Túsiniw, seziw."),
    ("seziw", "feyil", "Sezim arqalı biliw."),
    ("bayqaw", "feyil", "Kórip ańlaw, seziw."),

    # 4. Pronouns & Determiners (almasıq)
    ("men", "almasıq", "Betlik almasıǵı (I bet, birlik)."),
    ("sen", "almasıq", "Betlik almasıǵı (II bet, birlik)."),
    ("ol", "almasıq", "Betlik hám siltew almasıǵı (III bet, birlik)."),
    ("biz", "almasıq", "Betlik almasıǵı (I bet, kóplik)."),
    ("siz", "almasıq", "Betlik almasıǵı (II bet, kóplik / sıpayı)."),
    ("olar", "almasıq", "Betlik almasıǵı (III bet, kóplik)."),
    ("bul", "almasıq", "Siltew almasıǵı."),
    ("sol", "almasıq", "Siltew almasıǵı."),
    ("usı", "almasıq", "Siltew almasıǵı."),
    ("anaw", "almasıq", "Siltew almasıǵı."),
    ("mınaw", "almasıq", "Siltew almasıǵı."),
    ("hesh", "almasıq", "Bolımsızlıq almasıǵı."),
    ("hár", "almasıq", "Belgililik almasıǵı."),
    ("barlıq", "almasıq", "Belgililik almasıǵı."),
    ("bári", "almasıq", "Belgililik almasıǵı."),
    ("hámme", "almasıq", "Belgililik almasıǵı."),
    ("óz", "almasıq", "Ózlik almasıǵı."),
    ("kim", "almasıq", "Soraw almasıǵı."),
    ("ne", "almasıq", "Soraw almasıǵı."),
    ("qaysı", "almasıq", "Soraw almasıǵı."),
    ("qanday", "almasıq", "Soraw almasıǵı."),
    ("qansha", "almasıq", "Soraw almasıǵı."),
    ("qalay", "almasıq", "Soraw almasıǵı."),
    ("qashan", "almasıq", "Soraw almasıǵı."),
    ("qayda", "almasıq", "Soraw almasıǵı."),
    ("qaydan", "almasıq", "Soraw almasıǵı."),
    ("geybir", "almasıq", "Belgisizlik almasıǵı."),
    ("birneshe", "almasıq", "Belgisizlik almasıǵı."),
    ("áne", "almasıq", "Siltew sózi."),
    ("mine", "almasıq", "Siltew sózi."),

    # 5. Postpositions (tirkewish)
    ("menen", "tirkewish", "Birgelikli hám qural mánisindegi tirkewish."),
    ("benen", "tirkewish", "Birgelikli hám qural mánisindegi tirkewish."),
    ("penen", "tirkewish", "Birgelikli hám qural mánisindegi tirkewish."),
    ("ushın", "tirkewish", "Maqset hám sebep mánisindegi tirkewish."),
    ("úshin", "tirkewish", "Maqset hám sebep mánisindegi tirkewish."),
    ("sıyaqlı", "tirkewish", "Megzetiw tirkewishi."),
    ("kibi", "tirkewish", "Megzetiw tirkewishi."),
    ("boyınsha", "tirkewish", "Baǵdar hám tiykar mánisindegi tirkewish."),
    ("arqalı", "tirkewish", "Qural hám jol mánisindegi tirkewish."),
    ("keyin", "tirkewish", "Waqıt mánisindegi tirkewish."),
    ("soń", "tirkewish", "Waqıt mánisindegi tirkewish."),
    ("burın", "tirkewish", "Waqıt mánisindegi tirkewish hám ráwish."),
    ("deyin", "tirkewish", "Shek mánisindegi tirkewish."),
    ("shekem", "tirkewish", "Shek mánisindegi tirkewish."),
    ("qaray", "tirkewish", "Baǵdar mánisindegi tirkewish."),
    ("haqqında", "tirkewish", "Obyekt-tema mánisindegi tirkewish."),
    ("tuwralı", "tirkewish", "Obyekt-tema mánisindegi tirkewish."),
    ("góre", "tirkewish", "Salıstırıw mánisindegi tirkewish (-ǵa/-ge góre)."),

    # 6. Modals (modal) & Core Adverbs (ráwish)
    ("kerek", "modal", "Zárúrlikti bildiretuǵın modal sóz."),
    ("zárúr", "modal", "Zárúrlikti bildiretuǵın modal sóz."),
    ("múmkin", "modal", "Múmkinshilikti bildiretuǵın modal sóz."),
    ("tiyis", "modal", "Tiyislilikti bildiretuǵın modal sóz."),
    ("bálkim", "modal", "Boljaw mánisindegi modal sóz."),
    ("álbette", "modal", "Tastıyıqlaw mánisindegi modal sóz."),
    ("bar", "modal", "Barlıqtı bildiretuǵın predikativ sóz."),
    ("joq", "modal", "Joqlıqtı bildiretuǵın predikativ sóz."),
    ("awa", "modal", "Tastıyıqlaw sózi."),
    ("yaq", "modal", "Biylew (bolımsızlıq) sózi."),
    ("házir", "ráwish", "Waqıt ráwishi (usı waqıtta)."),
    ("búgin", "ráwish", "Waqıt ráwishi (usı kúni)."),
    ("erteń", "ráwish", "Waqıt ráwishi (kelesi kúni)."),
    ("keshe", "ráwish", "Waqıt ráwishi (ótken kúni)."),
    ("bıyıl", "ráwish", "Waqıt ráwishi (usı jılı)."),
    ("endi", "ráwish", "Waqıt ráwishi."),
    ("ele", "ráwish", "Waqıt ráwishi."),
    ("jáne", "ráwish", "Muǵdar-qaytalaw ráwishi."),
    ("taǵı", "ráwish", "Qaytalaw ráwishi."),
    ("bárhama", "ráwish", "Waqıt ráwishi (hámme waqıt)."),
    ("mudamı", "ráwish", "Waqıt ráwishi (hárdayım)."),
    ("hárdayım", "ráwish", "Waqıt ráwishi."),
    ("tez", "ráwish", "Sın-háreket ráwishi."),
    ("áste", "ráwish", "Sın-háreket ráwishi."),
    ("kóp", "ráwish", "Muǵdar ráwishi."),
    ("az", "ráwish", "Muǵdar ráwishi."),
    ("júdá", "ráwish", "Dáreje-muǵdar ráwishi."),
    ("oǵada", "ráwish", "Dáreje-muǵdar ráwishi."),
    ("sonday", "ráwish", "Sın ráwishi."),
    ("bunday", "ráwish", "Sın ráwishi."),
    ("usınday", "ráwish", "Sın ráwishi."),
    ("solay", "ráwish", "Sın ráwishi."),
    ("bılay", "ráwish", "Sın-baǵdar ráwishi."),
    ("birge", "ráwish", "Sın-háreket ráwishi."),
    ("sonlıqtan", "ráwish", "Sebep-nátiyje ráwishi."),
    ("kerisinshe", "ráwish", "Qarsılaslıq modal-ráwish sózi."),

    # 7. All 17 Vowel-Elision Nouns + High-Frequency Everyday Nouns & Adjectives
    ("orın", "atlıq", "Jaylasqan jer, mákan (ornı)."),
    ("awız", "atlıq", "Adam hám haywanlardıń awız quwıslıǵı (awzı)."),
    ("moyın", "atlıq", "Bas penen kewdeni jalǵastırıwshı múshe (moynı)."),
    ("qoyın", "atlıq", "Kewde menen qushaq arası (qoynı)."),
    ("murın", "atlıq", "Dem alıw hám iyis seziw múshesi (murnı)."),
    ("qarın", "atlıq", "Asqazan, ishki múshe (qarnı)."),
    ("iyin", "atlıq", "Moyın menen qoldıń qosılǵan jeri, jelke (iyni)."),
    ("waqıt", "atlıq", "Zaman, máhál, dáwir (waqtı)."),
    ("xalıq", "atlıq", "El, millet, jamaǵat (xalqı)."),
    ("kewil", "atlıq", "Júrek, sezim, oy-pikir (kewli)."),
    ("awıl", "atlıq", "Elatlı punkt (awılı / awlı)."),
    ("húkim", "atlıq", "Qarar, buyrıq, biylik (húkimi / húkmi)."),
    ("ilim", "atlıq", "Ilimiy bilimler sisteması (ilimi / ilmi)."),
    ("isim", "atlıq", "At, atama (isimi / ismi)."),
    ("ómir", "atlıq", "Tirishilik, jasaw dáwiri (ómiri / ómri)."),
    ("pikir", "atlıq", "Oy, kózqaras (pikiri / pikri)."),
    ("sáwir", "atlıq", "Báhárgi ay ataması, aprel (sáwiri / sáwri)."),
    ("kóńil", "atlıq", "Kewil, ruwxıy halat (kóńli)."),
    ("adam", "atlıq", "Insan, shaxs."),
    ("bala", "atlıq", "Perzent, jas óspirim."),
    ("qız", "atlıq", "Hayal jınıslı perzent yamasa jas hayal-qız."),
    ("jigit", "atlıq", "Jas er adam."),
    ("hayal", "atlıq", "Hayal jınıslı eresek adam; зайып."),
    ("ata", "atlıq", "Áke yamasa baba."),
    ("ana", "atlıq", "Sheshe, tuwǵan ana."),
    ("áke", "atlıq", "Perzenttiń atası."),
    ("sheshe", "atlıq", "Ana."),
    ("aǵa", "atlıq", "Jası úlken er tuwısqan."),
    ("ini", "atlıq", "Jası kishi er tuwısqan."),
    ("apa", "atlıq", "Jası úlken hayal tuwısqan."),
    ("qarındas", "atlıq", "Er adamnıń jası kishi hayal tuwısqanı."),
    ("sińli", "atlıq", "Hayal adamnıń jası kishi hayal tuwısqanı."),
    ("dos", "atlıq", "Jaqın joldas."),
    ("joldas", "atlıq", "Dos, serik."),
    ("úy", "atlıq", "Turaq jay, xana."),
    ("jer", "atlıq", "Topıraq, aymaq, Jer planetası."),
    ("suw", "atlıq", "Tirshilik ushın zárúr suyıqlıq."),
    ("kún", "atlıq", "Quyash; táwliktiń jaqtı bólegi."),
    ("tún", "atlıq", "Táwliktiń qarańǵı bólegi."),
    ("ay", "atlıq", "Jıldıń on ekiden bir bólegi; Jerdiń tabiyǵıy joldası."),
    ("jıl", "atlıq", "On eki aydan ibarat waqıt ólshemi."),
    ("máhál", "atlıq", "Waqıt, payıt."),
    ("jol", "atlıq", "Júriw ushın arnalǵan baǵdar."),
    ("qol", "atlıq", "Adamnıń joqarǵı múshesi."),
    ("ayaq", "atlıq", "Adam hám haywanlardıń júriw múshesi."),
    ("kóz", "atlıq", "Kóriw múshesi."),
    ("bas", "atlıq", "Deneniń joqarǵı bólegi; basshı."),
    ("bet", "atlıq", "Júz; kitaptıń paraǵı."),
    ("júrek", "atlıq", "Qan aylandırıw múshesi."),
    ("qulaq", "atlıq", "Esitiw múshesi."),
    ("til", "atlıq", "Sóylew múshesi hám qatnas quralı."),
    ("sóz", "atlıq", "Mánige iye til birligi."),
    ("gáp", "atlıq", "Tiyاناqlı ойdı bildiretuǵın sóz dizbegi."),
    ("juwap", "atlıq", "Sorawǵa qaytarılǵan pikir."),
    ("is", "atlıq", "Jumıs, háreket, wazıypa."),
    ("jumıs", "atlıq", "Miynet, xızmet."),
    ("miynet", "atlıq", "Adamnıń maqsetli jumısı."),
    ("mektep", "atlıq", "Bilim beriw mákemesi."),
    ("kitap", "atlıq", "Basılıp shıqqan shıǵarma."),
    ("qala", "atlıq", "Úlken elatlı punkt, sháhár."),
    ("el", "atlıq", "Mámleket, xalıq, watan."),
    ("mámleket", "atlıq", "Siyasiy shólkemlesken el."),
    ("respublika", "atlıq", "Mámleketlik basqarıw forması."),
    ("qaraqalpaq", "atlıq", "Qaraqalpaq xalqı hám tili."),
    ("qaraqalpaqstan", "atlıq", "Qaraqalpaqstan Respublikası."),
    ("dúnya", "atlıq", "Álem, jer júzi."),
    ("tárep", "atlıq", "Baǵdar, jaq."),
    ("jaq", "atlıq", "Tárep, baǵdar."),
    ("bólim", "atlıq", "Pútinniń bir bólegi."),
    ("san", "atlıq", "Muǵdar, cifr."),
    ("túr", "atlıq", "Kórinis, tip."),
    ("hal", "atlıq", "Jaǵday, awhal."),
    ("jaǵday", "atlıq", "Shárayat, awhal."),
    ("sebep", "atlıq", "Bir hádiyseniń tiykarı."),
    ("nátiyje", "atlıq", "Is-hárekettiń juwmaǵı."),
    ("maqset", "atlıq", "Aldıǵa qoyılǵan niyet."),
    ("másele", "atlıq", "Sheshiliwi tiyis soraw."),
    ("nızam", "atlıq", "Mámleketlik huqıqıy hújjet."),
    ("huqıq", "atlıq", "Nızam menen qorǵalatuǵın erkinlik."),
    ("aqsha", "atlıq", "Tólem quralı, pul."),
    ("pul", "atlıq", "Aqsha."),
    ("baha", "atlıq", "Qun, nırq."),
    ("tariyx", "atlıq", "Ótken dáwir waqıyaları."),
    ("mádeniyat", "atlıq", "Ruwxıy hám materiallıq baylıqlar jıyındısı."),
    ("ádebiyat", "atlıq", "Kórkem sóz óneri."),
    ("bilim", "atlıq", "Oqıw hám tájiriybe arqalı alınǵan maǵlıwmat."),
    ("muǵallim", "atlıq", "Oqıtıwshı, ustaz."),
    ("oqıwshı", "atlıq", "Mektepte bilim alıwshı."),
    ("student", "atlıq", "Joqarı oqıw ornı tıńlawshısı."),
    ("xızmet", "atlıq", "Jumıs, wazıypa."),
    ("járdem", "atlıq", "Kómek."),
    ("kúsh", "atlıq", "Quwat, ǵayrat."),
    ("dawıs", "atlıq", "Ses, hawaz."),
    ("zat", "atlıq", "Buyım, nárse."),
    ("nárse", "atlıq", "Zat, buyım."),
    ("nan", "atlıq", "Unnan pisirilgen tiykarǵı azıq."),
    ("shay", "atlıq", "Demlep ishiletuǵın ishimlik."),
    ("usıl", "atlıq", "Táriz, metod."),
    ("sadaǵa", "atlıq", "Qurbanlıq, qayır-saqawat."),
    ("jaqsı", "kelbetlik", "Unamlı sapalı, durıs."),
    ("jaman", "kelbetlik", "Unamsız sapalı, nadurıs."),
    ("úlken", "kelbetlik", "Kólemi yamasa jası zor."),
    ("kishi", "kelbetlik", "Kólemi yamasa jası az, kiшкене."),
    ("kishkene", "kelbetlik", "Kishi, jas."),
    ("jańa", "kelbetlik", "Jaqında payda bolǵan."),
    ("eski", "kelbetlik", "Kóp waqıt qollanılǵan, burınǵı."),
    ("jas", "kelbetlik", "Ómiri jańa baslanǵan; kóz jası."),
    ("qárı", "kelbetlik", "Jası úlkeygen."),
    ("uzın", "kelbetlik", "Boyı yamasa aralıǵı uzaq."),
    ("qısqa", "kelbetlik", "Boyı yamasa waqtı kelte."),
    ("keń", "kelbetlik", "Awqımı úlken."),
    ("tar", "kelbetlik", "Keń emes."),
    ("biyik", "kelbetlik", "Joqarı, bálent."),
    ("pás", "kelbetlik", "Tómen."),
    ("qara", "kelbetlik", "Kómir reńindegi."),
    ("qızıl", "kelbetlik", "Qan reńindegi."),
    ("kók", "kelbetlik", "Aspan reńindegi."),
    ("sarı", "kelbetlik", "Altın reńindegi."),
    ("jasıl", "kelbetlik", "Shóp reńindegi."),
    ("taza", "kelbetlik", "Kir emes, pák; jańa."),
    ("ıssı", "kelbetlik", "Jılılıǵı joqarı."),
    ("suwıq", "kelbetlik", "Jılılıǵı tómen, salqın."),
    ("awır", "kelbetlik", "Salmaǵı úlken; qıyın."),
    ("jeńil", "kelbetlik", "Salmaǵı az; ańsat."),
    ("qattı", "kelbetlik", "Jumsaq emes; kúshli."),
    ("jumsaq", "kelbetlik", "Qattı emes."),
    ("tuwrı", "kelbetlik", "Qıysıq emes, durıs."),
    ("durıs", "kelbetlik", "Qátesiz, haqıyqıy."),
    ("qáte", "kelbetlik", "Nadurıs, jańılıs."),
    ("tolıq", "kelbetlik", "Kemis emes, pútin."),
    ("bos", "kelbetlik", "Ishi tolmaǵan; erkin."),
    ("bay", "kelbetlik", "Mal-dúnyası mol."),
    ("uzaq", "kelbetlik", "Qashıq, alıs."),
    ("jaqın", "kelbetlik", "Alıs emes."),
    ("orta", "kelbetlik", " Eki aralıqtaǵı oray."),
    ("tiykarǵı", "kelbetlik", "Baslı, áhmiyetli."),
    ("ulıwma", "kelbetlik", "Barlıǵına ortaq."),
    ("arnawlı", "kelbetlik", "Belgili bir maqsetke arnalǵan."),
    ("belgili", "kelbetlik", "Málim, ataqlı."),
    ("qızıq", "kelbetlik", " Tartımlı, kewilli."),
    ("qıyın", "kelbetlik", "Awır, quramalı."),
    ("ańsat", "kelbetlik", "Jeńil, qıyın emes."),
    ("basqa", "kelbetlik", "Bólek, ózge."),
    ("ózge", "kelbetlik", "Basqa, bóten."),
    ("pútin", "kelbetlik", "Bólinbegen, tolıq."),
    ("ayırım", "kelbetlik", "Geybir, bólek."),
]


def is_red_rgb(rgb_str: str | None) -> bool:
    """Detect red/pink fill (#F8D7DA, #FFC7CE) or red font (#842029, #FF0000)."""
    if not rgb_str or not isinstance(rgb_str, str):
        return False
    s = rgb_str.strip().lstrip("#")
    if len(s) == 8:
        s = s[2:]
    if len(s) != 6:
        return False
    try:
        r = int(s[0:2], 16)
        g = int(s[2:4], 16)
        b = int(s[4:6], 16)
    except ValueError:
        return False
    if (r, g, b) in {(0, 0, 0), (255, 255, 255)}:
        return False
    if s.upper() in {"F8D7DA", "FFC7CE", "842029", "9C0006", "FF0000", "C00000"}:
        return True
    if r >= 120 and r > g + 35 and r > b + 35 and abs(g - b) < 40:
        return True
    return False


def is_red_xlsx_row(row_cells) -> bool:
    for c in row_cells:
        if c.fill and c.fill.fill_type and c.fill.fill_type != "none":
            sc = c.fill.start_color
            if sc and sc.type == "rgb" and is_red_rgb(sc.rgb):
                return True
        if c.font and c.font.color:
            fc = c.font.color
            if fc and fc.type == "rgb" and is_red_rgb(fc.rgb):
                return True
    return False


def is_red_docx_para(para) -> bool:
    for run in para.runs:
        if run.font.color and run.font.color.rgb and is_red_rgb(str(run.font.color.rgb)):
            return True
        if run.font.highlight_color:
            hl = str(run.font.highlight_color).upper()
            if "RED" in hl or "PINK" in hl:
                return True
    return False


def transliterate_cyrillic_to_karakalpak(text: str) -> str:
    """Transliterate any Karakalpak Cyrillic characters into modern Karakalpak Latin."""
    out: list[str] = []
    for ch in text:
        low = ch.lower()
        if low in CYR_TO_KAA_LATIN:
            out.append(CYR_TO_KAA_LATIN[low])
        else:
            out.append(ch)
    return "".join(out)


def normalize_karakalpak(text: str) -> str:
    """Normalize a Karakalpak word or phrase (Latin or Cyrillic) to standard lowercase Latin."""
    if not text:
        return ""
    s = unicodedata.normalize("NFC", str(text)).replace("\xa0", " ").strip()
    s = ROMAN_SUFFIX_RE.sub("", s).strip()

    # Preserve Karakalpak uppercase Í/Ì -> dotless ı before lowercasing
    s = s.replace("Í", "ı").replace("Ì", "ı").replace("I\u0301", "ı")
    s = s.replace("İ", "i")

    # Transliterate any Cyrillic characters cleanly to modern Karakalpak Latin
    if CYRILLIC_DETECT_RE.search(s):
        s = transliterate_cyrillic_to_karakalpak(s)

    s = s.lower()

    # Apostrophe-based Karakalpak Latin -> modern diacritic Latin
    s = re.sub(rf"a{APOSTROPHES}", "á", s)
    s = re.sub(rf"o{APOSTROPHES}", "ó", s)
    s = re.sub(rf"u{APOSTROPHES}", "ú", s)
    s = re.sub(rf"g{APOSTROPHES}", "ǵ", s)
    s = re.sub(rf"n{APOSTROPHES}", "ń", s)
    s = re.sub(rf"i{APOSTROPHES}", "ı", s)

    char_map = {
        "à": "á",
        "ä": "á",
        "â": "á",
        "ò": "ó",
        "ö": "ó",
        "ô": "ó",
        "ù": "ú",
        "ü": "ú",
        "û": "ú",
        "ģ": "ǵ",
        "ğ": "ǵ",
        "ĝ": "ǵ",
        "ñ": "ń",
        "ň": "ń",
        "ì": "ı",
        "í": "ı",
        "î": "ı",
        "–": "-",
        "—": "-",
    }
    for src, dst in char_map.items():
        s = s.replace(src, dst)

    s = re.sub(r"\s*-\s*", "-", s)
    s = re.sub(r"\s+", " ", s).strip(" .,;:!?\"'()[]«»")
    return s


def normalize_pos(raw_pos: str) -> str:
    """Standardize Karakalpak/Uzbek/English POS labels to canonical Karakalpak POS tags."""
    if not raw_pos:
        return "belgisiz"
    upper = str(raw_pos).strip().upper()
    if upper in DB_MORPHEMES_POS_MAP:
        return DB_MORPHEMES_POS_MAP[upper]

    p = normalize_karakalpak(raw_pos).strip(" .,:;")
    first = p.split()[0].strip(" .,:;") if p else ""

    mapping = {
        "atlıq": "atlıq",
        "atliq": "atlıq",
        "at": "atlıq",
        "ot": "atlıq",
        "zatlıq": "atlıq",
        "isim": "atlıq",
        "noun": "atlıq",
        "propn": "atlıq",
        "locn": "atlıq",
        "feyil": "feyil",
        "feyl": "feyil",
        "fel": "feyil",
        "fe'l": "feyil",
        "f": "feyil",
        "fey": "feyil",
        "verb": "feyil",
        "kelbetlik": "kelbetlik",
        "kelbet": "kelbetlik",
        "kel": "kelbetlik",
        "sifat": "kelbetlik",
        "sıpat": "kelbetlik",
        "sıp": "kelbetlik",
        "adjective": "kelbetlik",
        "ráwish": "ráwish",
        "rawish": "ráwish",
        "ravish": "ráwish",
        "ráw": "ráwish",
        "rav": "ráwish",
        "adverb": "ráwish",
        "sanlıq": "sanlıq",
        "sanliq": "sanlıq",
        "san": "sanlıq",
        "son": "sanlıq",
        "numeral": "sanlıq",
        "almasıq": "almasıq",
        "almasiq": "almasıq",
        "alm": "almasıq",
        "olmosh": "almasıq",
        "pronoun": "almasıq",
        "tirkewish": "tirkewish",
        "ko'makchi": "tirkewish",
        "kómekshi": "tirkewish",
        "komekshi": "tirkewish",
        "janapay": "janapay",
        "janlıq": "janapay",
        "yuklama": "janapay",
        "dáneker": "dáneker",
        "daneker": "dáneker",
        "bog'lovchi": "dáneker",
        "boglovchi": "dáneker",
        "shılaw": "shılaw",
        "shilaw": "shılaw",
        "tańlaq": "tańlaq",
        "tanlaq": "tańlaq",
        "úndew": "tańlaq",
        "undew": "tańlaq",
        "undov": "tańlaq",
        "eliklewish": "eliklewish",
        "taqlid": "eliklewish",
        "taq": "eliklewish",
        "modal": "modal",
    }

    if p in mapping:
        return mapping[p]
    if first in mapping:
        return mapping[first]
    if p.startswith(("atlı", "atli")):
        return "atlıq"
    if p.startswith(("fey", "fe'l")):
        return "feyil"
    if p.startswith(("kelb", "sifa")):
        return "kelbetlik"
    if p.startswith(("ráw", "raw", "rav")):
        return "ráwish"
    if p.startswith(("sanl", "son")):
        return "sanlıq"
    if p.startswith(("almas", "olmo")):
        return "almasıq"
    if p.startswith("tirk"):
        return "tirkewish"
    if p.startswith(("janap", "janl")):
        return "janapay"
    if p.startswith(("dánek", "danek")):
        return "dáneker"
    if p.startswith(("tańl", "tanl", "únd", "und")):
        return "tańlaq"
    if p.startswith(("elik", "taql")):
        return "eliklewish"
    if p.startswith(("shıl", "shil")):
        return "shılaw"
    if p.startswith("mod"):
        return "modal"
    return "basqa"


def extract_verb_stem(word: str) -> str:
    """Strip Karakalpak infinitive endings (-ıw, -iw, -w) from a normalized verb."""
    if not word or len(word) < 3:
        return word
    if word in {"edi", "eken", "emes"}:
        return word
    if word.endswith(("ıw", "iw")) and len(word) >= 4:
        base = word[:-2]
        if any(ch in ALL_VOWELS for ch in base):
            return base
        return word[:-1]
    if word.endswith("w") and len(word) >= 3:
        return word[:-1]
    return word


def get_verb_stem_variants(word: str, is_bare_stem: bool = False) -> list[str]:
    if is_bare_stem or word in {"edi", "eken", "emes"}:
        return [word] if word else []
    stems: list[str] = []
    primary = extract_verb_stem(word)
    if primary and primary != word:
        stems.append(primary)
    if word.endswith(("ıw", "iw")) and len(word) >= 4 and not primary.endswith("y"):
        alt = word[:-1]
        if alt not in stems and alt != word:
            stems.append(alt)
    if not stems and word:
        stems.append(word)
    return stems


def _is_header_cell(val: Any) -> bool:
    if pd.isna(val):
        return False
    s = normalize_karakalpak(str(val))
    return s in HEADER_MARKERS or "berdaq atında" in s or "sózler dizimi" in s


def _detect_column_offset(df: pd.DataFrame) -> int:
    if df.shape[1] < 4:
        return 0
    col0 = df.iloc[:15, 0].dropna().astype(str).str.strip().tolist()
    if not col0:
        return 0
    if col0[0].lower() in {"№", "no", "#", "n"}:
        return 1
    numeric_count = sum(1 for x in col0[:10] if re.fullmatch(r"\d+\.?", x))
    if numeric_count >= max(3, len(col0[:10]) // 2):
        return 1
    return 0


def find_root_excel_files(base_dir: Path) -> list[Path]:
    sub = base_dir / "excel_files"
    search_dir = sub if sub.is_dir() else base_dir
    return sorted(
        p
        for p in search_dir.iterdir()
        if p.is_file()
        and p.suffix.lower() in {".xlsx", ".xls"}
        and not p.name.startswith("~$")
    )


def clean_definition(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = unicodedata.normalize("NFC", str(val)).replace("\xa0", " ").strip()
    return re.sub(r"\s+", " ", s)


def _upsert_word(
    store: dict[str, dict[str, Any]],
    word: str,
    pos: str,
    definition: str,
    stem: str | None = None,
) -> None:
    entry: dict[str, Any] = {
        "word": word,
        "pos": pos,
        "definition": definition,
    }
    if stem:
        entry["stem"] = stem

    existing = store.get(word)
    if existing is None:
        store[word] = entry
    else:
        if existing["pos"] in {"belgisiz", "basqa"} and pos not in {"belgisiz", "basqa"}:
            existing["pos"] = pos
        if len(definition) > len(existing.get("definition", "")):
            existing["definition"] = definition
        if stem and "stem" not in existing:
            existing["stem"] = stem


def _register_bare_verb_stem(
    norm_stem: str,
    definition: str,
    words: dict[str, dict[str, Any]],
    verb_stems: dict[str, dict[str, Any]],
) -> None:
    _upsert_word(words, norm_stem, "feyil", definition, stem=norm_stem)
    inf_def = definition
    for inf_cand in (f"{norm_stem}ıw", f"{norm_stem}iw", f"{norm_stem}w"):
        if inf_cand in words and words[inf_cand].get("definition"):
            inf_def = words[inf_cand]["definition"]
            break
    if norm_stem not in verb_stems or len(inf_def) > len(verb_stems[norm_stem].get("definition", "")):
        verb_stems[norm_stem] = {
            "infinitive": norm_stem,
            "pos": "feyil",
            "definition": inf_def,
            "bare_stem": True,
        }


def merge_db_morphemes(
    new_data_dir: Path,
    words: dict[str, dict[str, Any]],
    multiword_lexicon: dict[str, dict[str, Any]],
    verb_stems: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """
    Inspect and merge `new_data/db_morphemes.xlsx` (7 sheets) using `openpyxl`:
      - Skips all red-highlighted rows
      - Skips unannotated raw surface tokens (the 207,567 blank-lemma/blank-POS rows in Лист1)
      - Skips malformed entries (initials with '.', '?', 'ABBR' in lemma, digits)
      - Transliterates valid Cyrillic characters cleanly to Karakalpak Latin
      - Merges clean roots & POS tags into `words`/`multiword_lexicon` and bare verb stems into `verb_stems`.
    """
    fpath = new_data_dir / "db_morphemes.xlsx"
    stats: dict[str, Any] = {
        "sheets_processed": 0,
        "total_rows_scanned": 0,
        "red_rows_skipped": 0,
        "unannotated_surface_rows_skipped": 0,
        "invalid_rows_skipped": 0,
        "clean_lemmas_merged": 0,
        "bare_verb_stems_merged": 0,
    }
    if not fpath.exists():
        return stats

    wb = openpyxl.load_workbook(fpath, data_only=True)
    valid_word_re = re.compile(r"^[a-záǵıńóú]+(?:-[a-záǵıńóú]+)*$")

    for sname in wb.sheetnames:
        ws = wb[sname]
        stats["sheets_processed"] += 1
        # Note: sheets 'LOCN' and 'ADJECTIVE' have data starting right on row 1!
        has_header = sname not in {"LOCN", "ADJECTIVE"}

        for r_idx, row in enumerate(ws.iter_rows(values_only=False), start=1):
            if r_idx == 1 and has_header:
                continue
            vals = [c.value for c in row]
            if not any(v is not None and str(v).strip() != "" for v in vals):
                continue
            stats["total_rows_scanned"] += 1

            # Rule 1: Strictly skip red-highlighted rows
            if is_red_xlsx_row(row):
                stats["red_rows_skipped"] += 1
                continue

            c0 = str(vals[0]).replace("\xa0", " ").strip() if len(vals) > 0 and vals[0] is not None else ""
            c1 = str(vals[1]).replace("\xa0", " ").strip() if len(vals) > 1 and vals[1] is not None else ""
            c2 = str(vals[2]).replace("\xa0", " ").strip() if len(vals) > 2 and vals[2] is not None else ""
            c3 = str(vals[3]).replace("\xa0", " ").strip() if len(vals) > 3 and vals[3] is not None else ""

            raw_lemma = ""
            raw_pos = ""
            raw_def = ""

            if sname == "Лист1":
                if not c1 and not c2:
                    stats["unannotated_surface_rows_skipped"] += 1
                    continue
                if c1 in {"?", "ABBR", "ABBR_N"}:
                    if c1 in {"ABBR", "ABBR_N"} and c0 and "." not in c0 and c0.isalpha():
                        raw_lemma = c0
                        raw_pos = "ABBR"
                        raw_def = c3
                    else:
                        stats["invalid_rows_skipped"] += 1
                        continue
                elif c1:
                    raw_lemma = c1
                    raw_pos = c2 or "NOUN"
                    raw_def = c3
                else:
                    # No lemma, has POS (mostly PROPN like 'A.Abdiev' or 'Ábdievtiń')
                    # Skip abbreviated initials with dots or obviously inflected surnames
                    if "." in c0 or c0.lower().endswith(("tiń", "tıń", "niń", "nıń", "dıń", "diń")):
                        stats["invalid_rows_skipped"] += 1
                        continue
                    raw_lemma = c0
                    raw_pos = c2
                    raw_def = c3
            elif sname == "NOUN_LOCATION":
                raw_lemma = c0
                raw_pos = "LOCN"
                raw_def = "Jer-suw ataması"
            elif sname == "PROPER NOUN":
                cand = c1 if c1 else c0
                if "." in cand:
                    stats["invalid_rows_skipped"] += 1
                    continue
                raw_lemma = cand
                raw_pos = c2 or "PROPN"
            elif sname == "ADVERB":
                raw_lemma = c1 if c1 else c0
                raw_pos = c2 or "ADVERB"
            elif sname == "LOCN":
                raw_lemma = c1 if c1 else c0
                raw_pos = c2 or "LOCN"
                raw_def = c3 or "Jer-suw ataması"
            elif sname == "ADJECTIVE":
                raw_lemma = c1 if c1 else PAREN_RE.sub("", c0).strip()
                raw_pos = c2 or "ADJECTIVE"
            elif sname == "NOUN":
                raw_lemma = c1 if c1 else c0
                raw_pos = c2 or "NOUN"

            # Extract any inline parenthetical gloss before normalizing
            pm = PAREN_RE.search(raw_lemma)
            if pm:
                if not raw_def:
                    raw_def = clean_definition(pm.group(1))
                raw_lemma = PAREN_RE.sub("", raw_lemma).strip()

            norm_lemma = normalize_karakalpak(raw_lemma)
            if not norm_lemma or len(norm_lemma) < 2 or len(norm_lemma) > 55:
                stats["invalid_rows_skipped"] += 1
                continue
            if any(ch.isdigit() for ch in norm_lemma) or "." in norm_lemma:
                stats["invalid_rows_skipped"] += 1
                continue

            pos = DB_MORPHEMES_POS_MAP.get(raw_pos.upper(), normalize_pos(raw_pos))
            defn = clean_definition(raw_def)
            if not defn and raw_pos.upper() in {"LOCN", "NOUN_LOCATION"}:
                defn = "Jer-suw ataması"
            elif not defn and raw_pos.upper() in {"PROPN", "PROPN_R"}:
                defn = "Menshikli at"

            if " " in norm_lemma:
                if all(valid_word_re.match(part) for part in norm_lemma.split()):
                    _upsert_word(multiword_lexicon, norm_lemma, pos, defn)
                    stats["clean_lemmas_merged"] += 1
                else:
                    stats["invalid_rows_skipped"] += 1
                continue

            if not valid_word_re.match(norm_lemma):
                stats["invalid_rows_skipped"] += 1
                continue

            if pos == "feyil":
                # Skip un-lemmatized passive participle forms like 'afrikalastırılǵan'
                if c0.lower() == norm_lemma and norm_lemma.endswith(("ǵan", "gen", "qan", "ken")) and len(norm_lemma) > 7:
                    stats["invalid_rows_skipped"] += 1
                    continue
                stem = extract_verb_stem(norm_lemma) if norm_lemma.endswith(("ıw", "iw")) else norm_lemma
                _register_bare_verb_stem(stem, defn, words, verb_stems)
                stats["bare_verb_stems_merged"] += 1
            else:
                _upsert_word(words, norm_lemma, pos, defn)

            stats["clean_lemmas_merged"] += 1

    return stats


def merge_core_lexicon(
    words: dict[str, dict[str, Any]],
    verb_stems: dict[str, dict[str, Any]],
) -> int:
    """Merge the curated high-frequency Karakalpak closed-class and core vocabulary."""
    merged = 0
    for raw_w, pos, defn in CORE_KARAKALPAK_LEXICON:
        norm = normalize_karakalpak(raw_w)
        if not norm:
            continue
        if pos == "feyil":
            if norm in {"edi", "eken", "emes"}:
                _register_bare_verb_stem(norm, defn, words, verb_stems)
            else:
                stem = extract_verb_stem(norm)
                _upsert_word(words, norm, "feyil", defn, stem=stem)
                for st in get_verb_stem_variants(norm, is_bare_stem=False):
                    if st and (st not in verb_stems or not verb_stems[st].get("definition")):
                        verb_stems[st] = {
                            "infinitive": norm,
                            "pos": "feyil",
                            "definition": defn,
                        }
                # Also allow bare 1-2 char verb stem `de`, `je`, `et`, `al` to be found directly
                if stem and len(stem) >= 2 and stem not in verb_stems:
                    verb_stems[stem] = {
                        "infinitive": norm,
                        "pos": "feyil",
                        "definition": defn,
                    }
        else:
            _upsert_word(words, norm, pos, defn)
        merged += 1
    return merged


def merge_docx_lexicons(
    new_data_dir: Path,
    words: dict[str, dict[str, Any]],
    multiword_lexicon: dict[str, dict[str, Any]],
    verb_stems: dict[str, dict[str, Any]],
) -> dict[str, int]:
    """Parse and clean the 10 lexicon `.docx` files from `new_data/`."""
    stats = {
        "docx_files": 0,
        "red_skipped": 0,
        "headers_skipped": 0,
        "single_added_or_merged": 0,
        "multiword_added": 0,
        "bare_verb_stems": 0,
        "toponyms_parsed": 0,
    }
    if not new_data_dir.is_dir():
        return stats

    for fname, pos in DOCX_LEXICON_MAP.items():
        fpath = new_data_dir / fname
        if not fpath.exists():
            continue
        doc = docx.Document(fpath)
        stats["docx_files"] += 1
        is_toponym = fname == "QQ Jer-suw atamaları.docx"
        is_bare_verb = fname == "Feyil.docx"

        for para in doc.paragraphs:
            raw_txt = para.text.strip()
            if not raw_txt:
                continue
            if is_red_docx_para(para):
                stats["red_skipped"] += 1
                continue
            if raw_txt.endswith(":"):
                stats["headers_skipped"] += 1
                continue
            if is_toponym and (
                (len(raw_txt) <= 2 and raw_txt.isupper())
                or "ORFOGRAFIYAL" in raw_txt.upper()
            ):
                stats["headers_skipped"] += 1
                continue

            definition = ""
            paren_match = PAREN_RE.search(raw_txt)
            if paren_match:
                gloss = clean_definition(paren_match.group(1))
                raw_txt = PAREN_RE.sub("", raw_txt).strip()
                if is_toponym:
                    definition = f"Jer-suw ataması ({gloss})"
                    stats["toponyms_parsed"] += 1
                else:
                    definition = gloss
            elif is_toponym:
                definition = "Jer-suw ataması"
                stats["toponyms_parsed"] += 1

            norm = normalize_karakalpak(raw_txt)
            if not norm or norm.isdigit():
                continue

            if " " in norm:
                _upsert_word(multiword_lexicon, norm, pos, definition)
                stats["multiword_added"] += 1
            else:
                if is_bare_verb:
                    _register_bare_verb_stem(norm, definition, words, verb_stems)
                    stats["bare_verb_stems"] += 1
                else:
                    _upsert_word(words, norm, pos, definition)
                stats["single_added_or_merged"] += 1

    return stats


# --- CSE TAG -> KARAKALPAK GRAMMATICAL LABEL ---

def cse_tags_to_karakalpak(tags_raw: str, cls: str) -> str:
    tags = set(re.findall(r"<([^>]+)>", tags_raw))
    if not tags:
        return "Qosımta"

    person = ""
    if "p1" in tags:
        person = "I bet"
    elif "p2" in tags:
        person = "II bet"
    elif "p3" in tags:
        person = "III bet"

    number = ""
    if "sg" in tags:
        number = "birlik"
    elif "pl" in tags and ("pos" in tags or "per" in tags or "pst" in tags or "pt" in tags or "mı" in tags):
        number = "kóplik"

    if "frm" in tags and person == "II bet":
        person = "II bet, sıpayı"

    qual = ", ".join(x for x in (person, number) if x)
    qual_str = f" ({qual})" if qual else ""

    if tags == {"pl"}:
        return "Kóplik qosımtası"
    if "pos" in tags:
        return f"Tartım qosımtası{qual_str}"
    if "gen" in tags:
        return "Iyelik sepligi"
    if "dat" in tags:
        return "Barıs sepligi"
    if "acc" in tags:
        return "Tabıs sepligi"
    if "loc" in tags:
        return "Orın sepligi"
    if "abl" in tags:
        return "Shıǵıs sepligi"

    if "vc" in tags:
        return "Ózgelik dáreje qosımtası"
    if "vpass" in tags:
        return "Irıqsız dáreje qosımtası"
    if "vref" in tags:
        return "Ózlik dáreje qosımtası"
    if "vj" in tags:
        return "Ortaqlıq dáreje qosımtası"

    if "neg" in tags:
        return "Bolımsızlıq qosımtası"

    if "mc" in tags:
        return "Shárt meyil qosımtası"
    if "md" in tags:
        return "Qálew meyil qosımtası"
    if "mı" in tags:
        return f"Buyrıq-tilek meyil qosımtası{qual_str}"

    if "pp" in tags:
        return "Kelbetlik feyil qosımtası"
    if "va" in tags:
        return "Hal feyil qosımtası"
    if "cprt" in tags:
        return "Házirgi shaq qosımtası"
    if "pst" in tags or "pt" in tags:
        return f"Anıq ótken shaq qosımtası{qual_str}"
    if "ppt" in tags:
        return "Burınǵı ótken shaq qosımtası"
    if "apt" in tags:
        return "Awıspalı ótken shaq qosımtası"
    if "prt" in tags or "tpt" in tags:
        return "Házirgi-keler shaq qosımtası"
    if "aft" in tags or "ft" in tags:
        return "Boljal keler shaq qosımtası"
    if "tft" in tags:
        return "Keler shaq qosımtası"
    if "ıft" in tags:
        return "Maqset keler shaq qosımtası"

    if "per" in tags:
        return f"Betlik qosımtası{qual_str}"
    if "post" in tags:
        return "Tirkewish"

    return f"Qosımta ({tags_raw})"


def parse_cse_description(desc: str, cls: str) -> list[dict[str, str]]:
    morphemes: list[dict[str, str]] = []
    for part in desc.split("*")[1:]:
        if not part:
            continue
        if "<" in part:
            idx = part.index("<")
            raw_surf = part[:idx]
            surf = raw_surf.strip()
            raw_tags = part[idx:].strip()
        else:
            raw_surf = part
            surf = part.strip()
            raw_tags = ""
        if not surf:
            continue
        label = cse_tags_to_karakalpak(raw_tags, cls)
        prefix = "" if raw_surf.startswith(" ") or raw_tags == "<post>" else "-"
        morphemes.append({
            "text": f"{prefix}{surf}",
            "surface": surf,
            "tag": label,
            "cse_tags": raw_tags,
        })
    return morphemes


def detect_affix_harmony(affix: str) -> str:
    s = affix.strip().lstrip("-")
    if not s:
        return "any"
    if s.startswith("etuǵın"):
        return "front"
    if s.startswith("atuǵın"):
        return "back"
    if s.startswith("ytuǵın"):
        return "any"
    for ch in s:
        if ch in BACK_VOWELS:
            return "back"
        if ch in FRONT_VOWELS:
            return "front"
    return "any"


def build_cse_suffix_rules(new_data_dir: Path, out_path: Path) -> dict[str, Any]:
    cse_file = new_data_dir / "Qaraqalpaq_CSE_TABLE_FINAL (2).xlsx"
    if not cse_file.exists():
        return {}

    wb = openpyxl.load_workbook(cse_file, data_only=True)
    ws = wb["CSE FINAL"]

    single_token_rules: dict[str, list[dict[str, Any]]] = {}
    analytic_rules: list[dict[str, Any]] = []
    seen_single: set[tuple[str, str, str]] = set()
    seen_analytic: set[tuple[str, str, str]] = set()

    total_rows = 0
    red_excluded = 0
    single_count = 0
    analytic_count = 0

    for r_idx, row in enumerate(ws.iter_rows(values_only=False), start=1):
        if r_idx == 1:
            continue
        ending_raw = str(row[0].value or "").strip()
        desc = str(row[1].value or "").strip()
        cls = str(row[3].value or "").strip()
        pattern = str(row[6].value or "").strip()
        flags = str(row[7].value or "").strip()
        formal_chk = str(row[9].value or "").strip()

        if not ending_raw or not desc:
            continue
        total_rows += 1

        if is_red_xlsx_row(row):
            red_excluded += 1
            continue
        if formal_chk and formal_chk.upper() != "PASS":
            continue

        ending = normalize_karakalpak(ending_raw)
        morphemes = parse_cse_description(desc, cls)
        if not morphemes:
            continue

        harmony = detect_affix_harmony(morphemes[0]["surface"])
        vowel_initial = bool(ending) and ending[0] in ALL_VOWELS

        if " " not in ending:
            dedup_key = (ending, cls, "|".join(f"{m['text']}:{m['tag']}" for m in morphemes))
            if dedup_key in seen_single:
                continue
            seen_single.add(dedup_key)
            single_count += 1
            single_token_rules.setdefault(ending, []).append({
                "ending": ending,
                "class": cls,
                "pattern": pattern,
                "harmony": harmony,
                "vowel_initial": vowel_initial,
                "morphemes": [{"text": m["text"], "tag": m["tag"]} for m in morphemes],
                "cse_description": desc,
                "flags": flags,
            })
        else:
            parts = ending.split(" ", 1)
            first_ending = parts[0].strip()
            aux_token = parts[1].strip()
            dedup_key = (ending, cls, "|".join(f"{m['text']}:{m['tag']}" for m in morphemes))
            if dedup_key in seen_analytic:
                continue
            seen_analytic.add(dedup_key)
            analytic_count += 1
            analytic_rules.append({
                "ending": ending,
                "first_ending": first_ending,
                "aux_token": aux_token,
                "class": cls,
                "pattern": pattern,
                "harmony": harmony,
                "vowel_initial": bool(first_ending) and first_ending[0] in ALL_VOWELS,
                "morphemes": [{"text": m["text"], "tag": m["tag"]} for m in morphemes],
                "cse_description": desc,
            })

    payload = {
        "meta": {
            "source": "Qaraqalpaq_CSE_TABLE_FINAL (2).xlsx::CSE FINAL",
            "total_sheet_rows": total_rows,
            "red_rows_excluded": red_excluded,
            "unique_single_endings": len(single_token_rules),
            "single_rule_analyses": single_count,
            "analytic_rule_analyses": analytic_count,
        },
        "single_token_rules": single_token_rules,
        "analytic_rules": analytic_rules,
    }

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload["meta"]


def build_derivational_affixes(new_data_dir: Path, out_path: Path) -> dict[str, Any]:
    excluded_typos = {"ira", "ıre", "ırey"}
    explicit_fixes = {
        "Indı": "ındı",
        "Ińqı": "ıńqı",
        "indı": "ındı",
        "ińqı": "ıńqı",
    }

    affixes: dict[tuple[str, str], dict[str, Any]] = {}
    stats = Counter()

    def register_affix(raw_form: str, target_pos: str, desc: str, source: str) -> None:
        s = raw_form.strip()
        if not s:
            return
        s = re.sub(r"\s+affiksi\b", "", s, flags=re.IGNORECASE).strip()
        s = s.lstrip("-").strip()
        s = s.replace("+", "")
        if s in explicit_fixes:
            s = explicit_fixes[s]
            stats["explicit_fixes_applied"] += 1
        s = normalize_karakalpak(s).lstrip("-")
        if not s or s in excluded_typos:
            if s in excluded_typos:
                stats["disharmonic_typos_excluded"] += 1
            return
        if " " in s:
            return

        tag_map = {
            "atlıq": "Sóz jasawshı qosımta (atlıq jasawshı)",
            "kelbetlik": "Sóz jasawshı qosımta (kelbetlik jasawshı)",
            "feyil": "Sóz jasawshı qosımta (feyil jasawshı)",
        }
        key = (s, target_pos)
        harmony = detect_affix_harmony(s)
        vowel_initial = s[0] in ALL_VOWELS
        clean_desc = clean_definition(desc)

        if key not in affixes:
            affixes[key] = {
                "affix": s,
                "text": f"-{s}",
                "target_pos": target_pos,
                "tag": tag_map.get(target_pos, "Sóz jasawshı qosımta"),
                "harmony": harmony,
                "vowel_initial": vowel_initial,
                "description": clean_desc,
                "source": source,
            }
            stats[f"unique_{target_pos}"] += 1
        elif len(clean_desc) > len(affixes[key]["description"]):
            affixes[key]["description"] = clean_desc

    affix_xlsx = new_data_dir / "affix_data.xlsx"
    if affix_xlsx.exists():
        wb = openpyxl.load_workbook(affix_xlsx, data_only=True)
        ws1 = wb["Kelbetlik jasawshı affiksler"]
        for r_idx, row in enumerate(ws1.iter_rows(values_only=False), start=1):
            if r_idx == 1 or is_red_xlsx_row(row):
                continue
            row_id = row[0].value
            raw_aff = str(row[1].value).strip() if row[1].value is not None else ""
            info = str(row[5].value).strip() if len(row) > 5 and row[5].value is not None else ""
            if not raw_aff:
                stats["empty_rows_dropped"] += 1
                continue
            has_blue = any(
                c.fill and c.fill.fill_type and c.fill.start_color and c.fill.start_color.rgb == "FFDEEAF6"
                for c in row
            )
            is_noun_id = isinstance(row_id, (int, float)) and 87 <= int(row_id) <= 132
            if has_blue or is_noun_id:
                target_pos = "atlıq"
                stats["reclassified_blue_noun_rows"] += 1
            else:
                target_pos = "kelbetlik"
            register_affix(raw_aff, target_pos, info, "affix_data.xlsx")

        ws2 = wb["Feyil jasawshı affikler"]
        hdr2 = [str(c.value or "").strip() for c in next(ws2.iter_rows(min_row=1, max_row=1))]
        for r_idx, row in enumerate(ws2.iter_rows(min_row=2, values_only=False), start=2):
            if is_red_xlsx_row(row):
                continue
            for c_idx in range(min(3, len(row))):
                val = str(row[c_idx].value).strip() if row[c_idx].value is not None else ""
                if val:
                    register_affix(val, "feyil", hdr2[c_idx], "affix_data.xlsx")

    noun_aff_doc = new_data_dir / "Atlıq_jasawshı_qosımtalar_dizimi.docx"
    if noun_aff_doc.exists():
        doc = docx.Document(noun_aff_doc)
        for table in doc.tables:
            for row in table.rows[1:]:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                non_empty = [x for x in cells if x]
                if not non_empty or (len(non_empty) >= 2 and len(set(non_empty)) == 1):
                    continue
                aff_cell = cells[1] if len(cells) > 1 else cells[0]
                desc_cell = cells[2] if len(cells) > 2 else ""
                cleaned_cell = re.sub(r"\s+affiksi\b", "", aff_cell, flags=re.IGNORECASE)
                for item in re.split(r"[,/]", cleaned_cell):
                    if item.strip():
                        register_affix(item.strip(), "atlıq", desc_cell, noun_aff_doc.name)

    adj_aff_doc = new_data_dir / "Kelbetlik jasawshı qosımtalar.docx"
    if adj_aff_doc.exists():
        doc = docx.Document(adj_aff_doc)
        current_section = "Kelbetlik jasawshı qosımta"
        for para in doc.paragraphs:
            t = para.text.strip()
            if not t or is_red_docx_para(para):
                continue
            if t.endswith(":"):
                current_section = t.rstrip(":")
                continue
            register_affix(t, "kelbetlik", current_section, adj_aff_doc.name)

    verb_aff_doc = new_data_dir / "Feyil jasawshı affiksler.docx"
    if verb_aff_doc.exists():
        doc = docx.Document(verb_aff_doc)
        for table in doc.tables:
            for row in table.rows[1:]:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                non_empty = [x for x in cells if x]
                if not non_empty or (len(non_empty) >= 2 and len(set(non_empty)) == 1):
                    continue
                aff_cell = cells[1] if len(cells) > 1 else cells[0]
                desc_cell = cells[2] if len(cells) > 2 else ""
                for item in re.split(r"[,/]", aff_cell):
                    if item.strip():
                        register_affix(item.strip(), "feyil", desc_cell, verb_aff_doc.name)

    sorted_list = sorted(affixes.values(), key=lambda x: (-len(x["affix"]), x["affix"], x["target_pos"]))
    payload = {
        "meta": {
            "total_derivational_affixes": len(sorted_list),
            "by_target_pos": {
                "atlıq": sum(1 for x in sorted_list if x["target_pos"] == "atlıq"),
                "kelbetlik": sum(1 for x in sorted_list if x["target_pos"] == "kelbetlik"),
                "feyil": sum(1 for x in sorted_list if x["target_pos"] == "feyil"),
            },
            "cleanup_stats": dict(stats),
        },
        "affixes": sorted_list,
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload["meta"]


def build_lexicon(base_dir: Path | None = None) -> dict[str, Any]:
    base_dir = base_dir or Path(__file__).resolve().parent
    excel_files = find_root_excel_files(base_dir)
    new_data_dir = base_dir / "new_data"
    data_dir = base_dir / "data"
    data_dir.mkdir(parents=True, exist_ok=True)

    words: dict[str, dict[str, Any]] = {}
    multiword_lexicon: dict[str, dict[str, Any]] = {}
    verb_stems: dict[str, dict[str, Any]] = {}
    files_processed = 0
    sheets_processed = 0
    rows_read = 0
    red_excel_skipped = 0

    # 1. Process original 25 Excel dictionary files
    for xlsx_path in excel_files:
        red_row_indices: dict[str, set[int]] = {}
        if xlsx_path.suffix.lower() == ".xlsx":
            try:
                wb = openpyxl.load_workbook(xlsx_path, data_only=True)
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    reds = {
                        idx - 1
                        for idx, row in enumerate(ws.iter_rows(values_only=False), start=1)
                        if is_red_xlsx_row(row)
                    }
                    if reds:
                        red_row_indices[sname] = reds
            except Exception:
                pass

        try:
            sheets = pd.read_excel(xlsx_path, sheet_name=None, header=None)
        except Exception as exc:
            print(f"[WARN] Skipping {xlsx_path.name}: {exc}")
            continue

        files_processed += 1
        for sheet_name, df in sheets.items():
            if df is None or df.empty or df.shape[1] < 2:
                continue
            red_set = red_row_indices.get(sheet_name, set())
            sheets_processed += 1
            offset = _detect_column_offset(df)
            col_word = offset
            col_pos = offset + 1
            col_def = offset + 2 if df.shape[1] > offset + 2 else None

            for idx in range(len(df)):
                if idx in red_set:
                    red_excel_skipped += 1
                    continue
                raw_word = df.iat[idx, col_word]
                raw_pos = df.iat[idx, col_pos]
                raw_def = df.iat[idx, col_def] if col_def is not None else ""

                if pd.isna(raw_word):
                    continue
                if _is_header_cell(raw_word) or _is_header_cell(raw_pos):
                    continue

                norm_word = normalize_karakalpak(str(raw_word))
                if not norm_word or len(norm_word) > 60 or norm_word.isdigit():
                    continue

                pos = normalize_pos("" if pd.isna(raw_pos) else str(raw_pos))
                definition = clean_definition(raw_def)
                rows_read += 1

                if " " in norm_word:
                    _upsert_word(multiword_lexicon, norm_word, pos, definition)
                else:
                    stem = extract_verb_stem(norm_word) if pos == "feyil" else None
                    _upsert_word(words, norm_word, pos, definition, stem=stem)

    # Populate verb_stems from infinitive verbs
    for norm_word, entry in words.items():
        if entry["pos"] == "feyil":
            for stem in get_verb_stem_variants(norm_word, is_bare_stem=False):
                if len(stem) < 2:
                    continue
                if stem not in verb_stems or len(entry.get("definition", "")) > len(
                    verb_stems[stem].get("definition", "")
                ):
                    verb_stems[stem] = {
                        "infinitive": norm_word,
                        "pos": "feyil",
                        "definition": entry.get("definition", ""),
                    }

    # 2. Merge clean `.docx` lexicons from `new_data/`
    docx_stats = merge_docx_lexicons(new_data_dir, words, multiword_lexicon, verb_stems)

    # 3. Merge `new_data/db_morphemes.xlsx`
    db_morph_stats = merge_db_morphemes(new_data_dir, words, multiword_lexicon, verb_stems)

    # 4. Merge curated high-frequency Karakalpak closed-class & core lexicon
    core_merged = merge_core_lexicon(words, verb_stems)

    # Compute POS breakdown
    pos_counts: dict[str, int] = {}
    for entry in words.values():
        p = entry["pos"]
        pos_counts[p] = pos_counts.get(p, 0) + 1
    pos_counts = dict(sorted(pos_counts.items(), key=lambda kv: (-kv[1], kv[0])))

    multiword_pos_counts: dict[str, int] = {}
    for entry in multiword_lexicon.values():
        p = entry["pos"]
        multiword_pos_counts[p] = multiword_pos_counts.get(p, 0) + 1

    # 5. Build CSE suffix_rules.json and derivational_affixes.json
    cse_meta = build_cse_suffix_rules(new_data_dir, data_dir / "suffix_rules.json")
    deriv_meta = build_derivational_affixes(new_data_dir, data_dir / "derivational_affixes.json")

    output = {
        "meta": {
            "total_words": len(words),
            "total_multiword": len(multiword_lexicon),
            "total_verb_stems": len(verb_stems),
            "excel_files_processed": files_processed,
            "docx_files_processed": docx_stats["docx_files"],
            "db_morphemes_stats": db_morph_stats,
            "core_lexicon_entries": core_merged,
            "red_entries_excluded_in_lexicon": (
                red_excel_skipped + docx_stats["red_skipped"] + db_morph_stats["red_rows_skipped"]
            ),
            "pos_counts": pos_counts,
            "multiword_pos_counts": multiword_pos_counts,
            "docx_merge_stats": docx_stats,
        },
        "words": words,
        "verb_stems": verb_stems,
        "multiword_lexicon": multiword_lexicon,
    }

    out_path = data_dir / "dictionary.json"
    out_path.write_text(json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8")

    print("=== 1. DICTIONARY STATS (data/dictionary.json) ===")
    print(f"  Single/hyphenated words : {len(words):,}")
    print(f"  Multi-word lexicon items: {len(multiword_lexicon):,}")
    print(f"  Verb stems indexed      : {len(verb_stems):,}")
    print(f"  Core lexicon entries    : {core_merged:,}")
    print(f"  db_morphemes.xlsx stats : {db_morph_stats}")
    print(f"  POS breakdown           : {pos_counts}")
    print("\n=== 2. CSE SUFFIX RULES (data/suffix_rules.json) ===")
    print(f"  {cse_meta}")
    print("\n=== 3. DERIVATIONAL AFFIXES (data/derivational_affixes.json) ===")
    print(f"  {deriv_meta}")
    return output


if __name__ == "__main__":
    build_lexicon()

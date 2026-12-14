"""
DMV Lab — corpus preparation (design v2.1, section 6.1; build plan step 3).

Once per country (and run): inventory the source files, make citation PDFs, split Nexis exports into articles
and OCHA compilations into reports, remove duplicates, cut page windows, assign documents to EM-DAT events,
build the search index, and write the 00_ records plus a workbook for RAs to spot-check the assignment.

    corpus = prepare_corpus(storage, settings, events, run)      # writes <run>/_country/00_*
    corpus = Corpus.load(storage, run)                            # later steps: page texts, windows, search
    corpus.search("evacuation shelters", disno="1988-0242-BGD")

Nothing here calls an LLM. Unclear cases are flagged for people instead.
"""
from __future__ import annotations

import datetime
import io
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import unicodedata
import zlib
from collections import Counter, defaultdict
from typing import Any, Dict, Iterable, List, Optional, Tuple

from dmv_agentic import (EventTable, RunRecords, Settings, base_name, document_id, fold, json_bytes, make_file_keys,
                         month_number, norm_for_match, parent_name, read_json, sha256_bytes, utc_now, write_json)

PREP_VERSION = "2026.12.12"     # records format / rules version (written into every record)
SPLIT_VERSION = "2026.12.12"    # bump only when reading, splitting or layout change: cached files are then read again

SOURCE_EXT = (".docx", ".doc", ".pdf", ".rtf", ".odt", ".txt")
MONTH_RE = (r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|"
            r"sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)")
# month names in other languages seen in Nexis exports (German, French, Spanish), for article dates only
FOREIGN_MONTHS = {"januar": 1, "februar": 2, "märz": 3, "maerz": 3, "mai": 5, "juni": 6, "juli": 7, "oktober": 10,
                  "dezember": 12, "janvier": 1, "février": 2, "fevrier": 2, "mars": 3, "avril": 4, "juin": 6,
                  "juillet": 7, "août": 8, "aout": 8, "septembre": 9, "octobre": 10, "novembre": 11, "décembre": 12,
                  "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7, "agosto": 8,
                  "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12,
                  "januari": 1, "februari": 2, "maart": 3, "mei": 5, "augustus": 8,          # Dutch
                  "gennaio": 1, "febbraio": 2, "aprile": 4, "maggio": 5, "giugno": 6, "luglio": 7,
                  "settembre": 9, "ottobre": 10, "dicembre": 12,                                 # Italian
                  "janeiro": 1, "fevereiro": 2, "março": 3, "marco": 3, "maio": 5, "junho": 6, "julho": 7,
                  "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12}                  # Portuguese
_ANY_MONTH_RE = MONTH_RE[:-1] + "|" + "|".join(sorted(FOREIGN_MONTHS, key=len, reverse=True)) + ")"
_WEEKDAYS = (r"(?:monday|tuesday|wednesday|thursday|friday|saturday|sunday|mon|tue|tues|wed|thu|thur|thurs|fri|sat|sun|"
             r"montag|dienstag|mittwoch|donnerstag|freitag|samstag|sonntag|lundi|mardi|mercredi|jeudi|vendredi|"
             r"samedi|dimanche|lunes|martes|miércoles|jueves|viernes|sábado|domingo|maandag|dinsdag|woensdag|"
             r"donderdag|vrijdag|zaterdag|zondag|lunedì|martedì|mercoledì|giovedì|venerdì|sabato|domenica|"
             r"segunda-feira|terça-feira|quarta-feira|quinta-feira|sexta-feira)")


# ═════════════════════════════════════════════════════════════════════════════
# 1. Reading files into blocks (paragraphs and table rows, in document order)
# ═════════════════════════════════════════════════════════════════════════════

_INVISIBLE = dict.fromkeys(map(ord, "​‌‍⁠﻿­"), None)


def clean_text(s: str) -> str:
    """Drop invisible characters, fold odd spaces/tabs to one space; keep line breaks, dashes and quotes."""
    s = unicodedata.normalize("NFC", s).translate(_INVISIBLE)
    s = re.sub(r"[ \t  -   　]+", " ", s)
    return "\n".join(line.strip() for line in s.split("\n")).strip()


def read_docx_blocks(data: bytes) -> List[dict]:
    """Word file -> [{"text", "bold", "kind": "p"|"table"}] in body order (tables, content controls, hyperlinks
    and tracked insertions included; tracked deletions left out)."""
    from docx import Document
    from docx.oxml.ns import qn
    W = {n: qn(f"w:{n}") for n in ("p", "tbl", "tr", "tc", "sdt", "sdtContent", "r", "t", "tab", "br", "cr",
                                   "noBreakHyphen", "rPr", "b", "val")}
    doc = Document(io.BytesIO(data))

    def runs(p):
        for r in p.iter(W["r"]):
            text = []
            for ch in r:
                if ch.tag == W["t"]:
                    text.append(ch.text or "")
                elif ch.tag == W["tab"]:
                    text.append("\t")
                elif ch.tag in (W["br"], W["cr"]):
                    text.append("\n")
                elif ch.tag == W["noBreakHyphen"]:
                    text.append("-")
            yield r, "".join(text)

    def is_bold(r):
        rpr = r.find(W["rPr"])
        b = rpr.find(W["b"]) if rpr is not None else None
        return b is not None and b.get(W["val"]) not in ("0", "false", "off")

    def walk(parent):
        for el in parent.iterchildren():
            if el.tag in (W["p"], W["tbl"]):
                yield el
            elif el.tag == W["sdt"]:
                content = el.find(W["sdtContent"])
                if content is not None:
                    yield from walk(content)

    out = []
    for el in walk(doc.element.body):
        if el.tag == W["tbl"]:
            for tr in el.iter(W["tr"]):
                cells = [clean_text(" ".join("".join(t for _, t in runs(p)) for p in tc.iter(W["p"])))
                         for tc in tr.iterchildren(W["tc"])]
                cells = [c for i, c in enumerate(cells) if c and (i == 0 or c != cells[i - 1])]
                if cells:
                    out.append({"text": " | ".join(cells), "bold": False, "kind": "table"})
            continue
        rs = list(runs(el))
        text = clean_text("".join(t for _, t in rs))
        if text:
            bold = all(is_bold(r) for r, t in rs if t.strip())
            out.append({"text": text, "bold": bold, "kind": "p"})
    return out


def read_pdf_pages(data: bytes, ocr: bool = True) -> Tuple[List[str], str, List[str]]:
    """PDF -> (text of each page, how read, warnings). Pages without a text layer are OCR'd if possible."""
    import pypdfium2 as pdfium
    pdf = pdfium.PdfDocument(data)
    pages, ocr_pages, warnings = [], [], []
    can_ocr = ocr and shutil.which("tesseract") is not None
    for i in range(len(pdf)):
        page = pdf[i]
        text = page.get_textpage().get_text_range().replace("\r\n", "\n").replace("\r", "\n")
        if len(re.sub(r"\s", "", text)) < 20:
            if can_ocr:
                import pytesseract
                img = page.render(scale=300 / 72).to_pil()
                text = pytesseract.image_to_string(img)
                ocr_pages.append(i + 1)
            elif ocr:
                warnings.append(f"page {i + 1} has no text layer and tesseract is not installed (no OCR)")
        pages.append(clean_text(text))
    how = "PDF text" if not ocr_pages else (
        "OCR" if len(ocr_pages) == len(pages) else f"PDF text + OCR on pages {ocr_pages[:20]}")
    return pages, how, warnings


def convert_with_libreoffice(data: bytes, ext: str, to: str = "docx") -> Optional[bytes]:
    """Old Word (.doc), .rtf, .odt -> .docx with LibreOffice, if installed. None if not possible."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return None
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, f"in{ext}")
        with open(src, "wb") as f:
            f.write(data)
        subprocess.run([exe, "--headless", "--convert-to", to, "--outdir", tmp, src],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
        out = os.path.join(tmp, f"in.{to}")
        return open(out, "rb").read() if os.path.exists(out) else None


# ═════════════════════════════════════════════════════════════════════════════
# 2. Dates, hazard words, places, language
# ═════════════════════════════════════════════════════════════════════════════

_DATE_PATTERNS = [
    re.compile(rf"(?P<mon>{_ANY_MONTH_RE})\.?\s+(?P<day>\d{{1,2}})(?:st|nd|rd|th)?,?\s+(?P<year>(?:18|19|20)\d\d)\b", re.I),
    re.compile(rf"\b(?P<day>\d{{1,2}})(?:st|nd|rd|th)?\.?\s+(?:of\s+|de\s+)?(?P<mon>{_ANY_MONTH_RE})\.?,?\s+(?:de\s+)?(?P<year>(?:18|19|20)\d\d)\b", re.I),
    re.compile(r"\b(?P<year>(?:19|20)\d\d)-(?P<mnum>\d{1,2})-(?P<day>\d{1,2})\b"),
    re.compile(r"\b(?P<day>\d{1,2})[./](?P<mnum>\d{1,2})[./](?P<year>(?:19|20)\d\d)\b"),     # day.month.year
    re.compile(rf"(?P<mon>{MONTH_RE})\.?,?\s+(?P<year>(?:18|19|20)\d\d)\b", re.I),             # month year
]


def parse_date(text: str, anchored: bool = False) -> Tuple[Optional[datetime.date], Optional[str]]:
    """First date in a text -> (date, precision 'day'|'month'). anchored=True: the date must start the text."""
    if not text:
        return None, None
    for pat in _DATE_PATTERNS:
        m = pat.match(text.strip()) if anchored else pat.search(text)
        if not m:
            continue
        g = m.groupdict()
        mon = int(g["mnum"]) if g.get("mnum") else (month_number(g.get("mon")) or FOREIGN_MONTHS.get((g.get("mon") or "").lower()))
        if not mon or not 1 <= mon <= 12:
            continue
        day = g.get("day")
        try:
            return datetime.date(int(g["year"]), mon, int(day) if day else 1), ("day" if day else "month")
        except ValueError:
            continue
    return None, None


# hazard words -> EM-DAT disaster types (folded). Used for file names, headings, ReliefWeb URLs and titles.
HAZARD_WORDS = [
    (r"flood|inundat|monsoon|deluge|rainstorm|flash.?flood|riverbank|erosion", {"flood"}),
    (r"storm|cyclon|typhoon|hurricane|tornado|nor.?wester|hail|surge|depression|squall|gale|"
     r"thunderstorm|windstorm|rainstorm|tropical", {"storm"}),
    (r"cold|heat.?wave|heatwave|temperature|frost|winter", {"extreme temperature"}),
    (r"earthquake|quake|tremor|seismic|tsunami", {"earthquake"}),
    (r"landslide|mudslide|land.?slide|mud.?slide|mass.?movement", {"landslide", "mass movement (wet)",
                                                                   "mass movement (dry)"}),
    (r"drought|famine|dry.?spell", {"drought"}),
    (r"epidemic|influenza|cholera|dengue|diarrh|outbreak|pandemic|covid|disease", {"epidemic"}),
    (r"wildfire|forest.?fire|bush.?fire", {"wildfire"}),
]


def hazard_types(text: str) -> set:
    t = fold(text)
    out = set()
    for pat, types in HAZARD_WORDS:
        if re.search(pat, t):
            out |= types
    return out


GENERIC_NAME_WORDS = {"cyclone", "tropical", "storm", "severe", "cyclonic", "flood", "floods", "the", "and"}


def event_name_words(ev) -> List[str]:
    """Distinctive words of an EM-DAT event name: "Cyclone 'Sidr'" -> ['sidr']; '04B' -> ['04b']."""
    words = re.findall(r"[A-Za-z]{3,}|\d{2}[A-Za-z]", str(ev.get("event_name") or ""))
    return [w.lower() for w in words if w.lower() not in GENERIC_NAME_WORDS]


def place_words(ev) -> List[str]:
    """District/place names in EM-DAT's Location ('Rangpur, Netrokona, Gaibandha districts' -> [...])."""
    loc = str(ev.get("location") or "")
    words = re.findall(r"[A-Za-z][A-Za-z'’\-]{3,}", loc)
    skip = {"district", "districts", "province", "provinces", "division", "divisions", "upazila", "area", "areas",
            "region", "regions", "near", "north", "south", "east", "west", "northern", "southern", "eastern",
            "western", "central", "coastal", "bangladesh", "bengal", "bay", "and", "the", "city", "cities",
            "islands", "island", "zilla", "thana", "sadar", "upazilas", "villages", "village", "river"}
    return list(dict.fromkeys(w.lower().replace("’", "'") for w in words if w.lower() not in skip))


_EN_STOP = set("the and of to in a is was for on that with by as at from has have were are it be said been "
               "this which their its an or not but they will had".split())


def guess_language(text: str) -> str:
    sample = text[:6000]
    letters = re.findall(r"[^\W\d_]", sample)
    if letters and sum("ঀ" <= ch <= "৿" for ch in letters) > 0.2 * len(letters):
        return "bn"
    words = re.findall(r"[a-z]+", sample.lower())[:800]
    if len(words) < 8:
        return "unknown"
    return "en" if sum(w in _EN_STOP for w in words) / len(words) > 0.12 else "other"


# ═════════════════════════════════════════════════════════════════════════════
# 3. Nexis exports -> articles
# ═════════════════════════════════════════════════════════════════════════════
# Cover page (search terms, timeline, list of titles), then per article: headline, outlet, date, [edition,
# copyright], labelled fields (Section/Length/Byline/Dateline/Highlight), "Body", the text, Load-Date (and,
# in newer exports, a Classification block), "End of Document".

NEXIS_LABELS = {"section", "length", "byline", "dateline", "highlight", "series", "edition", "correction-date",
                "correction", "notes", "anchors", "speech to text transcript", "trade activity", "document-type",
                "journal-code", "publication-type", "subject", "geographic", "language", "company", "organization",
                "person", "industry", "ticker", "load-date", "url", "update", "version", "type", "column",
                "dateline/section", "pub-type", "issue", "volume", "page", "region", "country", "city", "state",
                "keywords", "acc-no", "lexis-nexis document id", "publication"}
TRAILER_LABELS = {"load-date", "language", "publication-type", "subject", "geographic", "company", "organization",
                  "person", "industry", "ticker", "document-type", "journal-code", "correction-date", "notes",
                  "pub-type", "keywords", "country", "region", "city", "state"}
_LABEL_RE = re.compile(r"^(?P<label>[A-Za-z][A-Za-z/ \-]{1,38}?):\s*(?P<value>.*)$", re.S)


def nexis_label(text: str, allowed=NEXIS_LABELS):
    m = _LABEL_RE.match(text.strip())
    if m and m.group("label").strip().lower() in allowed:
        return m.group("label").strip(), m.group("value").strip()
    return None


def is_nexis(blocks: List[dict]) -> bool:
    ends = sum(1 for b in blocks if fold(b["text"]) == "end of document")
    bodies = sum(1 for b in blocks if fold(b["text"]) == "body")
    return ends >= 1 and bodies >= 1


_LEAD_RE = re.compile(rf"^(?:https?://\S+\s+)?(?:{_WEEKDAYS}\.?,?\s+)?", re.I)


def _strip_lead(text: str) -> str:
    """'https://www.ft.com/... July 22, 2020' / 'WEDNESDAY, SEPTEMBER 7, 1988' -> the date part."""
    return _LEAD_RE.sub("", text.strip(), count=1)


def _nexis_date_line(text: str) -> bool:
    if nexis_label(text) or len(text) >= 200:
        return False
    d, _ = parse_date(_strip_lead(text), anchored=True)
    return d is not None


def _outlet_from_copyright(c: Optional[str]) -> Optional[str]:
    """'Copyright 2002 Associated Press All Rights Reserved' -> 'Associated Press'."""
    if not c:
        return None
    c = re.sub(r"^\W*(copyright|©)\s*(\(c\)\s*)?((19|20)\d\d\s*)?", "", c.strip(), flags=re.I)
    c = re.sub(r"\s*(,?\s*all rights reserved.*|\.$)", "", c, flags=re.I).strip(" ,.")
    return c or None


def split_nexis(blocks: List[dict]) -> dict:
    """-> {"front": [block indices], "articles": [...], "back": [...], "cover": {...}, "warnings": [...]}"""
    ends = [i for i, b in enumerate(blocks) if fold(b["text"]) == "end of document"]
    warnings, articles = [], []
    cover = {"stated_count": None, "search_terms": None, "timeline": None, "timeline_start": None,
             "timeline_end": None}
    starts = [0] + [e + 1 for e in ends[:-1]]
    front: List[int] = []
    for k, (s, e) in enumerate(zip(starts, ends)):
        seg = list(range(s, e + 1))                        # includes the "End of Document" line
        texts = [blocks[i]["text"] for i in seg]
        body_at = next((j for j, t in enumerate(texts) if fold(t) == "body"), None)
        body_start = (body_at + 1) if body_at is not None else None
        if body_at is None:                         # e.g. a photo with a caption: body starts after the header lines
            hdr_lines = [j for j, t in enumerate(texts[:20]) if nexis_label(t, NEXIS_LABELS - TRAILER_LABELS)
                         or _nexis_date_line(t) or re.match(r"^(copyright|©)", t, re.I)]
            body_at = (max(hdr_lines) + 1) if hdr_lines else min(len(texts) - 1, 6)
            body_start = body_at
            warnings.append(f"article {k + 1}: no 'Body' line; its text is taken from after the header lines")
        header = texts[:body_at]
        date_j = next((j for j in range(len(header) - 1, -1, -1) if _nexis_date_line(header[j])), None)
        fallback_date = None
        if date_j is None:
            plain = [j for j, t in enumerate(header) if not nexis_label(t) and not re.match(r"^(copyright|©)", t, re.I)]
            if k > 0 and len(plain) >= 2:                   # headline, outlet, then a line that is not a plain date
                headline_js, outlet_j = [plain[0]], plain[1]
                for j in plain[2:5]:
                    d0, _ = parse_date(header[j])
                    if d0:
                        fallback_date = (j, d0)
                        break
                warnings.append(f"article {k + 1}: no date line in its header; headline and outlet taken from "
                                f"the first two lines" + (f", date from '{header[fallback_date[0]][:60]}'"
                                                          if fallback_date else ", no date"))
            else:
                warnings.append(f"article {k + 1}: no date line found in its header")
                headline_js, outlet_j = [0 if k > 0 else max(0, body_at - 3)], None
        else:
            outlet_j = date_j - 1 if date_j >= 1 else None
            if k == 0:
                h = (outlet_j - 1) if outlet_j is not None and outlet_j >= 1 else max(0, date_j - 1)
                headline_js = [h]
            else:
                headline_js = list(range(0, outlet_j)) if outlet_j and outlet_j > 0 else [0]
                while len(headline_js) > 1 and fold(header[headline_js[-1]]) == fold(header[outlet_j]):
                    headline_js.pop()                   # outlet printed twice ("FT.com Headlines")
        first = headline_js[0]
        if k == 0:
            front = seg[:first]
        meta = {}
        for t in header[(date_j + 1) if date_j is not None else first + 1:]:
            lab = nexis_label(t)
            if lab:
                meta[lab[0].lower()] = lab[1]
            elif re.match(r"^(copyright|©)", t, re.I):
                meta.setdefault("copyright", t)
            elif date_j is not None:
                meta.setdefault("edition", t)
        # trailer: Load-Date, Classification ... (scan back from "End of Document")
        j = len(texts) - 2
        while j >= body_start and (nexis_label(texts[j], TRAILER_LABELS) or fold(texts[j]) == "classification"):
            lab = nexis_label(texts[j], TRAILER_LABELS)
            if lab:
                meta[lab[0].lower()] = lab[1]
            j -= 1
        body_idx = seg[body_start:j + 1]
        source = header[outlet_j] if outlet_j is not None else None
        if source and (fold(source) == fold(" ".join(header[j2] for j2 in headline_js)) or
                       re.search(r"materials herein|all rights reserved|^\W*copyright\b", source, re.I) or len(source) > 150):
            source = _outlet_from_copyright(meta.get("copyright"))         # AP items without an outlet line, CQ transcripts
        if date_j is not None:
            date, prec = parse_date(_strip_lead(header[date_j]))
        elif fallback_date:
            date, prec = fallback_date[1], "day"
        else:
            date, prec = None, None
        articles.append({
            "number": k + 1,
            "blocks": seg[first:],                          # what goes into the citation PDF
            "body_blocks": body_idx,                        # for duplicate detection and language
            "title": " ".join(header[j2] for j2 in headline_js).replace("\n", " ").strip(),
            "source": source,
            "date": date.isoformat() if date else None, "date_precision": prec,
            "date_text": header[date_j] if date_j is not None else (header[fallback_date[0]] if fallback_date else None),
            "meta": meta,
        })
    for i, a in enumerate(articles):                 # no date: Nexis lists articles by date, so use the neighbours'
        if a["date"] is None and 0 < i < len(articles) - 1:
            prev, nxt = articles[i - 1]["date"], articles[i + 1]["date"]
            if prev and nxt and prev <= nxt:
                a["date"], a["date_precision"] = prev, "from neighbouring articles"
                warnings.append(f"article {i + 1}: date taken from the neighbouring articles ({prev})")
    back = list(range(ends[-1] + 1, len(blocks))) if ends else []
    # cover page details
    ftext = [blocks[i]["text"] for i in front]
    for t in ftext:
        m = re.search(r"Documents\s*\((\d+)\)", t)
        if m:
            cover["stated_count"] = int(m.group(1))
        m = re.search(r"Search Terms:\s*(.+)", t)
        if m:
            cover["search_terms"] = m.group(1).strip()
        m = re.search(r"Timeline:\s*(.+?)(?:\||$)", t)
        if m:
            cover["timeline"] = m.group(1).strip()
            ds = re.findall(rf"(\d{{1,2}}\s+{MONTH_RE}\.?,?\s+\d{{4}})", m.group(1), re.I)
            if ds:
                a, _ = parse_date(ds[0])
                b, _ = parse_date(ds[-1]) if len(ds) > 1 else (None, None)
                cover["timeline_start"] = a.isoformat() if a else None
                cover["timeline_end"] = b.isoformat() if b else None
    if cover["stated_count"] is not None and cover["stated_count"] != len(articles):
        warnings.append(f"cover page says {cover['stated_count']} documents; {len(articles)} articles found")
    return {"front": front, "articles": articles, "back": back, "cover": cover, "warnings": warnings}


# ═════════════════════════════════════════════════════════════════════════════
# 4. OCHA compilations -> reports
# ═════════════════════════════════════════════════════════════════════════════
# Blocks headed "Month Year – Type"; inside, UNDRO/DHA/OCHA telex reports or later ReliefWeb items; each
# ReliefWeb page ends with its URL. Split at every heading, every report header and every URL; follow
# "(See separate document called ...)" pointers; "Disaster description" items end with a /disaster/ URL
# that carries the GLIDE number.

_HEADING_RE = re.compile(rf"^(?P<mon>{MONTH_RE})\s+(?P<year>(?:19|20)\d\d)\s*[-–—]+\s*(?P<type>.+)$", re.I)
_YEAR_HEADING_RE = re.compile(r"^(?P<year>(?:19|20)\d\d)(?:\s*[-–—/]\s*(?:19|20)?\d\d)?\s*[-–—:]?\s*(?P<type>[A-Za-z].{2,90})$")
_URL_ONLY = re.compile(r"^\s*(https?://\S+)\s*$")
_POINTER_RE = re.compile(r"^\(?\s*see\s+separate\s+document\s+(?:called\s+)?(?P<name>.+?)\s*\)?\s*$", re.I)
_TELEX_RE = re.compile(r"^\s*(?:ref\s*[:.]?\s*)?(?:UNDRO\s*\d{2}\s*/\s*\d+|DHA[\s\-]*(?:GVA|GENEVA)|DHAGVA|"
                       r"OCHA\s*/\s*GVA|OCHA[\s\-]*GENEVA|UN\s*DHA\s*\d{2}\s*/)", re.I)
_DISASTER_DESC = re.compile(r"^disaster description\b", re.I)
_REPORT_TITLE = re.compile(r"^BANGLADESH\s*[-–:,]\s*(.+)$", re.I)
_REPORT_NO = re.compile(r"(?:information|situation)\s+report\s*(?:no\.?|n°|number)?\s*\d+|information bulletin(?:\s*n[°o.]?\s*\d+)?|"
                        r"sit\.?\s*rep(?:ort)?\s*no\.?\s*\d+", re.I)
_GLIDE_URL = re.compile(r"/disaster/(?P<g>[a-z]{2}-\d{4}-\d{6})-(?P<iso>[a-z]{3})", re.I)
_GLIDE_TEXT = re.compile(r"\b(?P<g>[A-Z]{2}-\d{4}-\d{6})(?:-(?P<iso>[A-Z]{3}))?\b")
_SLUG_DATE = re.compile(rf"-(?P<mon>{MONTH_RE})-(?P<year>(?:19|20)\d\d)(?:-|$)", re.I)


def is_ocha_compilation(blocks: List[dict]) -> bool:
    heads = sum(1 for b in blocks if len(b["text"]) < 160 and _HEADING_RE.match(b["text"]))
    urls = sum(1 for b in blocks if _URL_ONLY.match(b["text"]) and "reliefweb" in b["text"])
    telex = sum(1 for b in blocks if _TELEX_RE.match(b["text"]))
    return heads >= 2 or urls >= 2 or telex >= 2


def _substantive(rep, blocks) -> bool:
    for i in rep["blocks"]:
        t = blocks[i]["text"]
        if i == rep.get("heading_block"):
            continue
        if _TELEX_RE.match(t) or re.match(r"^\s*\d+\s*[.)]", t) or len(t.split()) > 25:
            return True
    return False


def split_ocha(blocks: List[dict]) -> dict:
    """-> {"reports": [...], "front": [...], "warnings": [...]}; each report has its block indices, kind
    (report | pointer | disaster_description), block heading, URL (shared by reports on one ReliefWeb page)."""
    reports, warnings, pending = [], [], []
    cur, heading, heading_idx = None, None, None
    front: List[int] = []

    def new(kind="report"):
        nonlocal heading_idx
        r = {"kind": kind, "blocks": [], "heading": heading, "heading_block": None, "url": None,
             "url_shared_with": None, "points_to_text": None}
        if heading_idx is not None:                         # the heading line goes with the block's first report
            r["blocks"].append(heading_idx)
            r["heading_block"] = heading_idx
            heading_idx = None
        return r

    def close():
        nonlocal cur
        if cur is not None and any(i != cur.get("heading_block") for i in cur["blocks"]):
            reports.append(cur)
            if not cur["url"]:
                pending.append(cur)
        cur = None

    for i, b in enumerate(blocks):
        t = b["text"]
        m_head = _HEADING_RE.match(t) if len(t) < 160 else None
        if m_head is None and b.get("bold") and len(t) < 100:        # '2017-2018 – Measles Outbreak'
            m_head = _YEAR_HEADING_RE.match(t)
        m_url = _URL_ONLY.match(t)
        m_ptr = _POINTER_RE.match(t) if len(t) < 300 else None
        if m_head:
            close()
            pending.clear()
            heading = {"text": t, "month": month_number(m_head.groupdict().get("mon")), "year": int(m_head.group("year")),
                       "type": m_head.group("type").strip(), "block": i}
            heading_idx = i
            continue
        if m_url:
            url = m_url.group(1)
            if cur is not None and any(j != cur.get("heading_block") for j in cur["blocks"]):
                cur["blocks"].append(i)
                cur["url"] = url
                group = [r for r in pending]
                for r in group:
                    r["url"] = url
                    r["url_shared_with"] = "next report on the same ReliefWeb page"
                pending.clear()
                reports.append(cur)
                cur = None
            elif reports and not reports[-1]["url"]:
                reports[-1]["blocks"].append(i)
                reports[-1]["url"] = url
                if reports[-1] in pending:
                    pending.remove(reports[-1])
            else:
                warnings.append(f"paragraph {i + 1}: URL with no report before it ({url[:80]})")
                if reports:
                    reports[-1].setdefault("extra_urls", []).append(url)
                    reports[-1]["blocks"].append(i)
            continue
        if m_ptr:
            close()
            pending.clear()
            cur = new("pointer")
            cur["blocks"].append(i)
            cur["points_to_text"] = m_ptr.group("name").strip().rstrip(")")
            continue
        if _DISASTER_DESC.match(t):
            close()
            pending.clear()
            cur = new("disaster_description")
            cur["blocks"].append(i)
            continue
        if _TELEX_RE.match(t):
            if cur is not None and _substantive(cur, blocks):
                close()
            if cur is None:
                cur = new()
            cur["blocks"].append(i)
            continue
        if cur is None:
            if heading is None and not reports:
                front.append(i)                             # text before the first heading or report header
                continue
            cur = new()
        cur["blocks"].append(i)
    close()
    if not reports and front:                               # no headings, URLs or report headers: one report
        reports.append({"kind": "report", "blocks": front, "heading": None, "heading_block": None, "url": None,
                        "url_shared_with": None, "points_to_text": None})
        front = []
    for r in reports:                                       # describe each report from its own lines
        texts = [blocks[i]["text"] for i in r["blocks"] if i != r.get("heading_block")]
        if r["kind"] == "report" and "/disaster/" in (r["url"] or "") and not any(_TELEX_RE.match(x) for x in texts):
            r["kind"] = "disaster_description"              # a ReliefWeb disaster page copied without its label
        r.update(describe_report(texts, r))
    return {"reports": reports, "front": front, "warnings": warnings}


def describe_report(texts: List[str], rep: dict) -> dict:
    """Title, telex reference, report date, GLIDE and source type, read from a report's own lines and URL."""
    head = texts[:10]
    telex = next((t.split("\n")[0].strip() for t in head if _TELEX_RE.match(t)), None)
    title = None
    for t in head:
        for line in t.split("\n"):
            line = line.strip()
            m = _REPORT_TITLE.match(line)
            if m and len(line) < 140:
                title = line
                break
            if not title and re.match(r"^[“\"].{8,200}[”\"]$", line):
                title = line.strip("“”\" ")
        if title:
            break
    report_no = next((m.group(0) for t in head for m in [_REPORT_NO.search(t)] if m and len(t) < 120), None)
    rdate, prec = None, None
    for t in head:
        for line in t.split("\n"):
            d, p = parse_date(line.strip(), anchored=True)
            if d and len(line.strip()) < 40:
                rdate, prec = d, p
                break
            m = re.search(r"date of (?:onset|issue)\s*:\s*(.+)", line, re.I)
            if m:
                d, p = parse_date(m.group(1))
                if d:
                    rdate, prec = d, p
                    break
        if rdate:
            break
    url = rep.get("url") or ""
    glide = None
    m = _GLIDE_URL.search(url)
    if m:
        glide = m.group("g").upper()
    else:
        for t in texts:
            m = _GLIDE_TEXT.search(t)
            if m and m.group("g")[:2].upper() in ("FL", "TC", "ST", "CW", "HT", "EQ", "LS", "DR", "EP", "TS", "MS",
                                                    "FF", "SS", "EC", "OT", "WF", "VO", "AV", "CE", "TO", "SL"):
                glide = m.group("g")
                break
    slug = url.rstrip("/").rsplit("/", 1)[-1] if url else ""
    all_text = " ".join(texts[:40]).lower()
    src = ("UNDRO" if "undro" in all_text or "undro" in slug else
           "UN DHA" if re.search(r"\bdha\b|dhagva|dha-g", all_text) else
           "OCHA" if "ocha" in all_text or "ocha" in slug else
           "IFRC" if re.search(r"ifrc|federation|information bulletin|dref|red crescent", all_text + slug) else
           "UNICEF" if "unicef" in all_text + slug else
           "ACT Alliance" if "act alert" in all_text or "act-alert" in slug else
           "ReliefWeb item")
    if rep["kind"] == "pointer":
        disp = f"(pointer) {rep.get('points_to_text')}"
    elif rep["kind"] == "disaster_description":
        disp = f"ReliefWeb disaster page{(' ' + glide) if glide else ''}"
    else:
        disp = title or (texts[0][:120] if texts else "")
        if title and report_no and report_no.lower() not in title.lower():
            disp = f"{title} — {report_no}"
    return {"title": disp, "telex_ref": telex, "report_no": report_no,
            "report_date": rdate.isoformat() if rdate else None, "report_date_precision": prec,
            "glide": glide, "url_kind": ("disaster" if "/disaster/" in url else "report") if url else None,
            "url_slug": slug, "source_type": src}


# ═════════════════════════════════════════════════════════════════════════════
# 5. Citation PDFs: one PDF per source, every document starts on a new page
# ═════════════════════════════════════════════════════════════════════════════
# Word and text sources are laid out by this code, so the text of each page is known exactly (quotes are checked
# against it). Original PDFs are used as they are. Headers/footers drawn on the PDF are not part of page texts.

def _find_fonts(font_path=None):
    cands = []
    if font_path:
        bold = font_path.replace(".ttf", "-Bold.ttf")
        cands.append((font_path, bold if os.path.exists(bold) else font_path))
    try:
        import matplotlib
        d = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
        cands.append((os.path.join(d, "DejaVuSans.ttf"), os.path.join(d, "DejaVuSans-Bold.ttf")))
    except Exception:
        pass
    try:
        import reportlab
        d = os.path.join(os.path.dirname(reportlab.__file__), "fonts")
        cands.append((os.path.join(d, "Vera.ttf"), os.path.join(d, "VeraBd.ttf")))
    except Exception:
        pass
    for reg, bold in cands:
        if os.path.exists(reg):
            return reg, (bold if os.path.exists(bold) else reg)
    return None, None


class CitationLayout:
    """Lays out blocks into pages (US Letter, 10 pt) and draws the PDF with reportlab."""

    def __init__(self, font_path=None, size=10.0, leading=13.0):
        from reportlab.lib.pagesizes import letter
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        self.size, self.leading = size, leading
        self.page_w, self.page_h = letter
        self.left, self.right, self.top, self.bottom = 54, 54, 64, 54
        reg, bold = _find_fonts(font_path)
        if reg:
            for name, path in (("DMVSans", reg), ("DMVSans-Bold", bold)):
                if name not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont(name, path))
            self.font, self.bold = "DMVSans", "DMVSans-Bold"
            self.font_file = os.path.basename(reg)
        else:
            self.font, self.bold, self.font_file = "Helvetica", "Helvetica-Bold", "Helvetica"
        self.width = self.page_w - self.left - self.right
        self.lines_per_page = int((self.page_h - self.top - self.bottom) // leading)
        self._sw = pdfmetrics.stringWidth

    def key(self) -> str:
        return f"letter-{self.size}-{self.leading}-{self.font_file}"

    def _wrap(self, text, font):
        """-> [(line text, joiner to the next line within the paragraph: ' ' or '')]"""
        out = []
        for para in text.split("\n"):
            words, line = para.split(" "), ""
            for w in words:
                cand = w if not line else f"{line} {w}"
                if self._sw(cand, font, self.size) <= self.width:
                    line = cand
                    continue
                if line:
                    out.append((line, " "))
                    line = ""
                while self._sw(w, font, self.size) > self.width:      # a very long token (URL): hard break
                    k = max(1, int(len(w) * self.width / max(1.0, self._sw(w, font, self.size))) - 1)
                    while k > 1 and self._sw(w[:k], font, self.size) > self.width:
                        k -= 1
                    out.append((w[:k], ""))
                    w = w[k:]
                line = w
            out.append((line, "\n"))
        if out:
            out[-1] = (out[-1][0], "")
        return out

    def layout(self, sections: List[dict]) -> List[dict]:
        """sections = [{"unit": index or None (front matter), "blocks": [{"text", "bold"}]}], each section starting
        a new page -> pages [{"page", "lines": [(text, bold)], "unit_texts": {unit: text on this page}}]."""
        pages: List[dict] = []
        for sec in sections:
            def new_page():
                pg = {"page": len(pages) + 1, "lines": [], "unit_texts": {}, "unit": sec["unit"]}
                pages.append(pg)
                return pg
            page = new_page()
            for bi, blk in enumerate(sec["blocks"]):
                font = self.bold if blk.get("bold") else self.font
                wrapped = self._wrap(blk["text"], font)
                if bi > 0:
                    if len(page["lines"]) >= self.lines_per_page:
                        page = new_page()
                    page["lines"].append(("", False))
                    page["unit_texts"][sec["unit"]] = page["unit_texts"].get(sec["unit"], "") + "\n"
                for line, joiner in wrapped:
                    if len(page["lines"]) >= self.lines_per_page:
                        page = new_page()
                    page["lines"].append((line, bool(blk.get("bold"))))
                    page["unit_texts"][sec["unit"]] = page["unit_texts"].get(sec["unit"], "") + line + joiner
        for pg in pages:
            for u in list(pg["unit_texts"]):
                pg["unit_texts"][u] = pg["unit_texts"][u].strip()
        return pages

    def render(self, pages: List[dict], file_name: str, sha: str, labels: Dict[Any, str]) -> bytes:
        from reportlab.pdfgen import canvas
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=(self.page_w, self.page_h), pageCompression=1)
        c.setTitle(f"{file_name} (citation copy)")
        c.setAuthor("DMV Lab corpus preparation")
        n = len(pages)
        for pg in pages:
            c.setFont(self.font, 7.5)
            c.setFillGray(0.45)
            c.drawString(self.left, self.page_h - 34, self._fit(f"{file_name} — citation copy — page {pg['page']} of {n}", 7.5))
            lab = labels.get(pg["unit"], "")
            if lab:
                c.drawRightString(self.page_w - self.right, self.page_h - 34, self._fit(lab, 7.5, 0.48))
            c.drawString(self.left, 30, self._fit(f"Made by DMV corpus prep {PREP_VERSION} from {file_name} "
                                                  f"(SHA-256 {sha[:12]}). Page numbers are this PDF's pages.", 7))
            c.setFillGray(0)
            y = self.page_h - self.top
            for text, bold in pg["lines"]:
                if text:
                    c.setFont(self.bold if bold else self.font, self.size)
                    c.drawString(self.left, y, text)
                y -= self.leading
            c.showPage()
        c.save()
        return buf.getvalue()

    def _fit(self, s, size, share=1.0):
        s = s.replace("\n", " ")
        while s and self._sw(s, self.font, size) > self.width * share:
            s = s[:-2]
        return s


# ═════════════════════════════════════════════════════════════════════════════
# 6. One source file -> documents with page texts (cached by file fingerprint)
# ═════════════════════════════════════════════════════════════════════════════

def parse_source(data: bytes, name: str, role: str, settings: Settings, layout: CitationLayout) -> dict:
    """-> {"format", "how_read", "units": [...], "front_pages", "pdf_bytes" (None for original PDFs),
    "pages_total", "page_of", "warnings", "nexis"/"ocha" details}. No IDs yet (they depend on the corpus)."""
    ext = os.path.splitext(name)[1].lower()
    warnings: List[str] = []
    if ext in (".doc", ".rtf", ".odt"):
        conv = convert_with_libreoffice(data, ext) if settings.convert_old_word else None
        if conv is None:
            return {"format": "unreadable", "how_read": None, "units": [], "warnings":
                    [f"{ext} file: install LibreOffice or re-save it as .docx to include it"], "pdf_bytes": None,
                    "pages_total": 0, "page_of": None, "front_pages": []}
        data, ext, how = conv, ".docx", f"converted {name.rsplit('.', 1)[-1]} -> docx (LibreOffice), laid out"
    else:
        how = "Word text, laid out" if ext == ".docx" else "text file, laid out"

    if ext == ".pdf":
        return _parse_pdf(data, name, role, settings)
    if ext == ".docx":
        blocks = read_docx_blocks(data)
    else:
        text = data.decode("utf-8", errors="replace")
        blocks = [{"text": clean_text(p), "bold": False, "kind": "p"} for p in re.split(r"\n\s*\n|\r\n\s*\r\n", text)
                  if clean_text(p)]
    units, front, fmt, extra = _split_blocks(blocks, role, name)
    warnings += extra.pop("warnings", [])
    sections = []
    if front:
        sections.append({"unit": None, "blocks": [blocks[i] for i in front]})
    for u_i, u in enumerate(units):
        sections.append({"unit": u_i, "blocks": [blocks[i] for i in u["blocks"]]})
    pages = layout.layout(sections)
    for u_i, u in enumerate(units):
        u["page_texts"] = {pg["page"]: pg["unit_texts"][u_i] for pg in pages if u_i in pg["unit_texts"]}
        u["pages"] = [min(u["page_texts"]), max(u["page_texts"])] if u["page_texts"] else None
        u["text"] = "\n".join(blocks[i]["text"] for i in u.get("body_blocks", u["blocks"]))
        u["words"] = len(u["text"].split())
        u["language"] = guess_language(u["text"])
    labels = {None: "cover page / front matter" if front else ""}
    for u_i, u in enumerate(units):
        letter = "a" if u["kind"] == "article" else "r"
        labels[u_i] = f"{letter}{u['number']} · {u.get('title') or ''}"
    return {"format": fmt, "how_read": how, "units": units, "pages_total": len(pages),
            "front_pages": [pg["page"] for pg in pages if pg["unit"] is None],
            "page_of": "PDF copy", "warnings": warnings, "layout_pages": pages, "labels": labels, **extra}


def _split_blocks(blocks, role, name):
    """-> (units, front block indices, format, extra details)"""
    if is_nexis(blocks):
        sp = split_nexis(blocks)
        units = [{"kind": "article", **a} for a in sp["articles"]]
        return units, sp["front"], "nexis", {"nexis": sp["cover"], "warnings": sp["warnings"]}
    if role == "ocha" or is_ocha_compilation(blocks):
        sp = split_ocha(blocks)
        units = []
        for n, r in enumerate(sp["reports"], 1):
            units.append({"kind": r["kind"], "number": n, "blocks": r["blocks"], "title": r["title"],
                          "source": r["source_type"], "date": r["report_date"],
                          "date_precision": r["report_date_precision"], "url": r["url"], "url_kind": r["url_kind"],
                          "url_slug": r["url_slug"], "url_shared_with": r.get("url_shared_with"),
                          "extra_urls": r.get("extra_urls"), "glide": r["glide"], "telex_ref": r["telex_ref"],
                          "report_no": r["report_no"], "heading": r["heading"],
                          "points_to_text": r.get("points_to_text")})
        fmt = "ocha_compilation" if len(units) > 1 else "single_report"
        return units, sp["front"], fmt, {"warnings": sp["warnings"]}
    title = next((b["text"] for b in blocks if b["text"].strip()), name)[:200]
    date = None
    for b in blocks[:15]:
        d, p = parse_date(b["text"])
        if d:
            date = d.isoformat()
            break
    kind = "article" if role == "news" else "document"
    return ([{"kind": kind, "number": 1, "blocks": list(range(len(blocks))), "title": title, "source": None,
              "date": date, "date_precision": None}], [], "single", {})


def _parse_pdf(data, name, role, settings):
    pages, how, warnings = read_pdf_pages(data, ocr=settings.ocr_scanned_pdfs)
    blocks, page_of_block = [], []
    for p, text in enumerate(pages, 1):
        for line in text.split("\n"):
            if line.strip():
                blocks.append({"text": line.strip(), "bold": False, "kind": "p"})
                page_of_block.append(p)
    units, front, fmt, extra = _split_blocks(blocks, role, name)
    warnings += extra.pop("warnings", [])
    for u in units:
        pt: Dict[int, List[str]] = defaultdict(list)
        for i in u["blocks"]:
            pt[page_of_block[i]].append(blocks[i]["text"])
        u["page_texts"] = {p: "\n".join(v) for p, v in sorted(pt.items())}
        u["pages"] = [min(pt), max(pt)] if pt else None
        u["text"] = "\n".join(blocks[i]["text"] for i in u.get("body_blocks", u["blocks"]))
        u["words"] = len(u["text"].split())
        u["language"] = guess_language(u["text"])
    if fmt == "ocha_compilation":
        warnings.append("OCHA compilation read from a PDF: URLs broken across lines may be missed — check the split")
    return {"format": fmt, "how_read": how, "units": units, "pages_total": len(pages),
            "front_pages": sorted({page_of_block[i] for i in front}), "page_of": "original PDF",
            "warnings": warnings, "pdf_bytes": None, **extra}


# ═════════════════════════════════════════════════════════════════════════════
# 7. News file names -> EM-DAT events
# ═════════════════════════════════════════════════════════════════════════════
# "June1988Flood.DOCX", "Jun2018Flood.DOCX", "July1987Flood.docx", "Jun2020FloodPart1.DOCX", "Sept1988Cyclone",
# "1988JuneFlood", "may 1991 cyclone (2).docx", "Nov2007CycloneSidr.pdf" ... month full or abbreviated, any case.

MONTHS_FULL = {m.lower(): i for i, m in enumerate(__import__("calendar").month_name) if m}


def parse_news_file_name(name: str) -> dict:
    stem = re.sub(r"\.(docx?|pdf|rtf|odt|txt)$", "", base_name(name), flags=re.I)
    tokens = re.findall(r"[A-Z]?[a-z]+|[A-Z]+(?![a-z])|\d+", stem)
    out = {"file": base_name(name), "year": None, "month": None, "month_token": None, "part": None,
           "type_words": [], "types": set(), "other_words": [], "parsed": False}
    year_i = next((i for i, t in enumerate(tokens) if re.fullmatch(r"(19|20)\d\d", t)), None)
    if year_i is None:
        return out
    out["year"] = int(tokens[year_i])
    # the month token next to the year (before it, then after it), else any month word
    order = [year_i - 1, year_i + 1] + [i for i in range(len(tokens)) if i not in (year_i - 1, year_i + 1)]
    for i in order:
        if 0 <= i < len(tokens) and tokens[i].isalpha() and month_number(tokens[i]) and \
                (len(tokens[i]) >= 3):
            out["month"], out["month_token"] = month_number(tokens[i]), tokens[i]
            mi = i
            break
    else:
        mi = None
        for i in (year_i - 1, year_i + 1):                           # 'Ap2009Storm': a unique month prefix
            if 0 <= i < len(tokens) and tokens[i].isalpha() and len(tokens[i]) == 2:
                hits = {n for name, n in MONTHS_FULL.items() if name.startswith(tokens[i].lower())}
                if len(hits) == 1:
                    out["month"], out["month_token"], mi = hits.pop(), tokens[i], i
                    break
    rest = [t for i, t in enumerate(tokens) if i not in (year_i, mi)]
    for i, t in enumerate(tokens[:-1]):
        if t.lower() in ("part", "pt") and tokens[i + 1].isdigit():
            out["part"] = int(tokens[i + 1])
    m = re.search(r"\((\d{1,2})\)\s*$|[_\s-](\d)$", stem)
    if out["part"] is None and m:
        out["part"] = int(next(g for g in m.groups() if g))
    m = re.search(r"[A-Za-z](\d{1,2})$", stem)                       # 'Apr1995Storm2': a number after the type word
    out["number_suffix"] = int(m.group(1)) if m and out["part"] is None else None
    words = [t.lower() for t in rest if t.isalpha() and t.lower() not in ("part", "pt", "bangladesh", "bd")]
    for w in words:
        types = hazard_types(w)
        (out["type_words"] if types else out["other_words"]).append(w)
        out["types"] |= types
    if "cold" in words and "wave" in words:
        out["types"] |= {"extreme temperature"}
    out["parsed"] = True
    return out


def _months_span(ev) -> List[Tuple[int, int]]:
    s, e = ev.get("start"), ev.get("end")
    if not s:
        return []
    e = e or s
    out, y, m = [], s.year, s.month
    while (y, m) <= (e.year, e.month) and len(out) < 36:
        out.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def month_relation(ev, year: int, month: Optional[int]) -> Optional[str]:
    """'in span' | 'near' (one month off) | None, for a (year, month) signal against an event's dates."""
    span = _months_span(ev)
    if not span:
        return None
    if month is None:
        return "in span" if any(y == year for y, _ in span) else None
    if (year, month) in span:
        return "in span"
    idx = year * 12 + month
    if any(abs((y * 12 + m) - idx) <= 1 for y, m in span):
        return "near"
    return None


def type_ok(ev, types: set) -> bool:
    return not types or fold(ev.get("type") or "") in types


def candidates_for(events: EventTable, year, month, types: set, text_for_names: str = "") -> List[dict]:
    """EM-DAT events compatible with a (year, month, hazard types) signal, with a score and reasons."""
    out = []
    for ev in events.events:
        rel = month_relation(ev, year, month) if year else None
        if not rel or not type_ok(ev, types):
            continue
        score = 3 if rel == "in span" else 1
        reasons = [f"month {month or '?'}/{year} {rel} of {ev['start']}–{ev['end']}"]
        if types:
            score += 1
            reasons.append(f"type {ev.get('type')}")
        names = [w for w in event_name_words(ev) if w and re.search(rf"\b{re.escape(w)}\b", fold(text_for_names))]
        if names:
            score += 3
            reasons.append(f"event name {names}")
        out.append({"disno": ev["disno"], "score": score, "reasons": reasons})
    return sorted(out, key=lambda c: -c["score"])


def _top(cands):
    """The candidates with the highest score (in their given order)."""
    if not cands:
        return []
    best = max(c["score"] for c in cands)
    return [c for c in cands if c["score"] == best]


def match_news_file(events: EventTable, parsed: dict) -> dict:
    """File-name step: candidate events for a news file (refined later with the export's own dates)."""
    if not parsed.get("parsed"):
        return {"outcome": "unmatched", "dis_nos": [], "candidates": [],
                "why": "no year in the file name — map it by hand in the check workbook"}
    cands = candidates_for(events, parsed["year"], parsed["month"], parsed["types"], " ".join(parsed["other_words"]))
    top = _top(cands)
    if not cands:
        return {"outcome": "unmatched", "dis_nos": [], "candidates": [],
                "why": f"no EM-DAT {sorted(parsed['types']) or 'event'} in or next to "
                       f"{parsed['month_token'] or '?'} {parsed['year']}"}
    if len(top) == 1:
        return {"outcome": "one event", "dis_nos": [top[0]["disno"]], "candidates": cands[:6],
                "why": "file name: " + "; ".join(top[0]["reasons"])}
    return {"outcome": "several events", "dis_nos": [c["disno"] for c in top], "candidates": cands[:6],
            "why": f"file name fits {len(top)} events equally ({', '.join(c['disno'] for c in top)})"}


def refine_news_match(events: EventTable, settings: Settings, match: dict, parsed: dict, nexis: Optional[dict],
                      articles: List[dict]) -> dict:
    """Second step, once the file is read: the Nexis search window (an RA usually starts it at the event's
    onset), the spread of article dates, event names and places decide between candidates — or find candidates
    when the file name fits none."""
    m = dict(match)
    cands = list(m.get("candidates") or [])
    tl = (nexis or {}).get("timeline_start")
    tl_date = datetime.date.fromisoformat(tl) if tl else None
    dates = sorted(datetime.date.fromisoformat(a["date"]) for a in articles if a.get("date"))
    onset = dates[len(dates) // 10] if dates else None             # 10th percentile of article dates
    if not cands and (tl_date or onset):                           # file name fits nothing: use the dates alone
        ref = tl_date or onset
        for ev in events.events:
            if ev.get("start") and abs((ev["start"] - ref).days) <= settings.timeline_match_days:
                same = type_ok(ev, parsed.get("types") or set())
                cands.append({"disno": ev["disno"], "score": 2 if same else 1,
                              "reasons": [f"starts {ev['start']}, {abs((ev['start'] - ref).days)} days from "
                                          f"{'the Nexis search start' if tl_date else 'the early articles'}"]
                                         + ([] if same else [f"but EM-DAT type is {ev.get('type')}, not "
                                                             f"{sorted(parsed.get('types') or [])}"])})
        if cands and all(c["score"] == 1 for c in cands):
            m["type_differs"] = True
        if cands:
            m["candidates"] = cands
            m["why"] = (m.get("why") or "") + "; dates in the file suggest " + ", ".join(c["disno"] for c in cands)
    top = _top(sorted(cands, key=lambda c: -c["score"]))
    if len(top) <= 1:
        if len(top) == 1:
            m.update({"outcome": "one event", "dis_nos": [top[0]["disno"]]})
            if m.get("type_differs"):
                m["tie_broken"] = True                               # spot-check: the file name's type differs
            ev = events.by_disno[top[0]["disno"]]
            if tl_date and ev.get("start") and abs((tl_date - ev["start"]).days) > 31:
                m["note"] = f"Nexis search starts {tl_date}, {abs((tl_date - ev['start']).days)} days from EM-DAT start"
        return m
    # several equal candidates: break the tie with evidence from the file itself
    alltext = " ".join(fold(a.get("title") or "") + " " + fold(a.get("text", "")[:3000]) for a in articles[:400])
    ranked = []
    for c in top:
        ev = events.by_disno[c["disno"]]
        d_tl = abs((tl_date - ev["start"]).days) if tl_date and ev.get("start") else None
        d_on = abs((onset - ev["start"]).days) if onset and ev.get("start") else None
        names = sum(alltext.count(w) for w in event_name_words(ev))
        places = sum(1 for w in place_words(ev) if w in alltext)
        ranked.append((c["disno"], d_tl, d_on, names, places))
    why = None
    by_tl = sorted([r for r in ranked if r[1] is not None], key=lambda r: r[1])
    if by_tl and by_tl[0][1] <= settings.timeline_match_days and (len(by_tl) == 1 or by_tl[1][1] - by_tl[0][1] >= 4):
        pick, why = by_tl[0][0], f"Nexis search starts {tl_date}, {by_tl[0][1]} day(s) from its EM-DAT start"
    else:
        named = [r for r in ranked if r[3] > 0]
        if len(named) == 1:
            pick, why = named[0][0], f"event name appears {named[0][3]} times in the articles"
        else:
            by_on = sorted([r for r in ranked if r[2] is not None], key=lambda r: r[2])
            if by_on and by_on[0][2] <= settings.timeline_match_days and \
                    (len(by_on) == 1 or by_on[1][2] - by_on[0][2] >= 4):
                pick, why = by_on[0][0], f"early articles ({onset}) are {by_on[0][2]} day(s) from its EM-DAT start"
            else:
                placed = [r for r in ranked if r[4] > 0]
                pick = placed[0][0] if len(placed) == 1 else None
                why = f"its EM-DAT places are named in the articles" if pick else None
    if pick:
        m.update({"outcome": "one event", "dis_nos": [pick],
                  "why": f"{m.get('why')}; chose {pick}: {why}", "tie_broken": True})
    else:
        m["why"] = f"{m.get('why')}; the file's dates, names and places do not decide between them"
    return m


# ═════════════════════════════════════════════════════════════════════════════
# 8. OCHA reports -> EM-DAT events
# ═════════════════════════════════════════════════════════════════════════════

def assign_report(events: EventTable, doc: dict, inherited: Optional[dict] = None) -> dict:
    """Signals, strongest first: GLIDE number; ReliefWeb URL (hazard + month + year); the report's own date and
    title; the block heading; the file name. The strongest signal that finds an event decides; weaker signals
    that disagree are reported. Ties stay ties (several events), unless an event name or place breaks them."""
    inherited = inherited or {}
    text = doc.get("_text", "")
    signals = []
    glide = doc.get("glide")
    if glide:
        ev = events.by_glide.get(glide.upper())
        signals.append(("GLIDE", [{"disno": ev["disno"], "score": 10, "reasons": [f"GLIDE {glide}"]}] if ev else [],
                        f"GLIDE {glide}" + ("" if ev else " (not a Bangladesh EM-DAT event)")))
    url = doc.get("reliefweb_url") or inherited.get("url")
    if url and "/disaster/" not in url:
        slug = url.rstrip("/").rsplit("/", 1)[-1]
        m = _SLUG_DATE.search(slug)
        types = hazard_types(slug[:m.start()] if m else slug)
        if m:
            c = candidates_for(events, int(m.group("year")), month_number(m.group("mon")), types, slug)
            signals.append(("ReliefWeb URL", c, f"URL says {m.group('mon')} {m.group('year')} {sorted(types)}"))
    rdate = doc.get("date")
    title = doc.get("title") or ""
    if rdate and doc.get("date_precision") == "day":
        d = datetime.date.fromisoformat(rdate)
        types = hazard_types(title) or hazard_types(text[:600])
        c = []
        for ev in events.events:
            if not type_ok(ev, types):
                continue
            chk = events.date_check(ev, d)
            if chk == "in response window":
                near = d <= (ev["end"] or ev["start"]) + datetime.timedelta(days=30)
                c.append({"disno": ev["disno"], "score": 4 if near else 3,
                          "reasons": [f"report dated {d} {'within 30 days of the event' if near else chk}",
                                      f"type {ev['type']}"]})
        c.sort(key=lambda x: -x["score"])
        signals.append(("report date and title", c, f"report dated {d}, {sorted(types) or 'hazard unknown'}"))
    for label, h in (("block heading", doc.get("_heading") or inherited.get("heading")),):
        if h and h.get("year"):
            types = hazard_types(h.get("type") or "")
            c = candidates_for(events, h["year"], h.get("month"), types, h.get("text") or "")
            signals.append((label, c, f"heading '{h.get('text')}'"))
    fn = inherited.get("file_name_parsed")
    if fn and fn.get("year"):
        c = candidates_for(events, fn["year"], fn.get("month"), fn.get("types") or set(), fn.get("file", ""))
        signals.append(("file name", c, f"file name {fn.get('file')}"))
    decided = next(((lab, c, d) for lab, c, d in signals if c), None)
    if decided is None:
        why = "; ".join(d for _, _, d in signals) or "no date, URL, GLIDE or heading to go on"
        return {"outcome": "unassigned", "dis_nos": [], "basis": [], "why": f"no EM-DAT event fits: {why}",
                "candidates": [], "conflicts": [], "needs_ra_check": bool(signals),
                "check_priority": "must" if signals else None}
    label, cands, desc = decided
    own = next(((lab, c, d) for lab, c, d in signals if lab == "report date and title" and c), None)
    own_types = hazard_types(title)
    if own and label in ("ReliefWeb URL", "block heading", "file name") and own_types:
        dec_types = {fold(events.by_disno[c["disno"]].get("type") or "") for c in _top(cands)}
        if not (own_types & dec_types):          # the report's own title names another hazard: it decides
            desc = f"{own[2]}; the report's own title names {sorted(own_types)}, not the {label}'s {sorted(dec_types)}"
            label, cands = own[0], own[1]
    top = _top(cands)
    tie_broken = False
    if len(top) > 1:                                         # tie: event name, then places (same ReliefWeb page)
        gtext = fold(doc.get("_group_text") or text)
        named = [c for c in top if any(re.search(rf"\b{re.escape(w)}\b", gtext + ' ' + fold(title))
                                       for w in event_name_words(events.by_disno[c["disno"]]))]
        placed = [c for c in top if any(w in gtext for w in place_words(events.by_disno[c["disno"]]))]
        if len(named) == 1:
            top, tie_broken = named, True
            desc += f"; event name in the text picks {named[0]['disno']}"
        elif len(placed) == 1:
            top, tie_broken = placed, True
            desc += f"; places in the text pick {placed[0]['disno']}"
    chosen = [c["disno"] for c in top]
    conflicts, conflict_labels, agree_labels, added = [], [], [], []
    for lab2, c2, d2 in signals:
        if lab2 == label or not c2:
            continue
        other = [c["disno"] for c in _top(c2)]
        if set(other) & set(chosen):
            agree_labels.append(lab2)
            continue
        conflicts.append(f"{lab2} points to {', '.join(other)} ({d2})")
        conflict_labels.append(lab2)
        if lab2 == "report date and title":         # the report's own date and title disagree: assign to both
            added += [x for x in other if x not in chosen and x not in added]
    if added:
        chosen = (chosen + added)[:4]
    outcome = "one event" if len(chosen) == 1 else "several events"
    why = f"{label}: {desc} -> {', '.join(chosen)}" + (f"; but {'; '.join(conflicts)}" if conflicts else "") \
          + (" (assigned to both)" if added else "")
    weak_only = conflicts and all(l in ("block heading", "file name") for l in conflict_labels) and \
        any(l in ("GLIDE", "ReliefWeb URL", "report date and title") for l in agree_labels)
    must = (bool(conflicts) and not weak_only) or outcome != "one event"
    spot = not must and (tie_broken or weak_only or label in ("block heading", "file name"))
    return {"outcome": outcome, "dis_nos": chosen, "basis": [label], "why": why, "candidates": cands[:6],
            "conflicts": conflicts, "needs_ra_check": must, "check_priority": "must" if must else ("spot" if spot else None)}


# ═════════════════════════════════════════════════════════════════════════════
# 9. Duplicates and page windows
# ═════════════════════════════════════════════════════════════════════════════

def _shingles(text: str, n=5) -> set:
    w = norm_for_match(text).split()
    if len(w) < n:
        return {zlib.crc32(" ".join(w).encode())} if w else set()
    return {zlib.crc32(" ".join(w[i:i + n]).encode()) for i in range(len(w) - n + 1)}


def find_duplicates(docs: List[dict], threshold: float, similar: float) -> None:
    """Marks copies in place: duplicate_of (first copy, >= threshold shared text) and similar_to (>= similar).
    Shared text = shared 5-word shingles / shingles of the longer document."""
    index: Dict[int, List[int]] = defaultdict(list)
    sh = []
    for i, d in enumerate(docs):
        s = _shingles(d.get("_text", "")) if d["kind"] in ("article", "report", "document") else set()
        sh.append(s)
        d["duplicate_of"], d["similar_to"], d["similarity"] = None, [], None
        counts = Counter()
        for x in s:
            for j in index.get(x, ()):
                counts[j] += 1
        best = []
        for j, c in counts.items():
            sim = c / max(len(s), len(sh[j]))
            if sim >= similar:
                best.append((sim, j))
        best.sort(reverse=True)
        for sim, j in best:
            if sim >= threshold and d["duplicate_of"] is None:
                first = docs[j]["duplicate_of"] or docs[j]["document_id"]
                d["duplicate_of"], d["similarity"] = first, round(sim, 3)
            elif sim < threshold and len(d["similar_to"]) < 3:
                d["similar_to"].append({"document_id": docs[j]["document_id"], "similarity": round(sim, 3)})
        for x in s:
            index[x].append(i)


def make_windows(doc: dict, page_texts: Dict[int, str], size: int, overlap: int) -> List[dict]:
    pages = sorted(page_texts)
    if not pages:
        return []
    step = max(1, size - overlap)
    out, k, start = [], 0, 0
    while True:
        chunk = pages[start:start + size]
        k += 1
        out.append({"window_id": f"{doc['document_id']}:w{k}", "document_id": doc["document_id"],
                    "pages": [chunk[0], chunk[-1]]})
        if start + size >= len(pages):
            break
        start += step
    return out


def window_text(page_texts: Dict[int, str], pages: List[int]) -> str:
    return "\n\n".join(f"[page {p}]\n{page_texts[p]}" for p in sorted(page_texts) if pages[0] <= p <= pages[1])


# ═════════════════════════════════════════════════════════════════════════════
# 10. Search: keyword (BM25), plus meaning-based (embeddings) when switched on
# ═════════════════════════════════════════════════════════════════════════════

_STOP = _EN_STOP | set("a an in on at by for of to from with as is are was were be been being this that these "
                       "those it its he she they them his her their we our you your i me my or and not no but "
                       "if then so than also into over under about after before while during".split())


def tokens(text: str) -> List[str]:
    out = []
    for w in re.findall(r"[a-z0-9]+", norm_for_match(text)):
        if w in _STOP or len(w) < 2:
            continue
        for suf in ("ing", "ed", "es", "s"):
            if len(w) > 4 + len(suf) - 1 and w.endswith(suf):
                w = w[: -len(suf)]
                break
        out.append(w)
    return out


class BM25:
    def __init__(self, texts: List[str], k1=1.2, b=0.75):
        self.k1, self.b = k1, b
        self.docs = [Counter(tokens(t)) for t in texts]
        self.lens = [sum(d.values()) for d in self.docs]
        self.avg = (sum(self.lens) / len(self.lens)) if self.lens else 0.0
        df = Counter()
        for d in self.docs:
            df.update(d.keys())
        n = len(self.docs)
        self.idf = {t: math.log(1 + (n - c + 0.5) / (c + 0.5)) for t, c in df.items()}
        self.postings: Dict[str, List[int]] = defaultdict(list)
        for i, d in enumerate(self.docs):
            for t in d:
                self.postings[t].append(i)

    def scores(self, query: str, allowed: Optional[set] = None) -> Dict[int, float]:
        out: Dict[int, float] = defaultdict(float)
        for t in set(tokens(query)):
            idf = self.idf.get(t)
            if idf is None:
                continue
            for i in self.postings[t]:
                if allowed is not None and i not in allowed:
                    continue
                f = self.docs[i][t]
                out[i] += idf * f * (self.k1 + 1) / (f + self.k1 * (1 - self.b + self.b * self.lens[i] / (self.avg or 1)))
        return out


class EmbeddingIndex:
    """Meaning-based search with OpenAI embeddings (off by default; costs money; not yet run against the API).
    Vectors are cached in <run>/_country/00_embeddings.npz."""

    def __init__(self, storage, run: RunRecords, model="text-embedding-3-small", dims=512, api_key_name="OPENAI_API_KEY_DMV"):
        self.storage, self.run, self.model, self.dims, self.key = storage, run, model, dims, api_key_name
        self.ids, self.matrix = [], None

    def build(self, windows: List[dict], texts: List[str], batch=96):
        import numpy as np
        from openai import OpenAI
        from dmv_agentic import secret
        path = self.run.country_path("00_embeddings.npz")
        cache = {}
        if self.storage.exists(path):
            z = np.load(io.BytesIO(self.storage.read_bytes(path)), allow_pickle=False)
            cache = {h: z["vectors"][i] for i, h in enumerate(z["hashes"])}
        client = OpenAI(api_key=secret(self.key))
        hashes = [sha256_bytes(t.encode("utf-8"))[:20] for t in texts]
        todo = [i for i, h in enumerate(hashes) if h not in cache]
        for s in range(0, len(todo), batch):
            chunk = todo[s:s + batch]
            resp = client.embeddings.create(model=self.model, dimensions=self.dims,
                                            input=[texts[i][:24000] for i in chunk])
            for i, item in zip(chunk, resp.data):
                cache[hashes[i]] = np.asarray(item.embedding, dtype="float32")
        mat = np.stack([cache[h] for h in hashes]).astype("float32")
        mat /= np.linalg.norm(mat, axis=1, keepdims=True) + 1e-9
        self.ids, self.matrix = [w["window_id"] for w in windows], mat
        buf = io.BytesIO()
        np.savez_compressed(buf, hashes=np.array(list(cache)), vectors=np.stack(list(cache.values())).astype("float16"))
        self.storage.write_bytes(path, buf.getvalue())

    def scores(self, query: str) -> Dict[int, float]:
        import numpy as np
        from openai import OpenAI
        from dmv_agentic import secret
        client = OpenAI(api_key=secret(self.key))
        q = np.asarray(client.embeddings.create(model=self.model, dimensions=self.dims, input=[query]).data[0].embedding,
                       dtype="float32")
        q /= np.linalg.norm(q) + 1e-9
        sims = self.matrix @ q
        return {i: float(s) for i, s in enumerate(sims)}


# ═════════════════════════════════════════════════════════════════════════════
# 11. The prepared corpus (what later steps use)
# ═════════════════════════════════════════════════════════════════════════════

class Corpus:
    """Documents, page texts, windows, event assignment and search for one run."""

    def __init__(self, corpus_map: dict, assignment: dict, pages: dict, settings: Settings):
        self.map, self.assignment, self.settings = corpus_map, assignment, settings
        self.docs = {d["document_id"]: d for d in corpus_map["documents"]}
        self.pages = {did: {int(p): t for p, t in v.items()} for did, v in pages.items()}
        self.windows = [w for w in corpus_map.get("windows", [])]
        self._bm25 = None
        self.embeddings: Optional[EmbeddingIndex] = None

    @classmethod
    def load_run(cls, storage, settings: Settings, run_name: str) -> "Corpus":
        """The prepared corpus of another run (e.g. the corpus-preparation run an AI-coding run uses)."""
        folder = f"{settings.ai_root()}/{run_name}/_country"
        cm = read_json(storage, storage.join(folder, "00_corpus_map.json"))
        if cm is None:
            raise FileNotFoundError(f"no 00_corpus_map.json in {folder}")
        asg = read_json(storage, storage.join(folder, "00_event_assignment.json"))
        pages = read_json(storage, storage.join(folder, "00_pages.json.gz"))
        return cls(cm, asg, pages, settings)

    @classmethod
    def load(cls, storage, run: RunRecords) -> "Corpus":
        cm = read_json(storage, run.country_path("00_corpus_map.json"))
        if cm is None:
            raise FileNotFoundError(f"no 00_corpus_map.json in {run.country_folder} — run corpus preparation first")
        asg = read_json(storage, run.country_path("00_event_assignment.json"))
        pages = read_json(storage, run.country_path("00_pages.json.gz"))
        return cls(cm, asg, pages, run.settings)

    # ── for EventRecords ──
    def page_texts(self, did: str) -> Dict[int, str]:
        return self.pages.get(did, {})

    def doc_info(self, did: str) -> dict:
        return self.docs.get(did, {})

    # ── the event's documents ──
    def event_documents(self, disno: str, include_duplicates=False) -> List[dict]:
        """Documents assigned to an event. A copy whose first copy is also assigned to the event is left out
        (unless include_duplicates); a copy whose first copy belongs elsewhere stands in for it."""
        ids = [e["document_id"] for e in self.assignment["documents"] if disno in (e.get("dis_nos") or [])]
        idset = set(ids)
        out = []
        for did in ids:
            d = self.docs.get(did)
            if d is None:
                continue
            if not include_duplicates and d.get("duplicate_of") and d["duplicate_of"] in idset:
                continue
            out.append(d)
        return out

    def window_text(self, w: dict) -> str:
        return window_text(self.page_texts(w["document_id"]), w["pages"])

    # ── search ──
    def _index(self):
        if self._bm25 is None:
            self._texts = [self.docs[w["document_id"]].get("title", "") + "\n" + self.window_text(w) for w in self.windows]
            self._bm25 = BM25(self._texts)
        return self._bm25

    def search(self, query: str, disno: Optional[str] = None, k: int = 8, outside_k: Optional[int] = None) -> List[dict]:
        """Keyword search (plus embeddings if built). The event's assigned documents first; then up to outside_k
        (default k) results from the rest of the country corpus, flagged outside_event=True."""
        bm = self._index()
        scores = bm.scores(query)
        if self.embeddings is not None and self.embeddings.matrix is not None:      # reciprocal-rank fusion
            emb = self.embeddings.scores(query)
            rk_b = {i: r for r, i in enumerate(sorted(scores, key=scores.get, reverse=True))}
            rk_e = {i: r for r, i in enumerate(sorted(emb, key=emb.get, reverse=True)[:200])}
            scores = {i: 1 / (60 + rk_b.get(i, 10 ** 6)) + 1 / (60 + rk_e.get(i, 10 ** 6)) for i in set(rk_b) | set(rk_e)}
        own = {d["document_id"] for d in self.event_documents(disno, include_duplicates=True)} if disno else set()
        ranked = sorted(scores, key=scores.get, reverse=True)
        inside = [i for i in ranked if self.windows[i]["document_id"] in own][:k] if disno else ranked[:k]
        outside = [i for i in ranked if self.windows[i]["document_id"] not in own][:(k if outside_k is None else outside_k)] if disno else []
        res = []
        for i, flag in [(i, False) for i in inside] + [(i, True) for i in outside]:
            w = self.windows[i]
            d = self.docs[w["document_id"]]
            res.append({"window_id": w["window_id"], "document_id": w["document_id"], "file": d["file"],
                        "pages": w["pages"], "title": d.get("title"), "date": d.get("date"),
                        "score": round(scores[i], 4), "outside_event": flag,
                        "duplicate_of": d.get("duplicate_of"), "snippet": self._snippet(i, query)})
        return res

    def _snippet(self, i, query, width=240):
        text = self._texts[i]
        q = [t for t in re.findall(r"[a-z0-9]+", query.lower()) if t not in _STOP]
        low = text.lower()
        pos = min([p for p in (low.find(t) for t in q) if p >= 0] or [0])
        s = max(0, pos - width // 3)
        return re.sub(r"\s+", " ", text[s:s + width]).strip()


# ═════════════════════════════════════════════════════════════════════════════
# 12. The driver: prepare_corpus
# ═════════════════════════════════════════════════════════════════════════════

def _log(progress, msg):
    if progress:
        progress(msg)


def inventory(storage, settings: Settings) -> List[dict]:
    """Every source file in the news folder, the OCHA folder and any extra folders (no contents read)."""
    found, seen = [], set()
    ai_root = settings.ai_root().lower()
    skip = [settings.under_country(f).lower() for f in settings.skip_folders]
    ocha = settings.under_country(settings.ocha_folder)

    def add(folder, role, recursive):
        for e in storage.list_entries(folder, recursive=recursive):
            p = e["path"]
            pl = p.lower()
            if e["is_dir"] or pl in seen or pl.startswith(ai_root) or any(pl.startswith(s + "/") for s in skip):
                continue
            if role == "news" and pl.startswith(ocha.lower() + "/"):
                continue
            if e["name"].startswith(("~$", ".")) or not e["name"].lower().endswith(SOURCE_EXT):
                continue
            seen.add(pl)
            found.append({**e, "role": role})

    add(settings.under_country(settings.news_folder), "news", settings.news_recursive)
    add(ocha, "ocha", True)
    for f in settings.extra_corpus_folders:
        add(settings.under_country(f), "other", True)
    return found


def _resolve_pointer(text: str, files: List[dict]) -> Optional[str]:
    """'OCHA Report August 1988 – floods' -> the path of the file with (nearly) that name."""
    def toks(s):
        s = re.sub(r"\.(docx?|pdf|rtf|odt|txt)$", "", fold(s))
        words = re.findall(r"[a-z0-9]+", s)
        out = set()
        for w in words:
            if w in ("long", "short", "copy", "final", "the", "and", "of", "called", "document", "separate"):
                continue
            w = month_number(w) and str(month_number(w)) or w          # 'aug' == 'august'
            out.add(w[:-1] if len(w) > 4 and w.endswith("s") else w)   # floods/flood, surges/surge, reports/report
        return out
    want = toks(text)
    best, score = None, 0.0
    for f in files:
        have = toks(f["name"])
        if not have or not want:
            continue
        j = len(want & have) / len(want)                            # share of the pointer's words in the file name
        if j > score:
            best, score = f["path"], j
    return best if score >= 0.8 else None


def _cache_path(storage, settings, sha):
    return storage.join(settings.ai_root(), "_cache", "prepared", f"{sha[:24]}.json.gz")


def _citation_pdf_path(storage, settings, name, sha, registry):
    folder = storage.join(settings.ai_root(), "Citation PDFs")
    plain = f"{name}.pdf"
    owner = registry.get(plain)
    if owner in (None, sha):
        registry[plain] = sha
        return storage.join(folder, plain)
    alt = f"{name}__{sha[:8]}.pdf"
    registry[alt] = sha
    return storage.join(folder, alt)


def prepare_corpus(storage, settings: Settings, events: EventTable, run: RunRecords, only_events: Optional[List[str]] = None,
                   redo: bool = False, progress=print, embeddings: bool = False) -> Corpus:
    """Corpus preparation for one run (section 6.1). only_events: Dis Nos to limit news files to (pilot);
    the OCHA folder is always read in full, because compilations cover many events."""
    t0 = datetime.datetime.now()
    only = set(only_events or settings.pilot_events or [])
    files = inventory(storage, settings)
    keys = make_file_keys([f["path"] for f in files])
    _log(progress, f"inventory: {len(files)} source files ({sum(f['role'] == 'news' for f in files)} news, "
                   f"{sum(f['role'] == 'ocha' for f in files)} OCHA, {sum(f['role'] == 'other' for f in files)} other)")
    overrides = read_json(storage, storage.join(settings.ai_root(), "assignment_overrides.json"), default={}) or {}
    ov_files, ov_docs = overrides.get("files", {}), overrides.get("documents", {})

    # file-name matching for news files
    for f in files:
        f["file_key"] = keys[f["path"]]
        if f["role"] == "news":
            f["name_parsed"] = parse_news_file_name(f["name"])
            f["match"] = match_news_file(events, f["name_parsed"])
            ov = ov_files.get(f["file_key"]) or ov_files.get(f["path"])
            if ov:
                f["match"] = {"outcome": "one event" if len(ov["dis_nos"]) == 1 else
                              ("several events" if ov["dis_nos"] else "unassigned"),
                              "dis_nos": ov["dis_nos"], "candidates": f["match"].get("candidates", []),
                              "why": f"RA mapping ({ov.get('by') or '?'}, {ov.get('at') or '?'}): {ov.get('note') or ''}",
                              "decided_by": "RA"}
        elif f["role"] == "ocha":
            f["name_parsed"] = parse_news_file_name(f["name"])

    def in_scope(f):
        if f["role"] != "news":
            return True
        if f["match"]["outcome"] == "unmatched" and f["match"].get("decided_by") != "RA":
            return not only and bool(f["name_parsed"].get("year"))
        if not only:
            return True
        cands = set(f["match"]["dis_nos"]) | {c["disno"] for c in f["match"].get("candidates", [])}
        return bool(cands & only)

    todo = [f for f in files if in_scope(f)]
    skipped = [f for f in files if not in_scope(f)]
    _log(progress, f"to read: {len(todo)} files" + (f" (pilot: events {sorted(only)})" if only else "")
         + f"; not read: {len(skipped)} (unmatched news files or outside the pilot)")

    manifest_path = storage.join(settings.ai_root(), "_cache", "inventory_manifest.json")
    manifest = read_json(storage, manifest_path, default={}) or {}
    pdf_registry_path = storage.join(settings.ai_root(), "_cache", "citation_pdfs.json")
    pdf_registry = read_json(storage, pdf_registry_path, default={}) or {}
    layout = CitationLayout(settings.pdf_font_path)
    file_entries, documents, page_store = [], [], {}

    for n, f in enumerate(todo, 1):
        hint = f.get("content_hash") or f"{f.get('size')}:{f.get('modified')}"
        prev = manifest.get(f["path"]) or {}
        entry = {"file": f["name"], "file_key": f["file_key"], "path": f["path"], "folder_role": f["role"],
                 "file_type": os.path.splitext(f["name"])[1].lower().lstrip("."), "size": f.get("size"),
                 "file_date": str(f.get("modified") or ""), "fingerprint": None, "how_read": None,
                 "citation_pdf": None, "pages": None, "page_of": None, "format": None, "front_matter_pages": [],
                 "documents": [], "warnings": [], "status": "ok", "prep_version": PREP_VERSION}
        try:
            data = None
            sha = prev.get("sha256") if (prev.get("hint") == hint and not redo) else None
            if sha is None:
                data = storage.read_bytes(f["path"])
                sha = sha256_bytes(data)
            entry["fingerprint"] = f"sha256:{sha}"
            cpath = _cache_path(storage, settings, sha)
            cached = None if redo else read_json(storage, cpath)
            if cached and cached.get("split_version") == SPLIT_VERSION and cached.get("layout") == layout.key() \
                    and cached.get("role") == f["role"]:
                parsed = cached["parsed"]
                how = "cache"
            else:
                if data is None:
                    data = storage.read_bytes(f["path"])
                parsed = parse_source(data, f["name"], f["role"], settings, layout)
                if parsed.get("layout_pages") is not None:
                    pdf = layout.render(parsed.pop("layout_pages"), f["name"], sha, parsed.pop("labels"))
                    pdf_path = _citation_pdf_path(storage, settings, f["name"], sha, pdf_registry)
                    storage.write_bytes(pdf_path, pdf)
                    parsed["citation_pdf"] = pdf_path
                elif parsed["format"] != "unreadable":
                    parsed["citation_pdf"] = f["path"]               # an original PDF is its own citation PDF
                for u in parsed["units"]:
                    u["page_texts"] = {str(k): v for k, v in u["page_texts"].items()}
                write_json(storage, cpath, {"prep_version": PREP_VERSION, "split_version": SPLIT_VERSION,
                                            "layout": layout.key(), "role": f["role"],
                                            "sha256": sha, "file": f["name"], "parsed": parsed, "made": utc_now()})
                how = "read"
            manifest[f["path"]] = {"hint": hint, "sha256": sha, "seen": utc_now()}
            entry.update({"how_read": parsed["how_read"], "citation_pdf": parsed.get("citation_pdf"),
                          "pages": parsed["pages_total"], "page_of": parsed["page_of"], "format": parsed["format"],
                          "front_matter_pages": parsed.get("front_pages", []), "warnings": list(parsed["warnings"])})
            if parsed.get("nexis"):
                entry["nexis"] = parsed["nexis"]
            if parsed["format"] == "unreadable":
                entry["status"] = "not read"
            for u in parsed["units"]:
                did = document_id(f["file_key"], u["kind"], u["number"])
                d = {"document_id": did, "file": f["name"], "file_key": f["file_key"], "path": f["path"],
                     "folder_role": f["role"], "citation_pdf": entry["citation_pdf"], "page_of": parsed["page_of"],
                     "kind": u["kind"], "number": u["number"], "pages_in_file": u.get("pages"),
                     "title": u.get("title"), "source": u.get("source"),
                     "source_type": "news" if u["kind"] == "article" else (u.get("source") or "report"),
                     "date": u.get("date"), "date_text": u.get("date_text"), "language": u.get("language"),
                     "words": u.get("words"), "reliefweb_url": u.get("url"), "url_kind": u.get("url_kind"),
                     "glide": u.get("glide"), "telex_ref": u.get("telex_ref"),
                     "heading": (u.get("heading") or {}).get("text") if u.get("heading") else None,
                     "meta": u.get("meta"), "points_to": None, "status": "ok", "duplicate_of": None,
                     "similar_to": [], "why": None,
                     "_text": u.get("text", ""), "_heading": u.get("heading"), "_points_to_text": u.get("points_to_text"),
                     "date_precision": u.get("date_precision")}
                if u["kind"] == "pointer":
                    d["status"] = "pointer"
                if not u.get("page_texts"):
                    d["status"] = "empty"
                documents.append(d)
                page_store[did] = {int(k): v for k, v in u["page_texts"].items()}
                entry["documents"].append(did)
            _log(progress, f"[{n}/{len(todo)}] {f['file_key'][:60]:<60} {how:<5} {parsed['format']:<16} "
                           f"{len(parsed['units']):>4} docs {parsed['pages_total']:>5} pages"
                           + (f"  ⚠️ {len(parsed['warnings'])} warning(s)" if parsed["warnings"] else ""))
        except Exception as e:
            entry["status"] = "error"
            entry["warnings"].append(f"{type(e).__name__}: {e}")
            _log(progress, f"[{n}/{len(todo)}] {f['file_key'][:60]:<60} ERROR {type(e).__name__}: {e}")
        file_entries.append(entry)
    write_json(storage, manifest_path, manifest)
    write_json(storage, pdf_registry_path, pdf_registry)

    # pointers in OCHA compilations -> the separate files they name
    ocha_files = [f for f in files if f["role"] == "ocha"]
    inherited_by_path: Dict[str, dict] = {}
    for d in documents:
        if d["kind"] == "pointer":
            target = _resolve_pointer(d["_points_to_text"] or "", ocha_files)
            d["points_to"] = target
            d["why"] = f"points to {base_name(target)}" if target else f"points to '{d['_points_to_text']}', not found in {settings.ocha_folder}"
            if target:
                inherited_by_path[target] = {"url": d["reliefweb_url"], "heading": d["_heading"], "pointer": d["document_id"]}

    # duplicates (body text), in file order: news, then OCHA, then other
    role_order = {"news": 0, "ocha": 1, "other": 2}
    documents.sort(key=lambda d: (role_order[d["folder_role"]], d["path"].lower(), d["number"]))
    find_duplicates(documents, settings.duplicate_threshold, settings.similar_threshold)
    for d in documents:
        if d["duplicate_of"] and d["status"] == "ok":
            d["status"] = "duplicate"
            d["why"] = f"{int(round(d['similarity'] * 100))}% identical to {d['duplicate_of']}"

    # windows
    windows = []
    for d in documents:
        if d["status"] in ("ok",):
            windows += make_windows(d, page_store[d["document_id"]], settings.window_pages, settings.window_overlap)

    # event assignment
    by_path = {f["path"]: f for f in files}
    assign_entries, news_rows = [], []
    news_docs = defaultdict(list)
    for d in documents:
        if d["folder_role"] == "news":
            news_docs[d["path"]].append(d)
    for f in todo:
        if f["role"] != "news":
            continue
        entry = next((e for e in file_entries if e["path"] == f["path"]), {})
        if f["match"].get("decided_by") != "RA":
            f["match"] = refine_news_match(events, settings, f["match"], f["name_parsed"], entry.get("nexis"),
                                           [{"date": d["date"], "title": d["title"], "text": d["_text"]}
                                            for d in news_docs[f["path"]]])
    fmt_by_path = {e["path"]: e.get("format") for e in file_entries}
    by_url = defaultdict(list)
    for d in documents:
        if d["folder_role"] != "news" and d.get("reliefweb_url"):
            by_url[(d["path"], d["reliefweb_url"])].append(d["_text"])
    for d in documents:
        if d["folder_role"] != "news" and d.get("reliefweb_url"):
            d["_group_text"] = "\n".join(by_url[(d["path"], d["reliefweb_url"])])
    for d in documents:
        f = by_path[d["path"]]
        ov = ov_docs.get(d["document_id"])
        if ov:
            a = {"outcome": "one event" if len(ov["dis_nos"]) == 1 else ("several events" if ov["dis_nos"] else "unassigned"),
                 "dis_nos": ov["dis_nos"], "basis": ["RA"], "why": f"RA decision: {ov.get('note') or ''}",
                 "candidates": [], "conflicts": [], "needs_ra_check": False, "check_priority": None, "decided_by": "RA"}
        elif d["folder_role"] == "news":
            m = f["match"]
            dd = datetime.date.fromisoformat(d["date"]) if d.get("date") else None
            nexis_file = fmt_by_path.get(d["path"]) == "nexis"
            keep, checks = [], {}
            for disno in m["dis_nos"]:
                chk = events.date_check(events.by_disno[disno], dd)
                checks[disno] = chk
                if chk not in ("before event", "after reconstruction window") or not nexis_file:
                    keep.append(disno)                 # dates read from a non-Nexis document's text are not reliable
            why = f"file {d['file']} -> {', '.join(m['dis_nos']) or 'no event'} ({m['why']})"
            if m["dis_nos"] and not keep:
                why = f"article dated {d['date']} is outside the window of {', '.join(m['dis_nos'])}: {checks}"
            a = {"outcome": "one event" if len(keep) == 1 else ("several events" if keep else "unassigned"),
                 "dis_nos": keep, "basis": ["folder/file"] + (["dates"] if dd else []), "why": why,
                 "candidates": m.get("candidates", [])[:4], "conflicts": [], "date_check": checks,
                 "needs_ra_check": m["outcome"] != "one event" or bool(m.get("type_differs")),
                 "check_priority": "must" if (m["outcome"] != "one event" or m.get("type_differs"))
                                   else ("spot" if m.get("tie_broken") else None),
                 "decided_by": m.get("decided_by", "rule")}
        else:
            inh = dict(inherited_by_path.get(d["path"], {}))
            if (f.get("name_parsed") or {}).get("year"):
                inh["file_name_parsed"] = f.get("name_parsed")
            a = assign_report(events, d, inh)
            a["decided_by"] = "rule"
            if inh.get("pointer"):
                a["why"] += f" (URL/heading from pointer {inh['pointer']})"
            if d["status"] == "pointer":
                a["why"] = f"pointer to a separate file; its reports are assigned there. {a['why']}"
        if d["status"] in ("empty",):
            a["dis_nos"], a["outcome"] = [], "unassigned"
        assign_entries.append({"document_id": d["document_id"], "file": d["file"], "kind": d["kind"],
                               "status": d["status"], "dis_nos": a["dis_nos"], "outcome": a["outcome"],
                               "basis": a["basis"], "why": a["why"], "decided_by": a.get("decided_by", "rule"),
                               "candidates": a.get("candidates", []), "conflicts": a.get("conflicts", []),
                               "date_check": a.get("date_check"), "needs_ra_check": a["needs_ra_check"],
                               "check_priority": a.get("check_priority"), "ra_checks": []})
        d["assigned_events"] = a["dis_nos"]

    # a news file whose articles mostly fall outside its event's window: probably the wrong event
    per_file = defaultdict(list)
    for e in assign_entries:
        if e.get("date_check"):
            per_file[e["file"]].append(e)
    for fname, es in per_file.items():
        dated = [e for e in es if any(v not in ("no date", "event has no date") for v in e["date_check"].values())]
        out = [e for e in dated if not e["dis_nos"]]
        if dated and len(out) > 0.5 * len(dated):
            note = (f"; {len(out)} of {len(dated)} dated articles in {fname} fall outside the window of "
                    f"{', '.join(sorted({k for e in es for k in e['date_check']}))}: check that this is the right event")
            for e in es:
                e["check_priority"], e["needs_ra_check"] = "must", True
                e["why"] += note

    # write records
    for d in documents:
        d.pop("_points_to_text", None)
        d["heading_info"] = d.pop("_heading", None)
    pages_out = {d["document_id"]: {str(p): t for p, t in page_store[d["document_id"]].items()} for d in documents}
    corpus_map = {
        "made": utc_now(), "prep_version": PREP_VERSION, "run": run.name, "country": settings.country,
        "settings": {k: getattr(settings, k) for k in ("window_pages", "window_overlap", "duplicate_threshold",
                                                        "similar_threshold", "days_before", "days_after_response",
                                                        "days_after_reconstruction", "timeline_match_days")},
        "layout": layout.key(), "events_file": events.path, "events_sheet": events.sheet,
        "pilot_events": sorted(only) or None,
        "files": file_entries,
        "files_not_read": [{"file": f["name"], "path": f["path"], "role": f["role"],
                            "why": (f["match"]["why"] if f["role"] == "news" and f["match"]["outcome"] == "unmatched"
                                    else "outside the pilot events")} for f in skipped],
        "news_file_matching": [{"file": f["name"], "file_key": f["file_key"], "path": f["path"],
                                "parsed": {k: (sorted(v) if isinstance(v, set) else v) for k, v in f["name_parsed"].items()},
                                "outcome": f["match"]["outcome"], "dis_nos": f["match"]["dis_nos"],
                                "why": f["match"]["why"], "candidates": f["match"].get("candidates", [])[:6],
                                "decided_by": f["match"].get("decided_by", "rule"), "read": f in todo}
                               for f in files if f["role"] == "news"],
        "documents": [{k: v for k, v in d.items() if not k.startswith("_")} for d in documents],
        "windows": windows,
    }
    assignment = {"made": utc_now(), "run": run.name, "events_file": events.path,
                  "rules": "GLIDE > ReliefWeb URL > report date+title > block heading > file name; news: file name, "
                           "refined by the Nexis search window and article dates; RA mappings override",
                  "documents": assign_entries,
                  "events": _event_summary(events, assign_entries, documents, only)}
    write_json(storage, run.country_path("00_corpus_map.json"), corpus_map)
    write_json(storage, run.country_path("00_event_assignment.json"), assignment)
    write_json(storage, run.country_path("00_pages.json.gz"), pages_out)
    storage.write_bytes(run.country_path("00_corpus_check.xlsx"),
                        check_workbook(corpus_map, assignment, events))
    corpus = Corpus(corpus_map, assignment, pages_out, settings)
    if embeddings:
        corpus.embeddings = EmbeddingIndex(storage, run)
        corpus.embeddings.build(corpus.windows, [corpus.window_text(w) for w in corpus.windows])
    secs = (datetime.datetime.now() - t0).total_seconds()
    _log(progress, f"done in {secs:.0f}s: {len(file_entries)} files, {len(documents)} documents "
                   f"({sum(d['status'] == 'duplicate' for d in documents)} duplicates), {len(windows)} windows -> "
                   f"{run.country_folder}")
    return corpus


def _event_summary(events, entries, documents, only):
    per = defaultdict(lambda: {"news_files": set(), "articles": 0, "ocha_reports": 0, "needs_ra_check": 0})
    docs = {d["document_id"]: d for d in documents}
    for e in entries:
        for disno in e["dis_nos"]:
            d = docs[e["document_id"]]
            s = per[disno]
            if d["folder_role"] == "news":
                s["news_files"].add(d["file"])
                s["articles"] += 1
            else:
                s["ocha_reports"] += 1
            s["needs_ra_check"] += int(e["needs_ra_check"])
    out = []
    for ev in events.events:
        if only and ev["disno"] not in only:
            continue
        s = per.get(ev["disno"], {"news_files": set(), "articles": 0, "ocha_reports": 0, "needs_ra_check": 0})
        out.append({"disno": ev["disno"], "event": events.describe(ev), "collection_status": ev.get("collection_status"),
                    "coding_status": ev.get("coding_status"), "news_files": sorted(s["news_files"]),
                    "articles": s["articles"], "ocha_reports": s["ocha_reports"], "needs_ra_check": s["needs_ra_check"]})
    return out


# ═════════════════════════════════════════════════════════════════════════════
# 13. Workbook for RAs: check the split and the event assignment; read their decisions back
# ═════════════════════════════════════════════════════════════════════════════

# characters an Excel (XML) file cannot hold: control characters, lone surrogates, U+FFFE/U+FFFF
_XML_BAD = re.compile("[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\U00010000-\U0010FFFF]")

RA_COLUMNS = ["ra_check (agree / disagree)", "ra_dis_nos (correct Dis No(s), ; between, or none)", "ra_note", "ra_name"]


def check_workbook(corpus_map: dict, assignment: dict, events: EventTable) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    wb = Workbook()
    hdr, ra_fill = Font(bold=True), PatternFill("solid", fgColor="FFF2CC")
    asg = {e["document_id"]: e for e in assignment["documents"]}
    docs = corpus_map["documents"]

    def cell(v):
        if isinstance(v, (list, dict, set)):
            v = json.dumps(sorted(v) if isinstance(v, set) else v, ensure_ascii=False, default=str)
        if isinstance(v, str):
            v = _XML_BAD.sub("", ILLEGAL_CHARACTERS_RE.sub("", v))[:32000]
        return v

    def sheet(title, header, rows, widths=None, ra=False):
        ws = wb.create_sheet(title)
        ws.append(header + (RA_COLUMNS if ra else []))
        for c in ws[1]:
            c.font = hdr
        if ra:
            for c in ws[1][len(header):]:
                c.fill = ra_fill
        for r in rows:
            ws.append([cell(x) for x in r] + ([None] * len(RA_COLUMNS) if ra else []))
        ws.freeze_panes = "B2"
        if rows:
            ws.auto_filter.ref = ws.dimensions
        for j, h in enumerate(ws[1], 1):
            ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(h.value, min(max(len(str(h.value)) + 2, 10), 40))
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=False, vertical="top")
        return ws

    ws = wb.active
    ws.title = "Summary"
    n_check = sum(e.get("check_priority") == "must" for e in assignment["documents"])
    n_spot = sum(e.get("check_priority") == "spot" for e in assignment["documents"])
    summary = [("made", corpus_map["made"]), ("run", corpus_map["run"]), ("prep version", corpus_map["prep_version"]),
               ("EM-DAT file", base_name(corpus_map["events_file"])), ("pilot events", corpus_map.get("pilot_events")),
               ("files read", len(corpus_map["files"])), ("files not read", len(corpus_map["files_not_read"])),
               ("documents", len(docs)), ("duplicates", sum(d["status"] == "duplicate" for d in docs)),
               ("page windows", len(corpus_map["windows"])), ("assignments that MUST be checked", n_check),
               ("assignments to spot-check (decided by a heading, file name or tie-break)", n_spot),
               ("how to use", "On News_files and OCHA_reports, check every MUST row, then a sample of 'spot' rows and of the rest. "
                              "Fill the yellow columns; leave them empty where you agree without checking. "
                              "The notebook's 'Read RA checks' cell copies your decisions into the records and "
                              "into assignment_overrides.json, which the next preparation run follows.")]
    ws.append(["item", "value"])
    for r in summary:
        ws.append([cell(x) for x in r])
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 32, 120
    ws["A1"].font = ws["B1"].font = hdr

    ev_desc = lambda ds: "; ".join(events.describe(events.by_disno[d]) for d in ds if d in events.by_disno)
    rows = []
    for m in corpus_map["news_file_matching"]:
        nx = next((f.get("nexis") for f in corpus_map["files"] if f["path"] == m["path"]), None) or {}
        n_art = sum(1 for d in docs if d["path"] == m["path"])
        pr = next((e.get("check_priority") for e in assignment["documents"] if e["file"] == m["file"]
                   and e.get("check_priority")), None)
        flag = "MUST" if (m["outcome"] != "one event" or pr == "must") else ("spot" if pr == "spot" else "")
        rows.append([m["file"], flag, m["outcome"], "; ".join(m["dis_nos"]), ev_desc(m["dis_nos"]),
                     m["why"], m["parsed"].get("month_token"), m["parsed"].get("year"), m["parsed"].get("type_words"),
                     m["parsed"].get("part"), nx.get("timeline"), nx.get("stated_count"), n_art, "yes" if m["read"] else "no",
                     m["decided_by"], "; ".join(c["disno"] for c in m["candidates"]), m["path"]])
    rows.sort(key=lambda r: ({"MUST": 0, "spot": 1}.get(r[1], 2), r[0].lower()))
    sheet("News_files", ["file", "flagged", "outcome", "Dis No(s)", "event(s)", "why", "month word", "year",
                         "type words", "part", "Nexis timeline", "cover says", "articles", "read", "decided by", "candidates", "path"],
          rows, {"file": 30, "why": 70, "event(s)": 50, "path": 40}, ra=True)

    rows = []
    for d in docs:
        if d["folder_role"] == "news":
            continue
        e = asg[d["document_id"]]
        flag = {"must": "MUST", "spot": "spot"}.get(e.get("check_priority"), "")
        rows.append([d["document_id"], flag, e["outcome"], "; ".join(e["dis_nos"]),
                     ev_desc(e["dis_nos"]), e["why"], d.get("heading"), d.get("title"), d.get("date"),
                     d.get("reliefweb_url"), d.get("glide"), d["status"], d.get("duplicate_of"),
                     d.get("pages_in_file"), d.get("words"), "; ".join(e.get("conflicts") or [])])
    sheet("OCHA_reports", ["document_id", "flagged", "outcome", "Dis No(s)", "event(s)", "why", "block heading",
                           "title", "report date", "ReliefWeb URL", "GLIDE", "status", "duplicate of", "pages",
                           "words", "conflicting signals"],
          rows, {"document_id": 26, "why": 70, "event(s)": 50, "title": 50, "ReliefWeb URL": 50, "block heading": 30}, ra=True)

    rows = []
    for d in docs:
        e = asg[d["document_id"]]
        rows.append([d["document_id"], d["kind"], d["status"], d.get("title"), d.get("source"), d.get("date"),
                     d.get("language"), d.get("words"), d.get("pages_in_file"), "; ".join(e["dis_nos"]),
                     json.dumps(e.get("date_check")) if e.get("date_check") else None, d.get("duplicate_of"),
                     "; ".join(f"{s['document_id']} ({s['similarity']})" for s in d.get("similar_to") or []), d.get("why")])
    sheet("Documents", ["document_id", "kind", "status", "title", "source", "date", "language", "words", "pages",
                        "Dis No(s)", "date check", "duplicate of", "similar to", "why"], rows,
          {"document_id": 26, "title": 60, "source": 30, "date check": 40, "why": 50})

    rows = [[f["file_key"], f["folder_role"], f["status"], f["format"], f["how_read"], f["pages"],
             len(f["documents"]), (f.get("nexis") or {}).get("stated_count"), (f.get("nexis") or {}).get("timeline"),
             f["citation_pdf"], f["fingerprint"], "\n".join(f["warnings"])] for f in corpus_map["files"]]
    rows += [[x["file"], x["role"], "not read", None, None, None, None, None, None, None, None, x["why"]]
             for x in corpus_map["files_not_read"]]
    sheet("Files", ["file", "role", "status", "format", "how read", "pages", "documents", "cover says", "Nexis timeline",
                    "citation PDF", "fingerprint", "warnings / why"], rows,
          {"file": 32, "citation PDF": 50, "warnings / why": 80, "fingerprint": 20})

    rows = [[e["disno"], e["event"], e["collection_status"], e["coding_status"], "; ".join(e["news_files"]),
             e["articles"], e["ocha_reports"], e["needs_ra_check"],
             "no sources assigned" if not (e["articles"] or e["ocha_reports"]) else ""] for e in assignment["events"]]
    sheet("Events", ["Dis No", "event", "collection status", "coding status", "news files", "articles assigned",
                     "OCHA reports assigned", "assignments flagged", "note"], rows, {"event": 50, "news files": 40})
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def write_check_workbook(storage, run: RunRecords, events: EventTable) -> str:
    """Rebuilds 00_corpus_check.xlsx from the run's saved 00_corpus_map.json and 00_event_assignment.json
    (no file is read again). -> the workbook's path."""
    cm = read_json(storage, run.country_path("00_corpus_map.json"))
    asg = read_json(storage, run.country_path("00_event_assignment.json"))
    if cm is None or asg is None:
        raise FileNotFoundError(f"no saved corpus records in {run.country_folder} — run corpus preparation first")
    path = run.country_path("00_corpus_check.xlsx")
    storage.write_bytes(path, check_workbook(cm, asg, events))
    return path


def read_assignment_checks(storage, settings: Settings, run: RunRecords, reviewer: str = "") -> dict:
    """Reads the RA columns of 00_corpus_check.xlsx back: appends each check to 00_event_assignment.json
    (append-only) and records corrections in <AI_Coding>/assignment_overrides.json for the next preparation run."""
    import pandas as pd
    path = run.country_path("00_corpus_check.xlsx")
    book = pd.read_excel(io.BytesIO(storage.read_bytes(path)), sheet_name=None, dtype=object)
    asg = read_json(storage, run.country_path("00_event_assignment.json"))
    ov_path = storage.join(settings.ai_root(), "assignment_overrides.json")
    ov = read_json(storage, ov_path, default={}) or {}
    ov.setdefault("files", {})
    ov.setdefault("documents", {})
    ov.setdefault("history", [])
    by_doc = {e["document_id"]: e for e in asg["documents"]}
    c_agree, c_fix, c_note = RA_COLUMNS[0], RA_COLUMNS[1], RA_COLUMNS[2]
    n = {"checked": 0, "corrected": 0}

    def parse_ids(v):
        if v is None or (isinstance(v, float) and v != v) or not str(v).strip():
            return None
        if fold(v) in ("none", "no event", "-", "--"):
            return []
        return [x.strip() for x in re.split(r"[;,\s]+", str(v)) if x.strip()]

    for sheet_name, key_col in (("News_files", "file"), ("OCHA_reports", "document_id")):
        df = book.get(sheet_name)
        if df is None:
            continue
        for row in df.to_dict("records"):
            agree, fix, note = row.get(c_agree), parse_ids(row.get(c_fix)), row.get(c_note)
            name = row.get(RA_COLUMNS[3]) or reviewer
            if all(v is None or (isinstance(v, float) and v != v) for v in (agree, row.get(c_fix), note)):
                continue
            check = {"by": None if isinstance(name, float) else name, "at": utc_now(),
                     "agree": None if isinstance(agree, float) else agree, "dis_nos": fix,
                     "note": None if isinstance(note, float) else note}
            n["checked"] += 1
            if sheet_name == "News_files":
                targets = [e for e in asg["documents"] if e["file"] == row["file"]]
                fk = next((m["file_key"] for m in read_json(storage, run.country_path("00_corpus_map.json"))["news_file_matching"]
                           if m["file"] == row["file"]), row["file"])
                if fix is not None:
                    ov["files"][fk] = {"dis_nos": fix, "by": check["by"], "at": check["at"], "note": check["note"]}
                    n["corrected"] += 1
            else:
                targets = [by_doc[row["document_id"]]] if row["document_id"] in by_doc else []
                if fix is not None:
                    ov["documents"][row["document_id"]] = {"dis_nos": fix, "by": check["by"], "at": check["at"],
                                                           "note": check["note"]}
                    n["corrected"] += 1
            for e in targets:
                if check not in e["ra_checks"]:
                    e["ra_checks"].append(check)
            ov["history"].append({"sheet": sheet_name, "key": row[key_col], **check})
    write_json(storage, run.country_path("00_event_assignment.json"), asg)
    write_json(storage, ov_path, ov)
    return n

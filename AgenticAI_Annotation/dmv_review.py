"""
DMV Lab — review and export of AI coding (design v2.1, sections 6.6–6.7 and 7; build plan step 7).

    review_workbook(storage, run, events, disno)             -> <run>/<Dis No>/review_workbook.xlsx (what reviewers open)
    read_review(storage, run, disno, reviewer)               -> appends reviewers' decisions to 5_review.json
    export_codesheet(storage, settings, run, events, disno)  -> codesheet_<Dis No>.json in the lab's format + AI_Evidence,
                                                                in the run folder and in Data Files/AI_JSONs/
    review_queue(storage, run, disnos)                       -> <run>/review_queue.xlsx (all flagged and audit answers)
    compare_with_human(storage, settings, run, disnos)       -> <run>/AI_vs_human.xlsx (AI answers next to human code sheets)

JSON files are the record; the workbooks are the view. Nothing a reviewer filled in is ever overwritten.
"""
from __future__ import annotations

import datetime
import io
import json
import re
from collections import Counter, defaultdict
from typing import Dict, List, Optional

from dmv_agentic import base_name, code_fingerprint, fold, is_blank, read_json, to_number, utc_now, write_json
from dmv_agents import MISSING, emdat_values, is_missing, latest, same_value
from dmv_codebook import (CODEBOOK_VERSION, CODED_KEYS, FIELD, FIELDS, S_GI, VARIABLES)

ROUTE_ORDER = {"must review": 0, "should review": 1, "audit": 2, "accepted": 3}
REVIEW_COLS = ["review: action (accept / change / note)", "review: correct value (lists: one per line)",
               "review: why", "review: evidence used (source_ids, or file + page)", "review: reviewer", "review: minutes"]


def _rec(storage, run, disno, name, default=None):
    return read_json(storage, storage.join(run.folder, disno, name), default=default if default is not None else [])


def _val_text(v):
    if isinstance(v, list):
        return "\n".join(map(str, v)) if v else "[] (none listed)"
    return "" if v is None else str(v)


# ═════════════════════════════════════════════════════════════════════════════
# 1. Review workbook (one per event)
# ═════════════════════════════════════════════════════════════════════════════

def _xl_safe():
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    bad = re.compile("[^\u0009\u000A\u000D -퟿-�\U00010000-\U0010FFFF]")

    def cell(v):
        if isinstance(v, (list, dict)):
            v = json.dumps(v, ensure_ascii=False, default=str)
        if isinstance(v, str):
            v = bad.sub("", ILLEGAL_CHARACTERS_RE.sub("", v))[:32000]
        return v
    return cell


def _sheet(wb, title, header, rows, widths=None, yellow_from=None, wrap=()):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    cell = _xl_safe()
    ws = wb.create_sheet(title)
    ws.append(header)
    for j, c in enumerate(ws[1], 1):
        c.font = Font(bold=True)
        if yellow_from is not None and j > yellow_from:
            c.fill = PatternFill("solid", fgColor="FFF2CC")
    for r in rows:
        ws.append([cell(x) for x in r])
    ws.freeze_panes = "C2" if title == "Decisions" else "B2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    for j, h in enumerate(header, 1):
        ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(h, min(max(len(str(h)) + 2, 10), 40))
        if h in wrap:
            for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                for c in row:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
    return ws


def review_workbook(storage, run, events, disno: str) -> str:
    """Builds <run>/<Dis No>/review_workbook.xlsx. If a reviewed copy exists, the new one is saved beside it."""
    from openpyxl import Workbook
    dec = _rec(storage, run, disno, "3_decisions.json")
    ev = {e["source_id"]: e for e in _rec(storage, run, disno, "2_evidence.json")}
    checks = _rec(storage, run, disno, "4_checks.json")
    searches = _rec(storage, run, disno, "2_searches.json")
    timeline = _rec(storage, run, disno, "0_timeline.json")
    files = _rec(storage, run, disno, "1_files.json")
    calls = _rec(storage, run, disno, "9_llm_calls.json")
    status = read_json(storage, storage.join(run.folder, disno, "_status.json"), default={}) or {}
    e_info = events.by_disno.get(disno, {})
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    routes = Counter(d.get("route") for d in dec)
    rows = [("event", events.describe(e_info) if e_info else disno), ("location (EM-DAT)", e_info.get("location")),
            ("run", run.name), ("documents assigned / read", f"{status.get('documents')} / {status.get('documents_read')}"),
            ("evidence (quotes)", len(ev)), ("searches", len(searches)), ("rounds", len(timeline)),
            ("answers: must review", routes.get("must review", 0)), ("answers: should review", routes.get("should review", 0)),
            ("answers: audit sample", routes.get("audit", 0)), ("answers: accepted", routes.get("accepted", 0)),
            ("model calls / cost (USD)", f"{len(calls)} / {sum(c.get('cost_usd', 0) for c in calls):.2f}"),
            ("how to review", "On the Decisions sheet, go through the 'must review' rows, then 'should review', then the "
                              "audit rows. For each: read the quotes (Evidence sheet; the citation PDF page is given), then "
                              "fill the yellow columns: action 'accept', 'change' (give the correct value) or 'note'. "
                              "Then run the notebook's 'read the reviews' cell. Do not change other columns.")]
    ws.append(["item", "value"])
    for r in rows:
        ws.append(list(r))
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 30, 120

    by_var_checks = defaultdict(list)
    for c in checks:
        by_var_checks[c["variable"]].append(c)
    max_r = max([len(d["history"]) for d in dec] + [1])
    header = (["route", "item", "Excel column", "question", "final answer"] + [f"value {i + 1}" for i in range(max_r)]
              + ["why (latest)", "evidence used (quote, file, page)", "verifier", "challenges", "reasons for review"]
              + REVIEW_COLS)
    drows = []
    for d in sorted(dec, key=lambda d: (ROUTE_ORDER.get(d.get("route"), 9), d["variable"])):
        h = d["history"][-1]
        vals = [f"r{x['round']}: {_val_text(x['value'])}" + (f"  [{x['trigger']}]" if x.get("trigger") else "")
                for x in d["history"]] + [None] * (max_r - len(d["history"]))
        evid = []
        for c in h.get("evidence_used", []):
            e = ev.get(c["source_id"], {})
            loc = e.get("source_location", {})
            evid.append(f"[{c['source_id']}] \"{e.get('quote', '')[:300]}\" — {loc.get('headline') or ''} "
                        f"({loc.get('outlet') or ''}, {loc.get('date') or ''}); {c.get('how_it_supports', '')}")
        ver = [c for c in by_var_checks[d["variable"]] if c["type"] == "support check"]
        chs = [f"{c['check_id']}: {(c.get('challenge') or {}).get('claim')} -> {c.get('outcome')}"
               for c in by_var_checks[d["variable"]] if c["type"] == "challenge"]
        drows.append([d.get("route"), d["variable"], VARIABLES[d["variable"]].get("column"), d["question"],
                      _val_text(d.get("final"))] + vals
                     + [h.get("why"), "\n".join(evid), ver[-1]["verdict"] if ver else None, "\n".join(chs),
                        "\n".join((d.get("signals") or {}).get("reasons", []))] + [None] * len(REVIEW_COLS))
    _sheet(wb, "Decisions", header, drows, yellow_from=len(header) - len(REVIEW_COLS),
           widths={"question": 40, "final answer": 30, "why (latest)": 50, "evidence used (quote, file, page)": 80,
                   "challenges": 40, "reasons for review": 40, REVIEW_COLS[1]: 30, REVIEW_COLS[2]: 40},
           wrap=("final answer", "evidence used (quote, file, page)", "why (latest)", "reasons for review"))
    erows = []
    for e in ev.values():
        loc = e.get("source_location", {})
        erows.append([e["source_id"], "; ".join(dict.fromkeys(r.get("variable") or "" for r in e["readings"])),
                      "; ".join(dict.fromkeys(str(r.get("says")) for r in e["readings"])),
                      "; ".join(dict.fromkeys(str(r.get("detail")) for r in e["readings"] if r.get("detail"))),
                      e["quote"], e.get("quote_en"), e["document_id"], base_name(loc.get("citation_pdf") or ""),
                      loc.get("page"), loc.get("headline"), loc.get("outlet"), loc.get("date"), e["round"],
                      e["found_by"], e.get("quote_on_page"), e.get("quote_check"), e["status"]])
    _sheet(wb, "Evidence", ["source_id", "items", "says", "detail", "quote", "quote (English)", "document", "citation PDF",
                            "page", "headline", "outlet", "date", "round", "found by", "quote on page", "quote check", "status"],
           erows, widths={"source_id": 30, "quote": 80, "headline": 40, "citation PDF": 30}, wrap=("quote",))
    _sheet(wb, "Searches", ["search_id", "round", "by", "for", "query", "searched", "results", "evidence added", "already known"],
           [[s["search_id"], s["round"], s["by"], s["for"], s["query"], s["searched"],
             "; ".join(f"{r['window_id']} p{r['pages']}" + (" (outside)" if r.get("outside_event") else "") for r in s["returned"]),
             "; ".join(s["evidence_added"]), "; ".join(s["already_known"])] for s in searches],
           widths={"query": 40, "results": 80})
    _sheet(wb, "Timeline", ["round", "stage", "started", "finished", "questions worked on", "searches", "new evidence",
                            "values changed", "ended because"],
           [[t["round"], t["stage"], t["started"], t["finished"],
             "; ".join(f"{q['variable']} ({q['why_reopened']})" for q in t["questions_worked_on"]),
             len(t["searches_run"]), len(t["new_evidence"]),
             "; ".join(f"{v['variable']}: {_val_text(v['from'])} -> {_val_text(v['to'])}" for v in t["values_changed"]),
             t["ended_because"]] for t in timeline], widths={"questions worked on": 60, "values changed": 60})
    _sheet(wb, "Files", ["document", "file", "pages", "title", "source", "date", "relevance", "why", "status", "duplicate of"],
           [[f["document_id"], f["file"], json.dumps(f.get("pages_in_file")), f.get("title"), f.get("source"), f.get("date"),
             f["relevance"]["answer"], f["relevance"]["why"], f["status"], f.get("duplicate_of")] for f in files],
           widths={"title": 50, "why": 50, "document": 30})
    buf = io.BytesIO()
    wb.save(buf)
    path = storage.join(run.folder, disno, "review_workbook.xlsx")
    if storage.exists(path) and _reviewed_rows(storage.read_bytes(path)):
        path = storage.join(run.folder, disno, f"review_workbook_{datetime.datetime.now():%Y%m%d-%H%M}.xlsx")
    storage.write_bytes(path, buf.getvalue())
    return path


def _reviewed_rows(data: bytes) -> List[dict]:
    import pandas as pd
    df = pd.read_excel(io.BytesIO(data), sheet_name="Decisions", dtype=object)
    rows = []
    for r in df.to_dict("records"):
        vals = {c: r.get(c) for c in REVIEW_COLS}
        if any(not is_blank(v) for v in vals.values()):
            rows.append({"variable": r["item"], "ai_value": r.get("final answer"), "route": r.get("route"), **vals})
    return rows


# ═════════════════════════════════════════════════════════════════════════════
# 2. Reading reviewers' decisions back (5_review.json, append-only)
# ═════════════════════════════════════════════════════════════════════════════

def read_review(storage, run, disno: str, reviewer: str = "", workbook: Optional[str] = None) -> dict:
    """Appends each filled row of the review workbook to 5_review.json (rows already recorded are not repeated)."""
    path = workbook or storage.join(run.folder, disno, "review_workbook.xlsx")
    rows = _reviewed_rows(storage.read_bytes(path))
    rec = run.event(disno)
    have = {json.dumps({k: e.get(k) for k in ("variable", "action", "human_value", "why", "evidence_used", "reviewer")},
                       sort_keys=True, default=str) for e in rec.r["review"].entries}
    added = 0
    for r in rows:
        k = r["variable"]
        action = (str(r[REVIEW_COLS[0]] or "").strip().lower() or "note")
        action = "changed" if action.startswith("change") else "accepted" if action.startswith("accept") else "note"
        hv = r[REVIEW_COLS[1]]
        if not is_blank(hv) and VARIABLES.get(k, {}).get("kind") == "list":
            hv = [x.strip() for x in str(hv).split("\n") if x.strip() and x.strip() != "[] (none listed)"]
        entry = {"variable": k, "reviewer": None if is_blank(r[REVIEW_COLS[4]]) else str(r[REVIEW_COLS[4]]) or reviewer,
                 "ai_value": r["ai_value"], "human_value": None if is_blank(hv) else hv, "action": action,
                 "why": None if is_blank(r[REVIEW_COLS[2]]) else str(r[REVIEW_COLS[2]]),
                 "evidence_used": None if is_blank(r[REVIEW_COLS[3]]) else str(r[REVIEW_COLS[3]]),
                 "minutes": to_number(r[REVIEW_COLS[5]]), "route": r["route"]}
        entry["reviewer"] = entry["reviewer"] or reviewer or None
        key = json.dumps({k2: entry.get(k2) for k2 in ("variable", "action", "human_value", "why", "evidence_used", "reviewer")},
                         sort_keys=True, default=str)
        if key in have:
            continue
        if action == "changed" and entry["human_value"] is None:
            entry["action"] = "note"
            entry["why"] = (entry["why"] or "") + " [marked 'change' without a value: recorded as a note]"
        rec.add_review(entry)
        have.add(key)
        added += 1
    rec.flush()
    return {"rows_filled": len(rows), "added": added}


def final_answers(storage, run, disno: str) -> Dict[str, dict]:
    """Each coded item's answer after review: the reviewer's value if they changed it, else the AI's."""
    dec = {d["variable"]: d for d in _rec(storage, run, disno, "3_decisions.json")}
    reviews = defaultdict(list)
    for r in _rec(storage, run, disno, "5_review.json"):
        reviews[r["variable"]].append(r)
    out = {}
    for k in CODED_KEYS:
        d = dec.get(k)
        if d is None:
            continue
        rv = reviews.get(k, [])
        last = rv[-1] if rv else None
        value = last["human_value"] if last and last["action"] == "changed" else d.get("final")
        out[k] = {"value": value, "ai_value": d.get("final"), "route": d.get("route"),
                  "reviewed": bool(rv), "review": last, "decision": d}
    return out


# ═════════════════════════════════════════════════════════════════════════════
# 3. Export: code-sheet JSON in the lab's format, plus AI_Evidence
# ═════════════════════════════════════════════════════════════════════════════

ROOT_ORDER = ["General Information", "OCHA_API_Report_FileName", "OCHA_API_Report_FileLink", "Disaster Information",
              "Disaster Response: Actors", "Disaster Response: Regulation", "Disaster Response: Coordination",
              "Disaster Response: Relocation", "Disaster Response: Restrictions", "Disaster Response: Reconstruction",
              "Coder_Name", "Notes", "EMDAT_Record", "Table_Overrides", "ReliefWeb_Match_Info", "Extraction_Info",
              "AI_Evidence"]
TABLE_OVERRIDES_HELP = ('Add "variable": value pairs to change a value in the Excel table only, e.g. "reliefgoods": 2. '
                        'Applied last when the table is built; keys starting with _ are ignored.')


def export_codesheet(storage, settings, run, events, disno: str, ai_json_folder: str = "Data Files/AI_JSONs") -> dict:
    """Writes codesheet_<Dis No>.json (the lab's format, readable by Part B) to the event folder and to
    <COUNTRY>/<ai_json_folder>/. A reviewed copy there is never overwritten: the new file is saved beside it."""
    coding = (run.settings_record or {}).get("coding", {})
    ans = final_answers(storage, run, disno)
    ev = {e["source_id"]: e for e in _rec(storage, run, disno, "2_evidence.json")}
    searches = _rec(storage, run, disno, "2_searches.json")
    e_info = events.by_disno[disno]
    emd = emdat_values(events, e_info, settings.country)
    sections: Dict[str, dict] = {}
    for f in FIELDS:
        k = f["key"]
        if k in ans:
            v = ans[k]["value"]
            if f["value_type"] in ("number", "integer") and not isinstance(v, list) and to_number(v) is not None:
                v = to_number(v)
        else:
            v = emd.get(k)
        if f["value_type"] == "list" and not isinstance(v, list):
            v = [] if is_missing(v) else [v]
        sections.setdefault(f["section"], {})[k] = v
    must = [k for k, a in ans.items() if a["route"] == "must review"]
    unreviewed = [k for k, a in ans.items() if a["route"] in ("must review", "should review", "audit") and not a["reviewed"]]
    reasons = [f"{k}: {'; '.join((a['decision'].get('signals') or {}).get('reasons', []))}"
               for k, a in ans.items() if a["route"] in ("must review", "should review") and not a["reviewed"]]
    reviewers = sorted({a["review"]["reviewer"] for a in ans.values() if a["review"] and a["review"].get("reviewer")})
    notes = [f"AI-coded draft (run {run.name}): every answer's quotes are in AI_Evidence."]
    notes += [f"[{k}] reviewer: {a['review']['why']}" for k, a in ans.items() if a["review"] and a["review"].get("why")]
    revisions = [{"variable": k, "codesheet": ans[k]["value"], "emdat": emd.get(k), "coder_may_revise": True}
                 for k in ("01_disaster_dates", "10_total_deaths", "11_total_affected", "15_declaration_of_disaster")
                 if k in ans and not same_value(ans[k]["value"], emd.get(k))]
    ai_ev = []
    for k, a in ans.items():
        h = a["decision"]["history"][-1]
        items = []
        for c in h.get("evidence_used", []):
            e = ev.get(c["source_id"], {})
            items.append({"source_id": c["source_id"], "source_location": e.get("source_location"),
                          "quote": e.get("quote"), "quote_en": e.get("quote_en"), "how_it_supports": c.get("how_it_supports")})
        entry = {"question": k, "answer": a["value"], "ai_answer": a["ai_value"], "route": a["route"],
                 "reviewed": a["reviewed"], "evidence": items}
        if is_missing(a["value"]):
            entry["searched"] = [s["search_id"] for s in searches if s["for"] == k]
        ai_ev.append(entry)
    doc = {}
    for root in ROOT_ORDER:
        if root in sections:
            doc[root] = sections[root]
        elif root in ("OCHA_API_Report_FileName", "OCHA_API_Report_FileLink", "ReliefWeb_Match_Info"):
            doc[root] = None
        elif root == "Coder_Name":
            doc[root] = f"AI ({coding.get('coder_model')}; verifier {coding.get('verifier_model')})" + (
                f"; reviewed by {', '.join(reviewers)}" if reviewers else "")
        elif root == "Notes":
            doc[root] = notes
        elif root == "EMDAT_Record":
            doc[root] = {"Dis No": disno, "match": "AI coding of an EM-DAT event", "emdat_file": base_name(events.path),
                         "emdat_sheet": events.sheet, "in_table_baseline": True,
                         "key_fields": {k: v for k, v in emd.items() if k[:2] in ("01", "05", "09", "10", "11", "15")},
                         "codesheet_differs": revisions,
                         "note": "EM-DAT values are used for the underlined items; a reviewed revision of dates, deaths, "
                                 "total affected or declaration replaces EM-DAT in the table."}
        elif root == "Table_Overrides":
            doc[root] = {"_help": TABLE_OVERRIDES_HELP}
        elif root == "Extraction_Info":
            doc[root] = {"source": "AI coding", "run": run.name, "exported_at_utc": utc_now(),
                         "coder_model": coding.get("coder_model"), "coder_effort": coding.get("coder_effort"),
                         "verifier_model": coding.get("verifier_model"), "prompt_version": coding.get("prompt_version"),
                         "codebook_version": coding.get("codebook_version", CODEBOOK_VERSION), "code": code_fingerprint(),
                         "needs_human_review": bool(unreviewed), "review_reasons": reasons,
                         "human_reviewed": bool(ans) and not [k for k in must if not ans[k]["reviewed"]],
                         "reviewer": ", ".join(reviewers) or None, "review_date": None}
        elif root == "AI_Evidence":
            doc[root] = ai_ev
    name = f"codesheet_{disno}.json"
    write_json(storage, storage.join(run.folder, disno, name), doc)
    folder = settings.under_country(ai_json_folder)
    path = storage.join(folder, name)
    if storage.exists(path):
        old = read_json(storage, path) or {}
        if (old.get("Extraction_Info") or {}).get("human_reviewed") and (old.get("Extraction_Info") or {}).get("run") != run.name:
            path = storage.join(folder, f"codesheet_{disno}__{run.name}.json")
    write_json(storage, path, doc)
    return {"disno": disno, "run_copy": storage.join(run.folder, disno, name), "ai_jsons_copy": path,
            "needs_human_review": bool(unreviewed), "unreviewed_flagged": len(unreviewed)}


# ═════════════════════════════════════════════════════════════════════════════
# 4. Review queue for the whole run (must review, should review, audit)
# ═════════════════════════════════════════════════════════════════════════════

def review_queue(storage, run, disnos: List[str]) -> str:
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    rows = []
    for d in disnos:
        for x in _rec(storage, run, d, "3_decisions.json"):
            if x.get("route") in ("must review", "should review", "audit"):
                rows.append([d, x["route"], x["variable"], x["question"], _val_text(x.get("final")),
                             "\n".join((x.get("signals") or {}).get("reasons", [])),
                             (x.get("signals") or {}).get("audit_probability")])
    rows.sort(key=lambda r: (ROUTE_ORDER.get(r[1], 9), r[0], r[2]))
    _sheet(wb, "Queue", ["Dis No", "route", "item", "question", "AI answer", "reasons", "audit probability"], rows,
           widths={"question": 50, "AI answer": 40, "reasons": 60}, wrap=("AI answer", "reasons"))
    buf = io.BytesIO()
    wb.save(buf)
    path = storage.join(run.folder, "review_queue.xlsx")
    storage.write_bytes(path, buf.getvalue())
    return path


# ═════════════════════════════════════════════════════════════════════════════
# 5. AI answers next to the human code sheets (pilot comparison; full evaluation comes in DMV_6)
# ═════════════════════════════════════════════════════════════════════════════
# Reading answers as Part B of the code-sheet notebook does (same words and rules).

LEVEL_WORDS = {"high": 3, "h": 3, "medium": 2, "med": 2, "m": 2, "moderate": 2, "low": 1, "l": 1, "none": 0, "no": 0, "n": 0}
YESNO_WORDS = {"yes": 1, "y": 1, "no": 0, "n": 0, "none": 0}
MISSING_ANSWERS = ["--", "-", "n/a", "na", "n.a.", "nan", "unknown", "missing", "no information", "no info",
                   "not available", "not applicable", "not found", "unclear", "?", "-9", "no data", "no stories",
                   "not mentioned", "no mention", "not reported", "not known", "not specified", "not stated"]
NONE_ENTRIES = ["none", "no", "0", "nil", "none reported", "none found", "none listed", "none mentioned", "no one"]


def is_missing_answer(v) -> bool:
    if is_blank(v):
        return True
    s = fold(v).strip(" .")
    return any(s == w or (w[0].isalpha() and re.match(re.escape(w) + r"\b", s)) for w in MISSING_ANSWERS)


def answer_code(v, kind):
    """'Medium (2)' -> 2, 'Yes (1)' -> 1, '--' -> -9 (None if unreadable)."""
    valid = {0, 1, 2, 3} if kind == "level" else {0, 1}
    if isinstance(v, list):
        v = "; ".join(map(str, v)) if v else None
    if is_missing_answer(v):
        return -9
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return int(v) if int(v) in valid | {-9} else None
    s = fold(v)
    m = re.match(r"\s*(?:(-?\d+)\b|([a-z]+))", s)
    w = (LEVEL_WORDS if kind == "level" else YESNO_WORDS).get(m.group(2)) if m and m.group(2) else None
    paren = re.search(r"\((-?\d+)\)", s)
    n = int(paren.group(1)) if paren else (int(m.group(1)) if m and m.group(1) else None)
    if w is not None and n is not None and w != n:
        return None
    return w if w is not None else (n if n in valid | {-9} else None)


def list_entries(v) -> tuple:
    items = [str(x).strip() for x in (v if isinstance(v, list) else re.split(r"\n|;", str(v or ""))) if str(x).strip()]
    real, saw_none = [], False
    for it in items:
        if is_missing_answer(it):
            continue
        if fold(it).strip(" .") in NONE_ENTRIES:
            saw_none = True
            continue
        if fold(it) not in [fold(x) for x in real]:
            real.append(it)
    return real, ("listed" if real else "none" if saw_none else "missing")


def _tokens(s):
    stop = {"the", "of", "and", "for", "government", "ministry", "bangladesh", "national", "agency", "society", "de"}
    return {w for w in re.findall(r"[a-z0-9]+", fold(s)) if w not in stop and len(w) > 1}


def match_lists(ai: List[str], human: List[str]) -> dict:
    """Pairs AI and human list entries by shared words (rough: for a first look, not an evaluation)."""
    pairs, used = [], set()
    for a in ai:
        ta = _tokens(a)
        best, score = None, 0.0
        for j, h in enumerate(human):
            if j in used:
                continue
            th = _tokens(h)
            if ta and th:
                sc = len(ta & th) / min(len(ta), len(th))
                if sc > score:
                    best, score = j, sc
        if best is not None and score >= 0.5:
            used.add(best)
            pairs.append((a, human[best]))
    return {"matched": pairs, "ai_only": [a for a in ai if a not in [p[0] for p in pairs]],
            "human_only": [h for j, h in enumerate(human) if j not in used]}


def find_human_json(storage, settings, disno: str, folder: str = "Data Files/JSONs") -> Optional[dict]:
    """The human code-sheet JSON (reviewed first, then the newest), as Part B chooses it."""
    f = settings.under_country(folder)
    cands = [e for e in storage.list_entries(f) if not e["is_dir"] and e["name"].startswith(f"codesheet_{disno}")
             and e["name"].lower().endswith((".json", ".txt"))]
    docs = []
    for e in cands:
        try:
            docs.append((read_json(storage, e["path"]), e))
        except Exception:
            continue
    docs = [(d, e) for d, e in docs if isinstance(d, dict)]
    if not docs:
        return None
    docs.sort(key=lambda de: (bool((de[0].get("Extraction_Info") or {}).get("human_reviewed")),
                              str((de[0].get("Extraction_Info") or {}).get("extracted_at_utc") or "")), reverse=True)
    d, e = docs[0]
    d["_file"] = e["name"]
    return d


def _jget(doc, key):
    for sec in doc.values():
        if isinstance(sec, dict) and key in sec:
            return sec[key]
    short = key.split("_", 1)[1]
    for sec in doc.values():
        if isinstance(sec, dict):
            for k, v in sec.items():
                if re.match(r"\d+_", k) and k.split("_", 1)[1] == short:
                    return v
    return None


def compare_with_human(storage, settings, run, disnos: List[str], human_folder: str = "Data Files/JSONs") -> str:
    """<run>/AI_vs_human.xlsx: for each event with a human code sheet, every coded item side by side (codes as Part B
    reads them), list overlaps, and a summary by item. A first look for the pilot; DMV_6 does the evaluation."""
    from openpyxl import Workbook
    rows, lrows, summ = [], [], defaultdict(Counter)
    found = []
    for d in disnos:
        hum = find_human_json(storage, settings, d, human_folder)
        if hum is None:
            continue
        found.append((d, hum.get("_file")))
        ans = final_answers(storage, run, d)
        for k in CODED_KEYS:
            if k not in ans:
                continue
            kind = VARIABLES[k]["kind"]
            av, hv = ans[k]["value"], _jget(hum, k)
            cat, ac, hc = None, None, None
            if kind in ("yesno", "level"):
                code_kind = "level" if kind == "level" else "yesno"
                ac, hc = answer_code(av, code_kind), answer_code(hv, code_kind)
                if ac == hc:
                    cat = "agree"
                elif ac == -9 and hc == 0:
                    cat = "AI -- / human No (0)"         # the lab's 0 vs -9 rule can explain these
                elif ac == 0 and hc == -9:
                    cat = "AI No (0) / human --"
                elif -9 in (ac, hc):
                    cat = "one side missing"
                elif kind == "level" and None not in (ac, hc) and abs(ac - hc) == 1:
                    cat = "one level apart"
                else:
                    cat = "disagree"
            elif kind == "list":
                al, astat = list_entries(av)
                hl, hstat = list_entries(hv)
                m = match_lists(al, hl)
                ac, hc = len(al), len(hl)
                cat = ("agree (count)" if ac == hc else "AI more" if ac > hc else "human more")
                lrows.append([d, k, len(al), len(hl), len(m["matched"]),
                              "\n".join(f"{a}  <->  {h}" for a, h in m["matched"]),
                              "\n".join(m["ai_only"]), "\n".join(m["human_only"])])
            else:
                if k in ("10_total_deaths", "11_total_affected"):
                    cat = "agree" if same_value(av, hv) else "differs"
                else:
                    cat = "agree" if fold(av or "") == fold(hv or "") else "compare by eye"
            summ[k][cat] += 1
            rows.append([d, k, VARIABLES[k].get("column"), _val_text(hv), _val_text(av), hc, ac, cat, ans[k]["route"],
                         ans[k]["reviewed"]])
    wb = Workbook()
    ws = wb.active
    ws.title = "About"
    ws.append(["item", "value"])
    for r in [("run", run.name), ("made", utc_now()), ("events compared (human JSON file)", "; ".join(f"{d} ({f})" for d, f in found)),
              ("events without a human JSON", "; ".join(d for d in disnos if d not in [x for x, _ in found])),
              ("codes", "Yes/No and level answers are read as Part B reads them: -9 missing, 0/1, 0-3."),
              ("note", "The lab's rule since December 2026: '--' when there is no evidence, 'No (0)' only with evidence "
                       "of no. Human sheets often used 'No (0)' for absence, so 'AI -- / human No (0)' is expected and "
                       "is listed apart from real disagreements. List matching by shared words is rough.")]:
        ws.append(list(r))
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 34, 120
    cats = ["agree", "agree (count)", "one level apart", "AI -- / human No (0)", "AI No (0) / human --", "one side missing",
            "disagree", "AI more", "human more", "differs", "compare by eye"]
    _sheet(wb, "Summary", ["item", "Excel column", "events"] + cats,
           [[k, VARIABLES[k].get("column"), sum(summ[k].values())] + [summ[k].get(c, 0) for c in cats] for k in CODED_KEYS if summ[k]],
           widths={"item": 36})
    _sheet(wb, "Items", ["Dis No", "item", "Excel column", "human answer", "AI answer", "human code", "AI code",
                         "comparison", "AI route", "AI answer reviewed"], rows,
           widths={"human answer": 50, "AI answer": 50, "item": 34}, wrap=("human answer", "AI answer"))
    _sheet(wb, "Lists", ["Dis No", "item", "AI entries", "human entries", "matched", "matched pairs", "AI only", "human only"],
           lrows, widths={"matched pairs": 60, "AI only": 40, "human only": 40},
           wrap=("matched pairs", "AI only", "human only"))
    buf = io.BytesIO()
    wb.save(buf)
    path = storage.join(run.folder, "AI_vs_human.xlsx")
    storage.write_bytes(path, buf.getvalue())
    return path

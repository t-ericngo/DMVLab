"""
DMV Lab — descriptive report of an AI-coding run: tables and charts for progress reports (Word or slides).

    data   = collect_run(storage, run)                          # reads every coded event's records once
    comp   = read_comparison(storage, run)                       # AI_vs_human.xlsx from DMV_5 (None if not made)
    tables = build_tables(data, events, comp)                    # pandas tables, one per report sheet
    figs   = build_figures(tables)                               # matplotlib figures
    save_report(storage, run, tables, figs, local_dir)           # <run>/report/run_report.xlsx + figNN_*.png

Read-only: nothing here changes a record. Every number is counted from the run's own records
(1_files, 2_evidence, 2_searches, 3_decisions, 4_checks, 5_review, 9_llm_calls, _status).
"""
from __future__ import annotations

import io
import os
import re
from collections import Counter
from typing import Dict, List, Optional

import pandas as pd

from dmv_agentic import read_json
from dmv_codebook import CODED_KEYS, CODING_GROUPS, FIELD, VARIABLES

# ─────────────────────────────────────────────────────────────────────────────
# Labels and groupings used in every table and chart
# ─────────────────────────────────────────────────────────────────────────────

RECORD_FILES = {"status": "_status.json", "files": "1_files.json", "evidence": "2_evidence.json",
                "searches": "2_searches.json", "decisions": "3_decisions.json", "checks": "4_checks.json",
                "review": "5_review.json", "calls": "9_llm_calls.json"}

# question types (for "missing by question type")
TYPE_LABEL = {"emdat_revision": "EM-DAT check", "yesno_date": "EM-DAT check", "description": "Description",
              "yesno": "Yes/No", "level": "Level (High–None)", "list": "List (actors, aid)", "text": "Text"}

# model-call stages, grouped into the steps of the graph
STAGE_GROUP = {"relevance check": "Relevance check", "broad read": "Broad read", "code": "Coding (round 1)",
               "targeted search: queries": "Targeted search rounds", "targeted search": "Targeted search rounds",
               "re-code": "Targeted search rounds", "verification: checks": "Verification",
               "verification: own search": "Verification", "response": "Response to challenges"}
STAGE_ORDER = ["Relevance check", "Broad read", "Coding (round 1)", "Targeted search rounds", "Verification",
               "Response to challenges"]
FOUND_BY_ORDER = ["broad read", "coder search", "verifier search"]
ROUTES = ["must review", "should review", "audit", "accepted"]
GROUP_OF = {k: g for g, ks in CODING_GROUPS for k in ks}
MISSING_TEXT = {"--", "-", "", "-9", "n/a"}


def short_item(k: str) -> str:
    """'20_gov_info_level' -> '20 gov info level' (chart labels)."""
    n, rest = k.split("_", 1)
    return f"{n} {rest.replace('_', ' ')}"


def is_missing(v) -> bool:
    if v is None:
        return True
    if isinstance(v, list):
        return not [x for x in v if str(x).strip() and str(x).strip() not in MISSING_TEXT]
    return str(v).strip().lower() in MISSING_TEXT


def value_text(v) -> str:
    if isinstance(v, list):
        return "; ".join(map(str, v)) if v else "[] (none listed)"
    return "" if v is None else str(v)


def event_label(disno: str, events=None) -> str:
    """'1987-0132 Flood Jul 1987' (falls back to the Dis No)."""
    e = getattr(events, "by_disno", {}).get(disno) if events is not None else None
    if not e:
        return disno
    y, m, _ = e.get("start_parts") or (None, None, None)
    month = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][m - 1] if m else ""
    return f"{disno[:9]} {e.get('type') or ''} {month} {y or ''}".strip()


def reason_kind(r: str) -> str:
    """Routing reasons without the case details ('unresolved challenge K30' -> 'unresolved challenge')."""
    r = re.sub(r"\bK\d+(,\s*K\d+)*", "", r)
    r = re.sub(r"\s*\(.*$", "", r)
    r = re.sub(r"value changed \d+ times", "value changed more than once", r)
    r = re.sub(r"^no answer from the model.*", "no answer from the model", r)
    r = re.sub(r"^budget reached.*", "budget reached", r)
    return r.strip(" ;:")


# ═════════════════════════════════════════════════════════════════════════════
# 1. Reading the run
# ═════════════════════════════════════════════════════════════════════════════

def finished_events(storage, run) -> List[str]:
    """Events finished in this run (from run_summary.json, else from each event's _status.json)."""
    summ = read_json(storage, storage.join(run.folder, "run_summary.json"), default=[]) or []
    ds = [s["disno"] for s in summ if s.get("finished")]
    if ds:
        return ds
    out = []
    for e in storage.list_entries(run.folder):
        if e["is_dir"] and re.fullmatch(r"\d{4}-\d{4}-[A-Z]{3}", e["name"]):
            st = read_json(storage, storage.join(e["path"], "_status.json"), default={}) or {}
            if st.get("finished"):
                out.append(e["name"])
    return sorted(out)


def collect_run(storage, run, disnos: Optional[List[str]] = None, progress=print) -> dict:
    """Reads the record files of each finished event (or of `disnos`)."""
    disnos = disnos or finished_events(storage, run)
    data = {"run": run.name, "settings": run.settings_record or {}, "events": {}}
    for d in disnos:
        data["events"][d] = {k: read_json(storage, storage.join(run.folder, d, fn), default=None)
                             for k, fn in RECORD_FILES.items()}
        if progress:
            progress(f"read {d}")
    return data


def read_comparison(storage, run) -> Optional[Dict[str, pd.DataFrame]]:
    """The sheets of <run>/AI_vs_human.xlsx (made by DMV_5), or None."""
    path = storage.join(run.folder, "AI_vs_human.xlsx")
    if not storage.exists(path):
        return None
    return pd.read_excel(io.BytesIO(storage.read_bytes(path)), sheet_name=None)


# ═════════════════════════════════════════════════════════════════════════════
# 2. Tables
# ═════════════════════════════════════════════════════════════════════════════

def _event_row(d: str, rec: dict, label: str) -> dict:
    st = rec["status"] or {}
    files = rec["files"] or []
    ev = {e["source_id"]: e for e in (rec["evidence"] or [])}
    calls = rec["calls"] or []
    checks = rec["checks"] or []
    decisions = rec["decisions"] or []
    searches = rec["searches"] or []
    assigned = {f["document_id"] for f in files}
    cited = {c["source_id"] for x in decisions for c in x["history"][-1].get("evidence_used", [])}
    cited_docs = {ev[s]["document_id"] for s in cited if s in ev}
    challenges = [c for c in checks if c["type"] == "challenge"]
    outcome = Counter(str(c.get("outcome") or "") for c in challenges)
    stage = Counter(STAGE_GROUP.get(c.get("stage"), c.get("stage")) for c in calls)
    routes = Counter(x.get("route") for x in decisions)
    row = {
        "event": label, "Dis No": d,
        # documents
        "documents_assigned": len(files),
        "documents_relevant": sum(1 for f in files if f["status"] == "read"),
        # model calls
        "llm_calls": len(calls), "failed_calls": sum(1 for c in calls if not c.get("ok")),
        **{f"calls: {s}": stage.get(s, 0) for s in STAGE_ORDER},
        # searches
        "searches": len(searches), "searches_by_coder": sum(1 for s in searches if s["by"] == "coder"),
        "searches_by_verifier": sum(1 for s in searches if s["by"] == "verifier"),
        # verifier
        "challenges": len(challenges),
        "challenges_accepted": sum(v for k, v in outcome.items() if k.startswith("accepted")),
        "challenges_kept": sum(v for k, v in outcome.items() if k.startswith(("kept", "unresolved"))),
        "challenges_dropped": sum(v for k, v in outcome.items() if k.startswith("dropped")),
        # decisions
        "answers_recorded": sum(len(x["history"]) for x in decisions),
        "values_changed": sum((x.get("signals") or {}).get("n_changes", 0) for x in decisions),
        "items_missing": sum(1 for x in decisions if is_missing(x.get("final"))),
        **{f"route: {r}": routes.get(r, 0) for r in ROUTES},
        # evidence
        "quotes_recorded": len(ev), "quotes_unverified": sum(1 for e in ev.values() if e["status"] == "unverified"),
        "quotes_cited": len(cited), "documents_cited": len(cited_docs),
        "documents_cited_outside_event": len(cited_docs - assigned),
        # cost
        "input_tokens": sum(c.get("input_tokens", 0) for c in calls),
        "cached_tokens": sum(c.get("cached_tokens", 0) for c in calls),
        "output_tokens": sum(c.get("output_tokens", 0) for c in calls),
        "cost_usd": round(sum(c.get("cost_usd", 0) for c in calls), 3), "minutes": st.get("minutes"),
    }
    row["relevant_share"] = round(row["documents_relevant"] / row["documents_assigned"], 3) if files else None
    return row


def _item_rows(d: str, rec: dict, label: str) -> List[dict]:
    checks = rec["checks"] or []
    reviews = rec["review"] or []
    rows = []
    for x in rec["decisions"] or []:
        k = x["variable"]
        h = x["history"][-1]
        s = x.get("signals") or {}
        mine = [c for c in checks if c["variable"] == k and c["type"] == "challenge"]
        rows.append({
            "event": label, "Dis No": d, "item": k, "item_label": short_item(k), "question": x["question"],
            "group": GROUP_OF.get(k), "type": TYPE_LABEL.get(VARIABLES[k]["kind"], VARIABLES[k]["kind"]),
            "final_answer": value_text(x.get("final")), "missing": is_missing(x.get("final")),
            "route": x.get("route"), "confident (accepted or audit)": x.get("route") in ("accepted", "audit"),
            "reasons": "; ".join(s.get("reasons", [])),
            "answers_recorded": len(x["history"]), "values_changed": s.get("n_changes", 0),
            "quotes_cited": len(h.get("evidence_used", [])), "independent_documents": s.get("independent_documents"),
            "outside_only": s.get("outside_only"), "verifier_verdict": s.get("verifier_verdict"),
            "challenges": len(mine), "challenge_outcomes": "; ".join(str(c.get("outcome")) for c in mine),
            "reviewed": any(r["variable"] == k for r in reviews),
            "list_entries": len(x["final"]) if isinstance(x.get("final"), list) else None})
    return rows


def _summary(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    out = []
    for c in cols:
        s = pd.to_numeric(df[c], errors="coerce").dropna()
        if len(s):
            out.append({"measure": c, "events": len(s), "total": round(s.sum(), 3), "mean": round(s.mean(), 2),
                        "median": round(s.median(), 2), "min": round(s.min(), 2), "max": round(s.max(), 2)})
    return pd.DataFrame(out)


def build_tables(data: dict, events=None, comparison: Optional[Dict[str, pd.DataFrame]] = None) -> Dict[str, pd.DataFrame]:
    """All report tables. Keys are the sheet names of run_report.xlsx."""
    labels = {d: event_label(d, events) for d in data["events"]}
    ev_rows, item_rows, ch_rows, src_rows, call_rows = [], [], [], [], []
    for d, rec in data["events"].items():
        ev_rows.append(_event_row(d, rec, labels[d]))
        item_rows += _item_rows(d, rec, labels[d])
        resp = {c["response"]["responds_to"]: c["response"] for c in rec["checks"] or []
                if c["type"] == "response" and (c.get("response") or {}).get("responds_to")}
        for c in rec["checks"] or []:
            if c["type"] == "challenge":
                ch = c.get("challenge") or {}
                ch_rows.append({"event": labels[d], "item": c["variable"], "item_label": short_item(c["variable"]),
                                "claim": ch.get("claim"), "proposed_value": value_text(ch.get("proposed_value")),
                                "quotes_cited": len(ch.get("source_ids") or []),
                                "coder_decision": (resp.get(c["check_id"]) or {}).get("decision"),
                                "outcome": c.get("outcome")})
        ev = rec["evidence"] or []
        for fb in FOUND_BY_ORDER:
            sub = [e for e in ev if e["found_by"] == fb]
            src_rows.append({"event": labels[d], "found_by": fb, "quotes": len(sub),
                             "unverified": sum(1 for e in sub if e["status"] == "unverified"),
                             "documents": len({e["document_id"] for e in sub})})
        for c in rec["calls"] or []:
            call_rows.append({"event": labels[d], "stage": STAGE_GROUP.get(c.get("stage"), c.get("stage")),
                              "input_tokens": c.get("input_tokens", 0), "cached_tokens": c.get("cached_tokens", 0),
                              "output_tokens": c.get("output_tokens", 0), "cost_usd": c.get("cost_usd", 0),
                              "seconds": c.get("seconds", 0), "ok": c.get("ok")})
    events_df = pd.DataFrame(ev_rows)
    items = pd.DataFrame(item_rows)
    t: Dict[str, pd.DataFrame] = {}

    # About
    cod = data["settings"].get("coding", {})
    t["About"] = pd.DataFrame([
        ("run", data["run"]), ("events", len(ev_rows)),
        ("coder / verifier", f"{cod.get('coder_model')} ({cod.get('coder_effort')}) / {cod.get('verifier_model')} "
                             f"({cod.get('verifier_effort')})"),
        ("codebook / prompts", f"{cod.get('codebook_version')} / {cod.get('prompt_version')}"),
        ("search rounds / audit share", f"{cod.get('max_targeted_rounds')} / {cod.get('audit_share')}"),
        ("confident", "an answer routed 'accepted' or 'audit' (no rule flagged it for review)"),
        ("missing", "final answer '--' or an empty list (no evidence found after the search rounds)"),
        ("quotes_cited", "distinct quotes (source_ids) cited by the final answers"),
        ("answers_recorded", "answers written in all rounds (round 1, re-coding, responses to challenges)"),
        ("cost_usd", "tokens x the prices entered in DMV_4 (check them)")], columns=["item", "value"])

    # Process: per event, and its distribution over events
    t["Events"] = events_df
    num = [c for c in events_df.columns if c not in ("event", "Dis No")]
    t["Events_summary"] = _summary(events_df, num)
    calls = pd.DataFrame(call_rows)
    if len(calls):
        g = calls.groupby(["event", "stage"]).agg(calls=("ok", "size"), input_tokens=("input_tokens", "sum"),
                                                   cached_tokens=("cached_tokens", "sum"),
                                                   output_tokens=("output_tokens", "sum"),
                                                   cost_usd=("cost_usd", "sum"), seconds=("seconds", "sum"))
        t["Calls_by_stage"] = g.round(3).reset_index()

    # Evidence
    t["Evidence_by_source"] = pd.DataFrame(src_rows)

    # Items: every answer, then per item across events
    t["Items"] = items
    if len(items):
        g = items.groupby("item")
        summ = pd.DataFrame({
            "item_label": g["item_label"].first(), "group": g["group"].first(), "type": g["type"].first(),
            "events": g.size(), "missing": g["missing"].sum(),
            **{r: g["route"].apply(lambda s, r=r: int((s == r).sum())) for r in ROUTES},
            "confident": g["confident (accepted or audit)"].sum(),
            "mean_quotes_cited": g["quotes_cited"].mean().round(2),
            "mean_independent_documents": g["independent_documents"].mean().round(2),
            "challenges": g["challenges"].sum(),
            "challenges_accepted": g["challenge_outcomes"].apply(lambda s: sum(x.count("accepted") for x in s)),
            "verifier_not_supported": g["verifier_verdict"].apply(lambda s: int((s == "not supported").sum())),
            "values_changed": g["values_changed"].sum()})
        summ["missing_share"] = (summ["missing"] / summ["events"]).round(3)
        summ["confident_share"] = (summ["confident"] / summ["events"]).round(3)
        summ = summ.reindex([k for k in CODED_KEYS if k in summ.index])
        t["Item_summary"] = summ.reset_index()
        t["Most_confident_items"] = (summ.reset_index()
                                     .sort_values(["confident_share", "mean_independent_documents"], ascending=False)
                                     [["item", "type", "events", "confident", "confident_share", "missing_share",
                                       "mean_quotes_cited", "mean_independent_documents"]])
        bt = items.groupby("type").agg(answers=("missing", "size"), missing=("missing", "sum"),
                                       confident=("confident (accepted or audit)", "sum"))
        bt["missing_share"] = (bt["missing"] / bt["answers"]).round(3)
        bt["confident_share"] = (bt["confident"] / bt["answers"]).round(3)
        t["Missing_by_type"] = bt.reset_index()
        rr = [{"route": r["route"], "reason": reason_kind(x)} for _, r in items.iterrows()
              for x in str(r["reasons"]).split("; ") if x and x != "nan"]
        if rr:
            t["Route_reasons"] = (pd.DataFrame(rr).value_counts().rename("answers").reset_index()
                                  .sort_values(["route", "answers"], ascending=[True, False]))
    if ch_rows:
        t["Challenges"] = pd.DataFrame(ch_rows)

    # AI versus human (from DMV_5's AI_vs_human.xlsx)
    if comparison is not None and "Items" in comparison and len(comparison["Items"]):
        ci = comparison["Items"].copy()
        ci["type"] = ci["item"].map(lambda k: TYPE_LABEL.get(VARIABLES.get(k, {}).get("kind"), "?"))
        t["AI_vs_human_items"] = ci
        coded = ci[ci["type"].isin(["Yes/No", "Level (High–None)"])]
        if len(coded):
            cat = coded.groupby(["item", "comparison"]).size().unstack(fill_value=0)
            t["AI_vs_human_by_item"] = cat.reindex([k for k in CODED_KEYS if k in cat.index]).reset_index()
            by_t = coded.groupby("type")["comparison"].value_counts().unstack(fill_value=0)
            by_t["answers"] = by_t.sum(axis=1)
            by_t["agree_share"] = (by_t.get("agree", 0) / by_t["answers"]).round(3)
            both = by_t["answers"] - by_t.get("one side missing", 0) - by_t.get("AI -- / human No (0)", 0) \
                - by_t.get("AI No (0) / human --", 0)
            by_t["agree_share_when_both_coded"] = (by_t.get("agree", 0) / both.where(both > 0)).round(3)
            t["AI_vs_human_by_type"] = by_t.reset_index()
        if "Lists" in comparison and len(comparison["Lists"]):
            li = comparison["Lists"].groupby("item")[["AI entries", "human entries", "matched"]].sum()
            li["human_entries_found_share"] = (li["matched"] / li["human entries"].where(li["human entries"] > 0)).round(3)
            t["AI_vs_human_lists"] = li.reindex([k for k in CODED_KEYS if k in li.index]).reset_index()
    return t


# ═════════════════════════════════════════════════════════════════════════════
# 3. Charts (static PNGs for Word and slides)
# ═════════════════════════════════════════════════════════════════════════════
# Colours: the dataviz reference palette — categorical hues in fixed order; status colours only for review routes;
# a blue–grey–orange diverging scale for agreement with the human coders.

INK, INK2, GRID, AXIS = "#191919", "#666666", "#e7e7e7", "#c2c2c2"
SERIES = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
ROUTE_COLOR = {"must review": "#dc3c3d", "should review": "#fbb315", "audit": "#257de0", "accepted": "#0aac23"}
AGREE_ORDER = [("agree", "#1b64be"), ("one level apart", "#84b9f3"), ("-- vs No (0)", "#d4d4d4"),
               ("one side missing", "#f9b48f"), ("disagree", "#e76624")]


def _plt():
    import matplotlib.pyplot as plt
    plt.rcParams.update({"font.size": 9.5, "axes.titlesize": 11, "axes.titleweight": "bold", "axes.titlelocation": "left",
                         "text.color": INK, "axes.labelcolor": INK2, "xtick.color": INK2, "ytick.color": INK2,
                         "axes.edgecolor": AXIS, "figure.dpi": 100, "savefig.dpi": 200, "legend.frameon": False})
    return plt


def _style(ax, value_axis="x", integer=True):
    """Recessive axes and grid; whole-number ticks on count axes."""
    from matplotlib.ticker import MaxNLocator
    if integer:
        (ax.xaxis if value_axis == "x" else ax.yaxis).set_major_locator(MaxNLocator(integer=True, nbins=6))
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.spines["left"].set_color(AXIS)
    ax.spines["bottom"].set_color(AXIS)
    ax.grid(axis=value_axis, color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)
    ax.tick_params(length=0)


def _hstack(ax, labels, parts: Dict[str, List[float]], colors: Dict[str, str], totals=True):
    """Horizontal stacked bars with a 1.5-pt surface gap between segments."""
    left = [0.0] * len(labels)
    for name, vals in parts.items():
        ax.barh(labels, vals, left=left, color=colors[name], edgecolor="white", linewidth=1.5, height=0.62, label=name)
        left = [a + b for a, b in zip(left, vals)]
    if totals and len(labels) <= 30:
        for y, v in enumerate(left):
            ax.text(v, y, f" {v:,.0f}", va="center", ha="left", color=INK2, fontsize=8.5)
    ax.invert_yaxis()


def _legend_top(ax, ncol):
    ax.legend(loc="lower left", bbox_to_anchor=(0, 1.0), ncol=ncol, fontsize=8.5, handlelength=1.2,
              columnspacing=1.2, borderaxespad=0.3)


def _n(k: int, word="event") -> str:
    return f"n = {k} {word}{'' if k == 1 else 's'}"


def build_figures(t: Dict[str, pd.DataFrame]) -> Dict[str, object]:
    """Figures keyed by file name (fig01_… .png). Each has a title saying what it shows and its n."""
    plt = _plt()
    figs = {}
    ev = t["Events"]
    n = len(ev)
    labels = list(ev["event"])
    h = max(2.2, 0.42 * n + 1.3)

    # 1. Documents assigned and judged relevant, per event
    fig, ax = plt.subplots(figsize=(7.5, h))
    y = range(n)
    ax.barh([i - 0.2 for i in y], ev["documents_assigned"], height=0.38, color="#84b9f3", label="assigned to the event")
    ax.barh([i + 0.2 for i in y], ev["documents_relevant"], height=0.38, color=SERIES[0], label="judged relevant (read in full)")
    for i, (a, r) in enumerate(zip(ev["documents_assigned"], ev["documents_relevant"])):
        ax.text(a, i - 0.2, f" {a:,}", va="center", fontsize=8.5, color=INK2)
        ax.text(r, i + 0.2, f" {r:,}", va="center", fontsize=8.5, color=INK2)
    ax.set_yticks(list(y), labels)
    ax.invert_yaxis()
    ax.set_xlabel("documents (articles and reports)")
    _style(ax)
    _legend_top(ax, 2)
    ax.set_title(f"Documents per event ({_n(n)})", pad=24)
    figs["fig01_documents_per_event"] = fig

    # 2. Model calls by step, per event
    fig, ax = plt.subplots(figsize=(7.5, h))
    parts = {s: list(ev[f"calls: {s}"]) for s in STAGE_ORDER}
    _hstack(ax, labels, parts, dict(zip(STAGE_ORDER, SERIES)))
    ax.set_xlabel("model calls")
    _style(ax)
    _legend_top(ax, 3)
    ax.set_title(f"Model calls by step of the coder–verifier graph ({_n(n)})", pad=38)
    figs["fig02_model_calls_by_step"] = fig

    # 3. Distribution of process measures over events (small multiples: each panel its own scale)
    metrics = [("documents_relevant", "Relevant documents"), ("llm_calls", "Model calls"), ("searches", "Searches"),
               ("challenges", "Verifier challenges"), ("quotes_recorded", "Quotes recorded"),
               ("quotes_cited", "Quotes cited by answers"), ("answers_recorded", "Answers recorded (all rounds)"),
               ("cost_usd", "Cost (USD)")]
    fig, axes = plt.subplots(2, 4, figsize=(10, 4.6))
    import random as _r
    rnd = _r.Random(1)
    for ax, (col, title) in zip(axes.flat, metrics):
        vals = pd.to_numeric(ev[col], errors="coerce").dropna()
        xs = [rnd.uniform(-0.12, 0.12) for _ in vals]
        ax.scatter(xs, vals, s=34, color=SERIES[0], edgecolor="white", linewidth=1.2, zorder=3)
        if len(vals):
            med = vals.median()
            ax.hlines(med, -0.3, 0.3, color=INK, linewidth=1.5, zorder=4)
            ax.text(0.33, med, f"median {med:,.3g}" if col == "cost_usd" else f"median {med:,.0f}",
                    va="center", fontsize=8, color=INK)
        ax.set_xlim(-0.45, 0.95)
        ax.set_xticks([])
        ax.set_ylim(0, (float(vals.max()) if len(vals) else 1) * 1.15 or 1)   # headroom so no dot is clipped
        ax.set_title(title, fontsize=9.5, fontweight="normal")
        _style(ax, "y", integer=(col != "cost_usd"))
    fig.suptitle(f"Per-event distribution of process measures (each dot is one event; {_n(n)})", x=0.01, ha="left",
                 fontsize=11, fontweight="bold")
    fig.tight_layout()
    figs["fig03_process_measures_distribution"] = fig

    # 4. Quotes recorded, by how they were found
    src = t["Evidence_by_source"]
    fig, ax = plt.subplots(figsize=(7.5, h))
    parts = {fb: [int(src[(src.event == e) & (src.found_by == fb)]["quotes"].sum()) for e in labels] for fb in FOUND_BY_ORDER}
    _hstack(ax, labels, parts, dict(zip(FOUND_BY_ORDER, SERIES)))
    unv = int(src["unverified"].sum())
    ax.set_xlabel("quotes recorded in the evidence ledger")
    _style(ax)
    _legend_top(ax, 3)
    ax.set_title(f"Evidence recorded, by how it was found ({_n(n)}; {unv} quotes not found on their page)", pad=24)
    figs["fig04_evidence_by_how_found"] = fig

    # 5. Review route of each item across events (sorted: most often confident first)
    if "Item_summary" in t:
        s = t["Item_summary"].sort_values(["confident_share", "item"], ascending=[False, True])
        fig, ax = plt.subplots(figsize=(7.5, 0.27 * len(s) + 1.6))
        _hstack(ax, list(s["item_label"]), {r: list(s[r]) for r in ROUTES}, ROUTE_COLOR, totals=False)
        ax.set_xlabel("events")
        ax.set_xlim(0, n)
        _style(ax)
        _legend_top(ax, 4)
        ax.set_title(f"Review route of each item ({_n(n)}; top = most often accepted)", pad=24)
        figs["fig05_review_route_by_item"] = fig

        # 6. Missing answers by question type
        m = t["Missing_by_type"].sort_values("missing_share")
        fig, ax = plt.subplots(figsize=(7.5, 0.4 * len(m) + 1.2))
        ax.barh(m["type"], m["missing_share"] * 100, color=SERIES[0], height=0.6)
        for i, (sh, a, b) in enumerate(zip(m["missing_share"], m["missing"], m["answers"])):
            ax.text(sh * 100, i, f" {sh:.0%} ({a} of {b})", va="center", fontsize=8.5, color=INK2)
        ax.set_xlim(0, 105)
        ax.set_xlabel("% of answers missing ('--' or empty list)")
        _style(ax, integer=False)
        ax.set_title(f"Missing answers by question type ({_n(n)})")
        figs["fig06_missing_by_question_type"] = fig

    # 7. Verifier challenges by item and outcome
    if "Challenges" in t:
        c = t["Challenges"].copy()
        c["outcome_group"] = c["outcome"].fillna("").map(
            lambda o: "accepted (answer changed)" if o.startswith("accepted") else
            "dropped (no verified evidence)" if o.startswith("dropped") else "kept by the coder (unresolved)")
        order = ["accepted (answer changed)", "kept by the coder (unresolved)", "dropped (no verified evidence)"]
        tab = c.groupby(["item", "outcome_group"]).size().unstack(fill_value=0).reindex(columns=order, fill_value=0)
        tab = tab.reindex([k for k in CODED_KEYS if k in tab.index])
        fig, ax = plt.subplots(figsize=(7.5, 0.3 * len(tab) + 1.6))
        _hstack(ax, [short_item(k) for k in tab.index], {o: list(tab[o]) for o in order}, dict(zip(order, SERIES)))
        ax.set_xlabel("challenges")
        _style(ax)
        _legend_top(ax, 3)
        ax.set_title(f"Verifier challenges by item and outcome ({len(c)} challenges, {_n(n)})", pad=24)
        figs["fig07_challenges_by_item"] = fig

    # 8. AI versus human code sheets, Yes/No and level items
    if "AI_vs_human_by_item" in t:
        a = t["AI_vs_human_by_item"].set_index("item")
        merged = pd.DataFrame({
            "agree": a.get("agree", 0), "one level apart": a.get("one level apart", 0),
            "-- vs No (0)": a.get("AI -- / human No (0)", 0) + a.get("AI No (0) / human --", 0),
            "one side missing": a.get("one side missing", 0), "disagree": a.get("disagree", 0)}, index=a.index)
        ne = int(t["AI_vs_human_items"]["Dis No"].nunique())
        fig, ax = plt.subplots(figsize=(7.5, 0.3 * len(merged) + 1.6))
        _hstack(ax, [short_item(k) for k in merged.index], {k: list(merged[k]) for k, _ in AGREE_ORDER},
                dict(AGREE_ORDER), totals=False)
        ax.set_xlabel("events with a human code sheet")
        ax.set_xlim(0, ne)
        _style(ax)
        _legend_top(ax, 5)
        ax.set_title(f"AI versus human code sheets: Yes/No and level items ({_n(ne)})", pad=24)
        figs["fig08_ai_vs_human_by_item"] = fig

    # 9. AI versus human: actor lists
    if "AI_vs_human_lists" in t:
        li = t["AI_vs_human_lists"]
        fig, ax = plt.subplots(figsize=(7.5, 0.55 * len(li) + 1.4))
        yy = list(range(len(li)))
        for j, (col, lab) in enumerate([("human entries", "human entries"), ("AI entries", "AI entries"),
                                        ("matched", "matched (same actor)")]):
            ax.barh([v + (j - 1) * 0.26 for v in yy], li[col], height=0.24, color=SERIES[j], label=lab)
        ax.set_yticks(yy, [short_item(k) for k in li["item"]])
        ax.invert_yaxis()
        ax.set_xlabel("list entries, summed over events")
        _style(ax)
        _legend_top(ax, 3)
        ax.set_title("AI versus human code sheets: actor and aid lists", pad=24)
        figs["fig09_ai_vs_human_lists"] = fig
    for f in figs.values():
        try:
            f.tight_layout()
        except Exception:
            pass
    return figs


# ═════════════════════════════════════════════════════════════════════════════
# 4. Saving
# ═════════════════════════════════════════════════════════════════════════════

def save_report(storage, run, tables: Dict[str, pd.DataFrame], figs: Dict[str, object],
                local_dir: Optional[str] = None, folder_name: str = "report") -> dict:
    """Writes <run>/report/run_report.xlsx and one PNG per figure (200 dpi); also to local_dir if given."""
    folder = storage.join(run.folder, folder_name)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in tables.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for j, col in enumerate(df.columns, 1):
                width = min(max([len(str(col))] + [len(str(v)) for v in df[col].head(200)]) + 2, 60)
                ws.column_dimensions[ws.cell(1, j).column_letter].width = width
            ws.freeze_panes = "B2"
    files = {"run_report.xlsx": buf.getvalue()}
    for name, fig in figs.items():
        b = io.BytesIO()
        fig.savefig(b, format="png", bbox_inches="tight", facecolor="white")
        files[f"{name}.png"] = b.getvalue()
    for fn, data in files.items():
        storage.write_bytes(storage.join(folder, fn), data)
        if local_dir:
            os.makedirs(local_dir, exist_ok=True)
            with open(os.path.join(local_dir, fn), "wb") as f:
                f.write(data)
    return {"folder": folder, "files": sorted(files), "local_dir": local_dir}

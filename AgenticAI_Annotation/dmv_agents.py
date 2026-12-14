"""
DMV Lab — AI coding: the coder and the verifier, in rounds controlled by written rules (design v2.1, sections 6.2–6.5;
build plan steps 4–6).

For one event, a LangGraph graph runs:

    relevance check -> broad read -> code (round 1) -> loop controller -+-> targeted search round (2, 3) -+
                                                                        |      (back to the controller) <-+
                                                                        +-> verification -> response -> routing

Every step writes through EventRecords (0_timeline, 1_files, 2_evidence, 2_searches, 3_decisions, 4_checks and
9_llm_calls): code assigns every quote's source_id and checks it against its page; agents only return quotes and pages.

    llm = OpenAIClient(cs)                       # or SimulatedLLM() for a dry run that costs nothing
    summary = code_event(storage, settings, cs, run, corpus, events, "1988-0242-BGD", llm)
"""
from __future__ import annotations

import concurrent.futures as cf
import datetime
import threading
import json
import random
import re
import time
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional, TypedDict

from dmv_agentic import (EventRecords, RunRecords, Settings, fold, norm_for_match, read_json, secret, stable_hash,
                         to_number, utc_now, write_json)
from dmv_codebook import (CODEBOOK_VERSION, CODED_KEYS, CODING_GROUPS, COW_CODES, FIELD, VARIABLES, codebook_text,
                          variable_block)

PROMPT_VERSION = "2026.12.11"
MISSING = "--"
JUDGMENT_KEYS = {"20_gov_info_level", "23_relief_goods_level", "32_gov_response_failure",
                 "33_gov_outside_coordination_level", "34_gov_coordination_of_aid_actors",
                 "40_reconstruction_resources_level"}
EMDAT_REVISION_KEYS = {"01_disaster_dates", "10_total_deaths", "11_total_affected", "15_declaration_of_disaster",
                       "14_appeal_intl_assistance"}


# ═════════════════════════════════════════════════════════════════════════════
# 1. Settings for AI coding (stored in run_settings.json under "coding")
# ═════════════════════════════════════════════════════════════════════════════

@dataclass
class CodingSettings:
    corpus_run: str                                  # the corpus-preparation run whose documents are coded
    coder_model: str = "gpt-6.1-terra"
    coder_effort: str = "medium"
    verifier_model: str = "gpt-6.1-terra"
    verifier_effort: str = "medium"
    relevance_model: str = "gpt-6.1-terra"
    relevance_effort: str = "low"
    max_targeted_rounds: int = 2                     # section 12
    queries_per_question: int = 3
    results_per_query: int = 8                       # page windows read per query (event documents)
    outside_results: int = 3                         # ... plus this many from the rest of the country corpus
    targeted_windows_per_item: int = 8
    weak_support_pieces: int = 1                     # a Yes/No/level resting on <= this many independent documents is weak
    verifier_queries_per_item: int = 2
    verifier_windows_per_group: int = 12
    relevance_batch: int = 12                        # documents per relevance-check call
    relevance_chars: int = 1500                      # characters of each document shown to the relevance check
    read_batch_pages: int = 12                       # pages per reading call (page windows packed together)
    read_batch_chars: int = 30000
    max_evidence_per_item: int = 40                  # quotes shown per item when coding
    max_actors_per_item: int = 150
    audit_share: float = 0.15                        # share of accepted answers drawn for the audit (spot-check) list
    random_seed: int = 20261211
    max_parallel: int = 6
    max_llm_calls_per_event: int = 2500
    max_cost_per_event: float = 60.0                 # USD; the event stops early and goes to review beyond it
    max_output_tokens: int = 16000
    request_timeout: int = 300
    max_attempts: int = 3
    price: Dict[str, float] = field(default_factory=lambda: {"input": 2.00, "cached_input": 0.20, "output": 10.00})
    prompt_version: str = PROMPT_VERSION
    codebook_version: str = CODEBOOK_VERSION

    def for_record(self) -> dict:
        return asdict(self)


# ═════════════════════════════════════════════════════════════════════════════
# 2. Model clients: OpenAI (Responses API, structured outputs) and a simulated model for dry runs
# ═════════════════════════════════════════════════════════════════════════════

_SIGNALS = ("unsupported", "unknown parameter", "unrecognized", "not supported", "unexpected keyword", "invalid schema")
_DROPPABLE = ("prompt_cache_breakpoint", "prompt_cache_options", "prompt_cache_key", "reasoning")


class OpenAIClient:
    """One call = instructions (system) + a cached prefix (the codebook) + the task; returns parsed JSON.
    Rejected optional parameters are switched off for the rest of the run, as in the code-sheet notebook."""

    def __init__(self, cs: CodingSettings, api_key_name: str = "OPENAI_API_KEY_DMV"):
        from openai import OpenAI
        self.cs = cs
        self.client = OpenAI(api_key=secret(api_key_name), timeout=cs.request_timeout)
        self.unsupported, self.strict = set(), True

    def _body(self, model, effort, system, prefix, user, schema, name, max_out):
        explicit = not ({"prompt_cache_breakpoint", "prompt_cache_options"} & self.unsupported)
        pre = {"type": "input_text", "text": prefix}
        if explicit:
            pre["prompt_cache_breakpoint"] = {"mode": "explicit"}
        body = {"model": model,
                "input": [{"role": "system", "content": system},
                          {"role": "user", "content": [pre, {"type": "input_text", "text": user}]}],
                "max_output_tokens": max_out,
                "text": {"format": {"type": "json_schema", "name": name, "schema": schema, "strict": True}
                         if self.strict else {"type": "json_object"}}}
        if explicit:
            body["prompt_cache_options"] = {"mode": "explicit", "ttl": "30m"}
        if "prompt_cache_key" not in self.unsupported:
            body["prompt_cache_key"] = "dmv-" + stable_hash(system + prefix, 16)
        if "reasoning" not in self.unsupported and effort:
            body["reasoning"] = {"effort": effort}
        return body

    def _adapt(self, msg: str) -> bool:
        low = msg.lower()
        if not any(s in low for s in _SIGNALS):
            return False
        if self.strict and ("schema" in low or "text.format" in low):
            self.strict = False
            return True
        for p in _DROPPABLE:
            if p not in self.unsupported and re.search(rf"(?<![a-z_]){re.escape(p)}(?![a-z_])", low):
                self.unsupported.add(p)
                return True
        return False

    @staticmethod
    def _parse(d: dict) -> dict:
        out = {"text": "", "refusal": None, "response_id": d.get("id"),
               "finish": (d.get("incomplete_details") or {}).get("reason") or d.get("status")}
        for blk in d.get("output") or []:
            if blk.get("type") == "message":
                for c in blk.get("content") or []:
                    if c.get("type") == "output_text":
                        out["text"] += c.get("text") or ""
                    elif c.get("type") == "refusal":
                        out["refusal"] = c.get("refusal")
        u = d.get("usage") or {}
        out["usage"] = {"input_tokens": u.get("input_tokens") or 0,
                        "cached_tokens": (u.get("input_tokens_details") or {}).get("cached_tokens") or 0,
                        "output_tokens": u.get("output_tokens") or 0,
                        "reasoning_tokens": (u.get("output_tokens_details") or {}).get("reasoning_tokens") or 0}
        return out

    def call(self, model, effort, system, prefix, user, schema, name, max_out=16000) -> dict:
        attempt, last, usage = 0, None, {}
        while attempt < self.cs.max_attempts:
            try:
                raw = self.client.responses.create(**self._body(model, effort, system, prefix, user, schema, name, max_out))
                r = self._parse(raw.model_dump())
                usage = r["usage"]
                if r["refusal"]:
                    return {"ok": False, "data": None, "usage": usage, "error": f"refusal: {r['refusal'][:200]}",
                            "response_id": r["response_id"]}
                if r["finish"] in ("max_output_tokens", "length", "incomplete"):
                    last, attempt = f"truncated ({r['finish']})", attempt + 1
                    max_out = int(max_out * 1.5)
                    continue
                data = _parse_json(r["text"])
                if isinstance(data, dict):
                    return {"ok": True, "data": data, "usage": usage, "error": None, "response_id": r["response_id"]}
                last, attempt = "invalid JSON", attempt + 1
            except Exception as e:                                   # network errors, rate limits, rejected params
                if self._adapt(str(e)):
                    continue
                last, attempt = f"{type(e).__name__}: {str(e)[:300]}", attempt + 1
                if attempt < self.cs.max_attempts:
                    time.sleep(min(2 ** attempt * 2, 60) + random.uniform(0, 1))
        return {"ok": False, "data": None, "usage": usage, "error": last, "response_id": None}


def _parse_json(text):
    s = (text or "").strip()
    if s.startswith("```"):
        s = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", s)
    try:
        return json.loads(s)
    except Exception:
        m = re.search(r"\{.*\}", s, re.DOTALL)
        try:
            return json.loads(m.group(0)) if m else None
        except Exception:
            return None


class SimulatedLLM:
    """A stand-in model for dry runs: finds keyword sentences in the pages and answers with them. It costs nothing and
    tests storage, records, quote checks, rounds, routing, the review workbook and the export — not coding quality."""

    KEYWORDS = {"36_temporary_evacuations": ("evacuat", "yes", None), "21_shelters_provided": ("shelter", "yes", None),
                "24_gov_actors": ("army", "actor", "Army"), "26_ngo_actors": ("red cross", "actor", "Red Cross"),
                "27_io_actors": ("unicef", "actor", "UNICEF"), "28_other_states": ("japan", "actor", "Japan"),
                "30_gov_requested_outside_aid": ("appeal", "yes", None), "23_relief_goods_level": ("relief", "value", "Medium (2)"),
                "10_total_deaths": ("killed", "number", None), "25_officials_visited": ("visited", "actor", "President"),
                "20_gov_info_level": ("officials said", "value", "Medium (2)"), "29_aid_by_actor": ("million", "text", None)}

    def __init__(self):
        self.n = 0

    def call(self, model, effort, system, prefix, user, schema, name, max_out=16000) -> dict:
        self.n += 1
        usage = {"input_tokens": (len(prefix) + len(user) + len(system)) // 4, "cached_tokens": len(prefix) // 4,
                 "output_tokens": 300, "reasoning_tokens": 0}
        data = getattr(self, "_" + name)(user)
        return {"ok": True, "data": data, "usage": usage, "error": None, "response_id": f"sim-{self.n}"}

    @staticmethod
    def _docs_pages(user):
        """(document_id, page, sentence) for every sentence of the text part of a reading task."""
        out, did, page = [], None, None
        for line in user.split("\n"):
            m = re.match(r"=== DOCUMENT (.+?:[ar]\d+) \|", line)
            if m:
                did = m.group(1)
                continue
            m = re.match(r"\[page (\d+)\]", line)
            if m:
                page = int(m.group(1))
                continue
            if did and page:
                for s in re.split(r"(?<=[.!?])\s+", line):
                    if 40 <= len(s) <= 300:
                        out.append((did, page, s.strip()))
        return out

    def _relevance(self, user):
        ids = re.findall(r"^\[(.+?:[ar]\d+)\]", user, re.M)
        return {"documents": [{"document_id": d, "relevant": "yes" if i % 5 else "unsure", "why": "simulated"}
                              for i, d in enumerate(ids)]}

    def _evidence(self, user):
        ev, seen = [], Counter()
        for did, page, s in self._docs_pages(user):
            low = s.lower()
            for var, (kw, says, detail) in self.KEYWORDS.items():
                if kw in low and seen[var] < 3:
                    seen[var] += 1
                    ev.append({"document_id": did, "page": page, "quote": s, "quote_en": None, "variable": var,
                               "says": says, "detail": detail or (re.search(r"\d[\d,]*", s).group(0) if says == "number"
                                                                 and re.search(r"\d", s) else None),
                               "about_this_event": "yes"})
        if ev:                                                   # one invented quote, to exercise the quote check
            ev.append({**ev[0], "quote": "The minister flew to the moon to inspect the flood."})
        return {"evidence": ev}

    def _coding(self, user):
        items = re.findall(r"^\[(\d\d_[a-z_]+)\] ", user.split("EVIDENCE:")[0], re.M)
        ev = re.findall(r"^\[(.+?:p\d+:q\d+)\] item=(\S+)", user, re.M)
        out = []
        for k in dict.fromkeys(items):
            sids = [s for s, v in ev if v == k][:2]
            kind = VARIABLES[k]["kind"]
            if kind == "list":
                val = [VARIABLES[k].get("column", k)] if sids else []
            elif kind in ("level",):
                val = "Medium (2)" if sids else MISSING
            elif k == "05_brief_description":
                val = "A simulated description of the disaster."
            elif kind == "emdat_revision" or k == "14_appeal_intl_assistance":
                m = re.search(rf"EM-DAT value for {k}: (.*)", user)
                val = m.group(1).strip() if m else MISSING
            else:
                val = "Yes (1)" if sids else MISSING
            out.append({"variable": k, "value": val, "status": "answered" if sids or kind == "emdat_revision" else "missing",
                        "why": "simulated", "evidence_used": [{"source_id": s, "how_it_supports": "simulated"} for s in sids],
                        "evidence_not_used": []})
        return {"answers": out}

    def _queries(self, user):
        items = re.findall(r"^\[(\d\d_[a-z_]+)\]", user, re.M)
        return {"queries": [{"variable": k, "queries": list(VARIABLES[k].get("look_for", ["relief"]))[:2]}
                            for k in dict.fromkeys(items)]}

    def _verify(self, user):
        items = re.findall(r"^ITEM \[(\d\d_[a-z_]+)\]", user, re.M)
        sids = re.findall(r"^\s+\[(.+?:p\d+:q\d+)\]", user, re.M)
        return {"checks": [{"variable": k, "read": [{"source_id": s, "supports": "yes", "why": "simulated"} for s in sids[:1]],
                            "verdict": "supported" if sids else "no evidence to check",
                            "search": list(VARIABLES[k].get("look_for", []))[:1]} for k in items]}

    def _verify_read(self, user):
        ev = self._evidence(user)["evidence"][:4]
        for i, e in enumerate(ev, 1):
            e["local_id"] = f"n{i}"
        items = re.findall(r"^ITEM \[(\d\d_[a-z_]+)\] value: (.*)$", user, re.M)
        ch = []
        for k, v in items:
            if v.strip().strip('"') in (MISSING, "[]") and ev and VARIABLES[k]["kind"] == "yesno":
                ch.append({"variable": k, "claim": "simulated challenge", "proposed_value": "Yes (1)",
                           "source_ids": [ev[0]["local_id"]], "why": "simulated"})
                break
        return {"evidence": ev, "challenges": ch}

    def _respond(self, user):
        ids = re.findall(r"^CHALLENGE (K\d+)", user, re.M)
        return {"responses": [{"check_id": c, "decision": "accept" if i == 0 else "keep", "value": "Yes (1)",
                               "why": "simulated", "source_ids": re.findall(r"\[([^\[\]]+?:p\d+:q\d+)\]", user)[:1]}
                              for i, c in enumerate(ids)]}


# ═════════════════════════════════════════════════════════════════════════════
# 3. Output formats (strict JSON schemas)
# ═════════════════════════════════════════════════════════════════════════════

def _obj(props):
    return {"type": "object", "properties": props, "required": list(props), "additionalProperties": False}


_S = {"type": "string"}
_SN = {"anyOf": [{"type": "string"}, {"type": "null"}]}
_VAL = {"anyOf": [{"type": "string"}, {"type": "array", "items": {"type": "string"}}]}
_VAR = {"type": "string", "enum": CODED_KEYS}
_EVIDENCE_ITEM = {"document_id": _S, "page": {"type": "integer"}, "quote": _S, "quote_en": _SN, "variable": _VAR,
                  "says": {"type": "string", "enum": ["yes", "no", "value", "actor", "number", "text"]},
                  "detail": _SN, "about_this_event": {"type": "string", "enum": ["yes", "no", "unsure"]}}

SCHEMAS = {
    "relevance": _obj({"documents": {"type": "array", "items": _obj({
        "document_id": _S, "relevant": {"type": "string", "enum": ["yes", "no", "unsure"]}, "why": _S})}}),
    "evidence": _obj({"evidence": {"type": "array", "items": _obj(_EVIDENCE_ITEM)}}),
    "coding": _obj({"answers": {"type": "array", "items": _obj({
        "variable": _VAR, "value": _VAL, "status": {"type": "string", "enum": ["answered", "missing"]}, "why": _S,
        "evidence_used": {"type": "array", "items": _obj({"source_id": _S, "how_it_supports": _S})},
        "evidence_not_used": {"type": "array", "items": _obj({"source_id": _S, "why_not": _S})}})}}),
    "queries": _obj({"queries": {"type": "array", "items": _obj({"variable": _VAR, "queries": {"type": "array", "items": _S}})}}),
    "verify": _obj({"checks": {"type": "array", "items": _obj({
        "variable": _VAR,
        "read": {"type": "array", "items": _obj({"source_id": _S, "supports": {"type": "string", "enum": ["yes", "partly", "no"]},
                                                 "why": _S})},
        "verdict": {"type": "string", "enum": ["supported", "partly supported", "not supported", "no evidence to check"]},
        "search": {"type": "array", "items": _S}})}}),
    "verify_read": _obj({"evidence": {"type": "array", "items": _obj({**_EVIDENCE_ITEM, "local_id": _S})},
                         "challenges": {"type": "array", "items": _obj({
                             "variable": _VAR, "claim": _S, "proposed_value": _VAL,
                             "source_ids": {"type": "array", "items": _S}, "why": _S})}}),
    "respond": _obj({"responses": {"type": "array", "items": _obj({
        "check_id": _S, "decision": {"type": "string", "enum": ["accept", "keep"]}, "value": _VAL, "why": _S,
        "source_ids": {"type": "array", "items": _S}})}}),
}


# ═════════════════════════════════════════════════════════════════════════════
# 4. Prompts
# ═════════════════════════════════════════════════════════════════════════════

CODER_SYSTEM = """You are the coder in the DMV Lab's system for coding governments' and outside actors' responses to \
disasters. You read news articles and UN/OCHA reports about one disaster and record evidence and answers for the \
lab's code sheet, following the codebook exactly. Quotes are copied exactly from the text (one to three sentences, \
at most 60 words) with the page they are on. Never invent facts, numbers, names or quotes. Return only JSON in the \
required format."""

VERIFIER_SYSTEM = """You are the verifier in the DMV Lab's coding system. You check another coder's answers against \
the evidence, following the same codebook. You see the answers and the quotes cited for them, not the coder's \
reasoning. A quote supports an answer only if, read on its page, it says what the answer needs, about this disaster \
in the country being coded. Look hardest at "--" and "No (0)" answers, at judgment items (levels and response \
failure) and at whether actor lists are complete. No evidence, no challenge: every challenge cites evidence. \
Return only JSON in the required format."""


def event_header(ctx) -> str:
    ev, e = ctx.ev, ctx.emdat
    return (f"EVENT {ev['disno']}: {ev.get('type') or '?'}"
            + (f" / {ev['subtype']}" if ev.get("subtype") else "")
            + (f" '{ev['event_name']}'" if ev.get("event_name") else "")
            + f" in {ctx.country}. EM-DAT dates {e['01_disaster_dates']}. Location: {ev.get('location') or 'not given'}.\n"
            + "EM-DAT values: " + "; ".join(f"{k} = {e[k]}" for k in
                                            ("10_total_deaths", "11_total_affected", "14_appeal_intl_assistance",
                                             "15_declaration_of_disaster")))


READ_TASK = """TASK: Read the pages below and record every piece of evidence about the code-sheet items for THIS \
disaster in {country}. For each piece give: document_id; page (the [page N] marker where the quote starts); the exact \
quote; quote_en (an English translation if the quote is not in English, else null); the item key; says (yes, no, \
value, actor, number or text); detail (an actor's standard name, a number with its unit, or a level/value; null if \
none); and about_this_event (yes, no or unsure). Record negative evidence too ("no evacuation was ordered"). Record \
facts about the disaster itself (dates, deaths, people affected, damage, places) under 01_disaster_dates, \
10_total_deaths, 11_total_affected or 05_brief_description. One quote may serve several items: repeat it once per \
item. Skip passages about other disasters or other countries. Return an empty list if there is nothing."""


def _doc_label(d: dict) -> str:
    return " | ".join(str(x) for x in (d.get("title") or "", d.get("source") or "", d.get("date") or "") if x)


# ═════════════════════════════════════════════════════════════════════════════
# 5. The event context: records, documents, calls, budget
# ═════════════════════════════════════════════════════════════════════════════

class BudgetExceeded(RuntimeError):
    pass


class EventCtx:
    def __init__(self, run: RunRecords, corpus, events, disno: str, cs: CodingSettings, llm, progress=print):
        self.run, self.corpus, self.events, self.cs, self.llm, self.progress = run, corpus, events, cs, llm, progress
        self.ev = events.by_disno[disno]
        self.disno = disno
        self.country = run.settings.country
        self.records: EventRecords = run.event(disno, page_texts=corpus.page_texts, doc_info=corpus.doc_info)
        self.docs = corpus.event_documents(disno)
        self.doc_ids = {d["document_id"] for d in corpus.event_documents(disno, include_duplicates=True)}
        self.windows_by_doc = defaultdict(list)
        for w in corpus.windows:
            self.windows_by_doc[w["document_id"]].append(w)
        self.emdat = emdat_values(events, self.ev, self.country)
        self.prefix_coder = codebook_text(self.country)
        self.n_calls, self.cost, self.budget_hit = 0, 0.0, None
        self._lock = threading.Lock()
        self.read_windows = set()                       # window ids read in any round

    def say(self, msg):
        if self.progress:
            self.progress(f"[{self.disno}] {msg}")

    def ask(self, *, rnd: int, stage: str, role: str, system: str, user: str, schema: str, prefix: Optional[str] = None):
        """One model call, logged in 9_llm_calls.json with tokens and cost; stops the event when over budget."""
        cs = self.cs
        with self._lock:
            if self.n_calls >= cs.max_llm_calls_per_event or self.cost >= cs.max_cost_per_event:
                self.budget_hit = self.budget_hit or f"budget reached ({self.n_calls} calls, ${self.cost:.2f})"
                raise BudgetExceeded(self.budget_hit)
            self.n_calls += 1
        model, effort = {"coder": (cs.coder_model, cs.coder_effort), "verifier": (cs.verifier_model, cs.verifier_effort),
                         "relevance": (cs.relevance_model, cs.relevance_effort)}[role]
        prefix = self.prefix_coder if prefix is None else prefix
        t0 = time.time()
        r = self.llm.call(model, effort, system, prefix, user, SCHEMAS[schema], schema, cs.max_output_tokens)
        u = r.get("usage") or {}
        price = cs.price
        cost = ((u.get("input_tokens", 0) - u.get("cached_tokens", 0)) * price["input"]
                + u.get("cached_tokens", 0) * price["cached_input"] + u.get("output_tokens", 0) * price["output"]) / 1e6
        with self._lock:
            self.cost += cost
        return r, {"round": rnd, "stage": stage, "role": role, "model": model, "effort": effort, "schema": schema,
                   "prompt_hash": stable_hash(system + prefix + user), "ok": r["ok"], "error": r.get("error"),
                   "response_id": r.get("response_id"), "seconds": round(time.time() - t0, 1), **u,
                   "cost_usd": round(cost, 5), "at": utc_now()}

    def parallel(self, jobs: List[dict]) -> List[tuple]:
        """Runs ask() for each job in parallel; logs every call (in job order) and returns (job, result) pairs."""
        out = [None] * len(jobs)
        with cf.ThreadPoolExecutor(max_workers=max(1, self.cs.max_parallel)) as ex:
            futs = {}
            for i, j in enumerate(jobs):
                futs[ex.submit(self._safe_ask, j)] = i
            for f in cf.as_completed(futs):
                out[futs[f]] = f.result()
        res = []
        for j, (r, log) in zip(jobs, out):
            if log:
                self.records.r["calls"].append({**log, "task": j.get("label")})
            res.append((j, r))
        return res

    def _safe_ask(self, j):
        try:
            return self.ask(**{k: v for k, v in j.items() if k != "label"})
        except BudgetExceeded as e:
            return {"ok": False, "data": None, "error": str(e)}, None

    def page_context(self, sid: str, around: int = 700) -> str:
        """The text around a quote on its page (for the verifier)."""
        e = self.records.evidence(sid)
        page = e["source_location"]["page"]
        text = self.corpus.page_texts(e["document_id"]).get(page, "")
        i = text.lower().find(e["quote"][:40].lower())
        if i < 0:
            return text[: 2 * around]
        return text[max(0, i - around): i + len(e["quote"]) + around]


def emdat_values(events, ev: dict, country: str) -> Dict[str, Any]:
    """EM-DAT values in the code sheet's format (what RAs copy into the underlined items)."""
    row, cols = ev["row"], events.columns

    def g(f):
        c = cols.get(f) or next((k for k in row if k.lower().replace(" ", "_") == f), None)
        v = row.get(c) if c else None
        return MISSING if v is None or (isinstance(v, float) and v != v) or str(v).strip() == "" else v

    def raw(name):
        for k, v in row.items():
            if str(k).strip().lower() == name and v is not None and str(v).strip() and not (isinstance(v, float) and v != v):
                return v
        return MISSING

    sp, ep = ev["start_parts"], ev["end_parts"]

    def d(p):
        y, m, dd = p
        if not y:
            return "?"
        return f"{m:02d}/{dd:02d}/{y}" if (m and dd) else (f"{m:02d}/{y}" if m else f"{y}")
    num = lambda v: to_number(v) if to_number(v) is not None else v
    return {
        "01_country_name": country, "02_cow_country_code": COW_CODES.get(country, MISSING),
        "03_emdat_disno": ev["disno"], "04_non_emdat_source": MISSING, "05_brief_description": None,
        "01_disaster_dates": f"{d(sp)} – {d(ep)}", "02_disaster_group": g("group"), "03_disaster_origin": g("origin"),
        "04_disaster_subgroup": g("subgroup"), "05_disaster_type": g("type"),
        "06_disaster_subtype": g("subtype"), "07_event_name": g("event_name"),
        "08_lat_long": (f"{raw('latitude')}, {raw('longitude')}" if raw("latitude") != MISSING else MISSING),
        "09_disaster_location": g("location"), "10_total_deaths": num(g("deaths")),
        "11_total_affected": num(g("affected")), "12_aid_contribution_total_kusd": num(raw("aid contribution ('000 us$)")),
        "13_ofda_response": raw("ofda response"), "14_appeal_intl_assistance": g("appeal"),
        "15_declaration_of_disaster": g("declaration"), "16_river_basin": g("river_basin"),
        "17_reconstruction_costs_kusd": num(raw("reconstruction costs ('000 us$)")),
        "18_insured_damage_kusd": num(raw("insured damages ('000 us$)")),
        "19_total_damage_kusd": num(raw("total damages ('000 us$)")),
    }


# ═════════════════════════════════════════════════════════════════════════════
# 6. Small helpers on answers and evidence
# ═════════════════════════════════════════════════════════════════════════════

def is_missing(v) -> bool:
    if v is None:
        return True
    if isinstance(v, list):
        return not [x for x in v if str(x).strip() and str(x).strip() != MISSING]
    return fold(v) in ("--", "-", "", "n/a", "none listed", "-9")


def same_value(a, b) -> bool:
    if isinstance(a, list) or isinstance(b, list):
        fa = {fold(x) for x in (a or [])} if isinstance(a, list) else {fold(a)}
        fb = {fold(x) for x in (b or [])} if isinstance(b, list) else {fold(b)}
        return fa == fb
    na, nb = to_number(a), to_number(b)
    if na is not None and nb is not None:
        return float(na) == float(nb)
    return fold(a if a is not None else "--") == fold(b if b is not None else "--")


def normalize_value(key, value, status):
    kind = VARIABLES[key]["kind"]
    if kind == "list":
        if isinstance(value, str):
            value = [] if is_missing(value) else [x.strip() for x in re.split(r"\n|;", value) if x.strip()]
        value = [str(x).strip() for x in (value or []) if str(x).strip() and str(x).strip() != MISSING]
        return value
    if isinstance(value, list):
        value = "; ".join(str(x) for x in value)
    value = (value or "").strip()
    if status == "missing" and kind not in ("emdat_revision",) and key != "14_appeal_intl_assistance":
        return MISSING
    if kind == "emdat_revision" and key in ("10_total_deaths", "11_total_affected"):
        n = to_number(value)
        return n if n is not None else (value or MISSING)
    return value or MISSING


def readings_for(e: dict, key: str) -> List[dict]:
    return [r for r in e["readings"] if r.get("variable") == key]


def evidence_by_item(records: EventRecords, keys) -> Dict[str, List[dict]]:
    out = defaultdict(list)
    keys = set(keys)
    for e in records.r["evidence"].entries:
        if e["status"] != "active":
            continue
        for k in {r.get("variable") for r in e["readings"]} & keys:
            out[k].append(e)
    return out


def _ev_line(ctx, e, key) -> str:
    r = (readings_for(e, key) or e["readings"])[-1]
    d = ctx.corpus.doc_info(e["document_id"])
    q = e["quote"].replace("\n", " ")
    en = f' [English: {e["quote_en"]}]' if e.get("quote_en") else ""
    return (f"[{e['source_id']}] item={key} says={r.get('says')} detail={r.get('detail') or '-'} "
            f"about_event={r.get('about_this_event') or '-'} round={e['round']} | {_doc_label(d)[:110]} | \"{q}\"{en}")


def evidence_digest(ctx, keys) -> str:
    """The evidence shown to the coder for a group of items: per item, quotes about this event first, spread over
    documents; for lists, up to two quotes per actor."""
    cs, by = ctx.cs, evidence_by_item(ctx.records, keys)
    lines = []
    for k in keys:
        items = by.get(k, [])
        rank = lambda e: ({"yes": 0, "unsure": 1}.get((readings_for(e, k) or [{}])[-1].get("about_this_event"), 2),
                          e["round"], e["source_id"])
        items.sort(key=rank)
        chosen = []
        if VARIABLES[k]["kind"] == "list":
            per = Counter()
            for e in items:
                det = fold((readings_for(e, k) or [{}])[-1].get("detail") or e["quote"][:40])
                if per[det] < 2 and len(per) <= cs.max_actors_per_item:
                    per[det] += 1
                    chosen.append(e)
        else:
            per_doc = Counter()
            for e in items:                                   # first pass: one per document, then fill up
                if per_doc[e["document_id"]] == 0:
                    chosen.append(e)
                per_doc[e["document_id"]] += 1
            ids = {e["source_id"] for e in chosen}
            rest = [e for e in items if e["source_id"] not in ids]
            chosen = (chosen + rest)[: cs.max_evidence_per_item]
        lines += [_ev_line(ctx, e, k) for e in chosen]
        if len(items) > len(chosen):
            lines.append(f"(item {k}: {len(items) - len(chosen)} more quotes not shown)")
    return "\n".join(lines) if lines else "(no evidence recorded for these items)"


def window_batches(ctx, windows: List[dict]) -> List[List[dict]]:
    """Packs page windows (in document order) into reading batches of up to read_batch_pages / read_batch_chars."""
    batches, cur, pages, chars = [], [], 0, 0
    for w in windows:
        n = w["pages"][1] - w["pages"][0] + 1
        c = len(ctx.corpus.window_text(w))
        if cur and (pages + n > ctx.cs.read_batch_pages or chars + c > ctx.cs.read_batch_chars):
            batches.append(cur)
            cur, pages, chars = [], 0, 0
        cur.append(w)
        pages += n
        chars += c
    if cur:
        batches.append(cur)
    return batches


def batch_text(ctx, batch: List[dict]) -> str:
    parts = []
    for w in batch:
        d = ctx.corpus.doc_info(w["document_id"])
        parts.append(f"=== DOCUMENT {w['document_id']} | {_doc_label(d)[:160]} ===\n{ctx.corpus.window_text(w)}")
    return "\n\n".join(parts)


def record_evidence(ctx, items: List[dict], rnd: int, found_by: str, search_id=None) -> List[dict]:
    """Checks and stores agent evidence (code numbers the quotes). Unknown document ids are dropped."""
    clean = []
    for it in items or []:
        if it.get("document_id") not in ctx.corpus.docs or not it.get("quote"):
            continue
        try:
            page = int(it.get("page"))
        except Exception:
            continue
        clean.append({"document_id": it["document_id"], "page": page, "quote": it["quote"].strip(),
                      "quote_en": it.get("quote_en"), "variable": it.get("variable"), "says": it.get("says"),
                      "detail": it.get("detail"), "about_this_event": it.get("about_this_event")})
    return ctx.records.add_evidence(clean, rnd, found_by, search_id) if clean else []


def validate_citations(ctx, cites: List[dict], key="source_id") -> tuple:
    ok, dropped = [], []
    for c in cites or []:
        sid = c.get(key)
        try:
            e = ctx.records.evidence(sid)
        except KeyError:
            dropped.append(sid)
            continue
        if e["status"] == "active":
            ok.append(c)
        else:
            dropped.append(sid)
    return ok, dropped


# ═════════════════════════════════════════════════════════════════════════════
# 7. The rounds (LangGraph nodes)
# ═════════════════════════════════════════════════════════════════════════════

class EventState(TypedDict, total=False):
    ctx: Any
    targeted_rounds: int
    last_new_evidence: int
    open: List[dict]
    challenges: List[str]
    stop_reason: str


def node_relevance(state: EventState) -> dict:
    ctx = state["ctx"]
    rnd = ctx.records.start_round("relevance check, broad read, code")
    docs = ctx.docs
    ctx.say(f"round {rnd}: relevance check of {len(docs)} documents")
    jobs = []
    for i in range(0, len(docs), ctx.cs.relevance_batch):
        chunk = docs[i:i + ctx.cs.relevance_batch]
        listing = "\n\n".join(
            f"[{d['document_id']}] {_doc_label(d)[:200]}\n"
            + " ".join(t for _, t in sorted(ctx.corpus.page_texts(d["document_id"]).items()))[:ctx.cs.relevance_chars]
            for d in chunk)
        user = (f"{event_header(ctx)}\n\nTASK: For each document, decide whether it is about this disaster in "
                f"{ctx.country} (the event, its impact, or the response to it, including reconstruction). Answer yes, "
                f"no or unsure with a short reason; 'unsure' if it may contain information about the event. Documents "
                f"about other disasters, other countries or unrelated topics are 'no'.\n\nDOCUMENTS:\n{listing}")
        jobs.append({"rnd": rnd, "stage": "relevance check", "role": "relevance", "system": CODER_SYSTEM,
                     "user": user, "schema": "relevance", "prefix": f"DMV relevance check: disasters in {ctx.country}.", "label": f"relevance {i // ctx.cs.relevance_batch + 1}",
                     "_ids": [d["document_id"] for d in chunk]})
    answers = {}
    for j, r in ctx.parallel([{k: v for k, v in j.items() if k != "_ids"} for j in jobs]):
        for d in (r.get("data") or {}).get("documents", []):
            answers[d.get("document_id")] = d
    model = ctx.cs.relevance_model
    for d in docs:
        a = answers.get(d["document_id"])
        rel = (a or {}).get("relevant") or "unsure"
        read = rel in ("yes", "unsure")
        ctx.records.add_file_entry({
            "document_id": d["document_id"], "file": d["file"], "pages_in_file": d.get("pages_in_file"),
            "title": d.get("title"), "source": d.get("source"), "date": d.get("date"),
            "relevance": {"answer": rel, "why": (a or {}).get("why") or "not answered by the model (counted as unsure)",
                          "model": model, "round": rnd},
            "status": "read" if read else "not read (judged not relevant; still searchable)",
            "duplicate_of": d.get("duplicate_of"), "windows": [w["window_id"] for w in ctx.windows_by_doc[d["document_id"]]],
            "warnings": []})
    n_rel = sum(1 for e in ctx.records.r["files"].entries if e["status"] == "read")
    ctx.say(f"  {n_rel} of {len(docs)} documents relevant or unsure")
    ctx.records.flush()
    return {}


def node_broad_read(state: EventState) -> dict:
    ctx = state["ctx"]
    rnd = ctx.records.current_round()
    read_docs = [e["document_id"] for e in ctx.records.r["files"].entries if e["status"] == "read"]
    windows = [w for did in read_docs for w in ctx.windows_by_doc[did]]
    batches = window_batches(ctx, windows)
    ctx.say(f"round {rnd}: broad read of {len(windows)} page windows in {len(batches)} calls")
    task = READ_TASK.format(country=ctx.country)
    jobs = [{"rnd": rnd, "stage": "broad read", "role": "coder", "system": CODER_SYSTEM,
             "user": f"{event_header(ctx)}\n\n{task}\n\nTEXT:\n{batch_text(ctx, b)}", "schema": "evidence",
             "label": f"broad read {i + 1}"} for i, b in enumerate(batches)]
    new = []
    for (j, r), b in zip(ctx.parallel(jobs), batches):
        res = record_evidence(ctx, (r.get("data") or {}).get("evidence"), rnd, "broad read")
        new += [x["source_id"] for x in res if x["new"]]
        ctx.read_windows |= {w["window_id"] for w in b}
    ctx.records.note_round(rnd, new_evidence=new)
    ctx.say(f"  {len(new)} pieces of evidence recorded")
    ctx.records.flush()
    return {}


def code_items(ctx, rnd: int, keys: List[str], previous: Optional[Dict[str, dict]] = None, stage="code",
               trigger=None) -> Dict[str, dict]:
    """One coder call per group with these items; records each answer in 3_decisions. With `previous`, a value may
    change only if the answer cites evidence found after the previous answer's round."""
    jobs = []
    for group, gkeys in CODING_GROUPS:
        ks = [k for k in gkeys if k in keys]
        if not ks:
            continue
        cb = "\n".join(variable_block(k, ctx.country) for k in ks)
        emd = "\n".join(f"EM-DAT value for {k}: {ctx.emdat[k]}" for k in ks if k in EMDAT_REVISION_KEYS)
        prev = ""
        if previous:
            prev = "\n".join(f"Previous answer for {k} (round {previous[k]['round']}): {json.dumps(previous[k]['value'], ensure_ascii=False)}"
                             for k in ks if k in previous)
            prev = ("\n\nPREVIOUS ANSWERS. Change an answer only if evidence found after its round supports the "
                    "change (cite it); otherwise give the previous answer again.\n" + prev)
        extra = ""
        if "05_brief_description" in ks:
            other = [k for k in CODED_KEYS if k not in ks]
            extra = "\n\nOTHER EVIDENCE (for the description only):\n" + evidence_digest(ctx, other)[:12000]
        user = (f"{event_header(ctx)}\n\nTASK: Code the items of the group '{group}' for this event, using ONLY the "
                f"evidence listed (cite it by source_id). For each item give: value (written as RAs write it; a list "
                f"for list items); status ('answered', or 'missing' with value '--' or [] when there is no evidence); "
                f"why (one or two sentences); evidence_used (each source_id with one sentence on how it supports the "
                f"answer); evidence_not_used (relevant pieces you did not use, each with why not: another event or "
                f"country, contradicted, a copy of another report, too vague).\n"
                + ("For the EM-DAT items, give the EM-DAT value unless the evidence supports a revision; a revision "
                   "must cite the reports and their dates.\n" if emd else "")
                + f"\nITEMS:\n{cb}\n{emd}{prev}\n\nEVIDENCE:\n{evidence_digest(ctx, ks)}{extra}")
        jobs.append({"rnd": rnd, "stage": stage, "role": "coder", "system": CODER_SYSTEM, "user": user,
                     "schema": "coding", "label": f"{stage}: {group}", "_keys": ks})
    results = {}
    keyed = [(j.pop("_keys"), j) for j in jobs]
    for (ks, _), (j, r) in zip(keyed, ctx.parallel([j for _, j in keyed])):
        got = {a.get("variable"): a for a in (r.get("data") or {}).get("answers", []) if a.get("variable") in ks}
        for k in ks:
            a = got.get(k)
            if a is None:
                why = f"no answer from the model ({r.get('error') or 'item missing in the reply'})"
                a = {"value": MISSING if VARIABLES[k]["kind"] != "list" else [], "status": "missing", "why": why,
                     "evidence_used": [], "evidence_not_used": []}
                trig = "error"
            else:
                trig = trigger
            value = normalize_value(k, a.get("value"), a.get("status"))
            used, dropped = validate_citations(ctx, a.get("evidence_used"))
            not_used, _ = validate_citations(ctx, a.get("evidence_not_used"))
            why = a.get("why") or ""
            if dropped:
                why += f" [citations dropped: {', '.join(map(str, dropped[:5]))} not found or not verified on their page]"
            if previous and k in previous and not same_value(value, previous[k]["value"]):
                new_ev = [c for c in used if ctx.records.evidence(c["source_id"])["round"] > previous[k]["round"]]
                if not new_ev:                                  # rule: a value changes only with new evidence
                    ctx.records.record_decision(k, question_of(k), rnd, previous[k]["value"],
                                                f"change to {json.dumps(value, ensure_ascii=False)} rejected: it cites no "
                                                f"evidence found after round {previous[k]['round']}. Model's reason: {why}",
                                                used, not_used, trigger="change rejected (no new evidence)")
                    results[k] = {"value": previous[k]["value"], "rejected": True}
                    continue
            ctx.records.record_decision(k, question_of(k), rnd, value, why, used, not_used, trigger=trig)
            results[k] = {"value": value}
    return results


def question_of(k: str) -> str:
    return f"{FIELD[k]['number']}. {FIELD[k]['label']}"


def node_code(state: EventState) -> dict:
    ctx = state["ctx"]
    rnd = ctx.records.current_round()
    ctx.say(f"round {rnd}: coding {len(CODED_KEYS)} items in {len(CODING_GROUPS)} calls")
    code_items(ctx, rnd, CODED_KEYS, stage="code")
    ctx.records.finish_round(rnd, "relevance check, broad read and coding done")
    ctx.records.flush()
    return {"targeted_rounds": 0, "last_new_evidence": None}


def latest(ctx, k) -> Optional[dict]:
    d = ctx.records.decision(k)
    return d["history"][-1] if d and d["history"] else None


def item_signals(ctx, k) -> dict:
    h = latest(ctx, k)
    used = [c["source_id"] for c in (h or {}).get("evidence_used", [])]
    ents = [ctx.records.evidence(s) for s in used]
    groups = {ctx.corpus.doc_info(e["document_id"]).get("duplicate_of") or e["document_id"] for e in ents}
    outside = [e for e in ents if e["document_id"] not in ctx.doc_ids]
    says = Counter(r.get("says") for e in evidence_by_item(ctx.records, [k]).get(k, [])
                   for r in readings_for(e, k) if r.get("about_this_event") in ("yes", "unsure"))
    values = []
    for x in (ctx.records.decision(k) or {}).get("history", []):
        if not values or not same_value(values[-1], x["value"]):
            values.append(x["value"])
    return {"evidence_used": len(used), "independent_documents": len(groups),
            "outside_only": bool(ents) and len(outside) == len(ents), "says_yes": says.get("yes", 0),
            "says_no": says.get("no", 0), "n_changes": max(0, len(values) - 1),
            "rejected_changes": sum(1 for x in (ctx.records.decision(k) or {}).get("history", [])
                                    if x.get("trigger") == "change rejected (no new evidence)")}


def open_questions(ctx) -> List[dict]:
    """Loop-controller rules (section 6.3): missing, weak support, contradiction."""
    out = []
    for k in CODED_KEYS:
        kind = VARIABLES[k]["kind"]
        h = latest(ctx, k)
        if h is None or kind in ("description", "emdat_revision", "text") or k == "22_tourist_area":
            continue
        s = item_signals(ctx, k)
        v = h["value"]
        if is_missing(v):
            out.append({"variable": k, "why_reopened": "missing: no evidence for or against"})
        elif kind in ("yesno", "level", "yesno_date") and (s["independent_documents"] <= ctx.cs.weak_support_pieces
                                                          or s["outside_only"]):
            out.append({"variable": k, "why_reopened": f"weak support: {s['independent_documents']} independent document(s)"
                        + (", all outside the event's documents" if s["outside_only"] else "")})
        elif kind == "yesno" and s["says_yes"] and s["says_no"]:
            out.append({"variable": k, "why_reopened": f"contradiction: {s['says_yes']} quote(s) say yes, {s['says_no']} say no"})
    return out


def node_control(state: EventState) -> dict:
    ctx = state["ctx"]
    op = open_questions(ctx)
    done = state.get("targeted_rounds", 0)
    if ctx.budget_hit:
        why = ctx.budget_hit
    elif not op:
        why = "no open questions"
    elif done >= ctx.cs.max_targeted_rounds:
        why = f"round limit reached ({done} targeted rounds)"
    elif state.get("last_new_evidence") == 0:
        why = "the last round added no new evidence for any open question"
    else:
        ctx.say(f"controller: {len(op)} open question(s) -> targeted search")
        return {"open": op, "stop_reason": None}
    ctx.say(f"controller: stop ({why}); {len(op)} question(s) still open")
    return {"open": op, "stop_reason": why}


def route_after_control(state: EventState) -> str:
    if state["ctx"].budget_hit:
        return "route"
    return "verify" if state.get("stop_reason") else "targeted"


def run_searches(ctx, rnd, by, queries: Dict[str, List[str]]) -> Dict[str, List[tuple]]:
    """Runs the queries (event documents first, then the country corpus); records 2_searches.json.
    -> {item: [(search_id, result), ...]}"""
    out = defaultdict(list)
    for k, qs in queries.items():
        for q in qs:
            res = ctx.corpus.search(q, disno=ctx.disno, k=ctx.cs.results_per_query, outside_k=ctx.cs.outside_results)
            sid = ctx.records.add_search(rnd, by, k, q, "event documents, then the country corpus",
                                         [{"window_id": r["window_id"], "document_id": r["document_id"], "file": r["file"],
                                           "pages": r["pages"], "outside_event": r["outside_event"], "score": r["score"]}
                                          for r in res])
            out[k] += [(sid, r) for r in res]
    return out


def read_for_items(ctx, rnd, by, hits: Dict[str, List[tuple]], cap: int, stage: str, role="coder", system=None):
    """Reads the windows returned for each item (unread windows first) and records the evidence."""
    per_item = {}
    for k, lst in hits.items():
        seen, ws = set(), []
        for sid, r in sorted(lst, key=lambda x: (x[1]["window_id"] in ctx.read_windows, -x[1]["score"])):
            if r["window_id"] not in seen:
                seen.add(r["window_id"])
                ws.append((sid, r["window_id"]))
        per_item[k] = ws[:cap]
    win_items, win_search = defaultdict(set), {}
    for k, ws in per_item.items():
        for sid, wid in ws:
            win_items[wid].add(k)
            win_search.setdefault(wid, sid)
    wmap = {w["window_id"]: w for w in ctx.corpus.windows}
    windows = [wmap[w] for w in win_items if w in wmap]
    batches = window_batches(ctx, windows)
    task = READ_TASK.format(country=ctx.country)
    jobs = []
    for i, b in enumerate(batches):
        focus = sorted({k for w in b for k in win_items[w["window_id"]]})
        jobs.append({"rnd": rnd, "stage": stage, "role": role, "system": system or CODER_SYSTEM, "schema": "evidence",
                     "user": f"{event_header(ctx)}\n\n{task}\nFocus on these items: {', '.join(focus)}.\n\nTEXT:\n"
                             f"{batch_text(ctx, b)}", "label": f"{stage} read {i + 1}"})
    new, known = [], []
    for (j, r), b in zip(ctx.parallel(jobs), batches):
        items = (r.get("data") or {}).get("evidence") or []
        for it in items:
            w = next((w for w in b if w["document_id"] == it.get("document_id")), None)
            sid = win_search.get(w["window_id"]) if w else None
            res = record_evidence(ctx, [it], rnd, f"{by} search", sid)
            for x in res:
                (new if x["new"] else known).append((sid, x["source_id"]))
        ctx.read_windows |= {w["window_id"] for w in b}
    for sid in {s for s, _ in new + known if s}:
        ctx.records.search_results_seen(sid, [x for s, x in new if s == sid], [x for s, x in known if s == sid])
    return [x for _, x in new]


def node_targeted(state: EventState) -> dict:
    ctx = state["ctx"]
    op = state["open"]
    rnd = ctx.records.start_round("targeted search", op)
    keys = [o["variable"] for o in op]
    ctx.say(f"round {rnd}: targeted search for {len(keys)} open item(s)")
    try:
        lines = []
        for o in op:
            h = latest(ctx, o["variable"])
            lines.append(f"[{o['variable']}] {FIELD[o['variable']]['label']} — current answer: "
                         f"{json.dumps(h['value'], ensure_ascii=False)}; open because {o['why_reopened']}")
        user = (f"{event_header(ctx)}\n\nTASK: These items are still open. For each, write up to "
                f"{ctx.cs.queries_per_question} short keyword search queries (3-8 words) likely to find evidence in news "
                f"articles and UN reports about this event: the words reporters would use, places, actors and "
                f"institutions.\n\n" + "\n".join(lines))
        (j, r), = ctx.parallel([{"rnd": rnd, "stage": "targeted search: queries", "role": "coder", "system": CODER_SYSTEM,
                                 "user": user, "schema": "queries", "label": "queries"}])
        queries = {q["variable"]: [x for x in q.get("queries", []) if x.strip()][:ctx.cs.queries_per_question]
                   for q in (r.get("data") or {}).get("queries", []) if q.get("variable") in keys}
        hits = run_searches(ctx, rnd, "coder", queries)
        new = read_for_items(ctx, rnd, "coder", hits, ctx.cs.targeted_windows_per_item, "targeted search")
        previous = {k: {"value": latest(ctx, k)["value"], "round": latest(ctx, k)["round"]} for k in keys}
        before = {k: latest(ctx, k)["value"] for k in keys}
        code_items(ctx, rnd, keys, previous, stage="re-code", trigger="open: " + "; ".join(o["why_reopened"] for o in op)[:200])
        changed = [{"variable": k, "from": before[k], "to": latest(ctx, k)["value"]} for k in keys
                   if not same_value(before[k], latest(ctx, k)["value"])]
        ctx.records.note_round(rnd, searches=[s["search_id"] for s in ctx.records.r["searches"].entries if s["round"] == rnd],
                               new_evidence=new, values_changed=changed)
        ctx.records.finish_round(rnd, f"{len(new)} new piece(s) of evidence; {len(changed)} value(s) changed")
    except BudgetExceeded as e:
        ctx.records.finish_round(rnd, str(e))
        new = []
    ctx.records.flush()
    return {"targeted_rounds": state.get("targeted_rounds", 0) + 1, "last_new_evidence": len(new)}


def node_verify(state: EventState) -> dict:
    ctx = state["ctx"]
    if ctx.budget_hit:
        return {"challenges": []}
    rnd = ctx.records.start_round("verification")
    ctx.say(f"round {rnd}: verification")
    challenges = []
    try:
        jobs, groups = [], []
        for group, keys in CODING_GROUPS:
            lines = []
            for k in keys:
                h = latest(ctx, k)
                if h is None:
                    continue
                lines.append(f"ITEM [{k}] value: {json.dumps(h['value'], ensure_ascii=False)}")
                for c in h["evidence_used"][:12]:
                    e = ctx.records.evidence(c["source_id"])
                    ctx_text = ctx.page_context(c["source_id"]).replace("\n", " ")
                    lines.append(f"    [{c['source_id']}] \"{e['quote']}\"\n      context on page "
                                 f"{e['source_location']['page']}: …{ctx_text}…")
            cb = "\n".join(variable_block(k, ctx.country) for k in keys)
            user = (f"{event_header(ctx)}\n\nCODEBOOK FOR THESE ITEMS:\n{cb}\n\nANSWERS AND CITED EVIDENCE:\n"
                    + "\n".join(lines) + f"\n\nTASK: For each item: for each cited source_id, does it support the answer "
                    f"(yes, partly, no) and why; your verdict; and up to {ctx.cs.verifier_queries_per_item} search "
                    f"queries to look for counter-evidence or missing evidence (empty when not needed; always search "
                    f"for '--' and 'No (0)' answers, judgment items and actor lists).")
            jobs.append({"rnd": rnd, "stage": "verification: checks", "role": "verifier", "system": VERIFIER_SYSTEM,
                         "user": user, "schema": "verify", "label": f"verify {group}", "prefix": ctx.prefix_coder})
            groups.append((group, keys))
        searches = defaultdict(list)
        for (group, keys), (j, r) in zip(groups, ctx.parallel(jobs)):
            for c in (r.get("data") or {}).get("checks", []):
                k = c.get("variable")
                if k not in keys:
                    continue
                read, _ = validate_citations(ctx, c.get("read"))
                ctx.records.add_check(rnd, "verifier", k, "support check", read=read, verdict=c.get("verdict"))
                searches[group] += [(k, q) for q in c.get("search", [])[:ctx.cs.verifier_queries_per_item] if q.strip()]
        # the verifier's own searches, then its reading and challenges (one call per group)
        jobs2, metas = [], []
        for group, keys in CODING_GROUPS:
            qs = defaultdict(list)
            for k, q in searches.get(group, []):
                qs[k].append(q)
            hits = run_searches(ctx, rnd, "verifier", qs)
            wmap = {w["window_id"]: w for w in ctx.corpus.windows}
            order, seen = [], set()
            for k, lst in hits.items():
                for sid, rr in lst:
                    if rr["window_id"] not in seen and rr["window_id"] in wmap:
                        seen.add(rr["window_id"])
                        order.append((sid, wmap[rr["window_id"]]))
            order = order[:ctx.cs.verifier_windows_per_group]
            ans = "\n".join(f"ITEM [{k}] value: {json.dumps(latest(ctx, k)['value'], ensure_ascii=False)}"
                            for k in keys if latest(ctx, k))
            text = batch_text(ctx, [w for _, w in order]) if order else "(the searches returned nothing)"
            user = (f"{event_header(ctx)}\n\nCURRENT ANSWERS:\n{ans}\n\nTASK: Your searches returned the pages below. "
                    f"Record any evidence on these items as in a reading task (document_id, page, exact quote, quote_en, "
                    f"item, says, detail, about_this_event), giving each a local_id (n1, n2, ...). Then issue a challenge "
                    f"where evidence shows an answer is wrong or incomplete: the item, your claim, the value you propose, "
                    f"the source_ids (existing ones or your local_ids) and why. No challenge without evidence. Return no "
                    f"challenges if the answers hold.\n\nTEXT:\n{text}")
            jobs2.append({"rnd": rnd, "stage": "verification: own search", "role": "verifier", "system": VERIFIER_SYSTEM,
                          "user": user, "schema": "verify_read", "label": f"verify search {group}", "prefix": ctx.prefix_coder})
            metas.append((group, keys, {w["window_id"]: sid for sid, w in order}, [w for _, w in order]))
        for (group, keys, win_sid, wins), (j, r) in zip(metas, ctx.parallel(jobs2)):
            data = r.get("data") or {}
            local = {}
            for it in data.get("evidence", []):
                w = next((w for w in wins if w["document_id"] == it.get("document_id")), None)
                res = record_evidence(ctx, [it], rnd, "verifier search", win_sid.get(w["window_id"]) if w else None)
                if res:
                    local[it.get("local_id")] = res[0]["source_id"]
            ctx.read_windows |= {w["window_id"] for w in wins}
            for ch in data.get("challenges", []):
                k = ch.get("variable")
                if k not in keys:
                    continue
                sids = [local.get(s, s) for s in ch.get("source_ids", [])]
                ok, _ = validate_citations(ctx, [{"source_id": s} for s in sids])
                if not ok:
                    ctx.records.add_check(rnd, "verifier", k, "challenge", verdict="dropped",
                                          challenge={"claim": ch.get("claim"), "proposed_value": ch.get("proposed_value"),
                                                     "source_ids": sids, "why": ch.get("why")},
                                          outcome="dropped: cites no verified evidence")
                    continue
                cid = ctx.records.add_check(rnd, "verifier", k, "challenge", verdict="challenged",
                                            challenge={"claim": ch.get("claim"), "proposed_value": ch.get("proposed_value"),
                                                       "source_ids": [c["source_id"] for c in ok], "why": ch.get("why")})
                challenges.append(cid)
        new = [e["source_id"] for e in ctx.records.r["evidence"].entries if e["round"] == rnd]
        ctx.records.note_round(rnd, searches=[s["search_id"] for s in ctx.records.r["searches"].entries if s["round"] == rnd],
                               new_evidence=new)
        ctx.records.finish_round(rnd, f"{len(challenges)} challenge(s)")
    except BudgetExceeded as e:
        ctx.records.finish_round(rnd, str(e))
    ctx.records.flush()
    ctx.say(f"  {len(challenges)} challenge(s)")
    return {"challenges": challenges}


def node_respond(state: EventState) -> dict:
    ctx = state["ctx"]
    cids = state.get("challenges") or []
    rnd = ctx.records.start_round("response")
    ctx.say(f"round {rnd}: coder answers {len(cids)} challenge(s)")
    checks = {c["check_id"]: c for c in ctx.records.r["checks"].entries}
    try:
        lines = []
        for cid in cids:
            c = checks[cid]
            k = c["variable"]
            h = latest(ctx, k)
            lines.append(f"CHALLENGE {cid} on [{k}] {FIELD[k]['label']}\n  your answer: "
                         f"{json.dumps(h['value'], ensure_ascii=False)} (cited: {', '.join(x['source_id'] for x in h['evidence_used']) or 'none'})\n"
                         f"  claim: {c['challenge']['claim']}\n  proposed value: "
                         f"{json.dumps(c['challenge']['proposed_value'], ensure_ascii=False)}\n  evidence:\n"
                         + "\n".join("    " + _ev_line(ctx, ctx.records.evidence(s), k) for s in c["challenge"]["source_ids"]))
        user = (f"{event_header(ctx)}\n\nTASK: The verifier challenged some of your answers. For each challenge: "
                f"'accept' (give the new value and cite the evidence) or 'keep' (cite the evidence for your answer and "
                f"explain). You answer once; there is no further debate.\n\n" + "\n\n".join(lines))
        (j, r), = ctx.parallel([{"rnd": rnd, "stage": "response", "role": "coder", "system": CODER_SYSTEM, "user": user,
                                 "schema": "respond", "label": "response"}])
        got = {x.get("check_id"): x for x in (r.get("data") or {}).get("responses", [])}
        changed = []
        for cid in cids:
            c, x = checks[cid], got.get(cid)
            k = c["variable"]
            prev = latest(ctx, k)
            if x is None:
                ctx.records.add_check(rnd, "coder", k, "response", response={"decision": None, "why": "no reply"},
                                      outcome="unresolved")
                c["outcome"] = "unresolved: the coder did not reply"
                continue
            cites, _ = validate_citations(ctx, [{"source_id": s} for s in x.get("source_ids", [])])
            ctx.records.add_check(rnd, "coder", k, "response",
                                  response={"responds_to": cid, "decision": x["decision"], "value": x.get("value"),
                                            "source_ids": [q["source_id"] for q in cites], "why": x.get("why")})
            if x["decision"] == "accept":
                value = normalize_value(k, x.get("value"), "answered")
                # the challenge is the new input: accepting it needs verified evidence, which may be older than the answer
                if not same_value(value, prev["value"]) and cites:
                    ctx.records.record_decision(k, question_of(k), rnd, value, x.get("why") or "",
                                                [{"source_id": q["source_id"], "how_it_supports": "cited in the response "
                                                  f"to {cid}"} for q in cites], trigger=f"challenge {cid} accepted")
                    changed.append({"variable": k, "from": prev["value"], "to": value})
                    c["outcome"] = "accepted"
                elif same_value(value, prev["value"]):
                    c["outcome"] = "accepted (no change needed)"
                else:
                    c["outcome"] = "unresolved: accepted without citing verified evidence"
            else:
                c["outcome"] = "kept: unresolved"
        ctx.records.r["checks"].touch()
        ctx.records.note_round(rnd, values_changed=changed)
        ctx.records.finish_round(rnd, f"{len(changed)} value(s) changed after challenges")
    except BudgetExceeded as e:
        ctx.records.finish_round(rnd, str(e))
    ctx.records.flush()
    return {}


def node_route(state: EventState) -> dict:
    """Routing rules (section 6.3) and the audit sample; writes each question's final answer, route and signals."""
    ctx = state["ctx"]
    rnd = ctx.records.start_round("routing")
    checks = ctx.records.r["checks"].entries
    counts = Counter()
    for k in CODED_KEYS:
        h = latest(ctx, k)
        if h is None:
            ctx.records.record_decision(k, question_of(k), rnd, MISSING if VARIABLES[k]["kind"] != "list" else [],
                                        "never coded (the event stopped early)", [], trigger="error")
            h = latest(ctx, k)
        s = item_signals(ctx, k)
        my = [c for c in checks if c["variable"] == k]
        support = [c for c in my if c["type"] == "support check"]
        s["verifier_verdict"] = support[-1]["verdict"] if support else None
        unresolved = [c["check_id"] for c in my if c["type"] == "challenge" and str(c.get("outcome") or "").startswith(("kept", "unresolved"))]
        must, should = [], []
        kind = VARIABLES[k]["kind"]
        if unresolved:
            must.append(f"unresolved challenge {', '.join(unresolved)}")
        if s["rejected_changes"]:
            must.append("a change was attempted without new evidence")
        if s["n_changes"] > 1:
            must.append(f"value changed {s['n_changes']} times")
        if kind == "yesno" and s["says_yes"] and s["says_no"] and not is_missing(h["value"]):
            must.append("evidence both for and against")
        if k in JUDGMENT_KEYS and not is_missing(h["value"]):
            must.append("judgment item (reviewed until validated)")
        if k in EMDAT_REVISION_KEYS and emdat_differs(k, h["value"], ctx.emdat.get(k)):
            must.append(f"proposed EM-DAT revision (EM-DAT: {ctx.emdat.get(k)})")
        if s["outside_only"]:
            must.append("evidence only from outside the event's documents")
        if s["verifier_verdict"] == "not supported":
            must.append("the verifier found the cited evidence does not support the answer")
        if h.get("trigger") == "error":
            must.append(h["why"])
        if any(str(x.get("trigger") or "").startswith("challenge") for x in ctx.records.decision(k)["history"]):
            should.append("changed after a verifier challenge")
        if ctx.budget_hit:
            should.append(ctx.budget_hit)
        if is_missing(h["value"]):
            should.append("still missing after the search rounds")
        if kind == "description":
            should.append("description: drafted by the coder, edited by a person")
        if must:
            route, status = "must review", "flagged"
        elif should:
            route, status = "should review", "flagged"
        else:
            route, status = "accepted", "accepted"
            p = ctx.cs.audit_share
            draw = random.Random(f"{ctx.cs.random_seed}:{ctx.run.name}:{ctx.disno}:{k}").random()
            s["audit_probability"] = p
            if draw < p:
                route = "audit"
        s["reasons"] = must + should
        ctx.records.set_final(k, h["value"], status, route, s)
        counts[route] += 1
    ctx.records.finish_round(rnd, "routed: " + ", ".join(f"{v} {k}" for k, v in counts.items()))
    ctx.records.flush()
    ctx.say("routing: " + ", ".join(f"{v} {k}" for k, v in counts.items()))
    return {}


def emdat_differs(k, value, emdat_value) -> bool:
    """A proposed revision of an EM-DAT value. For the appeal (14), only Yes/No counts: RAs add the appeal's date."""
    if is_missing(value) and is_missing(emdat_value):
        return False
    if k == "14_appeal_intl_assistance":
        first = lambda v: (re.findall(r"[a-z]+", fold(v)) or ["--"])[0] if not is_missing(v) else "--"
        return first(value) != first(emdat_value) and not is_missing(emdat_value)
    return not same_value(value, emdat_value)


def build_graph():
    from langgraph.graph import END, START, StateGraph
    g = StateGraph(EventState)
    for name, fn in (("relevance", node_relevance), ("broad_read", node_broad_read), ("code", node_code),
                     ("control", node_control), ("targeted", node_targeted), ("verify", node_verify),
                     ("respond", node_respond), ("route", node_route)):
        g.add_node(name, fn)
    g.add_edge(START, "relevance")
    g.add_edge("relevance", "broad_read")
    g.add_edge("broad_read", "code")
    g.add_edge("code", "control")
    g.add_conditional_edges("control", route_after_control, {"targeted": "targeted", "verify": "verify", "route": "route"})
    g.add_edge("targeted", "control")
    g.add_conditional_edges("verify", lambda s: "respond" if s.get("challenges") else "route",
                            {"respond": "respond", "route": "route"})
    g.add_edge("respond", "route")
    g.add_edge("route", END)
    return g.compile()


# ═════════════════════════════════════════════════════════════════════════════
# 8. Running events (resumable)
# ═════════════════════════════════════════════════════════════════════════════

def open_coding_run(storage, settings: Settings, cs: CodingSettings, allow_settings_change=False) -> RunRecords:
    return RunRecords(storage, settings, allow_settings_change, extra={"coding": cs.for_record()})


def reopen_coding_run(storage, hint: Settings, run_name: str):
    """Opens an existing AI-coding run with the settings it was made with (for review and export).
    hint gives where to look (country, storage, dmv_root, ai_folder). -> (run, settings, coding settings)"""
    from dataclasses import fields as _fields
    path = storage.join(hint.ai_root(), run_name, "run_settings.json")
    rec = read_json(storage, path)
    if rec is None:
        raise FileNotFoundError(f"no run_settings.json in {storage.join(hint.ai_root(), run_name)}")
    names = {f.name for f in _fields(Settings)}
    settings = Settings(**{k: v for k, v in (rec.get("settings") or {}).items() if k in names})
    settings.run_name, settings.storage = run_name, hint.storage
    settings.dropbox_team_space = hint.dropbox_team_space
    cnames = {f.name for f in _fields(CodingSettings)}
    cs = CodingSettings(**{k: v for k, v in (rec.get("coding") or {}).items() if k in cnames})
    return RunRecords(storage, settings, extra={"coding": cs.for_record()}), settings, cs


def write_codebook(storage, run: RunRecords, country: str) -> str:
    """Saves the codebook the run used (as the models see it) in the run folder."""
    from dmv_codebook import codebook_markdown
    path = storage.join(run.folder, f"codebook_{CODEBOOK_VERSION.split()[0]}.md")
    storage.write_bytes(path, codebook_markdown(country).encode("utf-8"))
    return path


def test_model(llm, cs: CodingSettings) -> dict:
    """One tiny call per model role, to check the API key, the model names and the structured output."""
    out = {}
    for role, (model, effort) in {"coder": (cs.coder_model, cs.coder_effort),
                                  "verifier": (cs.verifier_model, cs.verifier_effort),
                                  "relevance": (cs.relevance_model, cs.relevance_effort)}.items():
        if model in [v.get("model") for v in out.values()] and effort in [v.get("effort") for v in out.values()]:
            continue
        t0 = time.time()
        r = llm.call(model, effort, "Return only JSON in the required format.", "DMV model test.",
                     "[test:a1] Floods in Bangladesh, June 2018 | The army evacuated villagers.\n\n"
                     "TASK: Is this document about a disaster in Bangladesh? Answer for document_id test:a1.",
                     SCHEMAS["relevance"], "relevance", 2000)
        out[role] = {"model": model, "effort": effort, "ok": r["ok"], "error": r.get("error"),
                     "answer": (r.get("data") or {}).get("documents"), "usage": r.get("usage"),
                     "seconds": round(time.time() - t0, 1)}
    return out


def event_status(storage, run: RunRecords, disno: str) -> Optional[dict]:
    return read_json(storage, storage.join(run.folder, disno, "_status.json"))


def code_event(storage, settings: Settings, cs: CodingSettings, run: RunRecords, corpus, events, disno: str, llm,
               progress=print, redo=False, graph=None) -> dict:
    """Codes one event. A finished event is skipped (unless redo); an unfinished one is moved aside to
    <Dis No>__incomplete_<time> (nothing is deleted) and coded again from the start."""
    folder = storage.join(run.folder, disno)
    st = event_status(storage, run, disno)
    if st and st.get("finished") and not redo:
        return {**st, "action": "skipped (already coded in this run)"}
    if storage.exists(folder):
        tag = "earlier" if (st and st.get("finished")) else "incomplete"
        storage.move(folder, f"{folder}__{tag}_{datetime.datetime.now():%Y%m%d-%H%M%S}")
        run._events.pop(disno, None)
    t0 = time.time()
    ctx = EventCtx(run, corpus, events, disno, cs, llm, progress)
    write_json(storage, storage.join(folder, "_status.json"), {"disno": disno, "started": utc_now(), "finished": False})
    if not ctx.docs:
        ctx.say("no documents assigned to this event: every item goes to review as missing")
    graph = graph or build_graph()
    graph.invoke({"ctx": ctx}, config={"recursion_limit": 60})
    calls = ctx.records.r["calls"].entries
    decisions = ctx.records.r["decisions"].entries
    summary = {"disno": disno, "started": None, "finished": True, "finished_at": utc_now(),
               "minutes": round((time.time() - t0) / 60, 1), "documents": len(ctx.docs),
               "documents_read": sum(1 for e in ctx.records.r["files"].entries if e["status"] == "read"),
               "evidence": len(ctx.records.r["evidence"].entries),
               "evidence_unverified": sum(1 for e in ctx.records.r["evidence"].entries if e["status"] == "unverified"),
               "searches": len(ctx.records.r["searches"].entries), "rounds": ctx.records.current_round(),
               "challenges": sum(1 for c in ctx.records.r["checks"].entries if c["type"] == "challenge"),
               "routes": dict(Counter(d["route"] for d in decisions)), "llm_calls": len(calls),
               "failed_calls": sum(1 for c in calls if not c["ok"]),
               "input_tokens": sum(c.get("input_tokens", 0) for c in calls),
               "cached_tokens": sum(c.get("cached_tokens", 0) for c in calls),
               "output_tokens": sum(c.get("output_tokens", 0) for c in calls),
               "cost_usd": round(sum(c.get("cost_usd", 0) for c in calls), 3), "budget_hit": ctx.budget_hit}
    st = event_status(storage, run, disno) or {}
    summary["started"] = st.get("started")
    write_json(storage, storage.join(folder, "_status.json"), summary)
    return {**summary, "action": "coded"}


def code_events(storage, settings, cs, run, corpus, events, disnos, llm, progress=print, redo=False):
    """Codes several events in turn (resumable); writes <run>/run_summary.json and <run>/audit_sample.json."""
    graph = build_graph()
    out = []
    for d in disnos:
        try:
            out.append(code_event(storage, settings, cs, run, corpus, events, d, llm, progress, redo, graph))
        except Exception as e:
            out.append({"disno": d, "action": f"error: {type(e).__name__}: {e}"})
            if progress:
                progress(f"[{d}] ERROR {type(e).__name__}: {e}")
        write_json(storage, storage.join(run.folder, "run_summary.json"), out)
    write_audit_list(storage, run, [o["disno"] for o in out if o.get("finished")])
    return out


def write_audit_list(storage, run, disnos) -> list:
    """The audit (spot-check) list: answers drawn at random from the accepted ones, with their probability."""
    rows = []
    for d in disnos:
        for x in read_json(storage, storage.join(run.folder, d, "3_decisions.json"), default=[]) or []:
            if x.get("route") == "audit":
                rows.append({"disno": d, "variable": x["variable"], "question": x["question"], "final": x["final"],
                             "probability": (x.get("signals") or {}).get("audit_probability")})
    write_json(storage, storage.join(run.folder, "audit_sample.json"), rows)
    return rows


def estimate_event(corpus, cs: CodingSettings, disno: str) -> dict:
    """Rough size of an event before coding: documents, page windows, calls and input tokens (no model calls)."""
    docs = corpus.event_documents(disno)
    wins = [w for w in corpus.windows if w["document_id"] in {d["document_id"] for d in docs}]
    chars = sum(len(corpus.window_text(w)) for w in wins)
    reads = max(1, round(chars / cs.read_batch_chars)) if wins else 0
    return {"disno": disno, "documents": len(docs), "page_windows": len(wins), "text_chars": chars,
            "relevance_calls": -(-len(docs) // cs.relevance_batch), "broad_read_calls_if_all_relevant": reads,
            "broad_read_input_tokens_if_all_relevant": chars // 4}

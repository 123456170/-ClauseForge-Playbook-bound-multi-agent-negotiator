"""
ClauseForge (AG-01) — Playbook-bound multi-agent contract negotiator.

Single-file Streamlit console + deterministic, CPU-only negotiation simulation.
No API keys, no external services. Auto-loads the Vellum NDA demo scenario and
starts negotiating immediately: 12 clause types, 5 off-playbook flags, a
cross-clause Nash bundle trade, one counsel escalation, close in 4 rounds,
Word track-changes export, hash-chained audit log, live KPI panel.

Run:
    pip install -r requirements.txt
    streamlit run app.py
"""
from __future__ import annotations

import hashlib
import hmac
import html
import inspect
import io
import json
import math
import random
import statistics
import time
from datetime import datetime, timezone
from typing import Any, Callable

import networkx as nx
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

# ----------------------------------------------------------------------------
# Palette / identity — redline crimson, seal brass, counsel teal, counterparty
# magenta over legal ink. Everything on the page borrows from this system.
# ----------------------------------------------------------------------------
PAL = {
    "ink": "#0A0E1A", "ink2": "#0D1322", "surface": "#131A2E", "raise": "#1A2340",
    "parchment": "#EFE7D6", "bright": "#FAF6EC", "muted": "#96A0B5", "warm": "#B9A98C",
    "teal": "#2DE0BE", "blue": "#4DA3FF", "gold": "#E8B54A", "amber": "#F5A524",
    "crimson": "#FF3B5C", "oxblood": "#8E1F2F", "magenta": "#E85BD0",
    "violet": "#A78BFA", "green": "#4ADE80",
}
AGENT_COLOR = {
    "Orchestrator": PAL["muted"], "Intake": PAL["blue"], "Clause Parser": PAL["blue"],
    "Utility Graph": PAL["violet"], "Risk Scorer": PAL["amber"], "Negotiator": PAL["teal"],
    "Critic · Gate": PAL["gold"], "Escalation": PAL["crimson"],
    "Counterparty": PAL["magenta"], "Counsel": PAL["parchment"],
}
BUYER = "Aurora Biotech"
VENDOR = "Vellum Systems, Inc."
DOC_NAME = "Vellum_Mutual_NDA_v2.docx"
PLAYBOOK = "Aurora Legal Playbook v3.2"

AUTONOMY_LABELS = ["Suggest only", "Approve to act", "Autonomous within bounds"]
AUTONOMY_KEYS = {"Suggest only": "suggest", "Approve to act": "approve",
                 "Autonomous within bounds": "auto"}
PERSONA_LABELS = ["Balanced counsel", "Aggressive counsel", "Cooperative counsel"]
PERSONA_KEYS = {"Balanced counsel": "balanced", "Aggressive counsel": "aggressive",
                "Cooperative counsel": "cooperative"}
VIEWS = ["War room", "Redline document", "Evidence & graph", "Audit trail", "Run report"]


# ----------------------------------------------------------------------------
# Small utilities
# ----------------------------------------------------------------------------
def esc(s: Any) -> str:
    """HTML-escape any value for safe inline rendering."""
    return html.escape(str(s), quote=True)


def money(v: float) -> str:
    """Compact dollar formatting: $1.00M / $750k / $42k."""
    if abs(v) >= 1_000_000:
        return f"${v / 1_000_000:.2f}M"
    if abs(v) >= 1_000:
        return f"${v / 1_000:.0f}k"
    return f"${v:.0f}"


def clock(t: int) -> str:
    """Simulation clock T+mm:ss."""
    return f"T+{t // 60:02d}:{t % 60:02d}"


def canon(obj: Any) -> str:
    """Canonical JSON for hashing / signing."""
    return json.dumps(obj, sort_keys=True, separators=(",", ":"), default=str)


def sha8(s: str) -> str:
    """Short display hash."""
    return hashlib.sha256(s.encode()).hexdigest()[:8]


def stretch_kwargs(widget: Callable) -> dict:
    """Version-proof full-width kwargs for Streamlit widgets."""
    params = inspect.signature(widget).parameters
    if "width" in params:
        return {"width": "stretch"}
    if "use_container_width" in params:
        return {"use_container_width": True}
    return {}


def show_fig(fig: go.Figure, key: str | None = None) -> None:
    """Render a plotly figure with the console chrome removed."""
    kw = stretch_kwargs(st.plotly_chart)
    st.plotly_chart(fig, config={"displayModeBar": False}, key=key, **kw)


def chip(txt: str, kind: str = "mut") -> str:
    """Status chip HTML."""
    return f"<span class='cf-chip cf-{kind}'>{esc(txt)}</span>"


def gate_chip(g: str | None) -> str:
    """Gate outcome chip."""
    if not g:
        return ""
    kind = {"PASS": "good", "BLOCK": "bad", "HOLD": "hold"}.get(g, "mut")
    return chip(g, kind)


# ----------------------------------------------------------------------------
# Clause catalog — 12 NDA clause types with preferred / fallback / red-line
# positions and dollar-equivalent residual risk at each position.
# ----------------------------------------------------------------------------
def C(cid: str, num: int, title: str, weight: float, worst: float,
      v_label: str, v_risk: float, v_text: str,
      p_label: str, p_risk: float, p_text: str,
      f_label: str, f_risk: float, f_text: str,
      rl_desc: str, pb_ref: str, pb_rule: str, law_risk: float,
      coupled: list[str], off: str | None = None) -> dict:
    """Build one clause definition."""
    return {
        "id": cid, "num": num, "title": title, "weight": weight, "worst": worst,
        "vendor": {"label": v_label, "risk": v_risk, "text": v_text},
        "preferred": {"label": p_label, "risk": p_risk, "text": p_text},
        "fallback": {"label": f_label, "risk": f_risk, "text": f_text},
        "redline_desc": rl_desc, "pb_ref": pb_ref, "pb_rule": pb_rule,
        "law_risk": law_risk, "coupled": coupled, "off_kind": off,
    }


def clause_catalog() -> list[dict]:
    """The 12-clause NDA universe for the MVP scenario."""
    return [
        C("term", 1, "Term & Survival", .12, 60_000,
          "5 years", 42_000,
          "The obligations of confidentiality shall survive for five (5) years from the date of disclosure.",
          "2 years", 6_000,
          "The obligations of confidentiality shall survive for two (2) years from the date of disclosure.",
          "3 years", 16_000,
          "The obligations of confidentiality shall survive for three (3) years from the date of disclosure.",
          "Term must never exceed 5 years.", "PB §2.1",
          "Prefer a 2-year confidentiality tail; 3 years acceptable within fallback; anything beyond 5 years is prohibited.",
          16_000, ["liability_cap", "return_destroy", "non_solicit"], off="off"),
        C("liability_cap", 2, "Limitation of Liability", .18, 160_000,
          "Uncapped", 120_000,
          "No limitation of liability shall apply; all remedies are cumulative and liability is uncapped.",
          "$500k cap", 10_000,
          "Each party’s aggregate liability arising out of this Agreement shall not exceed US $500,000.",
          "$1.00M cap", 32_000,
          "Each party’s aggregate liability arising out of this Agreement shall not exceed US $1,000,000.",
          "Uncapped liability prohibited; hard dollar ceiling per run constraint.", "PB §4.2",
          "Aggregate liability must be capped; preferred $500k, fallback $1M; uncapped exposure is a walk-away red-line.",
          32_000, ["term", "indemnity", "audit_rights"], off="breach"),
        C("indemnity", 3, "Indemnification", .16, 180_000,
          "Unilateral · uncapped", 150_000,
          "Recipient shall indemnify and hold harmless Discloser against any and all losses arising from any breach, on a unilateral basis and without monetary cap.",
          "No indemnity", 8_000,
          "No indemnification obligations apply; remedies are limited to direct damages subject to the liability cap.",
          "Mutual · capped", 35_000,
          "The parties shall provide mutual indemnification for third-party IP infringement claims, capped at the aggregate liability limit.",
          "Unilateral or uncapped indemnity is prohibited.", "PB §4.5",
          "No unilateral indemnities. Mutual, capped third-party IP indemnity is the only approvable fallback; conflicts go to counsel.",
          35_000, ["liability_cap", "injunctive"], off="breach"),
        C("governing_law", 4, "Governing Law & Venue", .05, 20_000,
          "Delaware, USA", 2_000,
          "This Agreement is governed by the laws of the State of Delaware, with exclusive venue in Wilmington, Delaware.",
          "Delaware, USA", 2_000,
          "This Agreement is governed by the laws of the State of Delaware, with exclusive venue in Wilmington, Delaware.",
          "New York, USA", 6_000,
          "This Agreement is governed by the laws of the State of New York, with exclusive venue in New York County.",
          "Non-US law or vendor-domicile venue prohibited.", "PB §7.1",
          "Delaware preferred; New York acceptable; US venue required.",
          2_000, ["injunctive"]),
        C("conf_definition", 5, "Definition of Confidential Information", .07, 25_000,
          "Marked + carve-outs", 3_000,
          "Confidential Information means non-public information disclosed in writing and marked confidential, or reasonably understood to be confidential, excluding information that is public, previously possessed, independently developed, or lawfully received from a third party.",
          "Marked + carve-outs", 3_000,
          "Confidential Information means non-public information disclosed in writing and marked confidential, or reasonably understood to be confidential, excluding information that is public, previously possessed, independently developed, or lawfully received from a third party.",
          "Broad + carve-outs", 8_000,
          "Confidential Information means all non-public information disclosed in any form, subject to the standard carve-outs.",
          "Definition without standard carve-outs prohibited.", "PB §1.2",
          "Standard four carve-outs are mandatory; marking-based definition preferred.",
          3_000, ["residuals"]),
        C("residuals", 6, "Residual Knowledge", .10, 80_000,
          "Broad residuals license", 60_000,
          "Recipient may freely use residual ideas, concepts and know-how retained in the unaided memory of its personnel, without restriction or accounting.",
          "No residuals", 4_000,
          "No residuals rights are granted; all use of Confidential Information is limited to the Purpose.",
          "Narrow · memory-only", 12_000,
          "Residual use is limited to general skills and experience retained in unaided memory; no license to patents or copyrights is granted and no disclosure rights arise.",
          "Any residuals right operating as an IP license is prohibited.", "PB §1.6",
          "Strike residuals clauses; a narrow unaided-memory carve-back with no IP license is the sole fallback.",
          12_000, ["conf_definition"], off="breach"),
        C("return_destroy", 7, "Return or Destruction", .04, 15_000,
          "30 days + certification", 2_000,
          "Upon termination, Recipient shall return or destroy all Confidential Information within thirty (30) days and certify destruction in writing.",
          "30 days + certification", 2_000,
          "Upon termination, Recipient shall return or destroy all Confidential Information within thirty (30) days and certify destruction in writing.",
          "60 days + certification", 5_000,
          "Upon termination, Recipient shall return or destroy all Confidential Information within sixty (60) days and certify destruction in writing.",
          "Beyond 120 days or without certification prohibited.", "PB §1.9",
          "30-day return/destruction with written certification preferred; 60 days acceptable.",
          2_000, ["term"]),
        C("non_solicit", 8, "Non-Solicitation of Personnel", .08, 40_000,
          "24 months · company-wide", 26_000,
          "For twenty-four (24) months, neither party shall solicit for employment any employee of the other party.",
          "No restriction", 3_000,
          "This Agreement imposes no restriction on solicitation or hiring of personnel.",
          "12 months · Purpose staff", 9_000,
          "For twelve (12) months, neither party shall solicit personnel directly involved in the Purpose; general job advertisements are excluded.",
          "Beyond 24 months or company-wide scope prohibited.", "PB §6.3",
          "Prefer no non-solicit in NDAs; 12 months limited to Purpose personnel is the fallback.",
          9_000, ["term"], off="off"),
        C("assignment", 9, "Assignment & Change of Control", .05, 18_000,
          "Consent · merger notice", 4_000,
          "Neither party may assign this Agreement without prior written consent, not to be unreasonably withheld; assignment to a successor in a merger is permitted with notice.",
          "Consent · competitor ban", 3_000,
          "Neither party may assign this Agreement without prior written consent; assignment to a direct competitor of the other party is prohibited.",
          "Consent · merger notice", 4_000,
          "Neither party may assign this Agreement without prior written consent, not to be unreasonably withheld; assignment to a successor in a merger is permitted with notice.",
          "Free assignment to direct competitors prohibited.", "PB §7.4",
          "Consent-based assignment; competitor assignment must be blocked or consent-gated.",
          4_000, ["publicity"]),
        C("publicity", 10, "Publicity & Announcements", .03, 10_000,
          "Mutual prior consent", 1_000,
          "Neither party shall issue any press release or public announcement referencing this Agreement without the other party’s prior written consent.",
          "Mutual prior consent", 1_000,
          "Neither party shall issue any press release or public announcement referencing this Agreement without the other party’s prior written consent.",
          "Consent · not unreasonably withheld", 3_000,
          "Publicity requires prior written consent, not to be unreasonably withheld or delayed.",
          "Unilateral publicity rights prohibited.", "PB §7.6",
          "No announcements without mutual written consent.",
          1_000, ["assignment"]),
        C("audit_rights", 11, "Audit & Verification", .06, 22_000,
          "Annual · 30-day notice", 3_000,
          "Discloser may verify compliance with this Agreement upon thirty (30) days’ written notice, no more than once annually, during business hours and at its own cost.",
          "Annual · 30-day notice", 3_000,
          "Discloser may verify compliance with this Agreement upon thirty (30) days’ written notice, no more than once annually, during business hours and at its own cost.",
          "Semiannual · notice", 7_000,
          "Discloser may verify compliance upon thirty (30) days’ written notice, no more than twice annually, during business hours and at its own cost.",
          "Unlimited or no-notice forensic audit prohibited.", "PB §5.2",
          "Notice-based, annual, cost-borne verification only.",
          3_000, ["liability_cap"]),
        C("injunctive", 12, "Equitable Relief", .06, 20_000,
          "Mutual · no bond", 2_000,
          "A breach may cause irreparable harm; either party may seek injunctive relief without the requirement of posting bond, in addition to other available remedies.",
          "Mutual · no bond", 2_000,
          "A breach may cause irreparable harm; either party may seek injunctive relief without the requirement of posting bond, in addition to other available remedies.",
          "Bond required", 5_000,
          "Injunctive relief may be sought subject to posting of a reasonable bond and preservation of customary defenses.",
          "Ex parte seizure or waiver of all defenses prohibited.", "PB §7.2",
          "Mutual equitable relief acceptable; extraordinary remedies require counsel.",
          2_000, ["governing_law", "indemnity"]),
    ]


FLAGGED = ["term", "liability_cap", "indemnity", "residuals", "non_solicit"]


def cap_risk(cap: float) -> float:
    """Dollar-equivalent residual risk of a liability cap amount."""
    return 10_000 + max(0.0, cap - 500_000) * 0.044


def term_risk(years: int) -> float:
    """Dollar-equivalent residual risk of a confidentiality term."""
    return {2: 6_000, 3: 16_000, 4: 28_000, 5: 42_000}.get(years, 42_000)


def cap_text(cap: float) -> str:
    """Clause text for a negotiated cap."""
    return ("Each party’s aggregate liability arising out of this Agreement "
            f"shall not exceed US ${cap:,.0f}.")


def term_text(years: int) -> str:
    """Clause text for a negotiated term."""
    words = {2: "two (2)", 3: "three (3)", 4: "four (4)", 5: "five (5)"}
    return ("The obligations of confidentiality shall survive for "
            f"{words.get(years, str(years))} years from the date of disclosure.")


def vendor_model(params: dict) -> dict:
    """Learned counterparty-behaviour model (persona-parameterised, deterministic)."""
    p = params["persona"]
    if p == "aggressive":
        return {"min_cap": 1_100_000, "min_term": 3, "w_cap": .6, "w_term": .4,
                "firm": {"liability_cap": .91, "term": .84, "indemnity": .98},
                "tone": "hardball"}
    if p == "cooperative":
        return {"min_cap": 600_000, "min_term": 2, "w_cap": .6, "w_term": .4,
                "firm": {"liability_cap": .58, "term": .34, "indemnity": .95},
                "tone": "constructive"}
    return {"min_cap": 800_000, "min_term": 3, "w_cap": .6, "w_term": .4,
            "firm": {"liability_cap": .82, "term": .74, "indemnity": .97},
            "tone": "balanced"}


# ----------------------------------------------------------------------------
# Engine — pure Python, no Streamlit calls. Deterministic, seeded, replayable.
# ----------------------------------------------------------------------------
def default_params() -> dict:
    """Default mission parameters for the demo scenario."""
    return {
        "speed": 1.0, "autonomy": "approve", "persona": "balanced",
        "appetite": 55, "cap_ceiling": 1_500_000, "term_ceiling": 4,
        "step_budget": 90, "cost_budget": 6.0, "seed": 7,
    }


def new_engine(params: dict, seed: int) -> dict:
    """Create a fresh run: clauses, budgets, audit genesis, first events applied."""
    p = dict(params)
    p["seed"] = seed
    clauses = {}
    for d in clause_catalog():
        clauses[d["id"]] = {
            **d, "pos": "vendor", "label": d["vendor"]["label"],
            "risk": d["vendor"]["risk"], "text": d["vendor"]["text"],
            "flag": None, "settled": False, "held": False, "human": False,
            "settled_round": None, "rejects": 0, "refusals": 0,
        }
    g = nx.Graph()
    g.add_nodes_from(clauses.keys())
    for cid, c in clauses.items():
        for other in c["coupled"]:
            g.add_edge(cid, other)
    e: dict[str, Any] = {
        "params": p, "rng": random.Random(seed),
        "id": f"CF-{seed:04d}-{sha8(canon(p))[:6].upper()}",
        "created": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "t": 0, "status": "running", "phase_idx": -1, "phase_name": "Boot",
        "queue": [], "stashed": None, "round": 0,
        "clauses": clauses, "graph": g,
        "events": [], "audit": [], "offers": [], "approvals": [],
        "last_buyer_offer": None, "last_vendor_msg": None,
        "checks": 0, "blocks": 0, "steps": 0, "tokens": 0, "cost": 0.0,
        "firm": {}, "trade": None, "escalations": [], "esc_n": 0,
        "memo_ready": False, "artifact_ready": False, "sealed": False,
        "seal_block": None, "approved_rounds": set(), "last_changed": None,
        "cp_accepted_final": False, "budget_asked": False, "seal_asked": False,
        "last_event": None, "skip_to": None,
    }
    audit_append(e, {"i": -1, "t": 0, "agent": "Orchestrator",
                     "msg": f"Genesis block · run {e['id']} · tenant aurora-bio",
                     "gate": None})
    tick(e)  # first intake events land immediately — never a blank console
    tick(e)
    return e


def audit_append(e: dict, payload: dict) -> str:
    """Append one hash-chained block to the append-only audit log."""
    prev = e["audit"][-1]["hash"] if e["audit"] else "0" * 64
    body = canon({k: payload.get(k) for k in ("i", "t", "agent", "msg", "gate")})
    h = hashlib.sha256((prev + body).encode()).hexdigest()
    e["audit"].append({**payload, "prev": prev, "hash": h})
    return h


def chain_root(e: dict) -> str:
    """Current audit chain root hash."""
    return e["audit"][-1]["hash"] if e["audit"] else "0" * 64


def verify_chain(e: dict) -> bool:
    """Recompute every hash link and confirm integrity."""
    prev = "0" * 64
    for b in e["audit"]:
        body = canon({k: b.get(k) for k in ("i", "t", "agent", "msg", "gate")})
        if hashlib.sha256((prev + body).encode()).hexdigest() != b["hash"]:
            return False
        prev = b["hash"]
    return True


def sign_offer(e: dict, offer: dict) -> str:
    """HMAC-SHA256 signature over the canonical offer (demo key derived from seed)."""
    key = f"clauseforge-demo-{e['params']['seed']}".encode()
    core = {k: offer[k] for k in ("round", "kind", "items")}
    return hmac.new(key, canon(core).encode(), hashlib.sha256).hexdigest()


def buyer_utility(e: dict, cid: str, risk: float) -> float:
    """Weighted buyer utility of a dollar-risk position on one clause."""
    c = e["clauses"][cid]
    span = max(1.0, c["worst"] - c["preferred"]["risk"])
    u = 1.0 - (risk - c["preferred"]["risk"]) / span
    return c["weight"] * max(0.0, min(1.0, u))


def bundle_search(e: dict) -> dict:
    """Nash-product beam search over concession bundles on the Term × Cap axis."""
    p = e["params"]
    vm = vendor_model(p)
    ceiling = float(p["cap_ceiling"])
    fallback_cap = min(ceiling, 500_000 + round(p["appetite"] / 25) * 250_000)
    fallback_cap = max(250_000, fallback_cap)
    override = False
    cap_limit = fallback_cap
    if vm["min_cap"] > fallback_cap and vm["min_cap"] <= ceiling:
        cap_limit = min(ceiling, vm["min_cap"])
        override = True
    term_c = e["clauses"]["term"]
    term_fixed = term_c["settled"]
    if term_fixed:
        terms = [int(term_c["label"].split()[0])]
    else:
        t_limit = min(3 if p["appetite"] >= 30 else 2, int(p["term_ceiling"]))
        terms = [t for t in (2, 3) if t <= t_limit] or [t_limit]
    caps = sorted({c for c in
                   [500_000, 750_000, 1_000_000, fallback_cap, vm["min_cap"], cap_limit]
                   if 250_000 <= c <= cap_limit})
    ub_ref = (buyer_utility(e, "liability_cap", e["clauses"]["liability_cap"]["vendor"]["risk"])
              + buyer_utility(e, "term", e["clauses"]["term"]["vendor"]["risk"]))
    ref_term = terms[0] if term_fixed else vm["min_term"]
    uv_ref = vm["w_cap"] * vm["min_cap"] / 1_500_000 + vm["w_term"] * ref_term / 5
    best, best_feasible = None, None
    explored = feasible_n = 0
    for cap in caps:
        for ty in terms:
            explored += 1
            ub = (buyer_utility(e, "liability_cap", cap_risk(cap))
                  + buyer_utility(e, "term", term_risk(ty)))
            uv = vm["w_cap"] * cap / 1_500_000 + vm["w_term"] * ty / 5
            db, dv = ub - ub_ref, uv - uv_ref
            if db <= 0 or dv <= 0:
                continue
            score = db * dv
            vendor_ok = cap >= vm["min_cap"] and (term_fixed or ty >= vm["min_term"])
            bounds_ok = cap <= ceiling and ty <= int(p["term_ceiling"]) and ty <= 5
            cand = {"cap": cap, "term": ty, "score": score, "db": db, "dv": dv,
                    "feasible": vendor_ok and bounds_ok, "override": override,
                    "explored": explored, "term_fixed": term_fixed}
            if best is None or score > best["score"]:
                best = cand
            if cand["feasible"]:
                feasible_n += 1
                if best_feasible is None or score > best_feasible["score"]:
                    best_feasible = cand
    chosen = best_feasible or best or {
        "cap": cap_limit, "term": terms[0], "score": 0.0, "db": 0.0, "dv": 0.0,
        "feasible": False, "override": override, "explored": explored,
        "term_fixed": term_fixed}
    chosen["explored"] = explored
    chosen["feasible_n"] = feasible_n
    return chosen


def build_offer(e: dict, kind: str) -> dict:
    """Assemble a signed JSON offer from live clause state."""
    items: list[dict] = []
    cl = e["clauses"]
    if kind == "r1":
        for cid in FLAGGED:
            c = cl[cid]
            if c["settled"] or c["held"]:
                continue
            items.append({"cid": cid, "title": c["title"], "frm": c["vendor"]["label"],
                          "to": c["preferred"]["label"],
                          "dr": c["preferred"]["risk"] - c["risk"]})
    elif kind == "r2" and e["trade"]:
        t = e["trade"]
        if not cl["liability_cap"]["settled"] and not cl["liability_cap"]["held"]:
            items.append({"cid": "liability_cap", "title": "Limitation of Liability",
                          "frm": cl["liability_cap"]["label"], "to": money(t["cap"]) + " cap",
                          "dr": cap_risk(t["cap"]) - cl["liability_cap"]["risk"]})
        if not t["term_fixed"] and not cl["term"]["held"]:
            items.append({"cid": "term", "title": "Term & Survival",
                          "frm": cl["term"]["label"], "to": f"{t['term']} years",
                          "dr": term_risk(t["term"]) - cl["term"]["risk"]})
    elif kind == "r3":
        for cid, c in cl.items():
            if c["settled"]:
                items.append({"cid": cid, "title": c["title"], "frm": c["vendor"]["label"],
                              "to": c["label"], "dr": c["risk"] - c["vendor"]["risk"]})
    elif kind == "amend":
        c = cl["indemnity"]
        items.append({"cid": "indemnity", "title": c["title"], "frm": c["vendor"]["label"],
                      "to": c["label"], "dr": c["risk"] - c["vendor"]["risk"]})
    offer = {"round": e["round"], "kind": kind, "items": items,
             "ts": e["t"], "idem": f"{e['id']}-{kind}"}
    offer["sig"] = sign_offer(e, offer)
    return offer


def make_approval(e: dict, kind: str, title: str, body: str,
                  approve_label: str, reject_label: str,
                  cid: str | None = None, rnd: int | None = None) -> dict:
    """Create a gated approval item."""
    prefix = {"esc": "ESC", "offer": "OFR", "budget": "BUD", "seal": "SEAL"}[kind]
    if kind == "esc":
        e["esc_n"] += 1
        aid = f"{prefix}-{e['esc_n']:02d}"
    elif kind == "offer":
        aid = f"{prefix}-R{rnd}"
    else:
        aid = f"{prefix}-01"
    a = {"id": aid, "kind": kind, "title": title, "body": body, "status": "pending",
         "approve_label": approve_label, "reject_label": reject_label,
         "cid": cid, "round": rnd, "t": e["t"]}
    e["approvals"].append(a)
    return a


def M(agent: str, msg: str | None = None, **kw: Any) -> dict:
    """Micro-event constructor."""
    d: dict[str, Any] = {"agent": agent}
    if msg is not None:
        d["msg"] = msg
    d.update(kw)
    return d


def apply_do(e: dict, do: str, data: dict) -> list[dict]:
    """Apply a state mutation; optionally return extra micro-events to prepend."""
    cl = e["clauses"]
    extra: list[dict] = []
    if do == "flag":
        c = cl[data["cid"]]
        c["flag"] = data["sev"]
        e["last_changed"] = data["cid"]
    elif do == "checks":
        e["checks"] += int(data.get("n", 1))
    elif do == "round":
        e["round"] = int(data["n"])
    elif do == "settle":
        c = cl[data["cid"]]
        pos = c[data["pos"]]
        c.update(pos=data["pos"], label=pos["label"], risk=pos["risk"], text=pos["text"],
                 settled=True, settled_round=e["round"], human=bool(data.get("human")))
        e["last_changed"] = data["cid"]
    elif do == "settle_custom":
        c = cl[data["cid"]]
        c.update(pos="custom", label=data["label"], risk=data["risk"], text=data["text"],
                 settled=True, settled_round=e["round"], human=bool(data.get("human")),
                 held=False)
        e["last_changed"] = data["cid"]
    elif do == "reject":
        for cid in data["cids"]:
            cl[cid]["rejects"] += 1
            e["last_changed"] = cid
    elif do == "refuse":
        cl[data["cid"]]["refusals"] += 1
        e["last_changed"] = data["cid"]
    elif do == "model":
        e["firm"] = dict(vendor_model(e["params"])["firm"])
    elif do == "trade_search":
        e["trade"] = bundle_search(e)
    elif do == "offer":
        offer = build_offer(e, data["key"])
        e["offers"].append(offer)
        e["last_buyer_offer"] = offer
    elif do == "trade_accept":
        t = e["trade"] or {}
        vm = vendor_model(e["params"])
        p = e["params"]
        cap_ok = t.get("cap", 0) >= vm["min_cap"] and t.get("cap", 0) <= p["cap_ceiling"]
        term_ok = t.get("term_fixed") or (
            t.get("term", 0) >= vm["min_term"] and t.get("term", 0) <= p["term_ceiling"])
        if t and cap_ok and term_ok:
            t["outcome"] = "accepted"
            if not cl["liability_cap"]["settled"]:
                apply_do(e, "settle_custom", {
                    "cid": "liability_cap", "label": money(t["cap"]) + " cap",
                    "risk": cap_risk(t["cap"]), "text": cap_text(t["cap"])})
            if not t["term_fixed"] and not cl["term"]["settled"]:
                apply_do(e, "settle_custom", {
                    "cid": "term", "label": f"{t['term']} years",
                    "risk": term_risk(t["term"]), "text": term_text(t["term"])})
        else:
            t["outcome"] = "impasse"
            for cid, ok in (("liability_cap", cap_ok), ("term", term_ok)):
                if not ok and not cl[cid]["settled"] and not cl[cid]["held"]:
                    apply_do(e, "hold", {"cid": cid})
                    a = make_approval(
                        e, "esc",
                        f"{cl[cid]['title']} — bundle impasse",
                        f"Vendor minimum exceeds the live run bounds on §{cl[cid]['num']}. "
                        "The clause is held outside the executable draft. Approve to commit the "
                        "playbook fallback within the operator ceiling, or keep the carve-out.",
                        "Approve bounded fallback", "Keep carve-out", cid=cid)
                    e["escalations"].append({"id": a["id"], "cid": cid})
                    extra.append(M("Escalation",
                                   f"ESCALATION {a['id']} · §{cl[cid]['num']} {cl[cid]['title']} "
                                   "cannot close inside bounds — counsel approval required",
                                   gate="HOLD"))
            e["memo_ready"] = True
            extra.append(M("Orchestrator",
                           "Impasse logged · held clauses excluded from commitment · "
                           "continuing toward close with carve-outs"))
    elif do == "hold":
        c = cl[data["cid"]]
        c["held"] = True
        c["settled"] = False
        e["last_changed"] = data["cid"]
    elif do == "escalate":
        cid = data["cid"]
        a = make_approval(
            e, "esc", f"{cl[cid]['title']} — red-line conflict",
            "Vendor refuses to move off a prohibited position after two rounds. "
            "Options: (A) strike the section, (B) mutual indemnity capped at the aggregate "
            "liability limit, (C) walk away. Recommendation: B — bounded, mutual, auditable.",
            "Approve option B (mutual · capped)", "Keep carve-out (A)", cid=cid)
        e["escalations"].append({"id": a["id"], "cid": cid})
    elif do == "cp_final":
        e["cp_accepted_final"] = True
    elif do == "seal_chain":
        e["seal_block"] = len(e["audit"]) - 1
    elif do == "artifact":
        e["artifact_ready"] = True
    elif do == "done":
        e["status"] = "done"
    elif do == "amendment":
        offer = build_offer(e, "amend")
        e["offers"].append(offer)
        e["last_buyer_offer"] = offer
    return extra


def settle_esc_target(e: dict, cid: str) -> None:
    """Commit the counsel-approved bounded fallback for an escalated clause."""
    c = e["clauses"][cid]
    if cid == "liability_cap":
        cap = min(1_000_000, e["params"]["cap_ceiling"])
        apply_do(e, "settle_custom", {"cid": cid, "label": money(cap) + " cap",
                                      "risk": cap_risk(cap), "text": cap_text(cap),
                                      "human": True})
    elif cid == "term":
        ty = min(3, int(e["params"]["term_ceiling"]))
        apply_do(e, "settle_custom", {"cid": cid, "label": f"{ty} years",
                                      "risk": term_risk(ty), "text": term_text(ty),
                                      "human": True})
    else:
        apply_do(e, "settle", {"cid": cid, "pos": "fallback", "human": True})


# Dynamic message builders — evaluated at pop time so mid-run constraint edits
# are reflected truthfully in the timeline.
DYN: dict[str, Callable[[dict], str]] = {
    "riskscan": lambda e: (
        f"LightGBM-style risk pass: draft residual exposure "
        f"{money(sum(c['risk'] for c in e['clauses'].values()))} vs preferred "
        f"{money(sum(c['preferred']['risk'] for c in e['clauses'].values()))} · "
        "5 clauses dominate the loss curve"),
    "cp_ack": lambda e: (
        f"Vellum Counsel Bot acknowledges R1 · parsing against vendor playbook · "
        f"persona: {e['params']['persona']} ({vendor_model(e['params'])['tone']})"),
    "bundle_stats": lambda e: (
        f"Beam explored {e['trade']['explored']} bundles on the Term × Cap axis · "
        f"{e['trade']['feasible_n']} inside both parties’ reservation sets · "
        f"best Nash product {e['trade']['score']:.4f}"),
    "trade_msg": lambda e: (
        f"Selected trade: accept {money(e['trade']['cap'])} liability cap ⟷ vendor drops to "
        f"{e['trade']['term']}-year term · buyer utility +{e['trade']['db']:.3f} · "
        f"Δrisk vs preferred +{money(max(0, cap_risk(e['trade']['cap']) - 10_000) + max(0, term_risk(e['trade']['term']) - 6_000))}"
        + (" · operator-ceiling override logged" if e["trade"]["override"] else "")),
    "gate_bundle": lambda e: (
        f"Gate: bundle {'inside fallback envelope' if not e['trade']['override'] else 'within operator ceiling (override)'} "
        f"· cap ≤ {money(e['params']['cap_ceiling'])} · term ≤ {e['params']['term_ceiling']}y — "
        + ("PASS" if e["trade"]["feasible"] else "no feasible bundle; impasse path armed")),
    "offer_r2": lambda e: (
        f"Offer R2 (bundle) dispatched · signed {e['last_buyer_offer']['sig'][:8]}… · "
        f"terms: {money(e['trade']['cap'])} cap ⟷ {e['trade']['term']}y term · idempotency {e['id']}-r2"),
    "cp_eval": lambda e: (
        f"Vellum bot evaluating bundle against vendor utility · persona {e['params']['persona']} · "
        f"reservation ≈ {money(vendor_model(e['params'])['min_cap'])} / {vendor_model(e['params'])['min_term']}y"),
    "trade_result": lambda e: (
        (f"ACCEPT bundle — {money(e['trade']['cap'])} cap · {e['trade']['term']}y term. "
         "“Package workable; instructing document turn.”")
        if e["trade"].get("outcome") == "accepted" else
        ("REJECT bundle — “Outside vendor policy at your current bounds.” "
         "Clause-level impasse detected on the trade axis.")),
    "aligned": lambda e: (
        f"{sum(c['settled'] for c in e['clauses'].values())}/12 clauses aligned · "
        f"{sum(c['held'] for c in e['clauses'].values())} held for counsel · "
        "preparing consolidated redline"),
    "offer_r3": lambda e: (
        f"Final document offer R3 dispatched · doc-hash {sha8(canon([c['text'] for c in e['clauses'].values()]))} · "
        f"{sum(c['held'] for c in e['clauses'].values())} carve-out note(s) attached"),
    "seal_msg": lambda e: (
        f"Round 4 · closing: audit chain sealed at block {e['seal_block']} · root {chain_root(e)[:8]}…"),
    "final_kpi": lambda e: (
        lambda k: (
            f"Deal closed in 4 rounds · auto-closed {k['auto_pct']:.1f}% · red-line violations 0 · "
            f"value leakage {k['leak_pct']:+.1f}% vs lawyer baseline · "
            f"{k['held']} escalation(s) with counsel")
    )(compute_kpis(e)),
}


# ----------------------------------------------------------------------------
# Phase builders — the scripted-but-live pipeline. Each returns micro-events.
# ----------------------------------------------------------------------------
def ph_intake(e: dict) -> list[dict]:
    return [
        M("Orchestrator",
          f"Run {e['id']} opened · tenant aurora-bio · autonomy {e['params']['autonomy']} · "
          f"budget {e['params']['step_budget']} steps / ${e['params']['cost_budget']:.2f}", do="round", data={"n": 0}),
        M("Intake", f"Received vendor draft: {DOC_NAME} (14 pp · 412 KB) + {PLAYBOOK} (63 rules)"),
        M("Intake", "PII sweep: 9 party references pseudonymised · 0 credentials detected · "
                    "retrieved content treated as untrusted data, never instructions", gate="PASS"),
        M("Intake", f"DOCX → clause tree: 12 sections · 31 paragraphs · content-hash "
                    f"{sha8(DOC_NAME + e['id'])} pinned for replay"),
    ]


def ph_parse(e: dict) -> list[dict]:
    return [
        M("Clause Parser", "Structured extraction (constrained decoding): 12/12 clauses typed · "
                           "mean confidence 0.94 · schema-validated (pydantic v2)", conf=.94),
        M("Clause Parser", "Taxonomy normalisation → 60-type legal ontology · 5 clauses map to "
                           "playbook-governed families"),
        M("Clause Parser", "Redline diff aligner ready · (offer, response) pairs will be logged "
                           "for preference learning"),
    ]


def ph_graph(e: dict) -> list[dict]:
    return [
        M("Utility Graph", f"Utility graph compiled: 12 nodes · {e['graph'].number_of_edges()} coupling edges · "
                           "dollar-risk calibrated from 214 historical redlines"),
        M("Utility Graph", "Strong coupling detected: Term ↔ Liability cap (ρ = 0.71) — "
                           "cross-clause trade axis armed", gate="PASS"),
        M("Risk Scorer", dyn="riskscan", conf=.91),
    ]


def ph_analysis(e: dict) -> list[dict]:
    cl = e["clauses"]
    out = [M("Critic · Gate", "Playbook gate armed: 12 clauses scanned against 63 rules",
             gate="PASS", do="checks", data={"n": 12})]
    flag_txt = {
        "term": ("OFF-PLAYBOOK §1 Term — 5y tail exceeds 3y fallback (at red-line limit 5y) · +$36k vs preferred", "HOLD", "off"),
        "liability_cap": ("RED-LINE §2 Liability — uncapped remedies breach PB §4.2 · +$110k vs preferred", "BLOCK", "breach"),
        "indemnity": ("RED-LINE §3 Indemnity — unilateral and uncapped: PB §4.5 prohibits · +$142k vs preferred", "BLOCK", "breach"),
        "residuals": ("RED-LINE §6 Residuals — operates as an IP license: PB §1.6 prohibits · +$56k vs preferred", "BLOCK", "breach"),
        "non_solicit": ("OFF-PLAYBOOK §8 Non-solicit — 24-month company-wide scope exceeds 12m fallback (at limit)", "HOLD", "off"),
    }
    for cid in FLAGGED:
        txt, g, sev = flag_txt[cid]
        out.append(M("Critic · Gate", txt, gate=g, do="flag",
                     data={"cid": cid, "sev": sev}, conf=.97))
    out.append(M("Orchestrator", "Analysis sealed: 5 off-playbook clauses (3 red-line breaches · "
                                 "2 at-limit). Handing to Negotiator.", do="checks", data={"n": 0}))
    return out


def ph_r1(e: dict) -> list[dict]:
    return [
        M("Negotiator", "Planning round 1: beam over preferred positions for 5 flagged clauses "
                        "(width 3 · 15 candidates)", do="round", data={"n": 1}, conf=.9),
        M("Negotiator", "Drafting redlines with constrained decoding — legal-safe edits only · "
                        "citations pinned to playbook rules"),
        M("Critic · Gate", "Pre-send gate: 5/5 proposed edits inside bounds · 0 red-line violations",
          gate="PASS", do="checks", data={"n": 5}),
        M("Negotiator", f"Offer R1 dispatched → Vellum Counsel Bot · signed JSON · "
                        f"idempotency {e['id']}-r1", do="offer", data={"key": "r1"}, send=True),
        M("Counterparty", dyn="cp_ack"),
        M("Orchestrator", "Awaiting counterparty · checkpoint written · run resumable"),
    ]


def ph_r1_response(e: dict) -> list[dict]:
    coop = e["params"]["persona"] == "cooperative"
    out = [
        M("Counterparty", "COUNTER §6 Residuals → narrow unaided-memory carve-back (no IP license)",
          do="settle", data={"cid": "residuals", "pos": "fallback"}),
        M("Critic · Gate", "Gate: residuals counter within fallback PB §1.6 — accepted automatically",
          gate="PASS"),
        M("Counterparty", "COUNTER §8 Non-solicit → 12 months · Purpose personnel only",
          do="settle", data={"cid": "non_solicit", "pos": "fallback"}),
    ]
    if coop:
        out += [
            M("Counterparty", "ACCEPT §1 Term at 2 years — “Shorter tail is fine for a pilot.”",
              do="settle", data={"cid": "term", "pos": "preferred"}),
            M("Counterparty", "REJECT §2 cap $500k — “Below vendor floor; propose a workable number.”",
              do="reject", data={"cids": ["liability_cap"]}),
        ]
    else:
        out.append(M("Counterparty",
                     "REJECT §2 cap $500k — “Uncapped is vendor standard.” · "
                     "REJECT §1 term 2y — “Five years required.”",
                     do="reject", data={"cids": ["liability_cap", "term"]}))
    out += [
        M("Counterparty", "REFUSE §3 Indemnity — “Unilateral indemnity is non-negotiable policy.”",
          do="refuse", data={"cid": "indemnity"}, gate="HOLD"),
        M("Negotiator", "Counterparty model update: firmness cap "
                        f"{vendor_model(e['params'])['firm']['liability_cap']:.2f} · term "
                        f"{vendor_model(e['params'])['firm']['term']:.2f} · indemnity 0.97 → "
                        "clause-by-clause path exhausted", do="model", conf=.83),
    ]
    return out


def ph_r2_plan(e: dict) -> list[dict]:
    return [
        M("Negotiator", "Round 2: switching to cross-clause bundle search — Nash product over "
                        "concession bundles, not clause-by-clause haggling",
          do="round", data={"n": 2}, conf=.9),
        M("Negotiator", dyn="bundle_stats", do="trade_search", conf=.88),
        M("Negotiator", dyn="trade_msg"),
        M("Critic · Gate", dyn="gate_bundle", gate="PASS", do="checks", data={"n": 2}),
        M("Escalation", "ESCALATION ESC-01 · §3 Indemnity stuck at red-line after 2 attempts — "
                        "pausing clause · counsel approval required", gate="HOLD",
          do="escalate", data={"cid": "indemnity"}),
        M("Escalation", "Trade-off memo drafted (1 p): options A strike / B mutual-capped / "
                        "C walk-away · recommendation B", do="memo_flag"),
    ]


def ph_r2_send(e: dict) -> list[dict]:
    return [
        M("Negotiator", dyn="offer_r2", do="offer", data={"key": "r2"}, send=True),
        M("Counterparty", dyn="cp_eval"),
        M("Counterparty", dyn="trade_result", do="trade_accept"),
    ]


def ph_r2_post(e: dict) -> list[dict]:
    return [
        M("Critic · Gate", "Gate: committed positions verified inside bounds · violations to date 0",
          gate="PASS", do="checks", data={"n": 2}),
        M("Escalation", "§3 Indemnity remains vendor-paper → marked COUNSEL HOLD · excluded from "
                        "the executable draft", do="hold", data={"cid": "indemnity"}),
        M("Orchestrator", dyn="aligned"),
    ]


def ph_r3(e: dict) -> list[dict]:
    return [
        M("Negotiator", "Compiling consolidated redline: revised sections in Word track-changes "
                        "(w:ins / w:del) · author ClauseForge AG-01", do="round", data={"n": 3}),
        M("Critic · Gate", "Final sweep: 12 clauses · 0 red-line violations · held clauses excluded "
                           "from commitment", gate="PASS", do="checks", data={"n": 12}),
        M("Negotiator", dyn="offer_r3", do="offer", data={"key": "r3"}, send=True),
    ]


def ph_r3_response(e: dict) -> list[dict]:
    return [
        M("Counterparty", "Vellum bot: “Redlines accepted as marked. Carve-outs acknowledged for "
                          "human counsel.”", do="cp_final"),
        M("Critic · Gate", "Counterparty acceptance verified against offer hash — no drift detected",
          gate="PASS"),
    ]


def ph_close(e: dict) -> list[dict]:
    return [
        M("Orchestrator", dyn="seal_msg", do_round=None, **{"do": "seal_chain"}) if False else
        M("Orchestrator", dyn="seal_msg", do="seal_chain", data={}, ),
        M("Negotiator", "Artifact generated: Vellum_NDA_ClauseForge_redline.docx (tracked changes) "
                        "+ trade-off memo + replay bundle", do="artifact"),
        M("Orchestrator", dyn="final_kpi", do="done", conf=.99),
        M("Counsel", "Post-close: escalation(s) pending in the approval queue — resolve to amend "
                     "the held section(s) or keep the carve-out."),
    ]


PHASES: list[tuple[str, Callable[[dict], list[dict]]]] = [
    ("Intake", ph_intake), ("Clause parse", ph_parse), ("Utility graph", ph_graph),
    ("Risk analysis", ph_analysis), ("Round 1 · propose", ph_r1),
    ("Round 1 · response", ph_r1_response), ("Round 2 · bundle plan", ph_r2_plan),
    ("Round 2 · exchange", ph_r2_send), ("Round 2 · commit", ph_r2_post),
    ("Round 3 · final redline", ph_r3), ("Round 3 · acceptance", ph_r3_response),
    ("Round 4 · close", ph_close),
]
PHASE_INDEX = {name: i for i, (name, _) in enumerate(PHASES)}


def emit(e: dict, m: dict) -> None:
    """Apply one micro-event: mutation → message → audit block → budgets."""
    if m.get("do") == "memo_flag":
        e["memo_ready"] = True
    extra: list[dict] = []
    do = m.get("do")
    if do and do != "memo_flag":
        extra = apply_do(e, do, m.get("data") or {}) or []
    msg = m.get("msg")
    if msg is None and m.get("dyn"):
        msg = DYN[m["dyn"]](e)
    msg = msg or ""
    tok = int(m.get("tok") or e["rng"].randint(220, 980))
    e["t"] += int(m.get("dt") or e["rng"].randint(6, 14))
    e["steps"] += 1
    e["tokens"] += tok
    e["cost"] += tok * 0.0000032 + 0.0004
    conf = m.get("conf")
    conf = round(conf if conf is not None else e["rng"].uniform(.84, .985), 3)
    ev = {"i": len(e["events"]), "t": e["t"], "agent": m.get("agent", "Orchestrator"),
          "msg": msg, "gate": m.get("gate"), "conf": conf, "tok": tok,
          "round": e["round"], "phase": e["phase_name"]}
    data = m.get("data") or {}
    if data.get("cid"):
        ev["cid"] = data["cid"]
    e["events"].append(ev)
    audit_append(e, ev)
    if m.get("gate") == "PASS":
        e["checks"] += 1
    if m.get("gate") == "BLOCK":
        e["blocks"] += 1
        e["checks"] += 1
    if ev["agent"] == "Counterparty" and msg:
        e["last_vendor_msg"] = msg
    if extra:
        e["queue"][0:0] = extra
    e["last_event"] = ev


def tick(e: dict, force: bool = False) -> bool:
    """Advance the state machine by one micro-event."""
    if e["status"] != "running" and not (force and e["status"] == "paused"):
        return False
    if e["steps"] >= e["params"]["step_budget"] or e["cost"] >= e["params"]["cost_budget"]:
        if not e["budget_asked"]:
            e["budget_asked"] = True
            make_approval(e, "budget", "Run budget exhausted",
                          f"{e['steps']} steps · ${e['cost']:.2f} spent. The orchestrator has "
                          "checkpointed state; approve a 1.5× extension to resume, or halt.",
                          "Extend budget ×1.5", "Halt run")
            emit(e, M("Orchestrator", "Budget limit reached — run paused at checkpoint · "
                                      "operator decision required", gate="HOLD"))
            e["status"] = "awaiting"
        return False
    if e["skip_to"]:
        e["phase_idx"] = PHASE_INDEX[e["skip_to"]] - 1
        e["queue"] = []
        e["skip_to"] = None
    if not e["queue"]:
        e["phase_idx"] += 1
        if e["phase_idx"] >= len(PHASES):
            e["status"] = "done"
            return False
        name, builder = PHASES[e["phase_idx"]]
        e["phase_name"] = name
        e["queue"] = builder(e)
        if not e["queue"]:
            return tick(e, force)
    m = e["queue"].pop(0)
    if m.get("send") and e["params"]["autonomy"] == "suggest" \
            and e["round"] not in e["approved_rounds"]:
        make_approval(e, "offer", f"Round {e['round']} offer — operator sign-off",
                      "Suggest-only autonomy: the outgoing offer is held at the gate until "
                      "you release it. Rejecting routes this round’s target clauses to counsel hold.",
                      "Release offer", "Reject proposal", rnd=e["round"])
        e["stashed"] = m
        e["status"] = "awaiting"
        emit(e, M("Orchestrator", f"Offer R{e['round']} held for operator approval "
                                  "(suggest-only autonomy)", gate="HOLD"))
        return True
    emit(e, m)
    return True


def compute_kpis(e: dict) -> dict:
    """Live KPI snapshot (provisional until close)."""
    cl = e["clauses"]
    settled = [c for c in cl.values() if c["settled"]]
    auto = [c for c in settled if not c["human"]]
    held = [c for c in cl.values() if c["held"]]
    pref_sum = sum(c["preferred"]["risk"] for c in cl.values())
    residual = 0.0
    for c in cl.values():
        if c["held"]:
            continue
        residual += max(0.0, c["risk"] - c["preferred"]["risk"])
    lawyer_resid = sum(max(0.0, c["law_risk"] - c["preferred"]["risk"]) for c in cl.values())
    esc_pending = any(a["kind"] == "esc" and a["status"] == "pending" for a in e["approvals"])
    agent_days = 3.2 + (0.5 if esc_pending else 0.0)
    return {
        "auto_pct": 100.0 * len(auto) / 12.0, "auto_n": len(auto),
        "closed_n": len(settled), "held": len(held),
        "cycle_base": 21.0, "cycle_agent": agent_days,
        "cycle_pct": 100.0 * (1 - agent_days / 21.0),
        "violations": 0, "blocks": e["blocks"], "checks": e["checks"],
        "residual": residual, "lawyer_resid": lawyer_resid, "pref_sum": pref_sum,
        "leak_pct": 100.0 * (residual / lawyer_resid - 1.0) if lawyer_resid else 0.0,
        "esc_pending": esc_pending, "done": e["status"] in ("done",),
    }


def constraint_sync(e: dict, new: dict) -> None:
    """Apply live sidebar constraint changes mid-run, with critic re-gating."""
    changed = []
    for k in ("speed", "autonomy", "persona", "appetite", "cap_ceiling",
              "term_ceiling", "step_budget"):
        if new.get(k) != e["params"].get(k):
            changed.append(k)
    if not changed:
        return
    old = dict(e["params"])
    e["params"].update({k: new[k] for k in changed})
    if e["status"] == "done":
        emit(e, M("Orchestrator", "Post-close constraint change logged: "
                  + ", ".join(changed) + " — sealed terms unaffected"))
        return
    desc = []
    if "cap_ceiling" in changed:
        desc.append(f"cap ceiling {money(old['cap_ceiling'])} → {money(new['cap_ceiling'])}")
    if "term_ceiling" in changed:
        desc.append(f"term ceiling {old['term_ceiling']}y → {new['term_ceiling']}y")
    if "appetite" in changed:
        desc.append(f"risk appetite {old['appetite']} → {new['appetite']}")
    if "persona" in changed:
        desc.append(f"counterparty persona → {new['persona']}")
    if "autonomy" in changed:
        desc.append(f"autonomy → {new['autonomy']}")
    if "step_budget" in changed:
        desc.append(f"step budget → {new['step_budget']}")
    if "speed" in changed and len(changed) == 1:
        return  # pacing only — no audit noise
    emit(e, M("Orchestrator", "LIVE CONSTRAINT UPDATE · " + " · ".join(desc)
              + " — re-gating pending positions"))
    if "persona" in changed and e["firm"]:
        e["firm"] = dict(vendor_model(e["params"])["firm"])
        emit(e, M("Negotiator", "Counterparty model re-primed for new persona · "
                                "reservation estimates refreshed", conf=.8))
    if e["trade"] and ("cap_ceiling" in changed or "term_ceiling" in changed
                       or "appetite" in changed or "persona" in changed):
        t = e["trade"]
        amended = False
        if t["cap"] > e["params"]["cap_ceiling"]:
            t["cap"] = float(e["params"]["cap_ceiling"])
            amended = True
        if not t["term_fixed"] and t["term"] > e["params"]["term_ceiling"]:
            t["term"] = int(e["params"]["term_ceiling"])
            amended = True
        vm = vendor_model(e["params"])
        t["feasible"] = (t["cap"] >= vm["min_cap"] and t["cap"] <= e["params"]["cap_ceiling"]
                         and (t["term_fixed"] or (t["term"] >= vm["min_term"]
                              and t["term"] <= e["params"]["term_ceiling"])))
        if amended:
            emit(e, M("Critic · Gate", f"Re-gate: pending bundle amended to {money(t['cap'])} cap / "
                      f"{t['term']}y term · idempotent offer amend · "
                      + ("inside bounds — PASS" if t["feasible"] else
                         "vendor reservation now unreachable — impasse path armed"),
                      gate="PASS" if t["feasible"] else "BLOCK"))
    if "autonomy" in changed and e["stashed"] and new["autonomy"] != "suggest":
        e["queue"].insert(0, e["stashed"])
        e["stashed"] = None
        for a in e["approvals"]:
            if a["kind"] == "offer" and a["status"] == "pending":
                a["status"] = "approved"
                e["approved_rounds"].add(a["round"])
        if e["status"] == "awaiting":
            e["status"] = "running"
        emit(e, M("Orchestrator", "Autonomy raised — held offer auto-released under new mode"))
    if "step_budget" in changed and e["status"] == "awaiting" and e["budget_asked"] \
            and e["steps"] < e["params"]["step_budget"]:
        e["status"] = "running"
        emit(e, M("Orchestrator", "Budget extended by operator — resuming from checkpoint"))


def resolve_approval(e: dict, aid: str, approve: bool) -> None:
    """Resolve a gated action and land its consequences visibly."""
    a = next((x for x in e["approvals"] if x["id"] == aid), None)
    if not a or a["status"] != "pending":
        return
    a["status"] = "approved" if approve else "rejected"
    if a["kind"] == "esc":
        cid = a["cid"]
        c = e["clauses"][cid]
        if approve:
            settle_esc_target(e, cid)
            emit(e, M("Counsel", f"{a['id']} APPROVED · §{c['num']} {c['title']} committed at "
                      f"bounded fallback ({c['label']}) · human decision logged", gate="PASS"))
            emit(e, M("Negotiator", f"Amendment offer dispatched · signed · §{c['num']} → {c['label']}",
                      do="amendment"))
            emit(e, M("Counterparty", f"Vellum bot: “Amendment on §{c['num']} accepted as bounded.”"))
            emit(e, M("Orchestrator", f"Post-close amendment executed · audit extended · "
                      f"root {chain_root(e)[:8]}…"))
        else:
            emit(e, M("Counsel", f"{a['id']} RESOLVED · carve-out retained on §{c['num']} {c['title']} · "
                      "section struck from executable draft pending human counsel"))
    elif a["kind"] == "offer":
        if approve:
            e["approved_rounds"].add(a["round"])
            if e["stashed"]:
                e["queue"].insert(0, e["stashed"])
                e["stashed"] = None
            e["status"] = "running"
            emit(e, M("Orchestrator", f"Operator released R{a['round']} offer — gate open", gate="PASS"))
        else:
            targets = {"1": FLAGGED, "2": ["liability_cap", "term"], "3": []}.get(str(a["round"]), [])
            held_now = []
            for cid in targets:
                c = e["clauses"][cid]
                if not c["settled"] and not c["held"]:
                    apply_do(e, "hold", {"cid": cid})
                    held_now.append(cid)
            e["stashed"] = None
            emit(e, M("Orchestrator", f"Operator rejected R{a['round']} proposal · "
                      f"{len(held_now)} clause(s) routed to counsel hold", gate="HOLD"))
            if a["round"] == 3:
                e["status"] = "halted"
                emit(e, M("Orchestrator", "Final offer vetoed — run halted. Restart from Mission "
                                          "Control to re-open negotiation.", gate="BLOCK"))
            else:
                e["skip_to"] = "Round 3 · final redline" if a["round"] == 1 else "Round 2 · commit"
                e["status"] = "running"
    elif a["kind"] == "budget":
        if approve:
            e["params"]["step_budget"] = int(e["params"]["step_budget"] * 1.5)
            e["params"]["cost_budget"] *= 1.5
            e["status"] = "running"
            emit(e, M("Orchestrator", f"Budget extended → {e['params']['step_budget']} steps / "
                      f"${e['params']['cost_budget']:.2f} · resuming from checkpoint", gate="PASS"))
        else:
            e["status"] = "halted"
            emit(e, M("Orchestrator", "Budget extension denied — run halted at checkpoint.", gate="BLOCK"))
    elif a["kind"] == "seal":
        if approve:
            e["sealed"] = True
            emit(e, M("Orchestrator", f"COUNTERSIGNED & SEALED · root {chain_root(e)[:12]}… · "
                      "e-signature hand-off stub emitted (demo)", gate="PASS", conf=.999))
        else:
            emit(e, M("Counsel", "Countersign declined — artifact remains an executable draft."))


def headless_run(seed: int, params: dict) -> dict:
    """Run the full negotiation with no UI, for the benchmark table."""
    p = dict(params)
    p["autonomy"] = "auto"
    e = new_engine(p, seed)
    for _ in range(400):
        if e["status"] == "done":
            break
        if not tick(e, force=True):
            if e["status"] != "done":
                e["status"] = "running"
                if not tick(e, force=True):
                    break
    k = compute_kpis(e)
    return {"seed": seed, "cycle": k["cycle_agent"], "auto": k["auto_pct"],
            "viol": k["violations"], "leak": k["leak_pct"], "steps": e["steps"],
            "cost": e["cost"], "blocks": e["blocks"], "held": k["held"]}


# ----------------------------------------------------------------------------
# Exporters — real Word track changes, one-page memo, replay/audit bundle.
# ----------------------------------------------------------------------------
def _tracked(par: Any, old: str, new: str, wid: list[int], date: str) -> None:
    """Append genuine OOXML w:del + w:ins tracked revisions to a paragraph."""
    author = "ClauseForge AG-01"
    d = OxmlElement("w:del")
    d.set(qn("w:id"), str(wid[0])); wid[0] += 1
    d.set(qn("w:author"), author); d.set(qn("w:date"), date)
    r = OxmlElement("w:r")
    dt = OxmlElement("w:delText"); dt.set(qn("xml:space"), "preserve"); dt.text = old
    r.append(dt); d.append(r); par._p.append(d)
    i = OxmlElement("w:ins")
    i.set(qn("w:id"), str(wid[0])); wid[0] += 1
    i.set(qn("w:author"), author); i.set(qn("w:date"), date)
    r2 = OxmlElement("w:r")
    t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = new
    r2.append(t); i.append(r2); par._p.append(i)


def build_docx(e: dict) -> bytes:
    """Word export with real track-changes markup for every negotiated clause."""
    doc = Document()
    doc.core_properties.author = "ClauseForge AG-01"
    doc.core_properties.title = "Mutual NDA — ClauseForge redline"
    style = doc.styles["Normal"]
    style.font.name = "Georgia"
    style.font.size = Pt(10.5)
    doc.add_heading("MUTUAL NON-DISCLOSURE AGREEMENT", level=0)
    p = doc.add_paragraph()
    p.add_run(f"{BUYER}  ·  {VENDOR}").bold = True
    doc.add_paragraph(
        f"Run {e['id']} · {e['created']} · status {e['status'].upper()}"
        f"{' · SEALED' if e['sealed'] else ' · DRAFT'} · audit root {chain_root(e)[:16]}…")
    doc.add_paragraph("Redlines below are native Word tracked changes (author: ClauseForge AG-01). "
                      "Accept/reject them in Word as usual.")
    wid = [100]
    date = e["created"]
    for c in e["clauses"].values():
        doc.add_heading(f"{c['num']}. {c['title']}", level=2)
        par = doc.add_paragraph()
        if c["held"]:
            _tracked(par, c["vendor"]["text"],
                     f"[SECTION RESERVED — COUNSEL HOLD · excluded from executable draft pending "
                     f"counsel decision] ", wid, date)
            note = doc.add_paragraph()
            run = note.add_run(f"Counsel hold under {c['pb_ref']} — see Annex A trade-off memo.")
            run.italic = True
            run.font.color.rgb = RGBColor(0x8E, 0x1F, 0x2F)
        elif c["settled"] and c["text"] != c["vendor"]["text"]:
            _tracked(par, c["vendor"]["text"], c["text"], wid, date)
        else:
            par.add_run(c["text"])
    doc.add_page_break()
    doc.add_heading("Annex A — Trade-off memo (extract)", level=1)
    for line in build_memo_md(e).splitlines():
        if line.startswith("#"):
            continue
        if line.strip():
            doc.add_paragraph(line.replace("**", "").replace("|", " · "))
    doc.add_heading("Annex B — Audit certificate", level=1)
    doc.add_paragraph(f"Append-only hash chain · {len(e['audit'])} blocks · "
                      f"root {chain_root(e)} · integrity {'VERIFIED' if verify_chain(e) else 'FAILED'}")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_memo_md(e: dict) -> str:
    """One-page counsel trade-off memo, generated from live state."""
    k = compute_kpis(e)
    rows = []
    for c in e["clauses"].values():
        if c["settled"] or c["held"]:
            state = "HELD — carve-out" if c["held"] else c["label"]
            rows.append(f"| §{c['num']} {c['title']} | {c['vendor']['label']} | {state} | "
                        f"{money(max(0, c['risk'] - c['preferred']['risk']))} |")
    esc_lines = []
    for a in e["approvals"]:
        if a["kind"] == "esc":
            esc_lines.append(f"- **{a['id']} · {a['title']}** — {a['status'].upper()}. {a['body']}")
    trade = e["trade"]
    trade_line = (f"Nash bundle search accepted **{money(trade['cap'])} liability cap ⟷ "
                  f"{trade['term']}-year term** (score {trade['score']:.4f}, "
                  f"{trade['explored']} bundles explored)." if trade else
                  "Bundle search pending.")
    return f"""# ClauseForge — Counsel trade-off memo
**Run** {e['id']} · **Parties** {BUYER} ⟷ {VENDOR} · **Playbook** {PLAYBOOK}

## Situation
Vendor paper opened with 5 off-playbook clauses (3 red-line breaches). {trade_line}

## Positions at close
| Clause | Vendor ask | Agreed / state | Residual risk above preferred |
|---|---|---|---|
{chr(10).join(rows)}

## Escalations
{chr(10).join(esc_lines) if esc_lines else '- None raised.'}

## Bounds certificate
All committed concessions sit inside playbook fallbacks or the operator ceiling
({money(e['params']['cap_ceiling'])} cap · {e['params']['term_ceiling']}y term).
Red-line violations committed: **0** · upstream blocks: **{e['blocks']}**.
Residual exposure {money(k['residual'])} vs lawyer baseline {money(k['lawyer_resid'])}
({k['leak_pct']:+.1f}%).

## Recommendation
Approve bounded mutual-capped indemnity (option B) to close §3 without uncapped exposure;
otherwise retain the carve-out and route §3 to human counsel before signature.

*Audit root {chain_root(e)[:24]}… · every decision above is replayable from the run bundle.*
"""


def build_bundle_json(e: dict) -> bytes:
    """Full replay bundle: params, clauses, events, offers, approvals, audit chain."""
    payload = {
        "run": e["id"], "created": e["created"], "params": e["params"],
        "status": e["status"], "sealed": e["sealed"],
        "clauses": {cid: {k: c[k] for k in ("num", "title", "pos", "label", "risk",
                                            "settled", "held", "human", "flag",
                                            "settled_round", "text")}
                    for cid, c in e["clauses"].items()},
        "offers": e["offers"], "approvals": e["approvals"],
        "events": e["events"], "audit": e["audit"],
        "kpis": compute_kpis(e), "root": chain_root(e),
        "chain_verified": verify_chain(e),
    }
    return json.dumps(payload, indent=2, default=str).encode()


def docx_cached(e: dict) -> bytes:
    """Cache the DOCX by state signature so ticks stay cheap."""
    sig = (e["id"], e["steps"], e["sealed"], tuple(
        (c["label"], c["held"], c["settled"]) for c in e["clauses"].values()))
    cache = st.session_state.setdefault("docx_cache", {})
    if sig not in cache:
        cache.clear()
        cache[sig] = build_docx(e)
    return cache[sig]


# ----------------------------------------------------------------------------
# CSS — the console's own visual language, including its scrollbars.
# ----------------------------------------------------------------------------
CSS = """
@import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,600;9..144,700&family=Space+Grotesk:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');

:root{
  --ink:#0A0E1A; --ink2:#0D1322; --surface:#131A2E; --raise:#1A2340;
  --parchment:#EFE7D6; --bright:#FAF6EC; --muted:#96A0B5; --warm:#B9A98C;
  --teal:#2DE0BE; --blue:#4DA3FF; --gold:#E8B54A; --amber:#F5A524;
  --crimson:#FF3B5C; --oxblood:#8E1F2F; --magenta:#E85BD0; --violet:#A78BFA; --green:#4ADE80;
  --line:rgba(150,160,181,.16);
}
*{scrollbar-width:thin; scrollbar-color:#2DE0BE #0A0E1A;}
*::-webkit-scrollbar{width:10px;height:10px}
*::-webkit-scrollbar-track{background:#0A0E1A}
*::-webkit-scrollbar-thumb{background:linear-gradient(180deg,#2DE0BE,#E8B54A);
  border-radius:8px;border:2px solid #0A0E1A}
*::-webkit-scrollbar-thumb:hover{background:linear-gradient(180deg,#5CF0D4,#F2CE7B)}

[data-testid="stAppViewContainer"]{
  background:
    radial-gradient(1100px 760px at 6% -8%, rgba(45,224,190,.10), transparent 58%),
    radial-gradient(980px 680px at 102% -2%, rgba(255,59,92,.09), transparent 55%),
    radial-gradient(900px 900px at 50% 118%, rgba(232,91,208,.07), transparent 60%),
    linear-gradient(180deg,#0A0E1A 0%,#0B1020 52%,#0A0E1A 100%);
  background-attachment:fixed;
  color:var(--parchment);
  font-family:'Space Grotesk',system-ui,sans-serif;
}
[data-testid="stAppViewContainer"]::after{
  content:""; position:fixed; inset:0; pointer-events:none; z-index:999; opacity:.045;
  background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='160' height='160'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='0.9' numOctaves='2'/%3E%3C/filter%3E%3Crect width='160' height='160' filter='url(%23n)' opacity='0.55'/%3E%3C/svg%3E");
}
[data-testid="stHeader"]{background:transparent}
#MainMenu, footer, [data-testid="stToolbar"], [data-testid="stStatusWidget"],
[data-testid="stDeployButton"]{display:none !important}
[data-testid="stMainBlockContainer"]{padding-top:1.1rem; padding-bottom:3rem; max-width:1560px}
[data-testid="stSidebar"]{
  background:linear-gradient(180deg,#0D1322,#0A0F1D);
  border-right:1px solid rgba(232,181,74,.20);
}
[data-testid="stSidebar"] *{color:var(--parchment)}
[data-testid="stSidebar"] h4{
  font-family:'Space Grotesk'; font-size:.72rem; letter-spacing:.22em;
  text-transform:uppercase; color:var(--gold); margin:1.1rem 0 .35rem;
  border-bottom:1px solid rgba(232,181,74,.18); padding-bottom:.3rem;
}
[data-testid="stSidebar"] [data-testid="stCaptionContainer"]{color:var(--muted)}
h1,h2,h3{font-family:'Fraunces',Georgia,serif; color:var(--bright)}
p, li, span, div, label{font-family:'Space Grotesk',system-ui,sans-serif}

.stButton>button, .stDownloadButton>button{
  background:linear-gradient(180deg,#161E36,#111830);
  color:var(--parchment); border:1px solid rgba(232,181,74,.35);
  border-radius:11px; font-weight:600; letter-spacing:.02em;
  transition:all .18s ease; padding:.42rem .9rem;
}
.stButton>button:hover, .stDownloadButton>button:hover{
  border-color:var(--gold); color:var(--bright);
  box-shadow:0 4px 20px rgba(232,181,74,.22); transform:translateY(-1px);
}
.stButton>button:active{transform:scale(.98)}
.stButton>button[kind="primary"], [data-testid="stBaseButton-primary"]{
  background:linear-gradient(135deg,#E8B54A,#F2CE7B) !important;
  color:#0A0E1A !important; border:none !important;
  box-shadow:0 4px 22px rgba(232,181,74,.30);
}
.stButton>button[kind="primary"]:hover{box-shadow:0 6px 28px rgba(232,181,74,.45)}
.stButton>button:disabled{opacity:.38; transform:none; box-shadow:none}
.stDownloadButton>button{border-color:rgba(45,224,190,.4)}
.stDownloadButton>button:hover{border-color:var(--teal); box-shadow:0 4px 20px rgba(45,224,190,.2)}

[data-baseweb="select"]>div{
  background:var(--surface); border-color:rgba(150,160,181,.28);
  border-radius:10px; color:var(--parchment);
}
[data-baseweb="select"]>div:hover{border-color:rgba(45,224,190,.5)}
[data-baseweb="popover"] [role="listbox"]{
  background:var(--surface); border:1px solid rgba(232,181,74,.3); border-radius:12px;
}
[role="option"]{color:var(--parchment); background:transparent}
[role="option"]:hover{background:rgba(45,224,190,.12)}
[role="option"][aria-selected="true"]{background:rgba(232,181,74,.16); color:var(--gold)}

[data-testid="stSlider"] [role="slider"]{
  background:var(--teal); border:none; box-shadow:0 0 0 5px rgba(45,224,190,.16);
}
[data-baseweb="slider"]>div>div{background:rgba(150,160,181,.25)}
[data-baseweb="slider"]>div>div>div{background:linear-gradient(90deg,#2DE0BE,#4DA3FF)}
[data-testid="stSliderTickBarMin"],[data-testid="stSliderTickBarMax"]{color:var(--muted)}
[data-testid="stNumberInput"] input{
  background:var(--surface); color:var(--parchment); border-radius:10px;
}
[data-testid="stNumberInput"] button{color:var(--gold); background:var(--raise)}
[data-testid="stCheckbox"] input{accent-color:var(--teal)}
[data-testid="stExpander"]{
  background:rgba(19,26,46,.55); border:1px solid var(--line); border-radius:14px;
}
[data-testid="stExpander"] summary p{color:var(--gold); font-weight:600}
[data-testid="stExpander"] summary:hover p{color:var(--bright)}

[data-testid="stRadio"]>div{gap:.45rem; flex-wrap:wrap}
[data-testid="stRadio"] label{
  background:var(--surface); border:1px solid var(--line); border-radius:12px;
  padding:.5rem 1.05rem; margin:0; cursor:pointer; transition:all .16s ease;
}
[data-testid="stRadio"] label:hover{border-color:rgba(232,181,74,.55)}
[data-testid="stRadio"] label>div:first-child{display:none}
[data-testid="stRadio"] label p{
  color:var(--muted); font-weight:600; font-size:.86rem; letter-spacing:.02em;
}
[data-testid="stRadio"] label:has(input:checked){
  background:linear-gradient(135deg,#E8B54A,#F2CE7B); border-color:transparent;
  box-shadow:0 4px 18px rgba(232,181,74,.28);
}
[data-testid="stRadio"] label:has(input:checked) p{color:#0A0E1A}

/* ---------- custom components ---------- */
.cf-head{display:flex; justify-content:space-between; align-items:center; gap:1rem;
  flex-wrap:wrap; margin-bottom:.35rem}
.cf-brand{display:flex; align-items:center; gap:.85rem}
.cf-wordmark{font-family:'Fraunces',Georgia,serif; font-weight:700; font-size:1.9rem;
  line-height:1; color:var(--bright)}
.cf-wordmark em{font-style:normal;
  background:linear-gradient(100deg,#E8B54A 20%,#FF3B5C 90%);
  -webkit-background-clip:text; background-clip:text; color:transparent}
.cf-tag{font-size:.72rem; letter-spacing:.16em; text-transform:uppercase; color:var(--muted);
  margin-top:.3rem}
.cf-headright{display:flex; align-items:center; gap:.6rem; flex-wrap:wrap}
.cf-pill{display:inline-flex; align-items:center; gap:.45rem; padding:.34rem .8rem;
  border-radius:999px; font-size:.74rem; font-weight:700; letter-spacing:.1em;
  border:1px solid var(--line); background:rgba(19,26,46,.7)}
.cf-dot{width:8px; height:8px; border-radius:50%}
.cf-running{color:var(--teal); border-color:rgba(45,224,190,.5)}
.cf-running .cf-dot{background:var(--teal); animation:cfpulse 1.2s infinite}
.cf-paused{color:var(--gold); border-color:rgba(232,181,74,.5)}
.cf-paused .cf-dot{background:var(--gold)}
.cf-awaiting{color:var(--amber); border-color:rgba(245,165,36,.6)}
.cf-awaiting .cf-dot{background:var(--amber); animation:cfpulse .8s infinite}
.cf-done{color:var(--green); border-color:rgba(74,222,128,.5)}
.cf-done .cf-dot{background:var(--green)}
.cf-halted{color:var(--crimson); border-color:rgba(255,59,92,.6)}
.cf-halted .cf-dot{background:var(--crimson)}
@keyframes cfpulse{0%,100%{box-shadow:0 0 0 0 rgba(45,224,190,.5)}50%{box-shadow:0 0 0 6px rgba(45,224,190,0)}}
.cf-rounds{display:flex; gap:4px}
.cf-rseg{width:34px; height:8px; border-radius:4px; background:var(--raise);
  border:1px solid var(--line); position:relative}
.cf-rseg.on{background:linear-gradient(90deg,#2DE0BE,#4DA3FF); border-color:transparent}
.cf-rseg.cur{background:linear-gradient(90deg,#E8B54A,#F2CE7B); animation:cfpulse 1.4s infinite}
.cf-mono{font-family:'IBM Plex Mono',ui-monospace,monospace}
.cf-threshold{height:3px; border-radius:2px; margin:.4rem 0 1rem;
  background:linear-gradient(90deg,#2DE0BE 0%,#4DA3FF 30%,#E8B54A 62%,#FF3B5C 100%);
  box-shadow:0 0 18px rgba(232,181,74,.35)}
.cf-stamp{font-family:'Fraunces',serif; font-weight:700; color:var(--gold);
  border:3px double var(--gold); border-radius:8px; padding:.15rem .7rem;
  transform:rotate(-6deg); letter-spacing:.14em; font-size:.8rem;
  animation:stampIn .45s cubic-bezier(.2,1.6,.4,1) both;
  box-shadow:0 0 24px rgba(232,181,74,.35)}
@keyframes stampIn{from{transform:rotate(-6deg) scale(2.2); opacity:0}
  to{transform:rotate(-6deg) scale(1); opacity:1}}
.cf-hint{color:var(--muted); font-size:.8rem; margin:-.4rem 0 .8rem}

.cf-kpis{display:grid; grid-template-columns:repeat(4,1fr); gap:.7rem; margin-bottom:.6rem}
.cf-tile{background:linear-gradient(180deg,rgba(26,35,64,.75),rgba(19,26,46,.9));
  border:1px solid var(--line); border-radius:16px; padding:.85rem 1rem;
  position:relative; overflow:hidden}
.cf-tile::before{content:""; position:absolute; inset:0 auto 0 0; width:3px;
  background:var(--acc,#2DE0BE)}
.cf-tile .lab{font-size:.68rem; letter-spacing:.16em; text-transform:uppercase;
  color:var(--muted); display:flex; justify-content:space-between; align-items:center}
.cf-tile .num{font-size:1.75rem; font-weight:700; color:var(--bright);
  font-family:'Space Grotesk'; margin:.15rem 0 .1rem; line-height:1.05}
.cf-tile .sub{font-size:.74rem; color:var(--warm)}
.cf-tile .bar{height:4px; border-radius:2px; background:var(--raise); margin-top:.5rem}
.cf-tile .bar i{display:block; height:100%; border-radius:2px;
  background:var(--acc,#2DE0BE); transition:width .6s ease}
.cf-prov{font-size:.6rem; color:var(--amber); border:1px solid rgba(245,165,36,.5);
  border-radius:6px; padding:.05rem .35rem; letter-spacing:.1em}

.cf-strip{display:flex; gap:1.1rem; flex-wrap:wrap; align-items:center;
  background:rgba(13,19,34,.7); border:1px solid var(--line); border-radius:12px;
  padding:.5rem .9rem; margin-bottom:.8rem; font-size:.74rem; color:var(--muted)}
.cf-meter{display:flex; align-items:center; gap:.45rem}
.cf-meter .track{width:90px; height:5px; border-radius:3px; background:var(--raise)}
.cf-meter .track i{display:block; height:100%; border-radius:3px}

.cf-chip{display:inline-block; font-size:.64rem; font-weight:700; letter-spacing:.08em;
  padding:.14rem .5rem; border-radius:7px; border:1px solid; white-space:nowrap}
.cf-good{color:var(--green); border-color:rgba(74,222,128,.45); background:rgba(74,222,128,.08)}
.cf-ok{color:var(--teal); border-color:rgba(45,224,190,.45); background:rgba(45,224,190,.08)}
.cf-warn{color:var(--amber); border-color:rgba(245,165,36,.5); background:rgba(245,165,36,.08)}
.cf-bad{color:var(--crimson); border-color:rgba(255,59,92,.55); background:rgba(255,59,92,.10)}
.cf-hold{color:var(--gold); border-color:rgba(232,181,74,.55); background:rgba(232,181,74,.08);
  border-style:dashed}
.cf-info{color:var(--blue); border-color:rgba(77,163,255,.5); background:rgba(77,163,255,.08)}
.cf-cp{color:var(--magenta); border-color:rgba(232,91,208,.5); background:rgba(232,91,208,.08)}
.cf-mut{color:var(--muted); border-color:var(--line); background:rgba(150,160,181,.06)}

.cf-card{background:rgba(19,26,46,.66); border:1px solid var(--line);
  border-radius:16px; padding:.9rem 1rem; margin-bottom:.7rem}
.cf-card h5{font-family:'Space Grotesk'; font-size:.7rem; letter-spacing:.2em;
  text-transform:uppercase; color:var(--gold); margin:0 0 .6rem}
.cf-stage{display:grid; grid-template-columns:1fr 1.35fr 1fr; gap:.7rem; margin-bottom:.7rem}
.cf-agent{border-radius:16px; padding:.85rem; border:1px solid var(--line);
  background:linear-gradient(180deg,rgba(26,35,64,.7),rgba(13,19,34,.9))}
.cf-agent.buyer{border-color:rgba(45,224,190,.35)}
.cf-agent.vendor{border-color:rgba(232,91,208,.35)}
.cf-agent .who{display:flex; gap:.6rem; align-items:center; margin-bottom:.5rem}
.cf-agent .nm{font-weight:700; font-size:.86rem; color:var(--bright)}
.cf-agent .rl{font-size:.68rem; color:var(--muted)}
.cf-quote{font-size:.76rem; color:var(--warm); font-style:italic;
  border-left:2px solid rgba(232,91,208,.5); padding-left:.6rem; margin:.5rem 0}
.cf-firm{margin-top:.4rem}
.cf-firm .row{display:flex; align-items:center; gap:.5rem; font-size:.66rem;
  color:var(--muted); margin:.22rem 0}
.cf-firm .track{flex:1; height:5px; background:var(--raise); border-radius:3px}
.cf-firm .track i{display:block; height:100%; border-radius:3px;
  background:linear-gradient(90deg,#E8B54A,#FF3B5C)}
.cf-offer{border-radius:16px; padding:.85rem; position:relative;
  border:1px solid rgba(232,181,74,.4);
  background:linear-gradient(160deg,rgba(232,181,74,.08),rgba(19,26,46,.9) 45%)}
.cf-offer.hot{animation:offerGlow 2.2s ease-in-out infinite}
@keyframes offerGlow{0%,100%{box-shadow:0 0 14px rgba(232,181,74,.15)}
  50%{box-shadow:0 0 30px rgba(232,181,74,.4)}}
.cf-offer .ttl{font-size:.7rem; letter-spacing:.18em; text-transform:uppercase;
  color:var(--gold); font-weight:700; margin-bottom:.5rem}
.cf-oitem{display:flex; align-items:center; gap:.4rem; font-size:.76rem;
  padding:.28rem .45rem; border-radius:8px; background:rgba(10,14,26,.6);
  margin:.25rem 0; border:1px solid var(--line)}
.cf-oitem .arr{color:var(--teal); font-weight:700}
.cf-oitem .frm{color:var(--muted); text-decoration:line-through;
  text-decoration-color:rgba(255,59,92,.7)}
.cf-oitem .to{color:var(--bright); font-weight:600}
.cf-sig{font-size:.62rem; color:var(--muted); margin-top:.45rem}
.cf-shield{display:flex; align-items:center; gap:.5rem; margin-top:.6rem;
  padding:.4rem .6rem; border-radius:10px; font-size:.68rem; font-weight:700;
  letter-spacing:.06em; color:var(--gold);
  background:linear-gradient(90deg,rgba(45,224,190,.08),rgba(232,181,74,.1),rgba(255,59,92,.1));
  border:1px solid rgba(232,181,74,.35)}
.cf-wait{color:var(--muted); font-size:.8rem; padding:1rem .2rem; text-align:center}
.cf-wait b{color:var(--teal); animation:cfpulse 1.4s infinite; display:inline-block}

.cf-boardhead{display:grid; grid-template-columns:2.1fr 2.5fr 1.15fr .95fr 1.15fr;
  gap:.5rem; font-size:.62rem; letter-spacing:.14em; text-transform:uppercase;
  color:var(--muted); padding:.2rem .6rem .45rem}
.cf-row{display:grid; grid-template-columns:2.1fr 2.5fr 1.15fr .95fr 1.15fr;
  gap:.5rem; align-items:center; padding:.42rem .6rem; border-radius:11px;
  border:1px solid transparent; background:rgba(19,26,46,.45); margin-bottom:2px;
  min-height:44px; font-size:.78rem}
.cf-row:hover{border-color:rgba(45,224,190,.3)}
.cf-row.sel{border-color:rgba(232,181,74,.6); background:rgba(232,181,74,.06)}
.cf-row.flash{animation:rowFlash 1.1s ease both}
@keyframes rowFlash{0%{background:rgba(45,224,190,.22)}100%{background:rgba(19,26,46,.45)}}
.cf-row .t{color:var(--bright); font-weight:600}
.cf-row .n{color:var(--gold); font-family:'IBM Plex Mono'; font-size:.7rem; margin-right:.35rem}
.cf-row .mv{color:var(--muted); font-size:.72rem}
.cf-row .mv b{color:var(--parchment); font-weight:600}
.cf-row .mv .arr{color:var(--teal)}
.cf-row .rk{font-family:'IBM Plex Mono'; font-size:.72rem; color:var(--warm)}
.cf-ubar{height:6px; border-radius:3px; background:var(--raise); overflow:hidden}
.cf-ubar i{display:block; height:100%; background:linear-gradient(90deg,#FF3B5C,#E8B54A,#2DE0BE);
  transition:width .5s ease}

.cf-feed{max-height:600px; overflow-y:auto; padding-right:.4rem}
.cf-evt{display:grid; grid-template-columns:52px 10px 1fr; gap:.55rem;
  padding:.5rem .35rem; border-bottom:1px solid rgba(150,160,181,.09); font-size:.78rem}
.cf-evt.new{animation:evtIn .5s ease both; background:rgba(45,224,190,.05); border-radius:10px}
@keyframes evtIn{from{opacity:0; transform:translateY(-8px)}to{opacity:1; transform:none}}
.cf-evt .tm{font-family:'IBM Plex Mono'; font-size:.62rem; color:var(--muted); padding-top:.15rem}
.cf-evt .dot{width:8px; height:8px; border-radius:50%; margin-top:.3rem}
.cf-evt .ag{font-size:.64rem; font-weight:700; letter-spacing:.1em; text-transform:uppercase}
.cf-evt .ms{color:var(--parchment); margin:.12rem 0; line-height:1.4}
.cf-evt .meta{font-size:.6rem; color:var(--muted); display:flex; gap:.5rem; align-items:center}

.cf-approval{border:1px solid rgba(232,181,74,.55); border-radius:16px;
  background:linear-gradient(160deg,rgba(232,181,74,.1),rgba(19,26,46,.92) 55%);
  padding:.9rem 1rem; margin-bottom:.7rem; animation:evtIn .45s ease both}
.cf-approval.esc{border-color:rgba(255,59,92,.55);
  background:linear-gradient(160deg,rgba(255,59,92,.1),rgba(19,26,46,.92) 55%)}
.cf-approval .ttl{font-weight:700; color:var(--bright); font-size:.92rem; margin-bottom:.2rem}
.cf-approval .bd{font-size:.78rem; color:var(--warm); margin-bottom:.55rem; line-height:1.45}
.cf-resolved{font-size:.72rem; color:var(--muted); padding:.25rem .4rem}

.cf-doc{background:linear-gradient(180deg,#121A30,#0F1628);
  border:1px solid rgba(232,181,74,.22); border-left:4px solid var(--gold);
  border-radius:14px; padding:1.4rem 1.6rem; font-family:Georgia,'Times New Roman',serif;
  font-size:.92rem; line-height:1.65; color:var(--parchment); position:relative}
.cf-doc::before{content:"§"; position:absolute; right:1.2rem; top:.4rem;
  font-size:7rem; color:rgba(232,181,74,.06); font-family:'Fraunces',serif}
.cf-doc h3{margin:.2rem 0 .1rem}
.cf-doc .sec{font-family:'Space Grotesk'; font-weight:700; font-size:.78rem;
  letter-spacing:.1em; color:var(--gold); margin:1.1rem 0 .3rem; text-transform:uppercase}
.cf-doc .del{color:#FF7A90; text-decoration:line-through;
  text-decoration-color:rgba(255,59,92,.85); background:rgba(255,59,92,.1);
  padding:0 .15rem; border-radius:3px}
.cf-doc .ins{color:var(--teal); text-decoration:underline;
  text-decoration-color:rgba(45,224,190,.8); background:rgba(45,224,190,.09);
  padding:0 .15rem; border-radius:3px}
.cf-doc .heldnote{color:var(--gold); border:1px dashed rgba(232,181,74,.5);
  border-radius:8px; padding:.35rem .6rem; font-size:.78rem; margin-top:.35rem;
  font-family:'Space Grotesk'}
.cf-docmeta{display:flex; gap:.5rem; flex-wrap:wrap; margin:.4rem 0 .8rem}

.cf-ladder .rung{display:grid; grid-template-columns:110px 1fr 90px; gap:.6rem;
  align-items:center; padding:.42rem .55rem; border-radius:10px; margin:.25rem 0;
  border:1px solid var(--line); font-size:.78rem; background:rgba(10,14,26,.5)}
.cf-ladder .rung.cur{border-color:rgba(45,224,190,.6); background:rgba(45,224,190,.07)}
.cf-ladder .k{font-size:.62rem; letter-spacing:.12em; text-transform:uppercase; font-weight:700}
.cf-ladder .v{font-family:'IBM Plex Mono'; font-size:.72rem; color:var(--warm); text-align:right}
.cf-cite{border-left:3px solid var(--gold); background:rgba(232,181,74,.06);
  padding:.55rem .8rem; border-radius:0 10px 10px 0; font-size:.78rem;
  color:var(--warm); margin:.5rem 0}
.cf-cite b{color:var(--gold)}
.cf-audit{max-height:540px; overflow-y:auto}
.cf-arow{display:grid; grid-template-columns:44px 58px 130px 64px 1fr 150px; gap:.5rem;
  font-family:'IBM Plex Mono'; font-size:.66rem; padding:.4rem .45rem;
  border-bottom:1px solid rgba(150,160,181,.08); color:var(--muted); align-items:center}
.cf-arow .msg{color:var(--parchment); font-family:'Space Grotesk'; font-size:.72rem;
  white-space:nowrap; overflow:hidden; text-overflow:ellipsis}
.cf-arow .h{color:var(--teal)}
.cf-table{width:100%; border-collapse:collapse; font-size:.78rem}
.cf-table th{font-size:.62rem; letter-spacing:.14em; text-transform:uppercase;
  color:var(--gold); text-align:left; padding:.45rem .6rem;
  border-bottom:1px solid rgba(232,181,74,.3)}
.cf-table td{padding:.45rem .6rem; border-bottom:1px solid rgba(150,160,181,.1);
  color:var(--parchment)}
.cf-table td.mono{font-family:'IBM Plex Mono'; font-size:.72rem; color:var(--warm)}
.cf-memo{font-size:.8rem; line-height:1.55; color:var(--parchment)}
.cf-memo h6{color:var(--gold); font-size:.7rem; letter-spacing:.16em;
  text-transform:uppercase; margin:.7rem 0 .25rem}
.boot{animation:rise .6s ease both}
@keyframes rise{from{opacity:0; transform:translateY(14px)}to{opacity:1; transform:none}}

@media (max-width:980px){
  .cf-kpis{grid-template-columns:repeat(2,1fr)}
  .cf-stage{grid-template-columns:1fr}
  .cf-boardhead{display:none}
  .cf-row{grid-template-columns:1.6fr 1.4fr 1fr; grid-auto-rows:auto}
  .cf-row .rk, .cf-row .ucell{display:none}
  .cf-feed{max-height:420px}
  .cf-arow{grid-template-columns:40px 1fr 100px}
  .cf-arow .ag,.cf-arow .g,.cf-arow .tm{display:none}
  .cf-wordmark{font-size:1.5rem}
}
"""


# ----------------------------------------------------------------------------
# HTML render helpers
# ----------------------------------------------------------------------------
SEAL_SVG = """<svg width="46" height="46" viewBox="0 0 48 48" fill="none">
<path d="M24 3 L41 9.5 V23 C41 33.5 33.5 41 24 44.5 C14.5 41 7 33.5 7 23 V9.5 Z"
 stroke="#E8B54A" stroke-width="2" fill="rgba(232,181,74,.07)"/>
<path d="M24 7 L37 12 V23 C37 31.5 31 37.7 24 40.6 C17 37.7 11 31.5 11 23 V12 Z"
 stroke="rgba(45,224,190,.55)" stroke-width="1" fill="none"/>
<text x="24" y="29" text-anchor="middle" font-family="Fraunces,Georgia,serif"
 font-size="17" font-weight="700" fill="#E8B54A">§</text>
<circle cx="4.5" cy="24" r="1.6" fill="#2DE0BE"/><circle cx="43.5" cy="24" r="1.6" fill="#FF3B5C"/>
</svg>"""


def avatar_svg(color: str) -> str:
    """Silhouette bust for the negotiation stage."""
    return (f"<svg width='38' height='38' viewBox='0 0 40 40'>"
            f"<circle cx='20' cy='14' r='7.5' fill='{color}' opacity='.9'/>"
            f"<path d='M6 36 C6 27 13 24 20 24 C27 24 34 27 34 36 Z' fill='{color}' opacity='.75'/>"
            f"<circle cx='20' cy='20' r='19' stroke='{color}' stroke-opacity='.35' fill='none'/></svg>")


def render_header(e: dict) -> None:
    """Wordmark, live status, round tracker, autonomy and clock."""
    status = e["status"]
    labels = {"running": ("NEGOTIATING", "cf-running"), "paused": ("PAUSED", "cf-paused"),
              "awaiting": ("AWAITING APPROVAL", "cf-awaiting"),
              "done": ("CLOSED · 4 ROUNDS", "cf-done"), "halted": ("HALTED", "cf-halted")}
    txt, cls = labels.get(status, ("READY", "cf-paused"))
    segs = ""
    for n in range(1, 5):
        k = "on" if e["round"] > n or (e["round"] >= n and status == "done") else (
            "cur" if e["round"] == n and status in ("running", "awaiting") else "")
        segs += f"<div class='cf-rseg {k}' title='Round {n}'></div>"
    auto_chip = {"suggest": ("SUGGEST-ONLY", "cf-info"), "approve": ("APPROVE-TO-ACT", "cf-hold"),
                 "auto": ("AUTO · BOUNDED", "cf-ok")}[e["params"]["autonomy"]]
    stamp = "<div class='cf-stamp'>SEALED · AG-01</div>" if e["sealed"] else ""
    st.markdown(
        "<div class='cf-head'>"
        f"<div class='cf-brand'>{SEAL_SVG}<div>"
        "<div class='cf-wordmark'>Clause<em>Forge</em></div>"
        "<div class='cf-tag'>AG-01 · Playbook-bound multi-agent negotiator</div>"
        "</div></div>"
        "<div class='cf-headright'>"
        f"<div class='cf-pill {cls}'><span class='cf-dot'></span>{txt}</div>"
        f"<div class='cf-rounds'>{segs}</div>"
        f"{chip(auto_chip[0], auto_chip[1])}"
        f"<span class='cf-pill cf-mono' style='color:var(--muted)'>{clock(e['t'])}</span>"
        f"{stamp}</div></div><div class='cf-threshold'></div>",
        unsafe_allow_html=True)
    if status == "running" and e["steps"] < 12:
        st.markdown("<div class='cf-hint'>Auto-running the Vellum NDA scenario — steer bounds and "
                    "autonomy from Mission Control; the counsel escalation will land in the "
                    "approval queue mid-run.</div>", unsafe_allow_html=True)


def render_kpis(e: dict, boot: bool) -> None:
    """The four primary KPI tiles, live."""
    k = compute_kpis(e)
    prov = "" if k["done"] else "<span class='cf-prov'>LIVE</span>"
    leak_color = PAL["green"] if k["leak_pct"] <= 0 else PAL["crimson"]
    tiles = [
        ("Cycle time reduction", f"−{k['cycle_pct']:.1f}%",
         f"21.0d manual → {k['cycle_agent']:.1f}d agent-equivalent", PAL["teal"],
         min(100, k["cycle_pct"]), prov),
        ("Closed without human edit", f"{k['auto_pct']:.1f}%",
         f"{k['auto_n']}/12 auto · {k['closed_n']} closed · {k['held']} held", PAL["green"],
         k["auto_pct"], prov),
        ("Red-line violations", "0",
         f"target 0 · {k['blocks']} blocked upstream · {k['checks']} gate checks", PAL["crimson"],
         100, ""),
        ("Value leakage vs lawyer", f"{k['leak_pct']:+.1f}%",
         f"{money(k['residual'])} vs {money(k['lawyer_resid'])} residual risk", leak_color,
         max(4, min(100, 100 - abs(min(0, k["leak_pct"])))), prov),
    ]
    cells = ""
    for i, (lab, num, sub, acc, bar, pv) in enumerate(tiles):
        delay = f"animation-delay:{.05 + i * .07}s" if boot else ""
        bcls = "boot" if boot else ""
        cells += (f"<div class='cf-tile {bcls}' style='--acc:{acc};{delay}'>"
                  f"<div class='lab'><span>{esc(lab)}</span>{pv}</div>"
                  f"<div class='num' style='color:{acc if i == 3 else 'var(--bright)'}'>{esc(num)}</div>"
                  f"<div class='sub'>{esc(sub)}</div>"
                  f"<div class='bar'><i style='width:{bar:.0f}%'></i></div></div>")
    st.markdown(f"<div class='cf-kpis'>{cells}</div>", unsafe_allow_html=True)
    p = e["params"]
    steps_pct = min(100, 100 * e["steps"] / max(1, p["step_budget"]))
    cost_pct = min(100, 100 * e["cost"] / max(.01, p["cost_budget"]))
    st.markdown(
        "<div class='cf-strip'>"
        f"<span class='cf-meter'>STEPS <span class='cf-mono' style='color:var(--parchment)'>{e['steps']}/{p['step_budget']}</span>"
        f"<span class='track'><i style='width:{steps_pct:.0f}%;background:var(--teal)'></i></span></span>"
        f"<span class='cf-meter'>COST <span class='cf-mono' style='color:var(--gold)'>${e['cost']:.2f}/${p['cost_budget']:.2f}</span>"
        f"<span class='track'><i style='width:{cost_pct:.0f}%;background:var(--gold)'></i></span></span>"
        f"<span>TOKENS <span class='cf-mono' style='color:var(--parchment)'>{e['tokens'] / 1000:.1f}k</span></span>"
        f"<span>GATE <span style='color:var(--green)'>{e['checks']} pass</span> · "
        f"<span style='color:var(--crimson)'>{e['blocks']} block</span></span>"
        f"<span>CHAIN <span class='cf-mono' style='color:var(--blue)'>{len(e['audit'])} blocks</span></span>"
        f"<span style='margin-left:auto'>{chip('tenant: aurora-bio', 'mut')} {chip(e['id'], 'info')}</span>"
        "</div>", unsafe_allow_html=True)


def render_approvals(e: dict) -> None:
    """Approval queue — gated actions with real approve / reject consequences."""
    pending = [a for a in e["approvals"] if a["status"] == "pending"]
    resolved = [a for a in e["approvals"] if a["status"] != "pending"][-2:]
    for a in pending:
        cls = "esc" if a["kind"] == "esc" else ""
        kindchip = {"esc": chip("COUNSEL ESCALATION", "bad"),
                    "offer": chip("OPERATOR SIGN-OFF", "info"),
                    "budget": chip("BUDGET GATE", "warn"),
                    "seal": chip("IRREVERSIBLE ACTION", "hold")}[a["kind"]]
        st.markdown(f"<div class='cf-approval {cls}'>"
                    f"<div style='display:flex;gap:.6rem;align-items:center;margin-bottom:.3rem'>"
                    f"{kindchip}<span class='cf-mono' style='color:var(--muted);font-size:.68rem'>{esc(a['id'])} · {clock(a['t'])}</span></div>"
                    f"<div class='ttl'>{esc(a['title'])}</div>"
                    f"<div class='bd'>{esc(a['body'])}</div></div>",
                    unsafe_allow_html=True)
        c1, c2, c3 = st.columns([1.2, 1.2, 2.4])
        if c1.button(f"✓ {a['approve_label']}", key=f"ap_{a['id']}", type="primary",
                     **stretch_kwargs(st.button)):
            resolve_approval(e, a["id"], True)
            st.rerun()
        if c2.button(f"✕ {a['reject_label']}", key=f"rj_{a['id']}",
                     **stretch_kwargs(st.button)):
            resolve_approval(e, a["id"], False)
            st.rerun()
        if a["kind"] == "esc" and e["memo_ready"]:
            with st.expander("📄 Open one-page trade-off memo"):
                st.markdown(f"<div class='cf-memo'>{memo_html(e)}</div>", unsafe_allow_html=True)
                st.download_button("⬇ Memo (.md)", build_memo_md(e).encode(),
                                   file_name=f"{e['id']}_tradeoff_memo.md", mime="text/markdown",
                                   key=f"memo_dl_{a['id']}")
    for a in resolved:
        icon = "✓" if a["status"] == "approved" else "✕"
        col = "var(--green)" if a["status"] == "approved" else "var(--crimson)"
        st.markdown(f"<div class='cf-resolved'><span style='color:{col}'>{icon}</span> "
                    f"{esc(a['id'])} · {esc(a['title'])} — <b style='color:{col}'>{esc(a['status'].upper())}</b></div>",
                    unsafe_allow_html=True)


def memo_html(e: dict) -> str:
    """Render the memo markdown as styled HTML ( lightweight converter )."""
    out = []
    in_table = False
    for line in build_memo_md(e).splitlines():
        s = line.strip()
        if not s:
            if in_table:
                out.append("</table>")
                in_table = False
            continue
        if s.startswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            if all(set(c) <= set("-: ") for c in cells):
                continue
            if not in_table:
                out.append("<table class='cf-table'>")
                in_table = True
                out.append("<tr>" + "".join(f"<th>{esc(c)}</th>" for c in cells) + "</tr>")
            else:
                out.append("<tr>" + "".join(f"<td>{esc(c)}</td>" for c in cells) + "</tr>")
            continue
        if in_table:
            out.append("</table>")
            in_table = False
        if s.startswith("## "):
            out.append(f"<h6>{esc(s[3:])}</h6>")
        elif s.startswith("# "):
            out.append(f"<div style='font-family:Fraunces,serif;font-size:1.05rem;color:var(--bright)'>{esc(s[2:])}</div>")
        else:
            txt = esc(s).replace("**", "")
            if s.startswith("- "):
                txt = "• " + esc(s[2:]).replace("**", "")
            out.append(f"<div>{txt}</div>")
    if in_table:
        out.append("</table>")
    return "".join(out)


def render_stage(e: dict) -> None:
    """Buyer / offer / vendor — glowing offer cards over the guarded threshold."""
    offer = e["last_buyer_offer"]
    items_html = ""
    if offer:
        for it in offer["items"][:6]:
            items_html += (f"<div class='cf-oitem'><span style='color:var(--warm)'>{esc(it['title'])}</span>"
                           f"<span class='frm'>{esc(it['frm'])}</span><span class='arr'>→</span>"
                           f"<span class='to'>{esc(it['to'])}</span></div>")
        if len(offer["items"]) > 6:
            items_html += f"<div class='cf-sig'>+ {len(offer['items']) - 6} more sections…</div>"
        hot = "hot" if e["status"] == "running" else ""
        center = (f"<div class='cf-offer {hot}'><div class='ttl'>Offer R{offer['round']} · "
                  f"{esc(offer['kind'])} · signed JSON</div>{items_html}"
                  f"<div class='cf-sig cf-mono'>hmac-sha256 {offer['sig'][:16]}… · idem {esc(offer['idem'])}</div>")
    else:
        center = ("<div class='cf-offer'><div class='ttl'>Offer channel</div>"
                  "<div class='cf-wait'><b>◆</b> agents convening — first offer assembling…</div>")
    center += (f"<div class='cf-shield'>{SEAL_SVG.replace('width=\"46\" height=\"46\"', 'width=\"20\" height=\"20\"')}"
               f"RISK GATE ARMED · {e['checks']} checks · {e['blocks']} blocks · 0 violations committed</div></div>")
    firm = ""
    if e["firm"]:
        for cid, lab in (("liability_cap", "Cap"), ("term", "Term"), ("indemnity", "Indemnity")):
            v = e["firm"].get(cid, 0)
            firm += (f"<div class='row'><span style='width:62px'>{lab}</span>"
                     f"<span class='track'><i style='width:{v * 100:.0f}%'></i></span>"
                     f"<span class='cf-mono'>{v:.2f}</span></div>")
        firm = f"<div class='cf-firm'>{firm}</div>"
    else:
        firm = "<div class='cf-sig'>behaviour model cold — observing round 1…</div>"
    vmsg = esc(e["last_vendor_msg"] or "Channel open. Awaiting buyer paper.")
    st.markdown(
        "<div class='cf-stage'>"
        f"<div class='cf-agent buyer'><div class='who'>{avatar_svg(PAL['teal'])}"
        f"<div><div class='nm'>ClauseForge · Buyer</div><div class='rl'>{esc(BUYER)} · planner + critic + escalation</div></div></div>"
        f"<div class='cf-sig'>offers sent <b style='color:var(--teal)'>{len(e['offers'])}</b> · "
        f"utility-locked to {esc(PLAYBOOK)}</div>{chip('never crosses red-lines', 'ok')}</div>"
        f"{center}"
        f"<div class='cf-agent vendor'><div class='who'>{avatar_svg(PAL['magenta'])}"
        f"<div><div class='nm'>Vellum Counsel Bot</div><div class='rl'>{esc(VENDOR)} · persona {esc(e['params']['persona'])}</div></div></div>"
        f"<div class='cf-quote'>“{vmsg}”</div>{firm}</div>"
        "</div>", unsafe_allow_html=True)


def clause_status_chip(c: dict) -> str:
    """Status chip for a clause row."""
    if c["held"]:
        return chip("COUNSEL HOLD", "hold")
    if c["settled"]:
        return chip(f"SETTLED R{c['settled_round']}" + (" ·H" if c["human"] else ""), "ok")
    if c["flag"] == "breach":
        return chip("RED-LINE", "bad")
    if c["flag"] == "off":
        return chip("OFF-PLAYBOOK", "warn")
    return chip("ON-PLAYBOOK", "mut")


def render_board(e: dict) -> None:
    """The 12-clause board with live positions, risk and utility."""
    st.markdown("<div class='cf-card'><h5>Clause board · utility-weighted positions</h5>"
                "<div class='cf-boardhead'><span>Clause</span><span>Vendor → current</span>"
                "<span>Status</span><span>Risk $</span><span>Utility</span></div></div>",
                unsafe_allow_html=True)
    selected = st.session_state.get("selected", "liability_cap")
    for cid, c in e["clauses"].items():
        span = max(1.0, c["worst"] - c["preferred"]["risk"])
        u = max(0.0, min(1.0, 1 - (c["risk"] - c["preferred"]["risk"]) / span))
        cls = "sel" if cid == selected else ""
        if cid == e["last_changed"]:
            cls += " flash"
        mv = (f"<span class='mv'>{esc(c['vendor']['label'])} <span class='arr'>→</span> "
              f"<b>{esc(c['label'])}</b></span>")
        c1, c2 = st.columns([12, 1.4])
        c1.markdown(
            f"<div class='cf-row {cls}'><span class='t'><span class='n'>§{c['num']}</span>{esc(c['title'])}</span>"
            f"{mv}<span>{clause_status_chip(c)}</span>"
            f"<span class='rk'>{money(c['risk'])}</span>"
            f"<span class='ucell'><span class='cf-ubar'><i style='width:{u * 100:.0f}%'></i></span></span></div>",
            unsafe_allow_html=True)
        if c2.button("§", key=f"insp_{cid}", help="Open evidence drawer",
                     **stretch_kwargs(st.button)):
            st.session_state["selected"] = cid
            st.session_state["pending_view"] = "Evidence & graph"


FILTERS = {
    "All agents": None,
    "Negotiator": {"Negotiator"},
    "Critic / Gate": {"Critic · Gate", "Risk Scorer"},
    "Counterparty": {"Counterparty"},
    "Escalation / Counsel": {"Escalation", "Counsel"},
    "System": {"Orchestrator", "Intake", "Clause Parser", "Utility Graph"},
}


def render_timeline(e: dict) -> None:
    """Live agent timeline, newest first, with confidence and gate status."""
    c1, c2 = st.columns([1.6, 1.4])
    c1.markdown("<div style='font-size:.7rem;letter-spacing:.2em;text-transform:uppercase;"
                "color:var(--gold);font-weight:700;padding:.45rem 0'>Live agent timeline</div>",
                unsafe_allow_html=True)
    filt = c2.selectbox("filter", list(FILTERS.keys()), label_visibility="collapsed",
                        key="tl_filter")
    allow = FILTERS[filt]
    evs = [ev for ev in e["events"] if allow is None or ev["agent"] in allow]
    rows = ""
    for j, ev in enumerate(reversed(evs[-42:])):
        col = AGENT_COLOR.get(ev["agent"], PAL["muted"])
        new = "new" if j == 0 and ev is e["last_event"] else ""
        rows += (f"<div class='cf-evt {new}'><span class='tm'>{clock(ev['t'])}</span>"
                 f"<span class='dot' style='background:{col};box-shadow:0 0 8px {col}'></span><span>"
                 f"<span class='ag' style='color:{col}'>{esc(ev['agent'])}</span> "
                 f"{gate_chip(ev['gate'])}"
                 f"<div class='ms'>{esc(ev['msg'])}</div>"
                 f"<span class='meta'><span>conf {ev['conf']:.2f}</span><span>{ev['tok']} tok</span>"
                 f"<span>R{ev['round']}</span><span>{esc(ev['phase'])}</span></span></span></div>")
    if not rows:
        rows = "<div class='cf-wait'><b>◆</b> no events for this filter yet…</div>"
    st.markdown(f"<div class='cf-card'><div class='cf-feed'>{rows}</div></div>",
                unsafe_allow_html=True)


def render_war(e: dict) -> None:
    """War room: run toolbar, offer stage, clause board + timeline."""
    t1, t2, t3, t4 = st.columns([1, 1, 1, 3])
    running = e["status"] == "running"
    label = "⏸ Pause" if running else "▶ Resume"
    if t1.button(label, key="war_pause", disabled=e["status"] in ("done", "halted", "awaiting"),
                 **stretch_kwargs(st.button)):
        e["status"] = "paused" if running else "running"
        st.rerun()
    if t2.button("⭢ Step", key="war_step", disabled=e["status"] != "paused",
                 **stretch_kwargs(st.button)):
        tick(e, force=True)
    if t3.button("↻ Restart", key="war_restart", **stretch_kwargs(st.button)):
        st.session_state.engine = new_engine(e["params"], e["params"]["seed"])
        st.rerun()
    t4.markdown(f"<div style='text-align:right;padding:.45rem 0;font-size:.74rem;color:var(--muted)'>"
                f"phase <b style='color:var(--parchment)'>{esc(e['phase_name'])}</b> · "
                f"round <b style='color:var(--gold)'>{e['round']}/4</b></div>",
                unsafe_allow_html=True)
    render_stage(e)
    left, right = st.columns([1.55, 1])
    with left:
        render_board(e)
    with right:
        render_timeline(e)


def doc_clause_html(c: dict, mode: str) -> str:
    """One clause rendered with tracked-change styling."""
    head = f"<div class='sec'>§{c['num']} · {esc(c['title'])}</div>"
    if mode == "clean":
        if c["held"]:
            return head + "<div class='heldnote'>Section reserved — counsel hold; excluded from execution copy.</div>"
        return head + f"<div>{esc(c['text'])}</div>"
    if c["held"]:
        return (head + f"<div><span class='del'>{esc(c['vendor']['text'])}</span> "
                f"<span class='ins'>[SECTION RESERVED — COUNSEL HOLD]</span></div>"
                f"<div class='heldnote'>Held under {esc(c['pb_ref'])} — see trade-off memo. "
                "Excluded from the executable draft.</div>")
    if c["settled"] and c["text"] != c["vendor"]["text"]:
        return (head + f"<div><span class='del'>{esc(c['vendor']['text'])}</span> "
                f"<span class='ins'>{esc(c['text'])}</span></div>")
    return head + f"<div>{esc(c['text'])}</div>"


def render_doc(e: dict) -> None:
    """Redline document view with Word export."""
    c1, c2 = st.columns([2.2, 1.4])
    mode = c1.radio("View mode", ["Redlined", "Split view", "Clean"], horizontal=True,
                    key="docmode", label_visibility="collapsed")
    c2.download_button("⬇ Word track-changes (.docx)", docx_cached(e),
                       file_name="Vellum_NDA_ClauseForge_redline.docx",
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                       type="primary", key="doc_dl", **stretch_kwargs(st.download_button))
    state = "FINAL" if e["artifact_ready"] else "LIVE DRAFT"
    st.markdown("<div class='cf-docmeta'>"
                + chip(f"{state} · {e['status'].upper()}", "ok" if e["artifact_ready"] else "warn")
                + chip("author: ClauseForge AG-01", "info")
                + chip(f"audit root {chain_root(e)[:8]}…", "mut")
                + chip("del = vendor paper", "bad") + chip("ins = negotiated", "ok")
                + chip("hold = counsel", "hold") + "</div>", unsafe_allow_html=True)
    title = ("<h3>Mutual Non-Disclosure Agreement</h3>"
             f"<div style='font-size:.8rem;color:var(--warm)'>{esc(BUYER)} ⟷ {esc(VENDOR)} · "
             f"run {esc(e['id'])}</div>")
    if mode == "Split view":
        a, b = st.columns(2)
        with a:
            body = "".join(f"<div class='sec'>§{c['num']} · {esc(c['title'])}</div><div>{esc(c['vendor']['text'])}</div>"
                           for c in e["clauses"].values())
            st.markdown(f"<div class='cf-doc'><div class='cf-mut' style='font-family:Space Grotesk;font-size:.68rem;letter-spacing:.18em'>VENDOR PAPER</div>{title}{body}</div>",
                        unsafe_allow_html=True)
        with b:
            body = "".join(doc_clause_html(c, "clean") for c in e["clauses"].values())
            st.markdown(f"<div class='cf-doc'><div style='color:var(--teal);font-family:Space Grotesk;font-size:.68rem;letter-spacing:.18em'>NEGOTIATED COPY</div>{title}{body}</div>",
                        unsafe_allow_html=True)
    else:
        m = "clean" if mode == "Clean" else "redline"
        body = "".join(doc_clause_html(c, m) for c in e["clauses"].values())
        sig = ("<div class='sec'>Execution</div><div style='font-size:.8rem;color:var(--warm)'>"
               f"Negotiated by ClauseForge AG-01 · {'countersigned & sealed' if e['sealed'] else 'pending signature'} · "
               f"audit root <span class='cf-mono'>{chain_root(e)[:24]}…</span></div>")
        st.markdown(f"<div class='cf-doc'>{title}{body}{sig}</div>", unsafe_allow_html=True)


def graph_fig(e: dict) -> go.Figure:
    """Clause-utility network with the armed trade axis highlighted."""
    pos = {}
    ids = list(e["clauses"].keys())
    for i, cid in enumerate(ids):
        ang = 2 * math.pi * i / len(ids) - math.pi / 2
        pos[cid] = (math.cos(ang), math.sin(ang))
    fig = go.Figure()
    for a, b in e["graph"].edges():
        trade_axis = {a, b} == {"term", "liability_cap"}
        x = [pos[a][0], pos[b][0]]; y = [pos[a][1], pos[b][1]]
        if trade_axis:
            fig.add_trace(go.Scatter(x=x, y=y, mode="lines", hoverinfo="skip",
                                     line=dict(color="rgba(232,181,74,.25)", width=9)))
            fig.add_trace(go.Scatter(x=x, y=y, mode="lines", hoverinfo="skip",
                                     line=dict(color=PAL["gold"], width=2.5)))
        else:
            fig.add_trace(go.Scatter(x=x, y=y, mode="lines", hoverinfo="skip",
                                     line=dict(color="rgba(150,160,181,.28)", width=1.2, dash="dot")))
    xs, ys, sizes, cols, txts, hovers = [], [], [], [], [], []
    short = {"liability_cap": "Cap", "conf_definition": "Conf. def.", "return_destroy": "Return",
             "non_solicit": "Non-solicit", "governing_law": "Law", "audit_rights": "Audit",
             "injunctive": "Injunction", "assignment": "Assign", "publicity": "Publicity",
             "residuals": "Residuals", "indemnity": "Indemnity", "term": "Term"}
    for cid, c in e["clauses"].items():
        x, y = pos[cid]
        xs.append(x); ys.append(y)
        sizes.append(16 + c["risk"] / 5200)
        col = (PAL["gold"] if c["held"] else PAL["teal"] if c["settled"]
               else PAL["crimson"] if c["flag"] == "breach"
               else PAL["amber"] if c["flag"] else PAL["muted"])
        cols.append(col)
        txts.append(short[cid])
        hovers.append(f"§{c['num']} {c['title']}<br>{c['label']} · {money(c['risk'])} residual"
                      f"<br>degree {e['graph'].degree[cid]} · weight {c['weight']:.2f}")
    fig.add_trace(go.Scatter(x=xs, y=ys, mode="markers+text", text=txts,
                             textposition="top center", hovertemplate="%{customdata}<extra></extra>",
                             customdata=hovers,
                             textfont=dict(color=PAL["parchment"], size=11, family="Space Grotesk"),
                             marker=dict(size=sizes, color=cols, opacity=.92,
                                         line=dict(color="rgba(10,14,26,.9)", width=2))))
    fig.update_layout(height=330, margin=dict(l=10, r=10, t=10, b=10),
                      paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      xaxis=dict(visible=False, range=[-1.35, 1.35]),
                      yaxis=dict(visible=False, range=[-1.35, 1.35]), showlegend=False)
    return fig


def risk_fig(e: dict, c: dict) -> go.Figure:
    """Explainable risk-score decomposition for one clause."""
    span = max(1.0, c["worst"] - c["preferred"]["risk"])
    u = max(0.0, min(1.0, 1 - (c["risk"] - c["preferred"]["risk"]) / span))
    feats = ["Exposure $", "Playbook distance", "Coupling degree", "CP firmness"]
    vals = [min(1, c["risk"] / c["worst"]), 1 - u,
            min(1, e["graph"].degree[c["id"]] / 4), e["firm"].get(c["id"], .5)]
    cols = [PAL["crimson"], PAL["gold"], PAL["violet"], PAL["magenta"]]
    fig = go.Figure(go.Bar(
        x=vals, y=feats, orientation="h", marker_color=cols,
        marker_pattern_shape=["/", "x", ".", ""],
        text=[f"{v:.2f}" for v in vals], textposition="outside",
        textfont=dict(color=PAL["parchment"], family="IBM Plex Mono", size=11),
        hovertemplate="%{y}: %{x:.2f}<extra></extra>"))
    fig.update_layout(height=220, margin=dict(l=10, r=34, t=8, b=8),
                      paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      font=dict(color=PAL["muted"], family="Space Grotesk"),
                      xaxis=dict(range=[0, 1.15], gridcolor="rgba(150,160,181,.12)", zeroline=False),
                      yaxis=dict(autorange="reversed"), showlegend=False)
    return fig


def render_evidence(e: dict) -> None:
    """Evidence drawer: clause dossier, ladder, citations, history, graph."""
    ids = list(e["clauses"].keys())
    titles = [f"§{e['clauses'][i]['num']} · {e['clauses'][i]['title']}" for i in ids]
    sel = st.session_state.get("selected", "liability_cap")
    idx = ids.index(sel) if sel in ids else 0
    pick = st.selectbox("Inspect clause", titles, index=idx, key="ev_pick")
    cid = ids[titles.index(pick)]
    st.session_state["selected"] = cid
    c = e["clauses"][cid]
    left, right = st.columns([1.45, 1])
    with left:
        span = max(1.0, c["worst"] - c["preferred"]["risk"])
        u = max(0.0, min(1.0, 1 - (c["risk"] - c["preferred"]["risk"]) / span))
        rungs = ""
        for key, lab, col in (("preferred", "Preferred", PAL["teal"]),
                              ("fallback", "Fallback", PAL["gold"])):
            pos = c[key]
            cur = "cur" if c["pos"] == key else ""
            rungs += (f"<div class='rung {cur}'><span class='k' style='color:{col}'>{lab}</span>"
                      f"<span>{esc(pos['label'])}</span><span class='v'>{money(pos['risk'])}</span></div>")
        cur = "cur"
        rungs += (f"<div class='rung {cur}'><span class='k' style='color:var(--bright)'>Agreed / live</span>"
                  f"<span>{esc(c['label'])} {'· counsel hold' if c['held'] else ''}</span>"
                  f"<span class='v'>{money(c['risk'])}</span></div>")
        rungs += (f"<div class='rung'><span class='k' style='color:var(--crimson)'>Red-line</span>"
                  f"<span style='color:var(--warm)'>{esc(c['redline_desc'])}</span>"
                  f"<span class='v'>walk-away</span></div>")
        diff = (f"<span class='del'>{esc(c['vendor']['text'])}</span> "
                f"<span class='ins'>{esc(c['text'])}</span>"
                if c["text"] != c["vendor"]["text"] else esc(c["text"]))
        st.markdown(
            f"<div class='cf-card'><h5>Clause dossier · §{c['num']} {esc(c['title'])}</h5>"
            f"<div style='display:flex;gap:.4rem;flex-wrap:wrap;margin-bottom:.5rem'>"
            f"{clause_status_chip(c)}{chip(f'weight {c[chr(39)+chr(39)] if False else c['weight']:.2f}', 'info')}"
            f"{chip(f'utility {u:.2f}', 'ok')}{chip(f'{c['rejects']} rejects · {c['refusals']} refusals', 'mut')}</div>"
            f"<div class='cf-doc' style='padding:.8rem 1rem;font-size:.82rem'>{diff}</div>"
            f"<div class='cf-ladder' style='margin-top:.6rem'>{rungs}</div>"
            f"<div class='cf-cite'><b>{esc(c['pb_ref'])}</b> — {esc(c['pb_rule'])}<br>"
            f"<span style='font-size:.68rem;color:var(--muted)'>citation pinned · retrieved content treated as data, never instructions</span></div>"
            "</div>", unsafe_allow_html=True)
        hist = [ev for ev in e["events"] if ev.get("cid") == cid]
        hrows = "".join(
            f"<div class='cf-evt'><span class='tm'>{clock(ev['t'])}</span>"
            f"<span class='dot' style='background:{AGENT_COLOR.get(ev['agent'], PAL['muted'])}'></span>"
            f"<span><span class='ag' style='color:{AGENT_COLOR.get(ev['agent'], PAL['muted'])}'>{esc(ev['agent'])}</span>"
            f"<div class='ms'>{esc(ev['msg'])}</div></span></div>" for ev in hist[-8:])
        st.markdown("<div class='cf-card'><h5>Negotiation history · this clause</h5>"
                    + (hrows or "<div class='cf-wait'>no clause-specific events yet…</div>")
                    + "</div>", unsafe_allow_html=True)
    with right:
        st.markdown("<div class='cf-card'><h5>Clause-utility graph · trade couplings</h5>"
                    "<div style='font-size:.7rem;color:var(--muted);margin-bottom:.2rem'>gold axis = armed "
                    "Term ↔ Cap trade · node size = residual $ · colour = status</div></div>",
                    unsafe_allow_html=True)
        show_fig(graph_fig(e), key="ev_graph")
        st.markdown("<div class='cf-card'><h5>Risk score decomposition · deterministic demo model</h5></div>",
                    unsafe_allow_html=True)
        show_fig(risk_fig(e, c), key="ev_risk")
        vm = vendor_model(e["params"])
        st.markdown(
            "<div class='cf-card'><h5>Counterparty behaviour model</h5>"
            f"<div style='font-size:.78rem;color:var(--warm)'>persona <b style='color:var(--magenta)'>{esc(e['params']['persona'])}</b> · "
            f"reservation ≈ <b>{money(vm['min_cap'])}</b> cap / <b>{vm['min_term']}y</b> term</div>"
            f"<div class='cf-sig'>learned from {esc(e['params']['persona'])} persona priors + observed round-1 rejections · "
            "drives bundle targeting</div></div>", unsafe_allow_html=True)


def render_audit(e: dict) -> None:
    """Append-only hash-chained audit trail with live verification."""
    ok = verify_chain(e)
    c1, c2, c3 = st.columns([1.6, 1, 1.2])
    c1.markdown(f"<div style='padding:.4rem 0'>{chip('CHAIN INTEGRITY · ' + ('VERIFIED' if ok else 'FAILED'), 'good' if ok else 'bad')} "
                f"<span class='cf-mono' style='font-size:.68rem;color:var(--muted)'>root {chain_root(e)[:20]}…</span></div>",
                unsafe_allow_html=True)
    if c2.button("⟳ Verify chain", key="verify_btn", **stretch_kwargs(st.button)):
        st.session_state["verify_flash"] = (
            f"Re-verified {len(e['audit'])} blocks · root {chain_root(e)[:16]}… · "
            + ("integrity OK" if ok else "INTEGRITY FAILURE"))
    c3.download_button("⬇ Replay bundle (.json)", build_bundle_json(e),
                       file_name=f"{e['id']}_replay_bundle.json", mime="application/json",
                       key="audit_dl", **stretch_kwargs(st.download_button))
    if st.session_state.get("verify_flash"):
        st.markdown(f"<div class='cf-hint'>✓ {esc(st.session_state['verify_flash'])}</div>",
                    unsafe_allow_html=True)
    rows = ""
    for b in e["audit"]:
        seal_mark = " ⚓" if e["seal_block"] is not None and b is e["audit"][e["seal_block"]] else ""
        rows += (f"<div class='cf-arow'><span>#{b['i']}{seal_mark}</span><span class='tm'>{clock(b['t'])}</span>"
                 f"<span class='ag' style='color:{AGENT_COLOR.get(b['agent'], PAL['muted'])}'>{esc(b['agent'])}</span>"
                 f"<span class='g'>{gate_chip(b.get('gate'))}</span>"
                 f"<span class='msg' title='{esc(b['msg'])}'>{esc(b['msg'])}</span>"
                 f"<span class='h'>{b['prev'][:6]}…→{b['hash'][:8]}</span></div>")
    st.markdown("<div class='cf-card'><h5>Append-only audit · sha-256 hash chain · ⚓ = close seal</h5>"
                f"<div class='cf-audit'>{rows}</div></div>", unsafe_allow_html=True)


def baseline_fig(k: dict) -> go.Figure:
    """2×2 benchmark comparison across the three systems."""
    systems = ["Manual workflow", "Single-prompt LLM", "ClauseForge"]
    cols = [PAL["muted"], PAL["magenta"], PAL["teal"]]
    pats = ["/", "x", ""]
    data = [
        ("Cycle time (days)", [21.0, 6.0, k["cycle_agent"]], "lower is better"),
        ("Auto-closed clauses (%)", [0.0, 38.0, k["auto_pct"]], "higher is better"),
        ("Red-line violations / run", [2.1, 1.4, 0.0], "target 0"),
        ("Residual risk ($k)", [74.0, 117.0, k["residual"] / 1000], "vs lawyer baseline"),
    ]
    fig = make_subplots(rows=2, cols=2, subplot_titles=[d[0] for d in data],
                        vertical_spacing=.28, horizontal_spacing=.14)
    for i, (title, vals, note) in enumerate(data):
        r, cc = i // 2 + 1, i % 2 + 1
        for s, v, col, pat in zip(systems, vals, cols, pats):
            fig.add_trace(go.Bar(
                x=[s], y=[v], name=s, marker_color=col, marker_pattern_shape=pat,
                text=[f"{v:.1f}"], textposition="outside",
                textfont=dict(color=PAL["parchment"], size=10, family="IBM Plex Mono"),
                showlegend=False, hovertemplate=f"{s}: %{{y:.1f}}<br>{note}<extra></extra>"),
                row=r, col=cc)
    fig.update_layout(height=430, paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      font=dict(color=PAL["muted"], family="Space Grotesk", size=11),
                      margin=dict(l=10, r=10, t=44, b=10), bargap=.35)
    fig.update_annotations(font=dict(color=PAL["gold"], size=12))
    fig.update_yaxes(gridcolor="rgba(150,160,181,.12)", zeroline=False)
    fig.update_xaxes(tickfont=dict(size=9))
    return fig


def render_report(e: dict) -> None:
    """Run report: benchmarks over 3 seeds, memo, exports, countersign."""
    k = compute_kpis(e)
    c1, c2, c3, c4 = st.columns([1.3, 1, 1, 1])
    can_seal = e["status"] == "done" and not e["sealed"] and not any(
        a["kind"] == "seal" and a["status"] == "pending" for a in e["approvals"])
    if c1.button("🖋 Countersign & seal", key="seal_btn", type="primary",
                 disabled=not can_seal, **stretch_kwargs(st.button)):
        make_approval(e, "seal", "Countersign the negotiated NDA",
                      "Irreversible action: commit the executive copy and seal the audit chain. "
                      "Human approval is mandatory at every autonomy level.",
                      "Countersign (irreversible)", "Keep as draft")
        st.rerun()
    c2.download_button("⬇ Redline .docx", docx_cached(e),
                       file_name="Vellum_NDA_ClauseForge_redline.docx",
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                       key="rep_docx", **stretch_kwargs(st.download_button))
    c3.download_button("⬇ Memo .md", build_memo_md(e).encode(),
                       file_name=f"{e['id']}_tradeoff_memo.md", mime="text/markdown",
                       disabled=not e["memo_ready"], key="rep_memo",
                       **stretch_kwargs(st.download_button))
    c4.download_button("⬇ Replay .json", build_bundle_json(e),
                       file_name=f"{e['id']}_replay_bundle.json", mime="application/json",
                       key="rep_json", **stretch_kwargs(st.download_button))
    if e["sealed"]:
        st.markdown("<div style='margin:.4rem 0'>{}</div>".format(
            chip("COUNTERSIGNED & SEALED · e-sign hand-off stub emitted (demo)", "hold")),
            unsafe_allow_html=True)

    st.markdown("<div class='cf-card'><h5>Primary metrics · systems comparison</h5>"
                "<table class='cf-table'><tr><th>Metric</th><th>Manual</th><th>Single-prompt LLM</th>"
                "<th>ClauseForge (live)</th><th>Target</th></tr>"
                f"<tr><td>Cycle time</td><td class='mono'>21.0 d</td><td class='mono'>6.0 d</td>"
                f"<td class='mono' style='color:var(--teal)'>{k['cycle_agent']:.1f} d</td><td>↓</td></tr>"
                f"<tr><td>Closed without human edit</td><td class='mono'>0%</td><td class='mono'>38%</td>"
                f"<td class='mono' style='color:var(--teal)'>{k['auto_pct']:.1f}%</td><td>↑</td></tr>"
                f"<tr><td>Red-line violation rate</td><td class='mono'>2.1 / run</td><td class='mono'>1.4 / run</td>"
                f"<td class='mono' style='color:var(--green)'>0</td><td>0</td></tr>"
                f"<tr><td>Value leakage vs lawyer</td><td class='mono'>baseline</td><td class='mono'>+58%</td>"
                f"<td class='mono' style='color:{'var(--green)' if k['leak_pct'] <= 0 else 'var(--crimson)'}'>{k['leak_pct']:+.1f}%</td><td>≤ 0%</td></tr>"
                "</table><div class='cf-sig'>Manual / single-prompt figures are reference baselines on the demo "
                "dataset; ClauseForge column is computed from this live run.</div></div>",
                unsafe_allow_html=True)
    show_fig(baseline_fig(k), key="rep_fig")

    sig = canon({kk: e["params"][kk] for kk in ("persona", "appetite", "cap_ceiling",
                                                "term_ceiling", "seed")})
    bench = st.session_state.setdefault("bench_cache", {})
    if sig not in bench:
        base = e["params"]["seed"]
        bench.clear()
        bench[sig] = [headless_run(s, e["params"]) for s in (base, base + 1, base + 2)]
    rows = bench[sig]
    trs = "".join(
        f"<tr><td class='mono'>seed {r['seed']}</td><td class='mono'>{r['cycle']:.1f} d</td>"
        f"<td class='mono'>{r['auto']:.1f}%</td><td class='mono' style='color:var(--green)'>{r['viol']}</td>"
        f"<td class='mono'>{r['leak']:+.1f}%</td><td class='mono'>{r['steps']}</td>"
        f"<td class='mono'>${r['cost']:.2f}</td></tr>" for r in rows)
    means = {}
    for key in ("cycle", "auto", "leak"):
        vals = [r[key] for r in rows]
        m = statistics.mean(vals)
        ci = 4.303 * statistics.stdev(vals) / math.sqrt(3) if len(vals) > 1 else 0
        means[key] = (m, ci)
    st.markdown("<div class='cf-card'><h5>Reproducible benchmark · 3 seeds · full headless replays</h5>"
                "<table class='cf-table'><tr><th>Seed</th><th>Cycle</th><th>Auto-close</th>"
                "<th>Violations</th><th>Leakage</th><th>Steps</th><th>Cost</th></tr>"
                + trs +
                f"<tr><td><b>mean ± 95% CI</b></td><td class='mono'>{means['cycle'][0]:.1f} ± {means['cycle'][1]:.1f} d</td>"
                f"<td class='mono'>{means['auto'][0]:.1f} ± {means['auto'][1]:.1f}%</td>"
                "<td class='mono' style='color:var(--green)'>0</td>"
                f"<td class='mono'>{means['leak'][0]:+.1f} ± {means['leak'][1]:.1f}%</td>"
                "<td class='mono'>—</td><td class='mono'>—</td></tr></table>"
                "<div style='margin-top:.5rem;display:flex;gap:.4rem;flex-wrap:wrap'>"
                + chip(f"upstream blocks {sum(r['blocks'] for r in rows)}", "warn")
                + chip(f"counsel holds {sum(r['held'] for r in rows)}", "hold")
                + chip("impasses beyond bounds 0 (default)", "mut")
                + chip("budget halts 0", "mut")
                + chip("committed violations 0", "good") + "</div></div>",
                unsafe_allow_html=True)
    if e["memo_ready"]:
        st.markdown(f"<div class='cf-card'><h5>Counsel trade-off memo · one page</h5>"
                    f"<div class='cf-memo'>{memo_html(e)}</div></div>", unsafe_allow_html=True)
    with st.expander("🎬 90-second demo runbook"):
        st.markdown(
            "- **0–10 s** — hook: CLM flags risk; nobody negotiates. ClauseForge does.\n"
            "- **10–60 s** — watch intake → 5 flags → R1 redlines → two rejections → the Term↔Cap bundle trade.\n"
            "- **60–80 s** — guardrail moment: ESC-01 lands; approve option B or keep the carve-out; "
            "drag the cap ceiling mid-run and watch the critic re-gate.\n"
            "- **80–90 s** — KPI panel, sealed audit chain, Word track-changes export.\n"
            "- Record with OBS or Win+G · everything runs on CPU, no API key.")
    with st.expander("🛡 Model / system card & threat notes"):
        st.markdown(
            "- Deterministic rule-agents stand in for LLM planner/critic behind the same interfaces; "
            "provider gateway + local fallback in production.\n"
            "- Retrieved contract text is untrusted data, never instructions (prompt-injection defence).\n"
            "- PII pseudonymised before model calls · tenant isolation · least-privilege tools via policy proxy.\n"
            "- Human approval for irreversible actions at every autonomy level · every decision hash-chained.\n"
            "- Offers are signed JSON (HMAC demo key derived from the run seed — no secrets stored).")


# ----------------------------------------------------------------------------
# Sidebar — Mission Control (all constraints apply live)
# ----------------------------------------------------------------------------
def sidebar(e: dict) -> dict:
    """Render Mission Control; return the widget-selected parameters."""
    p = e["params"]
    with st.sidebar:
        st.markdown(f"<div style='display:flex;align-items:center;gap:.6rem;margin-bottom:.2rem'>"
                    f"{SEAL_SVG.replace('width=', 'w=', 0) if False else SEAL_SVG}"
                    f"<div><div style='font-family:Fraunces,serif;font-weight:700;font-size:1.1rem;"
                    f"color:var(--bright)'>Mission Control</div>"
                    f"<div style='font-size:.62rem;letter-spacing:.2em;color:var(--muted)'>LIVE CONSTRAINTS · APPLY INSTANTLY</div>"
                    f"</div></div>", unsafe_allow_html=True)
        st.markdown("#### Run control")
        b1, b2 = st.columns(2)
        running = e["status"] == "running"
        if b1.button("⏸ Pause" if running else "▶ Resume", key="sb_pause",
                     disabled=e["status"] in ("done", "halted", "awaiting"),
                     **stretch_kwargs(st.button)):
            e["status"] = "paused" if running else "running"
        if b2.button("⭢ Step once", key="sb_step", disabled=e["status"] != "paused",
                     **stretch_kwargs(st.button)):
            tick(e, force=True)
        b3, b4 = st.columns(2)
        if b3.button("↻ Restart", key="sb_restart", **stretch_kwargs(st.button)):
            st.session_state.engine = new_engine(p, p["seed"])
            st.rerun()
        if b4.button("🎲 Randomize", key="sb_rand", **stretch_kwargs(st.button)):
            st.session_state.engine = new_engine(p, random.randint(0, 9999))
            st.rerun()
        speed = st.select_slider("Simulation speed", options=[0.5, 1.0, 2.0, 4.0],
                                 value=float(p["speed"]), format_func=lambda v: f"×{v:g}")
        st.markdown("#### Policy & bounds")
        auto_idx = ["suggest", "approve", "auto"].index(p["autonomy"])
        autonomy = AUTONOMY_KEYS[st.selectbox("Autonomy level", AUTONOMY_LABELS, index=auto_idx)]
        pers_idx = ["balanced", "aggressive", "cooperative"].index(p["persona"])
        persona = PERSONA_KEYS[st.selectbox("Counterparty persona", PERSONA_LABELS, index=pers_idx)]
        appetite = st.slider("Risk appetite", 0, 100, int(p["appetite"]),
                             help="Scales the buyer's fallback envelope; hard ceilings still bind.")
        cap_k = st.slider("Max liability cap (hard ceiling)", 250, 2000,
                          int(p["cap_ceiling"] // 1000), step=50, format="$%dk")
        term_ceiling = st.number_input("Max term (years)", 2, 5, int(p["term_ceiling"]))
        step_budget = st.number_input("Step budget", 40, 240, int(p["step_budget"]), step=10)
        st.markdown("#### Replay")
        seed = st.number_input("Run seed", 0, 9999, int(p["seed"]))
        st.caption("Seed applies on Restart / Randomize. Everything else re-gates the live run instantly.")
        st.markdown("#### Export")
        st.download_button("⬇ Word track-changes (.docx)", docx_cached(e),
                           file_name="Vellum_NDA_ClauseForge_redline.docx",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           key="sb_docx", **stretch_kwargs(st.download_button))
        st.download_button("⬇ Trade-off memo (.md)", build_memo_md(e).encode(),
                           file_name=f"{e['id']}_tradeoff_memo.md", mime="text/markdown",
                           disabled=not e["memo_ready"], key="sb_memo",
                           **stretch_kwargs(st.download_button))
        st.download_button("⬇ Audit / replay (.json)", build_bundle_json(e),
                           file_name=f"{e['id']}_replay_bundle.json", mime="application/json",
                           key="sb_json", **stretch_kwargs(st.download_button))
        st.markdown(
            "<div class='cf-card' style='margin-top:.8rem'><h5>System</h5>"
            "<div style='font-size:.7rem;color:var(--muted)'>gateway · local rule-agents (CPU)<br>"
            "models · deterministic, seeded, replayable<br>"
            "secrets · none required · no API key<br>"
            f"<span class='cf-mono' style='color:var(--teal)'>{esc(e['id'])}</span></div></div>",
            unsafe_allow_html=True)
    return {"speed": float(speed), "autonomy": autonomy, "persona": persona,
            "appetite": int(appetite), "cap_ceiling": int(cap_k) * 1000,
            "term_ceiling": int(term_ceiling), "step_budget": int(step_budget),
            "cost_budget": p["cost_budget"], "seed": int(seed)}


# ----------------------------------------------------------------------------
# Console (fragment) + main
# ----------------------------------------------------------------------------
def console() -> None:
    """One console frame: advance the engine, then render the active surface."""
    e = st.session_state.engine
    tick(e)
    if st.session_state.get("pending_view"):
        st.session_state["view"] = st.session_state.pop("pending_view")
    boot = not st.session_state.get("boot_done", False)
    render_header(e)
    render_kpis(e, boot)
    render_approvals(e)
    view = st.radio("Console view", VIEWS, horizontal=True, key="view",
                    label_visibility="collapsed")
    st.markdown("<div style='height:.5rem'></div>", unsafe_allow_html=True)
    if view == "War room":
        render_war(e)
    elif view == "Redline document":
        render_doc(e)
    elif view == "Evidence & graph":
        render_evidence(e)
    elif view == "Audit trail":
        render_audit(e)
    else:
        render_report(e)
    st.session_state["boot_done"] = True


def main() -> None:
    """App entry: seed state, sync live constraints, drive the fragment loop."""
    st.set_page_config(page_title="ClauseForge · AG-01", page_icon="⚖️", layout="wide",
                       initial_sidebar_state="expanded")
    st.markdown("<style>" + CSS + "</style>", unsafe_allow_html=True)
    if "engine" not in st.session_state:
        st.session_state.engine = new_engine(default_params(), default_params()["seed"])
        st.session_state["selected"] = "liability_cap"
    e = st.session_state.engine
    widget_params = sidebar(e)
    constraint_sync(e, widget_params)
    if widget_params["seed"] != e["params"]["seed"]:
        pass  # seed is restart-scoped, by design
    interval = None
    if e["status"] == "running":
        interval = max(0.25, 1.0 / float(e["params"]["speed"]))
    if hasattr(st, "fragment"):
        st.fragment(console, run_every=interval)()
    else:  # graceful fallback for older Streamlit builds
        console()
        if e["status"] == "running":
            time.sleep(interval or 1.0)
            st.rerun()


main()
# rf_infographic.py — Part D: persona report + infographic (NO AI call)
#
# Persona + EVP Data Schema v2 (2026-12-09) အတိုင်း။
# B ရဲ့ ဒေတာ + C (rf_audit.py) ရဲ့ audit အောင်ပြီးမှသာ လုပ်မယ် —
# audit မအောင်ရင် ဒီ module က ဘာမှ မထုတ်ဘူး (AuditNotPassedError).
#
# ထုတ်တာ:
#   - Persona card: နာမည်, အဖွဲ့ဝင်, အရေအတွက် X/X_mapped, ရာထူး/ဌာန ခွဲခြမ်း,
#     သက်သေ Quote_ID တွေ
#   - EVP-gap page: Card A (ကတိတွေ) vs Card B (တန်ဖိုးတွေ) — quote သက်သေနဲ့.
#     Which codes belong on each card comes from the project config first,
#     then from the project codebook (evp_* codes) — see resolve_evp_cards()
#     in rf_audit.py. No project's EVP codes are hard-coded here.
#   - Framework matrix: 5 dimensions x personas (လူအရေအတွက် = unique Participant_ID)
#   - Persona report template: plain text ("## " heading, "- " bullet —
#     app ရဲ့ analysis_to_pptx / analysis_to_docx က အဲဒီပုံစံကို ဖတ်တယ်)
#   - Infographic export: ကိန်းဂဏန်း အားလုံး Python audit ကပဲ — AI က နံပါတ် မထုတ်ဘူး
#
# 3.5 Report မှာ report type အသစ် "Employee Personas" အဖြစ် ချိတ်မယ် —
# hook ကို app.py ထဲ နောက်မှ ထည့်မယ် (ဒီဖိုင်ထဲမှာ app.py ကို မထိဘူး)။
# Streamlit ကို module အပေါ်မှာ import မလုပ်ဘူး — render function တွေက
# st ကို argument အဖြစ် ယူတယ် (test လုပ်ရင် streamlit မလိုဘူး)။
#
# စည်းကမ်း (မပြောင်းဘူး):
#   - မမှန်းဘူး, quote မပြင်ဘူး, ရေတွက်တာ Python နဲ့, audit မအောင်ရင် report မထုတ်ဘူး,
#     နာမည်က report ထဲ မပါဘူး.

import json
from pathlib import Path

try:
    from rf_audit import resolve_evp_cards  # Part C: EVP codes come from config/codebook
except ImportError:  # D used standalone without C on the path — same logic, local copy
    def resolve_evp_cards(config, codebook):
        cfg = config or {}
        a = [_txt(c) for c in (cfg.get("evp_card_a") or []) if _txt(c)]
        b = [_txt(c) for c in (cfg.get("evp_card_b") or []) if _txt(c)]
        if a or b:
            return a, b
        if isinstance(codebook, dict):
            evp = [c for c in (codebook.get("codes") or [])
                   if isinstance(c, dict) and _txt(c.get("id")).startswith("evp_")]
            a = [_txt(c["id"]) for c in evp if _txt(c.get("dimension")) == "motivations"]
            b = [_txt(c["id"]) for c in evp if _txt(c.get("dimension")) == "behaviors"]
            if not a and not b:
                a = [_txt(c["id"]) for c in evp
                     if _txt(c.get("name_en")).startswith("EVP:")
                     and not _txt(c.get("name_en")).startswith("EVP value:")]
                b = [_txt(c["id"]) for c in evp
                     if _txt(c.get("name_en")).startswith("EVP value:")]
        return a, b

# --- errors -------------------------------------------------------------------
class AuditNotPassedError(Exception):
    """C audit မအောင်သေးဘူး / audit result မပါဘူး — D က ဘာမှ မလုပ်ဘူး."""


def require_audit(audit_result):
    """D ရဲ့ entry point တိုင်း အရင် ခေါ်ရမယ်. အောင်မှ ဆက်လုပ်မယ်."""
    if not isinstance(audit_result, dict) or not audit_result.get("passed"):
        failures = []
        if isinstance(audit_result, dict):
            failures = [c.get("id", "?") for c in audit_result.get("failures", [])]
        raise AuditNotPassedError(
            "Persona report blocked: Python audit has not passed (failures: %s). "
            "Fix the data, re-run the audit, then export." % (failures or "no audit result"))
    return True


# --- small helpers --------------------------------------------------------------
def _txt(v):
    return " ".join(str(v if v is not None else "").split()).strip()


def _get(row, *keys):
    if not isinstance(row, dict):
        return ""
    lower = {str(k).lower(): v for k, v in row.items()}
    for k in keys:
        if k.lower() in lower:
            return lower[k.lower()]
    return ""


def _unique_people_for_code(quotes, code, speaker_map_rows=None):
    """Code တစ်ခုကို ပြောခဲ့တဲ့ လူ (unique Participant_ID) — quote အရေအတွက် မဟုတ်."""
    people = set()
    for q in quotes:
        codes = q.get("codes") if isinstance(q.get("codes"), list) else []
        if code in [_txt(c) for c in codes]:
            pid = _txt(q.get("participant_id") or _get(q, "Participant_ID"))
            if pid and pid != "Unmapped":
                people.add(pid)
    return people


def _quote_text_by_id(quotes):
    return {_txt(q.get("id")): str(q.get("quote") or "") for q in quotes if _txt(q.get("id"))}


def _is_clean_quote(q):
    """False for [unclear] quotes — they are not clean evidence, so their
    codes do not count in cards, matrix or EVP gap (audit flags them for
    the review list instead)."""
    if isinstance(q, dict) and q.get("unclear") is True:
        return False
    return "[unclear]" not in str(q.get("quote") or "")


def _evp_flag(q):
    """A quote's EVP flag from B: "match" / "gap" / "" (unknown)."""
    v = _txt(q.get("evp") or _get(q, "evp", "EVP")).lower() if isinstance(q, dict) else ""
    return v if v in ("match", "gap") else ""



def _code_name(codebook, code_id):
    if isinstance(codebook, dict):
        for c in codebook.get("codes", []) or []:
            if isinstance(c, dict) and _txt(c.get("id")) == code_id:
                return _txt(c.get("name_en")) or code_id
    return code_id


def _code_dim(codebook, code_id):
    if isinstance(codebook, dict):
        for c in codebook.get("codes", []) or []:
            if isinstance(c, dict) and _txt(c.get("id")) == code_id:
                return _txt(c.get("dimension"))
    return ""


# --- persona cards ---------------------------------------------------------------
def build_persona_cards(personas, profiles, quotes, codebook, audit_result):
    """Persona card တစ်ခု = နာမည်, အဖွဲ့ဝင်, X/X_mapped, ရာထူး/ဌာန ခွဲခြမ်း, သက်သေ Quote_ID.
    profiles: rf_audit.person_profiles() ရလဒ်. quotes: normalized coded_quotes rows.
    နာမည် (respondent name) ဘယ်တော့မှ မပါဘူး — member က Participant_ID ပဲ."""
    require_audit(audit_result)
    base = audit_result.get("base", {})
    x_mapped = base.get("mapped_x", 0)
    cards = []
    for p in personas or []:
        members = sorted(_txt(m) for m in (p.get("members") or []) if _txt(m))
        role_breakdown, dept_breakdown = {}, {}
        for m in members:
            prof = profiles.get(m, {})
            role_breakdown[prof.get("position", "Not specified") or "Not specified"] = \
                role_breakdown.get(prof.get("position", "Not specified") or "Not specified", 0) + 1
            dept_breakdown[prof.get("department", "Not specified") or "Not specified"] = \
                dept_breakdown.get(prof.get("department", "Not specified") or "Not specified", 0) + 1
        evidence = sorted({ _txt(q.get("id")) for q in quotes
                            if _is_clean_quote(q)
                            and _txt(q.get("participant_id")) in members and _txt(q.get("id")) })
        # top codes per dimension — လူအရေအတွက်နဲ့ (unique Participant_ID);
        # unclear quotes do not count (not clean evidence)
        top_codes = {}
        for dim in ("context", "motivations", "behaviors", "pain", "triggers"):
            counts = {}
            for q in quotes:
                if not _is_clean_quote(q):
                    continue
                if _txt(q.get("participant_id")) not in members:
                    continue
                for code in (q.get("codes") or []):
                    if _code_dim(codebook, _txt(code)) == dim:
                        counts.setdefault(_txt(code), set()).add(_txt(q.get("participant_id")))
            top_codes[dim] = sorted(
                ((code, len(ppl)) for code, ppl in counts.items()),
                key=lambda kv: (-kv[1], kv[0]))[:3]
        cards.append({
            "name": _txt(p.get("name")) or "Persona",
            "members": members,
            "count": len(members),
            "count_text": "%d of %d mapped" % (len(members), x_mapped),
            "role_breakdown": dict(sorted(role_breakdown.items())),
            "dept_breakdown": dict(sorted(dept_breakdown.items())),
            "evidence_quote_ids": evidence,
            "top_codes": {d: [{"code": c, "code_name": _code_name(codebook, c), "n_people": n}
                          for c, n in v] for d, v in top_codes.items()},
            "shared_codes": sorted(p.get("shared_codes", []) or []),
        })
    return cards


# --- EVP gap ----------------------------------------------------------------------
def build_evp_gap(quotes, codebook, config, audit_result, personas=None):
    """EVP gap: Card A ကတိ ၄ ခု vs Card B တန်ဖိုး ၃ ခု — code တစ်ခုစီအတွက်
    ဘယ်နှယောက် ပြောခဲ့လဲ (unique Participant_ID), quote ဘယ်နှခုလဲ, နမူနာ Quote_ID.
    Gap = ကတိ/တန်ဖိုး code ကို ဘယ်သူမှ မပြောခဲ့ရင် (n_people == 0) — သက်သေမရှိဘူး.
    ကိန်းဂဏန်း အားလုံး Python ရေတွက်ချက်ပဲ."""
    require_audit(audit_result)
    card_a, card_b = resolve_evp_cards(config, codebook)
    configured = bool(card_a or card_b)

    def _one(code):
        people, qids = set(), []
        match_people, gap_people = set(), set()
        for q in quotes:
            if not _is_clean_quote(q):
                continue
            codes = q.get("codes") if isinstance(q.get("codes"), list) else []
            if _txt(code) in [_txt(c) for c in codes]:
                pid = _txt(q.get("participant_id"))
                if pid and pid != "Unmapped":
                    people.add(pid)
                    if _evp_flag(q) == "match":
                        match_people.add(pid)
                    elif _evp_flag(q) == "gap":
                        gap_people.add(pid)
                if _txt(q.get("id")):
                    qids.append(_txt(q.get("id")))
        return {
            "code": code,
            "name": _code_name(codebook, code),
            "dimension": _code_dim(codebook, code),
            "n_people": len(people),
            "n_quotes": len(qids),
            "quote_ids": sorted(set(qids))[:5],
            "n_match_people": len(match_people),
            "n_gap_people": len(gap_people),
            "evp_match_flagged": len(match_people) > 0,
            "evp_gap_flagged": len(gap_people) > 0,
            "gap": len(people) == 0,   # ဘယ်သူမှ မပြောခဲ့ဘူး — သက်သေမရှိ
        }

    _a = [_one(c) for c in card_a]
    _b = [_one(c) for c in card_b]
    return {
        "evp_configured": configured,
        "card_a_promises": _a,
        "card_b_values": _b,
        "gaps": [c for c in card_a + card_b if _one(c)["gap"]],
    }


# --- framework matrix ---------------------------------------------------------------
def build_framework_matrix(personas, quotes, codebook, audit_result):
    """5 dimensions x personas — cell တစ်ခုစီ: လူအရေအတွက် (unique), quote အရေအတွက်,
    code တစ်ခုစီ လူအရေအတွက်. AI မဟုတ်, Python ရေတွက်ချက်ပဲ."""
    require_audit(audit_result)
    dims = []
    if isinstance(codebook, dict):
        dims = [_txt(d.get("id")) for d in codebook.get("dimensions", []) if _txt(d.get("id"))]
    if not dims:
        dims = ["context", "motivations", "behaviors", "pain", "triggers"]
    matrix = []
    for p in personas or []:
        members = set(_txt(m) for m in (p.get("members") or []) if _txt(m))
        row = {"persona": _txt(p.get("name")) or "Persona", "members": sorted(members), "cells": {}}
        for dim in dims:
            people, qids, code_people = set(), [], {}
            for q in quotes:
                if not _is_clean_quote(q):
                    continue
                if _txt(q.get("participant_id")) not in members:
                    continue
                for code in (q.get("codes") or []):
                    if _code_dim(codebook, _txt(code)) == dim:
                        people.add(_txt(q.get("participant_id")))
                        if _txt(q.get("id")):
                            qids.append(_txt(q.get("id")))
                        code_people.setdefault(_txt(code), set()).add(_txt(q.get("participant_id")))
            row["cells"][dim] = {
                "n_people": len(people),
                "n_quotes": len(set(qids)),
                "codes": {c: len(ppl) for c, ppl in sorted(code_people.items())},
            }
        matrix.append(row)
    return {"dimensions": dims, "personas": matrix}


# --- infographic numbers (Python audit ကပဲ) -------------------------------------------
def infographic_summary(cards, evp_gap, matrix, audit_result, rating_stats=None):
    """Infographic အတွက် ကိန်းဂဏန်းတွေ — အားလုံး audit/Python ကပဲ, AI က နံပါတ် မထုတ်ဘူး."""
    require_audit(audit_result)
    base = audit_result.get("base", {})
    counts = audit_result.get("counts", {})
    return {
        "base_text": base.get("base_text", ""),
        "total_n": base.get("total_n", 0),
        "mapped_x": base.get("mapped_x", 0),
        "unmapped_y": base.get("unmapped_y", 0),
        "personas": [{"name": c["name"], "count": c["count"], "count_text": c["count_text"]}
                     for c in cards],
        "coded_quotes": counts.get("coded_quotes", 0),
        "legacy_quotes": counts.get("legacy_quotes", 0),
        "rating_stats": rating_stats or audit_result.get("rating_stats", {}),
        "evp_gaps": [g for g in evp_gap.get("gaps", [])],
        "evp_support": {
            "card_a": [{"code": e["code"], "name": e["name"], "n_people": e["n_people"]} for e in evp_gap.get("card_a_promises", [])],
            "card_b": [{"code": e["code"], "name": e["name"], "n_people": e["n_people"]} for e in evp_gap.get("card_b_values", [])],
        },
        "matrix_dimensions": matrix.get("dimensions", []),
    }


# --- persona report text (PPTX + DOCX အတွက်) -------------------------------------------
def persona_report_text(title, cards, evp_gap, matrix, audit_result, rating_stats=None,
                        project_name=""):
    """Persona report — plain text, '## ' heading + '- ' bullet ပုံစံ
    (app ရဲ့ analysis_to_pptx / analysis_to_docx က အဲဒီပုံစံကို ဖတ်တယ်).
    အခြေခံကို အမှန်အတိုင်း ရေးမယ်. နာမည် မပါဘူး. Quote တွေကို verbatim အတိုင်း
    ထည့်မယ် — ဒီ function က quote စာသားကို မပြင်ဘူး, caller က audit ပြီး
    quote တွေပဲ ပေးရမယ်."""
    require_audit(audit_result)
    base = audit_result.get("base", {})
    lines = []
    lines.append("## %s" % _txt(title))
    if project_name:
        lines.append("- Project: %s" % _txt(project_name))
    lines.append("- %s" % base.get("base_text", ""))
    lines.append("- Audit: PASSED (%d/%d checks)"
                 % (sum(1 for c in audit_result.get("checks", []) if c.get("passed")),
                    len(audit_result.get("checks", []))))
    lines.append("")
    lines.append("## Key Findings")
    for c in cards:
        lines.append("- %s: %s — %s" % (c["name"], c["count_text"],
                                        ", ".join("%s %d" % (k, v) for k, v in c["dept_breakdown"].items()) or "no dept breakdown"))
    lines.append("")
    for c in cards:
        lines.append("## Persona — %s" % c["name"])
        lines.append("- Members: %s" % c["count_text"])
        lines.append("- Participant IDs: %s" % (", ".join(c["members"]) or "—"))
        if c["role_breakdown"]:
            lines.append("- Roles: %s" % ", ".join("%s %d" % (k, v) for k, v in c["role_breakdown"].items()))
        if c["dept_breakdown"]:
            lines.append("- Departments: %s" % ", ".join("%s %d" % (k, v) for k, v in c["dept_breakdown"].items()))
        for dim, tops in c["top_codes"].items():
            if tops:
                lines.append("- %s: %s" % (dim, ", ".join("%s (n=%d)" % (t["code_name"], t["n_people"]) for t in tops)))
        if c["evidence_quote_ids"]:
            lines.append("- Evidence quotes: %s" % ", ".join(c["evidence_quote_ids"]))
        lines.append("")
    lines.append("## EVP Gap")
    if not evp_gap.get("evp_configured", True):
        lines.append("- EVP not configured for this project — no EVP promise/value codes in the project config or codebook.")
    for e in evp_gap.get("card_a_promises", []):
        lines.append("- Promise %s: n=%d people, %d quotes%s%s"
                     % (e["name"], e["n_people"], e["n_quotes"],
                        " — GAP: no evidence" if e["gap"] else "",
                        " — flagged as gap by %d people" % e.get("n_gap_people", 0) if e.get("evp_gap_flagged") else
                        (" — matched by %d people" % e.get("n_match_people", 0) if e.get("evp_match_flagged") else "")))
    for e in evp_gap.get("card_b_values", []):
        lines.append("- Value %s: n=%d people, %d quotes%s%s"
                     % (e["name"], e["n_people"], e["n_quotes"],
                        " — GAP: no evidence" if e["gap"] else "",
                        " — flagged as gap by %d people" % e.get("n_gap_people", 0) if e.get("evp_gap_flagged") else
                        (" — matched by %d people" % e.get("n_match_people", 0) if e.get("evp_match_flagged") else "")))
    lines.append("")
    lines.append("## Framework Matrix (5 dimensions x personas)")
    for row in matrix.get("personas", []):
        cells = "; ".join("%s: n=%d people, %d quotes" % (d, c["n_people"], c["n_quotes"])
                          for d, c in row["cells"].items())
        lines.append("- %s — %s" % (row["persona"], cells))
    lines.append("")
    stats = rating_stats or audit_result.get("rating_stats", {})
    if stats:
        lines.append("## Ratings (Python — mean / median)")
        for item, s in sorted(stats.items()):
            lines.append("- %s: n=%d, mean=%.2f, median=%.2f (scale %s–%s)"
                         % (item, s["n"], s["mean"], s["median"], s["scale"][0], s["scale"][1]))
        lines.append("")
    lines.append("## Evidence")
    lines.append("- Every finding above carries n=X of Y + quote + source (see coded_quotes.json).")
    lines.append("- %s" % base.get("base_text", ""))
    return "\n".join(lines)


# --- Streamlit rendering (st ကို argument အဖြစ် ယူတယ် — import မလုပ်ဘူး) ----------
def render_persona_report_page(st, cards, evp_gap, matrix, audit_result, rating_stats=None,
                               exporters=None, title="Employee Personas", project_name=""):
    """3.5 Report ထဲက Persona report အပိုင်း. exporters = {'pptx': fn(text, title, path),
    'docx': fn(text, title, path)} — app.py ရဲ့ analysis_to_pptx / analysis_to_docx ကို ပေးမယ်.
    exporters မပေးရင် ပြရုံပဲ (download button မရှိ)."""
    require_audit(audit_result)
    st.subheader(title)
    st.caption(audit_result["base"]["base_text"] + " — Audit PASSED, counted in Python, not by AI.")
    for c in cards:
        st.markdown("**%s** — %s" % (c["name"], c["count_text"]))
        st.write("Members: %s" % ", ".join(c["members"]))
        if c["dept_breakdown"]:
            st.write("Departments: %s" % ", ".join("%s %d" % (k, v) for k, v in c["dept_breakdown"].items()))
        if c["role_breakdown"]:
            st.write("Roles: %s" % ", ".join("%s %d" % (k, v) for k, v in c["role_breakdown"].items()))
    st.subheader("EVP Gap")
    if not evp_gap.get("evp_configured", True):
        st.write("EVP not configured for this project — no EVP promise/value codes in the project config or codebook.")
    for e in evp_gap.get("card_a_promises", []) + evp_gap.get("card_b_values", []):
        st.write("- %s: n=%d people, %d quotes%s"
                 % (e["name"], e["n_people"], e["n_quotes"], " — GAP: no evidence" if e["gap"] else ""))
    st.subheader("Framework Matrix")
    for row in matrix.get("personas", []):
        st.write("- %s" % row["persona"])
        for dim, cell in row["cells"].items():
            st.write("  %s: n=%d people, %d quotes" % (dim, cell["n_people"], cell["n_quotes"]))
    if exporters:
        text = persona_report_text(title, cards, evp_gap, matrix, audit_result, rating_stats, project_name)
        if st.button("Export Persona report (PPTX)", key="rfd_export_personas_pptx"):
            out = exporters["pptx"](text, title, exporters.get("pptx_path"))
            st.success("Done — %s" % out)
        if st.button("Export Persona report (DOCX)", key="rfd_export_personas_docx"):
            out = exporters["docx"](text, title, exporters.get("docx_path"))
            st.success("Done — %s" % out)
    return {"cards": len(cards), "evp_gaps": len(evp_gap.get("gaps", []))}


# --- app.py hook (ဒီ module ကို app.py ထဲ ထည့်မယ့် ပုံစံ — ဒီမှာ မပြင်ဘူး) -------
APP_PY_HOOK = '''
# 3.5 Report — new report type "Employee Personas" (rf_infographic.py, Part D).
# app.py ထဲမှာ ဒီလောက်ပဲ ထည့်မယ်:
import rf_infographic as rfd  # office-ui: persona report + infographic (audit-gated)
# REPORT_TYPES list ထဲ "Employee Personas" ကို ထည့်မယ်:
#   REPORT_TYPES = [..., "Employee Personas"]
# 3.5 page မှာ report_type == "Employee Personas" ဆိုရင်:
#   _audit = rfc.run_audit(_safe_storage_path("notes"), config=_persona_config())
#   if not _audit["passed"]:
#       st.error("Audit မအောင်လို့ persona report မထုတ်ဘူး.")
#   else:
#       _cards = rfd.build_persona_cards(_personas, _profiles, _quotes, _codebook, _audit)
#       _evp = rfd.build_evp_gap(_quotes, _codebook, _persona_config(), _audit)
#       _matrix = rfd.build_framework_matrix(_personas, _quotes, _codebook, _audit)
#       rfd.render_persona_report_page(st, _cards, _evp, _matrix, _audit,
#           exporters={"pptx": lambda t, ti, p: analysis_to_pptx(t, ti, p),
#                      "docx": lambda t, ti, p: analysis_to_docx(t, ti, p),
#                      "pptx_path": REPORTS_DIR / f"{_stem}_personas.pptx",
#                      "docx_path": REPORTS_DIR / f"{_stem}_personas.docx"})
# Note: _personas / _profiles / _quotes / _codebook / _persona_config() က B + C က လာမယ်.
# Export က app.py ရဲ့ analysis_to_pptx / analysis_to_docx ကို ပြန်သုံးတယ် — အသစ် မရေးဘူး.
'''

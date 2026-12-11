"""Team (menu item 22) — project members and permissions for ResearchFlow Office.

One feature = one new file. This module never writes a file on its own;
``save_team`` is explicit and caller-chosen. No AI calls, stdlib only.

Roles and what each can do
---------------------------
owner      — everything: invite/remove members, edit all stages, approve
             reports, manage the team, see respondent names.
researcher — edit stages, transcribe, code, analyse. Cannot approve the
             final report and cannot manage the team.
viewer     — read-only. Cannot edit anything and cannot see respondent
             names (privacy: names are internal only, never in a report
             or in AI input).

Team file format (JSON, one file per project, e.g. notes/team.json)::

    [{"name": "Soe Moe", "email": "a@b.com", "role": "owner",
      "added_by": "a@b.com", "added_at": "2026-12-10"}]

Rules enforced here
-------------------
* At least one owner must always remain — removing or demoting the
  last owner is refused.
* No duplicate member email (case-insensitive).
* ``add_member`` never mutates its input list; it returns a new list.
* ``load_team`` returns [] for a missing, empty or broken file and
  never crashes.
* The caller should save through the app's Drive-backed store
  (``store_write_text("notes", "team.json", dumps_team(members))``)
  so the team list survives a restart/redeploy; ``save_team`` is a
  plain local write kept for compatibility.
* This page is about team members, not respondents — it never displays
  respondent names.
"""

from __future__ import annotations

import json
import re
from copy import deepcopy

__all__ = [
    "ROLES",
    "ACTIONS",
    "ROLE_ACTIONS",
    "ROLE_LABELS",
    "load_team",
    "loads_team",
    "dumps_team",
    "save_team",
    "add_member",
    "remove_member",
    "set_role",
    "can",
    "summarize_team",
    "render_team_page",
]

ROLES = ("owner", "researcher", "viewer")

ACTIONS = (
    "edit",
    "transcribe",
    "code",
    "analyse",
    "approve_report",
    "manage_team",
    "view_names",
)

# What each role is allowed to do. "edit" covers editing any stage;
# transcribe / code / analyse are the stage-3 work actions.
ROLE_ACTIONS = {
    "owner": frozenset(ACTIONS),
    "researcher": frozenset(("edit", "transcribe", "code", "analyse", "view_names")),
    "viewer": frozenset(),
}

ROLE_LABELS = {
    "owner": "Owner",
    "researcher": "Researcher",
    "viewer": "Viewer",
}

ACTION_LABELS = {
    "edit": "Edit stages",
    "transcribe": "Transcribe audio",
    "code": "Code / map speakers",
    "analyse": "Analyse",
    "approve_report": "Approve final report",
    "manage_team": "Manage team",
    "view_names": "See respondent names",
}

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def _norm_email(email):
    """Lower-case, stripped email for comparison."""
    return (email or "").strip().lower()


def _valid_email(email):
    return bool(email) and bool(_EMAIL_RE.match(email.strip()))


def _valid_member(member):
    """True when a loaded record looks like a team member."""
    if not isinstance(member, dict):
        return False
    if not member.get("name") or not isinstance(member.get("name"), str):
        return False
    if not _valid_email(member.get("email", "")):
        return False
    if member.get("role") not in ROLES:
        return False
    return True


def _owners(members):
    return [m for m in members if m.get("role") == "owner"]


# ---------------------------------------------------------------- load / save

def load_team(path):
    """Load the team from a JSON file.

    Returns [] when the file is missing, empty or broken — never crashes.
    Only well-formed member records are kept.
    """
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    except (OSError, ValueError, TypeError):
        return []
    if not isinstance(data, list):
        return []
    return [dict(m) for m in data if _valid_member(m)]


def loads_team(text):
    """Parse team JSON text. Returns [] on empty/broken input — same
    tolerance as load_team(), for callers that read the synced notes
    copy as text. Only well-formed member records are kept."""
    try:
        data = json.loads(text or "")
    except (ValueError, TypeError):
        return []
    if not isinstance(data, list):
        return []
    return [dict(m) for m in data if _valid_member(m)]


def dumps_team(members):
    """Serialise the team to JSON text, so the caller can save it
    through the app's Drive-backed store (store_write_text) instead of
    a plain local write that a restart/redeploy would lose."""
    return json.dumps(list(members or []), ensure_ascii=False, indent=2)


def save_team(members, path):
    """Write the team to a JSON file. Explicit only — the caller chooses
    when to call this; nothing in this module saves on its own.
    Plain local write; prefer dumps_team() + the app's Drive-backed
    store so the team list survives a restart/redeploy."""
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(list(members), fh, ensure_ascii=False, indent=2)


# ------------------------------------------------------------------- members

def add_member(members, name, email, role, added_by, added_at=None):
    """Return a NEW list with one member added; the input is not mutated.

    Raises ValueError on a bad role, a bad email, a missing name, or a
    duplicate email (case-insensitive). ``added_at`` is an ISO date
    string; when omitted it is left empty for the caller to fill.
    """
    if not name or not str(name).strip():
        raise ValueError("Member name is required.")
    if not _valid_email(email):
        raise ValueError("A valid email address is required.")
    if role not in ROLES:
        raise ValueError("Role must be one of: owner, researcher, viewer.")
    if any(_norm_email(m.get("email", "")) == _norm_email(email) for m in members):
        raise ValueError("A member with this email already exists.")
    new_member = {
        "name": str(name).strip(),
        "email": email.strip(),
        "role": role,
        "added_by": added_by or "",
        "added_at": added_at or "",
    }
    return list(members) + [new_member]


def remove_member(members, email):
    """Return a NEW list without the member with this email.

    Raises ValueError when the email is not on the team, and when the
    member is the last owner (a team must always keep an owner).
    """
    target = _norm_email(email)
    kept = [m for m in members if _norm_email(m.get("email", "")) != target]
    if len(kept) == len(members):
        raise ValueError("No team member with this email.")
    removed = [m for m in members if _norm_email(m.get("email", "")) == target][0]
    if removed.get("role") == "owner" and not _owners(kept):
        raise ValueError("Cannot remove the last owner.")
    return kept


def set_role(members, email, role):
    """Return a NEW list with one member's role changed.

    Raises ValueError on a bad role, an unknown email, and when the
    change would demote the last owner.
    """
    if role not in ROLES:
        raise ValueError("Role must be one of: owner, researcher, viewer.")
    target = _norm_email(email)
    found = False
    new_members = []
    for m in members:
        if _norm_email(m.get("email", "")) == target:
            found = True
            new_members.append({**m, "role": role})
        else:
            new_members.append(dict(m))
    if not found:
        raise ValueError("No team member with this email.")
    if role != "owner" and not _owners(new_members):
        raise ValueError("Cannot demote the last owner.")
    return new_members


# -------------------------------------------------------------- permissions

def can(member, action):
    """True when this member may do this action. Pure function.

    ``member`` may be a member dict, a role string, or None (unknown
    person — treated as viewer, i.e. read-only). Unknown actions are
    never allowed.
    """
    if action not in ACTIONS:
        return False
    if isinstance(member, str):
        role = member
    elif isinstance(member, dict):
        role = member.get("role")
    else:
        role = "viewer"
    return action in ROLE_ACTIONS.get(role, frozenset())


def summarize_team(members):
    """Team summary. Pure function.

    Returns counts per role, owner emails, whether the team is
    owner-less (invalid — a team must have an owner), and the member
    list sorted by role (owner first) then name.
    """
    counts = {role: 0 for role in ROLES}
    for m in members:
        if m.get("role") in counts:
            counts[m["role"]] += 1
    owners = sorted(m["email"] for m in members if m.get("role") == "owner")
    role_order = {role: i for i, role in enumerate(ROLES)}
    ordered = sorted(
        members,
        key=lambda m: (role_order.get(m.get("role"), 99), (m.get("name") or "").lower()),
    )
    return {
        "total": len(members),
        "counts": counts,
        "owners": owners,
        "has_owner": bool(owners),
        "members": [dict(m) for m in ordered],
    }


# ------------------------------------------------------------------- render

def render_team_page(st, members=None, current_user_email=None,
                     team_path=None, project_config=None):
    """Render the Team page (menu item 22). One render function.

    ``members`` is the team list (load with ``load_team`` first when
    None and ``team_path`` is given). ``current_user_email`` is the
    signed-in user's email, so permissions apply to the right person.
    The add-member form stores the new member in
    ``st.session_state["team_member_added"]``; the caller saves the
    updated list. Remove buttons appear only for owners.
    """
    import datetime

    if members is None:
        members = load_team(team_path) if team_path else []
    members = list(members)

    st.subheader("Team")
    st.caption("Who works on this project — and what each person can do.")

    summary = summarize_team(members)
    me = None
    if current_user_email:
        for m in members:
            if _norm_email(m.get("email", "")) == _norm_email(current_user_email):
                me = m
                break

    # --- my role -------------------------------------------------------
    if me is not None:
        my_role = me.get("role", "viewer")
        st.markdown("**Your role:** %s" % ROLE_LABELS.get(my_role, my_role))
        allowed = [ACTION_LABELS[a] for a in ACTIONS if can(me, a)]
        denied = [ACTION_LABELS[a] for a in ACTIONS if not can(me, a)]
        if allowed:
            st.markdown("You can: " + ", ".join(allowed) + ".")
        if denied:
            st.markdown("You cannot: " + ", ".join(denied) + ".")
    elif current_user_email and summary["members"]:
        st.markdown(
            ":warning: You are not on this project's team yet — "
            "you can only view it. Ask an owner to add you."
        )

    # --- team table ----------------------------------------------------
    if not summary["members"]:
        st.info("No team members yet. Add the project owner first.")
    else:
        rows = []
        for m in summary["members"]:
            role = m.get("role", "viewer")
            rows.append({
                "Name": m.get("name", ""),
                "Email": m.get("email", ""),
                "Role": ROLE_LABELS.get(role, role),
                "Can do": ", ".join(
                    ACTION_LABELS[a] for a in ACTIONS if can(m, a)
                ) or "View only",
            })
        st.table(rows)
        st.caption(
            "Owner %d · Researcher %d · Viewer %d · Total %d"
            % (summary["counts"]["owner"], summary["counts"]["researcher"],
               summary["counts"]["viewer"], summary["total"])
        )

    if not summary["has_owner"]:
        st.markdown(
            ":warning: This team has no owner — add an owner before "
            "anyone can manage the team."
        )

    # --- add / remove (owners only; empty team = bootstrap) ------------
    # An empty team has no owner yet, so nobody could ever add the first
    # member. Bootstrap: while the team is empty, anyone signed in may
    # add the first member, who becomes the owner.
    bootstrap = not summary["members"]
    i_am_owner = me is not None and me.get("role") == "owner"
    if not i_am_owner and not bootstrap:
        if me is not None:
            st.markdown(
                ":warning: Only an owner can add or remove team members."
            )
        return members

    st.markdown("**Add a member**")
    new_name = st.text_input("Name", key="team_new_name")
    new_email = st.text_input("Email", key="team_new_email")
    if bootstrap:
        new_role = "owner"
        st.caption("The first member becomes the project owner.")
    else:
        new_role = st.selectbox(
            "Role",
            options=list(ROLES),
            format_func=lambda r: ROLE_LABELS[r],
            key="team_new_role",
        )
    if st.button("Add member", key="team_add_btn"):
        try:
            updated = add_member(
                members, new_name, new_email, new_role,
                added_by=current_user_email or "",
                added_at=datetime.date.today().isoformat(),
            )
            st.session_state["team_member_added"] = updated[-1]
            st.success("Added %s as %s." % (new_name.strip(), ROLE_LABELS[new_role]))
            return updated
        except ValueError as exc:
            st.error(str(exc))

    if len(members) > 1:
        st.markdown("**Remove a member**")
        choices = [m for m in summary["members"]
                   if _norm_email(m.get("email", "")) != _norm_email(current_user_email or "")]
        if choices:
            pick = st.selectbox(
                "Member to remove",
                options=[m["email"] for m in choices],
                format_func=lambda e: next(
                    (m["name"] + " (" + m["email"] + ")" for m in choices
                     if m["email"] == e), e),
                key="team_remove_pick",
            )
            if st.button("Remove member", key="team_remove_btn"):
                try:
                    updated = remove_member(members, pick)
                    st.success("Removed %s." % pick)
                    return updated
                except ValueError as exc:
                    st.error(str(exc))

    return members


APP_PY_NEED = """
Hook-up for app.py (menu wiring itself lives in rf_office.py, helper's side):
    from rf_team import render_team_page, load_team
    members = load_team('notes/team.json')
    members = render_team_page(st, members=members,
                               current_user_email=signed_in_user_email,
                               team_path='notes/team.json',
                               project_config=project_config)
    # Caller saves after a change, e.g. when
    # st.session_state.get("team_member_added") is set. Save through
    # the app's Drive-backed store so the team list survives a
    # restart/redeploy (a plain local write would be lost):
    #   from rf_team import dumps_team
    #   store_write_text("notes", "team.json", dumps_team(members))
— Call inside the Team menu tab (item 22) in rf_office.py.
— Suggested team file: notes/team.json under the project folder
  (one file per project, JSON list — see module docstring).
— The app MUST pass the signed-in user's email as current_user_email
  so permissions apply to the right person; without it, everyone is
  treated as a viewer (read-only).
— This module never writes a file on its own.
"""

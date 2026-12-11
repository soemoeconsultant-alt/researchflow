"""rf_trash.py — item 26, Trash (SM.Consultant, office21).

When a project file is deleted with the app's own per-file delete, a copy is first kept in the project's
trash area. From the Trash page the file can be put back (through the app's own writer, so it returns to
the local working copy and to Drive) or removed for good.

Where the copies live: <project working folder>/trash/ on the computer that runs the app, with a small
index (trash/index.json). They are NOT uploaded to Drive. On a hosted server the working folder is wiped
when the server restarts — after that only Google Drive's own trash (about 30 days) still has the file.
The page says so in plain words.

One render function:  render_trash_page(st, G, L=None)
Hook:                 install(G)  — wraps the app's _delete_project_file for this run so the copy is kept
                      before the delete. If keeping the copy fails the delete goes ahead exactly as before.
G is the app's namespace (dict). Needs: _delete_project_file(dir_key, name) -> (ok, msg),
_safe_storage_path(dir_key, name), store_write_bytes(dir_key, name, data), LOCAL_DIR, NOTES_DIR.

No AI, no network call of its own, never touches another project, never deletes a project file itself.
"""
from __future__ import annotations

import datetime as _dt
import json
import os
import re
import uuid

INDEX = "index.json"
MAX_KEEP_BYTES = 300 * 1024 * 1024      # a bigger file is deleted without a trash copy (said on the page)
APP_PY_NEED = ("Nothing must change in app.py: rf_office.py calls rf_trash.install(app_globals) before the page body "
               "runs. Cleaner alternative, one line inside app.py _delete_project_file(), before the Drive step: "
               "`rf_trash.keep(globals(), dir_key, name)` (after `import rf_trash`).")
_MARK = "_rf_trash_wrapped"


def _need(G) -> bool:
    return (isinstance(G, dict) and callable(G.get("_safe_storage_path")) and callable(G.get("store_write_bytes"))
            and isinstance(G.get("LOCAL_DIR"), dict) and G.get("NOTES_DIR") is not None)


def trash_dir(G):
    """<project working folder>/trash (the notes folder's sibling). Not created here."""
    return G["NOTES_DIR"].parent / "trash"


def _read_index(d) -> list:
    try:
        data = json.loads((d / INDEX).read_text(encoding="utf-8"))
        return [r for r in data if isinstance(r, dict) and r.get("id") and r.get("stored")] if isinstance(data, list) else []
    except Exception:  # noqa: BLE001
        return []


def _write_index(d, rows) -> None:
    d.mkdir(parents=True, exist_ok=True)
    tmp = d / ("." + INDEX + ".%d.tmp" % os.getpid())
    tmp.write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, d / INDEX)


def list_items(G) -> list:
    """Trash rows whose copy is still on disk, newest first."""
    if not _need(G):
        return []
    d = trash_dir(G)
    rows = [r for r in _read_index(d) if (d / str(r["stored"])).is_file()]
    return sorted(rows, key=lambda r: str(r.get("deleted_at") or ""), reverse=True)


def keep(G, dir_key, name):
    """Copy the local file into the trash area before it is deleted. Returns the row, or None when nothing
    was kept (no local file, too big, or any error). Never raises, never changes the original file."""
    try:
        if not _need(G) or dir_key not in G["LOCAL_DIR"]:
            return None
        src = G["_safe_storage_path"](dir_key, name)
        if not src.is_file():
            return None
        size = src.stat().st_size
        if size > MAX_KEEP_BYTES:
            return None
        d = trash_dir(G)
        d.mkdir(parents=True, exist_ok=True)
        tid = _dt.datetime.now().strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]
        stored = tid + "__" + re.sub(r"[^A-Za-z0-9._\-\u1000-\u109F ]+", "_", name)[-120:]
        tmp = d / ("." + stored + ".tmp")
        with open(src, "rb") as fi, open(tmp, "wb") as fo:
            while True:
                buf = fi.read(1024 * 1024)
                if not buf:
                    break
                fo.write(buf)
            fo.flush()
            os.fsync(fo.fileno())
        os.replace(tmp, d / stored)
        row = {"id": tid, "dir_key": str(dir_key), "name": str(name), "stored": stored, "size": size,
               "deleted_at": _dt.datetime.now().isoformat(timespec="seconds")}
        _write_index(d, _read_index(d) + [row])
        return row
    except Exception:  # noqa: BLE001
        return None


def restore(G, tid):
    """Put one trashed file back through the app's own writer. Returns (ok, code): 'restored', 'missing',
    'exists' (a file with that name is in the project now — nothing is overwritten), or 'error: …'."""
    if not _need(G):
        return False, "missing"
    d = trash_dir(G)
    rows = _read_index(d)
    row = next((r for r in rows if r["id"] == tid), None)
    if not row or not (d / row["stored"]).is_file() or row.get("dir_key") not in G["LOCAL_DIR"]:
        return False, "missing"
    try:
        dst = G["_safe_storage_path"](row["dir_key"], row["name"])
        if dst.exists():
            return False, "exists"
        G["store_write_bytes"](row["dir_key"], row["name"], (d / row["stored"]).read_bytes())
        if not dst.is_file():
            return False, "error: the file did not come back"
        (d / row["stored"]).unlink()
        _write_index(d, [r for r in rows if r["id"] != tid])
        return True, "restored"
    except Exception as e:  # noqa: BLE001
        return False, "error: " + str(e)[:160]


def purge(G, tid):
    """Remove one trash copy for good (the trash copy only). Returns True when it is gone."""
    if not _need(G):
        return False
    d = trash_dir(G)
    rows = _read_index(d)
    row = next((r for r in rows if r["id"] == tid), None)
    if not row:
        return False
    try:
        p = (d / str(row["stored"])).resolve()
        if p.parent != d.resolve():
            return False
        if p.is_file():
            p.unlink()
        _write_index(d, [r for r in rows if r["id"] != tid])
        return True
    except Exception:  # noqa: BLE001
        return False


def install(G) -> bool:
    """Wrap the app's _delete_project_file for this run: keep a trash copy, then delete as before.
    Safe to call every run (wraps once per namespace). Returns True when the wrap is in place."""
    if not _need(G) or not callable(G.get("_delete_project_file")):
        return False
    orig = G["_delete_project_file"]
    if getattr(orig, _MARK, False):
        return True

    def _delete_project_file(dir_key, name):
        row = keep(G, dir_key, name)
        ok, msg = orig(dir_key, name)
        if row and not ok:            # the delete did not happen: the copy is not needed
            purge(G, row["id"])
        return ok, msg

    setattr(_delete_project_file, _MARK, True)
    _delete_project_file.__doc__ = orig.__doc__
    G["_delete_project_file"] = _delete_project_file
    return True


def _size(n) -> str:
    n = float(n or 0)
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return ("%d %s" % (n, unit)) if unit == "B" else ("%.1f %s" % (n, unit))
        n /= 1024
    return ""


def _cb_restore(G, tid):
    import streamlit as st
    st.session_state["rf_trash_msg"] = ("restore",) + tuple(restore(G, tid))


def _cb_purge_ask(tid):
    import streamlit as st
    st.session_state["rf_trash_ask"] = tid


def _cb_purge(G, tid):
    import streamlit as st
    st.session_state.pop("rf_trash_ask", None)
    st.session_state["rf_trash_msg"] = ("purge", purge(G, tid), "")


def _cb_cancel():
    import streamlit as st
    st.session_state.pop("rf_trash_ask", None)


def render_trash_page(st, G, L=None):
    """Trash of the open project. Returns the number of rows shown (or None when the app functions are missing)."""
    L = L or (lambda en, mm: en)
    if not _need(G):
        st.info(L("Trash is not available here.", "Trash ကို ဒီမှာ မသုံးနိုင်သေးပါ။"))
        return None
    st.markdown('<p class="rfo-bs-note">' + L(
        "Files deleted from this project with the app's Delete button are kept here. Restore puts the file back into the project. "
        "The copies are kept on the computer that runs the app, not on Drive: on the hosted app they are lost when the server restarts — "
        "after that, look in Google Drive's own trash (about 30 days). Files over 300 MB are not kept.",
        "ဒီ project ထဲက app ရဲ့ Delete ခလုတ်နဲ့ ဖျက်လိုက်တဲ့ ဖိုင်တွေကို ဒီမှာ သိမ်းထားပါတယ်။ Restore နှိပ်ရင် project ထဲ ပြန်ရောက်ပါတယ်။ "
        "မိတ္တူတွေက app run နေတဲ့ ကွန်ပျူတာထဲမှာပဲ ရှိပြီး Drive ပေါ် မတင်ပါ: online app မှာ server ပြန်စရင် ပျောက်ပါတယ် — "
        "အဲဒီအခါ Google Drive ရဲ့ trash (ရက် ၃၀ ခန့်) မှာ ရှာပါ။ 300 MB ထက်ကြီးတဲ့ ဖိုင်ကို မသိမ်းပါ။") + "</p>", unsafe_allow_html=True)
    msg = st.session_state.pop("rf_trash_msg", None)
    if msg:
        if msg[0] == "restore":
            if msg[1]:
                st.success(L("Restored into the project.", "Project ထဲ ပြန်ထည့်ပြီးပါပြီ။"))
            elif msg[2] == "exists":
                st.warning(L("A file with that name is in the project now. Nothing was overwritten — rename or delete that file first.",
                             "အဲဒီနာမည်နဲ့ ဖိုင် project ထဲမှာ ရှိနေပါတယ်။ ဘာမှ ထပ်မရေးပါ — အဲဒီဖိုင်ကို အရင် ဖျက်ပါ သို့ နာမည်ပြောင်းပါ။"))
            else:
                st.error(L("Could not restore: ", "ပြန်ထည့်လို့ မရပါ: ") + str(msg[2]))
        elif msg[1]:
            st.success(L("Removed from Trash for good.", "Trash ထဲက အပြီးဖယ်ပြီးပါပြီ။"))
        else:
            st.error(L("Could not remove it.", "ဖယ်လို့ မရပါ။"))
    rows = list_items(G)
    if not rows:
        st.markdown('<p class="rfo-bs-note">' + L("Trash is empty.", "Trash ထဲမှာ ဘာမှ မရှိပါ။") + "</p>", unsafe_allow_html=True)
        return 0
    ask = st.session_state.get("rf_trash_ask")
    for r in rows:
        with st.container(key="rf_trash_row_" + r["id"], horizontal=True):
            st.markdown("**" + str(r["name"]).replace("*", "\\*") + "**  \n" + str(r.get("dir_key")) + " · " + _size(r.get("size")) + " · "
                        + str(r.get("deleted_at") or "").replace("T", " "))
            if ask == r["id"]:
                st.button(L("Yes, remove for good", "သေချာ အပြီးဖယ်မယ်"), key="rf_trash_yes_" + r["id"], type="primary", on_click=_cb_purge, args=(G, r["id"]))
                st.button(L("Cancel", "မဖယ်တော့ဘူး"), key="rf_trash_no_" + r["id"], on_click=_cb_cancel)
            else:
                st.button(L("Restore", "ပြန်ထည့်မယ်"), key="rf_trash_res_" + r["id"], on_click=_cb_restore, args=(G, r["id"]))
                st.button(L("Remove for good", "အပြီးဖယ်မယ်"), key="rf_trash_del_" + r["id"], on_click=_cb_purge_ask, args=(r["id"],))
    return len(rows)

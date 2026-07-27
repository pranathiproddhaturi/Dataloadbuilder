"""
Data Access Load Builder
Upload three source files, then build User -> Persona -> Role -> Security Context
assignments. Persona only narrows the Role list; the exported load file is one
four-column .xlsx (User Name, Role, Security Context, Security Context Value).

Row data lives in st.session_state["rows"] — a plain list of dicts that is the
single source of truth. Widgets only mirror it, so adding, duplicating or
deleting a row can never disturb the rows already built.

Run:  streamlit run app.py
"""

import io
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

PLACEHOLDER = "— Select —"
OUT_COLS = ["User Name", "Role", "Security Context", "Security Context Value"]

HELP_TEXT = """
**What this tool does**

It turns your three source files into one Excel load file of data-access assignments.

**How to build a row**

1. **User** — who the access is for.
2. **Persona** — the job family. This only filters the next dropdown; it is **not** exported.
3. **Role** — the job role, narrowed to the roles that belong to the chosen persona.
4. **Security Context** — the type of data restriction.
5. **Context Values** — pick as many as you need. **Each value becomes its own line** in the export.

Then click **✓** to confirm the row. A confirmed row turns green and collapses to one line.

**Buttons on each row**

| | |
|---|---|
| **✓** | Confirm the row (enabled once every field is filled) |
| **✎** | Reopen a confirmed row to change it |
| **✦** | Select every value in the chosen security context |
| **⧉** | Duplicate the row |
| **✕** | Delete the row |
| **➕** | Confirm this row and open a fresh one below it |

**Good to know**

- Only **confirmed** rows reach the load file — nothing half-finished is exported.
- **Role Name / Role Code** switches what is shown *and* exported in the Role column.
- **Clear all** needs two clicks, so a stray click cannot wipe your work.
- Downloading does not clear the builder — keep going and download again.
"""

st.set_page_config(
    page_title="Data Access Load Builder",
    page_icon="▦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Clicking a "Users" / "Persona–Role Map" / "Security Context Values" tile in
# the empty state re-opens the sidebar (if collapsed), scrolls the matching
# upload box itself into view, highlights it, and focuses its "Browse files"
# button — the closest Streamlit gets to "jump to that panel and put you in
# it". Indexes into the file-uploader widgets in page order (Users, then
# Persona-Role Map, then Security Context Values) rather than walking the DOM
# from a label, since the uploader's own testid is the one thing guaranteed
# stable regardless of what Streamlit wraps around it.
_GOTO_UPLOAD_JS = (
    "var sb=document.querySelector('section[data-testid=stSidebar]');"
    "if(sb&&sb.getAttribute('aria-expanded')==='false'){"
    "var cc=document.querySelector('[data-testid=collapsedControl]');"
    "if(cc){(cc.querySelector('button')||cc).click();}"
    "}"
    "setTimeout(function(){"
    "var ups=document.querySelectorAll('[data-testid=stFileUploader]');"
    "var host=ups[%d];"
    "if(!host)return;"
    "host.scrollIntoView({behavior:'smooth',block:'center'});"
    "host.classList.add('flash-target');"
    "setTimeout(function(){host.classList.remove('flash-target');},1200);"
    "var btn=host.querySelector('[data-testid=stFileUploaderDropzone] button');"
    "if(btn)btn.focus();"
    "},350);"
)

_css = Path(__file__).parent / "style.css"
if _css.exists():
    st.markdown(f"<style>{_css.read_text(encoding='utf-8')}</style>", unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Source parsing — cached on file bytes so reruns never re-read the workbooks
# ---------------------------------------------------------------------------
def _frame(name: str, data: bytes) -> pd.DataFrame:
    buf = io.BytesIO(data)
    if name.lower().endswith(".csv"):
        return pd.read_csv(buf, dtype=str).fillna("")
    return pd.read_excel(buf, dtype=str).fillna("")


def _find_col(cols, candidates):
    low = [str(c).strip().lower() for c in cols]
    for cand in candidates:
        if cand in low:
            return cols[low.index(cand)]
    for cand in candidates:
        for i, c in enumerate(low):
            if cand in c:
                return cols[i]
    return None


@st.cache_data(show_spinner=False)
def load_users(name: str, data: bytes):
    df = _frame(name, data)
    col = _find_col(list(df.columns), ["user name", "username", "user", "email", "email id"]) or df.columns[0]
    vals = [str(v).strip() for v in df[col].tolist() if str(v).strip()]
    return list(dict.fromkeys(vals))


@st.cache_data(show_spinner=False)
def load_roles(name: str, data: bytes):
    """Persona mapping file: column A is the persona, column B its role name,
    column C its role code."""
    df = _frame(name, data)
    cols = list(df.columns)
    nc = cols[0]
    rc = cols[1] if len(cols) > 1 else cols[0]
    cc = cols[2] if len(cols) > 2 else cols[-1]
    out, seen = [], set()
    for _, row in df.iterrows():
        nm = str(row[nc]).strip()
        rn = str(row[rc]).strip()
        cd = str(row[cc]).strip()
        if not nm or not cd:
            continue
        if (nm, cd) in seen:
            continue
        seen.add((nm, cd))
        out.append({"persona": nm, "name": rn or cd, "code": cd})
    out = [r for r in out if r["code"].upper().endswith("_JOB")]
    out.sort(key=lambda x: x["persona"].lower())
    return out


@st.cache_data(show_spinner=False)
def load_ctx(name: str, data: bytes):
    df = _frame(name, data)
    cols = list(df.columns)
    cc = _find_col(cols, ["security context", "context"]) or cols[0]
    vc = _find_col(cols, ["security context value", "context value", "value"]) or (cols[1] if len(cols) > 1 else cols[0])
    mapping = {}
    for _, row in df.iterrows():
        c, v = str(row[cc]).strip(), str(row[vc]).strip()
        if not c or not v:
            continue
        mapping.setdefault(c, [])
        if v not in mapping[c]:
            mapping[c].append(v)
    for k in mapping:
        mapping[k].sort()
    return mapping, sorted(mapping.keys())


# ---------------------------------------------------------------------------
# State — rows are the source of truth, widgets only mirror them
# ---------------------------------------------------------------------------
ss = st.session_state
ss.setdefault("users", [])
ss.setdefault("roles", [])
ss.setdefault("role_map", {})
ss.setdefault("role_names", {})
ss.setdefault("ctx_map", {})
ss.setdefault("ctx_list", [])
ss.setdefault("rows", [])
ss.setdefault("next_id", 1)
ss.setdefault("add_n", 1)
ss.setdefault("clear_armed", False)


def _blank():
    rid = ss.next_id
    ss.next_id += 1
    return {"id": rid, "user": PLACEHOLDER, "persona": PLACEHOLDER, "role": PLACEHOLDER,
            "ctx": PLACEHOLDER, "vals": [], "confirmed": False}


def _row(rid):
    return next((r for r in ss.rows if r["id"] == rid), None)


def _role_key(rid):
    """Streamlit derives a widget's identity from the labels it renders, so
    flipping Role Name/Role Code makes it a *different* widget and blanks its
    stored value. Scoping the key to the current mode means each mode keeps its
    own slot and both re-seed from the row, so a toggle never loses a pick."""
    mode = "name" if ss.get("role_as", "Role Name") == "Role Name" else "code"
    return f"role_{rid}_{mode}"


def _drop_role_widget(rid):
    for mode in ("name", "code"):
        ss.pop(f"role_{rid}_{mode}", None)


def _seed(key, value, options):
    """Point a widget key at the row's stored value, but only when the key is
    missing or holds something the current options no longer offer. Anything the
    user has already picked stays put, so a fresh click is never overwritten by
    the row model on the rerun that follows it. Returns the value now in effect."""
    if key not in ss or ss[key] not in options:
        ss[key] = value if value in options else PLACEHOLDER
    return ss[key]


def _is_ready(r):
    return (r["user"] != PLACEHOLDER and r["persona"] != PLACEHOLDER and r["role"] != PLACEHOLDER
            and r["ctx"] != PLACEHOLDER and bool(r["vals"]))


# --- callbacks: fire before the next run renders, so the model is always current
def _sync(rid, field, key):
    r = _row(rid)
    if r is not None:
        r[field] = ss[key]


def _sync_persona(rid):
    r = _row(rid)
    if r is None:
        return
    chosen = ss[f"persona_{rid}"]
    if chosen != r["persona"]:          # a different persona invalidates its role
        r["persona"] = chosen
        r["role"] = PLACEHOLDER
        _drop_role_widget(rid)


def _sync_ctx(rid):
    r = _row(rid)
    if r is None:
        return
    chosen = ss[f"ctx_{rid}"]
    if chosen != r["ctx"]:            # a different context invalidates its values
        r["ctx"] = chosen
        r["vals"] = []
        ss[f"val_{rid}"] = []


def _sync_vals(rid):
    r = _row(rid)
    if r is not None:
        r["vals"] = list(ss[f"val_{rid}"])


def _add_rows():
    """Only ever fires from the Add row button — typing in the counter next to it
    changes how many get added, it never adds them on its own."""
    for _ in range(int(ss.get("add_n", 1))):
        ss.rows.append(_blank())


def _dup_row(rid):
    src = _row(rid)
    if src is None:
        return
    new = _blank()
    new.update({"user": src["user"], "persona": src["persona"], "role": src["role"],
                "ctx": src["ctx"], "vals": list(src["vals"])})
    ss.rows.insert(ss.rows.index(src) + 1, new)


def _insert_after(rid):
    """＋: confirms this row if it's complete, then opens a fresh blank row below it —
    so filling many rows is just fill, ＋, fill, ＋, ..."""
    src = _row(rid)
    if src is None:
        return
    if _is_ready(src):
        src["confirmed"] = True
    ss.rows.insert(ss.rows.index(src) + 1, _blank())


def _del_row(rid):
    r = _row(rid)
    if r is not None:
        ss.rows.remove(r)
    for f in ("user", "persona", "ctx", "val"):
        ss.pop(f"{f}_{rid}", None)
    _drop_role_widget(rid)


def _select_all(rid):
    r = _row(rid)
    if r is None:
        return
    r["vals"] = list(ss.ctx_map.get(r["ctx"], []))
    ss[f"val_{rid}"] = list(r["vals"])


def _confirm_row(rid):
    """Tick: locks the row and collapses it to a one-line preview."""
    r = _row(rid)
    if r is not None and _is_ready(r):
        r["confirmed"] = True


def _edit_row(rid):
    """Reopens a confirmed row for editing."""
    r = _row(rid)
    if r is not None:
        r["confirmed"] = False


def _clear_rows():
    """First click arms the guard, second click actually wipes — a stray
    click can no longer take out every row in the builder."""
    if not ss.clear_armed:
        ss.clear_armed = True
        return
    for r in list(ss.rows):
        _del_row(r["id"])
    ss.rows = [_blank()]
    ss.clear_armed = False


# ---------------------------------------------------------------------------
# Sidebar — source files
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown('<div class="side-head">Source files</div>', unsafe_allow_html=True)

    st.markdown('<div class="ulabel" id="src-users">Users</div>', unsafe_allow_html=True)
    f_users = st.file_uploader("u", type=["xlsx", "xls", "csv"], key="up_users", label_visibility="collapsed")
    if f_users is not None:
        try:
            ss.users = load_users(f_users.name, f_users.getvalue())
            st.markdown(f'<div class="ustat"><span class="tick">✓</span>{len(ss.users)} users</div>',
                        unsafe_allow_html=True)
        except Exception as e:
            st.error(f"Could not read: {e}", icon="⚠")

    st.write("")
    st.markdown('<div class="ulabel" id="src-roles">Persona–Role Map</div>', unsafe_allow_html=True)
    f_roles = st.file_uploader("r", type=["xlsx", "xls", "csv"], key="up_roles", label_visibility="collapsed")
    if f_roles is not None:
        try:
            ss.roles = load_roles(f_roles.name, f_roles.getvalue())
            ss.role_map = {}
            ss.role_names = {}
            for _r in ss.roles:
                ss.role_map.setdefault(_r["persona"], [])
                if _r["code"] not in ss.role_map[_r["persona"]]:
                    ss.role_map[_r["persona"]].append(_r["code"])
                ss.role_names[_r["code"]] = _r["name"]
            n_personas = len(ss.role_map)
            st.markdown(
                f'<div class="ustat"><span class="tick">✓</span>{n_personas} personas · {len(ss.roles)} roles</div>',
                unsafe_allow_html=True)
        except Exception as e:
            st.error(f"Could not read: {e}", icon="⚠")
    st.markdown(
        '<div class="side-note" style="margin-top:6px;padding-top:0;border-top:none;">'
        'Column A: persona · Column B: role name · Column C: role code '
        '(kept only if it ends in _JOB).</div>',
        unsafe_allow_html=True)

    st.write("")
    st.markdown('<div class="ulabel" id="src-ctx">Security Context Values</div>', unsafe_allow_html=True)
    f_ctx = st.file_uploader("c", type=["xlsx", "xls", "csv"], key="up_ctx", label_visibility="collapsed")
    if f_ctx is not None:
        try:
            ss.ctx_map, ss.ctx_list = load_ctx(f_ctx.name, f_ctx.getvalue())
            n_vals = sum(len(v) for v in ss.ctx_map.values())
            st.markdown(
                f'<div class="ustat"><span class="tick">✓</span>{len(ss.ctx_list)} contexts · {n_vals} values</div>',
                unsafe_allow_html=True)
        except Exception as e:
            st.error(f"Could not read: {e}", icon="⚠")

    st.markdown('<div class="side-note">Accepts .xlsx, .xls or .csv. Column names are detected automatically.</div>',
                unsafe_allow_html=True)

sources_ready = bool(ss.users) and bool(ss.roles) and bool(ss.ctx_list)

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
st.markdown('<div class="hero">Data Access Load Builder</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="hero-sub">Build User → Persona → Role → Security Context assignments '
    'from the uploaded source files, then export one Excel load file.</div>',
    unsafe_allow_html=True,
)

if not sources_ready:
    items = [
        ("Users", bool(ss.users), f"{len(ss.users)} loaded" if ss.users else "awaiting upload", 0),
        ("Persona–Role Map", bool(ss.roles), f"{len(ss.roles)} loaded" if ss.roles else "awaiting upload", 1),
        ("Security Context Values", bool(ss.ctx_list),
         f"{len(ss.ctx_list)} loaded" if ss.ctx_list else "awaiting upload", 2),
    ]
    checks = "".join(
        f'<div class="chk {"on" if ok else "off"}" role="button" tabindex="0" '
        f'onclick="{_GOTO_UPLOAD_JS % target}" '
        f'onkeydown="if(event.key===\'Enter\'||event.key===\' \'){{event.preventDefault();this.click();}}">'
        f'<div class="box">✓</div>'
        f'<span class="n">{label}</span><span class="meta">{meta}</span></div>'
        for label, ok, meta, target in items
    )
    st.markdown(
        f'<div class="empty"><h3>Upload your source files</h3>'
        f'<p>All three are required. Use the panel on the left — the builder opens '
        f'as soon as the last file lands.</p>{checks}</div>',
        unsafe_allow_html=True,
    )
    st.stop()

if not ss.rows:
    ss.rows = [_blank()]

role_as = ss.get("role_as", "Role Name")
_ROLE_NAMES = dict(ss.role_names)   # plain copy: format_func must not read session state


def _role_label(code):
    if code == PLACEHOLDER:
        return PLACEHOLDER
    return _ROLE_NAMES.get(code, code) if role_as == "Role Name" else code


# ---------------------------------------------------------------------------
# The load — only rows you've explicitly ticked count, so it only ever grows
# as you confirm rows, never changes underneath you as you keep editing others.
# ---------------------------------------------------------------------------
load_lines = []
for idx, r in enumerate(ss.rows, start=1):
    if not r.get("confirmed"):
        continue
    for v in r["vals"]:
        load_lines.append({
            "Row": idx,
            "User Name": r["user"],
            "Role": _role_label(r["role"]),
            "Security Context": r["ctx"],
            "Security Context Value": v,
        })

total_lines = len(load_lines)

dupes = 0
if load_lines:
    _seen = set()
    for ln in load_lines:
        sig = (ln["User Name"], ln["Role"], ln["Security Context"], ln["Security Context Value"])
        if sig in _seen:
            dupes += 1
        _seen.add(sig)

# ---------------------------------------------------------------------------
# Builder
# ---------------------------------------------------------------------------
b1, b2 = st.columns([6.5, 1.4])
with b1:
    st.markdown('<div class="sec">Assignments</div>', unsafe_allow_html=True)
with b2:
    with st.popover("？  How this works", use_container_width=True):
        st.markdown(HELP_TEXT)

# Add rows to the bottom — type a number and press Enter, or just click Add row.
t1, t2, t3, t4 = st.columns([1.1, 1.3, 1.5, 2.2])
with t1:
    st.number_input("Rows to add", min_value=1, max_value=200, step=1,
                     key="add_n", label_visibility="collapsed",
                     help="How many blank rows Add row will create")
with t2:
    st.button("＋  Add row", use_container_width=True, on_click=_add_rows,
              help="Adds this many blank rows to the bottom of the list")
with t3:
    st.button("Sure? Click again" if ss.clear_armed else "Clear all",
              use_container_width=True, on_click=_clear_rows,
              help="Click twice to remove every row and start over")
with t4:
    st.radio("Role column", ["Role Name", "Role Code"], horizontal=True,
             key="role_as", label_visibility="collapsed",
             help="Show the friendly role name or the system role code")
st.caption("Set how many rows you want, then click Add row — new rows always go to the bottom.")

page_rows = ss.rows  # every row lives on the one page — scrolls, never paginates

st.write("")

COLS = [0.45, 2.1, 1.9, 2.9, 1.9, 2.7, 2.0]
head = st.columns(COLS)
for col, lab in zip(head, ["", "User", "Persona", "Role", "Security Context",
                           "Context Values <em>choose several</em>", ""]):
    col.markdown(f'<div class="ghead">{lab}</div>', unsafe_allow_html=True)

user_opts = [PLACEHOLDER] + ss.users
persona_opts = [PLACEHOLDER] + sorted(ss.role_map.keys(), key=str.lower)
ctx_opts = [PLACEHOLDER] + ss.ctx_list
positions = {r["id"]: i + 1 for i, r in enumerate(ss.rows)}

for r in page_rows:
    rid = r["id"]
    c = st.columns(COLS)

    # --- confirmed rows collapse to a read-only one-line summary + Edit -----
    if r.get("confirmed"):
        vals_str = ", ".join(r["vals"])
        n = len(r["vals"])
        c[0].markdown(f'<div class="stat ok">✓</div><div class="rownum">{positions[rid]}</div>',
                      unsafe_allow_html=True)
        c[1].markdown(f'<div class="rowline">{r["user"]}</div>', unsafe_allow_html=True)
        c[2].markdown(f'<div class="rowline">{r["persona"]}</div>', unsafe_allow_html=True)
        c[3].markdown(f'<div class="rowline">{_role_label(r["role"])}</div>', unsafe_allow_html=True)
        c[4].markdown(f'<div class="rowline">{r["ctx"]}</div>', unsafe_allow_html=True)
        c[5].markdown(f'<div class="rowline" title="{vals_str}">{n} value{"s" if n != 1 else ""}</div>',
                      unsafe_allow_html=True)
        with c[6]:
            st.markdown('<div class="actcol">', unsafe_allow_html=True)
            e1, e2, e3, e4 = st.columns(4)
            e1.button("✎", key=f"edit_{rid}", help="Edit this row",
                      use_container_width=True, on_click=_edit_row, args=(rid,))
            e2.button("⧉", key=f"dup_{rid}", help="Duplicate this row",
                      use_container_width=True, on_click=_dup_row, args=(rid,))
            e3.button("✕", key=f"del_{rid}", help="Delete this row",
                      use_container_width=True, on_click=_del_row, args=(rid,))
            e4.button("➕", key=f"ins_{rid}", help="Add a new row below this one",
                      use_container_width=True, on_click=_insert_after, args=(rid,))
            st.markdown('</div>', unsafe_allow_html=True)
        continue

    # --- otherwise the row is fully editable -------------------------------
    ukey, pkey, rkey, ckey, vkey = (f"user_{rid}", f"persona_{rid}", _role_key(rid),
                                    f"ctx_{rid}", f"val_{rid}")

    role_val_opts = ss.role_map.get(r["persona"], []) if r["persona"] != PLACEHOLDER else []
    role_opts = [PLACEHOLDER] + role_val_opts

    val_opts = ss.ctx_map.get(r["ctx"], []) if r["ctx"] != PLACEHOLDER else []

    # Seed each widget from the row, then read the row back from the widget.
    # Seeding only fills a key that is missing or has gone stale against the
    # current options, so a selection the user just made is never overwritten.
    r["user"] = _seed(ukey, r["user"], user_opts)
    r["persona"] = _seed(pkey, r["persona"], persona_opts)
    r["role"] = _seed(rkey, r["role"], role_opts)
    r["ctx"] = _seed(ckey, r["ctx"], ctx_opts)

    if vkey not in ss:
        ss[vkey] = [v for v in r["vals"] if v in val_opts]
    else:
        ss[vkey] = [v for v in ss[vkey] if v in val_opts]
    r["vals"] = list(ss[vkey])
    safe_vals = r["vals"]

    ready = _is_ready(r)
    with c[0]:
        st.markdown(f'<div class="rownum">{positions[rid]}</div><div class="tickcol">', unsafe_allow_html=True)
        st.button("✓", key=f"tick_{rid}", use_container_width=True,
                   help="Confirm this row" if ready else "Fill user, persona, role, context and values first",
                   disabled=not ready, on_click=_confirm_row, args=(rid,))
        st.markdown('</div>', unsafe_allow_html=True)

    c[1].selectbox("u", user_opts, key=ukey, label_visibility="collapsed",
                   on_change=_sync, args=(rid, "user", ukey))
    c[2].selectbox("p", persona_opts, key=pkey, label_visibility="collapsed",
                   on_change=_sync_persona, args=(rid,))
    c[3].selectbox("ro", role_opts, key=rkey, label_visibility="collapsed", format_func=_role_label,
                   disabled=not role_val_opts, on_change=_sync, args=(rid, "role", rkey))

    c[4].selectbox("x", ctx_opts, key=ckey, label_visibility="collapsed",
                   on_change=_sync_ctx, args=(rid,))

    with c[5]:
        st.multiselect("v", val_opts, key=vkey, label_visibility="collapsed",
                       disabled=not val_opts, placeholder="Select one or more values",
                       on_change=_sync_vals, args=(rid,))
        if r["ctx"] == PLACEHOLDER:
            note = '<span>choose a security context first</span>'
        elif safe_vals:
            note = (f'<span class="lines">{len(safe_vals)} line{"s" if len(safe_vals) > 1 else ""}</span>'
                    f'<span>{len(safe_vals)} of {len(val_opts)} values</span>')
        else:
            note = f'<span>{len(val_opts)} values available</span>'
        st.markdown(f'<div class="vnote">{note}</div>', unsafe_allow_html=True)

    with c[6]:
        st.markdown('<div class="actcol">', unsafe_allow_html=True)
        a1, a2, a3, a4 = st.columns(4)
        a1.button("✦", key=f"all_{rid}", help="Select every value in this context",
                  use_container_width=True, disabled=not val_opts,
                  on_click=_select_all, args=(rid,))
        a2.button("⧉", key=f"dup_{rid}", help="Duplicate this row",
                  use_container_width=True, on_click=_dup_row, args=(rid,))
        a3.button("✕", key=f"del_{rid}", help="Delete this row",
                  use_container_width=True, on_click=_del_row, args=(rid,))
        a4.button("➕", key=f"ins_{rid}",
                  help="Confirm this row (if complete) and start a new one below",
                  use_container_width=True, on_click=_insert_after, args=(rid,))
        st.markdown('</div>', unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Load file — one download at the end, containing every completed row
# ---------------------------------------------------------------------------
st.markdown("<hr>", unsafe_allow_html=True)
st.markdown('<div class="sec">Load file</div>', unsafe_allow_html=True)

if not load_lines:
    st.markdown(
        '<div class="sec-sub">Nothing to export yet. Fill a row and click its tick to '
        'confirm it — only confirmed rows join the load file.</div>',
        unsafe_allow_html=True,
    )
    st.button("Download", disabled=True, use_container_width=False)
else:
    if dupes:
        st.markdown(
            f'<div class="flag"><b>{dupes} duplicate line{"s" if dupes != 1 else ""}</b> — the same '
            f'user, role, security context and value appears more than once. The export keeps them as-is.</div>',
            unsafe_allow_html=True,
        )

    with st.expander(f"Preview — {total_lines} lines"):
        df_view = pd.DataFrame(load_lines)
        st.dataframe(
            df_view, use_container_width=True, hide_index=True,
            height=min(420, 38 + 35 * len(df_view)),
            column_config={
                "Row": st.column_config.NumberColumn("Row", width="small", help="Builder row this line came from"),
                "User Name": st.column_config.TextColumn(width="medium"),
                "Role": st.column_config.TextColumn(width="large"),
                "Security Context": st.column_config.TextColumn(width="medium"),
                "Security Context Value": st.column_config.TextColumn(width="medium"),
            },
        )

    df_out = pd.DataFrame(load_lines)[OUT_COLS]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_out.to_excel(writer, index=False, sheet_name="DataAccess")
        sheet = writer.sheets["DataAccess"]
        for cells, width in zip(sheet.columns, (30, 46, 24, 28)):
            sheet.column_dimensions[cells[0].column_letter].width = width

        edge = Side(style="thin", color="BFBFBF")
        box = Border(left=edge, right=edge, top=edge, bottom=edge)
        for row in sheet.iter_rows(min_row=1, max_row=len(df_out) + 1, max_col=len(OUT_COLS)):
            for cell in row:
                cell.border = box
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="404040")
            cell.alignment = Alignment(vertical="center", horizontal="left")
        sheet.row_dimensions[1].height = 22
        sheet.freeze_panes = "A2"          # header stays put when scrolling
        sheet.auto_filter.ref = sheet.dimensions
    buf.seek(0)

    st.write("")
    d1, d2 = st.columns([2, 5])
    with d1:
        st.download_button(
            "Download",
            data=buf.getvalue(),
            file_name="DataAccess_Load_" + datetime.now().strftime("%Y%m%d_%H%M") + ".xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True, type="primary",
        )
    d2.caption("Downloading does not clear the builder — keep adding rows and download again.")

"""
Monday Night Social Tennis - Tournament Night Coordinator
=========================================================

A single-file Streamlit app, designed for an iPad at the club door, that:

* checks players in (sidebar "Door Terminal"),
* generates Rounds 1-4 from the draw blueprint spreadsheet
  (draw_blueprints_4_to_30.xlsx),
* records each player's game score per round,
* shows a live leaderboard, and
* builds the Round 5 cascade finals from the locked leaderboard.

Blueprint spreadsheet schema
----------------------------
One row per court per round per headcount. Header names are matched
loosely (case, spaces and punctuation are ignored), and the header row
may sit below a title row.

    Total Present | Round | Court | Match Type | Slot 1 | Slot 2 | Slot 3 | Slot 4

* Total Present - headcount the row belongs to (4-30). Merged/blank cells
  are filled down from the row above.
* Round         - 1 to 4. Merged/blank cells are filled down.
* Court         - court number or label.
* Match Type    - "Doubles", "Americans" or "Singles" (inferred from the
                  number of slots when blank).
* Slot columns  - every other column whose header looks like a slot
                  (Slot 1, Player 2, P3, Team A, Side B, A, B, 1, 2 ...).
                  All whole numbers in those cells are read left to right,
                  so "1 & 2" in a "Team A" column works too.
  - Doubles  : 4 slots -> slots 1+2 vs slots 3+4 (in column order)
  - Americans: 3 slots -> first slot plays singles rules vs the other two
  - Singles  : 2 slots -> first vs second
  Players in the headcount who do not appear in a round are shown as
  resting for that round.

The file is looked up at $DRAW_BLUEPRINT_PATH, else next to this script.
If it cannot be found, the sidebar offers an upload box.

Run:  streamlit run app.py
"""

from __future__ import annotations

import io
import os
import random
import re
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

APP_TITLE = "Monday Night Social Tennis"
MIN_PLAYERS = 4
MAX_PLAYERS = 30
ROUNDS = (1, 2, 3, 4)
BLUEPRINT_FILENAME = "draw_blueprints_4_to_30.xlsx"
BLUEPRINT_PATH = Path(
    os.environ.get(
        "DRAW_BLUEPRINT_PATH",
        str(Path(__file__).resolve().parent / BLUEPRINT_FILENAME),
    )
)

DOUBLES = "Doubles"
AMERICANS = "Americans"
SINGLES = "Singles"
BYE = "Bye"
SLOTS_PER_TYPE = {DOUBLES: 4, AMERICANS: 3, SINGLES: 2, BYE: 1}

ROUND_KEYS = {r: f"round_{r}_score" for r in ROUNDS}


# --------------------------------------------------------------------------
# Data model for a parsed blueprint
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class CourtSlot:
    court: str
    match_type: str
    slots: tuple[int, ...]


@dataclass
class Blueprint:
    # {total_present: {round: [CourtSlot, ...]}}
    draws: dict[int, dict[int, list[CourtSlot]]] = field(default_factory=dict)
    # {total_present: [problem, ...]} - headcounts that cannot be used
    problems: dict[int, list[str]] = field(default_factory=dict)
    source_name: str = ""


class BlueprintError(Exception):
    """Raised when the spreadsheet cannot be understood at all."""


# --------------------------------------------------------------------------
# Spreadsheet parsing
# --------------------------------------------------------------------------


def _norm(text: Any) -> str:
    """Lower-case and strip everything but letters and digits."""
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def _is_total_col(n: str) -> bool:
    return n in {"totalpresent", "total", "present", "headcount", "players",
                 "numplayers", "playercount", "totalplayers", "count"} \
        or n.startswith("totalpresent")


def _is_round_col(n: str) -> bool:
    return n in {"round", "rnd", "roundno", "roundnumber"}


def _is_court_col(n: str) -> bool:
    return n in {"court", "ct", "courtno", "courtnumber", "crt"}


def _is_type_col(n: str) -> bool:
    return n in {"matchtype", "type", "format", "matchformat", "game", "gametype"}


def _is_slot_col(n: str) -> bool:
    if re.fullmatch(r"\d+", n):
        return True
    if re.fullmatch(r"[a-d]", n):
        return True
    if re.fullmatch(r"p\d+", n):
        return True
    return bool(re.match(r"(slot|player|position|pos|team|side|seat)", n))


def _find_header_row(raw: pd.DataFrame) -> int | None:
    """Return the index of the first row that looks like the header."""
    for idx in range(min(len(raw), 15)):
        cells = [_norm(v) for v in raw.iloc[idx].tolist() if pd.notna(v)]
        if any(_is_total_col(c) for c in cells) and any(_is_round_col(c) for c in cells):
            return idx
    return None


def _to_int(value: Any) -> int | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    try:
        return int(float(str(value).strip()))
    except (TypeError, ValueError):
        found = re.findall(r"\d+", str(value))
        return int(found[0]) if found else None


def _normalise_match_type(value: Any, slot_count: int) -> str:
    text = _norm(value) if value is not None and not pd.isna(value) else ""
    if "american" in text:
        return AMERICANS
    if "double" in text:
        return DOUBLES
    if "single" in text:
        return SINGLES
    if "bye" in text or "rest" in text:
        return BYE
    return {4: DOUBLES, 3: AMERICANS, 2: SINGLES, 1: BYE}.get(slot_count, "")


def _court_label(value: Any, fallback: int) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return str(fallback)
    as_int = _to_int(value)
    # "Court 3" / "Ct 3" -> "3" so cards read "Court 3", not "Court Court 3".
    text = re.sub(r"^(court|ct|crt)\.?\s*", "", str(value).strip(), flags=re.I)
    if as_int is not None and re.fullmatch(r"\d+(\.0+)?", text):
        return str(as_int)
    return text


def _parse_sheet(raw: pd.DataFrame, sheet_name: str) -> pd.DataFrame | None:
    """Turn one raw sheet into a tidy frame, or None if it has no blueprint."""
    header_idx = _find_header_row(raw)
    if header_idx is None:
        return None

    headers = raw.iloc[header_idx].tolist()
    body = raw.iloc[header_idx + 1:].reset_index(drop=True)
    body.columns = range(len(headers))

    total_col = round_col = court_col = type_col = None
    slot_cols: list[int] = []
    for i, h in enumerate(headers):
        if h is None or (isinstance(h, float) and pd.isna(h)):
            continue
        n = _norm(h)
        if total_col is None and _is_total_col(n):
            total_col = i
        elif round_col is None and _is_round_col(n):
            round_col = i
        elif court_col is None and _is_court_col(n):
            court_col = i
        elif type_col is None and _is_type_col(n):
            type_col = i
        elif _is_slot_col(n):
            slot_cols.append(i)

    if total_col is None or round_col is None:
        return None
    if not slot_cols:
        raise BlueprintError(
            f"Sheet '{sheet_name}': found 'Total Present' and 'Round' but no slot "
            "columns (expected headers like 'Slot 1', 'Player 2', 'P3', 'Team A')."
        )

    # Merged cells in Excel come through as blanks: fill them down.
    body[total_col] = body[total_col].ffill()
    body[round_col] = body[round_col].ffill()

    records = []
    for _idx, row in body.iterrows():
        slots: list[int] = []
        for c in slot_cols:
            v = row[c]
            if v is None or (isinstance(v, float) and pd.isna(v)):
                continue
            slots.extend(int(x) for x in re.findall(r"\d+", str(v).replace(".0", "")))
        if not slots:
            continue  # blank / spacer row
        total = _to_int(row[total_col])
        rnd = _to_int(row[round_col])
        if total is None or rnd is None:
            continue
        records.append({
            "total": total,
            "round": rnd,
            "court": row[court_col] if court_col is not None else None,
            "match_type": row[type_col] if type_col is not None else None,
            "slots": tuple(slots),
        })
    return pd.DataFrame.from_records(records)


def _validate(total: int, rounds: dict[int, list[CourtSlot]]) -> list[str]:
    issues: list[str] = []
    for r in ROUNDS:
        courts = rounds.get(r, [])
        if not courts:
            issues.append(f"Round {r} has no courts.")
            continue
        seen: set[int] = set()
        for cs in courts:
            expected = SLOTS_PER_TYPE.get(cs.match_type)
            if expected is None:
                issues.append(f"Round {r}, Court {cs.court}: unknown match type.")
            elif len(cs.slots) != expected:
                issues.append(
                    f"Round {r}, Court {cs.court}: {cs.match_type} needs {expected} "
                    f"slots but has {len(cs.slots)} ({', '.join(map(str, cs.slots))})."
                )
            for s in cs.slots:
                if not 1 <= s <= total:
                    issues.append(f"Round {r}, Court {cs.court}: slot {s} is outside 1-{total}.")
                elif s in seen:
                    issues.append(f"Round {r}: slot {s} is drawn on more than one court.")
                seen.add(s)
    return issues


@st.cache_data(show_spinner="Reading draw blueprint...")
def load_blueprint(file_bytes: bytes, source_name: str) -> Blueprint:
    """Parse every sheet of the workbook into a Blueprint. Cached on content."""
    try:
        sheets = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None,
                               header=None, engine="openpyxl")
    except Exception as exc:  # corrupt file, wrong format, etc.
        raise BlueprintError(f"Could not open the spreadsheet: {exc}") from exc

    frames = [f for name, raw in sheets.items()
              if (f := _parse_sheet(raw, str(name))) is not None and not f.empty]
    if not frames:
        raise BlueprintError(
            "No sheet has a header row containing both 'Total Present' and 'Round'."
        )
    data = pd.concat(frames, ignore_index=True)

    bp = Blueprint(source_name=source_name)
    for total, by_total in data.groupby("total", sort=True):
        total = int(total)
        rounds: dict[int, list[CourtSlot]] = {}
        for rnd, by_round in by_total.groupby("round", sort=True):
            courts = []
            for i, rec in enumerate(by_round.itertuples(index=False), start=1):
                courts.append(CourtSlot(
                    court=_court_label(rec.court, i),
                    match_type=_normalise_match_type(rec.match_type, len(rec.slots)),
                    slots=rec.slots,
                ))
            rounds[int(rnd)] = courts
        bp.draws[total] = rounds
        issues = _validate(total, rounds)
        if issues:
            bp.problems[total] = issues
    return bp


def get_blueprint() -> Blueprint | None:
    """Load from an uploaded file if present, otherwise from disk."""
    uploaded = st.session_state.get("blueprint_upload")
    try:
        if uploaded is not None:
            return load_blueprint(uploaded.getvalue(), uploaded.name)
        if BLUEPRINT_PATH.is_file():
            return load_blueprint(BLUEPRINT_PATH.read_bytes(), BLUEPRINT_PATH.name)
    except BlueprintError as exc:
        st.session_state["blueprint_error"] = str(exc)
        return None
    except OSError as exc:
        st.session_state["blueprint_error"] = f"Could not read {BLUEPRINT_PATH}: {exc}"
        return None
    st.session_state["blueprint_error"] = (
        f"Draw blueprint not found at '{BLUEPRINT_PATH}'. Upload it in the sidebar."
    )
    return None


# --------------------------------------------------------------------------
# Session state
# --------------------------------------------------------------------------


def init_state() -> None:
    defaults: dict[str, Any] = {
        "players_list": [],          # [{id, name, round_1_score..round_4_score}]
        "match_assignments": {},     # {} until draws are generated (see generate_draws)
        "finals": None,              # locked Round 5 snapshot, or None
        "view_round": 1,
        "flash": None,               # (level, message) shown once after a rerun
        "blueprint_error": None,
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def reset_tonight() -> None:
    st.session_state["players_list"] = []
    st.session_state["match_assignments"] = {}
    st.session_state["finals"] = None
    st.session_state["view_round"] = 1
    st.session_state["new_player_name"] = ""
    st.session_state["confirm_reset"] = False
    st.session_state["confirm_clear_draws"] = False
    # Drop any widget state tied to old players / draws.
    for key in list(st.session_state.keys()):
        if key.startswith(("score_", "del_")):
            del st.session_state[key]
    flash("success", "Tonight's database has been reset. Ready for next Monday.")


def draws_locked() -> bool:
    return bool(st.session_state["match_assignments"])


def flash(level: str, message: str) -> None:
    st.session_state["flash"] = (level, message)


def show_flash() -> None:
    msg = st.session_state.get("flash")
    if msg:
        level, text = msg
        getattr(st, level, st.info)(text)
        st.session_state["flash"] = None


def player_by_id(pid: str) -> dict | None:
    return next((p for p in st.session_state["players_list"] if p["id"] == pid), None)


def player_name(pid: str) -> str:
    p = player_by_id(pid)
    return p["name"] if p else "(removed player)"


# --------------------------------------------------------------------------
# Roster actions
# --------------------------------------------------------------------------


def add_player() -> None:
    """on_click callback for the Add Player button."""
    raw = st.session_state.get("new_player_name", "")
    name = " ".join(str(raw).split())  # trim + collapse inner spaces
    if not name:
        flash("warning", "Type a name before pressing Add Player.")
        return
    if draws_locked():
        flash("warning", "Draws are locked. Clear the draws on the Matchmaking tab "
                         "before adding more players.")
        return
    players = st.session_state["players_list"]
    if any(p["name"].casefold() == name.casefold() for p in players):
        flash("warning", f"'{name}' is already checked in. Add a surname initial "
                         "to tell two players apart.")
        return
    if len(players) >= MAX_PLAYERS:
        flash("warning", f"The blueprint only covers up to {MAX_PLAYERS} players.")
        return
    players.append({"id": uuid.uuid4().hex, "name": name,
                    **{k: 0 for k in ROUND_KEYS.values()}})
    st.session_state["new_player_name"] = ""
    flash("success", f"Checked in {name}.")


def remove_player(pid: str) -> None:
    if draws_locked():
        flash("warning", "Draws are locked, so players can't be removed.")
        return
    before = st.session_state["players_list"]
    st.session_state["players_list"] = [p for p in before if p["id"] != pid]


# --------------------------------------------------------------------------
# Draw generation
# --------------------------------------------------------------------------


def generate_draws(blueprint: Blueprint) -> None:
    players = st.session_state["players_list"]
    count = len(players)
    if count < MIN_PLAYERS or count > MAX_PLAYERS:
        flash("warning", f"{count} player(s) checked in. Draws need between "
                         f"{MIN_PLAYERS} and {MAX_PLAYERS} players.")
        return
    if count not in blueprint.draws:
        flash("error", f"The blueprint has no rows for Total Present = {count}.")
        return
    if count in blueprint.problems:
        flash("error", f"The blueprint for {count} players has problems:\n\n- "
                       + "\n- ".join(blueprint.problems[count]))
        return

    ids = [p["id"] for p in players]
    random.SystemRandom().shuffle(ids)
    slot_map = {slot: pid for slot, pid in enumerate(ids, start=1)}

    rounds: dict[int, list[dict]] = {}
    for r in ROUNDS:
        rounds[r] = [{
            "court": cs.court,
            "match_type": cs.match_type,
            "slots": list(cs.slots),
            "player_ids": [slot_map[s] for s in cs.slots],
        } for cs in blueprint.draws[count][r]]

    st.session_state["match_assignments"] = {
        "total_present": count,
        "slot_map": slot_map,
        "rounds": rounds,
        "draw_id": uuid.uuid4().hex[:8],
        "source": blueprint.source_name,
    }
    st.session_state["finals"] = None
    st.session_state["view_round"] = 1
    for p in players:
        for k in ROUND_KEYS.values():
            p[k] = 0
    flash("success", f"Draws generated for {count} players across Rounds 1-4.")


def clear_draws() -> None:
    """on_click callback: drop the draws so the roster can be edited again."""
    st.session_state["confirm_clear_draws"] = False
    st.session_state["match_assignments"] = {}
    st.session_state["finals"] = None
    for p in st.session_state["players_list"]:
        for k in ROUND_KEYS.values():
            p[k] = 0
    flash("info", "Draws and scores cleared. The roster can be edited again.")


# --------------------------------------------------------------------------
# Rendering helpers
# --------------------------------------------------------------------------


def versus_line(match_type: str, names: list[str]) -> str:
    """Markdown for one court's versus block."""
    b = [f"**{n}**" for n in names]
    if match_type == DOUBLES and len(b) == 4:
        return f"{b[0]} & {b[1]} &nbsp;&nbsp;vs&nbsp;&nbsp; {b[2]} & {b[3]}"
    if match_type == AMERICANS and len(b) == 3:
        return (f"{b[0]} *(Singles rules)* &nbsp;&nbsp;vs&nbsp;&nbsp; "
                f"{b[1]} & {b[2]} *(Doubles rules)*")
    if match_type == SINGLES and len(b) == 2:
        return f"{b[0]} &nbsp;&nbsp;vs&nbsp;&nbsp; {b[1]}"
    if match_type == BYE or len(b) == 1:
        return " , ".join(b) + " — *Bye / Rest*"
    return " , ".join(b)


TYPE_ICON = {DOUBLES: "👥", AMERICANS: "🔺", SINGLES: "👤", BYE: "💤"}


def render_court_card(title: str, subtitle: str, body_md: str) -> None:
    with st.container(border=True):
        st.markdown(f"#### {title}")
        st.caption(subtitle)
        st.markdown(body_md)


def court_grid(cards: list[tuple[str, str, str]], per_row: int = 2) -> None:
    for start in range(0, len(cards), per_row):
        cols = st.columns(per_row)
        for col, card in zip(cols, cards[start:start + per_row]):
            with col:
                render_court_card(*card)


# --------------------------------------------------------------------------
# Leaderboard
# --------------------------------------------------------------------------


def build_leaderboard() -> pd.DataFrame:
    rows = []
    for p in st.session_state["players_list"]:
        scores = [int(p.get(ROUND_KEYS[r], 0) or 0) for r in ROUNDS]
        rows.append({"Player": p["name"], **{f"R{r}": s for r, s in zip(ROUNDS, scores)},
                     "Total Points": sum(scores), "_id": p["id"]})
    if not rows:
        return pd.DataFrame(columns=["Player", "R1", "R2", "R3", "R4", "Total Points", "_id"])
    df = pd.DataFrame(rows)
    df["_name_key"] = df["Player"].str.casefold()
    df = df.sort_values(["Total Points", "_name_key"], ascending=[False, True],
                        kind="mergesort").drop(columns="_name_key")
    df.index = pd.RangeIndex(start=1, stop=len(df) + 1, name="Rank")
    return df


# --------------------------------------------------------------------------
# Round 5 cascade finals
# --------------------------------------------------------------------------


def build_finals(board: pd.DataFrame) -> list[dict]:
    """Group the ranked players into courts of 4, handling the remainder."""
    ranked = [(int(rank), row["Player"]) for rank, row in board.iterrows()]
    courts = []
    for court_no, start in enumerate(range(0, len(ranked), 4), start=1):
        group = ranked[start:start + 4]
        size = len(group)
        if size == 4:
            label = "Championship Match - Doubles Final" if court_no == 1 else "Doubles"
            mtype = DOUBLES
        elif size == 3:
            label, mtype = "Americans Format", AMERICANS
        elif size == 2:
            label, mtype = "Singles Match", SINGLES
        else:
            label, mtype = "Bye / Rest Slot", BYE
        courts.append({"court": court_no, "label": label, "match_type": mtype,
                       "players": group})
    return courts


# --------------------------------------------------------------------------
# UI: sidebar
# --------------------------------------------------------------------------


def render_sidebar(blueprint: Blueprint | None) -> None:
    with st.sidebar:
        st.header("🚪 Door Terminal")

        with st.container(border=True):
            st.text_input("Walk-in player's name", key="new_player_name",
                          placeholder="e.g. Sam K", disabled=draws_locked())
            st.button("➕ Add Player", on_click=add_player, type="primary",
                      width="stretch", disabled=draws_locked())
            if draws_locked():
                st.caption("Roster is locked while draws are active.")

        players = st.session_state["players_list"]
        with st.container(border=True):
            st.metric("Checked in tonight", len(players))
            if not players:
                st.caption("No players yet.")
            for i, p in enumerate(players, start=1):
                name_col, btn_col = st.columns([5, 1], vertical_alignment="center")
                name_col.markdown(f"{i}. {p['name']}")
                btn_col.button("❌", key=f"del_{p['id']}", help=f"Remove {p['name']}",
                               on_click=remove_player, args=(p["id"],),
                               disabled=draws_locked())

        with st.expander("📄 Draw blueprint", expanded=blueprint is None):
            if blueprint is not None:
                usable = sorted(set(blueprint.draws) - set(blueprint.problems))
                st.caption(f"Loaded **{blueprint.source_name}** - "
                           f"{len(usable)} usable headcounts "
                           f"({min(usable) if usable else '-'} to "
                           f"{max(usable) if usable else '-'}).")
                if blueprint.problems:
                    st.warning("Headcounts with problems: "
                               + ", ".join(map(str, sorted(blueprint.problems))))
            else:
                st.error(st.session_state.get("blueprint_error") or "Blueprint not loaded.")
            st.file_uploader("Upload / replace blueprint (.xlsx)", type=["xlsx"],
                             key="blueprint_upload")

        st.divider()
        with st.container(border=True):
            st.subheader("⚙️ Admin")
            confirm = st.checkbox("I want to wipe tonight's players, draws and scores",
                                  key="confirm_reset")
            st.button("🗑️ Reset Tonight's Database", disabled=not confirm,
                      width="stretch", on_click=reset_tonight)


# --------------------------------------------------------------------------
# UI: tab 1 - matchmaking
# --------------------------------------------------------------------------


def render_matchmaking(blueprint: Blueprint | None) -> None:
    count = len(st.session_state["players_list"])

    with st.container(border=True):
        left, right = st.columns([3, 2], vertical_alignment="center")
        with left:
            gen = st.button("🔄 Generate Tournament Draws", type="primary",
                            width="stretch",
                            disabled=blueprint is None or draws_locked())
        with right:
            st.metric("Players checked in", count)

        if blueprint is None:
            st.error(st.session_state.get("blueprint_error") or "Blueprint not loaded.")
        if gen and blueprint is not None:
            generate_draws(blueprint)
            st.rerun()
        if not draws_locked() and not MIN_PLAYERS <= count <= MAX_PLAYERS:
            st.warning(f"Draws need between {MIN_PLAYERS} and {MAX_PLAYERS} players "
                       f"(currently {count}).")

    ma = st.session_state["match_assignments"]
    if not ma:
        st.info("Check players in from the sidebar, then generate the draws.")
        return

    with st.expander("🔓 Clear draws (to change the roster)"):
        st.caption("This removes the current draws and all Round 1-4 scores.")
        sure = st.checkbox("Yes, clear the draws and scores", key="confirm_clear_draws")
        st.button("Clear draws", disabled=not sure, on_click=clear_draws)

    st.selectbox("Round to view", ROUNDS, key="view_round",
                 format_func=lambda r: f"Round {r}")
    rnd = st.session_state["view_round"]
    courts = ma["rounds"][rnd]

    st.subheader(f"Round {rnd} - {ma['total_present']} players")
    with st.container():
        cards = []
        for c in courts:
            names = [player_name(pid) for pid in c["player_ids"]]
            icon = TYPE_ICON.get(c["match_type"], "🎾")
            cards.append((f"Court {c['court']}",
                          f"{icon} {c['match_type'] or 'Match'}",
                          versus_line(c["match_type"], names)))
        court_grid(cards)

        on_court = {pid for c in courts for pid in c["player_ids"]}
        resting = [p["name"] for p in st.session_state["players_list"]
                   if p["id"] not in on_court]
        if resting:
            st.info("💤 Resting this round: " + ", ".join(resting))

    render_score_form(rnd, courts)


def render_score_form(rnd: int, courts: list[dict]) -> None:
    st.subheader(f"📝 Round {rnd} scores")
    ma = st.session_state["match_assignments"]
    score_key = ROUND_KEYS[rnd]

    # Order inputs court by court so they match the cards above.
    ordered: list[tuple[str, str]] = []
    for c in courts:
        for pid in c["player_ids"]:
            ordered.append((pid, f"Ct {c['court']}"))
    placed = {pid for pid, _ in ordered}
    for p in st.session_state["players_list"]:
        if p["id"] not in placed:
            ordered.append((p["id"], "Rest"))

    with st.form(key=f"score_form_{ma['draw_id']}_{rnd}", border=True):
        cols = st.columns(4)
        for i, (pid, where) in enumerate(ordered):
            p = player_by_id(pid)
            if p is None:
                continue
            with cols[i % 4]:
                st.number_input(f"{where} · {p['name']}", min_value=0, max_value=99,
                                step=1, value=int(p.get(score_key, 0) or 0),
                                key=f"score_{ma['draw_id']}_{rnd}_{pid}")
        saved = st.form_submit_button(f"💾 Save Round {rnd} Scores", type="primary",
                                      width="stretch")

    if saved:
        for pid, _ in ordered:
            p = player_by_id(pid)
            if p is None:
                continue
            value = st.session_state.get(f"score_{ma['draw_id']}_{rnd}_{pid}", 0)
            try:
                p[score_key] = max(0, int(value or 0))
            except (TypeError, ValueError):
                p[score_key] = 0
        if st.session_state["finals"] is not None:
            flash("warning", f"Round {rnd} scores saved. The finals were locked "
                             "before this change - re-lock them on the Finals tab.")
        else:
            flash("success", f"Round {rnd} scores saved.")
        st.rerun()


# --------------------------------------------------------------------------
# UI: tab 2 - leaderboard
# --------------------------------------------------------------------------


def render_leaderboard() -> None:
    board = build_leaderboard()
    if board.empty:
        st.info("No players checked in yet.")
        return
    with st.container(border=True):
        st.subheader("🏆 Live Leaderboard")
        st.dataframe(
            board.drop(columns="_id"),
            width="stretch",
            height=min(38 * (len(board) + 1) + 4, 1200),
            column_config={
                "Player": st.column_config.TextColumn(width="medium"),
                "Total Points": st.column_config.NumberColumn(format="%d"),
            },
        )
        st.caption("Sorted by Total Points (highest first); ties are ordered "
                   "alphabetically by name.")


# --------------------------------------------------------------------------
# UI: tab 3 - finals
# --------------------------------------------------------------------------


def render_finals() -> None:
    players = st.session_state["players_list"]
    finals = st.session_state["finals"]

    with st.container(border=True):
        st.subheader("🥇 Round 5 - Cascade Finals")
        if finals is None:
            st.caption("Check the leaderboard first. Locking takes a snapshot of the "
                       "current rankings and builds the finals courts from it.")
            if not draws_locked():
                st.info("Generate and play Rounds 1-4 before the finals.")
            disabled = len(players) < 2
            if st.button("🔒 Lock Leaderboard & Build Finals", type="primary",
                         disabled=disabled, width="stretch"):
                board = build_leaderboard()
                st.session_state["finals"] = {"courts": build_finals(board)}
                if board["Total Points"].sum() == 0:
                    flash("warning", "Finals locked, but no scores have been saved yet.")
                st.rerun()
            return

        if st.button("🔓 Unlock finals (re-check leaderboard)"):
            st.session_state["finals"] = None
            st.rerun()

    cards = []
    for c in finals["courts"]:
        names = [f"#{rank} {name}" for rank, name in c["players"]]
        icon = TYPE_ICON.get(c["match_type"], "🎾")
        cards.append((f"Court {c['court']} - {c['label']}",
                      f"{icon} {c['match_type']}",
                      versus_line(c["match_type"], names)))
    court_grid(cards)


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="🎾", layout="wide",
                       initial_sidebar_state="expanded")
    init_state()

    blueprint = get_blueprint()
    render_sidebar(blueprint)

    st.title(f"🎾 {APP_TITLE}")
    show_flash()

    tab_draw, tab_board, tab_finals = st.tabs(
        ["🎯 Matchmaking", "🏆 Live Leaderboard", "🥇 Round 5 Finals"])
    with tab_draw:
        render_matchmaking(blueprint)
    with tab_board:
        render_leaderboard()
    with tab_finals:
        render_finals()


if __name__ == "__main__":
    main()

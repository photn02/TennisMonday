"""
Monday Night Social Tennis - Tournament Night Coordinator
=========================================================

A single-file Streamlit app, designed for an iPad at the club door, that:

* checks players in (sidebar "Door Terminal"),
* generates Rounds 1-4 from the draw blueprint spreadsheet
  (draw_blueprints_4_to_30.xlsx) and draws Round 5 itself (see below),
* records games won per side each round (4 games per court; partners
  share their side's score),
* shows a live leaderboard, and
* builds the cascade finals from the locked leaderboard, records the
  finals results and announces the Top 4 / final placings.

Sharing and editing
-------------------
Tonight's players, draws, scores and finals live in one shared store on the
server, so every phone or iPad that opens the link sees the same night.
Viewers' screens refresh automatically every VIEW_REFRESH_SECONDS.

Editing (check-in, draws, scores, finals, reset) needs a sign-in. Add an
[editors] table to Streamlit secrets, one line per person:

    [editors]
    Sean = "a-long-password"
    Jo   = "another-password"

Without an [editors] table everyone can edit (a warning is shown).

The shared store is also saved to the Google Sheet (tab "Tonight") when one
is configured, otherwise to tonight_state.json next to this script, so a
server restart in the middle of a night doesn't lose it.

Round 5
-------
The blueprint only covers Rounds 1-4. Round 5 uses the same court layout as
the blueprint's Round 1 for tonight's headcount, and the app picks who goes
where so that people partner and face each other as little as possible a
second time, and so that players who already had a singles/Americans court
are put back on doubles where possible.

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

Attendance history (for the "previous players" picker)
-------------------------------------------------------
Each time draws are generated, tonight's date and names are saved, one row
per player: date | name. Storage, in order of preference:

1. Google Sheet - when Streamlit secrets contain `history_sheet_url` and a
   `[gcp_service_account]` block. Survives restarts and redeploys. The app
   writes to a tab called "Attendance" (created if missing).
2. Local CSV - $ATTENDANCE_HISTORY_PATH, else attendance_history.csv next
   to this script. On Streamlit Community Cloud this file is wiped when the
   app restarts, so download a backup from the sidebar after each night and
   upload it again if the list comes up empty.

Run:  streamlit run app.py
"""

from __future__ import annotations

import hmac
import io
import itertools
import json
import os
import threading
from contextlib import contextmanager
import time
import random
import re
import uuid
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

try:  # Optional: only needed when attendance is kept in a Google Sheet.
    import gspread
except ImportError:  # pragma: no cover - app still works with the CSV store
    gspread = None

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

APP_TITLE = "Monday Night Social Tennis"
MIN_PLAYERS = 4
MAX_PLAYERS = 30
ROUNDS = (1, 2, 3, 4, 5)           # regular rounds played before the finals
BLUEPRINT_ROUNDS = (1, 2, 3, 4)    # rounds supplied by the blueprint sheet
APP_DRAWN_ROUNDS = tuple(r for r in ROUNDS if r not in BLUEPRINT_ROUNDS)
BLUEPRINT_FILENAME = "draw_blueprints_4_to_30.xlsx"
BLUEPRINT_PATH = Path(
    os.environ.get(
        "DRAW_BLUEPRINT_PATH",
        str(Path(__file__).resolve().parent / BLUEPRINT_FILENAME),
    )
)

APP_DIR = Path(__file__).resolve().parent
HISTORY_PATH = Path(os.environ.get("ATTENDANCE_HISTORY_PATH",
                                   str(APP_DIR / "attendance_history.csv")))
HISTORY_TAB = "Attendance"
TONIGHT_TAB = "Tonight"
TONIGHT_PATH = Path(os.environ.get("TONIGHT_STATE_PATH",
                                   str(APP_DIR / "tonight_state.json")))
VIEW_REFRESH_SECONDS = 15
MAX_SIGN_IN_ATTEMPTS = 5
SIGN_IN_LOCKOUT_SECONDS = 60
HISTORY_COLUMNS = ["date", "name"]
BACKUP_TAB = "Backups"
BACKUP_COLUMNS = ["saved_at", "reason", "summary", "state"]
BACKUP_PATH = Path(os.environ.get("NIGHT_BACKUP_PATH",
                                  str(APP_DIR / "night_backups.jsonl")))
MAX_BACKUPS = 50
NIGHTS_TAB = "Nights"
NIGHTS_COLUMNS = ["date", "saved_at", "summary", "state"]
NIGHTS_PATH = Path(os.environ.get("NIGHTS_ARCHIVE_PATH",
                                  str(APP_DIR / "nights_archive.jsonl")))
APP_TIMEZONE = os.environ.get("APP_TIMEZONE", "Australia/Sydney")

DOUBLES = "Doubles"
AMERICANS = "Americans"
SINGLES = "Singles"
BYE = "Bye"
SLOTS_PER_TYPE = {DOUBLES: 4, AMERICANS: 3, SINGLES: 2, BYE: 1}

ROUND_KEYS = {r: f"round_{r}_score" for r in ROUNDS}
FINALS_KEY = "finals_score"

# Each court plays 4 games per round (every player serves one), so a side
# can win 0-4 games and the two sides on a court add up to 4.
GAMES_PER_COURT = 4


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
    for r in BLUEPRINT_ROUNDS:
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
# Attendance history (Google Sheet, or local CSV fallback)
# --------------------------------------------------------------------------


class HistoryError(Exception):
    """Raised when attendance history cannot be read or written."""


def _now() -> datetime:
    try:
        tz = ZoneInfo(APP_TIMEZONE)
    except Exception:  # unknown zone name or missing tz database
        tz = None
    return datetime.now(tz)


def today_str() -> str:
    return _now().date().isoformat()


def _sheet_settings() -> tuple[str, dict] | None:
    """(sheet url, service-account dict) if Google Sheets is configured."""
    try:
        url = st.secrets.get("history_sheet_url")
        account = st.secrets.get("gcp_service_account")
    except Exception:  # no secrets file at all
        return None
    if not url or not account:
        return None
    return str(url), dict(account)


def history_backend() -> str:
    return "sheet" if _sheet_settings() and gspread is not None else "csv"


def _clean_history(df: pd.DataFrame) -> pd.DataFrame:
    """Normalise columns, drop blanks and duplicate (date, name) rows."""
    if df is None or df.empty:
        return pd.DataFrame(columns=HISTORY_COLUMNS)
    df = df.rename(columns={c: str(c).strip().lower() for c in df.columns})
    if not set(HISTORY_COLUMNS).issubset(df.columns):
        raise HistoryError("History must have 'date' and 'name' columns.")
    df = df[HISTORY_COLUMNS].copy()
    df["name"] = df["name"].astype(str).map(lambda n: " ".join(n.split()))
    parsed = pd.to_datetime(df["date"], errors="coerce")
    df["date"] = parsed.dt.date.astype(str)
    df = df[parsed.notna() & (df["name"] != "") & (df["name"].str.lower() != "nan")]
    df["_key"] = df["name"].str.casefold()
    df = df.drop_duplicates(["date", "_key"], keep="last").drop(columns="_key")
    return df.sort_values(["date", "name"]).reset_index(drop=True)


def _service_email() -> str:
    """The service account's email (not a secret; needed for sharing)."""
    settings = _sheet_settings()
    return str(settings[1].get("client_email", "")) if settings else ""


def _google_api_message(exc: BaseException) -> tuple[int | None, str]:
    """(HTTP status, Google's own error text) from an exception chain."""
    seen = 0
    while exc is not None and seen < 5:
        resp = getattr(exc, "response", None)
        if resp is not None and hasattr(resp, "status_code"):
            text = ""
            try:
                text = resp.json().get("error", {}).get("message", "")
            except Exception:
                text = getattr(resp, "text", "") or ""
            return resp.status_code, " ".join(str(text).split())[:300]
        exc = exc.__cause__ or exc.__context__
        seen += 1
    return None, ""


def describe_sheet_error(exc: BaseException) -> str:
    """Plain-English reason a Google Sheet call failed. Never shows secrets."""
    email = _service_email() or "the client_email in your secrets"
    share_hint = (f"Open the Google Sheet, press Share, and add {email} as an "
                  "Editor.")
    api_hint = ("In Google Cloud console, open the project the service account "
                "belongs to and enable both 'Google Sheets API' and "
                "'Google Drive API'.")
    status, google_text = _google_api_message(exc)
    name = type(exc).__name__

    if gspread is not None and isinstance(exc, gspread.exceptions.NoValidUrlKeyFound):
        return ("history_sheet_url doesn't look like a Google Sheet link. Copy the "
                "full address from the browser bar while the sheet is open "
                "(https://docs.google.com/spreadsheets/d/...).")
    if (gspread is not None and isinstance(exc, gspread.exceptions.SpreadsheetNotFound)) \
            or status == 404:
        return ("Sheet not found (404). Check history_sheet_url is the right link. "
                + share_hint)
    if isinstance(exc, PermissionError) or status == 403:
        detail = f" Google says: \"{google_text}\"" if google_text else ""
        if "has not been used" in google_text or "disabled" in google_text:
            return f"Permission denied (403): an API is switched off. {api_hint}{detail}"
        return (f"Permission denied (403). {share_hint} If it's already shared, "
                f"{api_hint[0].lower()}{api_hint[1:]}{detail}")
    if isinstance(exc, KeyError):
        return (f"The [gcp_service_account] secret is missing the field {exc}. "
                "Paste every field from the downloaded JSON key file.")
    text = str(exc)
    if any(k in text for k in ("deserialize", "PEM", "private key", "private_key",
                               "Could not parse", "MalformedError", "padding")) \
            or name in ("MalformedError", "Error") and "key" in text.lower():
        return ("The private_key in your secrets can't be read. Paste it on one "
                "line in double quotes, exactly as in the JSON file, keeping the "
                "\\n parts (\"-----BEGIN PRIVATE KEY-----\\n...\\n-----END "
                "PRIVATE KEY-----\\n\").")
    if "invalid_grant" in text or "JWT" in text:
        return ("Google rejected the service account sign-in (invalid_grant). The "
                "key may have been deleted or the private_key/client_email don't "
                "match. Create a new JSON key and paste it into secrets again.")
    if status is not None:
        return f"Google returned an error ({status}): {google_text or name}"
    return f"{name}: {text[:300]}" if text else f"{name} (no further details)"


def _open_worksheet(tab: str = HISTORY_TAB, header: list[str] | None = HISTORY_COLUMNS):
    settings = _sheet_settings()
    if settings is None or gspread is None:
        raise HistoryError("Google Sheet is not configured.")
    url, account = settings
    try:
        client = gspread.service_account_from_dict(account)
        book = client.open_by_url(url)
        try:
            return book.worksheet(tab)
        except gspread.WorksheetNotFound:
            ws = book.add_worksheet(tab, rows=2000 if header else 5,
                                    cols=len(header) if header else 2)
            if header:
                ws.update(range_name="A1", values=[header])
            return ws
    except HistoryError:
        raise
    except Exception as exc:
        raise HistoryError(f"Could not open the Google Sheet. {describe_sheet_error(exc)}") from exc


@st.cache_data(ttl=300, show_spinner=False)
def _read_history_cached(backend: str) -> pd.DataFrame:
    if backend == "sheet":
        try:
            records = _open_worksheet().get_all_records()
        except HistoryError:
            raise
        except Exception as exc:
            raise HistoryError(f"Could not read the Google Sheet. {describe_sheet_error(exc)}") from exc
        return _clean_history(pd.DataFrame(records))
    if not HISTORY_PATH.is_file():
        return pd.DataFrame(columns=HISTORY_COLUMNS)
    try:
        return _clean_history(pd.read_csv(HISTORY_PATH, dtype=str))
    except HistoryError:
        raise
    except Exception as exc:
        raise HistoryError(f"Could not read {HISTORY_PATH.name}: {exc}") from exc


def read_history() -> pd.DataFrame:
    """Attendance history; an empty frame (plus a stored error) on failure."""
    try:
        df = _read_history_cached(history_backend())
        st.session_state["history_error"] = None
        return df
    except HistoryError as exc:
        st.session_state["history_error"] = str(exc)
        return pd.DataFrame(columns=HISTORY_COLUMNS)


def write_history(df: pd.DataFrame) -> None:
    """Replace the whole stored history with df. Raises HistoryError."""
    df = _clean_history(df)
    if history_backend() == "sheet":
        try:
            ws = _open_worksheet()
            ws.clear()
            ws.update(range_name="A1", values=[HISTORY_COLUMNS] + df.values.tolist())
        except HistoryError:
            raise
        except Exception as exc:
            raise HistoryError(f"Could not save to the Google Sheet. {describe_sheet_error(exc)}") from exc
    else:
        try:
            HISTORY_PATH.parent.mkdir(parents=True, exist_ok=True)
            df.to_csv(HISTORY_PATH, index=False)
        except OSError as exc:
            raise HistoryError(f"Could not save {HISTORY_PATH.name}: {exc}") from exc
    _read_history_cached.clear()


def record_attendance(date: str, names: list[str]) -> None:
    """Store tonight's roster, replacing any earlier save for the same date."""
    current = _read_history_cached(history_backend())  # raises on failure
    kept = current[current["date"] != date]
    tonight = pd.DataFrame({"date": date, "name": names})
    write_history(pd.concat([kept, tonight], ignore_index=True))


def previous_players(history: pd.DataFrame, today: str) -> list[dict]:
    """Past players, last session's players first, then most nights, then A-Z."""
    past = history[history["date"] < today]
    if past.empty:
        return []
    last_session = past["date"].max()
    past = past.assign(_key=past["name"].str.casefold())
    out = []
    for _key, grp in past.groupby("_key"):
        grp = grp.sort_values("date")
        out.append({
            "name": grp["name"].iloc[-1],          # most recent spelling
            "nights": int(grp["date"].nunique()),
            "last_seen": grp["date"].iloc[-1],
            "played_last": bool((grp["date"] == last_session).any()),
        })
    out.sort(key=lambda r: (not r["played_last"], -r["nights"], r["name"].casefold()))
    return out


def regular_label(r: dict) -> str:
    nights = f"{r['nights']} night" + ("s" if r["nights"] != 1 else "")
    tick = "✅ last week · " if r["played_last"] else ""
    return f"{r['name']}  ({tick}{nights})"


def restore_history_upload() -> None:
    """on_change callback: merge an uploaded history CSV into the store."""
    upload = st.session_state.get("history_upload")
    if upload is None:
        return
    try:
        incoming = _clean_history(pd.read_csv(upload, dtype=str))
        current = _read_history_cached(history_backend())
        write_history(pd.concat([current, incoming], ignore_index=True))
        flash("success", f"Restored {len(incoming)} attendance rows from {upload.name}.")
    except HistoryError as exc:
        flash("error", str(exc))
    except Exception as exc:
        flash("error", f"Could not read {upload.name}: {exc}")


# --------------------------------------------------------------------------
# Shared "tonight" store (same for every device) + persistence
# --------------------------------------------------------------------------


def _blank_tonight() -> dict:
    return {"players_list": [], "match_assignments": {}, "finals": None}


def _restore_types(data: dict) -> dict:
    """JSON turns int dict keys into strings; put them back."""
    base = _blank_tonight()
    base.update({k: data.get(k, base[k]) for k in base})
    ma = base["match_assignments"] or {}
    if ma:
        ma["rounds"] = {int(k): v for k, v in ma.get("rounds", {}).items()}
        ma["slot_map"] = {int(k): v for k, v in ma.get("slot_map", {}).items()}
        ma["scored_rounds"] = [int(r) for r in ma.get("scored_rounds", [])]
    base["match_assignments"] = ma
    return base


def _load_persisted_tonight() -> tuple[dict, str | None]:
    """Read the saved night, if any. Returns (state, error)."""
    try:
        if history_backend() == "sheet":
            raw = _open_worksheet(TONIGHT_TAB, header=None).acell("A1").value or ""
        elif TONIGHT_PATH.is_file():
            raw = TONIGHT_PATH.read_text(encoding="utf-8")
        else:
            raw = ""
        return (_restore_types(json.loads(raw)) if raw.strip() else _blank_tonight()), None
    except Exception as exc:
        reason = str(exc) if isinstance(exc, HistoryError) else describe_sheet_error(exc)
        return _blank_tonight(), f"Could not load the saved night. {reason}"


def _save_persisted_tonight(dump: str) -> None:
    if history_backend() == "sheet":
        ws = _open_worksheet(TONIGHT_TAB, header=None)
        ws.update(range_name="A1", values=[[dump]])
    else:
        TONIGHT_PATH.parent.mkdir(parents=True, exist_ok=True)
        tmp = TONIGHT_PATH.with_suffix(".tmp")
        tmp.write_text(dump, encoding="utf-8")
        tmp.replace(TONIGHT_PATH)


@st.cache_resource(show_spinner=False)
def _shared_store() -> dict:
    """One store per server process, shared by every browser session."""
    data, error = _load_persisted_tonight()
    return {"data": data, "lock": threading.Lock(), "load_error": error,
            "saved": json.dumps(data, sort_keys=True)}


_view_override = threading.local()  # each Streamlit session runs in its own thread


def tonight() -> dict:
    """Tonight's shared data - or a past night while one is being shown."""
    data = getattr(_view_override, "data", None)
    return data if data is not None else _shared_store()["data"]


@contextmanager
def showing_night(data: dict):
    """Render a past night with the normal (read-only) screens."""
    _view_override.data = data
    try:
        yield
    finally:
        _view_override.data = None


def persist_tonight_if_changed() -> None:
    """Save the shared night if it changed since the last save."""
    store = _shared_store()
    with store["lock"]:
        dump = json.dumps(store["data"], sort_keys=True)
        if dump == store["saved"]:
            return
        try:
            _save_persisted_tonight(dump)
            store["saved"] = dump
            st.session_state["persist_error"] = None
        except Exception as exc:
            st.session_state["persist_error"] = (
                "Tonight's data is shared, but couldn't be backed up. "
                + (str(exc) if isinstance(exc, HistoryError)
                   else describe_sheet_error(exc)))


# --------------------------------------------------------------------------
# Night backups (taken automatically before risky changes)
# --------------------------------------------------------------------------


def _night_summary(data: dict) -> str:
    players = data.get("players_list") or []
    active = [p for p in players if not p.get("left")]
    ma = data.get("match_assignments") or {}
    scored = sorted(ma.get("scored_rounds", []))
    finals = data.get("finals")
    parts = [f"{len(active)} players"]
    if ma:
        parts.append("scores in: Round " + ", ".join(map(str, scored)) if scored
                     else "draws made, no scores yet")
    else:
        parts.append("no draws yet")
    if finals:
        parts.append("finals scored" if finals.get("scored") else "finals drawn")
    return " · ".join(parts)


def backup_night(reason: str) -> None:
    """Save a copy of the whole night before a risky change.

    Never blocks the change: if the backup fails, a warning is shown.
    """
    data = tonight()
    if not data["players_list"]:
        return  # nothing worth saving
    row = [_now().strftime("%Y-%m-%d %H:%M:%S"), reason, _night_summary(data),
           json.dumps(data, sort_keys=True)]
    try:
        if history_backend() == "sheet":
            ws = _open_worksheet(BACKUP_TAB, BACKUP_COLUMNS)
            ws.append_row(row, value_input_option="RAW")
            count = len(ws.col_values(1)) - 1  # minus header
            if count > MAX_BACKUPS:
                ws.delete_rows(2, 1 + count - MAX_BACKUPS)
        else:
            lines = []
            if BACKUP_PATH.is_file():
                lines = BACKUP_PATH.read_text(encoding="utf-8").splitlines()
            lines.append(json.dumps(dict(zip(BACKUP_COLUMNS, row))))
            BACKUP_PATH.parent.mkdir(parents=True, exist_ok=True)
            BACKUP_PATH.write_text("\n".join(lines[-MAX_BACKUPS:]) + "\n",
                                   encoding="utf-8")
        st.session_state["backup_warning"] = None
    except Exception as exc:
        reason_txt = str(exc) if isinstance(exc, HistoryError) else describe_sheet_error(exc)
        st.session_state["backup_warning"] = f"A backup couldn't be saved. {reason_txt}"
    _list_backups_cached.clear()


@st.cache_data(ttl=60, show_spinner=False)
def _list_backups_cached(backend: str) -> list[dict]:
    if backend == "sheet":
        rows = _open_worksheet(BACKUP_TAB, BACKUP_COLUMNS).get_all_values()[1:]
        items = [dict(zip(BACKUP_COLUMNS, r)) for r in rows if len(r) >= 4]
    elif BACKUP_PATH.is_file():
        items = []
        for line in BACKUP_PATH.read_text(encoding="utf-8").splitlines():
            try:
                items.append(json.loads(line))
            except ValueError:
                continue
    else:
        items = []
    return list(reversed(items))  # newest first


def list_backups() -> list[dict]:
    try:
        return _list_backups_cached(history_backend())
    except Exception as exc:
        reason = str(exc) if isinstance(exc, HistoryError) else describe_sheet_error(exc)
        st.session_state["backup_warning"] = f"Backups couldn't be read. {reason}"
        return []


def restore_backup(item: dict) -> None:
    """on_click: put a saved night back (the current night is backed up first)."""
    st.session_state["confirm_restore"] = False
    if not is_editor():
        return
    try:
        data = _restore_types(json.loads(item["state"]))
    except (ValueError, KeyError, TypeError) as exc:
        flash("error", f"That backup couldn't be read: {exc}")
        return
    backup_night(f"Before restoring the backup from {item.get('saved_at', '?')}")
    tonight().update(data)
    st.session_state["view_round"] = 1
    st.session_state["seen_stage"] = None  # jump to the restored live round
    st.session_state["confirm_withdraw"] = None
    for key in list(st.session_state.keys()):
        if key.startswith("score_"):
            del st.session_state[key]  # show the restored scores in the forms
    flash("success", f"Restored the backup from {item.get('saved_at', '?')} "
                     f"({item.get('summary', '')}).")


def save_to_past_weeks() -> None:
    if not is_editor():
        return
    archive_night()
    if st.session_state.get("archive_warning"):
        flash("error", st.session_state["archive_warning"])
    else:
        flash("success", f"Saved to Past weeks as {night_label({'date': night_date(), 'summary': ''}).rstrip(' ·')}.")


def render_backup_restore() -> None:
    with st.expander("🕘 Restore a backup"):
        where = ("the 'Backups' tab of your Google Sheet"
                 if history_backend() == "sheet" else "this server")
        st.caption(f"A backup is saved to {where} before players are removed, draws "
                   "are cleared, finals are unlocked, scores are changed, or the "
                   f"night is reset. The latest {MAX_BACKUPS} are kept.")
        if st.session_state.get("backup_warning"):
            st.warning(st.session_state["backup_warning"])
        items = list_backups()
        if not items:
            st.caption("No backups yet.")
            return
        labels = {i: f"{it['saved_at']} · {it['reason']} · {it['summary']}"
                  for i, it in enumerate(items[:25])}
        choice = st.selectbox("Backup", list(labels), format_func=labels.get,
                              key="restore_choice")
        sure = st.checkbox("Replace tonight with this backup", key="confirm_restore")
        st.button("♻️ Restore", disabled=not sure, width="stretch",
                  on_click=restore_backup, args=(items[choice],))


# --------------------------------------------------------------------------
# Past weeks archive (one saved copy per night, keyed by date)
# --------------------------------------------------------------------------


def night_date(data: dict | None = None) -> str:
    ma = (data or tonight()).get("match_assignments") or {}
    return ma.get("date") or today_str()


def archive_night() -> None:
    """Save tonight under its date in Past weeks (replaces a same-date save)."""
    data = tonight()
    if not data["match_assignments"]:
        return  # no draws, nothing to show later
    date = night_date(data)
    row = [date, _now().strftime("%Y-%m-%d %H:%M:%S"), _night_summary(data),
           json.dumps(data, sort_keys=True)]
    try:
        if history_backend() == "sheet":
            ws = _open_worksheet(NIGHTS_TAB, NIGHTS_COLUMNS)
            dates = ws.col_values(1)
            if date in dates[1:]:
                ws.update(range_name=f"A{dates.index(date) + 1}", values=[row])
            else:
                ws.append_row(row, value_input_option="RAW")
        else:
            items = []
            if NIGHTS_PATH.is_file():
                for line in NIGHTS_PATH.read_text(encoding="utf-8").splitlines():
                    try:
                        item = json.loads(line)
                    except ValueError:
                        continue
                    if item.get("date") != date:
                        items.append(item)
            items.append(dict(zip(NIGHTS_COLUMNS, row)))
            NIGHTS_PATH.parent.mkdir(parents=True, exist_ok=True)
            NIGHTS_PATH.write_text("\n".join(json.dumps(i) for i in items) + "\n",
                                   encoding="utf-8")
        st.session_state["archive_warning"] = None
    except Exception as exc:
        reason = str(exc) if isinstance(exc, HistoryError) else describe_sheet_error(exc)
        st.session_state["archive_warning"] = (
            f"Tonight couldn't be saved to Past weeks. {reason}")
    _list_nights_cached.clear()


@st.cache_data(ttl=300, show_spinner=False)
def _list_nights_cached(backend: str) -> list[dict]:
    if backend == "sheet":
        rows = _open_worksheet(NIGHTS_TAB, NIGHTS_COLUMNS).get_all_values()[1:]
        items = [dict(zip(NIGHTS_COLUMNS, r)) for r in rows if len(r) >= 4 and r[0]]
    elif NIGHTS_PATH.is_file():
        items = []
        for line in NIGHTS_PATH.read_text(encoding="utf-8").splitlines():
            try:
                items.append(json.loads(line))
            except ValueError:
                continue
    else:
        items = []
    return sorted(items, key=lambda i: i.get("date", ""), reverse=True)


def list_nights() -> list[dict]:
    try:
        return _list_nights_cached(history_backend())
    except Exception as exc:
        reason = str(exc) if isinstance(exc, HistoryError) else describe_sheet_error(exc)
        st.session_state["archive_warning"] = f"Past weeks couldn't be loaded. {reason}"
        return []


def night_label(item: dict) -> str:
    try:
        d = datetime.strptime(item["date"], "%Y-%m-%d")
        when = f"{d:%a} {d.day} {d:%b %Y}"
    except (KeyError, ValueError):
        when = item.get("date", "?")
    return f"{when} · {item.get('summary', '')}"


def render_past_weeks() -> None:
    """Read-only view of a saved night, for everyone."""
    items = list_nights()
    if st.session_state.get("archive_warning") and is_editor():
        st.warning(st.session_state["archive_warning"])
    if not items:
        st.info("No past nights saved yet. A night is saved here automatically "
                "once its finals scores are in.")
        return
    labels = {i: night_label(it) for i, it in enumerate(items)}
    choice = st.selectbox("Night", list(labels), format_func=labels.get,
                          key="past_choice")
    try:
        data = _restore_types(json.loads(items[choice]["state"]))
    except (ValueError, KeyError, TypeError) as exc:
        st.error(f"That night's saved data couldn't be read: {exc}")
        return
    with showing_night(data):
        top, fin, draws, board = st.tabs(["🏆 Top 4", "🥇 Finals", "🎯 Draws",
                                          "📊 Leaderboard"])
        with top:
            render_top4(archived=True)
        with fin:
            render_finals(editable=False, archived=True)
        with draws:
            render_matchmaking(None, editable=False, key_prefix="past_",
                               archived=True)
        with board:
            render_leaderboard()


# --------------------------------------------------------------------------
# Editor sign-in
# --------------------------------------------------------------------------


def _editor_passwords() -> dict[str, str]:
    try:
        editors = st.secrets.get("editors")
    except Exception:  # no secrets file
        return {}
    if not editors:
        return {}
    return {str(name): str(pw) for name, pw in dict(editors).items() if str(pw)}


def editing_locked_down() -> bool:
    return bool(_editor_passwords())


def is_editor() -> bool:
    if not editing_locked_down():
        return True
    name = st.session_state.get("editor_name")
    return name is not None and name in _editor_passwords()


def sign_in() -> None:
    """on_click callback for the sign-in button."""
    now = time.time()
    if now < st.session_state.get("sign_in_locked_until", 0):
        flash("error", "Too many wrong passwords. Wait a minute and try again.")
        return
    entered = str(st.session_state.get("sign_in_password", ""))
    st.session_state["sign_in_password"] = ""
    for name, pw in _editor_passwords().items():
        if hmac.compare_digest(entered.encode(), pw.encode()):
            st.session_state["editor_name"] = name
            st.session_state["sign_in_attempts"] = 0
            flash("success", f"Signed in as {name}. You can now edit tonight's night.")
            return
    attempts = st.session_state.get("sign_in_attempts", 0) + 1
    st.session_state["sign_in_attempts"] = attempts
    if attempts >= MAX_SIGN_IN_ATTEMPTS:
        st.session_state["sign_in_locked_until"] = now + SIGN_IN_LOCKOUT_SECONDS
        st.session_state["sign_in_attempts"] = 0
    flash("error", "That password isn't right.")


def sign_out() -> None:
    st.session_state["editor_name"] = None
    flash("info", "Signed out. You're now in view-only mode.")


def render_sign_in_box() -> None:
    if not editing_locked_down():
        st.warning("Anyone with the link can edit. Add an [editors] list in "
                   "Streamlit secrets to restrict editing.")
        return
    if is_editor():
        st.caption(f"✏️ Signed in as **{st.session_state['editor_name']}**")
        st.button("Sign out", on_click=sign_out, width="stretch")
        return
    with st.expander("🔑 Coordinator sign-in"):
        st.text_input("Password", type="password", key="sign_in_password")
        st.button("Sign in", on_click=sign_in, type="primary", width="stretch")


# --------------------------------------------------------------------------
# Session state
# --------------------------------------------------------------------------


def init_state() -> None:
    # Tonight's players / draws / finals are NOT here: they live in the shared
    # store (see tonight()) so every device sees the same night.
    defaults: dict[str, Any] = {
        "view_round": 1,
        "flash": None,               # (level, message) shown once after a rerun
        "blueprint_error": None,
        "history_error": None,
        "persist_error": None,
        "editor_name": None,
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def reset_tonight() -> None:
    if not is_editor():
        return
    backup_night("Before Reset Tonight's Database")
    archive_night()
    tonight().update(_blank_tonight())
    st.session_state["view_round"] = 1
    st.session_state["new_player_name"] = ""
    st.session_state["regulars_pick"] = []
    st.session_state["confirm_reset"] = False
    st.session_state["confirm_clear_draws"] = False
    # Drop any widget state tied to old players / draws.
    for key in list(st.session_state.keys()):
        if key.startswith(("score_", "del_")):
            del st.session_state[key]
    flash("success", "Tonight's database has been reset. Ready for next Monday.")


def draws_locked() -> bool:
    return bool(tonight()["match_assignments"])


def flash(level: str, message: str) -> None:
    st.session_state["flash"] = (level, message)


def show_flash() -> None:
    msg = st.session_state.get("flash")
    if msg:
        level, text = msg
        getattr(st, level, st.info)(text)
        st.session_state["flash"] = None


def player_by_id(pid: str) -> dict | None:
    return next((p for p in tonight()["players_list"] if p["id"] == pid), None)


def player_name(pid: str) -> str:
    p = player_by_id(pid)
    return p["name"] if p else "(removed player)"


# --------------------------------------------------------------------------
# Roster actions
# --------------------------------------------------------------------------


def _add_name(raw: Any) -> tuple[bool, str]:
    """Check a name in. Returns (added, message)."""
    name = " ".join(str(raw or "").split())  # trim + collapse inner spaces
    if not name:
        return False, "Type a name before pressing Add Player."
    if draws_locked():
        return False, ("Draws are locked. Clear the draws on the Matchmaking tab "
                       "before adding more players.")
    players = tonight()["players_list"]
    if any(p["name"].casefold() == name.casefold() for p in players):
        return False, (f"'{name}' is already checked in. Add a surname initial "
                       "to tell two players apart.")
    if len(players) >= MAX_PLAYERS:
        return False, f"The blueprint only covers up to {MAX_PLAYERS} players."
    players.append({"id": uuid.uuid4().hex, "name": name,
                    **{k: 0 for k in ROUND_KEYS.values()}, FINALS_KEY: 0})
    return True, name


def add_player() -> None:
    """on_click callback for the free-text Add Player button (new walk-ins)."""
    if not is_editor():
        return
    added, msg = _add_name(st.session_state.get("new_player_name", ""))
    if added:
        st.session_state["new_player_name"] = ""
        flash("success", f"Checked in {msg}.")
    else:
        flash("warning", msg)


def add_selected_regulars() -> None:
    """on_click callback: check in everyone picked in the previous-players list."""
    if not is_editor():
        return
    picked = list(st.session_state.get("regulars_pick") or [])
    if not picked:
        flash("warning", "Pick one or more names from the list first.")
        return
    added, problems = [], []
    for name in picked:
        ok, msg = _add_name(name)
        (added if ok else problems).append(msg)
    st.session_state["regulars_pick"] = []
    parts = []
    if added:
        parts.append(f"Checked in {len(added)}: " + ", ".join(added) + ".")
    if problems:
        parts.append(" ".join(dict.fromkeys(problems)))
    flash("warning" if problems else "success", " ".join(parts))


def remove_player(pid: str) -> None:
    if not is_editor():
        return
    if draws_locked():
        # Mid-night: ask for confirmation first (see render_withdraw_confirm).
        st.session_state["confirm_withdraw"] = pid
        return
    before = tonight()["players_list"]
    tonight()["players_list"] = [p for p in before if p["id"] != pid]


def withdraw_player(pid: str, blueprint: Blueprint | None) -> None:
    """on_click: player leaves mid-night. Keeps their points; redraws the rest."""
    st.session_state["confirm_withdraw"] = None
    if not is_editor():
        return
    p = player_by_id(pid)
    if p is None or p.get("left"):
        return
    remaining = len(active_players()) - 1
    if blueprint is None:
        flash("error", "The draw blueprint isn't loaded, so the rounds can't be redrawn.")
        return
    if remaining < MIN_PLAYERS:
        flash("error", f"Only {remaining} players would be left. The draws need at "
                       f"least {MIN_PLAYERS}, so {p['name']} wasn't removed.")
        return
    if remaining not in blueprint.draws or remaining in blueprint.problems:
        flash("error", f"The blueprint has no usable draw for {remaining} players, "
                       f"so {p['name']} wasn't removed.")
        return
    backup_night(f"Before {p['name']} left")
    p["left"] = True
    redrawn = redraw_remaining_rounds(blueprint)
    finals = tonight()["finals"]
    note = ""
    if finals is not None and not finals.get("scored"):
        lock_finals()
        note = " The finals have been rebuilt without them."
    elif finals is not None:
        note = " The finals results were already in, so they weren't changed."
    rounds_txt = (f"Round{'s' if len(redrawn) > 1 else ''} "
                  + ", ".join(map(str, redrawn)) + f" redrawn for {remaining} players."
                  if redrawn else "No rounds left to redraw.")
    flash("success", f"{p['name']} has left. Their points are kept. {rounds_txt}{note}")


# --------------------------------------------------------------------------
# Draw generation
# --------------------------------------------------------------------------


def generate_draws(blueprint: Blueprint) -> None:
    if not is_editor():
        return
    players = tonight()["players_list"]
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
    for r in BLUEPRINT_ROUNDS:
        rounds[r] = [{
            "court": cs.court,
            "match_type": cs.match_type,
            "slots": list(cs.slots),
            "player_ids": [slot_map[s] for s in cs.slots],
        } for cs in blueprint.draws[count][r]]
    for r in APP_DRAWN_ROUNDS:
        rounds[r] = draw_extra_round(blueprint.draws[count][BLUEPRINT_ROUNDS[0]],
                                     ids, rounds)

    tonight()["match_assignments"] = {
        "total_present": count,
        "slot_map": slot_map,
        "rounds": rounds,
        "draw_id": uuid.uuid4().hex[:8],
        "date": today_str(),
        "source": blueprint.source_name,
        "scored_rounds": [],
    }
    tonight()["finals"] = None
    st.session_state["view_round"] = 1
    zero_scores()
    try:
        record_attendance(today_str(), [p["name"] for p in players])
        flash("success", f"Draws generated for {count} players across Rounds 1-{ROUNDS[-1]}. "
                         "Tonight's attendance has been saved.")
    except HistoryError as exc:
        flash("warning", f"Draws generated for {count} players, but tonight's "
                         f"attendance could not be saved: {exc}")


def zero_scores(rounds: bool = True, finals: bool = True) -> None:
    for p in tonight()["players_list"]:
        if rounds:
            for k in ROUND_KEYS.values():
                p[k] = 0
        if finals:
            p[FINALS_KEY] = 0


def _pair(a: str, b: str) -> tuple[str, str]:
    return (a, b) if a < b else (b, a)


def _history_counts(played: dict[int, list[dict]]):
    """Partner / opponent / non-doubles counts from rounds already drawn."""
    partners: dict[tuple[str, str], int] = {}
    opponents: dict[tuple[str, str], int] = {}
    odd_courts: dict[str, int] = {}
    for courts in played.values():
        for c in courts:
            sides = court_sides(c["match_type"], c["player_ids"])
            for side in sides:
                for i, a in enumerate(side):
                    for b in side[i + 1:]:
                        partners[_pair(a, b)] = partners.get(_pair(a, b), 0) + 1
            if len(sides) == 2:
                for a in sides[0]:
                    for b in sides[1]:
                        opponents[_pair(a, b)] = opponents.get(_pair(a, b), 0) + 1
            if c["match_type"] != DOUBLES:
                for a in c["player_ids"]:
                    odd_courts[a] = odd_courts.get(a, 0) + 1
    return partners, opponents, odd_courts


def seat_by_slots(layouts: list[list[CourtSlot]], ids: list[str],
                  played: dict[int, list[dict]], restarts: int = 25) -> dict[int, str]:
    """Pick which player takes each slot number (1..len(ids)).

    The same slot map is used for every layout given, so a blueprint's own
    rotation is kept. The map is chosen to keep repeats with `played` low:
      3 points per repeated partner pairing,
      1 point per repeated opponent pairing,
      2 points per extra singles/Americans court for the same player.
    Random restarts + pairwise swaps; fast enough for 30 players.
    """
    partners, opponents, odd_courts = _history_counts(played)
    courts = [(cs.match_type, cs.slots) for layout in layouts for cs in layout]
    n = len(ids)

    def cost(order: list[str]) -> int:
        total = 0
        for mtype, slots in courts:
            group = [order[sl - 1] for sl in slots]
            sides = court_sides(mtype, group)
            for side in sides:
                for i, a in enumerate(side):
                    for b in side[i + 1:]:
                        total += 3 * partners.get(_pair(a, b), 0)
            if len(sides) == 2:
                for a in sides[0]:
                    for b in sides[1]:
                        total += opponents.get(_pair(a, b), 0)
            if mtype != DOUBLES:
                total += sum(2 * odd_courts.get(a, 0) for a in group)
        return total

    rng = random.Random(random.SystemRandom().random())
    best_order, best_cost = list(ids), None
    for _ in range(restarts if played else 1):
        order = list(ids)
        rng.shuffle(order)
        current = cost(order)
        improved = True
        while improved and current > 0:
            improved = False
            for i in range(n):
                for j in range(i + 1, n):
                    order[i], order[j] = order[j], order[i]
                    trial = cost(order)
                    if trial < current:
                        current, improved = trial, True
                    else:
                        order[i], order[j] = order[j], order[i]
        if best_cost is None or current < best_cost:
            best_order, best_cost = list(order), current
        if best_cost == 0:
            break
    return {slot: pid for slot, pid in enumerate(best_order, start=1)}


def courts_from_layout(layout: list[CourtSlot], slot_map: dict[int, str],
                       app_drawn: bool = False) -> list[dict]:
    return [{"court": cs.court, "match_type": cs.match_type, "slots": list(cs.slots),
             "player_ids": [slot_map[sl] for sl in cs.slots], "app_drawn": app_drawn}
            for cs in layout]


def draw_extra_round(layout: list[CourtSlot], ids: list[str],
                     played: dict[int, list[dict]]) -> list[dict]:
    """Draw a round the blueprint doesn't cover, avoiding repeats.

    Uses the court layout (courts, match types, players per court) of one
    blueprint round, with seats numbered in order, so any player can go
    anywhere; seat_by_slots then picks the seating with the fewest repeats.
    """
    seq, pos = [], 1
    for cs in layout:
        seq.append(CourtSlot(cs.court, cs.match_type,
                             tuple(range(pos, pos + len(cs.slots)))))
        pos += len(cs.slots)
    slot_map = seat_by_slots([seq], ids, played or {0: []})
    return courts_from_layout(seq, slot_map, app_drawn=True)


def active_players() -> list[dict]:
    return [p for p in tonight()["players_list"] if not p.get("left")]


def redraw_remaining_rounds(blueprint: Blueprint) -> list[int]:
    """Redraw every round without saved scores for the current active players.

    Blueprint rounds use the blueprint rows for the new headcount (so the
    doubles / Americans / singles mix follows the new count), seated to
    avoid repeats with rounds already played. Returns the rounds redrawn.
    """
    ma = tonight()["match_assignments"]
    ids = [p["id"] for p in active_players()]
    n = len(ids)
    scored = set(ma.get("scored_rounds", []))
    played = {r: ma["rounds"][r] for r in ROUNDS if r in scored and r in ma["rounds"]}
    todo_bp = [r for r in BLUEPRINT_ROUNDS if r not in scored]
    if todo_bp:
        slot_map = seat_by_slots([blueprint.draws[n][r] for r in todo_bp], ids, played)
        for r in todo_bp:
            ma["rounds"][r] = courts_from_layout(blueprint.draws[n][r], slot_map)
            played[r] = ma["rounds"][r]
    todo_extra = [r for r in APP_DRAWN_ROUNDS if r not in scored]
    for r in todo_extra:
        ma["rounds"][r] = draw_extra_round(blueprint.draws[n][BLUEPRINT_ROUNDS[0]],
                                           ids, played)
        played[r] = ma["rounds"][r]
    ma["total_present"] = n
    return todo_bp + todo_extra


def clear_draws() -> None:
    """on_click callback: drop the draws so the roster can be edited again."""
    if not is_editor():
        return
    st.session_state["confirm_clear_draws"] = False
    backup_night("Before clearing the draws")
    tonight()["players_list"] = [p for p in tonight()["players_list"]
                                 if not p.get("left")]
    tonight()["match_assignments"] = {}
    tonight()["finals"] = None
    zero_scores()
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


def americans_possible(points: list[int]) -> bool:
    """Can 3 players' Americans points come from GAMES_PER_COURT games?

    Each game is one player alone against the other two: if the lone player
    wins they get 1 point, if the pair wins they each get 1 point.
    """
    if len(points) != 3:
        return False
    outcomes = [(1, 0, 0), (0, 1, 0), (0, 0, 1), (0, 1, 1), (1, 0, 1), (1, 1, 0)]
    for games in itertools.combinations_with_replacement(outcomes, GAMES_PER_COURT):
        if [sum(g[i] for g in games) for i in range(3)] == list(points):
            return True
    return False


def score_groups(match_type: str, player_ids: list[str]) -> list[list[str]]:
    """Who shares one score box: one per side, but one per player in Americans."""
    if match_type == AMERICANS and len(player_ids) == 3:
        return [[pid] for pid in player_ids]
    return court_sides(match_type, player_ids)


def side_scores_md(match_type: str, player_ids: list[str], score_key: str) -> str:
    """'Score: 3 - 1' for a court, using the first player of each side."""
    if match_type == AMERICANS and len(player_ids) == 3:
        parts = []
        for pid in player_ids:
            p = player_by_id(pid)
            parts.append(f"{player_name(pid)} {int(p.get(score_key, 0) or 0) if p else 0}")
        return "\n\n🎾 **Points: " + " · ".join(parts) + "**"
    sides = court_sides(match_type, player_ids)
    if len(sides) != 2:
        return ""
    vals = []
    for side in sides:
        p = player_by_id(side[0]) if side else None
        vals.append(int(p.get(score_key, 0) or 0) if p else 0)
    return f"\n\n🎾 **Score: {vals[0]} – {vals[1]}**"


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
    for p in tonight()["players_list"]:
        scores = [int(p.get(ROUND_KEYS[r], 0) or 0) for r in ROUNDS]
        rows.append({"Player": p["name"], **{f"R{r}": s for r, s in zip(ROUNDS, scores)},
                     "Total Points": sum(scores), "_id": p["id"]})
    if not rows:
        return pd.DataFrame(columns=["Player", *[f"R{r}" for r in ROUNDS],
                                     "Total Points", "_id"])
    df = pd.DataFrame(rows)
    df["_name_key"] = df["Player"].str.casefold()
    df = df.sort_values(["Total Points", "_name_key"], ascending=[False, True],
                        kind="mergesort").drop(columns="_name_key")
    df.index = pd.RangeIndex(start=1, stop=len(df) + 1, name="Rank")
    return df


# --------------------------------------------------------------------------
# Cascade finals
# --------------------------------------------------------------------------


def build_finals(board: pd.DataFrame) -> list[dict]:
    """Group the ranked players into courts of 4, handling the remainder."""
    ranked = [(int(rank), row["Player"], row["_id"]) for rank, row in board.iterrows()]
    courts = []
    for court_no, start in enumerate(range(0, len(ranked), 4), start=1):
        group = ranked[start:start + 4]
        size = len(group)
        if size == 4:
            label = "Championship Match - Doubles Final" if court_no == 1 else "Doubles"
            mtype = DOUBLES
            # Best & worst of the four vs the middle two (1 & 4 vs 2 & 3), so
            # the top two are never partners, nor 3rd and 4th.
            group = [group[0], group[3], group[1], group[2]]
        elif size == 3:
            label, mtype = "Americans Format", AMERICANS
        elif size == 2:
            label, mtype = "Singles Match", SINGLES
        else:
            label, mtype = "Bye / Rest Slot", BYE
        courts.append({"court": court_no, "label": label, "match_type": mtype,
                       "players": group,                      # [(rank, name, id)]
                       "player_ids": [pid for _r, _n, pid in group]})
    return courts


def final_placings(finals: dict) -> pd.DataFrame:
    """Overall finishing order after the finals.

    Courts finish in cascade order (Court 1 = places 1-4, Court 2 = 5-8 ...).
    On each court, players are ordered by finals games won, then by their
    pre-finals leaderboard rank (so the winning pair lists its higher-ranked
    player first).
    """
    rows = []
    for c in finals["courts"]:
        on_court = []
        for rank, name, pid in c["players"]:
            p = player_by_id(pid)
            games = int(p.get(FINALS_KEY, 0) or 0) if p else 0
            total = sum(int(p.get(ROUND_KEYS[r], 0) or 0) for r in ROUNDS) if p else 0
            on_court.append((-games, rank, name, games, total, c["court"]))
        for _neg, rank, name, games, total, court in sorted(on_court):
            rows.append({"Player": name, "Finals Court": court,
                         "Finals Games": games if c["match_type"] != BYE else None,
                         "Pre-finals Rank": rank, "Rounds Total": total,
                         "Total Score": total + games})
    df = pd.DataFrame(rows)
    df["Finals Games"] = df["Finals Games"].astype("Int64")  # blank for a bye
    df.index = pd.RangeIndex(start=1, stop=len(df) + 1, name="Place")
    return df


# --------------------------------------------------------------------------
# UI: sidebar
# --------------------------------------------------------------------------


def render_viewer_sidebar() -> None:
    with st.sidebar:
        st.header("🎾 Tonight")
        players = tonight()["players_list"]
        with st.container(border=True):
            st.metric("Playing tonight", len(active_players()))
            for i, p in enumerate(players, start=1):
                st.markdown(f"{i}. ~~{p['name']}~~ *(left)*" if p.get("left")
                            else f"{i}. {p['name']}")
        st.caption("👀 View only. This page refreshes every "
                   f"{VIEW_REFRESH_SECONDS} seconds.")
        render_sign_in_box()


def cancel_withdraw() -> None:
    st.session_state["confirm_withdraw"] = None


def render_withdraw_confirm(blueprint: Blueprint | None) -> None:
    pid = st.session_state.get("confirm_withdraw")
    p = player_by_id(pid) if pid else None
    if p is None or p.get("left") or not draws_locked():
        return
    ma = tonight()["match_assignments"]
    todo = [r for r in ROUNDS if r not in ma.get("scored_rounds", [])]
    remaining = len(active_players()) - 1
    with st.container(border=True):
        st.warning(f"**{p['name']} is leaving?** Their points so far are kept. "
                   + (f"Round {', '.join(map(str, todo))} will be redrawn for "
                      f"{remaining} players." if todo else
                      "All rounds are scored, so no rounds change.")
                   + (" The finals will be rebuilt without them."
                      if tonight()["finals"] is not None
                      and not tonight()["finals"].get("scored") else ""))
        yes, no = st.columns(2)
        yes.button("Yes, remove", type="primary", width="stretch",
                   on_click=withdraw_player, args=(pid, blueprint))
        no.button("Cancel", width="stretch", on_click=cancel_withdraw)


def render_sidebar(blueprint: Blueprint | None) -> None:
    with st.sidebar:
        render_sign_in_box()
        st.header("🚪 Door Terminal")

        history = read_history()
        checked_in = {p["name"].casefold() for p in tonight()["players_list"]}
        regulars = [r for r in previous_players(history, today_str())
                    if r["name"].casefold() not in checked_in]
        labels = {r["name"]: regular_label(r) for r in regulars}
        # Drop picks that are no longer offered (e.g. just checked in).
        if "regulars_pick" in st.session_state:
            st.session_state["regulars_pick"] = [
                n for n in st.session_state["regulars_pick"] if n in labels]

        with st.container(border=True):
            st.markdown("**Previous players**")
            st.multiselect(
                "Pick everyone who's here", options=list(labels),
                format_func=lambda n: labels.get(n, n), key="regulars_pick",
                placeholder=("Tap to choose names" if labels
                             else "No previous players yet"),
                disabled=draws_locked() or not labels,
                help="Last week's players are listed first, then by how many "
                     "nights they've played.")
            st.button("➕ Add Selected", on_click=add_selected_regulars,
                      width="stretch", disabled=draws_locked() or not labels)

        with st.container(border=True):
            st.markdown("**New walk-in**")
            st.text_input("Walk-in player's name", key="new_player_name",
                          placeholder="e.g. Sam K", disabled=draws_locked())
            st.button("➕ Add Player", on_click=add_player, type="primary",
                      width="stretch", disabled=draws_locked())
            if draws_locked():
                st.caption("Roster is locked while draws are active.")

        players = tonight()["players_list"]
        with st.container(border=True):
            st.metric("Playing tonight", len(active_players()))
            if not players:
                st.caption("No players yet.")
            render_withdraw_confirm(blueprint)
            for i, p in enumerate(players, start=1):
                name_col, btn_col = st.columns([5, 1], vertical_alignment="center")
                if p.get("left"):
                    name_col.markdown(f"{i}. ~~{p['name']}~~ *(left)*")
                    continue
                name_col.markdown(f"{i}. {p['name']}")
                btn_col.button("❌", key=f"del_{p['id']}",
                               help=(f"{p['name']} is leaving early" if draws_locked()
                                     else f"Remove {p['name']}"),
                               on_click=remove_player, args=(p["id"],))
            if draws_locked():
                st.caption("❌ during the night = player has left. Their points "
                           "stay; the rounds not yet scored are redrawn.")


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

        with st.expander("🗂️ Attendance history"):
            nights = history["date"].nunique()
            people = history["name"].str.casefold().nunique()
            if _sheet_settings() and gspread is None:
                st.error("Google Sheet secrets are set, but the gspread package "
                         "isn't installed. Add 'gspread' and 'google-auth' to "
                         "requirements.txt and redeploy.")
            if history_backend() == "sheet":
                st.caption(f"Saved in your Google Sheet · {nights} nights, "
                           f"{people} players.")
            else:
                st.caption(f"Saved on this server only · {nights} nights, {people} "
                           "players. Streamlit Cloud wipes this when the app "
                           "restarts, so download a backup after each night.")
            if st.session_state.get("history_error"):
                st.error(st.session_state["history_error"])
            st.download_button(
                "⬇️ Download history (CSV)",
                data=history.to_csv(index=False).encode("utf-8"),
                file_name=f"attendance_history_{today_str()}.csv",
                mime="text/csv", width="stretch", disabled=history.empty)
            st.file_uploader("Restore / merge a history CSV", type=["csv"],
                             key="history_upload", on_change=restore_history_upload)

        st.divider()
        with st.container(border=True):
            st.subheader("⚙️ Admin")
            confirm = st.checkbox("I want to wipe tonight's players, draws and scores",
                                  key="confirm_reset")
            st.button("🗑️ Reset Tonight's Database", disabled=not confirm,
                      width="stretch", on_click=reset_tonight)
            render_backup_restore()
            st.button("📅 Save tonight to Past weeks now", width="stretch",
                      on_click=save_to_past_weeks,
                      disabled=not tonight()["match_assignments"],
                      help="Happens automatically when finals scores are saved "
                           "and before a reset.")


# --------------------------------------------------------------------------
# UI: tab 1 - matchmaking
# --------------------------------------------------------------------------


def render_matchmaking(blueprint: Blueprint | None, editable: bool,
                       key_prefix: str = "", archived: bool = False) -> None:
    count = len(tonight()["players_list"])
    ma = tonight()["match_assignments"]
    vr_key = f"{key_prefix}view_round"

    if not editable:
        if not ma and archived:
            st.info("No draws were saved for this night.")
            return
        if not ma:
            st.info(f"The draws haven't been made yet · {count} players checked in. "
                    "This page updates automatically.")
            return
    else:
        render_draw_controls(blueprint, count)
        if not ma:
            st.info("Check players in from the sidebar, then generate the draws.")
            return
        with st.expander("🔓 Clear draws (to change the roster)"):
            st.caption(f"This removes the current draws and all Round 1-{ROUNDS[-1]} "
                       "and finals scores.")
            sure = st.checkbox("Yes, clear the draws and scores",
                               key="confirm_clear_draws")
            st.button("Clear draws", disabled=not sure, on_click=clear_draws)

    if st.session_state.get(vr_key) not in ma["rounds"]:
        st.session_state[vr_key] = min(ma["rounds"])
    if not archived:
        st.caption(progress_caption())
    st.selectbox("Round to view", ROUNDS, key=vr_key,
                 format_func=lambda r: f"Round {r}")
    rnd = st.session_state[vr_key]
    courts = ma["rounds"][rnd]
    scored = rnd in ma.get("scored_rounds", [])

    st.subheader(f"Round {rnd} - {ma['total_present']} players")
    if rnd in APP_DRAWN_ROUNDS:
        st.caption(f"Round {rnd} isn't in the blueprint, so the app drew it: same "
                   "courts as Round 1, seated to avoid repeat partners and "
                   "opponents from earlier rounds.")
    with st.container():
        cards = []
        for c in courts:
            names = [player_name(pid) for pid in c["player_ids"]]
            icon = TYPE_ICON.get(c["match_type"], "🎾")
            body = versus_line(c["match_type"], names)
            if scored:
                body += side_scores_md(c["match_type"], c["player_ids"], ROUND_KEYS[rnd])
            cards.append((f"Court {c['court']}",
                          f"{icon} {c['match_type'] or 'Match'}", body))
        court_grid(cards)

        on_court = {pid for c in courts for pid in c["player_ids"]}
        resting = [p["name"] for p in active_players() if p["id"] not in on_court]
        if resting:
            st.info("💤 Resting this round: " + ", ".join(resting))
        gone = [p["name"] for p in tonight()["players_list"]
                if p.get("left") and p["id"] not in on_court]
        if gone:
            st.caption("👋 Left early: " + ", ".join(gone))

    if editable:
        render_score_form(f"Round {rnd}", courts, ROUND_KEYS[rnd],
                          f"{ma['draw_id']}_{rnd}",
                          on_save=lambda: mark_round_scored(rnd))


def mark_round_scored(rnd: int) -> None:
    ma = tonight()["match_assignments"]
    if ma and rnd not in ma.setdefault("scored_rounds", []):
        ma["scored_rounds"].append(rnd)
    # Last regular round in: build the finals straight away.
    if live_stage() == "finals" and tonight()["finals"] is None and len(tonight()["players_list"]) >= 2:
        lock_finals()


def live_stage() -> int | str | None:
    """The round being played now, "finals" once all rounds are in, or None."""
    ma = tonight()["match_assignments"]
    if not ma:
        return None
    scored = set(ma.get("scored_rounds", []))
    for r in ROUNDS:
        if r not in scored:
            return r
    finals = tonight()["finals"]
    return "top4" if finals and finals.get("scored") else "finals"


def follow_live_stage() -> None:
    """Jump this screen to the live round / finals whenever play moves on.

    Runs before the tabs and round picker are drawn. A person can still
    pick an earlier round; they're only moved when the live stage changes.
    """
    stage = live_stage()
    if stage == st.session_state.get("seen_stage"):
        return
    st.session_state["seen_stage"] = stage
    if isinstance(stage, int):
        st.session_state["view_round"] = stage
        st.session_state["main_tab"] = TAB_DRAWS
    elif stage == "finals":
        st.session_state["main_tab"] = TAB_FINALS
    elif stage == "top4":
        st.session_state["main_tab"] = TAB_TOP4


def progress_caption() -> str:
    ma = tonight()["match_assignments"] or {}
    done = sorted(ma.get("scored_rounds", []))
    stage = live_stage()
    now = ("🏁 All rounds done, finals next" if stage == "finals"
           else "🏆 Finals done - see the Top 4 tab" if stage == "top4"
           else f"🎾 Now playing: Round {stage}")
    done_txt = f"✓ Scores in: Round {', '.join(map(str, done))}" if done else ""
    return " · ".join(t for t in (now, done_txt) if t)


def render_draw_controls(blueprint: Blueprint | None, count: int) -> None:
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


def court_sides(match_type: str, player_ids: list[str]) -> list[list[str]]:
    """Split a court's players into the two competing sides."""
    if match_type == DOUBLES and len(player_ids) == 4:
        return [player_ids[:2], player_ids[2:]]
    if match_type in (AMERICANS, SINGLES) and len(player_ids) in (2, 3):
        return [player_ids[:1], player_ids[1:]]
    return [player_ids]  # bye / unexpected shape: one group


def render_score_form(title: str, courts: list[dict], score_key: str,
                      form_id: str, on_save: Any = None) -> None:
    """Score entry. Each court plays GAMES_PER_COURT games.

    Doubles / Singles: one 0-4 box per side (partners share it); the two
    sides should add up to GAMES_PER_COURT.
    Americans: one 0-4 box per player. Each game one player is alone against
    the other two; a lone winner gets 1 point, a winning pair gets 1 point
    each. So the court's points total between 4 and 8, and the app checks the
    three numbers could really happen.
    """
    st.subheader(f"📝 {title} scores")
    st.caption(f"Doubles & Singles: games won by each side (0-{GAMES_PER_COURT}, "
               f"both sides add up to {GAMES_PER_COURT}). Americans: points for "
               f"each player (0-{GAMES_PER_COURT}) - a lone winner gets 1 point, "
               "a winning pair gets 1 point each.")
    # (court label, match type, [score group player ids, ...]) as on the cards.
    entries: list[tuple[str, str, list[list[str]]]] = [
        (str(c["court"]), c["match_type"], score_groups(c["match_type"], c["player_ids"]))
        for c in courts
    ]
    placed = {pid for c in courts for pid in c["player_ids"]}
    resting = [p["id"] for p in tonight()["players_list"] if p["id"] not in placed]
    resting_shown = [pid for pid in resting if not (player_by_id(pid) or {}).get("left")]

    def side_key(court: str, side_no: int) -> str:
        return f"score_{form_id}_{court}_{side_no}"

    def side_label(side: list[str]) -> str:
        return " & ".join(player_name(pid) for pid in side)

    with st.form(key=f"score_form_{form_id}", border=True):
        for court, mtype, sides in entries:
            with st.container(border=True):
                cols = st.columns([1] + [4] * len(sides), vertical_alignment="bottom")
                cols[0].markdown(f"**Ct {court}**"
                                 + ("  \n*Americans*" if mtype == AMERICANS else ""))
                for side_no, side in enumerate(sides):
                    first = player_by_id(side[0]) if side else None
                    current = int(first.get(score_key, 0) or 0) if first else 0
                    with cols[side_no + 1]:
                        st.number_input(side_label(side), min_value=0,
                                        max_value=GAMES_PER_COURT, step=1,
                                        value=min(current, GAMES_PER_COURT),
                                        key=side_key(court, side_no))
        if resting_shown:
            st.caption("Resting this round (no score): "
                       + ", ".join(player_name(pid) for pid in resting_shown))
        saved = st.form_submit_button(f"💾 Save {title} Scores", type="primary",
                                      width="stretch")

    if saved:
        ma = tonight()["match_assignments"] or {}
        round_no = next((r for r, k in ROUND_KEYS.items() if k == score_key), None)
        already = (round_no in ma.get("scored_rounds", []) if round_no is not None
                   else bool((tonight()["finals"] or {}).get("scored")))
        if already:
            backup_night(f"Before changing the {title} scores")
        mismatched: list[str] = []
        for court, mtype, sides in entries:
            values = []
            for side_no, side in enumerate(sides):
                raw = st.session_state.get(side_key(court, side_no), 0)
                try:
                    games = min(max(0, int(raw or 0)), GAMES_PER_COURT)
                except (TypeError, ValueError):
                    games = 0
                values.append(games)
                for pid in side:
                    p = player_by_id(pid)
                    if p is not None:
                        p[score_key] = games
            if mtype == AMERICANS and len(sides) == 3:
                if not americans_possible(values):
                    mismatched.append(f"Court {court} Americans "
                                      f"({'-'.join(map(str, values))})")
            elif len(sides) == 2 and sum(values) != GAMES_PER_COURT:
                mismatched.append(f"Court {court} ({values[0]}-{values[1]})")
        for pid in resting:
            p = player_by_id(pid)
            if p is not None:
                p[score_key] = 0

        finals_before = tonight()["finals"] is not None
        stage_before = live_stage()
        if on_save is not None:
            on_save()
        stage = live_stage()
        if mismatched:
            flash("warning", f"{title} scores saved, but these courts don't add up "
                             f"over {GAMES_PER_COURT} games: " + ", ".join(mismatched)
                             + ". Check and re-save if that's a typo.")
        elif score_key != FINALS_KEY and finals_before:
            flash("warning", f"{title} scores saved. The finals were locked "
                             "before this change - unlock and re-lock them on the "
                             "Finals tab if the finals courts should change.")
        elif score_key != FINALS_KEY and stage == "finals" and stage != stage_before:
            flash("success", f"{title} scores saved. All rounds are in, so the "
                             "finals have been drawn from the leaderboard.")
        elif score_key != FINALS_KEY and isinstance(stage, int) and stage != stage_before:
            flash("success", f"{title} scores saved. Now showing Round {stage}.")
        else:
            flash("success", f"{title} scores saved.")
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
        shown = board.copy()
        left_ids = {p["id"] for p in tonight()["players_list"] if p.get("left")}
        shown.loc[shown["_id"].isin(left_ids), "Player"] += " (left)"
        st.dataframe(
            shown.drop(columns="_id"),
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


def lock_finals() -> pd.DataFrame:
    """Snapshot the leaderboard and build the cascade finals courts."""
    board = build_leaderboard()
    zero_scores(rounds=False, finals=True)
    active_ids = {p["id"] for p in active_players()}
    in_finals = board[board["_id"].isin(active_ids)].copy()
    in_finals.index = pd.RangeIndex(start=1, stop=len(in_finals) + 1, name="Rank")
    tonight()["finals"] = {"courts": build_finals(in_finals),
                           "id": uuid.uuid4().hex[:8], "scored": False}
    return board


def _mark_finals_scored() -> None:
    if tonight()["finals"] is not None:
        tonight()["finals"]["scored"] = True
        archive_night()


def render_finals(editable: bool, archived: bool = False) -> None:
    players = tonight()["players_list"]
    finals = tonight()["finals"]

    with st.container(border=True):
        st.subheader("🥇 Cascade Finals")
        if finals is None and not editable:
            st.info("No finals were played this night." if archived else
                    "The finals haven't been set yet. This page updates automatically.")
            return
        if finals is None:
            st.caption("Check the leaderboard first. Locking takes a snapshot of the "
                       "current rankings and builds the finals courts from it.")
            if not draws_locked():
                st.info(f"Generate and play Rounds 1-{ROUNDS[-1]} before the finals.")
            disabled = len(players) < 2
            if st.button("🔒 Lock Leaderboard & Build Finals", type="primary",
                         disabled=disabled, width="stretch"):
                board = lock_finals()
                if board["Total Points"].sum() == 0:
                    flash("warning", "Finals locked, but no scores have been saved yet.")
                st.rerun()
            return

        if editable:
            st.caption("Unlocking throws away any finals scores entered so far.")
            if st.button("🔓 Unlock finals (re-check leaderboard)"):
                backup_night("Before unlocking the finals")
                tonight()["finals"] = None
                zero_scores(rounds=False, finals=True)
                st.rerun()

    cards = []
    for c in finals["courts"]:
        names = [f"#{rank} {name}" for rank, name, _pid in c["players"]]
        icon = TYPE_ICON.get(c["match_type"], "🎾")
        body = versus_line(c["match_type"], names)
        if finals.get("scored"):
            body += side_scores_md(c["match_type"], c["player_ids"], FINALS_KEY)
        cards.append((f"Court {c['court']} - {c['label']}",
                      f"{icon} {c['match_type']}", body))
    court_grid(cards)

    if editable:
        playable = [c for c in finals["courts"] if c["match_type"] != BYE]
        render_score_form("Finals", playable, FINALS_KEY, f"finals_{finals['id']}",
                          on_save=_mark_finals_scored)

    if not finals.get("scored"):
        st.info("Save the finals scores to reveal the Top 4." if editable
                else "The Top 4 appears on the 🏆 Top 4 tab once the finals "
                     "results are in.")
    else:
        st.success("Finals results are in - see the 🏆 Top 4 tab.")


def render_top4(archived: bool = False) -> None:
    """Top 4 podium + full final placings (needs saved finals scores)."""
    finals = tonight()["finals"]
    if not finals or not finals.get("scored"):
        st.info("No finals results were saved for this night." if archived else
                "The Top 4 appears here once the finals scores are in. "
                "This page updates automatically.")
        return
    placings = final_placings(finals)
    with st.container(border=True):
        st.subheader("🏆 Top 4" if archived else "🏆 Tonight's Top 4")
        medals = ["🥇", "🥈", "🥉", "🏅"]
        cols = st.columns(4)
        for col, (place, row), medal in zip(cols, placings.head(4).iterrows(), medals):
            with col:
                with st.container(border=True):
                    st.markdown(f"### {medal} {place}")
                    st.markdown(f"**{row['Player']}**")
                    st.caption(f"Finals games: {row['Finals Games']} · "
                               f"Pre-finals rank #{row['Pre-finals Rank']}")
        st.caption("Top 4 = the Championship court, ordered by finals games won; "
                   "partners on the same score are split by pre-finals rank.")

    with st.expander("📋 Full final placings"):
        st.caption("Total Score = points from Rounds 1-5 plus finals points.")
        st.dataframe(placings[["Player", "Total Score"]], width="stretch",
                     height=min(38 * (len(placings) + 1) + 4, 1200))


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="🎾", layout="wide",
                       initial_sidebar_state="expanded")
    init_state()

    store = _shared_store()
    editable = is_editor()

    st.title(f"🎾 {APP_TITLE}")
    show_flash()
    if store.get("load_error") and editable:
        st.warning(store["load_error"])
    if st.session_state.get("backup_warning") and editable:
        st.warning(st.session_state["backup_warning"])
    if st.session_state.get("persist_error") and editable:
        st.warning(st.session_state["persist_error"])

    if editable:
        blueprint = get_blueprint()
        render_sidebar(blueprint)
        render_tabs(blueprint, editable=True)
        persist_tonight_if_changed()
    else:
        render_viewer_sidebar()
        render_live_view()


TAB_DRAWS = "🎯 Draws"
TAB_BOARD = "📊 Live Leaderboard"
TAB_FINALS = "🥇 Finals"
TAB_TOP4 = "🏆 Top 4"
TAB_PAST = "📅 Past weeks"


def render_tabs(blueprint: Blueprint | None, editable: bool) -> None:
    follow_live_stage()
    tab_draw, tab_board, tab_finals, tab_top4, tab_past = st.tabs(
        [TAB_DRAWS, TAB_BOARD, TAB_FINALS, TAB_TOP4, TAB_PAST], key="main_tab",
        on_change="rerun")
    with tab_draw:
        render_matchmaking(blueprint, editable)
    with tab_board:
        render_leaderboard()
    with tab_finals:
        render_finals(editable)
    with tab_top4:
        render_top4()
    with tab_past:
        render_past_weeks()


@st.fragment(run_every=VIEW_REFRESH_SECONDS)
def render_live_view() -> None:
    """Viewer screen; re-runs on its own so scores appear without a refresh."""
    render_tabs(None, editable=False)


if __name__ == "__main__":
    main()

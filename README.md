# 🎾 Monday Night Social Tennis

A Streamlit app for running a social tennis night from an iPad at the club door. It handles check-in, round-by-round draws, scoring, a live leaderboard, cascade finals and the night's Top 4. Everyone with the link can follow along on their phone, but only signed-in organisers can make changes.

## What it does

A night has five regular rounds followed by a finals round:

1. **Check in** players at the door. You can pick regulars from previous weeks or add walk-ins.
2. **Generate the draws.** Rounds 1 to 4 come from the blueprint spreadsheet for tonight's headcount (4 to 30 players). The app draws Round 5 itself and tries to avoid repeat partners and opponents.
3. **Enter scores** after each round. Every screen then moves on to the next round.
4. **Finals.** After Round 5, the app builds the cascade finals from the leaderboard.
5. **Top 4.** Once the finals scores are saved, every screen switches to the Top 4 podium. The night is also saved to Past weeks.

## Features

| Tab | What's on it |
|---|---|
| 🎯 Draws | Court cards for each round (Doubles, Americans or Singles) and score entry. |
| 📊 Live Leaderboard | Points for R1 to R5 and the total (max 20), ranked by total then name. |
| 🥇 Finals | Cascade finals courts and finals score entry. |
| 🏆 Top 4 | Tonight's podium, plus the full final placings with each player's total score for the night. |
| 📅 Past weeks | Every saved night by date: Top 4, finals, draws and leaderboard. Read-only for everyone. |

**Scoring.** Each court plays 4 games and every player serves one.

- **Doubles and Singles:** each side scores 0 to 4, and the two sides should add up to 4. Partners share their side's games.
- **Americans (3 players):** in each game one player is alone against the pair. If the lone player wins, they get 1 point. If the pair wins, each of them gets 1 point. Each player scores 0 to 4, so a court's total is between 4 and 8.
- **Warnings:** if a court's numbers can't be right, the app shows a warning but still saves the scores.

**Finals.** Ranks 1 to 4 play the Championship court, ranks 5 to 8 play Court 2, and so on down. Every court of four is 1st & 4th vs 2nd & 3rd, so the top two are never partners. If three players are left over they play Americans, two play Singles, and one has a bye.

**Organiser tools**

- **Players leaving early:** remove a player during the night. They keep their points, and every round not yet scored is redrawn for the new headcount.
- **Automatic backups:** the whole night is backed up before any risky change, and any backup can be restored from the sidebar.
- **Past weeks:** nights are archived by date automatically when the finals are saved, or by hand from Admin.
- **Attendance history:** feeds the "previous players" picker. Last week's players are listed first, then the most frequent.

**Sharing.** All devices see the same night. View-only screens refresh every 15 seconds.

## Files

| File | Purpose |
|---|---|
| `app.py` | The whole app. |
| `requirements.txt` | Python dependencies. |
| `draw_blueprints_4_to_30.xlsx` | Draw blueprint for Rounds 1 to 4, for 4 to 30 players. Keep it next to `app.py`. |
| `Dockerfile` | Optional container build. |

### Blueprint spreadsheet

The spreadsheet has one row per court, per round, per headcount:

| Total Present | Round | Court | Match Type | Slot 1 | Slot 2 | Slot 3 | Slot 4 |
|---|---|---|---|---|---|---|---|
| 8 | 1 | Court 1 | Doubles | 1 | 2 | 3 | 4 |

- **Doubles:** slots 1+2 vs 3+4.
- **Americans:** slot 1 is alone against slots 2+3.
- **Singles:** slot 1 vs slot 2.
- **Header names:** matched loosely, so small differences in spelling or spacing are fine.
- **Missing file:** if the file can't be found, organisers can upload it from the sidebar.

## Deploy on Streamlit Community Cloud

1. Push `app.py`, `requirements.txt` and `draw_blueprints_4_to_30.xlsx` to a GitHub repository.
2. Go to [share.streamlit.io](https://share.streamlit.io), click **Create app**, and choose the repository, branch and `app.py`.
3. Under **Advanced settings → Secrets**, paste your secrets (see below), then deploy.
4. Share the app link. Anyone who opens it can watch, and organisers sign in from the sidebar to edit.

To update the app, push a new `app.py` to GitHub and Streamlit redeploys it automatically.

### Secrets

Add these in the Streamlit Cloud secrets box, or in `.streamlit/secrets.toml` when running locally. **Never commit real secrets to GitHub.**

```toml
# Organisers who can edit, one line per person: Name = "password"
# Leave this table out and everyone can edit (the app shows a warning).
[editors]
Organiser1 = "change-me-long-password"
Organiser2 = "another-long-password"

# Google Sheet that stores attendance, tonight's state, backups and past nights
history_sheet_url = "https://docs.google.com/spreadsheets/d/YOUR_SHEET_ID/edit"

# Google Cloud service account key (copy the fields from the downloaded JSON key)
[gcp_service_account]
type = "service_account"
project_id = "your-project-id"
private_key_id = "xxxxxxxxxxxxxxxx"
private_key = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n"
client_email = "your-service-account@your-project-id.iam.gserviceaccount.com"
client_id = "000000000000000000000"
auth_uri = "https://accounts.google.com/o/oauth2/auth"
token_uri = "https://oauth2.googleapis.com/token"
auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
client_x509_cert_url = "https://www.googleapis.com/robot/v1/metadata/x509/your-service-account%40your-project-id.iam.gserviceaccount.com"
```

### Google Sheet setup

1. In Google Cloud, create a project and enable the **Google Sheets API** and the **Google Drive API**.
2. Create a service account and download a JSON key. Copy its fields into `[gcp_service_account]` above.
3. Create a Google Sheet and **share it with the service account's email as an Editor**.
4. Put the sheet's link in `history_sheet_url`.

The app creates these tabs itself:

| Tab | Holds |
|---|---|
| `Attendance` | One `date, name` row per player per night |
| `Tonight` | The current night's state, as JSON in cell A1 |
| `Backups` | Whole-night snapshots taken before risky changes (latest 50 kept) |
| `Nights` | One archived night per date, shown on Past weeks |

If something is wrong (sheet not shared, API turned off, bad link or key), organisers see a plain-English message saying what to fix.

> **Without a Google Sheet**, the app keeps everything in local files next to `app.py`: `attendance_history.csv`, `tonight_state.json`, `night_backups.jsonl` and `nights_archive.jsonl`. These are wiped whenever Streamlit Cloud restarts the app, so use the Google Sheet for anything you want to keep.

## Run locally

You need Python 3.10 or newer.

```bash
pip install -r requirements.txt
streamlit run app.py
```

Then open http://localhost:8501.

## Run with Docker

```bash
docker build -t tennis-monday .
docker run -p 8501:8501 \
  -v "$PWD/.streamlit/secrets.toml:/app/.streamlit/secrets.toml:ro" \
  tennis-monday
```

The image copies `app.py` and the blueprint spreadsheet, so both must be in the folder when you build.

### Optional environment variables

| Variable | Default | Purpose |
|---|---|---|
| `APP_TIMEZONE` | `Australia/Sydney` | Time zone for night dates |
| `DRAW_BLUEPRINT_PATH` | next to `app.py` | Location of the blueprint spreadsheet |
| `ATTENDANCE_HISTORY_PATH` | `attendance_history.csv` | Local attendance file (when no Google Sheet) |
| `TONIGHT_STATE_PATH` | `tonight_state.json` | Local copy of tonight's state |
| `NIGHT_BACKUP_PATH` | `night_backups.jsonl` | Local backups |
| `NIGHTS_ARCHIVE_PATH` | `nights_archive.jsonl` | Local Past weeks archive |

## How to use it on the night

See the **Quick Reference** guide (`docs/Tennis-App-Quick-Reference.pdf`) for step-by-step instructions for organisers and players.

---
name: dcs-loop-check
description: Cross-check a Yokogawa CENTUM VP (or similar DCS) I/O list against JB/field wiring and the instrument list, and produce an Excel issue report. Use this skill whenever the user wants to check, audit, verify or reconcile DCS tags, loops, I/O addresses (%Z...), FCS/node/slot/channel assignments, IOM cards, junction boxes, terminal blocks, cable schedules or transmitter ranges — e.g. "ตรวจ tag DCS", "loop check", "หา tag ซ้ำ", "ช่องว่างใน card", "spare channel", "range ไม่ตรง", commissioning or pre-shutdown I/O checks — even if they do not say "loop check".
---

# DCS loop / tag check

Find mistakes between three documents that should agree but are maintained separately:

1. **I/O list** – what the DCS thinks is connected (tag → FCS, `%Z` address, card, range).
2. **Wiring / JB list** – what is physically landed (tag → JB, terminal, cable, pair).
3. **Instrument list** – what the field device is ranged to (tag → range, unit), e.g. the calibration register.

Errors here cause real trouble at commissioning and during troubleshooting: two tags on one channel,
an AO tag on an AI card, a transmitter ranged 0–10 bar while the DCS block says 0–16 bar. The script
does the bookkeeping; your job is to get the inputs right and explain what the findings mean.

## Workflow

1. **Collect inputs.** Ask for the I/O list (required) and, if available, the wiring/JB list and the
   instrument list. CSV or XLSX. If the user only has one document, run with what exists — every check
   that needs a missing file is skipped. Read `references/input-format.md` when you need the column
   rules or have to explain to the user how to export from CENTUM VP.
2. **Look before running.** Open each file and look at the header row and a few data rows. Confirm
   which columns hold the tag, the address and the station. If names are unusual, build a `--map`.
   If addresses are written in another style (for example `N1-S3-CH05`), convert them to `%ZNNUSCC`
   in a working copy first; never edit the user's original file.
3. **Check the module table.** `references/centum_modules.csv` lists common FIO cards with channel
   counts and channel signal types. If the I/O list uses a card that is not there, or the plant's card
   differs, copy the table, add or fix the row, and pass it with `--modules`.
4. **Run:**
   ```bash
   python3 scripts/check_loops.py --io IO.csv --wiring JB.csv --inst INST.xlsx \
       [--map map.json] [--modules modules.csv] --out dcs_loop_check.xlsx
   ```
   It prints a JSON summary (counts, columns it matched, top issues) and writes the Excel report.
   Check the `columns` part of the summary: if a field you expected was not matched, fix the map and rerun.
5. **Review, then report.** Read the Issues sheet. Group findings by what the engineer has to do, not by
   check code. Call out anything that looks like a false positive (e.g. a shared shield/common terminal,
   a soft tag with no address) instead of passing it on blindly. Deliver the Excel file and a short summary
   in the user's language: errors first, then warnings, then the spare-channel picture.

## Checks

| Code | Severity | Finds |
|---|---|---|
| E01 | Error | Same tag on more than one I/O row |
| E02 | Error | Two tags on the same station + `%Z` address |
| E03 | Error | Address that is not `%ZNNUSCC` |
| E04 | Error | Channel number above the card's channel count |
| E05 | Error | Signal type does not match the card channel (AO tag on AI channel, DI on DO card) |
| E06 | Error | One station/node/slot listed with two different card types |
| E09 | Error | One JB terminal landed by two different tags |
| E12 | Error | DCS range differs from instrument range |
| E15 | Error | Wiring list address differs from I/O list address |
| W05 | Warn | Card type not in the module table |
| W07 | Warn | Tag in I/O list but no wiring entry |
| W08 | Warn | Tag wired at a JB but missing from I/O list |
| W10 | Warn | JB terminal not written like `TB1-01,02` |
| W11 | Warn | Same cable + pair listed for two tags |
| W13 | Warn | Engineering unit differs between DCS and instrument list |
| W14 | Warn | DCS range low ≥ high |
| W16 | Warn | Slot outside 1–8 or segment not 1 (often swapped digits) |
| I01 | Info | Tag without I/O address (usually a software tag) |

Blank-ready examples of all three inputs are in `assets/templates/` — offer them when the user has no list yet.

Report sheets: **Summary**, **Issues** (filterable, colour by severity), **Module usage** (used/spare
channels per card — handy when planning new instruments), **Cross reference** (one row per tag with DCS
address, JB terminal, cable and both ranges).

## Ground rules

- **Read-only.** This skill checks documents. Never suggest changing a live DCS, forcing I/O or
  downloading to an FCS as part of the fix; recommend correcting the document or raising a change request.
- **Plant data stays local.** Tag lists, addresses and plant layout are internal. Do not paste them into
  web searches or send them to outside services.
- **Do not invent hardware facts.** If you are unsure about a card's channel count or signal type, say so and
  ask the user to confirm against the card's GS sheet rather than guessing.
- Ranges are compared exactly (after converting to numbers). If the user says a small difference is
  acceptable, say which findings fall inside their tolerance in your summary.

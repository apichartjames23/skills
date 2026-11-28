# Input files for dcs-loop-check

All inputs can be CSV (UTF-8, Thai Windows-874 also read) or XLSX (first sheet). Title rows above
the header are skipped automatically: the header is the first row containing two or more known
column names. Column names are matched case- and space-insensitively; Thai names in the table work too.
Rows whose tag is blank, `SPARE`, `SPR`, `RESERVE`, `-` or `N/A` are treated as spare and skipped.

## 1. I/O list (required) — what the DCS thinks is wired

| Field | Accepted column names | Example | Needed for |
|---|---|---|---|
| tag | Tag, Tag Name, Loop, Instrument Tag | `FT-1101` | everything |
| station | Station, FCS | `FCS0101` | address checks (addresses repeat per FCS) |
| address | Address, IO Address, Terminal, Element | `%Z011103` | duplicate / channel checks |
| node, slot, channel | Node, Slot, Channel / CH | `1`, `1`, `3` | alternative to `address` |
| module | Module, Card, Card Type | `AAI141` | channel range, signal type, spare report |
| signal | Signal, Signal Type, IO Type | `AI`, `AO`, `DI`, `DO`, `TC`, `RTD` | signal-type check |
| range_lo / range_hi | Range Lo/Hi, LRV/URV, SL/SH | `0` / `250` | range check vs instruments |
| unit | Unit, Eng Unit | `m3/h` | unit check |
| description | Description, Service | `Feed flow` | report only |

**Address format.** CENTUM VP FIO address `%ZNNUSCC`: NN = node (2 digits), U = slot,
S = segment (normally 1), CC = channel (2 digits). `%Z011103` = node 01, slot 1, segment 1,
channel 03. Addresses are unique per station, so include the station column when the plant has
more than one FCS.

**Where to get it.** In System View, export the IOM definitions and function-block connections
for each FCS (Builder export to text/CSV), or use the plant I/O list spreadsheet. Any layout works
as long as each row is one tag with its address.

## 2. Wiring / JB list (optional) — what is physically landed

| Field | Accepted column names | Example |
|---|---|---|
| tag | Tag, Loop | `FT-1101` |
| jb | JB, Junction Box | `JB-05` |
| jb_terminal | JB Terminal, Terminal, TB | `TB1-01,02` |
| cable | Cable, Multicore, Cable No | `MC-05-01` |
| pair | Pair, Core | `3` |
| address (optional) | IO Address | `%Z011103` — compared with the I/O list |

Terminal format: `TB<block>-<terminal>,<terminal>` such as `TB1-01,02` or `TB2-13,14,15` for
3-wire RTDs. A power cable landing on the same JB can be listed as its own row with the same tag;
it will not be flagged unless it reuses a terminal another tag already uses.

## 3. Instrument list (optional) — what the field device is ranged to

Calibration register or instrument index with `tag`, `range_lo`, `range_hi`, `unit`. Used to catch
DCS-vs-transmitter range and unit mismatches.

## Column map override

If a column is not recognised, pass `--map` with a JSON object per input:

```json
{"io": {"tag": "Function Block", "address": "IN Connection"},
 "wiring": {"jb_terminal": "TB No."}}
```

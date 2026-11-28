#!/usr/bin/env python3
"""Cross-check a Yokogawa CENTUM VP I/O list against field wiring and the instrument list.

Runs fully offline. Reads CSV or XLSX, writes an Excel report.

    python3 check_loops.py --io io_list.csv [--wiring wiring.csv] [--inst instruments.csv]
                           [--modules centum_modules.csv] [--map colmap.json] [--out report.xlsx]

Column names are matched by alias (English or Thai, case/space-insensitive). Override with
--map '{"io": {"tag": "Tag Name", "address": "IO Address"}}' or a JSON file path.
"""
import argparse, csv, json, os, re, sys
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))

ALIASES = {
    "tag": ["tag", "tagname", "tag name", "tag no", "tagno", "loop", "loop tag", "instrument tag", "แท็ก"],
    "station": ["station", "fcs", "fcs name", "station name", "สถานี"],
    "address": ["address", "io address", "i/o address", "terminal", "element", "%z", "io point"],
    "node": ["node", "node no", "nd"],
    "slot": ["slot", "slot no", "card slot"],
    "channel": ["channel", "ch", "ch no", "point"],
    "module": ["module", "card", "card type", "module type", "io module", "model"],
    "signal": ["signal", "signal type", "io type", "type", "ชนิดสัญญาณ"],
    "range_lo": ["range lo", "range low", "lrv", "low", "min", "scale lo", "sl", "ค่าต่ำสุด"],
    "range_hi": ["range hi", "range high", "urv", "high", "max", "scale hi", "sh", "ค่าสูงสุด"],
    "unit": ["unit", "units", "eng unit", "engineering unit", "หน่วย"],
    "jb": ["jb", "junction box", "jb no", "jb name"],
    "jb_terminal": ["jb terminal", "terminal", "tb", "terminal block", "tb terminal", "เทอร์มินอล"],
    "cable": ["cable", "cable no", "multicore", "cable tag", "สาย"],
    "pair": ["pair", "core", "pair no", "core no"],
    "description": ["description", "service", "desc", "comment", "รายละเอียด"],
}
REQUIRED = {"io": ["tag"], "wiring": ["tag"], "inst": ["tag"]}
SPARE = re.compile(r"^(spare|spr|reserve|-+|n/?a|)$", re.I)
ADDR = re.compile(r"%?Z(\d{2})(\d)(\d)(\d{2})", re.I)          # %Z NN U S CC
TERM = re.compile(r"^TB\d+[A-Z]?-\d{1,3}(\s*[,/+&]\s*\d{1,3})*$", re.I)


def norm(s):
    return re.sub(r"[\s_\-./]+", " ", str(s or "")).strip().lower()


def read_table(path):
    if path.lower().endswith((".xlsx", ".xlsm")):
        from openpyxl import load_workbook
        ws = load_workbook(path, read_only=True, data_only=True).worksheets[0]
        rows = [[("" if v is None else str(v).strip()) for v in r] for r in ws.iter_rows(values_only=True)]
    else:
        raw = open(path, "rb").read()
        for enc in ("utf-8-sig", "cp874", "cp1252"):
            try:
                text = raw.decode(enc); break
            except UnicodeDecodeError:
                continue
        rows = [[c.strip() for c in r] for r in csv.reader(text.splitlines())]
    rows = [r for r in rows if any(r)]
    # header = first row that matches at least two known aliases (skips title rows)
    known = {norm(a) for v in ALIASES.values() for a in v}
    hi = next((i for i, r in enumerate(rows[:15]) if sum(norm(c) in known for c in r) >= 2), 0)
    return rows[hi], rows[hi + 1:], hi + 2


def map_columns(header, kind, override):
    h = [norm(c) for c in header]
    col = {}
    for field, names in ALIASES.items():
        if override.get(field):
            want = norm(override[field])
            if want not in h:
                sys.exit(f"[{kind}] column '{override[field]}' from --map not found. Columns: {header}")
            col[field] = h.index(want)
            continue
        for n in names:
            if norm(n) in h:
                col[field] = h.index(norm(n)); break
    # "terminal" means the %Z address in an I/O list but the TB terminal in a wiring list
    if kind == "wiring" and "address" in col and header[col["address"]].strip().lower() == "terminal":
        col.pop("address")
    if kind == "io" and "jb_terminal" in col and col.get("address") == col["jb_terminal"]:
        col.pop("jb_terminal")
    for f in REQUIRED[kind]:
        if f not in col:
            sys.exit(f"[{kind}] no '{f}' column found. Columns: {header}. Use --map to name it.")
    return col


def load(path, kind, override):
    if not path:
        return [], {}
    header, rows, first = read_table(path)
    col = map_columns(header, kind, override.get(kind, {}))
    out = []
    for i, r in enumerate(rows):
        rec = {f: (r[c].strip() if c < len(r) else "") for f, c in col.items()}
        rec["_row"] = first + i
        rec["tag"] = rec["tag"].upper()
        out.append(rec)
    return out, {f: header[c] for f, c in col.items()}


def load_modules(path):
    mods = {}
    with open(path, encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            m = r["module"].strip().upper()
            sig = {}
            for part in r["signals"].split(";"):          # e.g. AI:1-8;AO:9-16
                t, rng = part.split(":"); a, b = rng.split("-")
                for ch in range(int(a), int(b) + 1):
                    sig[ch] = t.strip().upper()
            mods[m] = {"channels": int(r["channels"]), "sig": sig, "note": r.get("note", "")}
    return mods


UNIT_SYN = {"degc": "c", "°c": "c", "℃": "c", "deg c": "c", "c": "c", "degf": "f", "°f": "f",
            "m3/h": "m3/h", "m³/h": "m3/h", "m3/hr": "m3/h", "cmh": "m3/h", "nm3/h": "nm3/h", "nm³/h": "nm3/h",
            "kg/cm2": "kg/cm2", "kgf/cm2": "kg/cm2", "kg/cm²": "kg/cm2", "barg": "barg", "bar g": "barg",
            "kpa": "kpa", "mpa": "mpa", "%": "%", "pct": "%", "percent": "%", "mm": "mm", "mmh2o": "mmh2o", "t/h": "t/h", "ton/h": "t/h"}


def unit_key(u):
    k = re.sub(r"\s+", "", str(u or "")).lower()
    return UNIT_SYN.get(k, k)


def fnum(v):
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


def parse_addr(rec):
    m = ADDR.search(rec.get("address", "").replace(" ", ""))
    if m:
        return tuple(int(x) for x in m.groups())          # node, slot, segment, channel
    if all(rec.get(k, "").strip().isdigit() for k in ("node", "slot", "channel")):
        return int(rec["node"]), int(rec["slot"]), 1, int(rec["channel"])
    return None


def check(io, wiring, inst, mods):
    issues = []
    seen = set()
    def add(sev, code, tag, msg, fix="", src=""):
        if (code, tag, msg) in seen:
            return
        seen.add((code, tag, msg))
        issues.append({"severity": sev, "check": code, "tag": tag, "detail": msg, "suggestion": fix, "source": src})

    # ---- I/O list ----
    by_tag, by_addr, slot_mod = defaultdict(list), defaultdict(list), {}
    for r in io:
        if SPARE.match(r["tag"]):
            continue
        by_tag[r["tag"]].append(r)
        a = parse_addr(r)
        r["_addr"] = a
        st = r.get("station", "").upper()
        if a is None:
            if r.get("address") or r.get("node"):
                add("ERROR", "E03 address format", r["tag"], f"I/O address '{r.get('address')}' is not %ZNNUSCC (node, slot, segment, channel)",
                    "Write as %Z011101 = node 01, slot 1, segment 1, channel 01", f"io row {r['_row']}")
            else:
                add("INFO", "I01 no I/O address", r["tag"], "Tag has no I/O address (soft/calculation tag?)", "Ignore if it is a software tag", f"io row {r['_row']}")
            continue
        by_addr[(st,) + a].append(r)
        if a[2] != 1 or not 1 <= a[1] <= 8:
            add("WARN", "W16 unusual slot/segment", r["tag"], f"{r.get('address')} = node {a[0]:02d}, slot {a[1]}, segment {a[2]}, channel {a[3]:02d}",
                "Slot is normally 1-8 and segment 1: check for swapped digits (e.g. %Z014101 = slot 4)", f"io row {r['_row']}")
        mod = r.get("module", "").upper()
        key = (st, a[0], a[1])
        if mod:
            if key in slot_mod and slot_mod[key][0] != mod:
                add("ERROR", "E06 slot module mismatch", r["tag"], f"{st} node {a[0]:02d} slot {a[1]} is {mod} here but {slot_mod[key][0]} for {slot_mod[key][1]}",
                    "One slot holds one module type: fix the module column", f"io row {r['_row']}")
            slot_mod.setdefault(key, (mod, r["tag"]))
            spec = mods.get(mod)
            if not spec:
                add("WARN", "W05 unknown module", r["tag"], f"Module '{mod}' is not in the module table", "Add it to centum_modules.csv", f"io row {r['_row']}")
            else:
                if not 1 <= a[3] <= spec["channels"]:
                    add("ERROR", "E04 channel out of range", r["tag"], f"Channel {a[3]:02d} but {mod} has {spec['channels']} channels",
                        "Check the address or the module type", f"io row {r['_row']}")
                sig = r.get("signal", "").upper()
                exp = spec["sig"].get(a[3])
                if sig and exp and not sig.startswith(exp[:2]) and not exp.startswith(sig[:2]):
                    add("ERROR", "E05 signal type mismatch", r["tag"], f"Signal {sig} on {mod} channel {a[3]:02d}, which is {exp}",
                        "Move the tag to a matching card or correct the signal type", f"io row {r['_row']}")
        lo, hi = fnum(r.get("range_lo")), fnum(r.get("range_hi"))
        if lo is not None and hi is not None and lo >= hi:
            add("WARN", "W14 range order", r["tag"], f"DCS range {lo} – {hi}: low is not below high", "Swap or correct the range", f"io row {r['_row']}")

    for t, rs in by_tag.items():
        if len(rs) > 1:
            add("ERROR", "E01 duplicate tag", t, f"Tag appears {len(rs)} times in the I/O list (rows {', '.join(str(x['_row']) for x in rs)})",
                "Keep one row per tag", "io")
    for k, rs in by_addr.items():
        if len(rs) > 1:
            st, n, s, g, c = k
            add("ERROR", "E02 address used twice", "/".join(x["tag"] for x in rs),
                f"{st or '(no station)'} %Z{n:02d}{s}{g}{c:02d} is assigned to {len(rs)} tags", "Each channel can carry one signal", "io")

    # ---- wiring ----
    w_tag, w_term, w_pair = defaultdict(list), defaultdict(set), defaultdict(set)
    for r in wiring:
        if SPARE.match(r["tag"]):
            continue
        w_tag[r["tag"]].append(r)
        term = r.get("jb_terminal", "")
        if term:
            if not TERM.match(term.replace(" ", "")):
                add("WARN", "W10 terminal format", r["tag"], f"JB terminal '{term}' is not like TB1-01,02", "Use TB<block>-<terminal>,<terminal>", f"wiring row {r['_row']}")
            block = term.split("-")[0].strip().upper()
            for t in re.findall(r"\d+", term.split("-", 1)[1] if "-" in term else ""):
                w_term[(r.get("jb", "").upper(), block, int(t))].add(r["tag"])
        if r.get("cable") and r.get("pair"):
            w_pair[(r["cable"].upper(), r["pair"].upper())].add(r["tag"])
        io_rows = by_tag.get(r["tag"])
        if io_rows and r.get("address"):
            a = parse_addr(r)
            if a and io_rows[0].get("_addr") and a != io_rows[0]["_addr"]:
                add("ERROR", "E15 address differs", r["tag"], f"Wiring list says {r['address']}, I/O list says {io_rows[0].get('address')}",
                    "Check which document is current", f"wiring row {r['_row']}")
    for (jb, block, t), tags in w_term.items():
        if len(tags) > 1:
            add("ERROR", "E09 terminal used twice", "/".join(sorted(tags)), f"{jb} {block}-{t:02d} is landed by {len(tags)} tags",
                "Each terminal should carry one loop (except a shared common/shield)", "wiring")
    for (cab, pr), tags in w_pair.items():
        if len(tags) > 1:
            add("WARN", "W11 pair used twice", "/".join(sorted(tags)), f"Cable {cab} pair/core {pr} is listed for {len(tags)} tags",
                "Check the cable schedule", "wiring")
    if wiring:
        for t, rs in by_tag.items():
            if rs[0].get("_addr") and t not in w_tag:
                add("WARN", "W07 no field wiring", t, "In I/O list but has no wiring/JB entry", "Add JB, terminal and cable", "io")
        for t, rs in w_tag.items():
            if t not in by_tag:
                add("WARN", "W08 not in I/O list", t, f"Wired at {rs[0].get('jb','')} {rs[0].get('jb_terminal','')} but not in I/O list",
                    "Add to I/O list or mark as spare", f"wiring row {rs[0]['_row']}")

    # ---- instrument list (ranges / units) ----
    i_tag = {r["tag"]: r for r in inst if not SPARE.match(r["tag"])}
    for t, rs in by_tag.items():
        ir, r = i_tag.get(t), rs[0]
        if not ir:
            continue
        dl, dh, il, ih = fnum(r.get("range_lo")), fnum(r.get("range_hi")), fnum(ir.get("range_lo")), fnum(ir.get("range_hi"))
        if None not in (dl, dh, il, ih) and (abs(dl - il) > 1e-9 or abs(dh - ih) > 1e-9):
            add("ERROR", "E12 range mismatch", t, f"DCS {dl:g}–{dh:g} vs instrument {il:g}–{ih:g}",
                "Re-range the transmitter or the DCS block so both match", f"inst row {ir['_row']}")
        du, iu = unit_key(r.get("unit")), unit_key(ir.get("unit"))
        if du and iu and du != iu:
            add("WARN", "W13 unit mismatch", t, f"DCS unit '{r.get('unit')}' vs instrument '{ir.get('unit')}'", "Check engineering units", f"inst row {ir['_row']}")
    return issues, by_tag, slot_mod, w_tag, i_tag


def usage(by_tag, slot_mod, mods):
    used = defaultdict(set)
    for t, rs in by_tag.items():
        a = rs[0].get("_addr")
        if a:
            used[(rs[0].get("station", "").upper(), a[0], a[1])].add(a[3])
    out = []
    for key in sorted(set(used) | set(slot_mod)):
        mod = slot_mod.get(key, ("", ""))[0]
        cap = mods.get(mod, {}).get("channels")
        n = len(used[key])
        spare = [c for c in range(1, cap + 1) if c not in used[key]] if cap else []
        out.append([key[0], f"{key[1]:02d}", key[2], mod, n, cap or "", (cap - n) if cap else "", ", ".join(f"{c:02d}" for c in spare)])
    return out


def write_report(path, issues, inputs, xref, use):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    order = {"ERROR": 0, "WARN": 1, "INFO": 2}
    issues.sort(key=lambda i: (order[i["severity"]], i["check"], i["tag"]))
    fill = {"ERROR": "FDE2E1", "WARN": "FEF3C7", "INFO": "E0F2FE"}
    head = PatternFill("solid", fgColor="1E293B")
    wb = Workbook()

    def sheet(ws, header, rows, widths):
        ws.append(header)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = head; c.alignment = Alignment(vertical="center")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions

    ws = wb.active; ws.title = "Summary"
    cnt = defaultdict(int)
    for i in issues:
        cnt[(i["severity"], i["check"])] += 1
    rows = [["Errors", sum(v for (s, _), v in cnt.items() if s == "ERROR")],
            ["Warnings", sum(v for (s, _), v in cnt.items() if s == "WARN")],
            ["Info", sum(v for (s, _), v in cnt.items() if s == "INFO")], [], ["Check", "Count"]]
    rows += [[f"{s} · {c}", n] for (s, c), n in sorted(cnt.items(), key=lambda x: (order[x[0][0]], x[0][1]))]
    rows += [[], ["Input", "Rows · columns used"]] + [[k, v] for k, v in inputs.items()]
    sheet(ws, ["DCS loop check", ""], rows, [42, 90])
    ws.auto_filter.ref = None

    ws = wb.create_sheet("Issues")
    sheet(ws, ["Severity", "Check", "Tag", "Detail", "Suggestion", "Source"],
          [[i["severity"], i["check"], i["tag"], i["detail"], i["suggestion"], i["source"]] for i in issues], [10, 26, 22, 60, 48, 16])
    for row in ws.iter_rows(min_row=2):
        row[0].fill = PatternFill("solid", fgColor=fill[row[0].value])
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    sheet(wb.create_sheet("Module usage"), ["Station", "Node", "Slot", "Module", "Used ch", "Capacity", "Spare", "Spare channels"], use, [12, 7, 6, 10, 9, 9, 7, 50])
    sheet(wb.create_sheet("Cross reference"), ["Tag", "Description", "Station", "Address", "Module", "Signal", "DCS range", "Unit",
                                               "JB", "JB terminal", "Cable", "Pair", "Instrument range", "Instrument unit"], xref,
          [16, 30, 10, 12, 10, 8, 14, 8, 10, 14, 12, 7, 16, 10])
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--io", required=True); ap.add_argument("--wiring"); ap.add_argument("--inst")
    ap.add_argument("--modules", default=os.path.join(HERE, "..", "references", "centum_modules.csv"))
    ap.add_argument("--map", default="{}"); ap.add_argument("--out", default="dcs_loop_check.xlsx")
    a = ap.parse_args()
    override = json.load(open(a.map)) if os.path.isfile(a.map) else json.loads(a.map)
    mods = load_modules(a.modules)
    io, cio = load(a.io, "io", override)
    wiring, cw = load(a.wiring, "wiring", override)
    inst, ci = load(a.inst, "inst", override)
    issues, by_tag, slot_mod, w_tag, i_tag = check(io, wiring, inst, mods)
    xref = []
    for t, rs in sorted(by_tag.items()):
        r, w, i = rs[0], (w_tag.get(t) or [{}])[0], i_tag.get(t, {})
        rng = lambda x: f"{x.get('range_lo','')} – {x.get('range_hi','')}" if x.get("range_lo") or x.get("range_hi") else ""
        xref.append([t, r.get("description", ""), r.get("station", ""), r.get("address", ""), r.get("module", ""), r.get("signal", ""), rng(r), r.get("unit", ""),
                     w.get("jb", ""), w.get("jb_terminal", ""), w.get("cable", ""), w.get("pair", ""), rng(i), i.get("unit", "")])
    inputs = {f"I/O list: {os.path.basename(a.io)}": f"{len(io)} rows · {cio}"}
    if a.wiring: inputs[f"Wiring: {os.path.basename(a.wiring)}"] = f"{len(wiring)} rows · {cw}"
    if a.inst: inputs[f"Instruments: {os.path.basename(a.inst)}"] = f"{len(inst)} rows · {ci}"
    write_report(a.out, issues, inputs, xref, usage(by_tag, slot_mod, mods))
    summary = defaultdict(int)
    for i in issues:
        summary[i["severity"]] += 1
    print(json.dumps({"report": a.out, "tags": len(by_tag), "errors": summary["ERROR"], "warnings": summary["WARN"],
                      "info": summary["INFO"], "columns": {"io": cio, "wiring": cw, "inst": ci},
                      "top_issues": [f"{i['severity']} {i['check']} {i['tag']}: {i['detail']}" for i in issues[:15]]},
                     ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()

import argparse
from bisect import bisect_left, bisect_right
from collections import defaultdict
from contextlib import closing
import csv
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import shutil
import sqlite3
from tempfile import TemporaryDirectory

import openpyxl
import pyarrow as pa
import pyarrow.parquet as pq


FIELDS = {
    "SETHEADER": "MANDT SETCLASS SUBCLASS SETNAME",
    "SETHEADERT": "MANDT SETCLASS SUBCLASS SETNAME LANGU DESCRIPT",
    "SETNODE": "MANDT SETCLASS SUBCLASS SETNAME LINEID SUBSETCLS SUBSETSCLS SUBSETNAME",
    "SETLEAF": "MANDT SETCLASS SUBCLASS SETNAME LINEID VALSIGN VALOPTION VALFROM VALTO",
    "CSKS": "MANDT KOKRS KOSTL DATBI DATAB BUKRS KHINR",
    "CSKT": "MANDT SPRAS KOKRS KOSTL DATBI KTEXT",
}
POSTING_FIELDS = "posting_id posting_date company_code controlling_area cost_centre currency amount".split()
BASE = "centre_key client controlling_area hierarchy_root cost_centre".split()
ATTRIBUTES = "company_code cost_centre_name group_id group_path_ids hierarchy_path".split()
CHANGE_FIELDS = "change_date change_type old_group_id new_group_id old_path new_path".split()
MAP_FIELDS = "history_version_key current_centre_key historical_path current_path history_status current_status".split()
MARKER = ".cost_centre_output"


@dataclass(frozen=True)
class Scope:
    client: str = "100"
    area: str = "NL01"
    root: str = "NL_STD"
    language: str = "E"


@dataclass(frozen=True)
class Assignment:
    groups: tuple
    labels: tuple
    centre_name: str
    company: str
    master_end: date

    @property
    def path(self):
        return " / ".join((*self.labels, self.centre_name))

    @property
    def attributes(self):
        return self.groups, self.labels, self.centre_name, self.company


def sap_date(raw):
    if not re.fullmatch(r"[0-9]{8}", raw):
        raise ValueError(f"Expected SAP date YYYYMMDD, received {raw!r}")
    return date(int(raw[:4]), int(raw[4:6]), int(raw[6:]))


def iso_date(raw, field="date"):
    """Parse an ISO or day-first reporting date, independent of system locale."""
    value = raw.strip()
    if re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
        year, month, day = value.split("-")
    elif re.fullmatch(r"[0-9]{1,2}/[0-9]{1,2}/[0-9]{4}", value):
        day, month, year = value.split("/")
    else:
        raise ValueError(f"{field}: expected YYYY-MM-DD or DD/MM/YYYY, received {raw!r}")
    try:
        return date(int(year), int(month), int(day))
    except ValueError as exc:
        raise ValueError(f"{field}: invalid calendar date {raw!r} ({exc})") from exc


def centre_code(raw):
    # Numeric SAP internal keys have leading zeroes. Alphanumeric keys may be shorter.
    if not 0 < len(raw) <= 10 or (raw.isdigit() and len(raw) != 10) or "|" in raw:
        raise ValueError(f"Expected an internal KOSTL text key (numeric keys have 10 digits), got {raw!r}")
    return raw


def normalise_cell(value, field):
    if value is None:
        return ""
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date) and field in {"ExtractDate", "DATAB", "DATBI"}:
        return value.isoformat() if field == "ExtractDate" else f"{value:%Y%m%d}"
    if isinstance(value, int) and field == "LINEID":
        return str(value)
    if not isinstance(value, str) or value.startswith("="):
        raise ValueError(f"{field} must be exported as text to preserve its original value")
    return value.strip()


def read_snapshots(path, scope):
    dates = defaultdict(lambda: defaultdict(list))
    with closing(openpyxl.load_workbook(path, read_only=True, data_only=False)) as book:
        for sheet, fields in FIELDS.items():
            if sheet not in book.sheetnames:
                raise ValueError(f"Missing worksheet {sheet}")
            rows = book[sheet].values
            header = list(next(rows, ()))
            required = ["ExtractDate", *fields.split()]
            if any(header.count(f) != 1 for f in required):
                raise ValueError(f"{sheet}: expected each required header exactly once: {', '.join(required)}")
            positions = {f: header.index(f) for f in required}
            for n, cells in enumerate(rows, 2):
                if all(cell is None for cell in cells):
                    continue
                try:
                    row = {f: normalise_cell(cells[i], f) for f, i in positions.items()}
                    if row["MANDT"] != scope.client:
                        continue
                    if sheet.startswith("SET"):
                        if row["SUBCLASS"] != scope.area or row["SETCLASS"] != "0101":
                            continue
                    elif row["KOKRS"] != scope.area:
                        continue
                    observed = iso_date(row.pop("ExtractDate"), "ExtractDate")
                    dates[observed][sheet].append(row)
                except (IndexError, ValueError) as exc:
                    raise ValueError(f"{sheet} row {n}: {exc}") from exc
    if not dates:
        raise ValueError(f"No rows for client {scope.client}, controlling area {scope.area}")
    return dates


def index_unique(rows, keys, label):
    result = {}
    for row in rows:
        key = tuple(row[k] for k in keys)
        if not all(key) or key in result:
            raise ValueError(f"{label}: empty or duplicate key {key}")
        result[key] = row
    return result


def group_paths(tables, scope):
    headers = index_unique(tables["SETHEADER"], ["SETNAME"], "SETHEADER")
    children = defaultdict(list)
    for row in tables["SETNODE"]:
        children[row["SETNAME"]].append(row)
    # Only descend from the requested root. Other cost-centre groups can reuse its leaves.
    paths = {}
    stack = [(scope.root, ())]
    while stack:
        group, ancestors = stack.pop()
        if (group,) not in headers:
            raise ValueError(f"Missing SETHEADER for reachable group {group}")
        if group in ancestors:
            raise ValueError(f"Cycle at group {group}")
        if group in paths:
            raise ValueError(f"Multiple parents or repeated edge for group {group}")
        if "|" in group:
            raise ValueError(f"Unexpected reserved key separator in {group}")
        paths[group] = (*ancestors, group)
        edges = index_unique(children[group], ["LINEID"], f"SETNODE {group}")
        for row in edges.values():
            if (row["SUBSETCLS"], row["SUBSETSCLS"]) != ("0101", scope.area):
                raise ValueError(f"Cross-class or cross-area edge beneath {group}")
            stack.append((row["SUBSETNAME"], paths[group]))
    text = index_unique((r for r in tables["SETHEADERT"]
                         if r["LANGU"] == scope.language and r["SETNAME"] in paths),
                        ["SETNAME"], "SETHEADERT")
    labels = {g: text.get((g,), {}).get("DESCRIPT") for g in paths}
    for g, label in labels.items():
        if not label:
            raise ValueError(f"Missing group text for {g} in language {scope.language}")
    return paths, labels


def active_master(tables, observed, scope):
    masters = index_unique(tables["CSKS"], ["KOSTL", "DATBI"], "CSKS")
    texts = index_unique((r for r in tables["CSKT"] if r["SPRAS"] == scope.language),
                         ["KOSTL", "DATBI"], "CSKT")
    by_centre = defaultdict(list)
    for (code, end_string), row in masters.items():
        centre_code(code)
        start, end = sap_date(row["DATAB"]), sap_date(end_string)
        if start > end:
            raise ValueError(f"Reversed CSKS validity for {code}")
        name = texts.get((code, end_string), {}).get("KTEXT")
        attributes = (row["BUKRS"], row["KHINR"], name)
        by_centre[code].append((start, end, attributes))

    active = {}
    for code, slices in by_centre.items():
        slices.sort(key=lambda item: item[0])
        for older, newer in zip(slices, slices[1:]):
            if older[1] >= newer[0]:
                raise ValueError(f"Overlapping CSKS slices for {code}")
        for i, (start, end, attributes) in enumerate(slices):
            if not start <= observed <= end:
                continue
            if not all(attributes):
                raise ValueError(f"{code}: missing CSKT text, company or hierarchy area for active master")
            # A new validity slice can reflect an unrelated master-data edit.
            for next_start, next_end, next_attributes in slices[i + 1:]:
                if (next_start - end).days != 1 or next_attributes != attributes:
                    break
                end = next_end
            active[code] = (*attributes, end)
            break
    known = set(by_centre)
    return active, known


def assignments(tables, observed, scope):
    paths, labels = group_paths(tables, scope)
    masters, known = active_master(tables, observed, scope)
    codes = sorted(masters)
    leaves = index_unique((r for r in tables["SETLEAF"] if r["SETNAME"] in paths),
                          ["SETNAME", "LINEID"], "SETLEAF")
    result = {}
    for row in leaves.values():
        group, option = row["SETNAME"], row["VALOPTION"]
        if row["VALSIGN"] != "I" or option not in {"EQ", "BT"}:
            raise ValueError(f"{group}: unsupported SETLEAF selection {row['VALSIGN']}/{option}")
        low = centre_code(row["VALFROM"])
        if option == "EQ":
            if row["VALTO"] not in ("", low):
                raise ValueError(f"{group}: EQ has a different upper bound")
            if low not in known:
                raise ValueError(f"{group}: no CSKS master supplied for EQ value {low}")
            selected = [low] if low in masters else []
        else:
            high = centre_code(row["VALTO"])
            if low > high:
                raise ValueError(f"{group}: reversed BT range")
            selected = codes[bisect_left(codes, low):bisect_right(codes, high)]
        for code in selected:
            if code in result:
                raise ValueError(f"Multiple membership rules select {code} in the standard hierarchy")
            company, standard_group, name, end = masters[code]
            if standard_group != group:
                raise ValueError(f"{code}: CSKS-KHINR {standard_group} disagrees with assigned group {group}")
            path = paths[group]
            result[code] = Assignment(path, tuple(labels[g] for g in path), name, company, end)
    missing = masters.keys() - result.keys()
    if missing:
        raise ValueError(f"Active centres missing from the selected standard hierarchy: {', '.join(sorted(missing))}")
    return result


def business_fields(code, scope):
    parts = (scope.client, scope.area, scope.root, code)
    if any(not p or "|" in p for p in parts):
        raise ValueError("Empty identifier or reserved separator '|' in reporting key")
    return dict(zip(BASE, ["|".join(parts), *parts]))


def attribute_fields(a):
    fields = dict(zip(ATTRIBUTES, [a.company, a.centre_name, a.groups[-1], "|".join(a.groups), a.path]))
    fields.update({f"level_{i}_name": label for i, label in enumerate(a.labels, 1)})
    return fields


def change_kind(old, new):
    if old is None:
        return "added"
    if new is None:
        return "removed"
    if old.groups != new.groups:
        return "moved"
    if old.company != new.company:
        return "changed"
    return "renamed"


def build_history(snapshots, scope):
    days = sorted(snapshots)
    previous, opened = {}, {}
    history, changes = [], []

    def record_change(code, day, kind, old, new):
        changes.append({**business_fields(code, scope), **dict(zip(CHANGE_FIELDS, [
            day, kind, old.groups[-1] if old else None, new.groups[-1] if new else None,
            old.path if old else None, new.path if new else None]))})

    for day in days:
        try:
            current = assignments(snapshots[day], day, scope)
        except ValueError as exc:
            raise ValueError(f"Snapshot {day}: {exc}") from exc
        for code in sorted(previous.keys() | current.keys()):
            old, new = previous.get(code), current.get(code)
            if old and old.master_end < day - timedelta(days=1):
                # A documented master expiry creates a gap even if the next snapshot reintroduces the same centre with exactly the same name and owner.
                end = old.master_end + timedelta(days=1)
                opened.pop(code)["valid_to_exclusive"] = end
                record_change(code, end, "removed", old, None)
                old = None
            if old and new and old.attributes == new.attributes:
                continue
            if old is None and new is None:
                continue
            if old:
                opened.pop(code)["valid_to_exclusive"] = day
            kind = "baseline" if day == days[0] else change_kind(old, new)
            record_change(code, day, kind, old, new)
            if new:
                key = business_fields(code, scope)
                version = {**key, **attribute_fields(new), "version_key": f"{key['centre_key']}|{day}",
                           "valid_from": day, "valid_to_exclusive": None}
                opened[code] = version
                history.append(version)
        previous = current
    for code, a in previous.items():
        if a.master_end < date.max:
            opened[code]["valid_to_exclusive"] = a.master_end + timedelta(days=1)
    current_rows = [{**business_fields(code, scope), **attribute_fields(a), "last_snapshot": days[-1]}
                    for code, a in sorted(previous.items())]
    changes.sort(key=lambda r: (r["change_date"], r["cost_centre"]))
    return history, current_rows, changes, days


def posting_rows(path, history, current, days, scope):
    versions = defaultdict(list)
    for row in history:
        versions[row["cost_centre"]].append(row)
    starts = {code: [r["valid_from"] for r in records] for code, records in versions.items()}
    today = {r["cost_centre"]: r for r in current}
    result, seen = [], set()
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream, strict=True)
        if reader.fieldnames is None or set(reader.fieldnames) != set(POSTING_FIELDS) or len(reader.fieldnames) != len(POSTING_FIELDS):
            raise ValueError(f"Postings CSV must have exactly these headers: {', '.join(POSTING_FIELDS)}")
        for row in reader:
            if None in row or any(v is None for v in row.values()):
                raise ValueError(f"Postings row {reader.line_num}: wrong number of fields")
            if not row["posting_id"] or row["posting_id"] in seen:
                raise ValueError(f"Missing or duplicate posting ID at row {reader.line_num}")
            seen.add(row["posting_id"])
            day = row["posting_date"] = iso_date(row["posting_date"], f"postings row {reader.line_num}, posting_date")
            if not re.fullmatch(r"[+-]?[0-9]{1,15}(?:\.[0-9]{1,4})?", row["amount"]):
                raise ValueError(f"{row['posting_id']}: expected decimal amount with up to 15 integer and 4 fractional digits")
            row["amount"] = Decimal(row["amount"])
            if not re.fullmatch(r"[A-Z]{3}", row["currency"]):
                raise ValueError(f"{row['posting_id']}: expected a three-letter currency")
            code = row["cost_centre"]
            if code:
                centre_code(code)
            hist = cur = None
            if row["controlling_area"] != scope.area:
                hs = cs = "out_of_scope"
            else:
                cur = today.get(code)
                cs = "matched" if cur else "no_current_assignment"
                if day < days[0]:
                    hs = "before_first_snapshot"
                elif day > days[-1]:
                    hs = "after_last_snapshot"
                else:
                    i = bisect_right(starts.get(code, []), day) - 1
                    hist = versions[code][i] if i >= 0 else None
                    if hist and hist["valid_to_exclusive"] and day >= hist["valid_to_exclusive"]:
                        hist = None
                    hs = "matched" if hist else "no_historical_assignment"
                    if hist and row["company_code"] != hist["company_code"]:
                        hist, hs = None, "company_mismatch"
            row.update(dict(zip(MAP_FIELDS, [hist["version_key"] if hist else None,
                                             cur["centre_key"] if cur else None,
                                             hist["hierarchy_path"] if hist else None,
                                             cur["hierarchy_path"] if cur else None, hs, cs])))
            result.append(row)
    return result


def write_files(folder, name, rows, columns):
    dates = {"valid_from", "valid_to_exclusive", "change_date", "last_snapshot", "posting_date"}
    types = {c: pa.date32() for c in dates}
    types["amount"] = pa.decimal128(19, 4)
    schema = pa.schema([(c, types.get(c, pa.string())) for c in columns])
    pq.write_table(pa.Table.from_pylist(rows, schema=schema), folder / f"{name}.parquet")
    with (folder / f"{name}.csv").open("w", encoding="utf-8-sig", newline="") as stream:
        out = csv.DictWriter(stream, fieldnames=columns)
        out.writeheader()
        out.writerows(rows)


def publish(tables, dest):
    # Build a whole replacement first to keep earlier results on a conversion error.
    dest = dest.resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)
    backup = dest.with_name(f".{dest.name}.previous")
    with closing(sqlite3.connect(dest.with_name(f".{dest.name}.lock.sqlite"), timeout=2)) as lock:
        lock.execute("BEGIN IMMEDIATE")
        if backup.exists():
            if backup.is_symlink() or not (backup / MARKER).is_file():
                raise ValueError(f"Unexpected recovery directory: {backup}")
            if dest.exists():
                if not (dest / MARKER).is_file():
                    raise ValueError(f"Inspect conflicting output directories: {dest}, {backup}")
                shutil.rmtree(backup)
            else:
                backup.rename(dest)
        if dest.exists() and any(dest.iterdir()):
            marker = dest / MARKER
            if not marker.is_file() or set(marker.read_text().splitlines()) != {p.name for p in dest.iterdir() if p != marker}:
                raise ValueError(f"Choose an empty output folder; {dest} contains unmanaged files")
        with TemporaryDirectory(dir=dest.parent, prefix=".hierarchy-stage-") as tmp:
            staged = Path(tmp) / "tables"
            staged.mkdir()
            for name, (rows, columns) in tables.items():
                write_files(staged, name, rows, columns)
            (staged / MARKER).write_text("\n".join(sorted(p.name for p in staged.iterdir())))
            if dest.exists():
                if not any(dest.iterdir()):
                    dest.rmdir()
                else:
                    dest.rename(backup)
            try:
                staged.rename(dest)
            except OSError:
                if backup.exists():
                    backup.rename(dest)
                raise
            if backup.exists():
                shutil.rmtree(backup)


def run(source, output, postings=None, scope=Scope()):
    source, output = Path(source), Path(output)
    inputs = [source, Path(__file__)] + ([Path(postings)] if postings else [])
    if output.is_symlink() or any(p.resolve().is_relative_to(output.resolve()) for p in inputs):
        raise ValueError("Choose a separate output directory outside the source files")
    history, current, changes, days = build_history(read_snapshots(source, scope), scope)
    depth = max((sum(c.startswith("level_") for c in row) for row in history), default=0)
    levels = [f"level_{i}_name" for i in range(1, depth + 1)]
    tables = {"history": (history, BASE + ["version_key", "valid_from", "valid_to_exclusive"] + ATTRIBUTES + levels),
              "current": (current, BASE + ["last_snapshot"] + ATTRIBUTES + levels),
              "hierarchy_changes": (changes, BASE + CHANGE_FIELDS)}
    if postings:
        tables["postings_mapped"] = (posting_rows(Path(postings), history, current, days, scope), POSTING_FIELDS + MAP_FIELDS)
    publish(tables, output)
    return {name: len(rows) for name, (rows, _) in tables.items()}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=Path(__file__).with_name("SAP-Mock-Export.xlsx"))
    parser.add_argument("--postings", type=Path, help="Optional posting-level CSV")
    parser.add_argument("--output", type=Path, default=Path("output"))
    parser.add_argument("--client", default="100")
    parser.add_argument("--area", default="NL01", help="SAP controlling area")
    parser.add_argument("--root", default="NL_STD", help="Standard hierarchy root set")
    parser.add_argument("--language", default="E", help="Internal SAP language key for descriptions")
    args = parser.parse_args()
    try:
        counts = run(args.input, args.output, args.postings, Scope(args.client, args.area, args.root, args.language))
    except (ValueError, OSError, csv.Error, InvalidOperation, sqlite3.Error) as exc:
        parser.exit(1, f"Error: {exc}\n")
    print(f"Written to {args.output.resolve()}")
    for name, count in counts.items():
        print(f"  {name}: {count} rows (CSV and Parquet)")


if __name__ == "__main__":
    main()

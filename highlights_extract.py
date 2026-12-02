"""
highlights_extract.py - personal monthly-highlights helper.

What it does
  1. Reads the CSV exports of the two CIO KPI SharePoint lists
     (External/Podcast/video/webinar form and Internal events form).
  2. Keeps only YOUR rows for one month.
  3. Reshapes them into the 9 columns of the "Monthly Highlights" workbook.
  4. Puts the block on the clipboard (no header) so you paste into the tab,
     and saves a copy next to the exports.

Monthly routine
  - In each SharePoint list: Export -> Export to CSV (lands in Downloads).
  - Run:   python highlights_extract.py            (previous month)
     or:   python highlights_extract.py 2026-11    (a specific month)
  - Click the first empty cell in column A of the month tab, Ctrl+V.

Optional tags inside the list's Comments field (any order, separated by | ; or new lines):
  AUM: 50m | FA: Pedro Costa | Office: Miami | Category: Client meeting | Client: XYZ family
Anything not tagged goes to "Additional notes".

Standard library only - nothing to install.
"""

import csv
import re
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path

# ----------------------------------------------------------------- settings
ME = "Alberto"            # text that identifies you in "CIO speaker name" (not case sensitive)
ANALYST_NAME = ""         # how your name should appear in the highlights file; "" = taken from the list
EXPORT_FOLDER = Path.home() / "Downloads"
DATE_STYLE = "date"       # "date" -> 26-Nov-2026   |   "month" -> November
ADD_AUDIENCE_TO_NOTES = True

# Category rules. First match wins; checked against Event format + Event scope.
EXTERNAL_RULES = [
    (("podcast", "video", "webinar", "media", "interview", "press", "tv", "radio"), "Media"),
    (("client",), "Client meeting"),
]
EXTERNAL_DEFAULT = "External event"
INTERNAL_DEFAULT = "CIO collaboration"
# ---------------------------------------------------------------------------

OUT_COLS = ["Date", "Analyst name", "Highlight category", "Client name/Media info",
            "Client AUM, in USD", "Meeting content", "FA / Collaborator names",
            "FA office", "Additional notes"]

# field -> how the list header starts (headers are matched loosely, so small renames survive)
FIELDS = {
    "date": "dateofevent", "speaker": "ciospeaker", "scope": "eventscope",
    "format": "eventformat", "name": "eventname", "topic": "topicpresented",
    "host": "host", "location": "eventlocation", "size": "audiencesize",
    "aud_profile": "audienceprofile", "client_profile": "clientprofile",
    "comments": "comments", "id": "id",
}
TAGS = {"aum": "aum", "fa": "fa", "collaborator": "fa", "office": "office",
        "category": "category", "client": "client", "media": "client"}
DATE_FORMATS = ["%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m/%d/%Y %I:%M %p", "%m/%d/%Y %H:%M",
                "%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%d %H:%M:%S", "%B %d, %Y", "%d-%b-%Y", "%d %B %Y"]


def norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def clean(s):
    return re.sub(r"\s+", " ", (s or "").replace("\t", " ")).strip()


def parse_date(s):
    s = clean(s)
    for f in DATE_FORMATS:
        try:
            return datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def flip_name(s):
    s = clean(s)
    if "," in s:
        last, first = [p.strip() for p in s.split(",", 1)]
        return f"{first} {last}"
    return s


def read_export(path):
    """Return (kind, rows) for a KPI list export, or None if the file is something else."""
    try:
        with open(path, newline="", encoding="utf-8-sig") as fh:
            rows = list(csv.reader(fh))
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
    if len(rows) < 2:
        return None
    header = [norm(h) for h in rows[0]]
    col = {}
    for field, start in FIELDS.items():
        for i, h in enumerate(header):
            if h == start if field == "id" else h.startswith(start):
                col[field] = i
                break
    if "speaker" not in col or "date" not in col:
        return None
    kind = "external" if "client_profile" in col else "internal"
    out = []
    for r in rows[1:]:
        out.append({f: (r[i] if i < len(r) else "") for f, i in col.items()})
    return kind, out


def split_comments(text):
    tags, rest = {}, []
    for part in re.split(r"[|;\n]+", text or ""):
        m = re.match(r"\s*([A-Za-z ]+?)\s*:\s*(.+)", part)
        if m and norm(m.group(1)) in TAGS:
            tags[TAGS[norm(m.group(1))]] = clean(m.group(2))
        elif clean(part):
            rest.append(clean(part))
    return tags, "; ".join(rest)


def category(kind, row):
    if kind == "internal":
        return INTERNAL_DEFAULT
    text = (row.get("format", "") + " " + row.get("scope", "")).lower()
    for words, label in EXTERNAL_RULES:
        if any(w in text for w in words):
            return label
    return EXTERNAL_DEFAULT


def build(month):
    files = sorted(EXPORT_FOLDER.glob("*.csv"), key=lambda p: p.stat().st_mtime, reverse=True)
    seen, picked, unread, used = set(), [], [], []
    for f in files:
        got = read_export(f)
        if not got:
            continue
        kind, rows = got
        used.append(f"{f.name}  ({kind})")
        for row in rows:
            if ME.lower() not in row.get("speaker", "").lower():
                continue
            key = (kind, clean(row.get("id", "")) or tuple(sorted(row.items())))
            if key in seen:           # same entry in an older export
                continue
            seen.add(key)
            d = parse_date(row.get("date", ""))
            if d is None:
                unread.append(f"{kind}: '{row.get('date')}' - {clean(row.get('name'))}")
                continue
            if (d.year, d.month) != month:
                continue
            tags, notes = split_comments(row.get("comments", ""))
            if ADD_AUDIENCE_TO_NOTES and clean(row.get("size", "")):
                notes = "; ".join(x for x in [f"Audience: {clean(row['size'])}", notes] if x)
            picked.append((d, [
                d.strftime("%B") if DATE_STYLE == "month" else d.strftime("%d-%b-%Y"),
                ANALYST_NAME or flip_name(row.get("speaker", "")),
                tags.get("category") or category(kind, row),
                tags.get("client") or clean(row.get("name", "")) or clean(row.get("topic", "")),
                tags.get("aum", "NA"),
                clean(row.get("topic", "")),
                tags.get("fa") or flip_name(row.get("host", "")),
                tags.get("office") or clean(row.get("location", "")),
                notes,
            ]))
    picked.sort(key=lambda x: x[0])
    return [r for _, r in picked], used, unread


def to_clipboard(text):
    try:
        if sys.platform.startswith("win"):
            subprocess.run("clip", input=text.encode("utf-16"), check=True)
        elif sys.platform == "darwin":
            subprocess.run("pbcopy", input=text.encode("utf-8"), check=True)
        else:
            return False
        return True
    except (OSError, subprocess.CalledProcessError):
        return False


def main():
    if len(sys.argv) > 1:
        y, m = (int(x) for x in sys.argv[1].split("-"))
    else:
        t = date.today()
        y, m = (t.year - 1, 12) if t.month == 1 else (t.year, t.month - 1)

    rows, used, unread = build((y, m))
    label = date(y, m, 1).strftime("%B %Y")

    if not used:
        print(f"No KPI list exports found in {EXPORT_FOLDER}. Export both lists to CSV first.")
        return
    print("Exports read:")
    for u in used:
        print("  -", u)
    if unread:
        print("\nCould not read the date on these (check them by hand):")
        for u in unread:
            print("  -", u)
    if not rows:
        print(f"\nNo entries for '{ME}' in {label}.")
        return

    out = EXPORT_FOLDER / f"my_highlights_{y}-{m:02d}.tsv"
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter="\t")
        w.writerow(OUT_COLS)
        w.writerows(rows)

    print(f"\n{len(rows)} entries for {label}:\n")
    for r in rows:
        print(f"  {r[0]:<12} {r[2]:<18} {r[3][:60]}")
    copied = to_clipboard("\r\n".join("\t".join(r) for r in rows) + "\r\n")
    print(f"\nSaved: {out}")
    print("Copied to clipboard - click the first empty cell in column A and paste."
          if copied else "Clipboard not available - open the saved file and copy from there.")


if __name__ == "__main__":
    main()

"""Turn the Excel master file into the app's question data.

    python scripts/build_content.py          Fill in missing IDs, write content.json, print a report.
    python scripts/build_content.py --check  Write nothing. Fail if an ID is blank, an ID is used twice,
                                             or content.json is out of date.

The usual way to run it is through npm: `npm run content` and `npm run content:check`.

How the Excel file is read:
- Question tabs: any tab whose header row has Question, Answer, Wrong answers, Notes and Source.
- Pairs tabs: any tab whose header row has Thing, Park, Notes and Source.
- Data tabs, known by name: Park List and Images.
- Any other tab is reference info and is ignored.
"""

from __future__ import annotations

import argparse
import difflib
import json
import os
import random
import re
import shutil
import string
import sys
import tempfile
import unicodedata
from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
EXCEL_PATH = ROOT / "content" / "parks.xlsx"
JSON_PATH = ROOT / "src" / "data" / "content.json"

QUESTION_COLUMNS = ["Question", "Answer", "Wrong answers", "Notes", "Source"]
PAIR_COLUMNS = ["Thing", "Park", "Notes", "Source"]
ID_COLUMN = "ID"
PARK_LIST_TAB = "Park List"
IMAGES_TAB = "Images"

CHOOSE_ALL = "Choose all:"
PUT_IN_ORDER = "Put in order:"
PARK_LIST_ANSWER = "Park List:"  # "Park List: State" makes one question per park
PARK_PLACEHOLDER = "___"  # where the park name goes in a Park List question
MAX_PARKS_PER_PAIR = 3

ID_LETTERS = string.ascii_lowercase + string.digits
ID_LENGTH = 4  # q-7f3k: 36^4 = about 1.7 million possible IDs


# ---------------------------------------------------------------------------
# Small data holders
# ---------------------------------------------------------------------------


@dataclass
class Row:
    """One content row from a question or pairs tab."""

    number: int  # the row number you see in Excel
    section: str | None  # the gray section header above it
    cells: dict[str, str | None]  # column name -> text, or None if blank


@dataclass
class Tab:
    """One tab of the workbook, and what kind it is."""

    sheet: object  # the openpyxl worksheet
    kind: str  # "questions", "pairs", "park list", "images" or "reference"
    header_row: int | None = None
    columns: dict[str, int] = field(default_factory=dict)  # column name -> column number
    rows: list[Row] = field(default_factory=list)

    @property
    def name(self) -> str:
        return self.sheet.title

    @property
    def main_column(self) -> str:
        return "Question" if self.kind == "questions" else "Thing"

    @property
    def id_prefix(self) -> str:
        return "q" if self.kind == "questions" else "p"


@dataclass
class Report:
    """Everything the script found, printed at the end of each run."""

    check_mode: bool = False
    counts: list[tuple[str, int, int | None, int]] = field(default_factory=list)  # tab, included, trivia-ready, held back
    held_back: list[tuple[str, int, str]] = field(default_factory=list)  # tab, row, reason
    new_ids: list[tuple[str, int, str]] = field(default_factory=list)  # tab, row, id
    reference_tabs: list[str] = field(default_factory=list)
    problems: list[tuple[str, int | None, str]] = field(default_factory=list)  # tab, row, message
    wording_changes: list[tuple[str, str, str]] = field(default_factory=list)  # id, old, new
    errors: list[str] = field(default_factory=list)  # anything that stops the run
    park_count: int = 0
    image_count: int = 0
    excel_saved: bool = False
    json_status: str = ""  # what happened to content.json


# ---------------------------------------------------------------------------
# Reading cells
# ---------------------------------------------------------------------------


def to_text(value) -> str | None:
    """Turn a cell value into trimmed text. Blank cells become None. Numbers like 4 become "4"."""
    if value is None:
        return None
    if isinstance(value, bool):
        text = "TRUE" if value else "FALSE"
    elif isinstance(value, float) and value.is_integer():
        text = str(int(value))
    elif isinstance(value, datetime):
        text = value.date().isoformat() if value.time() == datetime.min.time() else value.isoformat()
    elif isinstance(value, date):
        text = value.isoformat()
    else:
        text = str(value)
    text = text.strip()
    return text or None


def is_missing(text: str | None) -> bool:
    """Blank and "later" (any capitalization) both mean "not filled in yet"."""
    return text is None or text.casefold() == "later"


def split_list(text: str | None, separator: str) -> list[str]:
    """Split "a; b; c" into ["a", "b", "c"]. A missing value gives an empty list."""
    if is_missing(text):
        return []
    return [part.strip() for part in text.split(separator) if part.strip()]


def is_section_fill(cell) -> bool | None:
    """True if the cell is filled gray, False if it's filled another color, None if it has no fill."""
    fill = cell.fill
    if fill is None or fill.fill_type != "solid":
        return None
    color = fill.fgColor
    if color.type == "rgb" and isinstance(color.rgb, str):
        red, green, blue = color.rgb[-6:-4], color.rgb[-4:-2], color.rgb[-2:]
        return red == green == blue and color.rgb[-6:].upper() != "FFFFFF"
    if color.type == "theme":
        # Excel's palette: theme colors 0-3 are the white, black and gray columns.
        # Theme 0 with no tint is plain white, so it doesn't count.
        return color.theme in (1, 2, 3) or (color.theme == 0 and (color.tint or 0) < 0)
    return False


def park_slug(name: str) -> str:
    """Make a short, plain name for IDs: "Hawaiʻi Volcanoes" -> "hawaii-volcanoes"."""
    plain = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "-", plain.lower()).strip("-")


# ---------------------------------------------------------------------------
# Finding and reading tabs
# ---------------------------------------------------------------------------


def find_header(sheet, required: list[str]) -> tuple[int, dict[str, int]] | None:
    """Find the first row that has all the required column names. It isn't always row 1."""
    for row in sheet.iter_rows():
        columns = {}
        for cell in row:
            text = to_text(cell.value)
            if text is not None and text not in columns:
                columns[text] = cell.column
        if columns and all(name in columns for name in required):
            return row[0].row, columns
    return None


def classify_tabs(workbook, report: Report) -> list[Tab]:
    """Decide what kind each tab is, and read the rows of question and pairs tabs."""
    tabs = []
    for sheet in workbook.worksheets:
        if sheet.title in (PARK_LIST_TAB, IMAGES_TAB):
            kind = "park list" if sheet.title == PARK_LIST_TAB else "images"
            header = find_header(sheet, ["Park"] if kind == "park list" else [])
            tab = Tab(sheet, kind)
            if header:
                tab.header_row, tab.columns = header
            tabs.append(tab)
            continue

        for kind, required in (("questions", QUESTION_COLUMNS), ("pairs", PAIR_COLUMNS)):
            header = find_header(sheet, required)
            if header:
                header_row, all_columns = header
                wanted = required + [ID_COLUMN]
                columns = {name: col for name, col in all_columns.items() if name in wanted}
                tab = Tab(sheet, kind, header_row, columns)
                read_content_rows(tab, report)
                tabs.append(tab)
                break
        else:
            report.reference_tabs.append(sheet.title)
            tabs.append(Tab(sheet, "reference"))
    return tabs


def read_content_rows(tab: Tab, report: Report) -> None:
    """Read every row under the header, keeping track of the gray section header above each one."""
    sheet = tab.sheet
    section = None
    for number in range(tab.header_row + 1, sheet.max_row + 1):
        cells = {name: to_text(sheet.cell(number, col).value) for name, col in tab.columns.items()}
        main_text = cells[tab.main_column]
        other_texts = [text for name, text in cells.items() if name != tab.main_column]

        if main_text is None:
            if any(text is not None for text in other_texts):
                report.held_back.append(
                    (tab.name, number, f"not understood: text in other columns but no {tab.main_column}")
                )
            continue  # a blank row

        if all(text is None for text in other_texts):
            gray = is_section_fill(sheet.cell(number, tab.columns[tab.main_column]))
            if gray:
                section = main_text
                continue
            if gray is False:
                report.problems.append(
                    (tab.name, number, f'"{main_text}" is filled with a color that isn\'t gray, so it was '
                     "read as a question, not a section header")
                )

        tab.rows.append(Row(number, section, cells))


# ---------------------------------------------------------------------------
# IDs
# ---------------------------------------------------------------------------


def find_duplicate_ids(tabs: list[Tab], report: Report) -> set[str]:
    """Return every ID in the file. Add an error for any ID used more than once."""
    places: dict[str, list[str]] = {}
    for tab in tabs:
        for row in tab.rows:
            row_id = row.cells.get(ID_COLUMN)
            if row_id:
                places.setdefault(row_id, []).append(f"{tab.name} row {row.number}")
    for row_id, where in places.items():
        if len(where) > 1:
            report.errors.append(
                f"Duplicate ID {row_id} in: {', '.join(where)}. If you copied a row, clear the ID in the copy."
            )
    return set(places)


def make_id(prefix: str, taken: set[str]) -> str:
    """Make a new random ID like q-7f3k that isn't in `taken`."""
    while True:
        new_id = prefix + "-" + "".join(random.choices(ID_LETTERS, k=ID_LENGTH))
        if new_id not in taken:
            return new_id


def add_id_column(tab: Tab) -> int:
    """Add an "ID" header on the far right of the header row, styled like the header next to it."""
    sheet = tab.sheet
    last_column = max(tab.columns.values())
    id_column = last_column + 1
    header = sheet.cell(tab.header_row, id_column, ID_COLUMN)
    neighbor = sheet.cell(tab.header_row, last_column)
    header.font = copy(neighbor.font)
    header.fill = copy(neighbor.fill)
    header.alignment = copy(neighbor.alignment)
    header.border = copy(neighbor.border)
    tab.columns[ID_COLUMN] = id_column
    return id_column


def fill_ids(tabs: list[Tab], report: Report, taken: set[str], check: bool) -> bool:
    """Give every content row an ID. Existing IDs are never changed. Returns True if any were added."""
    added = False
    for tab in tabs:
        for row in tab.rows:
            if row.cells.get(ID_COLUMN):
                continue
            if check:
                report.errors.append(f"{tab.name} row {row.number}: blank ID. Run `npm run content` to fill it in.")
                continue
            if ID_COLUMN not in tab.columns:
                add_id_column(tab)
            new_id = make_id(tab.id_prefix, taken)
            taken.add(new_id)
            tab.sheet.cell(row.number, tab.columns[ID_COLUMN], new_id)
            row.cells[ID_COLUMN] = new_id
            report.new_ids.append((tab.name, row.number, new_id))
            added = True
    return added


# ---------------------------------------------------------------------------
# Building content.json
# ---------------------------------------------------------------------------


def read_table(tab: Tab) -> list[dict[str, str]]:
    """Read a data tab (Park List, Images) as a list of rows, each keyed by column name. Blanks are left out."""
    if tab.header_row is None:
        return []
    sheet = tab.sheet
    names = {col: name for name, col in tab.columns.items()}
    rows = []
    for number in range(tab.header_row + 1, sheet.max_row + 1):
        row = {}
        for col, name in names.items():
            text = to_text(sheet.cell(number, col).value)
            if not is_missing(text):
                row[name] = text
        if row:
            rows.append(row)
    return rows


def build_question(tab: Tab, row: Row, report: Report) -> dict | None:
    """Turn one question row into a question, or return None if it's held back."""
    cells = row.cells
    question, answer, source = cells["Question"], cells["Answer"], cells["Source"]

    if is_missing(answer):
        report.held_back.append((tab.name, row.number, "idea (no answer yet)"))
        return None
    if is_missing(source):
        report.held_back.append((tab.name, row.number, "needs a source"))
        return None

    wrong_text = cells["Wrong answers"]
    if wrong_text and wrong_text.casefold() == "automatic":
        report.problems.append(
            (tab.name, row.number, '"Automatic" wrong answers only work with "Park List: ..." answers; '
             "treated as no wrong answers")
        )
        wrong_text = None
    wrong_answers = split_list(wrong_text, ";")

    item = {"id": cells[ID_COLUMN], "tab": tab.name, "section": row.section}

    if question.casefold().startswith(CHOOSE_ALL.casefold()):
        answers = split_list(answer, ";")
        overlap = [a for a in answers if a.casefold() in {w.casefold() for w in wrong_answers}]
        for text in overlap:
            report.problems.append((tab.name, row.number, f'"{text}" is both a right and a wrong answer'))
        if len(answers) < 2:
            report.problems.append((tab.name, row.number, "a Choose all question with only one answer"))
        item |= {"kind": "chooseAll", "question": question[len(CHOOSE_ALL):].strip(), "answers": answers}
        ready = bool(wrong_answers)
    elif question.casefold().startswith(PUT_IN_ORDER.casefold()):
        answers = split_list(answer, ",")
        if len(answers) < 2:
            report.problems.append((tab.name, row.number, "a Put in order question with fewer than two items"))
        item |= {"kind": "putInOrder", "question": question[len(PUT_IN_ORDER):].strip(), "answers": answers}
        ready = len(answers) >= 2  # put-in-order doesn't need wrong answers
    else:
        for text in wrong_answers:
            if text.casefold() == answer.casefold():
                report.problems.append((tab.name, row.number, f'wrong answer "{text}" matches the right answer'))
        item |= {"kind": "single", "question": question, "answer": answer}
        ready = bool(wrong_answers)

    note = cells["Notes"]
    item |= {
        "wrongAnswers": wrong_answers,
        "note": None if is_missing(note) else note,
        "source": source,
        "readyForTrivia": ready,
    }
    return item


def build_park_list_questions(tab: Tab, row: Row, parks: list[dict], report: Report) -> list[dict]:
    """Turn one "Park List: <column>" row into one question per park."""
    cells = row.cells
    question, source = cells["Question"], cells["Source"]
    column = cells["Answer"][len(PARK_LIST_ANSWER):].strip()
    park_columns = {name for park in parks for name in park}

    if column not in park_columns:
        report.held_back.append((tab.name, row.number, f'not understood: Park List has no column called "{column}"'))
        return []
    if PARK_PLACEHOLDER not in question:
        report.held_back.append(
            (tab.name, row.number, f"not understood: put {PARK_PLACEHOLDER} in the question where the park name goes")
        )
        return []
    if is_missing(source):
        report.held_back.append((tab.name, row.number, "needs a source"))
        return []

    wrong_text = cells["Wrong answers"]
    automatic = bool(wrong_text) and wrong_text.casefold() == "automatic"
    wrong_answers = [] if automatic else split_list(wrong_text, ";")
    note = cells["Notes"]

    questions, skipped = [], []
    for park in parks:
        name = park["Park"]
        value = park.get(column)
        if value is None:
            skipped.append(name)
            continue
        item = {
            "id": f"{cells[ID_COLUMN]}-{park_slug(name)}",
            "tab": tab.name,
            "section": row.section,
            "kind": "single",
            "question": question.replace(PARK_PLACEHOLDER, name),
            "answer": value,
            "wrongAnswers": wrong_answers,
            "note": None if is_missing(note) else note,
            "source": source,
            "readyForTrivia": automatic or bool(wrong_answers),
            "park": name,
        }
        if automatic:
            item["wrongAnswersFrom"] = column  # the app picks other parks' values for this column
        questions.append(item)

    if skipped:
        report.held_back.append(
            (tab.name, row.number, f'{len(skipped)} park{"" if len(skipped) == 1 else "s"} skipped, '
             f'no "{column}" value: {", ".join(skipped)}')
        )
    return questions


def build_pair(tab: Tab, row: Row, park_names: list[str], report: Report) -> dict | None:
    """Turn one pairs row into a pair, or return None if it's held back."""
    cells = row.cells
    parks = split_list(cells["Park"], ";")
    if not parks:
        report.held_back.append((tab.name, row.number, "idea (no park yet)"))
        return None

    reasons = []
    unknown = [name for name in parks if name not in park_names]
    for name in unknown:
        close = difflib.get_close_matches(name, park_names, n=1)
        hint = f' (did you mean "{close[0]}"?)' if close else ""
        reasons.append(f'unknown park name "{name}"{hint}')
    if len(parks) > MAX_PARKS_PER_PAIR:
        reasons.append(f"{len(parks)} parks listed; the most is {MAX_PARKS_PER_PAIR}")
    if is_missing(cells["Source"]):
        reasons.append("needs a source")
    if reasons:
        report.held_back.append((tab.name, row.number, "; ".join(reasons)))
        return None

    note = cells["Notes"]
    return {
        "id": cells[ID_COLUMN],
        "section": row.section,
        "thing": cells["Thing"],
        "parks": parks,
        "note": None if is_missing(note) else note,
        "source": cells["Source"],
    }


def build_content(tabs: list[Tab], report: Report) -> dict:
    """Build everything that goes into content.json, and count what was included per tab."""
    park_tab = next((tab for tab in tabs if tab.kind == "park list"), None)
    if park_tab is None or park_tab.header_row is None:
        report.errors.append(f'No "{PARK_LIST_TAB}" tab with a "Park" column was found.')
        return {}
    parks = [park for park in read_table(park_tab) if "Park" in park]
    park_names = [park["Park"] for park in parks]
    for name in {n for n in park_names if park_names.count(n) > 1}:
        report.problems.append((PARK_LIST_TAB, None, f'"{name}" is listed more than once'))
    image_tab = next((tab for tab in tabs if tab.kind == "images"), None)
    images = read_table(image_tab) if image_tab else []

    questions, pairs = [], []
    for tab in tabs:
        if tab.kind == "questions":
            made = []
            for row in tab.rows:
                answer = row.cells["Answer"]
                if answer and answer.casefold().startswith(PARK_LIST_ANSWER.casefold()):
                    made += build_park_list_questions(tab, row, parks, report)
                else:
                    item = build_question(tab, row, report)
                    if item:
                        made.append(item)
            questions += made
            ready = sum(1 for q in made if q["readyForTrivia"])
            report.counts.append((tab.name, len(made), ready, held_count(report, tab)))
        elif tab.kind == "pairs":
            made = [pair for row in tab.rows if (pair := build_pair(tab, row, park_names, report))]
            pairs += made
            report.counts.append((tab.name, len(made), None, held_count(report, tab)))

    # Park List questions make IDs like q-7f3k-yellowstone. Make sure nothing clashes.
    seen = set()
    for item in questions + pairs:
        if item["id"] in seen:
            report.errors.append(f"ID {item['id']} would appear twice in content.json.")
        seen.add(item["id"])

    report.park_count, report.image_count = len(parks), len(images)
    return {
        "_comment": "Made by scripts/build_content.py from content/parks.xlsx. "
        "Don't edit by hand: change the Excel file and run `npm run content`.",
        "parks": parks,
        "questions": questions,
        "pairs": pairs,
        "images": images,
    }


def held_count(report: Report, tab: Tab) -> int:
    return sum(1 for name, _, _ in report.held_back if name == tab.name)


def to_json(content: dict) -> str:
    """Write content as JSON text. Same content always gives exactly the same text."""
    return json.dumps(content, indent=2, ensure_ascii=False) + "\n"


def read_old_json(json_path: Path, report: Report) -> dict:
    """Read the last content.json, if there is one, to compare against."""
    if not json_path.exists():
        return {}
    try:
        return json.loads(json_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        report.problems.append((str(json_path.name), None, "the old file isn't valid JSON, so it wasn't compared"))
        return {}


def old_ids(old: dict) -> set[str]:
    """Every ID in the last content.json, so a new ID never reuses one from a deleted row."""
    ids = set()
    for item in old.get("questions", []) + old.get("pairs", []):
        if "id" in item:
            ids.add(item["id"])
            ids.add("-".join(item["id"].split("-")[:2]))  # q-7f3k from q-7f3k-yellowstone
    return ids


def find_wording_changes(old: dict, content: dict, report: Report) -> None:
    """List questions whose wording changed since the last run. A backup check that IDs stayed put."""
    old_wording = {q["id"]: q.get("question") for q in old.get("questions", []) if "id" in q}
    for question in content["questions"]:
        before = old_wording.get(question["id"])
        if before is not None and before != question["question"]:
            report.wording_changes.append((question["id"], before, question["question"]))


# ---------------------------------------------------------------------------
# Saving
# ---------------------------------------------------------------------------


def save_safely(path: Path, write) -> None:
    """Write to a temporary file first, then swap it in, so a crash can't leave a half-written file."""
    handle, temp_name = tempfile.mkstemp(dir=path.parent, suffix=path.suffix)
    os.close(handle)
    try:
        if path.exists():
            shutil.copymode(path, temp_name)  # keep the file's permissions as they were
        else:
            os.chmod(temp_name, 0o644)  # the usual permissions: you can edit it, others can read it
        write(temp_name)
        os.replace(temp_name, path)
    finally:
        if os.path.exists(temp_name):
            os.remove(temp_name)


def write_text(text: str):
    def write(temp_name: str) -> None:
        Path(temp_name).write_text(text, encoding="utf-8")

    return write


# ---------------------------------------------------------------------------
# The whole run
# ---------------------------------------------------------------------------


def run(excel_path: Path = EXCEL_PATH, json_path: Path = JSON_PATH, check: bool = False) -> Report:
    """Do everything. Nothing is saved unless the whole run succeeds."""
    report = Report(check_mode=check)

    lock_file = excel_path.with_name("~$" + excel_path.name)
    if not check and lock_file.exists():
        report.errors.append(
            f"{excel_path.name} looks open in Excel. Close it first, so Excel doesn't overwrite the new IDs."
        )
        return report

    workbook = openpyxl.load_workbook(excel_path)
    tabs = classify_tabs(workbook, report)
    id_tabs = [tab for tab in tabs if tab.kind in ("questions", "pairs")]
    old = read_old_json(json_path, report)

    taken = find_duplicate_ids(id_tabs, report)
    if report.errors:
        return report
    ids_added = fill_ids(id_tabs, report, taken | old_ids(old), check)
    if report.errors:
        return report

    content = build_content(tabs, report)
    if report.errors:
        return report
    find_wording_changes(old, content, report)
    new_text = to_json(content)
    old_text = json_path.read_text(encoding="utf-8") if json_path.exists() else None

    if check:
        if old_text is None:
            report.errors.append(f"{json_path.name} doesn't exist. Run `npm run content`.")
        elif old_text != new_text:
            report.errors.append(
                f"{json_path.name} doesn't match the Excel file. Run `npm run content` and commit the result."
            )
        else:
            report.json_status = f"{json_path.name} matches the Excel file."
        return report

    if ids_added:
        save_safely(excel_path, workbook.save)
        report.excel_saved = True
    if old_text == new_text:
        report.json_status = f"{json_path.name} is already up to date (no changes)."
    else:
        json_path.parent.mkdir(parents=True, exist_ok=True)
        save_safely(json_path, write_text(new_text))
        report.json_status = f"Wrote {json_path.name}."
    return report


# ---------------------------------------------------------------------------
# The report
# ---------------------------------------------------------------------------


def row_ranges(numbers: list[int]) -> str:
    """[4, 5, 6, 9] -> "4-6, 9"."""
    ranges, start = [], None
    for i, number in enumerate(numbers):
        if start is None:
            start = number
        if i + 1 == len(numbers) or numbers[i + 1] != number + 1:
            ranges.append(str(start) if start == number else f"{start}-{number}")
            start = None
    return ", ".join(ranges)


def format_report(report: Report) -> str:
    lines = [f"Park Trivia content report{' (check mode: nothing is written)' if report.check_mode else ''}", ""]

    if report.errors:
        lines += ["ERRORS (nothing was written)"] + [f"  {error}" for error in report.errors] + [""]

    if report.counts:
        lines += ["Included", f"  {'Tab':<16}{'Included':>9}{'Trivia-ready':>14}{'Held back':>11}"]
        for tab, included, ready, held in report.counts:
            ready_text = "-" if ready is None else str(ready)
            lines.append(f"  {tab:<16}{included:>9}{ready_text:>14}{held:>11}")
        questions = sum(c[1] for c in report.counts if c[2] is not None)
        ready = sum(c[2] for c in report.counts if c[2] is not None)
        pairs = sum(c[1] for c in report.counts if c[2] is None)
        lines += [
            f"  Total: {questions} questions ({ready} ready for trivia), {pairs} pairs, "
            f"{report.park_count} parks, {report.image_count} images.",
            "",
        ]

    new_id_rows: dict[str, list[int]] = {}
    for tab, row, _ in report.new_ids:
        new_id_rows.setdefault(tab, []).append(row)

    # Each section: (title, how many, the lines to print)
    sections = [
        ("Held back", len(report.held_back),
         [f"  {tab} row {row}: {reason}" for tab, row, reason in report.held_back]),
        ("New IDs filled in", len(report.new_ids),
         [f"  {tab}: {'row' if len(rows) == 1 else 'rows'} {row_ranges(rows)} ({len(rows)})"
          for tab, rows in new_id_rows.items()]),
        ("Reference tabs ignored", len(report.reference_tabs),
         [f"  {name}" for name in report.reference_tabs]),
        ("Problems", len(report.problems),
         [f"  {tab}{f' row {row}' if row else ''}: {message}" for tab, row, message in report.problems]),
        ("Wording changed since the last content.json", len(report.wording_changes),
         [f"  {id_}:\n    was: {old}\n    now: {new}" for id_, old, new in report.wording_changes]),
    ]
    for title, count, items in sections:
        lines.append(f"{title} ({count})")
        lines += items or ["  none"]
        lines.append("")

    lines.append("Result")
    if report.excel_saved:
        lines.append(f"  Saved the new IDs into the Excel file ({len(report.new_ids)}).")
    if report.json_status:
        lines.append(f"  {report.json_status}")
    lines.append("  FAILED" if report.errors else "  OK")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build src/data/content.json from content/parks.xlsx.")
    parser.add_argument("--check", action="store_true", help="write nothing; fail if anything is out of date")
    args = parser.parse_args(argv)
    report = run(check=args.check)
    print(format_report(report))
    return 1 if report.errors else 0  # a non-zero exit code tells npm and GitHub that it failed


if __name__ == "__main__":
    sys.exit(main())

"""Tests for build_content.py. Run them with `npm run content:test`.

Each test builds a small Excel file in a temporary folder (pytest's `tmp_path`),
runs the script on it, and checks the result. The real content/parks.xlsx is never touched.
"""

import json
import re

import openpyxl
import pytest
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

import build_content

GRAY = PatternFill("solid", fgColor="FFE7E7E7")
QUESTION_HEADER = ["Question", "Answer", "Wrong answers", "Notes", "Source"]
PAIR_HEADER = ["Thing", "Park", "Notes", "Source"]
PARK_LIST = [
    ["Park", "State", "Year established", "Best time to visit"],
    ["Yellowstone", "Wyoming, Montana, Idaho", 1872, "Summer"],
    ["Yosemite", "California", 1890, None],
    ["Hawaiʻi Volcanoes", "Hawaii", 1916, "Any time"],
]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


class Section:
    """A gray section header row, like "Land and water"."""

    def __init__(self, title):
        self.title = title


def make_workbook(path, tabs):
    """Write an Excel file with one tab per entry in `tabs` ({tab name: list of rows})."""
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    for name, rows in tabs.items():
        sheet = workbook.create_sheet(name)
        for row_number, row in enumerate(rows, start=1):
            if isinstance(row, Section):
                sheet.cell(row_number, 1, row.title).fill = GRAY
            else:
                for column, value in enumerate(row, start=1):
                    sheet.cell(row_number, column, value)
    workbook.save(path)


def questions(*rows):
    """A question tab: the header row, then the given rows."""
    return [QUESTION_HEADER, *rows]


def with_park_list(tabs):
    return {**tabs, "Park List": PARK_LIST}


@pytest.fixture
def paths(tmp_path):
    """Where each test's Excel file and content.json go."""
    return tmp_path / "parks.xlsx", tmp_path / "content.json"


def build(paths, tabs=None, check=False):
    """Make the Excel file (if tabs are given), run the script, and return (report, content)."""
    excel, json_path = paths
    if tabs is not None:
        make_workbook(excel, tabs)
    report = build_content.run(excel, json_path, check=check)
    content = json.loads(json_path.read_text(encoding="utf-8")) if json_path.exists() else None
    return report, content


def by_question(content):
    return {q["question"]: q for q in content["questions"]}


def id_cells(excel, tab):
    """The values in the ID column of a tab, found by its header."""
    sheet = openpyxl.load_workbook(excel)[tab]
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value == "ID":
                return [sheet.cell(r, cell.column).value for r in range(cell.row + 1, sheet.max_row + 1)]
    return None


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------


def test_later_counts_as_blank(paths):
    report, content = build(paths, with_park_list({"General": questions(
        ["Idea with no answer?", None, None, None, None],  # row 2
        ["Answer says later?", "LATER", "a; b", None, "src"],  # row 3
        ["Source says later?", "Yes", "No", None, "Later"],  # row 4
        ["Source is blank?", "Yes", "No", None, None],  # row 5
        ["Wrong answers say later?", "Yes", "later", None, "src"],  # row 6
        ["Notes say later?", "Yes", "No", "later", "src"],  # row 7
    )}))

    assert report.held_back == [
        ("General", 2, "idea (no answer yet)"),
        ("General", 3, "idea (no answer yet)"),
        ("General", 4, "needs a source"),
        ("General", 5, "needs a source"),
    ]
    found = by_question(content)
    assert set(found) == {"Wrong answers say later?", "Notes say later?"}
    # No wrong answers yet: still included, for note cards, but not ready for trivia.
    assert found["Wrong answers say later?"]["wrongAnswers"] == []
    assert found["Wrong answers say later?"]["readyForTrivia"] is False
    # No note yet: included with no follow-up fact.
    assert found["Notes say later?"]["note"] is None
    assert found["Notes say later?"]["readyForTrivia"] is True


def test_three_kinds_of_tabs(paths):
    report, content = build(paths, {
        # The header isn't always in row 1.
        "General": [["Last updated:", "2026-12-13"], QUESTION_HEADER, ["Which park was first?", "Yellowstone",
                                                                       "Yosemite; Sequoia", None, "src"]],
        # A new park tab works without changing the script.
        "Zion": questions(["What is The Narrows?", "A slot canyon", "A lake; A road", None, "src"]),
        "Pairs": [PAIR_HEADER, ["Old Faithful", "Yellowstone", None, "src"]],
        "Park List": PARK_LIST,
        "Images": [["File name", "What it shows"], ["geyser.jpg", "Old Faithful"]],
        "Volcanic Resources": [["Location", "State"], ["Yellowstone National Park", "Wyoming"]],
    })

    assert not report.errors
    assert [q["tab"] for q in content["questions"]] == ["General", "Zion"]
    assert [p["thing"] for p in content["pairs"]] == ["Old Faithful"]
    assert content["parks"][0] == {
        "Park": "Yellowstone", "State": "Wyoming, Montana, Idaho", "Year established": "1872",
        "Best time to visit": "Summer",
    }
    assert "Best time to visit" not in content["parks"][1]  # blank cells are left out
    assert content["images"] == [{"File name": "geyser.jpg", "What it shows": "Old Faithful"}]
    assert report.reference_tabs == ["Volcanic Resources"]

    # The ID column goes on the header row (row 2 here), not row 1.
    sheet = openpyxl.load_workbook(paths[0])["General"]
    assert sheet.cell(2, 6).value == "ID"
    assert sheet.cell(1, 6).value is None


def test_section_headers(paths):
    report, content = build(paths, with_park_list({"General": questions(
        ["Before any section?", "A", "B", None, "src"],
        Section("Land and water"),
        ["First land question?", "A", "B", None, "src"],
        ["Second land question?", "A", "B", None, "src"],
        Section("Weather and sky"),
        ["An idea with no fill"],  # text only in the first column, but not gray: an idea, not a section
        ["Weather question?", "A", "B", None, "src"],
    )}))

    sections = {q["question"]: q["section"] for q in content["questions"]}
    assert sections == {
        "Before any section?": None,
        "First land question?": "Land and water",
        "Second land question?": "Land and water",
        "Weather question?": "Weather and sky",
    }
    assert ("General", 7, "idea (no answer yet)") in report.held_back
    # Section headers don't get IDs; every other row does.
    ids = dict(enumerate(id_cells(paths[0], "General"), start=2))  # Excel row number -> ID
    assert ids[3] is None and ids[6] is None  # the two section header rows
    assert all(ids[row] for row in (2, 4, 5, 7, 8))


def test_choose_all_and_put_in_order(paths):
    report, content = build(paths, with_park_list({"General": questions(
        ["Choose all: Which are in Utah?", "Zion; Arches", "Yosemite; Glacier", None, "src"],
        ["Put in order: Biggest first", "Wrangell-St. Elias, Gates of the Arctic, Denali", "later", None, "src"],
        ["Choose all: Which overlap?", "Zion; Arches", "arches; Glacier", None, "src"],  # row 4
        ["Which park was first?", "Yellowstone", "Yosemite; yellowstone", None, "src"],  # row 5
    )}))

    found = by_question(content)
    choose = found["Which are in Utah?"]  # the "Choose all:" prefix is removed
    assert choose["kind"] == "chooseAll"
    assert choose["answers"] == ["Zion", "Arches"]
    assert choose["wrongAnswers"] == ["Yosemite", "Glacier"]
    assert choose["readyForTrivia"] is True

    order = found["Biggest first"]
    assert order["kind"] == "putInOrder"
    assert order["answers"] == ["Wrangell-St. Elias", "Gates of the Arctic", "Denali"]
    assert order["readyForTrivia"] is True  # put in order doesn't need wrong answers

    assert found["Which park was first?"]["kind"] == "single"
    assert found["Which park was first?"]["answer"] == "Yellowstone"
    assert report.problems == [
        ("General", 4, '"Arches" is both a right and a wrong answer'),
        ("General", 5, 'wrong answer "yellowstone" matches the right answer'),
    ]


def test_numbers_become_text(paths):
    _, content = build(paths, with_park_list({"General": questions(
        ["How many parks are in Utah?", 5, "1; 3; 6", None, "src"],
        ["How many in Wyoming?", 2.0, 4, None, "src"],
    )}))
    found = by_question(content)
    assert found["How many parks are in Utah?"]["answer"] == "5"
    assert found["How many in Wyoming?"]["answer"] == "2"
    assert found["How many in Wyoming?"]["wrongAnswers"] == ["4"]
    assert content["parks"][0]["Year established"] == "1872"


def test_pairs(paths):
    report, content = build(paths, with_park_list({"Pairs": [
        PAIR_HEADER,
        Section("Water"),
        ["Snake River", "Yellowstone; Yosemite", None, "src"],  # row 3: two parks
        ["Kīlauea", "Hawaii Volcanoes", None, "src"],  # row 4: misspelled park
        ["Everywhere", "Yellowstone; Yosemite; Hawaiʻi Volcanoes; Zion", None, "src"],  # row 5: too many
        ["Half Dome", "Yosemite", "Granite.", "later"],  # row 6: no source
        ["Some idea"],  # row 7: no park yet
    ]}))

    assert content["pairs"] == [{
        "id": content["pairs"][0]["id"], "section": "Water", "thing": "Snake River",
        "parks": ["Yellowstone", "Yosemite"], "note": None, "source": "src",
    }]
    assert report.held_back == [
        ("Pairs", 4, 'unknown park name "Hawaii Volcanoes" (did you mean "Hawaiʻi Volcanoes"?)'),
        ("Pairs", 5, 'unknown park name "Zion"; 4 parks listed; the most is 3'),
        ("Pairs", 6, "needs a source"),
        ("Pairs", 7, "idea (no park yet)"),
    ]
    assert re.fullmatch(r"p-[a-z0-9]{4}", content["pairs"][0]["id"])


def test_multi_park_questions(paths):
    report, content = build(paths, with_park_list({"Multi-park": questions(
        ["What state is ___ in?", "Park List: State", "Automatic", None, "src"],  # row 2
        ["When is the best time to visit ___?", "Park List: Best time to visit", "Automatic", None, "src"],  # row 3
        ["What is the mascot of ___?", "Park List: Mascot", "Automatic", None, "src"],  # row 4
    )}))
    template_ids = id_cells(paths[0], "Multi-park")

    states = [q for q in content["questions"] if q["question"].startswith("What state")]
    assert [q["id"] for q in states] == [
        f"{template_ids[0]}-yellowstone", f"{template_ids[0]}-yosemite", f"{template_ids[0]}-hawaii-volcanoes",
    ]
    assert states[0]["question"] == "What state is Yellowstone in?"
    assert states[0]["answer"] == "Wyoming, Montana, Idaho"
    assert states[0]["park"] == "Yellowstone"
    assert states[0]["wrongAnswersFrom"] == "State"
    assert states[0]["readyForTrivia"] is True

    # Parks with a blank value are skipped.
    best_times = [q["park"] for q in content["questions"] if q["question"].startswith("When")]
    assert best_times == ["Yellowstone", "Hawaiʻi Volcanoes"]
    assert ("Multi-park", 3, '1 park skipped, no "Best time to visit" value: Yosemite') in report.held_back
    assert ("Multi-park", 4, 'not understood: Park List has no column called "Mascot"') in report.held_back


def test_ids_are_filled_and_never_changed(paths):
    excel, _ = paths
    report, _ = build(paths, with_park_list({
        "General": [
            [*QUESTION_HEADER, "ID"],
            ["Kept?", "A", "B", None, "src", "q-keep"],
            ["Filled in?", "A", "B", None, "src", None],
        ],
        "Pairs": [PAIR_HEADER, ["Half Dome", "Yosemite", None, "src"]],  # no ID column yet
    }))

    general_ids = id_cells(excel, "General")
    pair_ids = id_cells(excel, "Pairs")
    assert general_ids[0] == "q-keep"
    assert re.fullmatch(r"q-[a-z0-9]{4}", general_ids[1])
    assert re.fullmatch(r"p-[a-z0-9]{4}", pair_ids[0])
    assert openpyxl.load_workbook(excel)["Pairs"].cell(1, 5).value == "ID"  # added on the far right
    assert [(tab, row) for tab, row, _ in report.new_ids] == [("General", 3), ("Pairs", 2)]
    assert report.excel_saved

    # A second run changes nothing, and doesn't save the Excel file.
    before = excel.read_bytes()
    report, _ = build(paths)
    assert report.new_ids == []
    assert not report.excel_saved
    assert excel.read_bytes() == before


def test_saving_ids_keeps_formatting(paths):
    excel, _ = paths
    make_workbook(excel, with_park_list({"General": questions(
        Section("Land and water"),
        ["Which park is lowest?", "Death Valley", "Everglades", None, "src"],
    )}))
    workbook = openpyxl.load_workbook(excel)
    sheet = workbook["General"]
    sheet.column_dimensions["A"].width = 55
    for cell in sheet[1]:
        cell.font = Font(bold=True)  # a bold header row
    sheet["B3"].comment = Comment("Checked on the NPS site.", "Josh")
    sheet.freeze_panes = "A2"
    workbook.save(excel)

    report, _ = build(paths)
    assert report.excel_saved

    sheet = openpyxl.load_workbook(excel)["General"]
    assert sheet.column_dimensions["A"].width == 55
    assert sheet["A1"].font.bold
    assert sheet["F1"].value == "ID" and sheet["F1"].font.bold  # the new header matches its neighbor
    assert sheet["A2"].fill.fgColor.rgb == "FFE7E7E7"
    assert sheet["B3"].comment.text == "Checked on the NPS site."
    assert sheet.freeze_panes == "A2"
    assert sheet["A3"].value == "Which park is lowest?"


def test_duplicate_ids_stop_everything(paths):
    excel, json_path = paths
    make_workbook(excel, with_park_list({
        "General": [[*QUESTION_HEADER, "ID"], ["First?", "A", "B", None, "src", "q-same"],
                    ["Blank ID?", "A", "B", None, "src", None]],
        "Yellowstone": [[*QUESTION_HEADER, "ID"], ["Copied?", "A", "B", None, "src", "q-same"]],
    }))
    before = excel.read_bytes()

    report, content = build(paths)

    assert len(report.errors) == 1
    assert "q-same" in report.errors[0]
    assert "General row 2" in report.errors[0] and "Yellowstone row 2" in report.errors[0]
    assert excel.read_bytes() == before  # no IDs were filled in
    assert content is None  # no content.json was written


def test_check_mode(paths):
    excel, json_path = paths
    tabs = with_park_list({"General": questions(["Which park was first?", "Yellowstone", "Yosemite", None, "src"])})

    # Before the first real run: blank IDs and no content.json. Check mode fails and writes nothing.
    make_workbook(excel, tabs)
    before = excel.read_bytes()
    report, content = build(paths, check=True)
    assert report.errors == ["General row 2: blank ID. Run `npm run content` to fill it in."]
    assert excel.read_bytes() == before and content is None

    # After a real run, check mode passes.
    build(paths)
    report, _ = build(paths, check=True)
    assert report.errors == []

    # content.json edited by hand (or out of date): check mode fails.
    good_json = json_path.read_text(encoding="utf-8")
    json_path.write_text(good_json.replace("Yellowstone", "Yelowstone"), encoding="utf-8")
    report, _ = build(paths, check=True)
    assert "doesn't match the Excel file" in report.errors[0]
    json_path.write_text(good_json, encoding="utf-8")

    # A new row added to Excel but the script wasn't run: check mode fails, and nothing is written.
    workbook = openpyxl.load_workbook(excel)
    workbook["General"].append(["Which park is newest?", "Chiricahua", "Zion", None, "src"])
    workbook.save(excel)
    before = excel.read_bytes()
    report, _ = build(paths, check=True)
    assert report.errors == ["General row 3: blank ID. Run `npm run content` to fill it in."]
    assert excel.read_bytes() == before
    assert json_path.read_text(encoding="utf-8") == good_json


def test_reports_wording_changes(paths):
    excel, _ = paths
    build(paths, with_park_list({"General": questions(["Which park was first?", "Yellowstone", "Yosemite", None, "src"])}))
    workbook = openpyxl.load_workbook(excel)
    workbook["General"]["A2"] = "Which was the first national park?"
    workbook.save(excel)

    report, _ = build(paths)

    question_id = id_cells(excel, "General")[0]
    assert report.wording_changes == [(question_id, "Which park was first?", "Which was the first national park?")]


def test_refuses_to_run_while_open_in_excel(paths):
    excel, json_path = paths
    make_workbook(excel, with_park_list({"General": questions(["Which park was first?", "Yellowstone", "Yosemite", None, "src"])}))
    (excel.parent / "~$parks.xlsx").write_text("lock")  # Excel makes this file while the workbook is open
    before = excel.read_bytes()

    report, content = build(paths)

    assert "looks open in Excel" in report.errors[0]
    assert excel.read_bytes() == before and content is None


def test_same_content_gives_identical_json(paths):
    """No timestamps, fixed order: running twice gives byte-for-byte the same file, so git diffs stay clean."""
    _, json_path = paths
    build(paths, with_park_list({"General": questions(["Which park was first?", "Yellowstone", "Yosemite", None, "src"])}))
    first = json_path.read_bytes()
    report, _ = build(paths)
    assert json_path.read_bytes() == first
    assert "already up to date" in report.json_status

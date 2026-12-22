import json

import docx
import openpyxl
import pptx
import pytest
from docx.oxml import OxmlElement
from pptx.util import Inches

from numtie import numbers
from numtie.check import ConfigError, run
from numtie.cli import main


@pytest.mark.parametrize("text,cell,ok", [
    ("15.8%", 0.15833, True),
    ("15.8%", 0.1589, False),
    ("$1.2m", 1_234_000, True),
    ("$1.2m", 1_260_000, False),
    ("6.2 billion", 6_234_000_000, True),
    ("1,234", 1234.4, True),
    ("1,23,456", 123456, True),
    ("-3", -3, True),
    ("12", 13, False),
])
def test_matching(text, cell, ok):
    assert numbers.matches(numbers.parse(text), cell) is ok


@pytest.mark.parametrize("text", ["", "about 5", "5 to 6", "n/a", "3 months"])
def test_not_a_number(text):
    assert numbers.parse(text) is None


def make(tmp_path, sentence="Late flights fell to 12.2% this year.", cell=0.1221, extra=""):
    book = openpyxl.Workbook()
    book.active.title = "Summary"
    book.active["B2"] = cell
    book.active["B3"] = 4200
    book.save(tmp_path / "data.xlsx")

    report = docx.Document()
    report.add_paragraph(sentence)
    table = report.add_table(rows=2, cols=2)
    for r, row in enumerate([["Region", "Sales"], ["North", "4,200"]]):
        for c, value in enumerate(row):
            table.cell(r, c).text = value
    report.save(tmp_path / "report.docx")

    deck = pptx.Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(0, 0, Inches(6), Inches(1)).text_frame.text = "Sales reached 4.2k"
    deck.save(tmp_path / "deck.pptx")

    (tmp_path / "numtie.toml").write_text('''
workbook = "data.xlsx"

[[figure]]
name = "late share"
cell = "Summary!B2"
file = "report.docx"
text = "Late flights fell to {} this year"

[[figure]]
name = "north sales"
cell = "Summary!B3"
file = "report.docx"
row = "North"
column = "Sales"

[[figure]]
name = "deck sales"
cell = "Summary!B3"
file = "deck.pptx"
text = "Sales reached {}"
''' + extra, encoding="utf-8")
    return tmp_path / "numtie.toml"


def test_all_match(tmp_path):
    config = make(tmp_path)
    assert [r.ok for r in run(config)] == [True, True, True]
    assert main([str(config)]) == 0


def test_stale_number_fails_with_location(tmp_path):
    config = make(tmp_path, cell=0.1374)
    bad = [r for r in run(config) if not r.ok]
    assert [(r.figure, r.where) for r in bad] == [("late share", "paragraph 1")]
    assert main([str(config)]) == 1


def test_reworded_sentence_does_not_pass_silently(tmp_path):
    results = run(make(tmp_path, sentence="Lateness dropped to 12.2%."))
    assert results[0].ok is False and results[0].message == "not found in the document"


def test_longer_number_is_not_cut_short(tmp_path):
    config = make(tmp_path, sentence="Total 12,500 units", extra='''
[[figure]]
cell = "Summary!B3"
file = "report.docx"
text = "Total {}"
''')
    assert run(config)[-1].message.startswith("says 12,500,")


def test_text_cell_is_a_setup_error(tmp_path):
    config = make(tmp_path, cell="pending")
    with pytest.raises(ConfigError):
        run(config)
    assert main([str(config)]) == 2


def single(tmp_path, build, template, cell=200):
    """One Word document built by `build`, one figure found by `template`."""
    book = openpyxl.Workbook()
    book.active.title = "S"
    book.active["A1"] = cell
    book.save(tmp_path / "d.xlsx")
    report = docx.Document()
    build(report)
    report.save(tmp_path / "r.docx")
    (tmp_path / "n.toml").write_text(
        f'workbook="d.xlsx"\n[[figure]]\ncell="S!A1"\nfile="r.docx"\ntext="{template}"\n',
        encoding="utf-8")
    return run(tmp_path / "n.toml")


@pytest.mark.parametrize("written", [
    "200 crore", "200 lakh", "200B", "200 percent", "200 trillion", "200-250",
    "200 to 250", "200x", "200 000", "200th",
])
def test_a_part_of_a_larger_quantity_never_passes(tmp_path, written):
    results = single(tmp_path, lambda r: r.add_paragraph("Total: " + written), "Total: {}")
    assert not any(r.ok for r in results)


def test_digits_after_a_space_never_pass(tmp_path):
    results = single(tmp_path, lambda r: r.add_paragraph("2 200 units"), "{} units")
    assert not any(r.ok for r in results)


@pytest.mark.parametrize("text,cell", [
    ("(200)", -200), ("2 crore", 20_000_000), ("1.5 lakh", 150_000), ("5B", 5e9),
    ("12 per cent", 0.12),
])
def test_more_ways_of_writing(text, cell):
    assert numbers.matches(numbers.parse(text), cell)


def test_header_and_table_text_are_read(tmp_path):
    def build(r):
        r.sections[0].header.paragraphs[0].text = "Total: 200 units"
        r.add_table(1, 1).cell(0, 0).text = "Total: 200 units"
    results = single(tmp_path, build, "Total: {} units")
    assert sorted(r.where for r in results if r.ok) == ["header", "text in a table"]


def test_tracked_insertion_is_checked(tmp_path):
    def build(r):
        paragraph = r.add_paragraph("Total: ")
        inserted, run_, text = OxmlElement("w:ins"), OxmlElement("w:r"), OxmlElement("w:t")
        text.text = "999"
        run_.append(text)
        inserted.append(run_)
        paragraph._p.append(inserted)
        paragraph.add_run(" units")
    results = single(tmp_path, build, "Total: {} units")
    assert [r.message for r in results] == ["says 999, S!A1 is 200"]


def test_curly_apostrophe(tmp_path):
    results = single(tmp_path, lambda r: r.add_paragraph("Today’s total is 200."),
                     "Today's total is {}.")
    assert [r.ok for r in results] == [True]


@pytest.mark.parametrize("old,new", [
    ('file = "report.docx"\ntext', 'file = "report.docx"\ncolum = "x"\ntext'),
    ('"Summary!B2"', '"Summary!B2:B3"'),
    ('"Summary!B2"', '"Nope!B2"'),
    ('"data.xlsx"', '"missing.xlsx"'),
])
def test_setup_mistakes_exit_2(tmp_path, capsys, old, new):
    config = make(tmp_path)
    config.write_text(config.read_text(encoding="utf-8").replace(old, new, 1), encoding="utf-8")
    assert main([str(config)]) == 2
    assert capsys.readouterr().err.startswith("numtie: ")


@pytest.mark.parametrize("name", ["data.xlsx", "report.docx", "deck.pptx"])
def test_corrupt_file_is_reported_not_crashed(tmp_path, capsys, name):
    config = make(tmp_path)
    (tmp_path / name).write_text("junk")
    assert main([str(config)]) == 2
    assert name in capsys.readouterr().err


def test_json_output(tmp_path, capsys):
    assert main([str(make(tmp_path)), "--json"]) == 0
    assert [r["ok"] for r in json.loads(capsys.readouterr().out)] == [True, True, True]

"""Compare each figure listed in the config with the spreadsheet."""
import re
import tomllib
from dataclasses import dataclass
from pathlib import Path

import openpyxl

from . import documents, numbers


class ConfigError(Exception):
    pass


@dataclass
class Result:
    ok: bool
    figure: str
    file: str
    where: str
    message: str


def _cell(book, ref: str) -> float:
    sheet, _, address = ref.rpartition("!")
    sheet = sheet.strip("'")
    if sheet not in book.sheetnames or not re.fullmatch(r"\$?[A-Za-z]{1,3}\$?[1-9]\d*", address):
        raise ConfigError(f"cell {ref!r}: write one cell as Sheet!B2, using an existing sheet name")
    value = book[sheet][address].value
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ConfigError(
            f"cell {ref!r} holds {value!r}, not a number. If it is a formula, "
            "open and save the workbook in Excel so the result is stored.")
    return value


_QUOTES = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"'})


def _clean(text: str) -> str:
    """One kind of space and quote mark, so Word's autocorrect does not break a template."""
    return " ".join(text.translate(_QUOTES).split())


def _from_text(content, template: str):
    """Yield (where, written number) for every place the sentence appears."""
    before, marker, after = _clean(template).partition("{}")
    if not marker or "{}" in after or not (before or after):
        raise ConfigError(f"text {template!r} needs exactly one {{}} and some words around it")
    left = re.escape(before) if before else numbers.NOT_PART_OF_MORE_BEFORE
    right = re.escape(after) if after else numbers.NOT_PART_OF_MORE_AFTER
    pattern = re.compile(left + f"({numbers.NUMBER})" + r"(?!\d|[.,]\d)" + right, re.IGNORECASE)
    for where, text in content.paragraphs:
        for found in pattern.finditer(_clean(text)):
            yield where, found.group(1)


def _from_table(content, row: str, column: str):
    """Yield (where, cell text) for every table with that row label and column header."""
    for where, rows in content.tables:
        if not rows:
            continue
        header = [_clean(c).lower() for c in rows[0]]
        if _clean(column).lower() not in header:
            continue
        index = header.index(_clean(column).lower())
        for cells in rows[1:]:
            if cells and _clean(cells[0]).lower() == _clean(row).lower() and index < len(cells):
                yield where, _clean(cells[index])


def _load(reader, path: Path):
    """Read a file, turning any library error into one clear message."""
    if not path.is_file():
        raise ConfigError(f"{path.name}: file not found at {path}")
    try:
        return reader(path)
    except Exception as error:  # openpyxl, python-docx and python-pptx each raise their own
        reason = f"{type(error).__name__}: {error}"
        raise ConfigError(f"{path.name}: cannot read it ({reason})") from error


def _validate(config) -> list[dict]:
    figures = config.get("figure")
    if not isinstance(config.get("workbook"), str) or not isinstance(figures, list) or not figures:
        raise ConfigError("the config needs a 'workbook' and at least one [[figure]]")
    unknown = set(config) - {"workbook", "figure"}
    if unknown:
        raise ConfigError(f"unknown setting: {', '.join(sorted(unknown))}")
    for figure in figures:
        name = figure.get("name") or figure.get("cell", "?")
        unknown = set(figure) - {"name", "cell", "file", "text", "row", "column"}
        if unknown:
            listed = ", ".join(sorted(unknown))
            raise ConfigError(f"figure {name!r} has an unknown setting: {listed}")
        if not all(isinstance(v, str) for v in figure.values()):
            raise ConfigError(f"figure {name!r}: every setting must be text in quotes")
        if "cell" not in figure or "file" not in figure:
            raise ConfigError(f"figure {name!r} needs 'cell' and 'file'")
        table = {"row", "column"} & set(figure)
        if ("text" in figure and table) or ("text" not in figure and len(table) != 2):
            raise ConfigError(f"figure {name!r} needs either 'text', or both 'row' and 'column'")
    return figures


def run(config_path) -> list[Result]:
    config_path = Path(config_path)
    base = config_path.parent
    if not config_path.is_file():
        raise ConfigError(f"no config file at {config_path}")
    with open(config_path, "rb") as handle:
        config = tomllib.load(handle)
    figures = _validate(config)

    book = _load(lambda p: openpyxl.load_workbook(p, data_only=True), base / config["workbook"])
    cache, results = {}, []
    for figure in figures:
        name = figure.get("name") or figure["cell"]
        value = _cell(book, figure["cell"])
        file = figure["file"]
        if file not in cache:
            cache[file] = _load(documents.read, base / file)
        found = list(_from_text(cache[file], figure["text"]) if "text" in figure
                     else _from_table(cache[file], figure["row"], figure["column"]))
        # A figure that cannot be found fails, so a reworded sentence never passes silently.
        if not found:
            results.append(Result(False, name, file, "-", "not found in the document"))
        for where, text in found:
            written = numbers.parse(text)
            if written is None:
                results.append(Result(False, name, file, where, f"{text!r} is not a number"))
                continue
            ok = numbers.matches(written, value)
            results.append(Result(ok, name, file, where,
                                  f"says {written.text}, {figure['cell']} is {value:.10g}"))
    return results

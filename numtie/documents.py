"""Pull paragraphs and tables, with a readable location, out of .docx and .pptx."""
from dataclasses import dataclass, field

import docx
import pptx
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from pptx.enum.shapes import MSO_SHAPE_TYPE

_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


@dataclass
class Content:
    paragraphs: list[tuple[str, str]] = field(default_factory=list)        # (where, text)
    tables: list[tuple[str, list[list[str]]]] = field(default_factory=list)  # (where, rows)


def read(path) -> Content:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return _read_docx(path)
    if suffix == ".pptx":
        return _read_pptx(path)
    raise ValueError("only .docx and .pptx files are supported")


def _ancestors(element):
    parent = element.getparent()
    while parent is not None:
        yield parent
        parent = parent.getparent()


def _hidden(element) -> bool:
    """Old copies Word keeps in the file: moved-away text and fallback drawings."""
    return any(a.tag in (_FALLBACK, qn("w:moveFrom"), qn("w:del")) for a in _ancestors(element))


def _paragraph_text(paragraph) -> str:
    """The text as it reads with tracked changes accepted."""
    parts = []
    for element in paragraph.iter(qn("w:t"), qn("w:tab"), qn("w:br"), qn("w:noBreakHyphen")):
        owner = next(a for a in _ancestors(element) if a.tag == qn("w:p"))
        if owner is not paragraph or _hidden(element):
            continue  # text of a nested text box is read with its own paragraph
        if element.tag == qn("w:t"):
            parts.append(element.text or "")
        elif element.tag == qn("w:noBreakHyphen"):
            parts.append("-")
        elif element.getparent().tag == qn("w:r"):
            parts.append(" ")
    return "".join(parts)


def _read_docx(path) -> Content:
    document = docx.Document(str(path))
    content = Content()
    parts = [("", document.element.body)]
    for relation in document.part.rels.values():
        if relation.reltype in (RT.HEADER, RT.FOOTER):
            label = "header" if relation.reltype == RT.HEADER else "footer"
            parts.append((label, relation.target_part.element))

    tables = 0
    for label, root in parts:
        number = 0
        for paragraph in root.iter(qn("w:p")):
            if _hidden(paragraph):
                continue
            inside = {a.tag for a in _ancestors(paragraph)}
            if label:
                where = label
            elif qn("w:txbxContent") in inside:
                where = "text box"
            elif qn("w:tc") in inside:
                where = "text in a table"
            else:
                number += 1
                where = f"paragraph {number}"
            content.paragraphs.append((where, _paragraph_text(paragraph)))
        for table in root.iter(qn("w:tbl")):
            if _hidden(table):
                continue
            tables += 1
            rows = [[" ".join(_paragraph_text(p) for p in cell.iter(qn("w:p")) if not _hidden(p))
                     for cell in row.iter(qn("w:tc"))]
                    for row in table.findall(qn("w:tr"))]
            content.tables.append((label or f"table {tables}", rows))
    return content


def _read_pptx(path) -> Content:
    content = Content()

    def walk(shapes, where):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(shape.shapes, where)
            elif shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    content.paragraphs.append((where, paragraph.text))
            elif getattr(shape, "has_table", False):
                rows = [[c.text for c in row.cells] for row in shape.table.rows]
                content.tables.append((where, rows))

    for i, slide in enumerate(pptx.Presentation(str(path)).slides, 1):
        walk(slide.shapes, f"slide {i}")
    return content

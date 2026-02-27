from typing import List

from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph

def iter_block_items(doc):
    parent = doc._element.body
    for child in parent.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, doc)
        elif isinstance(child, CT_Tbl):
            yield Table(child, doc)

def para_style_name(p: Paragraph) -> str:
    try:
        return (p.style.name or "").strip()
    except Exception:
        return ""

def style_is(style_name: str, accepted: set) -> bool:
    return (style_name or "").lower() in accepted

def table_to_matrix(tbl: Table) -> List[List[str]]:
    mat = []
    for row in tbl.rows:
        cells = []
        for cell in row.cells:
            text = "\n".join([p.text for p in cell.paragraphs])
            cells.append(text)
        mat.append(cells)
    return mat

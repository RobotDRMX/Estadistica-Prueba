import sys
import docx

path = sys.argv[1]
d = docx.Document(path)

def iter_block_items(parent):
    from docx.document import Document
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table, _Cell
    from docx.text.paragraph import Paragraph

    if isinstance(parent, Document):
        parent_elm = parent.element.body
    elif isinstance(parent, _Cell):
        parent_elm = parent._tc
    else:
        raise ValueError("unsupported parent")

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)

idx = 0
for block in iter_block_items(d):
    idx += 1
    if block.__class__.__name__ == "Paragraph":
        text = block.text.strip()
        style = block.style.name if block.style else ""
        if text:
            print(f"[P{idx}][{style}] {text}")
    else:
        print(f"[TABLA {idx}]")
        for r_i, row in enumerate(block.rows):
            cells = [c.text.strip().replace("\n"," | ") for c in row.cells]
            print(f"  fila{r_i}: " + " || ".join(cells))

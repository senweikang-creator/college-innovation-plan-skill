"""Independent inline images in fixed, borderless Word tables. No document I/O."""
from pathlib import Path
from PIL import Image
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def _prop(parent, tag, **attrs):
    node = OxmlElement('w:' + tag)
    for key, value in attrs.items():
        node.set(qn('w:' + key), str(value))
    parent.append(node)
    return node


def add_figure_group(document, images, caption, *, width_cm=16, max_height_cm=5,
                     keep_group=True, caption_size_pt=10.5):
    """images: sequence of {'path':..., 'label':..., optional 'max_width_cm':...}.

    Caller verifies identities, captions, source order, section width and page fit.
    One image gets no sublabel. More than one gets a/b/... on separate rows.
    keep_group=False permits breaks only between image+label pairs.
    Does not save, overwrite or modify existing tables. Returns the new table.
    """
    images = list(images)
    if not images or not caption.strip() or width_cm <= 0 or max_height_cm <= 0:
        raise ValueError('Nonempty images/caption and positive dimensions required')
    if len(images) > 26:
        raise ValueError('Split more than 26 images into meaningfully named groups')
    # Validate every input before mutating the document.
    dimensions = []
    for item in images:
        if len(images) > 1 and not str(item.get('label', '')).strip():
            raise ValueError('Each image in a multi-image group needs a subcaption')
        if float(item.get('max_width_cm', width_cm)) <= 0:
            raise ValueError('max_width_cm must be positive')
        with Image.open(Path(item['path'])) as im:
            dimensions.append(im.size)
    section = document.sections[-1]
    usable = (section.page_width - section.left_margin - section.right_margin) / 360000
    if width_cm > usable + 0.01:
        raise ValueError('Table width exceeds the current section text area')
    cols = 1 if len(images) == 1 else 2
    pairs = [list(range(i, min(i + cols, len(images)))) for i in range(0, len(images), cols)]
    rows = 2 if cols == 1 else 2 * len(pairs) + 1
    table = document.add_table(rows=rows, cols=cols)
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table._tbl.tblPr.find(qn('w:tblW')).set(qn('w:type'), 'dxa')
    table._tbl.tblPr.find(qn('w:tblW')).set(qn('w:w'), str(round(width_cm / 2.54 * 1440)))
    for col in table.columns:
        col.width = Cm(width_cm / cols)
    for row in table.rows:
        _prop(row._tr.get_or_add_trPr(), 'cantSplit')
        for cell in row.cells:
            cell.width = Cm(width_cm / cols)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    borders = _prop(table._tbl.tblPr, 'tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        _prop(borders, edge, val='nil')
    margins = _prop(table._tbl.tblPr, 'tblCellMar')
    for edge, val in [('top', 25), ('bottom', 25), ('left', 70), ('right', 70)]:
        _prop(margins, edge, w=val, type='dxa')
    for pair_no, ids in enumerate(pairs):
        ir = pair_no * 2
        if cols == 2 and len(ids) == 1:
            table.cell(ir, 0).merge(table.cell(ir, 1))
            table.cell(ir + 1, 0).merge(table.cell(ir + 1, 1))
        for col_no, index in enumerate(ids):
            cell = table.cell(ir, col_no)
            # Leave renderer tolerance beyond nominal cell padding. Some Word
            # importers apply inherited table padding as well as explicit padding.
            available = width_cm / (cols if len(ids) == cols else 1) - .8
            if available <= 0:
                raise ValueError('Cell is too narrow for a readable figure')
            w, h = dimensions[index]
            target_w = min(available, float(images[index].get('max_width_cm', available)), max_height_cm * w / h)
            cell.paragraphs[0].add_run().add_picture(str(images[index]['path']), width=Cm(target_w))
            if cols == 2:
                table.cell(ir + 1, col_no).paragraphs[0].add_run(f'（{chr(97 + index)}）{images[index]["label"]}')
    last = table.rows[-1].cells[0]
    if cols == 2:
        last = last.merge(table.rows[-1].cells[1])
    last.paragraphs[0].add_run(caption)
    for row_index, row in enumerate(table.rows):
        for cell in dict.fromkeys(row.cells):
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                fmt = p.paragraph_format
                fmt.space_before = Pt(0)
                fmt.space_after = Pt(0)
                fmt.first_line_indent = Cm(0)
                fmt.left_indent = Cm(0)
                fmt.right_indent = Cm(0)
                fmt.line_spacing = 1.0
                fmt.keep_together = True
                # Chain whole group, or each image/label pair; retain caption with final pair.
                fmt.keep_with_next = row_index < rows - 1 and (keep_group or row_index % 2 == 0 or row_index == rows - 2)
                for run in p.runs:
                    run.font.size = Pt(caption_size_pt)
                    _prop(run._r.get_or_add_rPr(), 'spacing', val=0)
    return table

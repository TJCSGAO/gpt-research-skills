'''Clean report builder. Requires python-docx. Only MathML input needs Office XSL.'''
from functools import lru_cache
from itertools import chain
from pathlib import Path
import os

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from lxml import etree as ET


def _w(tag, **attrs):
    node = OxmlElement('w:' + tag)
    for key, value in attrs.items():
        node.set(qn('w:' + key), str(value))
    return node


def _black_type(rpr):
    # The built-in styles use theme attributes that can override explicit names.
    fonts = rpr.get_or_add_rFonts()
    fonts.attrib.clear()
    for slot in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
        fonts.set(qn('w:' + slot), 'SimSun' if slot == 'eastAsia' else 'Times New Roman')
    color = rpr.get_or_add_color()
    color.attrib.clear()
    color.set(qn('w:val'), '000000')


def _page_number(section):
    p = section.footer.paragraphs[0]
    p.style = 'Footer'
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
    p.add_run()._r.append(_w('fldChar', fldCharType='begin'))
    code = _w('instrText')
    code.set(qn('xml:space'), 'preserve')
    code.text = ' PAGE '
    p.add_run()._r.append(code)
    p.add_run()._r.append(_w('fldChar', fldCharType='separate'))
    p.add_run('1')  # Cached result for readers that do not evaluate fields.
    p.add_run()._r.append(_w('fldChar', fldCharType='end'))


def new_document(body_pt=12):
    '''Return a new single-column A4 Document. Pass body_pt=10.5 for 五号.'''
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(25.4)
    section.top_margin = section.bottom_margin = Mm(25.4)
    section.footer_distance = Mm(12.7)
    styles = doc.styles
    for link in ('Hyperlink', 'FollowedHyperlink'):
        if link not in styles:
            styles.add_style(link, WD_STYLE_TYPE.CHARACTER).element.get_or_add_rPr()

    defaults = styles.element.xpath('w:docDefaults/w:rPrDefault/w:rPr')[0]
    defaults.find(qn('w:lang')).set(qn('w:eastAsia'), 'zh-CN')
    for tag in ('w:sz', 'w:szCs'):
        defaults.find(qn(tag)).set(qn('w:val'), str(round(2 * body_pt)))
    styles['Normal'].paragraph_format.space_after = Pt(0)
    sizes = {'Normal': body_pt, 'Title': 16, 'Subtitle': body_pt, 'Caption': body_pt,
             'Footer': 10.5, **{f'Heading {n}': max(body_pt, 15-n) for n in range(1, 10)}}
    for name, size in sizes.items():
        style = styles[name]
        heading = name.startswith('Heading ') or name in ('Title', 'Subtitle')
        for old in style.element.xpath('w:pPr/w:pBdr | w:rPr'):
            old.getparent().remove(old)
        style.font.size, style.font.bold, style.font.italic = Pt(size), heading, False
        fmt = style.paragraph_format
        fmt.line_spacing = 1.0 if name == 'Footer' else 1.5
        if heading:
            fmt.space_before, fmt.space_after = Pt(10), Pt(6)
            fmt.keep_with_next = True
        if name in ('Title', 'Subtitle', 'Caption'):
            fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER

    _black_type(defaults)
    for prop in styles.element.xpath("w:style[@w:type='paragraph' or @w:type='character']/w:rPr"):
        _black_type(prop)
    _page_number(section)
    return doc


def add_three_line_table(doc, headers, rows):
    '''Append a table with a repeating header. Rows may be an iterator.'''
    headers = tuple(headers)
    if not headers:
        raise ValueError('At least one column is required')
    table = doc.add_table(rows=0, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    borders = _w('tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        visible = edge in ('top', 'bottom')
        borders.append(_w(edge, val='single' if visible else 'nil', sz=8, color='000000'))
    table._tbl.tblPr.insert_element_before(borders, 'w:tblLayout', 'w:tblLook')
    for i, values in enumerate(chain((headers,), rows)):
        values = tuple(values)
        if len(values) != len(headers):
            raise ValueError(f'Row {i} has {len(values)} cells, expected {len(headers)}')
        row = table.add_row()
        if i == 0:
            row._tr.get_or_add_trPr().append(_w('tblHeader'))
        for cell, value in zip(row.cells, values):
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run('' if value is None else str(value)).bold = (i == 0)
            if i == 0:
                rule = _w('tcBorders')
                rule.append(_w('bottom', val='single', sz=4, color='000000'))
                cell._tc.get_or_add_tcPr().append(rule)
    return table


@lru_cache(maxsize=1)
def _math_transform(xsl_path):
    if xsl_path is None:
        roots = [Path(os.environ[k]) for k in ('ProgramFiles', 'ProgramFiles(x86)') if k in os.environ]
        xsl_path = next((p for d in roots for sub in ('root/Office16', 'Office16', 'Office15')
                         if (p := d/'Microsoft Office'/sub/'MML2OMML.XSL').is_file()), None)
    if xsl_path is None:
        raise FileNotFoundError('Pass the local Office MML2OMML.XSL as xsl_path or supply m:oMath.')
    return ET.XSLT(ET.parse(str(xsl_path)), access_control=ET.XSLTAccessControl.DENY_ALL)


def add_equation(doc, xml, *, xsl_path=None):
    '''Insert a centered, editable display equation from MathML or one OMML m:oMath.'''
    parser = ET.XMLParser(resolve_entities=False, no_network=True)
    math = ET.fromstring(xml.encode('utf-8') if isinstance(xml, str) else xml, parser)
    if math.tag == '{http://www.w3.org/1998/Math/MathML}math':
        math = _math_transform(xsl_path)(math).getroot()
    if math is None or math.tag != qn('m:oMath') or not len(math):
        raise ValueError('Expected MathML math or native m:oMath XML')
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    display = OxmlElement('m:oMathPara')
    display.append(math)
    para._p.append(display)
    return para

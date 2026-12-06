"""Builds the test fixtures in test/fixtures. Needs python-docx and LibreOffice (soffice).
Docxwise fixtures (docxwise-*.docx) are copied from Docxwise's own test output (npm test in the docxwise repo)."""
import base64, os, subprocess, tempfile, copy
from docx import Document
from docx.shared import Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = os.path.join(os.path.dirname(__file__), '..', 'test', 'fixtures')
PNG = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP4z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==')

def hyperlink(par, url, text):
    part = par.part
    rid = part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), rid)
    r = OxmlElement('w:r'); t = OxmlElement('w:t'); t.text = text; r.append(t); h.append(r); par._p.append(h)

_rev = [100]

def tracked(par, kind, text, author='Editor'):
    _rev[0] += 1
    el = OxmlElement('w:' + kind); el.set(qn('w:id'), str(_rev[0])); el.set(qn('w:author'), author); el.set(qn('w:date'), '2026-12-01T10:00:00Z')
    r = OxmlElement('w:r'); t = OxmlElement('w:delText' if kind == 'del' else 'w:t'); t.text = text
    t.set(qn('xml:space'), 'preserve'); r.append(t); el.append(r); par._p.append(el)

from docx.oxml import parse_xml
OMML = parse_xml('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>A</m:t></m:r><m:r><m:t>=</m:t></m:r><m:r><m:t>π</m:t></m:r><m:sSup><m:e><m:r><m:t>r</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>')

def python_docx_fixture():
    d = Document()
    d.core_properties.title = 'Quarterly Report'
    d.core_properties.author = 'Test Author'
    d.add_heading('Quarterly Report', 0)
    d.add_heading('Summary', 1)
    p = d.add_paragraph('Plain text with ')
    p.add_run('bold').bold = True
    p.add_run(', ')
    p.add_run('italic').italic = True
    p.add_run(' and ')
    r = p.add_run('both'); r.bold = True; r.italic = True
    p.add_run('. Special chars: *star* _under_ #tag [x] $5 a|b.')
    d.add_heading('Details', 2)
    d.add_paragraph('First bullet', style='List Bullet')
    d.add_paragraph('Second bullet', style='List Bullet')
    d.add_paragraph('Nested bullet', style='List Bullet 2')
    d.add_paragraph('Step one', style='List Number')
    d.add_paragraph('Step two', style='List Number')
    d.add_paragraph('Intro quote line', style='Quote')
    t = d.add_table(rows=3, cols=2)
    for i, row in enumerate([('Name', 'Value'), ('Alpha', '1'), ('Beta', '2')]):
        for j, v in enumerate(row): t.cell(i, j).text = v
    lp = d.add_paragraph('See ')
    hyperlink(lp, 'https://example.com/docs', 'the docs')
    lp.add_run(' for more.')
    img = tempfile.NamedTemporaryFile(suffix='.png', delete=False); img.write(PNG); img.close()
    d.add_picture(img.name, width=Inches(1))
    cp = d.add_paragraph('Price was ')
    tracked(cp, 'del', '10 dollars')
    tracked(cp, 'ins', '12 dollars')
    cp.add_run(' per seat.')
    cm = d.add_paragraph('Needs review: ')
    rr = cm.add_run('this sentence')
    d.add_comment(rr, text='Check the number', author='Reviewer', initials='RV')
    mp = d.add_paragraph('Area: ')
    mp._p.append(OMML)
    d.add_heading('Code', 2)
    d.add_paragraph('def hello():', style='Normal').runs[0].font.name = 'Consolas'
    d.add_paragraph('    return 1', style='Normal').runs[0].font.name = 'Consolas'
    d.save(os.path.join(OUT, 'python-docx-basic.docx'))

HTML = """<html><head><meta charset="utf-8"><title>LibreOffice sample</title></head><body>
<h1>Meeting notes</h1><p>Agenda for <b>Monday</b> and <i>Tuesday</i>.</p>
<h2>Decisions</h2><ol><li>Ship v1</li><li>Hire<ol><li>Designer</li></ol></li></ol>
<ul><li>Coffee</li><li>Tea</li></ul>
<table border="1"><tr><th>Owner</th><th>Task</th></tr><tr><td>Ann</td><td>Budget</td></tr></table>
<p>Visit <a href="https://formchime.com/">FormChime</a>.</p></body></html>"""

def libreoffice_fixture():
    tmp = tempfile.mkdtemp()
    src = os.path.join(tmp, 'libreoffice-notes.html')
    open(src, 'w', encoding='utf-8').write(HTML)
    subprocess.run(['soffice', '--headless', '--convert-to', 'docx:MS Word 2007 XML', '--outdir', OUT, src], check=True, capture_output=True, timeout=180)

if __name__ == '__main__':
    os.makedirs(OUT, exist_ok=True)
    python_docx_fixture()
    libreoffice_fixture()
    open(os.path.join(OUT, 'not-a-docx.docx'), 'wb').write(b'hello, this is plain text')
    open(os.path.join(OUT, 'old-word.doc'), 'wb').write(bytes.fromhex('d0cf11e0a1b11ae1') + b'\0' * 64)
    print('fixtures written')

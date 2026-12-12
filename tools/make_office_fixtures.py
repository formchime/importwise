"""Write Word-shaped and Google Docs-shaped .docx fixtures.

The text is original. These files are not exports of a third-party document.
python-docx writes a simpler package than Microsoft Word or Google Docs, so this
script builds the OOXML those two actually write:

- Word: theme fonts, Heading/Title/List Paragraph/Quote styles, hybrid multilevel
  numbering (Symbol bullets), gridBefore on vertically merged rows, HYPERLINK
  fields, comment markers, tracked insertions and deletions, AlternateContent
  pictures, footnote and endnote separators, page breaks and lastRenderedPageBreak.
- Google Docs: Arial runs split into spans, heading outline levels on the
  paragraph, list numbering only via numbering.xml (including startOverride and
  checklist glyphs), highlight as run shading, floating pictures, bookmark names
  like h.agenda01, and non-breaking spaces.

Needs only Python 3.
"""
import base64
import os
import zipfile
import xml.etree.ElementTree as ET

OUT = os.path.join(os.path.dirname(__file__), '..', 'test', 'fixtures')
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
RED_PNG = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==')
BLUE_PNG = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==')

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'v': 'urn:schemas-microsoft-com:vml',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
}


def esc(text):
    return (text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            .replace('"', '&quot;'))


def xml_decl(body):
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body


def check(name, text):
    try:
        ET.fromstring(text.encode('utf-8') if isinstance(text, str) else text)
    except ET.ParseError as e:
        raise SystemExit(f'{name} is not well-formed XML: {e}') from e


def pack(path, parts, media):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, 'w') as z:
        for name, data in parts.items():
            raw = data if isinstance(data, bytes) else data.encode('utf-8')
            if name.endswith('.xml') or name.endswith('.rels'):
                check(name, raw)
            info = zipfile.ZipInfo(name)
            info.date_time = (2026, 6, 1, 9, 0, 0)
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, raw)
        for name, blob in media.items():
            info = zipfile.ZipInfo(name)
            info.date_time = (2026, 6, 1, 9, 0, 0)
            info.compress_type = zipfile.ZIP_STORED
            z.writestr(info, blob)


def rels(pairs):
    """pairs: (id, type, target, external)"""
    rows = []
    for rid, typ, target, external in pairs:
        mode = ' TargetMode="External"' if external else ''
        rows.append(f'<Relationship Id="{rid}" Type="{typ}" Target="{esc(target)}"{mode}/>')
    return xml_decl(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + ''.join(rows) + '</Relationships>')


def content_types(overrides, png=True):
    defaults = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    if png:
        defaults.append('<Default Extension="png" ContentType="image/png"/>')
    overs = [f'<Override PartName="{part}" ContentType="{ctype}"/>' for part, ctype in overrides]
    return xml_decl(
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        + ''.join(defaults + overs) + '</Types>')


def core(title, subject):
    return xml_decl(
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
        ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"'
        ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{esc(title)}</dc:title>'
        '<dc:creator>FormChime</dc:creator>'
        '<cp:lastModifiedBy>Editor</cp:lastModifiedBy>'
        f'<dc:subject>{esc(subject)}</dc:subject>'
        '<dcterms:created xsi:type="dcterms:W3CDTF">2026-06-01T09:00:00Z</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-06-02T15:30:00Z</dcterms:modified>'
        '</cp:coreProperties>')


def t(text, preserve=None):
    if preserve is None:
        preserve = text.startswith(' ') or text.endswith(' ') or '  ' in text
    space = ' xml:space="preserve"' if preserve else ''
    return f'<w:t{space}>{esc(text)}</w:t>'


def rpr(inner):
    return f'<w:rPr>{inner}</w:rPr>' if inner else ''


def run(text, props='', preserve=None):
    return f'<w:r>{rpr(props)}{t(text, preserve)}</w:r>'


def p(inner, ppr=''):
    return f'<w:p>{ppr}{inner}</w:p>'


def ppr(inner):
    return f'<w:pPr>{inner}</w:pPr>' if inner else ''


def style_ppr(style):
    return ppr(f'<w:pStyle w:val="{style}"/>')


# ---------- pictures ----------

def drawing_body(rid, alt, doc_id, anchor):
    """The drawing element only. Callers wrap it in a run. Word's fallback must not nest another run."""
    frame = (
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251658240"'
        ' behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        '<wp:extent cx="914400" cy="914400"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        if anchor else
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        '<wp:extent cx="914400" cy="914400"/>'
    )
    close = '</wp:anchor>' if anchor else '</wp:inline>'
    name = f'image{doc_id}.png' if anchor else f'Picture {doc_id}'
    return (
        '<w:drawing>' + frame
        + f'<wp:docPr id="{doc_id}" name="{name}" descr="{esc(alt)}"/>'
        '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic><pic:nvPicPr>'
        f'<pic:cNvPr id="{doc_id}" name="{name}" descr="{esc(alt)}"/>'
        '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>'
        f'<a:blip r:embed="{rid}"/>'
        '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        '</pic:pic></a:graphicData></a:graphic>' + close + '</w:drawing>'
    )


def drawing_anchor(rid, alt, doc_id):
    """Google Docs exports pictures as floating anchors, not inline drawings."""
    return f'<w:r>{drawing_body(rid, alt, doc_id, True)}</w:r>'


def word_picture(rid, alt):
    """Word wraps the drawing in AlternateContent and keeps a VML fallback of the same image."""
    fallback = (
        '<w:pict><v:shape style="width:12pt;height:12pt">'
        f'<v:imagedata r:id="{rid}" title="{esc(alt)}"/>'
        '</v:shape></w:pict>'
    )
    return (
        '<w:r><mc:AlternateContent>'
        f'<mc:Choice Requires="wps">{drawing_body(rid, alt, 1, False)}</mc:Choice>'
        f'<mc:Fallback>{fallback}</mc:Fallback>'
        '</mc:AlternateContent></w:r>'
    )


# ---------- Word ----------

WORD_NS = (
    f'<w:document xmlns:w="{NS["w"]}" xmlns:r="{NS["r"]}" xmlns:wp="{NS["wp"]}"'
    f' xmlns:a="{NS["a"]}" xmlns:pic="{NS["pic"]}" xmlns:wps="{NS["wps"]}"'
    f' xmlns:v="{NS["v"]}" xmlns:mc="{NS["mc"]}" xmlns:w14="{NS["w14"]}" mc:Ignorable="w14">'
)


def word_styles():
    def heading(n, size, before):
        return (
            f'<w:style w:type="paragraph" w:styleId="Heading{n}">'
            f'<w:name w:val="heading {n}"/>'
            '<w:basedOn w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>'
            f'<w:pPr><w:keepNext/><w:spacing w:before="{before}" w:after="80"/>'
            f'<w:outlineLvl w:val="{n - 1}"/></w:pPr>'
            f'<w:rPr><w:b/><w:bCs/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr>'
            '</w:style>'
        )
    body = (
        '<w:styles xmlns:w="%s">' % W
        + '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"'
        ' w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>'
        '<w:sz w:val="22"/><w:szCs w:val="22"/>'
        '<w:lang w:val="en-US" w:eastAsia="zh-TW" w:bidi="ar-SA"/>'
        '</w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/></w:style>'
        + heading(1, 32, 360) + heading(2, 26, 280) + heading(3, 24, 240) + heading(4, 22, 200)
        + '<w:style w:type="paragraph" w:styleId="Title">'
        '<w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/>'
        '<w:pPr><w:spacing w:after="80"/></w:pPr>'
        '<w:rPr><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="ListParagraph">'
        '<w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/>'
        '<w:uiPriority w:val="34"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Quote">'
        '<w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:qFormat/>'
        '<w:pPr><w:ind w:left="720"/></w:pPr>'
        '<w:rPr><w:i/><w:iCs/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="Hyperlink">'
        '<w:name w:val="Hyperlink"/>'
        '<w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="Strong">'
        '<w:name w:val="Strong"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="Emphasis">'
        '<w:name w:val="Emphasis"/><w:rPr><w:i/><w:iCs/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="FootnoteReference">'
        '<w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="FootnoteText">'
        '<w:name w:val="footnote text"/><w:basedOn w:val="Normal"/>'
        '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="EndnoteReference">'
        '<w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="EndnoteText">'
        '<w:name w:val="endnote text"/><w:basedOn w:val="Normal"/></w:style>'
        '<w:style w:type="character" w:styleId="CommentReference">'
        '<w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="CommentText">'
        '<w:name w:val="annotation text"/><w:basedOn w:val="Normal"/></w:style>'
        '</w:styles>'
    )
    return xml_decl(body)


def lvl(ilvl, fmt, text, start='1', font=None):
    fonts = ''
    if font:
        fonts = f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:hint="default"/></w:rPr>'
    return (
        f'<w:lvl w:ilvl="{ilvl}"><w:start w:val="{start}"/>'
        f'<w:numFmt w:val="{fmt}"/><w:lvlText w:val="{esc(text)}"/>'
        '<w:lvlJc w:val="left"/><w:suff w:val="space"/>'
        f'<w:pPr><w:ind w:left="{720 * (int(ilvl) + 1)}" w:hanging="360"/></w:pPr>'
        f'{fonts}</w:lvl>'
    )


def abstract(aid, nsid, multi, levels):
    return (
        f'<w:abstractNum w:abstractNumId="{aid}">'
        f'<w:nsid w:val="{nsid}"/><w:multiLevelType w:val="{multi}"/>'
        f'<w:tmpl w:val="{nsid}"/>'
        + ''.join(levels) + '</w:abstractNum>'
    )


def num(nid, aid, start_override=None):
    extra = ''
    if start_override is not None:
        extra = (
            '<w:lvlOverride w:ilvl="0">'
            f'<w:startOverride w:val="{start_override}"/>'
            '</w:lvlOverride>'
        )
    return f'<w:num w:numId="{nid}"><w:abstractNumId w:val="{aid}"/>{extra}</w:num>'


def word_numbering():
    bullets = abstract('0', 'A1B2C3D4', 'hybridMultilevel', [
        lvl(0, 'bullet', '\uf0b7', font='Symbol'),
        lvl(1, 'bullet', '\uf0a7', font='Symbol'),
        lvl(2, 'bullet', '\uf0b7', font='Symbol'),
    ])
    numbers = abstract('1', '0F1E2D3C', 'hybridMultilevel', [
        lvl(0, 'decimal', '%1.'),
        lvl(1, 'decimal', '%2.'),
        lvl(2, 'decimal', '%3.'),
    ])
    body = (
        f'<w:numbering xmlns:w="{W}">'
        + bullets + numbers
        + num(1, 0) + num(2, 1) + num(3, 1, 4)
        + '</w:numbering>'
    )
    return xml_decl(body)


def list_ppr(num_id, ilvl, style='ListParagraph'):
    return ppr(
        f'<w:pStyle w:val="{style}"/>'
        f'<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>'
    )


def bookmark(bid, name, inner):
    return (
        f'<w:bookmarkStart w:id="{bid}" w:name="{esc(name)}"/>'
        + inner
        + f'<w:bookmarkEnd w:id="{bid}"/>'
    )


def hyperlink_field(url, label):
    """Word stores many links as a HYPERLINK field: begin, instrText, separate, result, end."""
    link_rpr = '<w:rStyle w:val="Hyperlink"/>'
    instr = f' HYPERLINK "{url}" '
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve">{esc(instr)}</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + run(label, link_rpr)
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def hyperlink(rid, inner, anchor=None):
    attrs = f' r:id="{rid}"' if rid else ''
    if anchor:
        attrs += f' w:anchor="{esc(anchor)}"'
    return f'<w:hyperlink{attrs}>{inner}</w:hyperlink>'


def note_ref(kind, nid):
    style = 'FootnoteReference' if kind == 'footnote' else 'EndnoteReference'
    tag = 'footnoteReference' if kind == 'footnote' else 'endnoteReference'
    return (
        f'<w:r><w:rPr><w:rStyle w:val="{style}"/>'
        '<w:vertAlign w:val="superscript"/></w:rPr>'
        f'<w:{tag} w:id="{nid}"/></w:r>'
    )


def comment_around(cid, inner):
    return (
        f'<w:commentRangeStart w:id="{cid}"/>'
        + inner
        + f'<w:commentRangeEnd w:id="{cid}"/>'
        + '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>'
        f'<w:commentReference w:id="{cid}"/></w:r>'
    )


def revision(kind, rid, author, inner):
    tag = 'ins' if kind == 'ins' else 'del'
    text_tag = 'w:t' if kind == 'ins' else 'w:delText'
    # inner is plain text
    return (
        f'<w:{tag} w:id="{rid}" w:author="{esc(author)}" w:date="2026-06-01T12:00:00Z">'
        f'<w:r><{text_tag} xml:space="preserve">{esc(inner)}</{text_tag}></w:r>'
        f'</w:{tag}>'
    )


def checkbox_p(checked, label):
    val = '1' if checked else '0'
    glyph = '☒' if checked else '☐'
    state_on = '2612'
    state_off = '2610'
    return p(
        '<w:sdt><w:sdtPr>'
        '<w14:checkbox>'
        f'<w14:checked w14:val="{val}"/>'
        f'<w14:checkedState w14:val="{state_on}" w14:font="MS Gothic"/>'
        f'<w14:uncheckedState w14:val="{state_off}" w14:font="MS Gothic"/>'
        '</w14:checkbox></w:sdtPr>'
        f'<w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic"/></w:rPr>{t(glyph)}</w:r></w:sdtContent>'
        '</w:sdt>'
        + run(' ' + label, preserve=True)
    )


def tc(blocks, span=1, vmerge=None):
    bits = []
    if span > 1:
        bits.append(f'<w:gridSpan w:val="{span}"/>')
    if vmerge == 'restart':
        bits.append('<w:vMerge w:val="restart"/>')
    elif vmerge == 'continue':
        bits.append('<w:vMerge/>')
    pr = f'<w:tcPr>{"".join(bits)}</w:tcPr>' if bits else ''
    return f'<w:tc>{pr}{"".join(blocks)}</w:tc>'


def tr(cells, before=0, header=False):
    bits = []
    if header:
        bits.append('<w:tblHeader/>')
    if before:
        bits.append(f'<w:gridBefore w:val="{before}"/>')
    pr = f'<w:trPr>{"".join(bits)}</w:trPr>' if bits else ''
    return f'<w:tr>{pr}{"".join(cells)}</w:tr>'


def word_table():
    """Three columns. The last row omits the vertically merged cell and uses gridBefore."""
    def para(text):
        return p(run(text))
    rows = [
        tr([
            tc([para('Topic')]),
            tc([para('Owner')]),
            tc([para('Status')]),
        ], header=True),
        tr([
            tc([para('Budget')]),
            tc([para('Finance')]),
            tc([para('Open')]),
        ]),
        tr([
            tc([para('Launch')], vmerge='restart'),
            tc([para('Marketing')], span=2),
        ]),
        tr([
            tc([para('Design')]),
            tc([para('a|b')]),
        ], before=1),
    ]
    grid = '<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>'
    tblpr = '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:firstRow="1" w:noHBand="1"/></w:tblPr>'
    return f'<w:tbl>{tblpr}{grid}{"".join(rows)}</w:tbl>'


def cjk_run(text, props, lang):
    fonts = (
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei" w:cs="Times New Roman"'
        ' w:hint="eastAsia"/>'
        f'<w:lang w:val="en-US" w:eastAsia="{lang}" w:bidi="ar-SA"/>'
    )
    return run(text, fonts + props)


def word_document():
    b = '<w:b/><w:bCs/>'
    i = '<w:i/><w:iCs/>'
    overview = (
        run('The \u201cquoted\u201d total isn\u2019t fi')
        + '<w:proofErr w:type="spellStart"/>'
        + run('nal \u2014 see ')
        + '<w:proofErr w:type="spellEnd"/>'
        + run('SECRET', '<w:vanish/>')
        + run('the notes\u2026 ')
        + run('bold', b)
        + run(', ')
        + run('italic', i)
        + run(', ')
        + run('both', b + i)
        + run(', ')
        + run('struck', '<w:dstrike/>')
        + run(' and ')
        + run('marked', '<w:highlight w:val="yellow"/>')
        + run('.')
    )
    styles_sentence = (
        run('Use the ')
        + run('Strong', '<w:rStyle w:val="Strong"/>')
        + run(' style and the ')
        + run('Emphasis', '<w:rStyle w:val="Emphasis"/>')
        + run(' style.')
    )
    scripts = (
        run('Water is H')
        + run('2', '<w:vertAlign w:val="subscript"/>')
        + run('O and the note is x')
        + run('2', '<w:vertAlign w:val="superscript"/>')
        + run('. The ')
        + run('final', '<w:u w:val="single"/>')
        + run(' copy is filed.')
    )
    cjk = (
        cjk_run('中文段落：這是', '', 'zh-TW')
        + cjk_run('粗體', '<w:bCs/>', 'zh-TW')
        + cjk_run('與', '', 'zh-TW')
        + cjk_run('斜體', '<w:iCs/>', 'zh-TW')
        + cjk_run('。', '', 'zh-TW')
        + cjk_run('日本語の文章です。', '', 'ja-JP')
        + cjk_run('한국어 문장입니다.', '', 'ko-KR')
    )
    bullets = [
        (0, 'Draft the note'),
        (0, 'Review the note'),
        (1, 'Check the figures'),
        (2, 'Check the axes'),
        (1, 'Check the dates'),
        (0, 'Send the note'),
    ]
    numbers = [
        (0, 'Collect sources'),
        (0, 'Write the draft'),
        (1, 'Open with the result'),
        (1, 'Add the table'),
        (0, 'Publish'),
    ]
    follow = [(0, 'Follow-up one'), (0, 'Follow-up two')]
    link_para = (
        run('See ')
        + hyperlink_field('https://example.com/guide?lang=en&topic=import', 'the guide')
        + run(' and the ')
        + hyperlink(None, run('Overview', '<w:rStyle w:val="Hyperlink"/>'), anchor='Overview')
        + run(' section. Read')
        + hyperlink('rIdNotes', run(' the notes ', '<w:rStyle w:val="Hyperlink"/>', preserve=True))
        + run('today. ')
        + hyperlink(None, run('Return', '<w:rStyle w:val="Hyperlink"/>'), anchor='_GoBack')
        + run(' to the start.')
    )
    # A formatting change is not an insertion: the current run is bold, the old rPr is empty.
    approved = run(
        'approved',
        '<w:b/><w:bCs/>'
        '<w:rPrChange w:id="30" w:author="Editor" w:date="2026-06-01T12:00:00Z"><w:rPr/></w:rPrChange>',
    )
    page_split = run('Before the break') + '<w:r><w:br w:type="page"/></w:r>' + run('After the break')
    rendered = (
        run('Line one continues ', preserve=True)
        + '<w:r><w:lastRenderedPageBreak/>' + t('onto the same paragraph.') + '</w:r>'
    )
    body = [
        p(bookmark(0, '_GoBack', run('Quarterly update')), style_ppr('Title')),
        p(bookmark(1, 'Overview', run('Overview')), style_ppr('Heading1')),
        p(overview),
        p(styles_sentence),
        p(scripts),
        p(cjk),
        p(run('Work items'), style_ppr('Heading2')),
    ]
    body += [p(run(text), list_ppr(1, ilvl)) for ilvl, text in bullets]
    body += [p(run(text), list_ppr(2, ilvl)) for ilvl, text in numbers]
    body += [p(run(text), list_ppr(3, ilvl)) for ilvl, text in follow]
    body += [
        checkbox_p(False, 'Write the summary'),
        checkbox_p(True, 'Send the summary'),
        p(run('Figures'), style_ppr('Heading3')),
        word_table(),
        p(word_picture('rIdImage', 'Red square')),
        p(run('References'), ppr(
            '<w:pStyle w:val="Heading4"/><w:pageBreakBefore/>'
        )),
        p(run('Ship the update on Monday.'), style_ppr('Quote')),
        p(page_split),
        p(rendered),
        p(link_para),
        p(run('The total excludes tax') + note_ref('footnote', 1) + run('. See the end note') + note_ref('endnote', 1) + run('.')),
        p(run('Please review the ') + comment_around(0, run('total')) + run(' before Friday.', preserve=True)),
        p(run('The draft is ') + approved + run(' for release.')),
        p(
            run('The price was ')
            + revision('del', 11, 'Editor', '10 dollars')
            + revision('ins', 12, 'Editor', '12 dollars')
            + run(' per seat.')
        ),
        p(run('total = 12', '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>')),
        '<w:sectPr>'
        '<w:headerReference w:type="default" r:id="rIdHeader"/>'
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
        '</w:sectPr>',
    ]
    return xml_decl(WORD_NS + '<w:body>' + ''.join(body) + '</w:body></w:document>')


def separator_note(tag, nid, typ):
    return (
        f'<w:{tag} w:type="{typ}" w:id="{nid}"><w:p>'
        f'<w:r><w:{ "separator" if typ == "separator" else "continuationSeparator"}/></w:r>'
        '</w:p>'
        f'</w:{tag}>'
    )


def word_footnotes():
    body = (
        f'<w:footnotes xmlns:w="{W}">'
        + separator_note('footnote', '-1', 'separator')
        + separator_note('footnote', '0', 'continuationSeparator')
        + '<w:footnote w:id="1"><w:p>'
        '<w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>'
        '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/><w:vertAlign w:val="superscript"/></w:rPr>'
        '<w:footnoteRef/></w:r>'
        + run(' Tax is listed in the appendix, with ', preserve=True)
        + run('emphasis', '<w:i/><w:iCs/>')
        + run('.')
        + '</w:p></w:footnote></w:footnotes>'
    )
    return xml_decl(body)


def word_endnotes():
    body = (
        f'<w:endnotes xmlns:w="{W}">'
        + separator_note('endnote', '-1', 'separator')
        + separator_note('endnote', '0', 'continuationSeparator')
        + '<w:endnote w:id="1"><w:p>'
        '<w:pPr><w:pStyle w:val="EndnoteText"/></w:pPr>'
        '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/><w:vertAlign w:val="superscript"/></w:rPr>'
        '<w:endnoteRef/></w:r>'
        + run(' Filed with the clerk.', preserve=True)
        + '</w:p></w:endnote></w:endnotes>'
    )
    return xml_decl(body)


def word_comments():
    body = (
        f'<w:comments xmlns:w="{W}">'
        '<w:comment w:id="0" w:author="Reviewer" w:date="2026-06-01T12:00:00Z" w:initials="R">'
        '<w:p><w:pPr><w:pStyle w:val="CommentText"/></w:pPr>'
        '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>'
        + run('Check the total against the ledger.')
        + '</w:p></w:comment></w:comments>'
    )
    return xml_decl(body)


def header(text):
    return xml_decl(
        f'<w:hdr xmlns:w="{W}"><w:p>'
        + run(text)
        + '</w:p></w:hdr>'
    )


def word_settings():
    return xml_decl(
        f'<w:settings xmlns:w="{W}"><w:trackRevisions/></w:settings>'
    )


DOC_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
STYLES_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml'
NUM_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'
FN_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'
EN_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml'
CM_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
HD_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
SET_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'
CORE_TYPE = 'application/vnd.openxmlformats-package.core-properties+xml'
RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
PT = 'http://schemas.openxmlformats.org/package/2006/relationships/'


def write_word():
    parts = {
        '[Content_Types].xml': content_types([
            ('/word/document.xml', DOC_TYPE),
            ('/word/styles.xml', STYLES_TYPE),
            ('/word/numbering.xml', NUM_TYPE),
            ('/word/footnotes.xml', FN_TYPE),
            ('/word/endnotes.xml', EN_TYPE),
            ('/word/comments.xml', CM_TYPE),
            ('/word/header1.xml', HD_TYPE),
            ('/word/settings.xml', SET_TYPE),
            ('/docProps/core.xml', CORE_TYPE),
        ]),
        '_rels/.rels': rels([
            ('rId1', RT + 'officeDocument', 'word/document.xml', False),
            ('rId2', PT + 'metadata/core-properties', 'docProps/core.xml', False),
        ]),
        'docProps/core.xml': core('Quarterly update', 'Fixture'),
        'word/document.xml': word_document(),
        'word/styles.xml': word_styles(),
        'word/numbering.xml': word_numbering(),
        'word/footnotes.xml': word_footnotes(),
        'word/endnotes.xml': word_endnotes(),
        'word/comments.xml': word_comments(),
        'word/header1.xml': header('CONFIDENTIAL HEADER'),
        'word/settings.xml': word_settings(),
        'word/_rels/document.xml.rels': rels([
            ('rIdStyles', RT + 'styles', 'styles.xml', False),
            ('rIdNumbering', RT + 'numbering', 'numbering.xml', False),
            ('rIdFootnotes', RT + 'footnotes', 'footnotes.xml', False),
            ('rIdEndnotes', RT + 'endnotes', 'endnotes.xml', False),
            ('rIdComments', RT + 'comments', 'comments.xml', False),
            ('rIdHeader', RT + 'header', 'header1.xml', False),
            ('rIdSettings', RT + 'settings', 'settings.xml', False),
            ('rIdImage', RT + 'image', 'media/image1.png', False),
            ('rIdNotes', RT + 'hyperlink', 'https://example.com/notes', True),
        ]),
    }
    pack(os.path.join(OUT, 'word-export.docx'), parts, {'word/media/image1.png': RED_PNG})


# ---------- Google Docs ----------

G_FONT = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'


def g_run(text, props='', preserve=None, east=False):
    fonts = (
        '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Noto Sans CJK SC" w:cs="Arial" w:hint="eastAsia"/>'
        if east else G_FONT
    )
    return run(text, fonts + props, preserve)


def g_styles():
    def heading(n, size):
        return (
            f'<w:style w:type="paragraph" w:styleId="Heading{n}">'
            f'<w:name w:val="heading {n}"/>'
            '<w:basedOn w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>'
            f'<w:pPr><w:outlineLvl w:val="{n - 1}"/>'
            f'<w:spacing w:before="{360 if n == 1 else 200}" w:after="80"/></w:pPr>'
            f'<w:rPr>{G_FONT}<w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr>'
            '</w:style>'
        )
    body = (
        f'<w:styles xmlns:w="{W}">'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/>'
        '<w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr>'
        f'<w:rPr>{G_FONT}<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Title">'
        '<w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/>'
        '<w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr>'
        f'<w:rPr>{G_FONT}<w:sz w:val="52"/><w:szCs w:val="52"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Subtitle">'
        '<w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/>'
        f'<w:rPr>{G_FONT}<w:sz w:val="28"/><w:color w:val="666666"/></w:rPr></w:style>'
        + heading(1, 40) + heading(2, 32) + heading(3, 28) + heading(4, 24)
        + '<w:style w:type="character" w:styleId="Hyperlink">'
        '<w:name w:val="Hyperlink"/>'
        '<w:rPr><w:color w:val="1155CC"/><w:u w:val="single"/></w:rPr></w:style>'
        '</w:styles>'
    )
    return xml_decl(body)


def g_numbering():
    numbers = abstract('1', '00AA11BB', 'multilevel', [
        lvl(0, 'decimal', '%1.'),
        lvl(1, 'lowerLetter', '%2.'),
        lvl(2, 'lowerRoman', '%3.'),
    ])
    bullets = abstract('2', '22CC33DD', 'multilevel', [
        lvl(0, 'bullet', '●'),
        lvl(1, 'bullet', '○'),
        lvl(2, 'bullet', '■'),
    ])
    mixed = abstract('3', '44EE55FF', 'multilevel', [
        lvl(0, 'decimal', '%1.'),
        lvl(1, 'bullet', '●'),
    ])
    unchecked = abstract('4', '66AB77CD', 'multilevel', [
        lvl(0, 'bullet', '☐'),
        lvl(1, 'bullet', '☐'),
    ])
    checked = abstract('5', '88EF9901', 'multilevel', [
        lvl(0, 'bullet', '☑'),
    ])
    body = (
        f'<w:numbering xmlns:w="{W}">'
        # A num element before its abstractNum: Google Docs (and some Word files) do not guarantee order.
        + num(2, 1)
        + numbers + bullets + mixed + unchecked + checked
        + num(1, 2)
        + num(3, 1, 5)
        + num(4, 3)
        + num(5, 4)
        + num(6, 5)
        + num(7, 4)
        + '</w:numbering>'
    )
    return xml_decl(body)


def g_heading(level, text, bookmark_name=None, bid='1'):
    """Google Docs sets the outline level on the paragraph as well as on the style."""
    inner = g_run(text)
    if bookmark_name:
        inner = bookmark(bid, bookmark_name, inner)
    return p(inner, ppr(
        f'<w:pStyle w:val="Heading{level}"/>'
        f'<w:outlineLvl w:val="{level - 1}"/>'
    ))


def g_list(text, num_id, ilvl):
    return p(g_run(text), ppr(
        '<w:pStyle w:val="Normal"/>'
        f'<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>'
    ))


def g_spans():
    """Each word, and each space, is its own run. Bold spaces stay inside the bold span."""
    b = '<w:b w:val="1"/><w:bCs w:val="1"/>'
    i = '<w:i w:val="true"/><w:iCs w:val="true"/>'
    s = '<w:strike w:val="1"/>'
    parts = []
    for word in ('Please', ' '):
        parts.append(g_run(word, preserve=True if word == ' ' else False))
    for word in ('bring', ' ', 'the', ' ', 'report'):
        parts.append(g_run(word, b, preserve=(word == ' ')))
    parts.append(g_run(' and ', preserve=True))
    for word in ('read', ' ', 'it'):
        parts.append(g_run(word, i, preserve=(word == ' ')))
    parts.append(g_run(' before we ', preserve=True))
    parts.append(g_run('cancel', s))
    parts.append(g_run(' the review.', preserve=True))
    return ''.join(parts)


def g_table():
    def para(text):
        return p(g_run(text), style_ppr('Normal'))
    rows = [
        tr([tc([para('Item')]), tc([para('Mon')]), tc([para('Tue')])], header=True),
        tr([
            tc([para('Hall')], vmerge='restart'),
            tc([para('Booked')], span=2),
        ]),
        tr([
            tc(['<w:p/>'], vmerge='continue'),
            tc([para('Open')]),
            tc([para('Hold')]),
        ]),
        tr([
            tc([para('Site')]),
            tc([para('North'), para('South')]),
            tc([para('East')]),
        ]),
    ]
    # An empty paragraph in the continued cell should not add text. para('') is an empty run.
    grid = '<w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="2200"/><w:gridCol w:w="2200"/></w:tblGrid>'
    tblpr = '<w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr>'
    return f'<w:tbl>{tblpr}{grid}{"".join(rows)}</w:tbl>'


def g_document():
    ns = (
        f'<w:document xmlns:w="{NS["w"]}" xmlns:r="{NS["r"]}" xmlns:wp="{NS["wp"]}"'
        f' xmlns:a="{NS["a"]}" xmlns:pic="{NS["pic"]}" xmlns:mc="{NS["mc"]}">'
    )
    shd = '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'
    underline = '<w:u w:val="single"/>'
    quotes = g_run('The chair said \u201cstart on time\u201d and the notes aren\u2019t final.')
    highlight = g_run('Mark ') + g_run('this phrase', shd) + g_run(' and the ') + g_run('final', underline) + g_run(' copy.')
    nbsp = g_run('Keep 10\u00a0kg together and item\u00a01 stays put.')
    cjk = (
        g_run('中文：会议记录含', east=True)
        + g_run('粗体', '<w:b w:val="1"/><w:bCs w:val="1"/>', east=True)
        + g_run('。日本語：会議のメモ。한국어: 회의 메모.', east=True)
    )
    link_rpr = G_FONT + '<w:rStyle w:val="Hyperlink"/>'
    links = (
        g_run('See ')
        + hyperlink('rIdGuide', run('the guide', link_rpr))
        + g_run(' now. Back to ')
        + hyperlink(None, run('Agenda', link_rpr), anchor='h.agenda01')
        + g_run('. Read')
        + hyperlink('rIdNotes', run(' the notes ', link_rpr, preserve=True))
        + g_run('today.')
    )
    soft = g_run('Line north') + '<w:r><w:br/></w:r>' + g_run('Line south')
    comment = (
        g_run('Decide the ')
        + comment_around(0, g_run('date'))
        + g_run(' in the appendix.', preserve=True)
    )
    revision_p = (
        g_run('The room holds ')
        + revision('del', 21, 'Editor', '8')
        + revision('ins', 22, 'Editor', '12')
        + g_run(' people.')
    )
    body = [
        p(bookmark(9, '_GoBack', g_run('Meeting notes')), style_ppr('Title')),
        g_heading(1, 'Agenda', 'h.agenda01', '1'),
        p(g_spans(), style_ppr('Normal')),
        p(quotes, style_ppr('Normal')),
        p(highlight, style_ppr('Normal')),
        g_heading(2, 'Discussion'),
        g_list('Coffee', 1, 0),
        g_list('Espresso', 1, 1),
        g_list('Single shot', 1, 2),
        g_list('Tea', 1, 0),
        g_list('Open the meeting', 2, 0),
        g_list('Review actions', 2, 0),
        g_list('Assign owners', 2, 1),
        g_list('Confirm dates', 2, 2),
        g_list('Close the meeting', 2, 0),
        g_list('First follow-up', 3, 0),
        g_list('Second follow-up', 3, 0),
        g_list('Parent number', 4, 0),
        g_list('Child bullet', 4, 1),
        g_list('Next number', 4, 0),
        g_list('Book the room', 5, 0),
        g_list('Send the agenda', 6, 0),
        g_list('Attach the notes', 7, 1),
        g_heading(3, 'Details'),
        g_table(),
        p(nbsp, style_ppr('Normal')),
        p(cjk, style_ppr('Normal')),
        p(drawing_anchor('rIdImage', 'Blue square', 2), style_ppr('Normal')),
        p(links, style_ppr('Normal')),
        p(g_run('Attendance is required') + note_ref('footnote', 1) + g_run('.'), style_ppr('Normal')),
        p(g_run('End of page one.'), style_ppr('Normal')),
        p('<w:r><w:br w:type="page"/></w:r>', style_ppr('Normal')),
        p(g_run('Start of page two.'), style_ppr('Normal')),
        p(soft, style_ppr('Normal')),
        g_heading(4, 'Appendix'),
        p(comment, style_ppr('Normal')),
        p(revision_p, style_ppr('Normal')),
        '<w:sectPr>'
        '<w:headerReference w:type="default" r:id="rIdHeader"/>'
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
        '</w:sectPr>',
    ]
    return xml_decl(ns + '<w:body>' + ''.join(body) + '</w:body></w:document>')


def g_footnotes():
    body = (
        f'<w:footnotes xmlns:w="{W}" xmlns:r="{NS["r"]}">'
        + separator_note('footnote', '-1', 'separator')
        + separator_note('footnote', '0', 'continuationSeparator')
        + '<w:footnote w:id="1"><w:p>'
        '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
        + g_run(' Remote attendance counts.', preserve=True)
        + '</w:p></w:footnote></w:footnotes>'
    )
    return xml_decl(body)


def g_comments():
    body = (
        f'<w:comments xmlns:w="{W}">'
        '<w:comment w:id="0" w:author="Editor" w:date="2026-06-01T12:00:00Z" w:initials="E">'
        '<w:p>'
        + g_run('Monday works.')
        + '</w:p></w:comment></w:comments>'
    )
    return xml_decl(body)


def write_google():
    parts = {
        '[Content_Types].xml': content_types([
            ('/word/document.xml', DOC_TYPE),
            ('/word/styles.xml', STYLES_TYPE),
            ('/word/numbering.xml', NUM_TYPE),
            ('/word/footnotes.xml', FN_TYPE),
            ('/word/comments.xml', CM_TYPE),
            ('/word/header1.xml', HD_TYPE),
            ('/docProps/core.xml', CORE_TYPE),
        ]),
        '_rels/.rels': rels([
            ('rId1', RT + 'officeDocument', 'word/document.xml', False),
            ('rId2', PT + 'metadata/core-properties', 'docProps/core.xml', False),
        ]),
        'docProps/core.xml': core('Meeting notes', 'Fixture'),
        'word/document.xml': g_document(),
        'word/styles.xml': g_styles(),
        'word/numbering.xml': g_numbering(),
        'word/footnotes.xml': g_footnotes(),
        'word/comments.xml': g_comments(),
        'word/header1.xml': header('CONFIDENTIAL HEADER'),
        'word/_rels/document.xml.rels': rels([
            ('rIdStyles', RT + 'styles', 'styles.xml', False),
            ('rIdNumbering', RT + 'numbering', 'numbering.xml', False),
            ('rIdFootnotes', RT + 'footnotes', 'footnotes.xml', False),
            ('rIdComments', RT + 'comments', 'comments.xml', False),
            ('rIdHeader', RT + 'header', 'header1.xml', False),
            ('rIdImage', RT + 'image', 'media/image1.png', False),
            ('rIdGuide', RT + 'hyperlink', 'https://example.com/docs#section', True),
            ('rIdNotes', RT + 'hyperlink', 'https://example.com/notes', True),
        ]),
    }
    pack(os.path.join(OUT, 'google-docs-export.docx'), parts, {'word/media/image1.png': BLUE_PNG})


if __name__ == '__main__':
    write_word()
    write_google()
    print('wrote word-export.docx and google-docs-export.docx')

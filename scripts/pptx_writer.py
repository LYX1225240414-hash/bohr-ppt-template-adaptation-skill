# -*- coding: utf-8 -*-
"""Minimal deterministic PowerPoint (.pptx) writer using only the standard library.

Every slide is an editable text box layout on a blank layout that inherits the
theme.  No timestamps are embedded so two runs give identical bytes.
"""
import os
import re
import zipfile
from xml.sax.saxutils import escape

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
DATE = (1980, 1, 1, 1, 0, 0)


def x(text):
    return escape(str(text or ''))


def stripped_len(text):
    return len(re.sub(r'\s+', '', text or ''))


def fit_size(text, base, minimum, per_line, cjk_factor=2.0):
    """Shrink font size when a single line is visibly too long for the box."""
    units = 0.0
    for ch in (text or ''):
        units += cjk_factor if '\u4e00' <= ch <= '\u9fff' else 1.0
    n = max(1, int(units // per_line) + 1)
    size = base - (n - 1) * 200
    return max(minimum, size)


def para(text, sz, bold=False, bullet=False, color=None):
    algn = ''
    ppr = ''
    if bullet:
        ppr = '<a:pPr marL="285750" indent="-285750"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>'
    else:
        ppr = '<a:pPr algn="%s"/>' % algn if algn else ''
    fill = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color if color else ''
    b = ' b="1"' if bold else ''
    return ('<a:p>%s<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="%d"%s>%s'
            '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>'
            '</a:rPr><a:t>%s</a:t></a:r></a:p>' % (ppr, sz, b, fill, x(text)))


def textbox(sid, name, x0, y0, cx, cy, paragraphs):
    return (
        '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        '<p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t">'
        '<a:normAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>'
        % (sid, x(name), x0, y0, cx, cy, ''.join(paragraphs)))


def slide_xml(slide, index, accent):
    shapes = []
    if slide.get('role') == 'title':
        shapes.append(textbox(2, 'Title', 838200, 1900000, 10515600, 1300000,
                              [para(slide['title'], 3200, True, False, '1F3864')]))
        sub = ''
        if slide.get('claim'):
            sub = slide['claim']
        elif slide.get('bullets'):
            sub = slide['bullets'][0]
        if slide.get('subtitle'):
            sub = slide['subtitle']
        if sub:
            shapes.append(textbox(3, 'Subtitle', 838200, 3300000, 10515600, 900000,
                                  [para(sub, 1800, False, False, '404040')]))
    else:
        shapes.append(textbox(2, 'Title', 609600, 320000, 10972800, 820000,
                              [para(slide['title'], 2400, True, False, '1F3864')]))
        # accent rule under the title
        shapes.append(
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Rule"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="609600" y="1120000"/><a:ext cx="2400000" cy="45720"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>'
            % accent)
        paras = []
        if slide.get('claim'):
            paras.append(para(slide['claim'], fit_size(slide['claim'], 1800, 1200, 30), True, False, '1F3864'))
        for b in slide.get('bullets') or []:
            paras.append(para(b, fit_size(b, 1500, 1100, 36), False, True, '262626'))
        if slide.get('footer'):
            paras.append(para(slide['footer'], 1000, False, False, '7F7F7F'))
        shapes.append(textbox(4, 'Body', 609600, 1300000, 10972800, 4800000, paras))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:sld %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
        '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
        '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
        % (NS, ''.join(shapes)))


def slide_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="%s"><Relationship Id="rId1" '
            'Type="%s/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>'
            % (PKG_REL_NS, REL_NS))


def theme_xml(major='Calibri', ea='等线', accent='2E6DA4'):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<a:theme %s name="DeterministicTheme"><a:themeElements>'
        '<a:clrScheme name="Office"><a:dk1><a:srgbClr val="262626"/></a:dk1>'
        '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3864"/></a:dk2>'
        '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="%s"/></a:accent1>'
        '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>'
        '<a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
        '<a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
        '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="%s"/><a:ea typeface="%s"/>'
        '<a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="%s"/><a:ea typeface="%s"/>'
        '<a:cs typeface=""/></a:minorFont></a:fontScheme>'
        '<a:fmtScheme name="Office">'
        '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        '<a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>'
        '<a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
        '</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
        % (NS, accent, major, ea, major, ea))


def master_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:sldMaster %s><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
        '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" '
        'folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/>'
        '</p:sldLayoutIdLst></p:sldMaster>'
        % NS)


def layout_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:sldLayout %s type="blank" preserve="1"><p:cSld name="Blank"><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
        % NS)


def build_pptx(deck, path, theme=None):
    """Write deck slides (title + content, backup excluded) to path."""
    theme = theme or {}
    major = theme.get('major_font') or 'Calibri'
    ea = theme.get('ea_font') or '等线'
    accent = theme.get('accent1') or '2E6DA4'
    slides = [s for s in deck['slides'] if not s.get('backup')]
    n = len(slides)
    parts = []

    slide_overrides = ''.join(
        '<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        % (i + 1) for i in range(n))
    parts.append(('[Content_Types].xml',
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  '<Types xmlns="%s">'
                  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                  '<Default Extension="xml" ContentType="application/xml"/>'
                  '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                  '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
                  '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
                  '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
                  '%s</Types>' % (CT_NS, slide_overrides)))
    parts.append(('_rels/.rels',
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" '
                  'Target="ppt/presentation.xml"/></Relationships>' % (PKG_REL_NS, REL_NS)))

    sld_ids = ''.join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + i, i + 2) for i in range(n))
    parts.append(('ppt/presentation.xml',
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  '<p:presentation %s><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/>'
                  '</p:sldMasterIdLst><p:sldIdLst>%s</p:sldIdLst>'
                  '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>'
                  '</p:presentation>' % (NS, sld_ids)))

    prels = ['<Relationship Id="rId1" Type="%s/slideMaster" Target="slideMasters/slideMaster1.xml"/>' % REL_NS]
    for i in range(n):
        prels.append('<Relationship Id="rId%d" Type="%s/slide" Target="slides/slide%d.xml"/>'
                     % (i + 2, REL_NS, i + 1))
    parts.append(('ppt/_rels/presentation.xml.rels',
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="%s">%s</Relationships>'
                  % (PKG_REL_NS, ''.join(prels))))

    parts.append(('ppt/slideMasters/slideMaster1.xml', master_xml()))
    parts.append(('ppt/slideMasters/_rels/slideMaster1.xml.rels',
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="%s">'
                  '<Relationship Id="rId1" Type="%s/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                  '<Relationship Id="rId2" Type="%s/theme" Target="../theme/theme1.xml"/>'
                  '</Relationships>' % (PKG_REL_NS, REL_NS, REL_NS)))
    parts.append(('ppt/slideLayouts/slideLayout1.xml', layout_xml()))
    parts.append(('ppt/slideLayouts/_rels/slideLayout1.xml.rels',
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="%s">'
                  '<Relationship Id="rId1" Type="%s/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                  '</Relationships>' % (PKG_REL_NS, REL_NS)))
    parts.append(('ppt/theme/theme1.xml', theme_xml(major, ea, accent)))

    total = n
    for i, s in enumerate(slides):
        s2 = dict(s)
        if s2.get('role') != 'title':
            pos = '第 %d/%d 页 · 建议 %d 秒' % (i + 1, total, int(s.get('seconds') or 0))
            s2['footer'] = pos
        parts.append(('ppt/slides/slide%d.xml' % (i + 1), slide_xml(s2, i + 1, accent)))
        parts.append(('ppt/slides/_rels/slide%d.xml.rels' % (i + 1), slide_rels()))

    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, text in parts:
            info = zipfile.ZipInfo(name, date_time=DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            z.writestr(info, text.encode('utf-8'))
    return {'path': path, 'slides': n, 'bytes': os.path.getsize(path) if os.path.exists(path) else 0}

# -*- coding: utf-8 -*-
"""Write a small synthetic .pptx template for the T01 demo (stdlib only).

Usage:
    python3 make_demo_template.py [output.pptx]

The template is invented for demonstration/testing only: 1 slide master,
3 layouts (Title Slide / Title and Content / Blank), a custom theme
(Aptos Display / 等线 Light, accent1 C0504D) and 2 sample slides that the
Skill must replace.  It is not a real conference template.
"""
import os
import sys
import zipfile

DATE = (1980, 1, 1, 1, 0, 0)
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def grp():
    return ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')


def ph_sp(sid, name, phattr, x, y, cx, cy, text='', sz=2400):
    xf = ('<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (x, y, cx, cy)) if cx else ''
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '<p:nvPr><p:ph %s/></p:nvPr></p:nvSpPr><p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="%d"/><a:t>%s</a:t></a:r></a:p>'
            '</p:txBody></p:sp>' % (sid, name, phattr, xf, sz, text))


def slide_xml(shapes):
    return (XML + '<p:sld %s><p:cSld><p:spTree>%s%s</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' % (NS, grp(), shapes))


def layout_xml(ltype, name, shapes):
    return (XML + '<p:sldLayout %s type="%s" preserve="1"><p:cSld name="%s"><p:spTree>%s%s</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
            % (NS, ltype, name, grp(), shapes))


def rels(items):
    body = ''.join('<Relationship Id="%s" Type="%s/%s" Target="%s"/>' % (i, REL_NS, t, tgt)
                   for i, t, tgt in items)
    return XML + '<Relationships xmlns="%s">%s</Relationships>' % (PKG_REL_NS, body)


def build(path):
    W, H = 12192000, 6858000
    ct = (XML + '<Types xmlns="%s">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
          '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
          '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
          '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
          '</Types>' % CT_NS)
    root_rels = rels([('rId1', 'officeDocument', 'ppt/presentation.xml')])
    pres = (XML + '<p:presentation %s><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:sldIdLst><p:sldId id="256" r:id="rId3"/><p:sldId id="257" r:id="rId4"/></p:sldIdLst>'
            '<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (NS, W, H))
    pres_rels = rels([('rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'),
                      ('rId2', 'theme', 'theme/theme1.xml'),
                      ('rId3', 'slide', 'slides/slide1.xml'),
                      ('rId4', 'slide', 'slides/slide2.xml')])
    theme = (XML + '<a:theme %s name="Synthetic Corporate"><a:themeElements>'
             '<a:clrScheme name="Synth"><a:dk1><a:srgbClr val="1A1A2E"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
             '<a:dk2><a:srgbClr val="16213E"/></a:dk2><a:lt2><a:srgbClr val="E8EEF7"/></a:lt2>'
             '<a:accent1><a:srgbClr val="C0504D"/></a:accent1><a:accent2><a:srgbClr val="4F81BD"/></a:accent2>'
             '<a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4>'
             '<a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6>'
             '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
             '<a:fontScheme name="Synth"><a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface="等线 Light"/><a:cs typeface=""/></a:majorFont>'
             '<a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="等线"/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
             '<a:fmtScheme name="Synth"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
             '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
             '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
             '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
             '<a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
             '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>'
             '<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
             '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
             '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
             '</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>' % NS)
    master = (XML + '<p:sldMaster %s><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
              '<p:spTree>%s%s%s</p:spTree></p:cSld>'
              '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
              'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
              '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/>'
              '<p:sldLayoutId id="2147483651" r:id="rId3"/></p:sldLayoutIdLst>'
              '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4400" b="1"/></a:lvl1pPr></p:titleStyle>'
              '<p:bodyStyle><a:lvl1pPr marL="0"><a:defRPr sz="2800"/></a:lvl1pPr></p:bodyStyle>'
              '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles>'
              '</p:sldMaster>'
              % (NS, grp(),
                 ph_sp(2, 'Title Placeholder', 'type="title"', 838200, 365125, 10515600, 1325563, '单击编辑标题', 4400),
                 ph_sp(3, 'Content Placeholder', 'type="body" idx="1"', 838200, 1825625, 10515600, 4351338, '单击编辑正文', 2800)))
    master_rels = rels([('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'),
                        ('rId2', 'slideLayout', '../slideLayouts/slideLayout2.xml'),
                        ('rId3', 'slideLayout', '../slideLayouts/slideLayout3.xml'),
                        ('rId4', 'theme', '../theme/theme1.xml')])
    lay1 = layout_xml('title', 'Title Slide',
                      ph_sp(2, 'Title 1', 'type="ctrTitle"', 1524000, 1122363, 9144000, 2387600, '标题', 4400) +
                      ph_sp(3, 'Subtitle 2', 'type="subTitle" idx="1"', 1524000, 3602038, 9144000, 1655762, '副标题', 2800))
    lay2 = layout_xml('obj', 'Title and Content',
                      ph_sp(2, 'Title 1', 'type="title"', 457200, 274638, 8229600, 1143000, '标题', 4400) +
                      ph_sp(3, 'Content Placeholder 2', 'idx="1"', 457200, 1600200, 8229600, 4525963, '正文', 2800))
    lay3 = layout_xml('blank', 'Blank', '')
    lay_rels = rels([('rId1', 'slideMaster', '../slideMasters/slideMaster1.xml')])
    s1 = slide_xml(ph_sp(2, 'Title', 'type="ctrTitle"', 0, 0, 0, 0, '模板自带样例封面'))
    s2 = slide_xml(ph_sp(2, 'Title', 'type="title"', 0, 0, 0, 0, '模板自带样例正文') +
                   ph_sp(3, 'Body', 'idx="1"', 0, 0, 0, 0, '样例要点'))
    srel = rels([('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml')])
    srel2 = rels([('rId1', 'slideLayout', '../slideLayouts/slideLayout2.xml')])
    app = (XML + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
           '<Slides>2</Slides><Application>SyntheticTemplate</Application></Properties>')
    parts = [
        ('[Content_Types].xml', ct), ('_rels/.rels', root_rels),
        ('ppt/presentation.xml', pres), ('ppt/_rels/presentation.xml.rels', pres_rels),
        ('ppt/theme/theme1.xml', theme),
        ('ppt/slideMasters/slideMaster1.xml', master), ('ppt/slideMasters/_rels/slideMaster1.xml.rels', master_rels),
        ('ppt/slideLayouts/slideLayout1.xml', lay1), ('ppt/slideLayouts/_rels/slideLayout1.xml.rels', lay_rels),
        ('ppt/slideLayouts/slideLayout2.xml', lay2), ('ppt/slideLayouts/_rels/slideLayout2.xml.rels', lay_rels),
        ('ppt/slideLayouts/slideLayout3.xml', lay3), ('ppt/slideLayouts/_rels/slideLayout3.xml.rels', lay_rels),
        ('ppt/slides/slide1.xml', s1), ('ppt/slides/_rels/slide1.xml.rels', srel),
        ('ppt/slides/slide2.xml', s2), ('ppt/slides/_rels/slide2.xml.rels', srel2),
        ('docProps/app.xml', app),
    ]
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for name, text in parts:
            info = zipfile.ZipInfo(name, date_time=DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, text.encode('utf-8'))
    return path


if __name__ == '__main__':
    if len(sys.argv) > 1:
        out = sys.argv[1]
    else:
        here = os.path.dirname(os.path.abspath(__file__))
        out = os.path.join(here, 'templates', 'corporate_template.pptx')
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    build(out)
    print('wrote', out, os.path.getsize(out), 'bytes')

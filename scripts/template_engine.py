# -*- coding: utf-8 -*-
"""Template-inheritance engine for academic .pptx decks (standard library only).

When the case supplies a real .pptx/.potx template, the deck is written by
*cloning the template package* and placing every slide on the template's own
slide layout: shapes are `<p:ph>` placeholders whose geometry, theme fonts and
theme colours are inherited from layout -> slideMaster -> theme1.xml.  Nothing
from the template's sample slides is reused; they are removed and replaced.

When no usable template exists, `build_builtin` is not used here: run_case.py
falls back to pptx_writer's deterministic built-in theme.

Every slide is also turned into a geometry model (boxes, fitted font sizes,
estimated line counts) that drives the deterministic SVG preview renderer.
"""
import math
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
EMU_PER_PT = 12700
EMU_PER_IN = 914400
DATE = (1980, 1, 1, 1, 0, 0)

TITLE_PH = ('title', 'ctrTitle')
NON_CONTENT_PH = ('title', 'ctrTitle', 'subTitle', 'dt', 'ftr', 'sldNum', 'hdr')
# fraction of slide (x, y, w, h) used when neither layout nor master gives an xfrm
DEFAULT_BOX = {
    'title': (0.056, 0.048, 0.888, 0.130),
    'ctrTitle': (0.074, 0.270, 0.852, 0.240),
    'subTitle': (0.074, 0.560, 0.852, 0.250),
    'body': (0.060, 0.215, 0.880, 0.680),
}
DEFAULT_INSETS = {'l': 91440, 't': 45720, 'r': 91440, 'b': 45720}


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------
def _text_of(el):
    return ''.join(t.text or '' for t in el.iter(A + 't'))


def _xfrm_of(sp):
    spPr = sp.find(P + 'spPr')
    if spPr is None:
        return None
    xf = spPr.find(A + 'xfrm')
    if xf is None:
        return None
    off, ext = xf.find(A + 'off'), xf.find(A + 'ext')
    if off is None or ext is None:
        return None
    try:
        return {'x': int(off.get('x', '0')), 'y': int(off.get('y', '0')),
                'cx': int(ext.get('cx', '0')), 'cy': int(ext.get('cy', '0'))}
    except ValueError:
        return None


def _ph_of(sp):
    nv = sp.find(P + 'nvSpPr')
    if nv is None:
        return None
    nvPr = nv.find(P + 'nvPr')
    if nvPr is None:
        return None
    ph = nvPr.find(P + 'ph')
    if ph is None:
        return None
    return {'type': ph.get('type') or 'body', 'idx': ph.get('idx') or '0'}


def _parse_part(zf, name):
    return ET.fromstring(zf.read(name))


def _rels(zf, name):
    """Return {rId: (Type, Target)} for part `name` (rels file next to it)."""
    d, b = os.path.split(name)
    rp = d + '/_rels/' + b + '.rels'
    if rp not in zf.namelist():
        return {}
    out = {}
    try:
        root = ET.fromstring(zf.read(rp))
    except Exception:
        return out
    for rel in root:
        if rel.tag.endswith('Relationship'):
            out[rel.get('Id')] = (rel.get('Type', ''), rel.get('Target', ''))
    return out


def _clr(el):
    """Extract a 6-hex colour from a clrScheme child element."""
    for tag in ('srgbClr', 'sysClr'):
        c = el.find(A + tag)
        if c is not None:
            v = c.get('val') if tag == 'srgbClr' else c.get('lastClr')
            if v and re.match(r'^[0-9A-Fa-f]{6}$', v):
                return v.upper()
    return ''


# ---------------------------------------------------------------------------
# template parsing
# ---------------------------------------------------------------------------
def parse_template(path):
    """Read a template package and return a structural description."""
    info = {'found': False, 'path': '', 'issues': [], 'entries': [],
            'slide_w': 12192000, 'slide_h': 6858000, 'ratio': '16:9',
            'masters': 0, 'layouts': 0, 'sample_slides': 0,
            'major_font': '', 'ea_font': '', 'minor_font': '', 'ea_minor_font': '',
            'accent1': '', 'title_sz_pt': 0, 'body_sz_pt': 0,
            'layout_list': [], 'master_placeholders': [], 'theme_name': '',
            'slide_parts': []}
    if not path or not os.path.isfile(path):
        return info
    info['found'] = True
    info['path'] = os.path.basename(path)
    try:
        with zipfile.ZipFile(path) as zf:
            names = zf.namelist()
            info['entries'] = [(n, zf.read(n)) for n in names]
            info['masters'] = len([n for n in names if re.match(r'ppt/slideMasters/slideMaster\d+\.xml$', n)])
            lay_names = sorted([n for n in names if re.match(r'ppt/slideLayouts/slideLayout\d+\.xml$', n)],
                               key=lambda s: int(re.search(r'(\d+)\.xml$', s).group(1)))
            info['slide_parts'] = [n for n in names if re.match(r'ppt/slides/slide\d+\.xml$', n)]
            info['sample_slides'] = len(info['slide_parts'])
            info['layouts'] = len(lay_names)

            if 'ppt/presentation.xml' in names:
                root = ET.fromstring(zf.read('ppt/presentation.xml'))
                sz = root.find(P + 'sldSz')
                if sz is not None:
                    try:
                        cx, cy = int(sz.get('cx', '0')), int(sz.get('cy', '0'))
                    except ValueError:
                        cx, cy = 0, 0
                    if cx > 0 and cy > 0:
                        info['slide_w'], info['slide_h'] = cx, cy
                        r = cx / float(cy)
                        if abs(r - 16 / 9.0) < 0.02:
                            info['ratio'] = '16:9'
                        elif abs(r - 4 / 3.0) < 0.02:
                            info['ratio'] = '4:3'
                        else:
                            info['ratio'] = '%.3f:1' % r

            if 'ppt/theme/theme1.xml' in names:
                tx = zf.read('ppt/theme/theme1.xml').decode('utf-8', 'replace')
                troot = ET.fromstring(tx)
                info['theme_name'] = troot.get('name', '')
                fs = troot.find('.//' + A + 'fontScheme')
                if fs is not None:
                    mj, mn = fs.find(A + 'majorFont'), fs.find(A + 'minorFont')
                    if mj is not None:
                        lt, ea = mj.find(A + 'latin'), mj.find(A + 'ea')
                        info['major_font'] = (lt.get('typeface') if lt is not None else '') or ''
                        info['ea_font'] = (ea.get('typeface') if ea is not None else '') or ''
                    if mn is not None:
                        lt, ea = mn.find(A + 'latin'), mn.find(A + 'ea')
                        info['minor_font'] = (lt.get('typeface') if lt is not None else '') or ''
                        info['ea_minor_font'] = (ea.get('typeface') if ea is not None else '') or ''
                cs = troot.find('.//' + A + 'clrScheme')
                if cs is not None:
                    acc = cs.find(A + 'accent1')
                    info['accent1'] = _clr(acc) if acc is not None else ''
                if not info['accent1']:
                    m = re.search(r'<a:accent1>.*?val="([0-9A-Fa-f]{6})"', tx, re.S)
                    if m:
                        info['accent1'] = m.group(1).upper()

            # master: placeholders + txStyles default sizes
            for mn in sorted([n for n in names if re.match(r'ppt/slideMasters/slideMaster\d+\.xml$', n)]):
                mroot = ET.fromstring(zf.read(mn))
                if not info['master_placeholders']:
                    for sp in mroot.iter(P + 'sp'):
                        ph = _ph_of(sp)
                        if ph:
                            xf = _xfrm_of(sp)
                            if xf:
                                ph.update(xf)
                            info['master_placeholders'].append(ph)
                    ts = mroot.find(P + 'txStyles')
                    if ts is not None:
                        for key, field in (('titleStyle', 'title_sz_pt'), ('bodyStyle', 'body_sz_pt')):
                            st = ts.find(P + key)
                            if st is not None:
                                lvl = st.find(A + 'lvl1pPr')
                                if lvl is not None:
                                    d = lvl.find(A + 'defRPr')
                                    if d is not None and d.get('sz'):
                                        try:
                                            info[field] = int(d.get('sz')) // 100
                                        except ValueError:
                                            pass
                break

            # layouts
            for ln in lay_names:
                lroot = ET.fromstring(zf.read(ln))
                cSld = lroot.find(P + 'cSld')
                lname = (cSld.get('name') if cSld is not None else '') or ''
                ltype = lroot.get('type', '')
                phs = []
                for sp in lroot.iter(P + 'sp'):
                    ph = _ph_of(sp)
                    if ph:
                        xf = _xfrm_of(sp)
                        if xf:
                            ph.update(xf)
                        nv = sp.find(P + 'nvSpPr')
                        cn = nv.find(P + 'cNvPr') if nv is not None else None
                        ph['name'] = cn.get('name', '') if cn is not None else ''
                        phs.append(ph)
                info['layout_list'].append({'part': ln, 'name': lname, 'type': ltype,
                                            'placeholders': phs})
    except Exception as exc:  # corrupt / not really an Office file
        info['found'] = False
        info['issues'].append('模板无法解析：%s' % type(exc).__name__)
        info['entries'] = []
        return info

    if not info['entries']:
        info['found'] = False
        info['issues'].append('模板包为空')
    if info['masters'] == 0 or info['layouts'] == 0:
        info['issues'].append('模板缺少母版或版式定义')
    return info


# ---------------------------------------------------------------------------
# layout selection
# ---------------------------------------------------------------------------
def _is_content_ph(ph):
    return ph['type'] not in NON_CONTENT_PH


def _find_ph(layout, wanted_types, prefer_idx=None):
    cands = [p for p in layout['placeholders'] if p['type'] in wanted_types]
    if not cands:
        return None
    if prefer_idx is not None:
        for p in cands:
            if p['idx'] == prefer_idx:
                return p
    return cands[0]


def select_layouts(tinfo):
    """Pick (title_layout, content_layout, blank_layout) deterministically."""
    lays = tinfo['layout_list']
    title_best, title_key = None, None
    content_best, content_key = None, None
    blank_best = None
    for i, lay in enumerate(lays):
        phs = lay['placeholders']
        has_title = any(p['type'] in TITLE_PH for p in phs)
        cphs = [p for p in phs if _is_content_ph(p)]
        if title_best is None or True:
            if has_title and any(p['type'] == 'ctrTitle' for p in phs):
                key = (0, 0 if lay['type'] in ('title', 'secHdr') else 1, i)
                if title_key is None or key < title_key:
                    title_key, title_best = key, lay
            elif has_title and lay['type'] == 'title' and title_key is None:
                title_key, title_best = (1, 0, i), lay
        if has_title and cphs:
            rank = 0
            if lay['type'] == 'obj':
                rank = 0
            elif lay['type'] in ('tx', 'body'):
                rank = 1
            elif len(cphs) == 1:
                rank = 2
            else:
                rank = 3 + len(cphs)
            key = (len(cphs) > 1, rank, i)
            if content_key is None or key < content_key:
                content_key, content_best = key, lay
        if lay['type'] == 'blank' and blank_best is None:
            blank_best = lay
    if blank_best is None and lays:
        blank_best = lays[-1]
    return title_best, content_best, blank_best


# ---------------------------------------------------------------------------
# geometry + text fitting
# ---------------------------------------------------------------------------
def _resolve_geom(tinfo, layout, ph_type, idx):
    """Return (x, y, cx, cy, source) in EMU for a placeholder on `layout`."""
    W, H = tinfo['slide_w'], tinfo['slide_h']
    if layout is not None:
        cands = [p for p in layout['placeholders'] if p['type'] == ph_type]
        if ph_type == 'body' and not cands:
            cands = [p for p in layout['placeholders'] if p['type'] == 'obj']
        ph = None
        for p in cands:
            if p['idx'] == idx:
                ph = p
                break
        if ph is None and cands:
            ph = cands[0]
        if ph is not None and 'x' in ph and ph.get('cx'):
            return ph['x'], ph['y'], ph['cx'], ph['cy'], 'layout'
    # inherit from master
    mtype = {'ctrTitle': 'title', 'subTitle': 'body', 'title': 'title', 'body': 'body'}.get(ph_type, ph_type)
    mcands = [p for p in tinfo.get('master_placeholders', []) if p['type'] == mtype]
    if ph_type == 'body' and not mcands:
        mcands = [p for p in tinfo.get('master_placeholders', []) if _is_content_ph(p)]
    mph = None
    for p in mcands:
        if p['idx'] == idx:
            mph = p
            break
    if mph is None and mcands:
        mph = mcands[0]
    if mph is not None and 'x' in mph and mph.get('cx'):
        return mph['x'], mph['y'], mph['cx'], mph['cy'], 'master'
    fx, fy, fw, fh = DEFAULT_BOX.get(ph_type, DEFAULT_BOX['body'])
    return int(W * fx), int(H * fy), int(W * fw), int(H * fh), 'default'


def _char_units(text):
    u = 0.0
    for ch in text or '':
        if '\u4e00' <= ch <= '\u9fff' or '\u3000' <= ch <= '\u303f' or '\uff00' <= ch <= '\uffef':
            u += 1.0
        elif ch == ' ':
            u += 0.32
        else:
            u += 0.55
    return u


def _lines_needed(text, font_pt, avail_pt):
    units = _char_units(text)
    cap = max(1.0, avail_pt / max(1.0, font_pt))
    return max(1, int(math.ceil(units / cap)))


def _shape_height_pt(paragraphs, avail_w_emu):
    """Estimate rendered height (pt) of paragraphs inside a box."""
    avail_pt = avail_w_emu / float(EMU_PER_PT)
    total = 0.0
    for p in paragraphs:
        fpt = p['sz'] / 100.0
        lines = _lines_needed(p['text'], fpt, avail_pt)
        total += lines * fpt * 1.22
        total += fpt * 0.28
    return total


def _shape_px_height_emu(paragraphs, box_cx, box_cy):
    ins = DEFAULT_INSETS
    avail_w = max(1, box_cx - ins['l'] - ins['r'])
    avail_h_pt = max(1.0, (box_cy - ins['t'] - ins['b']) / float(EMU_PER_PT))
    return _shape_height_pt(paragraphs, avail_w), avail_h_pt


def _fit_shape(shape, shrinkable=None, title_floor=1400):
    """Step paragraph sizes down (100 = 1pt per step) until the box fits.

    Returns (steps, fits, needed_pt, avail_pt).  Sizes never go below per-role
    floors recorded as `min_sz` on each paragraph.
    """
    steps = 0
    shape['base_sz'] = [p['sz'] for p in shape['paragraphs']]
    while True:
        need, avail = _shape_px_height_emu(shape['paragraphs'], shape['cx'], shape['cy'])
        if need <= avail or steps >= 24:
            fits = need <= avail
            return steps, fits, round(need, 1), round(avail, 1)
        for p in shape['paragraphs']:
            floor = p.get('min_sz', 1000)
            if p['sz'] > floor:
                p['sz'] = max(floor, p['sz'] - 100)
        steps += 1


# ---------------------------------------------------------------------------
# slide model construction
# ---------------------------------------------------------------------------
def build_models(deck, tinfo):
    """Build a deterministic per-slide geometry model for the template mode."""
    W, H = tinfo['slide_w'], tinfo['slide_h']
    tlay, clay, blay = select_layouts(tinfo)
    inherited_title = int(tinfo.get('title_sz_pt') or 0) or 44
    inherited_body = int(tinfo.get('body_sz_pt') or 0) or 28
    ladder = {
        'cover_title': (min(inherited_title, 36) * 100, 2200),
        'cover_sub': (min(inherited_body, 20) * 100, 1400),
        'title': (min(inherited_title, 28) * 100, 1800),
        'claim': (min(int(min(inherited_title, 28) * 0.72), 20) * 100, 1200),
        'bullet': (min(int(min(inherited_title, 28) * 0.56), 16) * 100, 1100),
        'footer': (900, 700),
    }
    slides = [s for s in deck['slides'] if not s.get('backup')]
    models = []
    total = len(slides)
    for i, s in enumerate(slides):
        idx = i + 1
        model = {'index': idx, 'id': s['id'], 'role': s['role'],
                 'layout_part': '', 'layout_name': '', 'layout_type': '',
                 'placeholder_mode': 'placeholders', 'shapes': [], 'issues': []}
        if s['role'] == 'title':
            layout = tlay or clay
            if layout is None:
                layout = blay
                model['placeholder_mode'] = 'textbox_fallback'
            model['layout_part'] = layout['part'] if layout else ''
            model['layout_name'] = layout['name'] if layout else ''
            model['layout_type'] = layout['type'] if layout else ''
            title_ph_type = 'ctrTitle' if layout and any(p['type'] == 'ctrTitle' for p in layout['placeholders']) else 'title'
            x, y, cx, cy, gsrc = _resolve_geom(tinfo, layout, title_ph_type, '0')
            title_sz, title_min = ladder['cover_title']
            shp = {'role': 'title', 'ph_type': title_ph_type, 'idx': '0', 'name': 'Title',
                   'geom_source': gsrc, 'x': x, 'y': y, 'cx': cx, 'cy': cy,
                   'paragraphs': [{'text': s.get('title') or '', 'sz': title_sz,
                                   'min_sz': title_min, 'bold': True, 'bullet': False,
                                   'color': None}]}
            shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
            model['shapes'].append(shp)
            sub_lines = []
            line1 = ' · '.join([v for v in (deck.get('audience'), deck.get('occasion')) if v])
            if line1:
                sub_lines.append(line1)
            line2 = deck.get('goal') or ''
            if line2:
                sub_lines.append('%s（%d 分钟 · 正文 %d 页）' % (line2, int(deck.get('duration_minutes') or 0), len(slides)))
            if sub_lines and layout is not None and model['placeholder_mode'] == 'placeholders':
                sub_ph = _find_ph(layout, ('subTitle',))
                if sub_ph is None and clay is not None:
                    layout = clay
                    model['layout_part'] = layout['part']
                    model['layout_name'] = layout['name']
                    model['layout_type'] = layout['type']
                    sub_ph = _find_ph(layout, ('subTitle',))
                if sub_ph is not None:
                    x, y, cx, cy, gsrc = _resolve_geom(tinfo, layout, 'subTitle', sub_ph['idx'])
                    sub_sz, sub_min = ladder['cover_sub']
                    paras = [{'text': t, 'sz': sub_sz, 'min_sz': sub_min, 'bold': False,
                              'bullet': False, 'color': None} for t in sub_lines[:2]]
                    shp = {'role': 'subtitle', 'ph_type': 'subTitle', 'idx': sub_ph['idx'],
                           'name': 'Subtitle', 'geom_source': gsrc, 'x': x, 'y': y,
                           'cx': cx, 'cy': cy, 'paragraphs': paras}
                    shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
                    model['shapes'].append(shp)
                else:
                    # layout has no subtitle placeholder: explicit textbox fallback
                    fx, fy, fw, fh = DEFAULT_BOX['subTitle']
                    x, y, cx, cy = int(W * fx), int(H * fy), int(W * fw), int(H * fh)
                    sub_sz, sub_min = ladder['cover_sub']
                    paras = [{'text': t, 'sz': sub_sz, 'min_sz': sub_min, 'bold': False,
                              'bullet': False, 'color': None} for t in sub_lines[:2]]
                    shp = {'role': 'subtitle', 'ph_type': None, 'idx': '', 'name': 'SubtitleBox',
                           'geom_source': 'default', 'x': x, 'y': y, 'cx': cx, 'cy': cy,
                           'paragraphs': paras}
                    shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
                    model['shapes'].append(shp)
                    model['issues'].append('%s：版式缺副标题占位符，改用显式文本框' % s['id'])
            elif sub_lines and model['placeholder_mode'] == 'textbox_fallback':
                fx, fy, fw, fh = DEFAULT_BOX['subTitle']
                x, y, cx, cy = int(W * fx), int(H * fy), int(W * fw), int(H * fh)
                sub_sz, sub_min = ladder['cover_sub']
                paras = [{'text': t, 'sz': sub_sz, 'min_sz': sub_min, 'bold': False,
                          'bullet': False, 'color': None} for t in sub_lines[:2]]
                shp = {'role': 'subtitle', 'ph_type': None, 'idx': '', 'name': 'SubtitleBox',
                       'geom_source': 'default', 'x': x, 'y': y, 'cx': cx, 'cy': cy,
                       'paragraphs': paras}
                shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
                model['shapes'].append(shp)
        else:
            layout = clay
            if layout is None:
                layout = blay
                model['placeholder_mode'] = 'textbox_fallback'
            model['layout_part'] = layout['part'] if layout else ''
            model['layout_name'] = layout['name'] if layout else ''
            model['layout_type'] = layout['type'] if layout else ''
            # --- title placeholder
            tph_type = None
            if layout is not None and model['placeholder_mode'] == 'placeholders':
                tp = _find_ph(layout, ('title', 'ctrTitle'))
                if tp is not None:
                    tph_type = 'ctrTitle' if tp['type'] == 'ctrTitle' else 'title'
            if tph_type:
                x, y, cx, cy, gsrc = _resolve_geom(tinfo, layout, tph_type, '0')
                tsz, tmin = ladder['title']
                shp = {'role': 'title', 'ph_type': tph_type, 'idx': '0', 'name': 'Title',
                       'geom_source': gsrc, 'x': x, 'y': y, 'cx': cx, 'cy': cy,
                       'paragraphs': [{'text': s.get('title') or '', 'sz': tsz, 'min_sz': tmin,
                                       'bold': True, 'bullet': False, 'color': None}]}
                shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
                model['shapes'].append(shp)
            else:
                fx, fy, fw, fh = DEFAULT_BOX['title']
                x, y, cx, cy = int(W * fx), int(H * fy), int(W * fw), int(H * fh)
                tsz, tmin = ladder['title']
                shp = {'role': 'title', 'ph_type': None, 'idx': '', 'name': 'TitleBox',
                       'geom_source': 'default', 'x': x, 'y': y, 'cx': cx, 'cy': cy,
                       'paragraphs': [{'text': s.get('title') or '', 'sz': tsz, 'min_sz': tmin,
                                       'bold': True, 'bullet': False, 'color': None}]}
                shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
                model['shapes'].append(shp)
                model['issues'].append('%s：版式缺标题占位符，改用显式文本框' % s['id'])
            # --- body placeholder (claim + bullets)
            bph = None
            if layout is not None and model['placeholder_mode'] == 'placeholders':
                cphs = [p for p in layout['placeholders'] if _is_content_ph(p)]
                bph = cphs[0] if cphs else None
            csz, cmin = ladder['claim']
            bsz, bmin = ladder['bullet']
            paras = []
            if s.get('claim'):
                paras.append({'text': s['claim'], 'sz': csz, 'min_sz': cmin, 'bold': True,
                              'bullet': False, 'color': 'accent1'})
            for b in s.get('bullets') or []:
                paras.append({'text': b, 'sz': bsz, 'min_sz': bmin, 'bold': False,
                              'bullet': True, 'color': None})
            if bph is not None:
                x, y, cx, cy, gsrc = _resolve_geom(tinfo, layout, 'body', bph['idx'])
                shp = {'role': 'body', 'ph_type': 'body', 'idx': bph['idx'], 'name': 'Body',
                       'geom_source': gsrc, 'x': x, 'y': y, 'cx': cx, 'cy': cy,
                       'paragraphs': paras}
                shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
                model['shapes'].append(shp)
            else:
                fx, fy, fw, fh = DEFAULT_BOX['body']
                x, y, cx, cy = int(W * fx), int(H * fy), int(W * fw), int(H * fh)
                shp = {'role': 'body', 'ph_type': None, 'idx': '', 'name': 'BodyBox',
                       'geom_source': 'default', 'x': x, 'y': y, 'cx': cx, 'cy': cy,
                       'paragraphs': paras}
                shp['steps'], shp['fits'], shp['need_pt'], shp['avail_pt'] = _fit_shape(shp)
                model['shapes'].append(shp)
                model['issues'].append('%s：版式缺正文占位符，改用显式文本框' % s['id'])
        # --- footer textbox (page number + suggested seconds)
        fsz, fmin = ladder['footer']
        fw, fh = int(W * 0.34), int(H * 0.055)
        fx, fy = W - fw - int(W * 0.045), H - fh - int(H * 0.025)
        seconds = int(s.get('seconds') or 0)
        ftxt = ('%s · 第 %d/%d 页' % (s['id'], idx, total)) if s['role'] == 'title' else \
            ('%s · 第 %d/%d 页 · 建议 %d 秒' % (s['id'], idx, total, seconds))
        model['shapes'].append({
            'role': 'footer', 'ph_type': None, 'idx': '', 'name': 'Footer',
            'geom_source': 'computed', 'x': fx, 'y': fy, 'cx': fw, 'cy': fh,
            'paragraphs': [{'text': ftxt, 'sz': fsz, 'min_sz': fmin, 'bold': False,
                            'bullet': False, 'color': 'tx1'}],
            'steps': 0, 'fits': True, 'need_pt': 0.0, 'avail_pt': 0.0, 'align': 'r'})
        for shp in model['shapes']:
            if not shp['fits']:
                model['issues'].append('%s：%s 在最小字号下仍预计溢出（需 %.0fpt / 可用 %.0fpt）'
                                       % (s['id'], shp['role'], shp['need_pt'], shp['avail_pt']))
        models.append(model)
    return {'models': models, 'ladder': ladder,
            'inherited': {'title_pt': inherited_title, 'body_pt': inherited_body},
            'layouts': {'title': tlay['part'] if tlay else '',
                        'content': clay['part'] if clay else '',
                        'blank': blay['part'] if blay else ''}}


# ---------------------------------------------------------------------------
# XML generation for template mode
# ---------------------------------------------------------------------------
def _para_xml(p):
    ppr = ''
    if p.get('bullet'):
        ppr = '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>'
    b = ' b="1"' if p.get('bold') else ''
    fill = ''
    if p.get('color'):
        fill = '<a:solidFill><a:schemeClr val="%s"/></a:solidFill>' % escape(p['color'])
    return ('<a:p>%s<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="%d"%s>%s</a:rPr>'
            '<a:t xml:space="preserve">%s</a:t></a:r></a:p>'
            % (ppr, int(p['sz']), b, fill, escape(p['text'] or '')))


def _ph_shape_xml(shp, sid):
    if shp.get('ph_type'):
        ph_attr = ' type="%s"' % shp['ph_type']
        if shp.get('idx') and shp['idx'] != '0':
            ph_attr += ' idx="%s"' % shp['idx']
        nvpr = '<p:nvPr><p:ph%s/></p:nvPr>' % ph_attr
        cnv = '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        spPr = '<p:spPr/>'
        bodypr = '<a:bodyPr/>'
    else:
        nvpr = '<p:nvPr/>'
        cnv = '<p:cNvSpPr txBox="1"/>'
        spPr = ('<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                % (shp['x'], shp['y'], shp['cx'], shp['cy']))
        bodypr = ('<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="b">'
                  '<a:normAutofit/></a:bodyPr>')
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/>%s%s</p:nvSpPr>%s'
            '<p:txBody>%s<a:lstStyle/>%s</p:txBody></p:sp>'
            % (sid, escape(shp['name']), cnv, nvpr, spPr, bodypr,
               ''.join(_para_xml(p) for p in shp['paragraphs'])))


def _slides_xml_parts(model):
    shapes = []
    sid = 2
    for shp in model['shapes']:
        shapes.append(_ph_shape_xml(shp, sid))
        sid += 1
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<p:sld %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
            '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
            '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>'
            '</p:grpSpPr>%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
            '</p:sld>' % (NS, ''.join(shapes)))


def _slide_rels_xml(layout_part):
    target = '../slideLayouts/' + os.path.basename(layout_part)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/slideLayout" '
            'Target="%s"/></Relationships>' % (PKG_REL_NS, REL_NS, target))


def write_on_template(models, tinfo, path):
    """Clone the template package, drop sample slides, add modelled slides."""
    entries = list(tinfo['entries'])
    layout_parts = set(l['part'] for l in tinfo['layout_list'])
    old_slide_names = set(tinfo['slide_parts'])

    def dropped(n):
        if re.match(r'ppt/slides/slide\d+\.xml$', n):
            return True
        if re.match(r'ppt/slides/_rels/slide\d+\.xml\.rels$', n):
            return True
        if re.match(r'ppt/notesSlides/', n):
            return True
        return False

    parts = [(n, b) for n, b in entries if not dropped(n)]
    part_map = dict(parts)

    n = len(models)
    # --- presentation.xml.rels : drop slide/notesSlide rels, add slide rels
    prel_name = 'ppt/_rels/presentation.xml.rels'
    prel = part_map.get(prel_name, b'').decode('utf-8')
    prel = re.sub(r'<Relationship\b[^>]*Type="[^"]*/(?:slide|notesSlide)"[^>]*/>', '', prel)
    used = [int(m) for m in re.findall(r'Id="rId(\d+)"', prel)]
    next_id = (max(used) + 1) if used else 1
    add_rels = []
    slide_rids = []
    for i in range(n):
        rid = 'rId%d' % next_id
        next_id += 1
        slide_rids.append(rid)
        add_rels.append('<Relationship Id="%s" Type="%s/slide" Target="slides/slide%d.xml"/>'
                        % (rid, REL_NS, i + 1))
    prel = prel.replace('</Relationships>', ''.join(add_rels) + '</Relationships>')
    part_map[prel_name] = prel.encode('utf-8')

    # --- presentation.xml : replace sldIdLst
    pres = part_map['ppt/presentation.xml'].decode('utf-8')
    sld_ids = ''.join('<p:sldId id="%d" r:id="%s"/>' % (256 + i, slide_rids[i]) for i in range(n))
    new_list = '<p:sldIdLst>%s</p:sldIdLst>' % sld_ids
    if re.search(r'<p:sldIdLst\s*/>', pres):
        pres = re.sub(r'<p:sldIdLst\s*/>', new_list, pres, count=1)
    elif re.search(r'<p:sldIdLst>.*?</p:sldIdLst>', pres, re.S):
        pres = re.sub(r'<p:sldIdLst>.*?</p:sldIdLst>', new_list, pres, count=1, flags=re.S)
    elif '</p:sldMasterIdLst>' in pres:
        pres = pres.replace('</p:sldMasterIdLst>', '</p:sldMasterIdLst>' + new_list, 1)
    else:
        pres = re.sub(r'(<p:sldSz\b)', new_list + r'\1', pres, count=1)
    part_map['ppt/presentation.xml'] = pres.encode('utf-8')

    # --- [Content_Types].xml : drop old slide/notes overrides, add new slide overrides
    ct = part_map['[Content_Types].xml'].decode('utf-8')
    ct = re.sub(r'<Override\b[^>]*PartName="/ppt/(?:slides/slide\d+|notesSlides/[^"]+)\.xml"[^>]*/>', '', ct)
    add_ct = ''.join(
        '<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        % (i + 1) for i in range(n))
    ct = ct.replace('</Types>', add_ct + '</Types>')
    part_map['[Content_Types].xml'] = ct.encode('utf-8')

    # --- docProps/app.xml optional slide count refresh (keeps package tidy)
    if 'docProps/app.xml' in part_map:
        app = part_map['docProps/app.xml'].decode('utf-8', 'replace')
        app = re.sub(r'<Slides>\d+</Slides>', '<Slides>%d</Slides>' % n, app)
        part_map['docProps/app.xml'] = app.encode('utf-8')

    # --- new slides
    new_parts = []
    for i, m in enumerate(models):
        sp = 'ppt/slides/slide%d.xml' % (i + 1)
        rp = 'ppt/slides/_rels/slide%d.xml.rels' % (i + 1)
        part_map[sp] = _slides_xml_parts(m).encode('utf-8')
        part_map[rp] = _slide_rels_xml(m['layout_part']).encode('utf-8')
        new_parts.extend([sp, rp])

    ordered = [n for n, _ in parts] + new_parts
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for name in ordered:
            info = zipfile.ZipInfo(name, date_time=DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, part_map[name])
    return {'path': path, 'slides': n, 'bytes': os.path.getsize(path) if os.path.exists(path) else 0,
            'removed_sample_slides': len(old_slide_names),
            'retained_parts': len(parts), 'written_parts': len(ordered)}


# ---------------------------------------------------------------------------
# structural self-validation of the produced pptx (used by verify_outputs too)
# ---------------------------------------------------------------------------
def validate_pptx(path):
    """Check template-inherited deck structural invariants; return problems."""
    problems = []
    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
            if '[Content_Types].xml' not in names or 'ppt/presentation.xml' not in names:
                return ['deck.pptx missing core parts']
            for nm in sorted(names):
                if nm.endswith('.xml') or nm.endswith('.rels'):
                    try:
                        ET.fromstring(zf.read(nm))
                    except Exception as exc:
                        problems.append('invalid xml %s (%s)' % (nm, type(exc).__name__))
            pres = ET.fromstring(zf.read('ppt/presentation.xml'))
            ids = [x.get(R + 'id') for x in pres.iter(P + 'sldId')]
            rels = _rels(zf, 'ppt/presentation.xml')
            for rid in ids:
                if rid not in rels:
                    problems.append('sldId references missing rel %s' % rid)
                    continue
                target = os.path.normpath(os.path.join('ppt', rels[rid][1])).replace('\\', '/')
                if target not in names:
                    problems.append('slide target missing: %s' % target)
            for nm in sorted(names):
                if not re.match(r'ppt/slides/slide\d+\.xml$', nm):
                    continue
                sroot = ET.fromstring(zf.read(nm))
                srels = _rels(zf, nm)
                lay_target = None
                for _, (typ, tgt) in srels.items():
                    if typ.endswith('/slideLayout'):
                        lay_target = os.path.normpath(os.path.join('ppt/slides', tgt)).replace('\\', '/')
                if lay_target is None:
                    problems.append('%s has no slideLayout relationship' % nm)
                    continue
                if lay_target not in names:
                    problems.append('%s points to missing layout %s' % (nm, lay_target))
                    continue
                lroot = ET.fromstring(zf.read(lay_target))
                lbyidx = {}
                for sp in lroot.iter(P + 'sp'):
                    ph = _ph_of(sp)
                    if ph:
                        lbyidx.setdefault(ph['idx'], []).append(ph['type'])
                for sp in sroot.iter(P + 'sp'):
                    nv = sp.find(P + 'nvSpPr')
                    if nv is None:
                        continue
                    nvPr = nv.find(P + 'nvPr')
                    ph = nvPr.find(P + 'ph') if nvPr is not None else None
                    if ph is None:
                        continue
                    t = ph.get('type') or 'body'
                    idx = ph.get('idx') or '0'
                    laidx = lbyidx.get(idx, [])
                    if t in laidx:
                        continue
                    if t == 'body' and any(x not in NON_CONTENT_PH for x in laidx):
                        continue  # body placeholder inherits from body/obj/tx placeholder of same idx
                    if t in TITLE_PH and any(x in TITLE_PH for x in laidx):
                        continue
                    problems.append('%s placeholder %s/%s not declared on layout %s'
                                    % (nm, t, idx, lay_target))
    except zipfile.BadZipFile:
        problems.append('deck.pptx is not a valid zip')
    except KeyError as exc:
        problems.append('deck.pptx missing part %s' % str(exc))
    return problems

# -*- coding: utf-8 -*-
"""Deterministic SVG preview renderer for slide geometry models (stdlib only).

Draws every shape box at its exact inherited geometry (EMU scaled to a
1280-px-wide canvas), wraps text with the same width estimator used for
fitting, and colours text from the template theme (accent / tx1).  The output
is byte-stable: no clock, no randomness, fixed precision.
"""
from xml.sax.saxutils import escape

EMU_PER_PT = 12700
W_PX = 1280.0
INSET_LR = 91440
INSET_TB = 45720


def _units(ch):
    if '\u4e00' <= ch <= '\u9fff' or '\u3000' <= ch <= '\u303f' or '\uff00' <= ch <= '\uffef':
        return 1.0
    if ch == ' ':
        return 0.32
    return 0.55


def _tokens(text):
    out, buf = [], ''
    for ch in text or '':
        if _units(ch) >= 1.0 or ch == ' ':
            if buf:
                out.append(buf)
                buf = ''
            out.append(ch)
        else:
            buf += ch
    if buf:
        out.append(buf)
    return out


def _wrap(text, font_px, avail_px):
    cap = max(1.0, avail_px / max(1.0, font_px))
    lines, cur, used = [], '', 0.0
    for tok in _tokens(text):
        w = sum(_units(c) for c in tok)
        if cur and used + w > cap:
            lines.append(cur.rstrip())
            cur, used = '', 0.0
            if tok == ' ':
                continue
        if w > cap and not cur:
            # token longer than one line: hard split
            part = ''
            for c in tok:
                if sum(_units(x) for x in part) + _units(c) > cap and part:
                    lines.append(part)
                    part = ''
                part += c
            cur, used = part, sum(_units(x) for x in part)
        else:
            cur += tok
            used += w
    if cur.strip() or not lines:
        lines.append(cur.rstrip())
    return lines


def render_slide(model, slide_w, slide_h, accent='2E6DA4'):
    """Return one SVG document (string) for a slide geometry model."""
    s = W_PX / float(slide_w)
    H = int(round(slide_h * s))
    px_per_pt = s * EMU_PER_PT
    accent = accent if (accent and len(accent) == 6) else '2E6DA4'
    out = ['<?xml version="1.0" encoding="UTF-8"?>',
           '<svg xmlns="http://www.w3.org/2000/svg" width="%d" height="%d" viewBox="0 0 %d %d" '
           'font-family="Noto Sans CJK SC, Microsoft YaHei, Arial, sans-serif">'
           % (int(W_PX), H, int(W_PX), H),
           '<title>%s slide %s preview (template-inherited geometry)</title>'
           % (escape(model.get('id', '')), model.get('index', '')),
           '<rect x="0" y="0" width="%d" height="%d" fill="#FFFFFF"/>' % (int(W_PX), H)]
    for shp in model.get('shapes', []):
        x, y = shp['x'] * s, shp['y'] * s
        w, h = shp['cx'] * s, shp['cy'] * s
        role = shp.get('role', '')
        is_ph = bool(shp.get('ph_type'))
        ins_lr = (INSET_LR * s) if is_ph else 0.0
        ins_tb = (INSET_TB * s) if is_ph else 0.0
        avail_w = max(8.0, w - 2 * ins_lr)
        # light box outline shows the inherited placeholder frame
        out.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" fill="none" '
                   'stroke="#DCE1EA" stroke-width="1" stroke-dasharray="%s" data-role="%s" data-ph="%s"/>'
                   % (x, y, w, h, '4 3' if is_ph else '2 4', escape(role), escape(shp.get('ph_type') or 'textbox')))
        # wrap paragraphs first to compute block height for vertical anchoring
        blocks = []
        for p in shp.get('paragraphs', []):
            fpx = p['sz'] / 100.0 * px_per_pt
            lines = _wrap(p.get('text', ''), fpx, avail_w)
            blocks.append((p, fpx, lines))
        total_h = 0.0
        for p, fpx, lines in blocks:
            total_h += len(lines) * fpx * 1.22 + fpx * 0.28
        top = y + ins_tb
        if is_ph and h > total_h:
            top = y + ins_tb + (h - 2 * ins_tb - total_h) * 0.0  # top-anchored placeholders
        if role == 'footer':
            top = y
        cy = top
        for p, fpx, lines in blocks:
            color = {'title': '#1F2A44', 'subtitle': '#404040', 'footer': '#7F7F7F'}.get(role, '#262626')
            if p.get('color') == 'accent1':
                color = '#' + accent
            weight = ' font-weight="600"' if p.get('bold') else ''
            for ln in lines:
                baseline = cy + fpx * 0.95
                if role == 'footer':
                    out.append('<text x="%.1f" y="%.1f" font-size="%.1f" fill="%s"%s text-anchor="end">%s</text>'
                               % (x + w, baseline, fpx, color, weight, escape(ln)))
                else:
                    tx = x + ins_lr
                    if p.get('bullet'):
                        out.append('<text x="%.1f" y="%.1f" font-size="%.1f" fill="%s">•</text>'
                                   % (tx, baseline, fpx * 0.9, color))
                        tx += fpx * 1.0
                    out.append('<text x="%.1f" y="%.1f" font-size="%.1f" fill="%s"%s>%s</text>'
                               % (tx, baseline, fpx, color, weight, escape(ln)))
                cy += fpx * 1.22
            cy += fpx * 0.28
    out.append('</svg>')
    return '\n'.join(out) + '\n'

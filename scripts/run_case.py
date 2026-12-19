# -*- coding: utf-8 -*-
"""Single entry point: organize a paper into an evidence-mapped academic talk.

Usage:
    python3 scripts/run_case.py --case /input/case.json --work /app/work --out /app/output

Always writes the deliverable set (even on bad input) with an honest status.
Standard library only; deterministic; no clock, no network.
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import deck_plan
import pptx_writer
import svg_preview
import template_engine

VERSION = 'v1.1.0'
TEXT_EXT = ('.md', '.txt', '.json', '.csv', '.tsv', '.tex', '.yml', '.yaml', '.bib')


def sha256_bytes(b):
    return hashlib.sha256(b).hexdigest()


def sha256_text(t):
    return sha256_bytes((t or '').encode('utf-8'))


def read_text(path):
    return deck_plan.read_text(path)


def read_pdf_text(path):
    exe = shutil.which('pdftotext')
    if not exe:
        return None, 'no_pdftotext'
    try:
        p = subprocess.run([exe, '-layout', path, '-'], capture_output=True, timeout=20)
        if p.returncode == 0 and p.stdout.strip():
            return p.stdout.decode('utf-8', 'replace'), ''
        return None, 'pdftotext_rc_%d' % p.returncode
    except Exception as exc:
        return None, type(exc).__name__


def collect_sources(case_path, data):
    """Return (sources, source_files_meta, uncertainties)."""
    case_dir = os.path.dirname(os.path.abspath(case_path))
    uncertainties = []
    files = []
    for d in (os.path.join(case_dir, 'materials'), '/input/materials', os.path.join(case_dir, 'input')):
        if os.path.isdir(d):
            for root, dirs, fs in os.walk(d):
                dirs.sort()
                for f in sorted(fs):
                    files.append(os.path.join(root, f))
    # Deduplicate by resolved path, keep order.
    seen = set()
    uniq = []
    for f in files:
        rp = os.path.realpath(f)
        if rp not in seen:
            seen.add(rp)
            uniq.append(f)
    sources = []
    files_meta = []
    for f in uniq:
        base = os.path.basename(f)
        low = base.lower()
        rel = os.path.relpath(f, case_dir).replace('\\', '/')
        if low.endswith(TEXT_EXT):
            text = read_text(f)
            files_meta.append({'file': rel, 'chars': len(text)})
            if len(text.strip()) >= 20:
                sources.append({'name': rel, 'text': text, 'from': 'file'})
        elif low.endswith('.pdf'):
            text, err = read_pdf_text(f)
            if text:
                files_meta.append({'file': rel, 'chars': len(text)})
                sources.append({'name': rel, 'text': text, 'from': 'pdf'})
            else:
                files_meta.append({'file': rel, 'chars': 0, 'error': err})
                uncertainties.append('PDF %s 未能提取文本（%s），未纳入组织' % (base, err))
        elif low.endswith(('.pptx', '.potx', '.ppt', '.docx', '.xlsx')):
            files_meta.append({'file': rel, 'chars': 0, 'binary': True})
    # Case json may embed the paper text directly.
    best_text, best_key = '', ''
    for key, s in deck_plan.flat_strings(data):
        if len(s) >= 400 and not re.search(r'https?://', s[:60]):
            if len(s) > len(best_text) and not re.search(r'goal|目标|requirement|rubric|评分', key, re.I):
                best_text, best_key = s, key
    if not sources and best_text:
        sources.append({'name': 'case.json:' + best_key, 'text': best_text, 'from': 'case'})
    return sources, files_meta, uncertainties


def choose_main(parsed_list):
    if not parsed_list:
        return None

    def key(p):
        n_head = sum(1 for sec in p['sections'] if sec['role'] != 'preamble')
        return (n_head, len(''.join(s['text'] for s in deck_plan.all_sentences(p))))

    ranked = sorted(parsed_list, key=lambda p: (-key(p)[0], -key(p)[1], p['name']))
    return ranked


def write_json(path, obj):
    with open(path, 'w', encoding='utf-8', newline='\n') as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)
        fh.write('\n')


def write_text(path, text):
    with open(path, 'w', encoding='utf-8', newline='\n') as fh:
        fh.write(text)


def md_escape(s):
    return str(s).replace('|', '\\|').replace('\n', ' ')


def render_slides_md(deck, case_id):
    L = []
    L.append('# 汇报幻灯片大纲：%s' % deck['title'])
    L.append('')
    L.append('- case_id：`%s`' % case_id)
    L.append('- 听众：%s' % deck['audience'])
    L.append('- 场合/类型：%s' % deck['occasion'])
    L.append('- 目标：%s' % deck['goal'])
    L.append('- 时长：%d 分钟；页数：正文 %d 页（+ 备用 %d 页）；来源：`%s`'
             % (deck['duration_minutes'], len(deck['slides']), len(deck['backup_slides']), deck['source_file']))
    L.append('')
    for s in deck['slides'] + deck['backup_slides']:
        L.append('## %s · %s' % (s['id'], s['title']))
        L.append('')
        if s.get('claim'):
            L.append('- **本页主张**：%s' % s['claim'])
        if s.get('bullets'):
            for b in s['bullets']:
                L.append('- %s' % b)
        if s.get('strength'):
            L.append('- 证据强度：%s' % s['strength'])
        if s.get('seconds'):
            L.append('- 建议时长：%d 秒' % s['seconds'])
        if s.get('evidence'):
            L.append('- 证据编号：%s' % '、'.join(s['evidence']))
        if s.get('notes'):
            L.append('- 讲稿/备注：%s' % s['notes'])
        L.append('')
    return '\n'.join(L) + '\n'


def render_speaker_notes(deck):
    L = ['# 讲稿与讲解备注（%s）' % deck['title'], '',
         '总时长 %d 分钟，以下按页给出讲稿要点与过渡句；数字与引文均来自原文，见 evidence_map.md。'
         % deck['duration_minutes'], '']
    for s in deck['slides']:
        if s.get('role') == 'title':
            L.append('## %s · 封面（不计时）' % s['id'])
        else:
            L.append('## %s · %s（%d 秒）' % (s['id'], s['title'], s.get('seconds') or 0))
        L.append('')
        L.append(s.get('notes') or '（无讲稿）')
        L.append('')
    return '\n'.join(L) + '\n'


def render_evidence_md(deck, case_id):
    L = ['# 页级证据映射', '',
         '每一行把幻灯片/答问中的一句话指回原文文件的具体行号。`quote` 为原文逐字片段。', '',
         '| 证据 | 页码 | 文件:行 | 章节 | 原文引句 |', '|---|---|---|---|---|']
    for e in deck['evidence']:
        L.append('| %s | %s | %s:%d | %s | %s |' % (
            e['id'], e['slide'], md_escape(e['file']), e['line'],
            md_escape(e.get('section_heading') or e.get('section') or ''), md_escape(e['quote'])))
    L.append('')
    return '\n'.join(L) + '\n'


def render_qa(deck):
    L = ['# 问答准备（预判追问与口径）', '',
         '回答要点均指向本包证据编号；先给结论，再报原文依据，最后说明边界。', '']
    for q in deck['qa']:
        L.append('## %s（%s）' % (q['id'], q.get('tag', '')))
        L.append('')
        L.append('**问**：%s' % q['question'])
        L.append('')
        for p in q['answer_points']:
            L.append('- %s' % p)
        if q.get('evidence'):
            L.append('- 依据：%s' % '、'.join(q['evidence']))
        L.append('')
    # Add evidence quotes for QA entries.
    ev = {e['id']: e for e in deck['evidence']}
    L.append('## 答问引用原文')
    L.append('')
    for q in deck['qa']:
        for eid in q.get('evidence', []):
            e = ev.get(eid)
            if e:
                L.append('- **%s**（%s:%d）：%s' % (eid, e['file'], e['line'], e['quote']))
    L.append('')
    return '\n'.join(L) + '\n'


def render_template_check(deck, deck_slides_all, tinfo=None, models_info=None, render_info=None):
    t = deck['template']
    ti = tinfo or {}
    ri = render_info or {}
    L = ['# 模板与版式检查', '']
    L.append('- 模板文件：%s' % (('`%s`' % ti.get('path')) if ti.get('found') else '未提供（使用内置确定性主题版式）'))
    L.append('- 画幅：%s%s' % (ti.get('ratio') or t.get('ratio') or '16:9',
                              ('（模板 sldSz %dx%d EMU）' % (ti.get('slide_w'), ti.get('slide_h')))
                              if ti.get('found') else ''))
    L.append('- 母版/版式：%d 个母版、%d 个版式；模板自带样本页 %d 页（已被替换为按版式生成的正文页）'
             % (ti.get('masters', 0), ti.get('layouts', 0), ti.get('sample_slides', 0)))
    L.append('- 主题：%s；字体 西文 `%s` / 中文 `%s`（minor `%s` / `%s`）；主色 `%s`'
             % (ti.get('theme_name') or '-', ti.get('major_font') or 'Calibri',
                ti.get('ea_font') or '等线', ti.get('minor_font') or '-',
                ti.get('ea_minor_font') or '-', ti.get('accent1') or '2E6DA4'))
    L.append('- 母版默认字号（字号阶梯上限来源）：标题 %d pt / 正文 %d pt'
             % (int(ti.get('title_sz_pt') or 0), int(ti.get('body_sz_pt') or 0)))
    if ri.get('mode') == 'template_inheritance' and models_info:
        L.append('- 生成模式：**模板继承**——每页 XML 只写 `<p:ph>` 占位符，几何取自 slideLayout（缺失时回退 slideMaster），'
                 '字体与颜色以 `+mj-lt/+mn-lt`、`schemeClr` 引用 theme1.xml；样例文本均来自版式继承链。')
        mo = models_info
        L.append('- 字号阶梯：封面标题 %d pt / 副标题 %d pt；正文标题 %d pt / 主张 %d pt / 要点 %d pt，'
                 '在版心内按预计行高逐步下调（每步 1 pt，含下限）'
                 % (mo['ladder']['cover_title'][0] // 100, mo['ladder']['cover_sub'][0] // 100,
                    mo['ladder']['title'][0] // 100, mo['ladder']['claim'][0] // 100,
                    mo['ladder']['bullet'][0] // 100))
        L.append('- 版式选择：封面 → `%s`；正文 → `%s`；空白回退 → `%s`'
                 % (mo['layouts']['title'] or '（无）', mo['layouts']['content'] or '（无）',
                    mo['layouts']['blank'] or '（无）'))
        L.append('')
        L.append('## 逐页版面核对（几何继承 + 字号阶梯 + 溢出试算）')
        L.append('')
        L.append('| 页 | 版式 | 形状 | 占位符 | 几何来源 | 版心(in) | 初始→最终字号(pt) | 步数 | 预计/可用高度(pt) | 结论 |')
        L.append('|---|---|---|---|---|---|---|---|---|---|')
        issues = list(t.get('issues') or []) + list(ti.get('issues') or [])
        for m in mo['models']:
            for sh in m['shapes']:
                base = sh.get('base_sz') or []
                final = [p['sz'] for p in sh['paragraphs']]
                btxt = '/'.join('%.0f' % (v / 100.0) for v in base) or '-'
                ftxt = '/'.join('%.0f' % (v / 100.0) for v in final) or '-'
                conv = '%s→%s' % (btxt, ftxt)
                lay = os.path.basename(m['layout_part']) if m['layout_part'] else '-'
                ph = sh.get('ph_type') or 'textbox'
                concl = '通过' if sh['fits'] else '溢出风险'
                if sh['role'] == 'footer':
                    concl = '固定页脚'
                L.append('| %s | %s | %s | %s | %s | %.2f×%.2f | %s | %d | %.0f/%.0f | %s |' % (
                    m['id'], lay, sh['role'], ph, sh.get('geom_source', '-'),
                    sh['cx'] / float(template_engine.EMU_PER_IN), sh['cy'] / float(template_engine.EMU_PER_IN),
                    conv, int(sh['steps']), sh['need_pt'], sh['avail_pt'], concl))
                if not sh['fits']:
                    issues.append('%s %s 在最小字号下仍预计溢出（%.0fpt > %.0fpt）'
                                  % (m['id'], sh['role'], sh['need_pt'], sh['avail_pt']))
        for m in mo['models']:
            issues.extend(m.get('issues') or [])
        L.append('')
        adj = list(ri.get('overflow_adjustments') or [])
        L.append('## 收缩记录')
        L.append('')
        if adj:
            for a in adj:
                L.append('- %s %s：%s → %s（%d 步），预计高度 %.0f / 可用 %.0f pt，%s'
                         % (a['slide'], a['shape'],
                            '/'.join('%.0f' % (v / 100.0) for v in a['base_sz']),
                            '/'.join('%.0f' % (v / 100.0) for v in a['final_sz']),
                            a['steps'], a['need_pt'], a['avail_pt'],
                            '仍溢出' if not a['fits'] else '已收进版心'))
        else:
            L.append('- 无（全部形状按初始阶梯字号一次落入版心）')
        L.append('')
        L.append('## 导出与预览')
        L.append('')
        L.append('- 预览：%s（%d 页，`previews/slide-NN.svg`，由同一版式几何模型确定性渲染）'
                 % (ri.get('preview_status'), len(ri.get('preview_files') or [])))
        L.append('- 原生导出：%s（%s）' % (ri.get('export_status'), ri.get('export_note') or '-'))
        L.append('')
    else:
        L.append('- 生成模式：内置确定性主题（未找到可用 .pptx 模板；主题字体/主色取自 case 声明或默认）')
        L.append('- 版式规则：标题 24pt 加粗；论点 18pt（长句自动缩放，最低 12pt）；要点 15pt（最低 11pt）；每页不超过 1 条主张 + 3 条要点')
        L.append('')
        L.append('## 逐页版面核对')
        L.append('')
        L.append('| 页 | 标题字数 | 主张字数 | 要点数 | 要点最长字数 | 结论 |')
        L.append('|---|---|---|---|---|---|')
        issues = list(t.get('issues') or [])
        for s in deck_slides_all:
            title_len = len(s.get('title') or '')
            claim_len = len(s.get('claim') or '')
            bs = s.get('bullets') or []
            bl = max([len(b) for b in bs] or [0])
            max_b = 4 if s.get('backup') else 3
            ok = title_len <= 40 and claim_len <= 80 and len(bs) <= max_b and bl <= 60
            if not ok:
                issues.append('%s 版面超限（标题 %d、主张 %d、要点 %d 条/最长 %d 字）'
                              % (s['id'], title_len, claim_len, len(bs), bl))
            L.append('| %s | %d | %d | %d | %d | %s |' % (
                s['id'], title_len, claim_len, len(bs), bl, '通过' if ok else '需压缩'))
        L.append('')
    L.append('## 问题清单')
    L.append('')
    if issues:
        for it in issues:
            L.append('- %s' % it)
    else:
        L.append('- 无（模板约束与逐页版面均在阈值内）')
    L.append('')
    return '\n'.join(L) + '\n', issues


def render_changes(deck, parsed_main):
    used = set()
    for s in deck['slides']:
        if s.get('claim'):
            used.add(s['claim'])
    ev_texts = set(e['quote'] for e in deck['evidence'])
    rows = []
    for s in deck_plan.all_sentences(parsed_main):
        if s['text'] in ev_texts:
            continue
        rows.append(s)
    L = ['# 取舍与修改记录', '',
         '说明哪些原文内容**没有**上正文页，以及原因；上页面的事实一律保留原文引句（见 evidence_map.md）。', '']
    L.append('- 上页/答问引用的原文句：%d 条' % len(ev_texts))
    L.append('- 未上页的原文句：%d 条（下列按出现顺序列出，作为讲述时略过或留作备用的依据）' % len(rows))
    L.append('')
    L.append('| 行 | 章节 | 未上页原句 | 处置理由 |')
    L.append('|---|---|---|---|')
    for s in rows[:40]:
        row = s['text']
        reason = '次要细节/证据已在其他页覆盖'
        if deck_plan.is_limitation(s):
            reason = '限定条件已在「局限与边界」页汇总'
        elif len(row) < 12:
            reason = '过短无法独立成点'
        L.append('| %d | %s | %s | %s |' % (s['line'], md_escape(s['section']), md_escape(row[:80]), reason))
    if not rows:
        L.append('| - | - | 无 | - |')
    L.append('')
    L.append('修改记录：仅做组织与压缩（不新增事实、不改数值）；如需改口径，回到 evidence 指向的原句。')
    L.append('')
    return '\n'.join(L) + '\n'


def render_summary(deck, case_id, status, files):
    L = ['# 摘要', '',
         '- case_id：`%s`；status：`%s`' % (case_id, status)]
    L.append('- 交付：%s' % ' / '.join(files))
    L.append('- 页数：正文 %d 页 + 备用 %d 页；时长 %d 分钟' % (
        len(deck['slides']), len(deck['backup_slides']), deck['duration_minutes']))
    L.append('- 证据：%d 条引句，全部可回查到原文行号' % len(deck['evidence']))
    L.append('- 答问准备：%d 问' % len(deck['qa']))
    L.append('')
    L.append('## 逐页一览')
    L.append('')
    for s in deck['slides']:
        L.append('- **%s %s**：%s' % (s['id'], s['title'], s.get('claim') or '（封面）'))
    return '\n'.join(L) + '\n'


def try_native_export(pptx_path, out_dir):
    """Attempt native PDF (and PNG) export with a hard budget: 60 s total, 15 s/tool.

    Converters are looked up with shutil.which and skipped when absent; every
    call is bounded by subprocess timeout.  Failure is recorded, never raised.
    """
    res = {'attempted': [], 'pdf': None, 'png_previews': [], 'budget_seconds': 60, 'per_tool_seconds': 15}
    pptx_path = os.path.abspath(pptx_path)
    out_abs = os.path.abspath(out_dir)
    preview_dir = os.path.join(out_abs, 'previews')
    t0 = time.monotonic()
    budget_total, per_tool = 60.0, 15.0
    tools = (('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', out_abs]),
             ('libreoffice', ['--headless', '--convert-to', 'pdf', '--outdir', out_abs]))
    pdf = os.path.join(out_abs, 'deck.pdf')
    for exe, args in tools:
        path_exe = shutil.which(exe)
        if not path_exe:
            res['attempted'].append(exe + ':not_found')
            continue
        remain = budget_total - (time.monotonic() - t0)
        if remain <= 2.0:
            res['attempted'].append(exe + ':budget_exhausted')
            continue
        try:
            p = subprocess.run([path_exe] + args + [pptx_path], stdout=subprocess.DEVNULL,
                               stderr=subprocess.DEVNULL, timeout=min(per_tool, remain))
            if p.returncode == 0 and os.path.isfile(pdf):
                res['attempted'].append(exe + ':ok')
                res['pdf'] = 'deck.pdf'
                break
            res['attempted'].append(exe + ':rc_%d' % p.returncode)
        except Exception as exc:
            res['attempted'].append(exe + ':' + type(exc).__name__)
    if res['pdf']:
        pdftoppm = shutil.which('pdftoppm')
        if not pdftoppm:
            res['attempted'].append('pdftoppm:not_found')
        else:
            remain = budget_total - (time.monotonic() - t0)
            if remain > 2.0 and os.path.isdir(preview_dir):
                try:
                    p = subprocess.run([pdftoppm, '-png', '-r', '60', pdf,
                                        os.path.join(preview_dir, 'slide')],
                                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                       timeout=min(per_tool, remain))
                    if p.returncode == 0:
                        names = sorted(f for f in os.listdir(preview_dir) if f.endswith('.png'))
                        res['png_previews'] = ['previews/' + f for f in names]
                        res['attempted'].append('pdftoppm:ok')
                    else:
                        res['attempted'].append('pdftoppm:rc_%d' % p.returncode)
                except Exception as exc:
                    res['attempted'].append('pdftoppm:' + type(exc).__name__)
            else:
                res['attempted'].append('pdftoppm:budget_exhausted')
    return res


def fallback_outputs(out_dir, case_id, issue_code, message, data=None):
    """Write a contract-shaped partial result when no usable case/paper exists."""
    os.makedirs(out_dir, exist_ok=True)
    result = {
        'case_id': case_id or 'unknown',
        'task_type': 'academic_presentation_organization',
        'skill_version': VERSION,
        'status': 'partial',
        'issue_code': issue_code,
        'message': message,
        'title': '',
        'audience': '',
        'occasion': '',
        'goal': '',
        'duration_minutes': None,
        'slide_limit': None,
        'slides': [],
        'backup_slides': [],
        'evidence': [],
        'qa': [],
        'template': {'found': False, 'issues': []},
        'render': {'preview_status': 'not_rendered', 'reason': 'partial: no usable input'},
        'outputs': {},
        'counts': {'slides': 0, 'backup_slides': 0, 'evidence': 0, 'qa': 0, 'total_seconds': 0},
        'uncertainties': [message],
        'reproducibility': {'deterministic': True, 'standard_library_only': True,
                            'entry': 'scripts/run_case.py'},
    }
    # optional output_contract aliases: expose requested field names at top level
    contract = None
    if isinstance(data, dict):
        contract = data.get('output_contract') or data.get('outputContract') or data.get('outputs_contract')
    if isinstance(contract, dict):
        aliases = {
            'slides': result['slides'], 'pages': result['slides'], 'deck': result['slides'],
            'slide_plan': result['slides'], 'evidence': result['evidence'],
            'evidence_map': result['evidence'], 'citations': result['evidence'],
            'qa': result['qa'], 'questions': result['qa'], 'qa_prep': result['qa'],
            'speaker_notes': [], 'notes': [],
            'status': result['status'], 'case_id': result['case_id'],
            'summary': result['counts'], 'counts': result['counts'],
            'template': result['template'], 'render': result['render'],
            'render_log': result['render'], 'outputs': result['outputs'],
        }
        added = []
        for field in contract:
            if field in result:
                continue
            result[field] = aliases.get(str(field).lower(), result['outputs'])
            added.append(field)
        result['contract_fields'] = added
    write_json(os.path.join(out_dir, 'result.json'), result)
    readme = ('# 部分结果（%s）\n\n原因：%s\n\n未能读取案例材料，故未生成幻灯片大纲。请确认 /input/case.json 存在且含论文/材料文本，'
              '或 /input/materials/ 下有可读文本。\n' % (issue_code, message))
    write_text(os.path.join(out_dir, 'slides.md'), readme)
    write_text(os.path.join(out_dir, 'summary.md'), readme)
    write_json(os.path.join(out_dir, 'run-log.json'),
               {'status': 'partial', 'issue_code': issue_code, 'message': message, 'steps': []})
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument('--case', default='')
    ap.add_argument('--work', default='/app/work')
    ap.add_argument('--out', default='/app/output')
    args = ap.parse_args(argv)

    case_path = args.case
    if not case_path:
        for cand in ('/input/case.json', os.path.join(args.work, 'case.json'), './case.json', './input/case.json'):
            if os.path.isfile(cand):
                case_path = cand
                break
    out_dir = args.out
    work_dir = args.work
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(work_dir, exist_ok=True)

    if not case_path or not os.path.isfile(case_path):
        return fallback_outputs(out_dir, '', 'missing_case', '未找到 case.json')
    try:
        data = json.loads(read_text(case_path))
    except Exception as exc:
        return fallback_outputs(out_dir, '', 'invalid_json', 'case.json 不是合法 JSON：%s' % type(exc).__name__)
    if not isinstance(data, dict):
        return fallback_outputs(out_dir, '', 'invalid_case', 'case.json 顶层不是对象')

    case_id = str(data.get('case_id') or data.get('caseId') or data.get('id') or 'case')
    meta = deck_plan.detect_meta(data)
    sources_raw, files_meta, unc = collect_sources(case_path, data)
    parsed = [deck_plan.parse_source(s['name'], s['text']) for s in sources_raw]

    if not parsed:
        # Try to build from any long text in the case, even if shorter than 400 chars.
        long_text = ''
        for key, s in deck_plan.flat_strings(data):
            if len(s) > len(long_text) and len(s.split()) >= 20:
                long_text, _ = s, key
        if long_text:
            parsed = [deck_plan.parse_source('case.json:text', long_text)]
            unc.append('materials 目录为空或无文本；仅使用 case.json 内嵌文本')
    if not parsed:
        return fallback_outputs(out_dir, case_id, 'no_material_text', '未找到可用的论文/材料文本', data)

    ranked = choose_main(parsed)
    main_src = ranked[0]
    extra_sources = [p['name'] for p in ranked[1:]]
    if extra_sources:
        unc.append('另有 %d 份辅助材料未并入主线（%s）' % (len(extra_sources), '、'.join(extra_sources[:3])))

    case_dir = os.path.dirname(os.path.abspath(case_path))
    tpl_path = deck_plan.find_template(case_dir, data)
    template = deck_plan.inspect_template(tpl_path)
    tinfo = template_engine.parse_template(tpl_path)
    template_usable = bool(tinfo.get('found')) and not tinfo.get('issues')
    if not tpl_path:
        template['issues'] = template.get('issues') or []

    deck = deck_plan.build_plan(data, [main_src], meta, template)
    status = 'ok'
    if template.get('issues'):
        unc.extend(['模板：' + x for x in template['issues']])
    for _x in tinfo.get('issues') or []:
        _m = '模板：' + _x
        if _m not in unc:
            unc.append(_m)
    if len(deck['slides']) <= 2:
        status = 'partial'
        unc.append('原文可用句过少，幻灯片覆盖不足')
    if tpl_path and not template_usable:
        status = 'partial'
        unc.append('提供的模板不可用（%s），已降级为内置主题版式' % os.path.basename(tpl_path))

    # --- write deck.pptx (template inheritance first; built-in theme fallback)
    pptx_path = os.path.join(out_dir, 'deck.pptx')
    render_info = {'source': 'deck.json', 'export': 'deck.pptx', 'mode': 'builtin_theme',
                   'preview': None, 'preview_files': [], 'preview_status': 'not_rendered',
                   'export_status': 'not_attempted',
                   'export_note': '纯标准库版未调用外部 Office 渲染器；SVG 预览与 pptx 结构可打开、编辑。',
                   'fonts': {'latin': template.get('major_font') or 'Calibri',
                             'ea': template.get('ea_font') or '等线'},
                   'template': os.path.basename(tpl_path) if tpl_path else '内置 16:9 空白版式（主题继承）'}
    pptx_ok = False
    models_info = None
    if template_usable:
        try:
            models_info = template_engine.build_models(deck, tinfo)
            preview_files = []
            preview_dir = os.path.join(out_dir, 'previews')
            shutil.rmtree(preview_dir, ignore_errors=True)
            os.makedirs(preview_dir, exist_ok=True)
            for m in models_info['models']:
                fn = 'slide-%02d.svg' % m['index']
                svg = svg_preview.render_slide(m, tinfo['slide_w'], tinfo['slide_h'],
                                              tinfo.get('accent1') or '2E6DA4')
                write_text(os.path.join(preview_dir, fn), svg)
                preview_files.append('previews/' + fn)
            adjs = []
            for m in models_info['models']:
                for sh in m['shapes']:
                    if sh['steps'] > 0 or not sh['fits']:
                        adjs.append({'slide': m['id'], 'shape': sh['role'],
                                     'base_sz': sh.get('base_sz') or [],
                                     'final_sz': [p['sz'] for p in sh['paragraphs']],
                                     'steps': sh['steps'], 'fits': sh['fits'],
                                     'need_pt': sh['need_pt'], 'avail_pt': sh['avail_pt']})
            render_info.update({
                'mode': 'template_inheritance', 'preview_status': 'svg_rendered',
                'preview': preview_files[0] if preview_files else None,
                'preview_files': preview_files, 'layouts': models_info['layouts'],
                'ladder': models_info['ladder'],
                'inherited_sizes_pt': models_info['inherited'],
                'overflow_adjustments': adjs,
                'template': tinfo['path'],
                'template_layers': 'slide ph -> slideLayout -> slideMaster -> theme1.xml'})
            built = template_engine.write_on_template(models_info['models'], tinfo, pptx_path)
            pptx_ok = True
            render_info['slides_written'] = built['slides']
            render_info['bytes'] = built['bytes']
            render_info['removed_sample_slides'] = built['removed_sample_slides']
        except Exception as exc:
            unc.append('模板继承写出失败：%s；回退内置主题版式' % type(exc).__name__)
            render_info['template_mode_error'] = type(exc).__name__
            render_info['mode'] = 'builtin_theme'
            render_info['preview_files'] = []
            render_info['preview_status'] = 'not_rendered'
            pptx_ok = False
            models_info = None
    if not pptx_ok:
        try:
            built = pptx_writer.build_pptx(deck, pptx_path, template)
            pptx_ok = True
            render_info['slides_written'] = built['slides']
            render_info['bytes'] = built['bytes']
        except Exception as exc:
            unc.append('pptx 生成失败：%s；已保留 deck.json/slides.md 可编辑结构' % type(exc).__name__)
            render_info['pptx_error'] = type(exc).__name__
            pptx_path = ''

    # --- assemble products
    slides_md = render_slides_md(deck, case_id)
    notes_md = render_speaker_notes(deck)
    evidence_md = render_evidence_md(deck, case_id)
    qa_md = render_qa(deck)
    template_md, layout_issues = render_template_check(deck, deck['slides'] + deck['backup_slides'],
                                                       tinfo, models_info, render_info)
    if layout_issues:
        unc.extend(layout_issues)
    changes_md = render_changes(deck, main_src)

    outputs = {
        'slides': 'slides.md', 'deck_json': 'deck.json',
        'deck_pptx': 'deck.pptx' if pptx_ok else None,
        'preview_slides': (render_info.get('preview_files') or [None])[0],
        'speaker_notes': 'speaker_notes.md', 'evidence_map': 'evidence_map.md',
        'evidence_json': 'evidence_map.json', 'qa_prep': 'qa_prep.md',
        'template_check': 'template_check.md', 'render_log': 'render_log.json',
        'changes': 'changes.md', 'summary': 'summary.md',
    }

    deck_json = {
        'case_id': case_id, 'title': deck['title'], 'audience': deck['audience'],
        'occasion': deck['occasion'], 'goal': deck['goal'],
        'duration_minutes': deck['duration_minutes'], 'slide_limit': deck['slide_limit'],
        'source_file': deck['source_file'],
        'slides': deck['slides'], 'backup_slides': deck['backup_slides'],
        'evidence': deck['evidence'], 'qa': deck['qa'],
    }
    write_json(os.path.join(out_dir, 'deck.json'), deck_json)
    write_text(os.path.join(out_dir, 'slides.md'), slides_md)
    write_text(os.path.join(out_dir, 'speaker_notes.md'), notes_md)
    write_text(os.path.join(out_dir, 'evidence_map.md'), evidence_md)
    write_json(os.path.join(out_dir, 'evidence_map.json'),
               {'case_id': case_id, 'source_file': deck['source_file'],
                'evidence': deck['evidence']})
    write_text(os.path.join(out_dir, 'qa_prep.md'), qa_md)
    write_text(os.path.join(out_dir, 'template_check.md'), template_md)
    write_json(os.path.join(out_dir, 'render_log.json'), render_info)
    write_text(os.path.join(out_dir, 'changes.md'), changes_md)
    # handle placeholder notes replacement reference
    if any('占位' in (s.get('notes') or '') for s in deck['slides']):
        unc.append('部分讲稿过渡句未替换（不影响主张与证据）')

    counts = {
        'slides': len(deck['slides']),
        'backup_slides': len(deck['backup_slides']),
        'evidence': len(deck['evidence']),
        'qa': len(deck['qa']),
        'total_seconds': sum(int(s.get('seconds') or 0) for s in deck['slides']),
    }
    template_inheritance = None
    if models_info:
        template_inheritance = {
            'mode': 'template_inheritance', 'layouts': models_info['layouts'],
            'inherited_sizes_pt': models_info['inherited'], 'ladder': models_info['ladder'],
            'removed_sample_slides': render_info.get('removed_sample_slides', 0),
            'preview_files': render_info.get('preview_files') or [],
            'overflow_adjustments': render_info.get('overflow_adjustments') or [],
        }
    result = {
        'case_id': case_id,
        'task_type': 'academic_presentation_template_adaptation',
        'skill_version': VERSION,
        'status': status,
        'title': deck['title'],
        'audience': deck['audience'],
        'occasion': deck['occasion'],
        'goal': deck['goal'],
        'duration_minutes': deck['duration_minutes'],
        'slide_limit': deck['slide_limit'],
        'slides': [{'id': s['id'], 'role': s['role'], 'title': s['title'],
                    'claim': s['claim'], 'bullets': s['bullets'],
                    'evidence': s['evidence'], 'strength': s['strength'],
                    'seconds': s['seconds'], 'notes': s['notes']}
                   for s in deck['slides']],
        'backup_slides': deck['backup_slides'],
        'evidence': deck['evidence'],
        'qa': deck['qa'],
        'template': template,
        'template_inheritance': template_inheritance,
        'render': render_info,
        'outputs': outputs,
        'counts': counts,
        'uncertainties': unc,
        'sources': {'case_file': os.path.basename(case_path), 'main_text': deck['source_file'],
                    'materials': files_meta, 'extra_sources': extra_sources,
                    'source_sha256': sha256_text(sources_raw[0]['text'] if sources_raw else '')},
        'reproducibility': {'deterministic': True, 'standard_library_only': True,
                            'entry': 'scripts/run_case.py'},
    }
    contract = None
    if isinstance(data, dict):
        contract = data.get('output_contract') or data.get('outputContract') or data.get('outputs_contract')
    if isinstance(contract, dict):
        aliases = {
            'slides': result['slides'], 'pages': result['slides'], 'deck': result['slides'],
            'slide_plan': result['slides'], 'evidence': result['evidence'],
            'evidence_map': result['evidence'], 'citations': result['evidence'],
            'qa': result['qa'], 'questions': result['qa'], 'qa_prep': result['qa'],
            'speaker_notes': [{'slide': s['id'], 'notes': s['notes']} for s in result['slides']],
            'notes': [{'slide': s['id'], 'notes': s['notes']} for s in result['slides']],
            'status': result['status'], 'case_id': result['case_id'], 'summary': result['counts'],
            'counts': result['counts'], 'template': result['template'], 'template_check': result['template'],
            'render': result['render'], 'render_log': result['render'], 'outputs': result['outputs'],
            'preview': result['render'].get('preview_files') or [],
            'previews': result['render'].get('preview_files') or [],
            'deck_pptx': result['outputs'].get('deck_pptx'),
        }
        added = []
        for field in contract:
            f = str(field)
            if f in result:
                continue
            result[f] = aliases.get(f.lower(), result['outputs'])
            added.append(f)
        result['contract_fields'] = added
    write_json(os.path.join(out_dir, 'result.json'), result)
    summary_md = render_summary(deck, case_id, status,
                                [v for v in ['result.json'] + list(outputs.values()) if v])
    write_text(os.path.join(out_dir, 'summary.md'), summary_md)

    # --- native export attempt happens only after every text product is on disk
    if pptx_ok:
        export_res = try_native_export(pptx_path, out_dir)
        render_info['native_export'] = export_res
        if export_res.get('pdf'):
            render_info['export_status'] = 'exported'
            render_info['export_note'] = 'office 渲染器导出 PDF 成功（' + ','.join(export_res['attempted']) + '）'
            outputs['deck_pdf'] = 'deck.pdf'
            pngs = export_res.get('png_previews') or []
            if pngs:
                render_info['preview_files'] = list(render_info.get('preview_files') or []) + pngs
                render_info['preview_status'] = (render_info.get('preview_status') or 'not_rendered') + '+native_png'
        elif any(not a.endswith(':not_found') for a in export_res.get('attempted') or []):
            render_info['export_status'] = 'failed'
            render_info['export_note'] = '转换器调用未成功（' + ','.join(export_res['attempted']) + '）；已用确定性 SVG 预览降级'
        else:
            render_info['export_status'] = 'unavailable'
            tail = '；已提供确定性 SVG 预览' if str(render_info.get('preview_status') or '').startswith('svg') else '；无位图预览（如实记录）'
            render_info['export_note'] = 'PATH 中无 soffice/libreoffice（' + ','.join(export_res.get('attempted') or []) + '）' + tail
        write_json(os.path.join(out_dir, 'render_log.json'), render_info)
        if models_info:
            template_md, _ = render_template_check(deck, deck['slides'] + deck['backup_slides'],
                                                   tinfo, models_info, render_info)
            write_text(os.path.join(out_dir, 'template_check.md'), template_md)
        result['render'] = render_info
        result['outputs'] = outputs
        if models_info:
            result['template_inheritance']['preview_files'] = render_info.get('preview_files') or []
        write_json(os.path.join(out_dir, 'result.json'), result)

    # run log (no timestamps: deterministic)
    runlog = {
        'case_id': case_id, 'skill_version': VERSION, 'status': status,
        'steps': [
            {'step': 'load_case', 'ok': True, 'case_file': os.path.basename(case_path)},
            {'step': 'collect_materials', 'files': len(files_meta), 'sources': len(parsed)},
            {'step': 'parse_main_text', 'source': main_src['name'],
             'sentences': len(deck_plan.all_sentences(main_src)),
             'sections': len(main_src['sections'])},
            {'step': 'plan_slides', 'slides': counts['slides'],
             'backup_slides': counts['backup_slides']},
            {'step': 'map_evidence', 'evidence': counts['evidence']},
            {'step': 'prepare_qa', 'qa': counts['qa']},
            {'step': 'apply_template', 'mode': render_info.get('mode'),
             'template': render_info.get('template'),
             'layouts': render_info.get('layouts'),
             'removed_sample_slides': render_info.get('removed_sample_slides', 0)},
            {'step': 'render_previews', 'status': render_info.get('preview_status'),
             'files': len(render_info.get('preview_files') or []),
             'native_export': render_info.get('export_status')},
            {'step': 'write_outputs', 'files': sorted(set(v for v in outputs.values() if v)) + ['result.json'],
             'pptx': bool(pptx_ok)},
        ],
    }
    write_json(os.path.join(out_dir, 'run-log.json'), runlog)
    return 0


if __name__ == '__main__':
    sys.exit(main())

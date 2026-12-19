# -*- coding: utf-8 -*-
"""Deterministic parsing and slide planning for an academic report.

Input: case.json + text materials.  Output: a plan dict that maps every
on-slide claim back to an exact sentence and its source file / line.
Standard library only; no clock, no randomness, no network.
"""
import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET

NUMBER_RE = re.compile(r'\d+(?:\.\d+)?\s*(?:%|％|倍|例|名|人|只|天|周|月|年|h|min|s|mg|ml|mmol|μmol|°C)?')
CJK_RE = re.compile(r'[\u4e00-\u9fff]')

ROLE_PATTERNS = (
    ('limitations', r'(limitations?|study limitations?|局限|局限性|研究局限|不足|缺陷)'),
    ('background', r'(abstract|summary of background|引言|introduction|background|背景|研究背景|问题|motivation)'),
    ('methods', r'(methods?|materials? and methods?|methodology|方法|方法学|材料与方法|实验设计|实验与方法|研究设计|数据与方法)'),
    ('results', r'(results?|findings?|结果|结果与分析|研究结果)'),
    ('discussion', r'(discussion|讨论|讨论与分析)'),
    ('conclusion', r'(conclusions?|结论|结论与展望|总结|结语)'),
    ('references', r'(references?|参考文献|致谢|acknowledg)'),
)

TEXT_EXT = ('.md', '.txt', '.json', '.csv', '.tsv', '.tex', '.yml', '.yaml')


def read_text(path):
    with open(path, 'rb') as fh:
        raw = fh.read()
    for enc in ('utf-8-sig', 'utf-8', 'gb18030', 'latin-1'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode('utf-8', 'replace')


def flat_strings(obj, prefix=''):
    """Yield (key_path, string) for all strings in a nested JSON value."""
    if isinstance(obj, str):
        yield prefix, obj
    elif isinstance(obj, dict):
        for k in obj:
            for item in flat_strings(obj[k], (prefix + '.' + k) if prefix else str(k)):
                yield item
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            for item in flat_strings(v, '%s[%d]' % (prefix, i)):
                yield item


def _find_key(data, names):
    for k, v in data.items():
        if str(k).lower() in names and isinstance(v, (str, int, float)):
            return v
    return None


def _search_key(data, words):
    for k, v in data.items():
        lk = str(k).lower()
        if any(w in lk for w in words) and isinstance(v, (str, int, float)) and len(str(v).strip()) <= 200:
            return v
    return None


def detect_meta(data):
    """Read audience / occasion / goal / duration / slide limit if present."""
    meta = {}
    meta['audience'] = _search_key(data, ('audience', '听众', '受众', '对象')) or ''
    meta['occasion'] = _search_key(data, ('occasion', 'report_type', '类型', '场合', '场景', 'report_goal_type')) or ''
    meta['goal'] = _search_key(data, ('goal', 'purpose', '目标', '目的', '要求')) or ''
    dur = _search_key(data, ('duration', 'minutes', '时长', '分钟'))
    if dur is None:
        for key, s in flat_strings(data):
            if re.search(r'时长|duration', key, re.I):
                dur = s
                break
    meta['duration_raw'] = dur
    meta['duration_minutes'] = parse_minutes(dur) or parse_minutes(meta['goal']) or parse_minutes(meta['occasion']) or 10
    limit = _search_key(data, ('slide_limit', 'max_slides', 'slide_count', '页数', '张数'))
    if limit is None:
        for key, s in flat_strings(data):
            if re.search(r'slide|页数|张数', key, re.I):
                limit = s
                break
    meta['slide_limit_raw'] = limit
    meta['slide_limit'] = parse_int(limit)
    # Free-text hints like "10 分钟" / "12 页" inside any short string.
    if not meta['duration_minutes'] or meta['duration_minutes'] == 10:
        m = re.search(r'(\d{1,3})\s*分钟', str(meta['goal']) + ' ' + str(meta['occasion']))
        if m:
            meta['duration_minutes'] = int(m.group(1))
    if meta['slide_limit'] is None:
        for key, s in flat_strings(data):
            if len(s) <= 120:
                m = re.search(r'(\d{1,2})\s*(?:页|张|slides?)', s)
                if m and re.search(r'页数|不多于|不超过|限制|最多|limit|max|slide', key + ' ' + s, re.I):
                    meta['slide_limit'] = int(m.group(1))
                    break
    if meta['slide_limit'] is None:
        m = re.search(r'(?:不超过|最多|不多于)\s*(\d{1,2})\s*(?:页|张)', str(meta['goal']))
        if m:
            meta['slide_limit'] = int(m.group(1))
    return meta


def parse_minutes(v):
    if v is None:
        return None
    if isinstance(v, (int, float)) and 0 < v <= 180:
        return int(round(v))
    s = str(v)
    m = re.search(r'(\d{1,3})\s*(?:分钟|min)', s, re.I)
    if m:
        return int(m.group(1))
    if re.fullmatch(r'\s*\d{1,3}\s*', s) and 0 < int(s) <= 180:
        return int(s.strip())
    return None


def parse_int(v):
    if v is None:
        return None
    if isinstance(v, (int, float)) and 0 < v <= 60:
        return int(v)
    m = re.search(r'(\d{1,2})', str(v))
    return int(m.group(1)) if m else None


def heading_role(line):
    s = line.strip()
    if not s or len(s) > 48:
        return None
    has_md = s.startswith('#')
    s2 = re.sub(r'^[#*\s]+', '', s).strip('* ').strip()
    s2 = re.sub(r'^(?:\d+(?:\.\d+)*[\.、)）]?\s*)', '', s2)
    s2 = re.sub(r'^[一二三四五六七八九十]+[、.．]\s*', '', s2)
    s2 = s2.strip('：: ')
    if not s2 or len(s2) > 24:
        return None
    low = s2.lower()
    for role, pat in ROLE_PATTERNS:
        if re.fullmatch(pat, low, flags=re.I):
            return role
        if has_md and re.match(r'^(?:' + pat + r')(?:\s*[（(].*)?$', low, flags=re.I):
            return role
    return None


def split_sentences(line):
    parts = re.split(r'(?<=[。！？!?；;])|(?<=\.)\s+(?=[A-Z0-9])', line)
    out = []
    for p in parts:
        p = p.strip()
        if len(p) >= 6:
            out.append(p)
    return out


def parse_source(name, text):
    """Split one text into sections and sentences with line locators."""
    lines = text.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    sections = []
    cur = {'role': 'preamble', 'heading': '', 'line': 0, 'sentences': []}
    sections.append(cur)
    for i, raw in enumerate(lines, 1):
        role = heading_role(raw)
        if role:
            cur = {'role': role, 'heading': raw.strip(), 'line': i, 'sentences': []}
            sections.append(cur)
            continue
        if raw.strip().startswith('#'):
            continue
        for sent in split_sentences(raw):
            cur['sentences'].append({'line': i, 'text': sent, 'section': cur['role'],
                                     'heading': cur['heading']})
    sections = [s for s in sections if s['sentences']]
    # If a document has no recognised headings at all, assign roles by order.
    if len(sections) == 1 and sections[0]['role'] == 'preamble':
        sents = sections[0]['sentences']
        n = len(sents)
        for i, s in enumerate(sents):
            q = i / max(1, n)
            s['section'] = 'background' if q < 0.22 else ('methods' if q < 0.48 else (
                'results' if q < 0.86 else 'discussion'))
        sections[0]['role'] = 'body'
        sections[0]['by_role'] = True
    return {'name': name, 'title': guess_title(text, lines), 'sections': sections,
            'line_count': len(lines), 'raw_lines': lines}


def guess_title(text, lines):
    for raw in lines[:8]:
        s = raw.strip()
        if not s:
            continue
        if s.startswith('# ') or s.startswith('Title:'):
            return re.sub(r'^#+\s*|^Title:\s*', '', s).strip('* ')
        if not heading_role(s) and len(s) <= 90 and not s.startswith(('-', '*', '#')):
            return re.sub(r'^[#*\s]+|[*\s]+$', '', s)
    return ''


def all_sentences(parsed):
    out = []
    for sec in parsed['sections']:
        out.extend(sec['sentences'])
    return out


def sentences_by_role(parsed, role):
    return [s for s in all_sentences(parsed) if s['section'] == role]


def has_number(s):
    return bool(NUMBER_RE.search(s))


def is_limitation(s):
    if isinstance(s, dict):
        s = s.get('text', '')
    return bool(re.search(r'局限|不足|受限|不能|无法|未(测量|纳入|考虑|评估|记录|研究)|有待|尚需|仍需|'
                          r'仅(纳入|覆盖|针对|适用)|样本量?(?:较|偏)?(?:小|少)|单中心|单臂|回顾性|'
                          r'limitation|cannot|not (?:measured|included)|small sample|further', s, re.I))


RESULT_CUE = re.compile(r'显著|提高|升高|降低|下降|增加|减少|差异|相关|表明|显示|发现|优于|达到|提升|改善|'
                        r'支持|证实|关联|p\s*[<=>]|increase|decrease|improv|reduc|significant|'
                        r'associat|higher|lower|greater', re.I)
METHOD_CUE = re.compile(r'采用|使用|基于|通过|构建|纳入|选取|收集|采集|分析|模型|样本|队列|随机|对照|'
                        r'问卷|访谈|测序|实验|n\s*=|\d+\s*(?:例|名|人|只|份|位)|we (?:used|collected|'
                        r'analy|recruit)|method|sample', re.I)
GAP_CUE = re.compile(r'然而|但是|但|尚不明确|尚不清楚|缺乏|不足|问题|挑战|未知|however|unknown|'
                     r'little is known|remains unclear|gap', re.I)


def score_sentence(s, role):
    t = s['text']
    sc = 0.0
    if has_number(t):
        sc += 2.0
    if RESULT_CUE.search(t):
        sc += 2.0
    if role == 'results' and not RESULT_CUE.search(t) and not has_number(t):
        sc -= 1.0
    if role == 'methods' and METHOD_CUE.search(t):
        sc += 2.0
    if role == 'background' and GAP_CUE.search(t):
        sc += 2.0
    if role == 'conclusion' and len(t) <= 90:
        sc += 1.0
    if len(t) < 14:
        sc -= 1.0
    if s['line'] <= 3 and role == 'background':
        sc += 0.5
    return sc


def short(text, limit):
    t = text.strip()
    if len(t) <= limit:
        return t
    return t[:limit - 1].rstrip('，,；;、 ') + '…'


def clause(text):
    """First clause of a sentence, kept verbatim (only trimmed)."""
    m = re.split(r'[，,；;：:]', text.strip(), maxsplit=1)
    head = m[0].strip()
    if len(head) >= 8:
        return head
    return text.strip()


def jaccard(a, b):
    sa = set(re.findall(r'[\u4e00-\u9fff]{2}|[A-Za-z]{3,}|\d+(?:\.\d+)?', a))
    sb = set(re.findall(r'[\u4e00-\u9fff]{2}|[A-Za-z]{3,}|\d+(?:\.\d+)?', b))
    if not sa or not sb:
        return 0.0
    return len(sa & sb) / float(len(sa | sb))


def pick(sents, role, k, used):
    cand = [s for s in sents if s.get('_used') is not True and s['text'] not in used]
    cand.sort(key=lambda s: (-score_sentence(s, role), s['line'], s['text']))
    out = []
    for s in cand:
        if any(jaccard(s['text'], o['text']) > 0.72 for o in out):
            continue
        out.append(s)
        if len(out) >= k:
            break
    return out


def strength_of(texts):
    joined = ' '.join(texts)
    if re.search(r'可能|或许|也许|尚需|有待|仍需|提示|初步|探索性|不能完全|无法确定|may |might |'
                 r'suggest|potential|preliminar', joined, re.I):
        return '限定（需注意证据边界）'
    if has_number(joined) and RESULT_CUE.search(joined):
        return '较强（有数值/统计依据）'
    if RESULT_CUE.search(joined):
        return '中等（定性陈述）'
    return '弱（以原文表述为限）'


def bullets_for(sent, section_sents, used_texts, extra_k=2):
    """Supporting bullets drawn verbatim from other sentences in the section."""
    out = []
    own_clause = clause(sent['text'])
    if own_clause != sent['text'] and len(own_clause) >= 8:
        pass
    for s in section_sents:
        if s is sent or s['text'] in used_texts:
            continue
        if jaccard(s['text'], sent['text']) > 0.72:
            continue
        b = short(clause(s['text']), 34)
        if b and b not in out:
            out.append(b)
        if len(out) >= extra_k:
            break
    return out


def build_plan(case, parsed_sources, meta, template):
    main = parsed_sources[0]
    sents = all_sentences(main)
    for s in sents:
        s['_used'] = False

    by = {}
    for s in sents:
        by.setdefault(s['section'], []).append(s)
    if main['sections'] and main['sections'][0]['role'] == 'body':
        roles = ('background', 'methods', 'results', 'discussion')
    elif not any(r in by for r in ('background', 'methods', 'results', 'discussion', 'conclusion')):
        roles = ('background', 'methods', 'results', 'discussion')

    duration = int(meta.get('duration_minutes') or 10)
    limit = meta.get('slide_limit') or max(6, min(14, int(round(duration * 1.2))))
    limit = max(5, min(20, int(limit)))
    n_results = max(1, min(4, limit - 5))

    result_pool = []
    for r in ('results', 'discussion', 'conclusion', 'background', 'preamble'):
        result_pool.extend(by.get(r, []))
    if not result_pool:
        result_pool = list(sents)

    used_texts = set()
    background_sents = by.get('background', []) or [s for s in sents[:2]]
    method_sents = by.get('methods', [])
    limit_sents = [s for s in (by.get('limitations', []) + by.get('discussion', []) + by.get('conclusion', [])
                               + by.get('results', []) + by.get('background', [])) if is_limitation(s)]
    if not limit_sents:
        limit_sents = by.get('limitations', []) or [s for s in sents if is_limitation(s)][:2]
    concl_sents = by.get('conclusion', []) or by.get('discussion', [])[-2:] or result_pool[-2:]

    slides = []
    evidence = []
    ev_seq = [0]

    def add_evidence(slide_id, sent, kind='source'):
        ev_seq[0] += 1
        eid = 'E%02d' % ev_seq[0]
        evidence.append({
            'id': eid, 'slide': slide_id, 'section': sent['section'] or 'body',
            'section_heading': sent.get('heading') or '', 'file': main['name'],
            'line': sent['line'], 'quote': sent['text'], 'kind': kind,
        })
        return eid

    # --- title slide
    title = main['title'] or '学术汇报'
    if meta.get('goal'):
        title = title if title != '学术汇报' else short(str(meta['goal']), 40)
    slides.append({
        'id': 'S01', 'role': 'title', 'title': title,
        'claim': '', 'bullets': [], 'evidence': [], 'notes': '', 'seconds': 0,
        'strength': '', 'backup': False,
    })
    seq = 1

    def add_content(role, label, sent, support_sents=None):
        nonlocal seq
        seq += 1
        sid = 'S%02d' % seq
        support_sents = support_sents or []
        claim = short(sent['text'], 46)
        body_bullets = []
        ev = [add_evidence(sid, sent)]
        for sup in support_sents:
            if not sup or sup['text'] == sent['text']:
                continue
            b = short(sup['text'], 40) if len(sup['text']) <= 40 else short(clause(sup['text']), 38)
            if b not in body_bullets:
                body_bullets.append(b)
            ev.append(add_evidence(sid, sup))
            used_texts.add(sup['text'])
        if not body_bullets:
            body_bullets = bullets_for(sent, by.get(sent['section'], sents), used_texts, 2)
            for b in body_bullets:
                for s2 in by.get(sent['section'], sents):
                    if short(s2['text'], 38) == b or short(clause(s2['text']), 34) == b:
                        ev.append(add_evidence(sid, s2))
                        break
        sec_name = sent.get('heading') or label
        notes = '本页要讲清：%s 依据见原文「%s」第 %d 行（%s）。' % (
            short(sent['text'], 46), main['name'], sent['line'], sec_name)
        if body_bullets:
            notes += '可补充：%s。' % '；'.join(b.rstrip('。') for b in body_bullets[:2])
        notes += ' 过渡：下一页「%s」。' % ('占位')
        title_tail = short(clause(sent['text']), 16)
        slides.append({
            'id': sid, 'role': role, 'title': short(label + '%s' % ('｜' + title_tail if title_tail else ''), 24),
            'claim': claim, 'bullets': body_bullets, 'evidence': ev,
            'notes': notes, 'seconds': 0,
            'strength': strength_of([sent['text']] + [s2['text'] for s2 in support_sents]),
            'backup': False,
        })
        used_texts.add(sent['text'])

    # --- background (problem / gap)
    bg_list = pick(background_sents, 'background', 1, used_texts)
    gap_first = [s for s in background_sents if GAP_CUE.search(s['text'])]
    if gap_first:
        bg_list = [gap_first[0]]
    if bg_list:
        s = bg_list[0]
        sup = [x for x in background_sents if x is not s][:2]
        add_content('background', '背景与问题', s, sup)

    # --- methods
    m_list = pick(method_sents, 'methods', 1, used_texts) if method_sents else []
    if m_list:
        s = m_list[0]
        sup = [x for x in method_sents if x is not s][:2]
        add_content('methods', '数据与方法', s, sup)

    # --- results (k slides)
    picked_results = []
    pool = list(by.get('results', []))
    if len(pool) < n_results:
        for r in ('discussion', 'conclusion', 'background', 'preamble'):
            pool.extend(by.get(r, []))
    if not pool:
        pool = list(sents)
    cand = [s for s in pool if s['text'] not in used_texts]
    cand.sort(key=lambda s: (-score_sentence(s, 'results'), s['line']))
    for s in cand:
        if any(jaccard(s['text'], p['text']) > 0.72 for p in picked_results):
            continue
        picked_results.append(s)
        if len(picked_results) >= n_results:
            break
    if not picked_results and sents:
        picked_results = sents[:n_results]
    for i, s in enumerate(picked_results):
        sup = []
        same_sec = by.get(s['section'], sents)
        for x in same_sec:
            if x is s or x['text'] in used_texts or x['text'] in [p['text'] for p in picked_results]:
                continue
            if jaccard(x['text'], s['text']) > 0.6:
                continue
            if RESULT_CUE.search(x['text']) or has_number(x['text']):
                sup.append(x)
            if len(sup) >= 2:
                break
        add_content('results', '结果 %d' % (i + 1), s, sup)

    # --- limitations
    lim_list = pick(limit_sents, 'limitations', 1, used_texts) if limit_sents else []
    if not lim_list:
        lim_list = pick(by.get('discussion', []) + by.get('conclusion', []), 'limitations', 1, used_texts)
    if lim_list:
        s = lim_list[0]
        sup = [x for x in limit_sents if x is not s][:2]
        add_content('limitations', '局限与边界', s, sup)

    # --- conclusion
    c_list = pick(concl_sents, 'conclusion', 1, used_texts) if concl_sents else []
    if not c_list:
        rest = [x for x in sents if x['text'] not in used_texts]
        c_list = pick(rest[-4:], 'conclusion', 1, used_texts) if rest else ([] if sents else [])
    if c_list:
        s = c_list[0]
        sup = [x for x in concl_sents if x is not s and x['text'] not in used_texts][:2]
        add_content('conclusion', '结论与要点', s, sup)

    # --- timing: title 0; content slides share 92% of talk time
    weights = {'background': 1.0, 'methods': 1.2, 'results': 1.25, 'limitations': 1.0,
               'conclusion': 0.8}
    content = [s for s in slides if s['role'] != 'title']
    tw = sum(weights.get(s['role'], 1.0) for s in content) or 1.0
    budget = int(round(duration * 60 * 0.92))
    for s in slides:
        if s['role'] != 'title':
            s['seconds'] = max(20, int(round(budget * weights.get(s['role'], 1.0) / tw / 5.0)) * 5)

    # --- transitions in notes
    for i, s in enumerate(slides):
        if i == 0:
            nxt = slides[1]['title'] if len(slides) > 1 else ''
            s['notes'] = '开场：本次汇报面向%s，目标是%s。' % (
                meta.get('audience') or '听众', meta.get('goal') or '讲清一篇论文的主线与证据')
            if nxt:
                s['notes'] += ' 先看「%s」。' % nxt
        elif '占位' in s.get('notes', ''):
            nxt = slides[i + 1]['title'] if i + 1 < len(slides) else '问答'
            s['notes'] = s['notes'].replace('占位', short(nxt, 16))

    # --- backup slide
    nums = [s for s in sents if has_number(s['text'])]
    nums.sort(key=lambda s: -score_sentence(s, 'results'))
    backup_bullets = [short(s['text'], 40) for s in nums[:4]]
    backup_ev = []
    if backup_bullets:
        bslide = 'SB1'
        for s in nums[:4]:
            eid = add_evidence(bslide, s)
            backup_ev.append(eid)
    backup = {
        'id': 'SB1', 'role': 'backup', 'title': '备用页：关键数据与答问依据',
        'claim': '以下事实原文可查，仅供答问引用。' if backup_bullets else '',
        'bullets': backup_bullets, 'evidence': backup_ev, 'notes': '',
        'seconds': 0, 'strength': '', 'backup': True,
    }

    # --- Q&A preparation
    qa = []
    def qa_add(q, sent_list, points, tag):
        evs = []
        for s in sent_list:
            if not s:
                continue
            eid = add_evidence('QA', s, 'qa')
            evs.append(eid)
        qa.append({'id': 'Q%02d' % (len(qa) + 1), 'question': q, 'answer_points': points,
                   'evidence': evs, 'tag': tag})

    all_lim = [s for s in sents if is_limitation(s['text'])]
    if all_lim:
        s = all_lim[0]
        qa_add('这项结论在什么范围内成立，有哪些边界？',
               [s], ['按原文回答：' + short(s['text'], 46)], '局限')
    else:
        qa_add('这项结论的适用边界是什么？', [],
               ['原文未明确写出局限；回答时说明“未报告，属不确定项”，不要把结论外推到未研究条件。'], '局限')
        qa[-1].setdefault('note', 'no_source_limit')
    if m_list or method_sents:
        s = (m_list or method_sents)[0]
        qa_add('样本、对照或方法设计是否足以支撑结论？',
               [s], ['引用方法句：' + short(s['text'], 46)], '方法')
    if picked_results:
        s = picked_results[0]
        qa_add('关键数值或差异来自哪里，怎样核对？',
               [s], ['回到原文核对：' + short(s['text'], 46)], '数据')
    disc = by.get('discussion', [])
    if disc:
        s = disc[0]
        qa_add('如何解释观察到的差异或现象（机制上）？',
               [s], ['按讨论原文口径：' + short(s['text'], 46)], '机制')
    if background_sents:
        gap = gap_first[0] if gap_first else background_sents[0]
        qa_add('与已有工作相比，本研究的增量在哪里？',
               [gap], ['回到背景/问题句：' + short(gap['text'], 46)], '定位')
    # cap at 6
    qa = qa[:6]

    return {
        'title': title, 'duration_minutes': duration, 'slide_limit': limit,
        'slides': slides, 'backup_slides': [backup] if backup_bullets else [],
        'evidence': evidence, 'qa': qa, 'source_file': main['name'],
        'source_lines': main['line_count'],
        'audience': str(meta.get('audience') or '未指定（按通用学术汇报处理）'),
        'occasion': str(meta.get('occasion') or '未指定'),
        'goal': str(meta.get('goal') or '讲清论文主线、证据与边界'),
        'template': template,
    }


# ----------------------------------------------------------------------------
# Template inspection
# ----------------------------------------------------------------------------
def inspect_template(path):
    info = {'found': False, 'path': '', 'slide_size': '', 'ratio': '16:9',
            'major_font': '', 'ea_font': '', 'accent1': '', 'masters': 0, 'layouts': 0,
            'sample_slides': 0, 'issues': []}
    if not path or not os.path.isfile(path):
        return info
    info['found'] = True
    info['path'] = os.path.basename(path)
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            info['masters'] = len([n for n in names if re.match(r'ppt/slideMasters/slideMaster\d+\.xml$', n)])
            info['layouts'] = len([n for n in names if re.match(r'ppt/slideLayouts/slideLayout\d+\.xml$', n)])
            info['sample_slides'] = len([n for n in names if re.match(r'ppt/slides/slide\d+\.xml$', n)])
            if 'ppt/presentation.xml' in names:
                root = ET.fromstring(z.read('ppt/presentation.xml'))
                ns = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}
                sz = root.find('p:sldSz', ns)
                if sz is not None:
                    cx, cy = int(sz.get('cx', '0')), int(sz.get('cy', '0'))
                    info['slide_size'] = '%dx%d' % (cx, cy)
                    if cx and cy:
                        ratio = cx / float(cy)
                        if abs(ratio - 16 / 9.0) < 0.02:
                            info['ratio'] = '16:9'
                        elif abs(ratio - 4 / 3.0) < 0.02:
                            info['ratio'] = '4:3'
                        else:
                            info['ratio'] = '%.3f:1' % ratio
            if 'ppt/theme/theme1.xml' in names:
                xml = z.read('ppt/theme/theme1.xml').decode('utf-8', 'replace')
                m = re.search(r'<a:majorFont>.*?<a:latin typeface="([^"]*)"', xml, re.S)
                if m:
                    info['major_font'] = m.group(1)
                m = re.search(r'<a:majorFont>.*?<a:ea typeface="([^"]*)"', xml, re.S)
                if m:
                    info['ea_font'] = m.group(1)
                m = re.search(r'<a:accent1>.*?val="([0-9A-Fa-f]{6})"', xml, re.S)
                if m:
                    info['accent1'] = m.group(1)
            if info['masters'] == 0 or info['layouts'] == 0:
                info['issues'].append('模板缺少母版或版式定义')
    except Exception as exc:  # corrupt or non-Office template
        info['issues'].append('模板无法解析：%s' % type(exc).__name__)
    return info


def find_template(case_dir, data):
    candidates = []
    for key, s in flat_strings(data):
        if re.search(r'template|模板|母版', key, re.I) and len(s) <= 300:
            candidates.append((key, s))
    tdir = os.path.join(case_dir, 'templates')
    for path in sorted(_walk(os.path.join(case_dir, 'materials'))) + sorted(_walk(tdir)):
        if path.lower().endswith(('.pptx', '.potx', '.ppt')):
            candidates.append(('file', path))
    for key, s in candidates:
        s = str(s).strip()
        if not s:
            continue
        if os.path.isabs(s) and os.path.isfile(s):
            return s
        for base in (case_dir, os.path.join(case_dir, 'materials'), os.path.join(case_dir, 'templates'), '.'):
            for cand in (s, os.path.basename(s)):
                p = os.path.join(base, cand)
                if os.path.isfile(p) and p.lower().endswith(('.pptx', '.potx', '.ppt')):
                    return os.path.abspath(p)
    return ''


def _walk(d):
    out = []
    if not os.path.isdir(d):
        return out
    for root, dirs, files in os.walk(d):
        dirs.sort()
        for f in sorted(files):
            out.append(os.path.join(root, f))
    return out

"""Safe native Word/WPS REF-field insertion for numbered bibliography citations."""
import re
import bisect
import uuid
import shutil
from pathlib import Path
import bridge as b

FIELD_REF = 3
FIELD_SEQ = 12
LABEL = re.compile(r"^(?:\[(\d+)\]|\((\d+)\)|(\d+)[.)]?)$")
CITATION_GROUP = re.compile(r'[\[［]\s*(\d+(?:\s*[,，、;；–—~～-]\s*\d+)*)\s*[\]］]')


def unresolved_text(item):
    """Render model-produced unresolved items whether they are strings or records."""
    if isinstance(item, dict):
        where = ('第%s段' % item['p']) if item.get('p') is not None else str(item.get('location', '相关位置'))
        number = (' [%s]' % item['number']) if item.get('number') else ''
        issue = str(item.get('issue') or item.get('action') or '需要人工核对')
        action = str(item.get('action') or '')
        return where + number + '：' + issue + (('。建议' + action) if action and action != issue else '')
    return str(item)


def unresolved_summary(items, limit=3):
    return '；'.join(unresolved_text(x) for x in list(items or [])[:limit])


def _number(label):
    match = LABEL.fullmatch(label.strip())
    if not match:
        raise ValueError('参考文献编号格式不属于当前自动处理范围。')
    return next(x for x in match.groups() if x is not None)


def _bookmark_name(ref_id):
    safe = re.sub(r'[^A-Za-z0-9_]', '_', str(ref_id))[:24] or 'ref'
    if safe[0].isdigit():
        safe = 'r_' + safe
    return 'WRCite_' + safe


def _range_text(d, start, end):
    return d.Range(start, end).Text or ''


def _find_once(d, paragraph, text):
    rng = d.Paragraphs.Item(paragraph).Range.Duplicate
    rng.Find.ClearFormatting()
    rng.Find.Text = text
    rng.Find.Forward = True
    rng.Find.Wrap = 0
    rng.Find.MatchCase = True
    rng.Find.MatchWholeWord = False
    rng.Find.Format = False
    if not rng.Find.Execute() or str(rng.Text) != text:
        raise ValueError('编辑器无法精确定位文档文本。')
    return rng.Start, rng.End


def _find_in_range(d, start, end, text):
    rng = d.Range(start, end).Duplicate
    rng.Find.ClearFormatting()
    rng.Find.Text = text
    rng.Find.Forward = True
    rng.Find.Wrap = 0
    rng.Find.MatchCase = True
    rng.Find.MatchWholeWord = False
    rng.Find.Format = False
    if not rng.Find.Execute() or str(rng.Text) != text:
        raise ValueError('引用上下文的边界无法核对。')
    return rng.Start, rng.End


def validate_plan(snap, plan):
    rows = snap['rows']
    refs = plan.get('references')
    citations = plan.get('citations')
    if not isinstance(refs, list) or not refs:
        raise ValueError('原对话没有识别到可链接的文末参考文献。')
    if not isinstance(citations, list):
        raise ValueError('引用联动方案缺少正文引用清单。')
    by_id = {}
    ref_positions = []
    for item in refs:
        if not isinstance(item, dict):
            raise ValueError('参考文献定位信息格式无效。')
        rid = str(item.get('id', '')).strip()
        p = item.get('p')
        label = str(item.get('label', ''))
        anchor = str(item.get('anchor', ''))
        if not rid or rid in by_id or not isinstance(p, int) or not (1 <= p <= len(rows)):
            raise ValueError('参考文献标识或段号不唯一/无效。')
        number = _number(label)
        text = rows[p - 1]['text']
        if not anchor or not text.startswith(anchor) or len(anchor) < min(12, len(text)):
            raise ValueError('文末条目定位锚点未通过原文核验。')
        if not text.lstrip().startswith(label):
            raise ValueError('文末参考文献编号无法唯一定位。')
        by_id[rid] = dict(p=p, label=label, number=number, anchor=anchor)
        ref_positions.append(p)
    if len(set(x['number'] for x in by_id.values())) != len(by_id):
        raise ValueError('文末参考文献编号重复，未写入。')
    if len(set(ref_positions)) != len(ref_positions):
        raise ValueError('参考文献段落重复，未写入。')
    detected = bibliography(rows)
    if detected and detected != {v['p']:v['number'] for v in by_id.values()}:
        raise ValueError('参考文献清单与实际编号不一致，未写入。')
    normalized = []
    seen = set()
    for item in citations:
        if not isinstance(item, dict):
            raise ValueError('正文引用定位信息格式无效。')
        p = item.get('p')
        number = str(item.get('number', ''))
        rid = str(item.get('ref_id', '')).strip()
        left = str(item.get('left', ''))
        right = str(item.get('right', ''))
        if not isinstance(p, int) or not (1 <= p <= len(rows)) or p in ref_positions:
            raise ValueError('正文引用位置无效或位于参考文献列表内。')
        if not number.isdigit() or rid not in by_id:
            raise ValueError('正文引用与文末条目映射不完整。')
        row = rows[p - 1]['text']
        needle = left + number + right
        if '_group' not in item and len(left) + len(right) < 4:
            raise ValueError('正文引用的上下文无法唯一核对。')
        try:
            raw_offset = item['_group'] if '_group' in item else citation_offset(row, item)
        except ValueError:
            raw_offset = None
        group = citation_group(row, number, raw_offset)
        if not group:
            raise ValueError('正文引用的上下文无法定位数字编号。')
        offset = raw_offset if raw_offset is not None else group['start']
        key = (p, group['start'], number)
        if number != by_id[rid]['number']:
            raise ValueError('正文编号和目标条目不一致，未写入。')
        if key in seen:
            raise ValueError('正文引用位置重复。')
        seen.add(key)
        normalized.append(dict(p=p, number=number, ref_id=rid, left=left, right=right,
                               needle=needle, offset=offset, group_start=group['start'],
                               group_end=group['end'], group_text=group['text'],
                               range_member=group['range_member'],
                               ref=by_id[rid]))
    # Repeated textual citations are all separate positions and must be mapped.
    # Keep this strict so an unmatched citation cannot be silently presented as linked.
    slots = expanded_citation_slots(rows,ref_positions)
    if set(slots) - seen:
        raise ValueError('正文与参考文献未完全对应，仍有 %d 处引文未核对。' % len(set(slots)-seen))
    if seen != set(slots):
        raise ValueError('正文引用映射含有多余位置。')
    return by_id, normalized


def verify_saved_fields(d):
    """Check live field count, bookmark targets, results, and automatic sequence order."""
    seq_fields = []
    ref_fields = []
    for index in range(1, d.Fields.Count + 1):
        field = d.Fields.Item(index)
        code = str(field.Code.Text)
        if int(field.Type) == FIELD_SEQ and re.search(r'\bSEQ\s+WRCite\b', code, re.I):
            seq_fields.append(field)
        if int(field.Type) == FIELD_REF:
            match = re.search(r'\bREF\s+(WRCite_[A-Za-z0-9_]+)', code, re.I)
            if match:
                ref_fields.append((field, match.group(1)))
    seq_fields.sort(key=lambda field: field.Result.Start)
    for index, field in enumerate(seq_fields, 1):
        if str(field.Result.Text).strip() != str(index):
            raise ValueError('参考文献自动编号与条目顺序不一致。')
    spans = {(seq.Result.Start,seq.Result.End) for seq in seq_fields}
    for field, name in ref_fields:
        target = d.Bookmarks.Item(name).Range
        if (target.Start,target.End) not in spans:
            raise ValueError('正文引用对应的文末书签未覆盖编号字段。')
        if str(field.Result.Text).strip() != str(target.Text).strip():
            raise ValueError('正文交叉引用与文末编号数值不一致。')
    return dict(sequence_fields=len(seq_fields), reference_fields=len(ref_fields))


HEADING = re.compile(r'^(?:[一二三四五六七八九十\d.()（）、]+)?(?:主要|部分|引用)?(?:参考文献(?:目录|列表)?|references|bibliography)[:：]?$',re.I)
ENTRY = re.compile(r'^\s*(?:[\[［](\d+)[\]］]|\((\d+)\)|(\d+)[.)、](?!\d)|(\d+)(?=\s))\s*(?=\S)')


def bibliography(rows, d=None):
    """Find one contiguous numbered block. A report may continue after it."""
    headings = [r['p'] for r in rows if HEADING.fullmatch(re.sub(r'\s+', '', r['text']))]
    if headings:
        start = headings[-1]
    else:
        start = next((r['p']-1 for r in rows if re.match(r'^\s*[\[［]1[\]］]', r['text'])),None)
        if start is None:
            return {}
    refs = {}
    for row in rows[start:]:
        text = row['text']
        if not text.strip():
            continue
        m = ENTRY.match(text)
        if m:
            number = next(x for x in m.groups() if x)
        elif d is not None and headings:
            fmt = d.Paragraphs.Item(row['p']).Range.ListFormat
            auto = LABEL.fullmatch(str(fmt.ListString or '').strip())
            if not auto:
                break
            number = next(x for x in auto.groups() if x)
        else:
            break
        refs[row['p']] = number
    return refs


def citation_slots(rows, refs):
    slots = {}
    for row in rows:
        p = row['p']
        if p in refs:
            continue
        for group in CITATION_GROUP.finditer(row['text']):
            for m in re.finditer(r'\d+', group[1]):
                slots[p, group.start(1)+m.start()] = m[0]
    return slots


def expand_group_numbers(inner):
    values = []
    for token in re.split(r'\s*[,，、;；]\s*', str(inner)):
        match = re.fullmatch(r'\s*(\d+)\s*[–—~～-]\s*(\d+)\s*', token)
        if match:
            a, z = map(int, match.groups())
            if z < a or z-a > 99:
                raise ValueError('连续引用范围无效。')
            values.extend(str(n) for n in range(a, z+1))
        elif re.fullmatch(r'\s*\d+\s*', token):
            values.append(str(int(token)))
        else:
            raise ValueError('连续引用格式无法识别。')
    return values


def expanded_citation_slots(rows, refs):
    slots = {}
    for row in rows:
        if row['p'] in refs:
            continue
        for group in CITATION_GROUP.finditer(row['text']):
            for number in expand_group_numbers(group.group(1)):
                slots[row['p'], group.start(1), number] = number
    return slots


def canonical_citation_text(text):
    """Return the requested compact form for a numeric citation group."""
    match = CITATION_GROUP.fullmatch(str(text).strip())
    if not match:
        return str(text)
    values = [int(value) for value in expand_group_numbers(match.group(1))]
    if len(values) < 3:
        return '[' + ', '.join(str(value) for value in values) + ']'
    parts = []
    index = 0
    while index < len(values):
        end = index
        while end + 1 < len(values) and values[end + 1] == values[end] + 1:
            end += 1
        if end - index + 1 >= 3:
            parts.append('%d–%d' % (values[index], values[end]))
        else:
            parts.extend(str(value) for value in values[index:end + 1])
        index = end + 1
    return '[' + ', '.join(parts) + ']'


def citation_format_issues(rows, refs):
    """Find three-or-more consecutive citations that are not in range form."""
    issues = []
    for row in rows:
        if row['p'] in refs:
            continue
        for group in CITATION_GROUP.finditer(row['text']):
            values = [int(value) for value in expand_group_numbers(group.group(1))]
            long_run = any(values[index + 2] == values[index] + 2
                           and values[index + 1] == values[index] + 1
                           for index in range(len(values) - 2))
            if not long_run:
                continue
            old = group.group(0)
            new = canonical_citation_text(old)
            if old != new:
                issues.append(dict(p=row['p'], old=old, new=new,
                                   why='三个及以上连续引用统一使用范围格式'))
    return issues


def citation_group(row, number, offset=None):
    for group in CITATION_GROUP.finditer(row):
        values = expand_group_numbers(group.group(1))
        if str(number) not in values:
            continue
        if offset is not None and not (group.start(1) <= offset <= group.end(1)):
            continue
        endpoints = []
        for token in re.split(r'\s*[,，、;；]\s*', group.group(1)):
            match = re.fullmatch(r'\s*(\d+)\s*[–—~～-]\s*(\d+)\s*', token)
            if match:
                endpoints.extend([str(int(match[1])), str(int(match[2]))])
            else:
                endpoints.append(str(int(token)))
        return dict(start=group.start(1), end=group.end(1), text=group.group(0),
                    values=values, endpoints=endpoints,
                    range_member=str(number) not in endpoints)
    return None


def citation_occurrences(text, number):
    """Return character offsets for a number inside bracketed citation groups."""
    out = []
    for group in CITATION_GROUP.finditer(text):
        for match in re.finditer(r'\d+', group.group(1)):
            if match.group(0) == str(number):
                out.append(group.start(1) + match.start())
    return out


def citation_offset(row, item):
    """Locate a mapped number while tolerating minor context transcription drift."""
    number = str(item['number'])
    left = str(item.get('left', ''))
    right = str(item.get('right', ''))
    needle = left + number + right
    if row.count(needle) == 1:
        return row.index(needle) + len(left)
    candidates = citation_occurrences(row, number)
    if len(candidates) == 1:
        return candidates[0]
    if not candidates:
        raise ValueError('正文引用的上下文无法定位数字编号。')
    matched = []
    for offset in candidates:
        before = row[max(0, offset-len(left)):offset]
        after = row[offset+len(number):offset+len(number)+len(right)]
        if left and left in before:
            matched.append(offset)
        elif right and right in after:
            matched.append(offset)
    if len(matched) == 1:
        return matched[0]
    raise ValueError('正文引用的上下文无法唯一核对。')


def status_counts(d):
    """Read only. Count visible numbers separately from verified live REF results."""
    before = d.Content.Text
    rows = b.locate(d)
    refs = bibliography(rows,d)
    slots = citation_slots(rows,refs)
    starts = [row['start'] for row in rows]
    completed = set()
    targets = {}
    for field in d.Fields:
        if int(field.Type) != FIELD_REF:
            continue
        match = re.search(r'\bREF\s+"?([\w]+)',str(field.Code.Text),re.I)
        if not match:
            continue
        name = match[1]
        result = field.Result
        p = bisect.bisect_right(starts,result.Start)
        if not p or p in refs:
            continue
        visible = str(result.Text or '')
        num = re.fullmatch(r'\s*[\[［(]?(\d+)[\]］)]?\s*',visible)
        if not num:
            continue
        offset = len(d.Range(starts[p-1],result.Start).Text or '') + num.start(1)
        if p < 1 or p > len(rows):
            continue
        group = citation_group(rows[p - 1]['text'], num[1], offset)
        if not group:
            continue
        key = (p, offset)
        if slots.get(key) != num[1]:
            continue
        if name not in targets:
            targets[name] = None
            try:
                dest = d.Bookmarks.Item(name).Range
                q = bisect.bisect_right(starts,dest.Start)
                if q not in refs or dest.End > rows[q-1]['end']:
                    continue
                if name.lower().startswith('wrcite_'):
                    if refs[q] != str(list(refs).index(q)+1):
                        continue
                    if not any(int(f.Type)==FIELD_SEQ and re.search(r'\bSEQ\s+WRCite\b',str(f.Code.Text),re.I)
                               and (f.Result.Start,f.Result.End)==(dest.Start,dest.End)
                               for f in d.Paragraphs.Item(q).Range.Fields):
                        continue
                elif not (str(dest.Text or '').strip() in (refs[q],'['+refs[q]+']')
                          or dest.Start==starts[q-1] or re.search(r'\\[nrw]\b',str(field.Code.Text))):
                    continue
                targets[name] = refs[q]
            except Exception:
                # A deleted bookmark or unavailable target cannot prove completion.
                continue
        if targets[name] == num[1]:
            completed.add(key)
    if before != d.Content.Text:
        raise ValueError('正文正在变化，请刷新统计。')
    return len(refs) if refs else None, len(completed), len(slots)


def apply_corrections(d, snap, plan, folder, cancel=None):
    """Apply only dialogue-proposed, uniquely located citation corrections."""
    cancel = cancel or type('Cancel', (), {'is_set': lambda self: False})()
    corrections = plan.get('corrections') or []
    if not corrections:
        return dict(applied=0, backup=None)
    b.confirm(d, snap['path'])
    if d.ProtectionType != -1:
        raise ValueError('文件受保护，无法应用对话确定的引用修正。')
    if not d.Saved:
        # Citation review is an in-place workflow.  Persist the current source
        # before comparing the snapshot, then refuse the write if the document
        # changed while the dialogue was responding.
        d.Save()
        b.confirm(d, snap['path'])
        if not d.Saved:
            raise ValueError('当前文件尚未保存，引用修正已暂停。')
    current = b.snapshot(d)
    if current['signature'] != snap['signature'] or current['items'] != snap['items']:
        raise ValueError('正文或批注在引用修正期间发生变化，未写入。')
    positions = []
    for item in corrections:
        if not isinstance(item, dict):
            raise ValueError('对话返回的引用修正格式无效。')
        p = item.get('p')
        old = str(item.get('old', ''))
        new = str(item.get('new', ''))
        if not isinstance(p, int) or not (1 <= p <= len(current['rows'])) or not old:
            raise ValueError('对话返回的引用修正缺少有效段号或原文。')
        if '\r' in old or '\x07' in old or '\r' in new or '\x07' in new:
            raise ValueError('引用修正不能直接跨越段落或文档对象。')
        row = current['rows'][p - 1]['text']
        if row.count(old) != 1:
            raise ValueError('第%d段的引用修正原文无法唯一定位，未写入。' % p)
        a, z = _find_once(d, p, old)
        positions.append((a, z, p, old, new))
    ordered = sorted(positions)
    for left, right in zip(ordered, ordered[1:]):
        if right[0] < left[1]:
            raise ValueError('对话返回的引用修正范围重叠，未写入。')
    folder.mkdir(parents=True, exist_ok=True)
    src = Path(snap['path'])
    backup = folder / ('引用修正前-' + uuid.uuid4().hex[:8] + src.suffix)
    shutil.copy2(src, backup)
    for a, z, _p, _old, new in sorted(positions, key=lambda x: x[0], reverse=True):
        if cancel.is_set():
            raise ValueError('引用修正已取消，未保存。')
        d.Range(a, z).Text = new
    b.confirm(d, snap['path'])
    d.Save()
    b.confirm(d, snap['path'])
    if not d.Saved:
        raise ValueError('引用修正已写入但未确认保存。')
    return dict(applied=len(positions), backup=str(backup), snapshot=b.snapshot(d))



def local_plan(rows):
    """Reconstruct a fully checked mapping after an incremental semantic review."""
    refs = bibliography(rows)
    entries, citations = [], []
    for row in rows:
        p, text = row['p'], row['text']
        if p in refs:
            label = ENTRY.match(text)[0].strip()
            entries.append(dict(id=refs[p], p=p, label=label, anchor=text[:48]))
        else:
            for match in CITATION_GROUP.finditer(text):
                for n in dict.fromkeys(expand_group_numbers(match[1])):
                    citations.append(dict(p=p, number=n, ref_id=n, _group=match.start(1)))
    return dict(references=entries, citations=citations, unresolved=[])


def order_layout(rows, refs):
    """Compute reading order before touching any displayed numbers or field results."""
    if not refs or len(set(refs.values())) != len(refs):
        raise ValueError('参考文献缺失或编号重复，不能确定引用目标。')
    mapping, groups, expected = {}, [], [r['text'] for r in rows]
    for row in rows:
        p = row['p']
        if p in refs:
            continue
        def render(match):
            numbers = list(dict.fromkeys(expand_group_numbers(match[1])))
            for n in numbers:
                if n not in refs.values():
                    raise ValueError('第%d段引用 [%s] 缺少对应文献。' % (p,n))
                mapping.setdefault(n, len(mapping)+1)
            values = sorted(mapping[n] for n in numbers)
            new = canonical_citation_text('[' + ', '.join(map(str,values)) + ']')
            if len(values) == 2 and numbers == list(map(str,values)) and match[0] == '[%d,%d]' % tuple(values):
                new = match[0]
            groups.append((p,match.start(),match[0],new))
            return new
        expected[p-1] = CITATION_GROUP.sub(render,row['text'])
    # Do not silently delete a source when its final occurrence disappears.
    order = list(mapping) + [n for n in refs.values() if n not in mapping]
    source = {n:rows[p-1]['text'] for p,n in refs.items()}
    for i,(p,n) in enumerate(refs.items(),1):
        text = rows[p-1]['text']
        m = ENTRY.match(text)
        label = m[0].rstrip()
        other = source[order[i-1]]
        expected[p-1] = re.sub(r'\d+',str(i),label,count=1) + other[len(ENTRY.match(other)[0].rstrip()):]
    return order,groups,expected


def _locations(d, groups):
    """Use displayed text and a forward-only cursor, even with repeated [n]s."""
    last = None
    for p,offset,old,new in groups:
        if last != p:
            para = d.Paragraphs.Item(p).Range
            cursor, last = para.Start,p
        a,z = _find_in_range(d,cursor,para.End,old)
        if len(_range_text(d,para.Start,a)) != offset:
            raise ValueError('第%d段引文位置与显示文字不符。' % p)
        yield a,z,p,old,new
        cursor = z


def _tail(d,p):
    r = d.Paragraphs.Item(p).Range
    text = r.Text.rstrip('\r\x07')
    prefix = ENTRY.match(text)[0].rstrip()
    _,start = _find_once(d,p,prefix)
    end = r.End-1
    if _range_text(d,start,end) != text[len(prefix):]:
        raise ValueError('第%d段文献边界无法核对。' % p)
    return d.Range(start,end)


def _links(r):
    return [(str(h.Address or ''),str(h.SubAddress or '')) for h in r.Hyperlinks]


def _move_entries(d,moves,links):
    # First append formatted copies. Originals remain available even in long cycles.
    lengths = {}
    for p,src in moves.items():
        dest = _tail(d,p)
        lengths[p] = dest.End-dest.Start
        origin = _tail(d,src)
        if src in lengths:
            origin.End = origin.Start+lengths[src]
        end = dest.End
        d.Range(end,end).FormattedText = origin.FormattedText
    for p,src in moves.items():
        a = _tail(d,p).Start
        d.Range(a,a+lengths[p]).Delete()
        if _links(_tail(d,p)) != links[src]:
            raise ValueError('第%d段文献链接校验失败，未保存。' % p)


def _style(r):
    r.Font.NameAscii = 'Times New Roman'
    r.Font.NameOther = 'Times New Roman'
    r.Font.Superscript = True
    if int(r.Font.Superscript) not in (-1,1) or str(r.Font.NameAscii) != 'Times New Roman':
        raise ValueError('正文引文 Times New Roman 上标未通过核验。')


def _check_range(r,p,body=False):
    if (r.InlineShapes.Count or r.OMaths.Count or r.ContentControls.Count or
            r.Comments.Count or any(not body or int(v.Type) not in (1,3) for v in r.Revisions)):
        raise ValueError('第%d段引用或条目与批注、修订或嵌入对象重叠，已保留原文。' % p)


def _rewrite(d,refs,groups,moves,links,cancel):
    def check():
        if cancel.is_set():
            raise ValueError('引用联动已取消。')
    _move_entries(d,moves,links)
    seqs, names = {}, {}
    added_seq = added_ref = updated_ref = bookmarks_added = 0
    # The sequence belongs to the physical list slots. Bind REF to the new slots.
    for i,(p,n) in enumerate(refs.items(),1):
        check()
        r = d.Paragraphs.Item(p).Range
        label = ENTRY.match(r.Text)[0].rstrip()
        seq = next((f for f in r.Fields if int(f.Type)==FIELD_SEQ and
                    re.search(r'\bSEQ\s+WRCite\b',str(f.Code.Text),re.I)),None)
        code = 'WRCite' + (r' \r 1' if i==1 else '')
        if seq is None:
            a,z = _find_once(d,p,label)
            digit = re.search(r'\d+',label)
            seq = d.Fields.Add(d.Range(a+digit.start(),a+digit.end()),FIELD_SEQ,code,True)
            added_seq += 1
        else:
            if bool(re.search(r'\\r\s+1\b',seq.Code.Text)) != (i==1):
                seq.Code.Text = ' SEQ '+code+' '
        seq.Update()
        if str(seq.Result.Text).strip() != str(i):
            raise ValueError('第%d段文献编号更新失败。' % p)
        seqs[str(i)] = seq
    existing = {str(bm.Name):bm for bm in d.Bookmarks if str(bm.Name).lower().startswith('wrcite_')}
    by_span = {(bm.Range.Start,bm.Range.End):name for name,bm in existing.items()}
    for n,seq in seqs.items():
        result = seq.Result
        name = by_span.get((result.Start,result.End))
        if not name:
            name = _bookmark_name(n)
            if d.Bookmarks.Exists(name):
                name += '_'+uuid.uuid4().hex[:6]
            d.Bookmarks.Add(name,result)
            bookmarks_added += 1
        names[n] = name
    # Work backwards so changes to result widths and field codes never shift an earlier group.
    for a,z,p,old,new in reversed(list(_locations(d,groups))):
        check()
        r = d.Range(a,z)
        matches = list(re.finditer(r'\d+',new))
        fields = sorted(list(r.Fields),key=lambda f:f.Result.Start)
        if old == new and len(fields)==len(matches):
            for match,field in zip(matches,fields):
                name = names[match[0]]
                if not re.search(r'\bREF\s+'+re.escape(name)+r'\b',field.Code.Text,re.I):
                    field.Code.Text = ' REF '+name+r' \h \* MERGEFORMAT '
                field.Update()
                updated_ref += 1
        else:
            if fields or old!=new:
                r.Text = new
                if _range_text(d,a,a+len(new)) != new:
                    raise ValueError('第%d段引文组未能完整替换。' % p)
            for match in reversed(matches):
                name = names[match[0]]
                f = d.Fields.Add(d.Range(a+match.start(),a+match.end()),FIELD_REF,name+r' \h',True)
                f.Update()
                added_ref += 1
    return dict(fields_added=added_ref,fields_updated=updated_ref,sequence_fields_added=added_seq,
                sequence_fields_updated=len(seqs)-added_seq,bookmarks_added=bookmarks_added)


def _check_output(d,expected,refs,style=False):
    rows = b.locate(d)
    if [r['text'] for r in rows] != expected:
        bad = next((i for i,(a,z) in enumerate(zip(rows,expected),1) if a['text']!=z),0)
        raise ValueError('第%d段显示文字与排序计划不一致。' % bad)
    ordered = {p:str(i) for i,p in enumerate(refs,1)}
    order,groups,_ = order_layout(rows,ordered)
    if order != list(ordered.values()):
        raise ValueError('正文首次引用未从 [1] 连续编号。')
    if style:
        for a,z,p,old,new in _locations(d,groups):
            _style(d.Range(a,z))
    counts = verify_saved_fields(d)
    if counts['sequence_fields']!=len(refs) or counts['reference_fields']!=len(citation_slots(rows,refs)):
        raise ValueError('正文与文末域数量未通过核对。')


def apply_fields(d,snap,plan,folder,cancel=None):
    import threading
    cancel = cancel or threading.Event()
    b.confirm(d,snap['path'])
    if d.ProtectionType!=-1:
        raise ValueError('当前文档受保护，无法建立交叉引用。')
    if not d.Saved:
        d.Save()
        b.confirm(d,snap['path'])
    if not d.Saved:
        raise ValueError('当前文件尚未保存，交叉引用已暂停。')
    current=b.snapshot(d)
    if current['signature']!=snap['signature'] or current['items']!=snap['items']:
        raise ValueError('文档或批注在等待回复期间发生变化，未写入交叉引用。')
    if plan.get('unresolved'):
        raise ValueError(unresolved_summary(plan['unresolved']))
    by_id,_ = validate_plan(snap,plan)
    refs = dict(sorted((ref['p'],ref['number']) for ref in by_id.values()))
    order,groups,expected = order_layout(snap['rows'],refs)
    positions = {n:p for p,n in refs.items()}
    moves = {p:positions[n] for p,n in zip(refs,order) if positions[n]!=p}
    links = {}
    for p in refs:
        r = d.Paragraphs.Item(p).Range
        seqs = [f for f in r.Fields if int(f.Type)==FIELD_SEQ and
                re.search(r'\bSEQ\s+WRCite\b',str(f.Code.Text),re.I)]
        if len(seqs)>1 or (seqs and str(seqs[0].Result.Text).strip()!=refs[p]):
            raise ValueError('第%d段原有序号域无法核对。' % p)
        if p in moves:
            _check_range(r,p)
            tail = _tail(d,p)
            if tail.Bookmarks.Count or any(int(f.Type)!=88 for f in tail.Fields):
                raise ValueError('第%d段文献含其他书签或域，未自动移动。' % p)
            links[p] = _links(tail)
        prefix = d.Range(r.Start,_tail(d,p).Start)
        if prefix.Fields.Count != len(seqs):
            raise ValueError('第%d段存在其他编号域。' % p)
    targets = {}
    starts = [row['start'] for row in snap['rows']]
    for a,z,p,old,new in _locations(d,groups):
        r = d.Range(a,z)
        _check_range(r,p,body=True)
        if any(int(f.Type)!=FIELD_REF or not re.search(r'\bREF\s+WRCite_',f.Code.Text,re.I) for f in r.Fields):
            raise ValueError('第%d段引文含其他来源的域，未覆盖。' % p)
        for f in r.Fields:
            name = re.search(r'\bREF\s+(WRCite_[A-Za-z0-9_]+)',f.Code.Text,re.I)[1]
            if name not in targets:
                if not d.Bookmarks.Exists(name):
                    raise ValueError('第%d段文献引用的目标书签已删除。' % p)
                dest = d.Bookmarks.Item(name).Range
                q = bisect.bisect_right(starts,dest.Start)
                targets[name] = refs.get(q)
            if targets[name] != str(f.Result.Text).strip():
                raise ValueError('第%d段的原有引用域和文末编号不一致，请先核对来源。' % p)
    current = b.snapshot(d)
    if cancel.is_set() or not d.Saved or current['signature']!=snap['signature'] or current['items']!=snap['items']:
        raise ValueError('文档或批注在核对期间变化，已停止写入。')
    folder.mkdir(exist_ok=True,parents=True)
    src = Path(snap['path'])
    backup = folder/('引用联动回写前-'+uuid.uuid4().hex[:8]+src.suffix)
    shutil.copy2(src,backup)
    b.save(folder/'排序核验.json',dict(old_numbers=order,moved=moves))
    track = d.TrackRevisions
    undo = b.val(d.Application,'UndoRecord')
    grouped = False
    try:
        if undo is not None and not b.val(undo,'IsRecordingCustomRecord',False):
            try:
                undo.StartCustomRecord('Word 审阅 引用排序')
                grouped = True
            except Exception:
                pass
        try:
            if track:d.TrackRevisions=False
            try:
                result = _rewrite(d,refs,groups,moves,links,cancel)
                _check_output(d,expected,refs,True)
                if cancel.is_set() or d.Comments.Count!=current['comments_count']:
                    raise ValueError('核对期间批注变化或操作取消。')
                b.confirm(d,snap['path'])
            finally:
                if track:d.TrackRevisions=track
        finally:
            if grouped:undo.EndCustomRecord()
    except Exception:
        if grouped and not d.Saved and d.Comments.Count==current['comments_count']:
            try:d.Undo(1)
            except Exception:pass
        raise
    d.Save()
    b.confirm(d,snap['path'])
    if not d.Saved:raise ValueError('引用字段保存状态未确认，请核对备份。')
    _check_output(d,expected,refs)
    used = set(expanded_citation_slots(snap['rows'],refs).values())
    unused = [i for i,n in enumerate(order,1) if n not in used]
    return dict(**result,unused=unused,moved=len(moves),order=order,backup=str(backup),unresolved=[])


def refresh_linked_fields(d):
    """Refresh this app's numbering and REF fields, then verify every destination."""
    fields = [d.Fields.Item(i) for i in range(1, d.Fields.Count + 1)]
    seqs = sorted((f for f in fields if int(f.Type) == FIELD_SEQ and
                   re.search(r'\bSEQ\s+WRCite\b', str(f.Code.Text), re.I)),
                  key=lambda f: f.Result.Start)
    for field in seqs:
        field.Update()
    updated = 0
    for field in fields:
        if int(field.Type) != FIELD_REF:
            continue
        match = re.search(r'\bREF\s+(WRCite_[A-Za-z0-9_]+)', str(field.Code.Text), re.I)
        if not match:
            continue
        name = match.group(1)
        try:
            target = d.Bookmarks.Item(name).Range.Text
        except Exception as ex:
            raise ValueError('交叉引用目标书签缺失：' + name) from ex
        if not target or '\r' in target or '\n' in target:
            raise ValueError('交叉引用目标编号无效：' + name)
        field.Update()
        if str(field.Result.Text).strip() != str(target).strip():
            raise ValueError('交叉引用字段更新结果与目标编号不一致：' + name)
        updated += 1
    return updated

"""在本地将一个 .docx 转为同名目录中的 Markdown 和图片。"""
import argparse
from collections import Counter, defaultdict, deque
import html
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from urllib.parse import unquote
import xml.etree.ElementTree as ET
import zipfile


def pandoc(*args, data=None):
    exe = shutil.which('pandoc')
    if not exe:
        raise ValueError('未找到 Pandoc。请检查是否已安装，并在当前终端运行 pandoc --version。')
    result = subprocess.run([exe, '--sandbox', *args], input=data, capture_output=True)
    diagnostic = result.stderr.decode('utf-8', 'replace').strip()
    if result.returncode:
        raise ValueError('Pandoc 转换失败。' + diagnostic[:600])
    if diagnostic:
        print(diagnostic[:600], file=sys.stderr)
    return result.stdout


def check():
    if sys.version_info < (3, 9):
        raise ValueError('请使用 Python 3.9 或更高版本。')
    version = pandoc('--version').decode('utf-8', 'replace').splitlines()[0]
    if not re.match(r'pandoc(?:\.exe)?\s+\d+', version, re.I):
        raise ValueError('无法识别 Pandoc 版本，请检查 pandoc --version。')
    print(f'环境正常 | Python {sys.version.split()[0]} | {version}')


def render(tree):
    return pandoc('-f', 'json', '-t', 'gfm', '--wrap=none',
                  data=json.dumps(tree, ensure_ascii=False).encode()).decode()


def nodes(obj):
    if isinstance(obj, list):
        for item in obj:
            yield from nodes(item)
    elif isinstance(obj, dict):
        yield obj
        yield from nodes(obj.get('c'))


def plain(obj):
    parts = []
    for node in nodes(obj):
        kind = node.get('t')
        if kind == 'Str':
            parts.append(node['c'])
        elif kind == 'Code':
            parts.append(node['c'][1])
        elif kind in ('Space', 'SoftBreak', 'LineBreak'):
            parts.append(' ')
    return ' '.join(''.join(parts).split())


def raw(text):
    return {'t': 'RawBlock', 'c': ['markdown', text]}


def escape(text):
    safe = html.escape(text, quote=False).replace('$', '&#36;')
    return re.sub(r'([\\|*\x60\[\]~])', r'\\\1', safe).replace('\n', '<br>')


def cell_text(obj, extras):
    if isinstance(obj, list):
        parts = []
        for item in obj:
            part = cell_text(item, extras)
            # 仅移动前一段强调文字的闭合标记，避免把前置标点误当成强调内容。
            if parts and re.match(r'\w', part):
                parts[-1] = re.sub(r'([，。；：、])(\*\*?)$', r'\2\1', parts[-1])
            parts.append(part)
        return ''.join(parts)
    kind, value = obj['t'], obj.get('c')
    if kind == 'Str':
        return escape(value)
    if kind == 'Space':
        return ' '
    if kind in ('LineBreak', 'SoftBreak'):
        return '<br>'
    if kind in ('Image', 'Link'):
        label = escape(plain(obj)) if kind == 'Image' else cell_text(value[1], extras)
        url = value[2][0].replace('|', '%7C').replace(' ', '%20')
        return ('!' if kind == 'Image' else '') + f'[{label}]({url})'
    if kind == 'Table':
        extras.append(pipe_table(value, extras))
        return '见下方附表'
    if kind in ('Plain', 'Para', 'BlockQuote'):
        return cell_text(value, extras).strip() + '<br>'
    if kind in ('BulletList', 'OrderedList'):
        items = value if kind == 'BulletList' else value[1]
        lines = []
        for i, item in enumerate(items):
            prefix = '• ' if kind == 'BulletList' else f'{value[0][0] + i}. '
            lines.append(prefix + cell_text(item, extras))
        return ''.join(lines)
    if kind in ('Strong', 'Emph', 'Strikeout'):
        mark = {'Strong': '**', 'Emph': '*', 'Strikeout': '~~'}[kind]
        text = cell_text(value, extras).strip()
        return mark + text + mark if text else ''
    if kind == 'Span':
        return cell_text(value[1], extras)
    if kind in ('Underline', 'Superscript', 'Subscript', 'SmallCaps'):
        return cell_text(value, extras)
    if kind in ('Code', 'CodeBlock'):
        return escape(value[1])
    raise ValueError(f'无法转换表格中的 {kind}，请检查原文')


def pipe_table(table, extras):
    _, _, columns, head, bodies, foot = table
    rows = head[1] + [r for body in bodies for r in body[2] + body[3]] + foot[1]
    grid = {}
    for row, (_, cells) in enumerate(rows):
        col = 0
        for _, _, height, width, contents in cells:
            while (row, col) in grid:
                col += 1
            text = cell_text(contents, extras).strip()
            text = re.sub(r'(?:<br> *)+', '<br>', text).removesuffix('<br>')
            # 跨行标签逐行补齐，跨列文字及图片只放一次。
            for y in range(row, row + height):
                for x in range(col, col + width):
                    if (y, x) in grid or x >= len(columns) or y >= len(rows):
                        raise ValueError('合并单元格超出表格范围或相互重叠')
                    repeat = y == row or '![' not in text
                    grid[y, x] = text if x == col and repeat else ''
            col += width
    lines = []
    for row in range(len(rows)):
        values = [grid.get((row, col), '') for col in range(len(columns))]
        lines.append('| ' + ' | '.join(values) + ' |')
    lines.insert(1, '| ' + ' | '.join(['---'] * len(columns)) + ' |')
    return '\n'.join(lines)


def strip_toc(blocks):
    """只移除目录标签及连续目录项，保留封面、声明和正文。"""
    for i, block in enumerate(blocks):
        if block['t'] not in ('Para', 'Header') or plain(block).replace(' ', '') not in ('目录', 'Contents'):
            continue
        end = i + 1
        for item in blocks[end:]:
            if item['t'] not in ('Para', 'Plain'):
                break
            linked = any(n.get('t') == 'Link' and n['c'][2][0].startswith('#')
                         for n in nodes(item))
            if not linked and not re.match(r'^\d+[\d.]*\s+.+\s+\d+$', plain(item)):
                break
            end += 1
        if end > i + 1:
            return blocks[:i] + blocks[end:]
    return blocks


def read_gfm(md):
    return json.loads(pandoc('-f', 'gfm', '-t', 'json', data=md.encode()))['blocks']


W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def val(element, path, default=None):
    child = element.find('/'.join(W + part for part in path.split('/')))
    return default if child is None else child.get(W + 'val', default)


def word_numbering(z, styles, warnings):
    """还原 Word 常用的十进制多级标题。文字编号原样保留，不猜测自定义格式。"""
    levels, counters = {}, defaultdict(dict)
    if 'word/numbering.xml' in z.namelist():
        numbering = ET.fromstring(z.read('word/numbering.xml'))
        abstract = {n.get(W + 'abstractNumId'): n for n in numbering.findall(W + 'abstractNum')}
        for n in numbering.findall(W + 'num'):
            base = abstract.get(val(n, 'abstractNumId'))
            if base is None:
                continue
            overrides = {v.get(W + 'ilvl'): v for v in n.findall(W + 'lvlOverride')}
            for lvl in base.findall(W + 'lvl'):
                i = lvl.get(W + 'ilvl')
                override = overrides.get(i)
                if override is not None and override.find(W + 'lvl') is not None:
                    lvl = override.find(W + 'lvl')
                start = val(lvl, 'start', '1')
                if override is not None:
                    start = val(override, 'startOverride', start)
                levels[(n.get(W + 'numId'), int(i))] = (
                    val(lvl, 'lvlText', ''), val(lvl, 'numFmt'), int(start))

    def prefix(p, depth):
        style = styles.get(val(p, 'pPr/pStyle'), p)
        num = val(p, 'pPr/numPr/numId', val(style, 'pPr/numPr/numId'))
        if not num or num == '0':
            return ''
        i = int(val(p, 'pPr/numPr/ilvl', val(style, 'pPr/numPr/ilvl', depth)))
        fmt, kind, start = levels.get((num, i), ('', None, 1))
        counts = counters[num]
        for key in list(counts):
            if key > i:
                del counts[key]
        counts[i] = counts.get(i, start - 1) + 1
        if kind == 'none':
            return ''
        used = [int(j) - 1 for j in re.findall(r'%([1-9])', fmt)]
        if not used or any(levels.get((num, j), ('', None))[1] != 'decimal' for j in used):
            warnings['自定义自动编号无法可靠还原，已保留标题文字'] += 1
            return ''
        for j in used:
            fmt = fmt.replace('%' + str(j + 1), str(counts.get(j, levels[num, j][2])))
        return fmt.strip()
    return prefix


def source_info(z, manual, warnings):
    rel = {r.get('Id'): r.get('Target') for r in
           ET.fromstring(z.read('word/_rels/document.xml.rels'))}
    expected, tables, headings = Counter(), 0, defaultdict(deque)
    styles, depths = {}, {}
    if 'word/styles.xml' in z.namelist():
        for s in ET.fromstring(z.read('word/styles.xml')).findall(W + 'style'):
            match = re.fullmatch(r'(?:heading|标题)\s*([1-9])', val(s, 'name', ''), re.I)
            if match:
                key = s.get(W + 'styleId')
                styles[key] = s
                depths[key] = int(match[1]) - 1
    prefix = None if manual else word_numbering(z, styles, warnings)
    bookmarks = {}
    with z.open('word/document.xml') as document:
        for _, elem in ET.iterparse(document):
            if elem.tag.endswith('}blip'):
                for key, value in elem.attrib.items():
                    if key.endswith('}embed'):
                        expected[rel[value]] += 1
            elif elem.tag == W + 'bookmarkStart':
                # 有的写入器把书签放在标题段落之前，有的放在段落内。
                bookmarks[elem.get(W + 'id')] = elem.get(W + 'name')
            elif elem.tag == W + 'tbl':
                tables += 1
                elem.clear()
            elif elem.tag == W + 'p':
                style = val(elem, 'pPr/pStyle', '')
                depth = int(val(elem, 'pPr/outlineLvl', depths.get(style, 9)))
                if depth < 9 or bookmarks:
                    text = ''.join(t.text or '' for t in elem.iter(W + 't'))
                    key = ''.join(text.split())
                    if key:
                        label = prefix(elem, depth) if prefix and depth < 9 else ''
                        headings[key].append((label, list(bookmarks.values()), depth))
                bookmarks.clear()
                elem.clear()
    return expected, tables, headings


# 只在手册模式替换章节前缀。四位年份不按章节号处理。
OLD_NUMBER = re.compile(
    r'^(?:(?:\d{1,3}(?:\.\d+)+\.?|\d{1,3}[.、]?)(?=\s)|'
    r'[一二三四五六七八九十百]+、|第[一二三四五六七八九十百\d]+章)\s*')


def prepare_headings(tree, blocks, manual, headings, warnings):
    stack, sections, anchors = [], [], {}
    counts = Counter()
    for block in blocks:
        if block['t'] != 'Header':
            continue
        level, attrs, inlines = block['c']
        title = plain(inlines)
        if not title:
            block.update({'t': 'Para', 'c': inlines})
            continue
        matches = headings.get(''.join(title.split()))
        prefix, bookmarks, _ = matches.popleft() if matches else ('', [], None)
        if manual:
            while stack and stack[-1][0] >= level:
                stack.pop()
            parent = stack[-1][1] + '.' if stack else ''
            counts[parent] += 1
            prefix = parent + str(counts[parent])
            stack.append((level, prefix))
            level = len(stack)
            reduced = OLD_NUMBER.sub('', title)
            if reduced and reduced != title:
                inlines = [{'t': 'Str', 'c': reduced}]
        if prefix:
            inlines = [{'t': 'Str', 'c': prefix}, {'t': 'Space'}, *inlines]
        sections.append((attrs[0], bookmarks, level, block))
        block['c'] = [min(6, level), ['', [], []], inlines]

    if not manual:
        left = sum(bool(label) for values in headings.values() for label, _, _ in values)
        if left:
            warnings['自动编号未能与解析后的标题匹配，请核对'] += left
    if not sections:
        if manual:
            warnings['未识别到标题，未生成目录。请检查 Word 标题样式'] += 1
    # 与输出使用同一个 GFM 解析器生成链接，处理标点和同名标题。
    stubs = [raw('## 目录')] if manual else []
    stubs.extend(block for _, _, _, block in sections)
    parsed = read_gfm(render({**tree, 'blocks': stubs}))[int(manual):]
    if len(parsed) != len(sections) or any(b['t'] != 'Header' for b in parsed):
        raise ValueError('标题解析异常，请检查 Word 标题样式。')
    toc, expected = [], []
    for (old, bookmarks, depth, block), item in zip(sections, parsed):
        anchor = item['c'][1][0]
        for key in [old, *bookmarks]:
            if key:
                anchors[key] = anchor
        expected.append((block['c'][0], plain(block)))
        if manual and depth <= 4:
            toc.append('  ' * (depth - 1) + f'- [{escape(plain(item))}](#{anchor})')

    for node in nodes(blocks):
        if node.get('t') != 'Link':
            continue
        attrs, label, target = node['c']
        if target[0].startswith('#'):
            key = unquote(target[0][1:])
            if key in anchors:
                target[0] = '#' + anchors[key]
            else:
                node.update({'t': 'Span', 'c': [['', [], []], label]})
                warnings['内部链接无法匹配正文标题，已保留可见文字，请核对原文书签'] += 1
    return expected, toc


def format_document(tree, manual, headings, warnings):
    blocks = tree['blocks']
    # 部分生成器缺少 Normal 基础样式，Pandoc 会把明确的标题样式解析为正文。
    if not any(b['t'] == 'Header' for b in blocks) and headings:
        for block in blocks:
            if block['t'] == 'Para':
                key = ''.join(plain(block).split())
                matches = headings.get(key)
                if matches and matches[0][2] < 9:
                    block.update({'t': 'Header', 'c': [matches[0][2] + 1, ['', [], []], block['c']]})
    if manual and any(b['t'] == 'Header' for b in blocks):
        blocks = strip_toc(blocks)
    for node in nodes(blocks):
        if node.get('t') == 'Image':
            node['c'][0] = ['', [], []]
    sections, toc = prepare_headings(tree, blocks, manual, headings, warnings)
    output = []
    added_toc = False
    for block in blocks:
        if block['t'] == 'Header' and toc and not added_toc:
            output.append(raw('## 目录\n\n' + '\n'.join(toc)))
            added_toc = True
        if block['t'] == 'Table':
            extras = []
            output.append(raw(pipe_table(block['c'], extras)))
            for extra in extras:
                output.extend([raw('**附表**'), raw(extra)])
        else:
            output.append(block)
    tree['blocks'] = output
    md = clean_markdown(render(tree))
    return format_examples(md) if manual else md, sections, toc


def clean_markdown(md):
    lines = md.splitlines()
    # 相邻列表交替使用 GFM 支持的标记，防止去掉 Pandoc 空注释后自动合并。
    alternate = {'-': '+', '+': '-', '*': '-', '.': ')', ')': '.'}
    fence = None
    for i, line in enumerate(lines):
        if line is None:
            continue
        if fence:
            if re.fullmatch(r'\s*' + re.escape(fence) + r'\s*', line):
                fence = None
            continue
        opening = re.match(r'^\s*(\x60{3,}|~{3,})', line)
        if opening:
            fence = opening[1]
            continue
        if line.strip() != '<!-- -->':
            lines[i] = re.sub(r'</?(?:u|sup|sub|span)(?: class="mark")?>', '', line)
            continue
        lines[i] = None
        if i + 1 < len(lines) and not lines[i + 1].strip():
            lines[i + 1] = None
        indent = line.split('<')[0]
        pattern = re.compile('^' + re.escape(indent) + r'(\d+[.)]|[-+*]) +')
        previous = next((m for old in reversed(lines[:i]) if old and (m := pattern.match(old))), None)
        if not previous:
            continue
        before = previous[1][-1]
        for j in range(i + 1, len(lines)):
            if not lines[j] or not lines[j].strip():
                continue
            item = pattern.match(lines[j])
            if not item:
                if lines[j].startswith(indent + ' '):
                    continue
                break
            if item[1][-1] != before:
                break
            pos = item.end(1) - 1
            lines[j] = lines[j][:pos] + alternate[before] + lines[j][pos + 1:]
    return '\n'.join(line for line in lines if line is not None) + '\n'


# 识别独立示例，保留正文、表格和原有代码块。延续行只在对应语言内识别。
SQL_START = re.compile(
    r'^(?:SQL>+\s*|(?:SELECT|GRANT|ALTER|INSERT INTO|CREATE TABLE|DROP TABLE|'
    r'UPDATE \S+ SET|SHOW|EXEC(?:UTE)?|STARTUP|SHUTDOWN)(?:\s|$)|SET \w+:|--(?:\s|查看))',
    re.I)
SQL_MORE = re.compile(
    r'^(?:FROM|WHERE|AND|JOIN|PARTITION(?:ED)?|STORED AS|CASE WHEN|ELSE|END|GO)\b'
    r'|^@\w+\s*=|^[\w$.,]+(?:\s|$).*?(?:,|;)$|^<\w+>\s+<|^\.\.\.\)|^\)\s*clustered\b'
    r'|^\w+\s+(?:int|bigint|decimal|char|timestamp|string|varchar)\b|^[()]$'
    r'|^\w+\.\w+\s*=|^\w+\$\w+\s+\w+\s+JOIN\b|^[\w.]+,\s*\w+\(', re.I)
SHELL_START = re.compile(
    r'^(?:#!/|(?:\d+ )?(?:chmod|mkdir|docker|cd|tar|export|nohup|service|java|curl|'
    r'sudo|sh|bash|kubectl|hdfs|wget|rpm|pm)\s+|(?:\./|bin/)\S+\s|\[[^]]+@[^]]+\]\$ |if \[|# vi )')
SHELL_MORE = re.compile(
    r'^(?:echo |rm |source |set [-+]|exit |fi$|else$|then$|\$\w+/|-D|-jar |--[a-z]|#(?!#))')
DOCKER_START = re.compile(r'^FROM [\w./:@-]+$')
CONFIG = re.compile(r'^[A-Z][A-Z0-9_]+\s*=\s*.+$')
INLINE = re.compile(r'(?:\\\$){1,2}\{[\w. \xa0-]+\}(?:=[a-zA-Z_0-9]+)?')


def unescape_code(line):
    # 仅还原 Markdown 转义，不解码代码中的 HTML 实体或 \n 等转义序列。
    return re.sub(r'\\([\\*_\[\]<>$#\x60|~\-])', r'\1', line).replace('\xa0', ' ')


def language(line, previous):
    if line.startswith(('# ', '##', '|', '![')):
        return None
    if re.match(r'^\s*[\w.-]+: +"?https?://', line):
        return 'yaml'
    if line.startswith('export ') and not re.match(r'export \w+=', line):
        return None
    if previous == 'dockerfile' and re.match(r'^(RUN|COPY|ADD|ENV|CMD|WORKDIR) ', line):
        return previous
    if previous == 'bash' and SHELL_MORE.match(line):
        return previous
    if DOCKER_START.match(line) and previous != 'sql':
        return 'dockerfile'
    if SHELL_START.match(line):
        return 'bash'
    if re.fullmatch(r'USE\s+[\w.\x60"-]+;?', line, re.I):
        return 'sql'
    if re.match(r'^(select|show)\s', line, re.I) and not re.search(
            r'\b(?:from|as|tables|databases|schemas|create|columns|grants)\b|[;*(),=\x60]|\d+$',
            line, re.I):
        return None
    if SQL_START.match(line) or (previous == 'sql' and SQL_MORE.match(line)):
        return 'sql'
    if CONFIG.match(line):
        return 'text'
    if re.fullmatch(r'</?[\w.-]+(?:\s[^>]*)?>.*', line):
        return 'xml'
    if line.startswith('{"') and line.endswith(('}', '}、')):
        return 'text'
    return None


def format_examples(md):
    lines = md.splitlines()
    output = []
    block = []
    kind = None

    def flush():
        if block:
            if output and output[-1].strip():
                output.append('')
            output.extend(['```' + kind, *block, '```', ''])
            block.clear()

    i = 0
    while i < len(lines):
        original = lines[i]
        i += 1
        if not original.strip() or original == '>':
            if not block:
                output.append(original)
            continue
        line = unescape_code(original.removeprefix('> ').rstrip())
        fence = re.match(r'^\s*(\x60{3,}|~{3,})', original)
        if fence:
            flush()
            kind = None
            output.append(original)
            while i < len(lines):
                output.append(lines[i])
                i += 1
                if output[-1].strip() == fence[1]:
                    break
            continue

        # Word 常将多行 JSON、配置或 YAML 的每一行拆成独立段落。
        if line in ('[', '{') or re.match(r'^[A-Z][A-Z0-9_]+\s*=\s*\{$', line):
            example = [line]
            closer = ']' if line == '[' else '}'
            balance = 1
            j = i
            while j < len(lines) and balance and not lines[j].startswith(('#', '|', '![')):
                part = unescape_code(lines[j].rstrip())
                j += 1
                if part.strip():
                    example.append(part)
                    balance += part.count(line[-1]) - part.count(closer)
            if not balance:
                if len(line) > 1:
                    if kind != 'text':
                        flush()
                    block.extend(example)
                    kind = 'text'
                    i = j
                    continue
                try:
                    parsed = json.loads('\n'.join(example))
                except ValueError:
                    pass
                else:
                    flush()
                    kind = 'json'
                    pretty = json.dumps(parsed, indent=2, ensure_ascii=False)
                    # 只调整空白，保留重复键、数字精度和原有转义。
                    compact = lambda x: re.sub(r'\s+', '', x)
                    if compact(pretty) == compact('\n'.join(example)):
                        block.extend(pretty.splitlines())
                    else:
                        block.extend(example)
                    flush()
                    kind = None
                    i = j
                    continue
        if re.fullmatch(r'[\w-]+:', line) and i < len(lines):
            j = i
            example = [line]
            while j < len(lines):
                part = unescape_code(lines[j].rstrip())
                if part and not re.match(r'^\s*(?:- )?[\w.-]+:(?:\s|$)', part):
                    break
                if part:
                    example.append(part)
                j += 1
            if len(example) > 1:
                flush()
                kind = 'yaml'
                block.extend(example)
                flush()
                kind = None
                i = j
                continue

        detected = language(line, kind)
        if detected != kind:
            flush()
            kind = detected
        if kind:
            block.append(line)
        else:
            if not original.startswith(('#', '|', '    ')) and not any(
                    token in original for token in ('![', '](', chr(96))):
                original = INLINE.sub(lambda m: chr(96) + unescape_code(m[0]) + chr(96), original)
            output.append(original)
    flush()
    return '\n'.join(output).rstrip('\n') + '\n'


def validate(md, sections, toc, expected, tables):
    parsed = read_gfm(md)
    counts, refs, ids = Counter(), Counter(), Counter()
    headers, links = [], []
    for node in nodes(parsed):
        kind = node.get('t')
        counts[kind] += 1
        if kind == 'Header':
            ids[node['c'][1][0]] += 1
            headers.append(node)
        elif kind == 'Image':
            refs[unquote(node['c'][2][0])] += 1
        elif kind == 'Link' and node['c'][2][0].startswith('#'):
            links.append(unquote(node['c'][2][0][1:]))
    if expected != refs:
        raise ValueError(f'图片引用不一致，缺少 {expected-refs}，多出 {refs-expected}')
    if counts['Table'] != tables:
        raise ValueError(f'表格数量不一致 {counts["Table"]}/{tables}')
    actual = [(h['c'][0], plain(h)) for h in headers]
    if toc:
        if not actual or actual[0] != (2, '目录'):
            raise ValueError('目录标题缺失。')
        actual = actual[1:]
        expected_toc = [h['c'][1][0] for h in headers[1:] if h['c'][0] <= 4]
        if len(expected_toc) != len(toc) or not any(
                links[i:i+len(toc)] == expected_toc for i in range(len(links) - len(toc) + 1)):
            raise ValueError('目录与正文不一致。')
    if actual != sections:
        index = next((i for i, (a, b) in enumerate(zip(actual, sections)) if a != b),
                     min(len(actual), len(sections)))
        raise ValueError(f'第 {index+1} 个标题与转换预期不一致，请检查特殊格式。')
    broken = {link for link in links if ids[link] != 1}
    if broken:
        raise ValueError(f'有 {len(broken)} 个内部链接未能正确跳转。')
    return refs


def convert(src, manual):
    if src.suffix.lower() != '.docx' or not src.is_file() or src.name.startswith('~$'):
        raise ValueError('请指定一个存在的 .docx 正式文件。旧版 .doc 需先另存为 .docx。')
    dest = src.with_suffix('')
    if os.path.lexists(dest):
        raise FileExistsError(f'已有同名文件或目录，未覆盖 {dest}。请换名复制原稿后重试。')
    warnings = Counter()
    with zipfile.ZipFile(src) as z:
        expected, tables, headings = source_info(z, manual, warnings)
        tree = json.loads(pandoc('-f', 'docx', '-t', 'json', str(src)))
        md, sections, toc = format_document(tree, manual, headings, warnings)
        refs = validate(md, sections, toc, expected, tables)
        with tempfile.TemporaryDirectory(dir=src.parent) as tmp:
            root = Path(tmp)
            for name in refs:
                # 仅允许 Word 包内 media/ 的直接子文件，拒绝绝对路径、回退和覆盖。
                if not re.fullmatch(r'media/[^\\/:]+', name) or name[6:] in ('.', '..'):
                    raise ValueError('图片路径超出 media 目录，已停止。')
                target = root / name
                target.parent.mkdir(exist_ok=True)
                with z.open('word/' + name) as source, target.open('xb') as out:
                    shutil.copyfileobj(source, out)
            filename = src.stem + '.md'
            (root / filename).write_bytes(md.encode('utf-8'))
            if os.path.lexists(dest):
                raise FileExistsError(f'目标已存在，未覆盖 {dest}')
            root.rename(dest)
    print(f'输出 {dest / filename}')
    print(f'结构校验通过 | {len(sections)} 个标题 | {len(toc)} 条生成目录 | '
          f'{tables} 张表格 | {len(refs)} 张图片 | {sum(refs.values())} 处图片引用')
    for message, count in warnings.items():
        print(f'需复核（{count} 处）{message}', file=sys.stderr)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('docx', nargs='?', type=Path, help='输入 Word 文件路径')
    parser.add_argument('--mode', choices=['general', 'manual'], default='general',
                        help='general 保留标题编号（默认），manual 重编章节并生成目录、识别代码')
    parser.add_argument('--check', action='store_true', help='只检查 Python 和 Pandoc 环境')
    args = parser.parse_args()
    if bool(args.docx) == args.check:
        parser.error('请指定一个 .docx 文件，或单独运行 --check。')
    try:
        check()
        if not args.check:
            convert(args.docx.expanduser().resolve(), args.mode == 'manual')
    except (zipfile.BadZipFile, ET.ParseError, KeyError) as e:
        print(f'转换失败，无法读取文档结构或资源。请确认文件未加密，尝试重新另存为 .docx。{e}',
              file=sys.stderr)
        return 1
    except (ValueError, OSError, RuntimeError, subprocess.SubprocessError) as e:
        print(f'未完成。{e}', file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())

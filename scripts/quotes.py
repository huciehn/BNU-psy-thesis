import re

from lxml import etree

from docx_common import NS, qn, parse_xml, xml_bytes

QUOTE_PART = re.compile(r"word/(?:document|footnotes|endnotes|header[^/]*|footer[^/]*)\.xml$")
DOUBLE_QUOTES = frozenset('"“”')
SINGLE_QUOTES = frozenset("'‘’")
ALL_QUOTES = DOUBLE_QUOTES | SINGLE_QUOTES
CLOSING_PUNCTUATION = frozenset('.,!?;:，。！？；：)]}）】》〉」』')


def _cjk(char):
    return bool(char) and ('\u3400' <= char <= '\u9fff' or '\uf900' <= char <= '\ufaff')


def _language_near(text, index, opening, default):
    step = 1 if opening else -1
    pos = index + step
    while 0 <= pos < len(text):
        char = text[pos]
        if _cjk(char):
            return 'cn'
        if char.isalpha() or char.isdigit():
            return 'en'
        if not char.isspace() and char not in ALL_QUOTES and char not in CLOSING_PUNCTUATION:
            break
        pos += step
    return default


def quote_annotations(text):
    annotations = {}
    stacks = {True: [], False: []}
    default = 'cn' if any(_cjk(char) for char in text) else 'en'
    for index, char in enumerate(text):
        if char not in ALL_QUOTES:
            continue
        double = char in DOUBLE_QUOTES
        explicit_open = char in '“‘'
        explicit_close = char in '”’'
        apostrophe = (char == "'" and 0 < index < len(text) - 1
                      and text[index - 1].isalnum() and text[index + 1].isalnum())
        if explicit_open:
            opening = True
        elif explicit_close or apostrophe:
            opening = False
        elif stacks[double]:
            opening = False
        else:
            next_char = text[index + 1] if index + 1 < len(text) else ''
            opening = bool(next_char and not next_char.isspace() and next_char not in CLOSING_PUNCTUATION)
        if opening:
            language = _language_near(text, index, True, default)
            stacks[double].append(language)
        else:
            language = stacks[double].pop() if stacks[double] and not apostrophe else _language_near(text, index, False, default)
        if double:
            replacement = '“' if opening else '”'
        else:
            replacement = '‘' if opening else '’'
        annotations[index] = (replacement, language)
    return annotations


def normalize_text(text):
    annotations = quote_annotations(text)
    return ''.join(annotations.get(i, (char, None))[0] for i, char in enumerate(text))


def _quote_font(run, language):
    prop = run.find('w:rPr', NS)
    if prop is None:
        prop = etree.Element(qn('w:rPr'))
        run.insert(0, prop)
    fonts = prop.find('w:rFonts', NS)
    if fonts is None:
        fonts = etree.Element(qn('w:rFonts'))
        style = prop.find('w:rStyle', NS)
        prop.insert(prop.index(style) + 1 if style is not None else 0, fonts)
    name = 'Times New Roman' if language == 'en' else '宋体'
    for key in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
        fonts.set(qn('w:' + key), name)
    for key in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme', 'hint'):
        fonts.attrib.pop(qn('w:' + key), None)


def _clone_run(run, child):
    new = etree.Element(qn('w:r'), dict(run.attrib))
    prop = run.find('w:rPr', NS)
    if prop is not None:
        new.append(etree.fromstring(etree.tostring(prop)))
    new.append(child)
    return new


def _rebuild_run(run, node_segments):
    replacements = []
    for child in run:
        if child.tag == qn('w:rPr'):
            continue
        segments = node_segments.get(id(child))
        if segments is None:
            replacements.append(_clone_run(run, etree.fromstring(etree.tostring(child))))
            continue
        for value, language in segments:
            if not value:
                continue
            text_node = etree.Element(qn('w:t'), dict(child.attrib))
            text_node.text = value
            if value[:1].isspace() or value[-1:].isspace():
                text_node.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            new_run = _clone_run(run, text_node)
            if language:
                _quote_font(new_run, language)
            replacements.append(new_run)
    for new_run in replacements:
        run.addprevious(new_run)
    run.getparent().remove(run)


def normalize_parts(parts):
    result = {'converted_double': 0, 'converted_single': 0, 'styled_quotes': 0,
              'cn_quotes': 0, 'en_quotes': 0, 'edits': []}
    for name in sorted(parts):
        if not QUOTE_PART.fullmatch(name):
            continue
        root = parse_xml(parts[name])
        part_changed = False
        for paragraph_index, paragraph in enumerate(root.xpath('.//w:p', namespaces=NS)):
            nodes = [node for node in paragraph.xpath('.//w:t', namespaces=NS)
                     if next(node.iterancestors(qn('w:p')), None) is paragraph]
            text = ''.join(node.text or '' for node in nodes)
            annotations = quote_annotations(text)
            if not annotations:
                continue
            part_changed = True
            node_segments = {}
            runs = []
            offset = 0
            for node in nodes:
                value = node.text or ''
                segments = []
                for local, char in enumerate(value):
                    replacement, language = annotations.get(offset + local, (char, None))
                    if language:
                        result['styled_quotes'] += 1
                        result[language + '_quotes'] += 1
                        if char != replacement:
                            key = 'converted_double' if char == '"' else 'converted_single'
                            result[key] += 1
                            result['edits'].append({'part': name, 'paragraph': paragraph_index,
                                                    'offset': offset + local, 'before': char,
                                                    'after': replacement, 'language': language})
                    if segments and segments[-1][1] == language:
                        segments[-1][0] += replacement
                    else:
                        segments.append([replacement, language])
                if any(language for _, language in segments):
                    node_segments[id(node)] = segments
                    parent = node.getparent()
                    if parent.tag == qn('w:r') and parent not in runs:
                        runs.append(parent)
                offset += len(value)
            for run in runs:
                _rebuild_run(run, node_segments)
        if part_changed:
            parts[name] = xml_bytes(root)
    return result

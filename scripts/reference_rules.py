"""Reference preparation for new documents and checks for existing copies."""
from itertools import groupby
import re
import unicodedata

LINK = re.compile(r'https?://.*', re.I | re.S)
LIGATURE = re.compile(r'[ﬀ-ﬆ]')
PAGES = re.compile(r'(?:, \d+(?:\([^)]*\))?, |pp\. )[A-Z]?\d+(?P<dash>[–—])[A-Z]?\d+(?=[.)])')
MISPLACED = re.compile(r'[.?!] \d+[-–—]\d+\. [^.\n]+, \d+(?:\([^)]+\))?,\s*$')
DATE = re.compile(r'\s+\((\d{4}|n\.d\.)([a-z]?)(?:, [^)]*)?\)\.\s+', re.I)
HAN = re.compile(r'[\u3400-\u9fff]')


def pdf_links(path):
    if path is None:
        return set()
    import fitz
    with fitz.open(str(path)) as pdf:
        return {link['uri'].replace('&x0026;', '&') for page in pdf for link in page.get_links()
                if re.match(r'https?://\S+$', link.get('uri') or '', re.I)}


def matching_link(value, links):
    if not links:
        return None
    if value in links:
        return value

    def key(url):
        url = LIGATURE.sub(lambda m: unicodedata.normalize('NFKC', m[0]), url)
        return re.sub(r'[\s-]', '', url)

    target = key(value)
    matches = [url for url in links if key(url) == target]
    return matches[0] if len(matches) == 1 else None


def letters(text):
    return ''.join(c for c in unicodedata.normalize('NFD', text.casefold()) if c.isalnum())


def order_key(text):
    date = DATE.search(text)
    if not date or HAN.search(text[:date.start()]):
        return None
    authors = re.sub(r'\s+\(Eds?\.\)\.$', '', text[:date.start()], flags=re.I)
    if not re.match(r'[^\W\d_]', authors):
        return None
    names = []
    for part in re.split(r'(?<=\.),\s*(?:&\s*)?', authors):
        surname, _, initials = part.partition(',')
        names.append((letters(surname), letters(initials)))
    year = int(date[1]) if date[1].isdigit() else 0
    title = re.sub(r'^(?:a|an|the)\s+', '', text[date.end():], flags=re.I)
    # Preserve existing year suffixes, since changing them also affects in-text citations.
    return tuple(names), year, date[2].lower(), letters(title)


def prepare_entry(block, links):
    text = block['text']
    link = LINK.search(text)
    prose = text[:link.start()] if link else text
    edits = [(m.start(), m.end(), unicodedata.normalize('NFKC', m[0]))
             for m in LIGATURE.finditer(prose)]
    edits.extend((*m.span('dash'), '-') for m in PAGES.finditer(prose))
    if link:
        target = matching_link(link[0], links)
        if target and target != link[0]:
            edits.append((link.start(), link.end(), target))
    if not edits:
        return block
    spans = [dict(span) for span in block.get('spans', [])]
    for start, end, replacement in sorted(edits, reverse=True):
        for span in spans:
            for field in ('start', 'end'):
                if start < span[field] < end:
                    raise ValueError('Review formatting inside the split reference link: ' + link[0])
                if span[field] >= end:
                    span[field] += len(replacement) - (end - start)
        text = text[:start] + replacement + text[end:]
    return dict(block, text=text, spans=spans)


def prepare_references(blocks, links):
    """Keep bibliography boundaries, unparsed entries and Chinese name readings intact."""
    def is_reference(block):
        return block.get('role') == 'reference' and block.get('type', 'paragraph') == 'paragraph'

    prepared = (prepare_entry(b, links) if is_reference(b) else b for b in blocks)
    for sortable, group in groupby(prepared, lambda b: is_reference(b) and order_key(b['text']) is not None):
        yield from sorted(group, key=lambda b: order_key(b['text'])) if sortable else group

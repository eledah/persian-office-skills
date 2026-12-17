"""Propose one literal replacement in an ordinary run of an unrevised Word body."""

import argparse
from copy import deepcopy
from datetime import datetime, timezone
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET


W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
PART = 'word/document.xml'
SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def propose(data, old, new, author):
    if not old or not new or old == new or not author.strip() or any(c in old + new for c in '\n\r\t'):
        raise ValueError('Supply distinct, nonempty single-line text and an author.')
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    if root.tag != W + 'document':
        raise ValueError('Only transitional WordprocessingML is supported.')
    unsupported = {W + name for name in ('ins', 'del', 'moveFrom', 'moveTo',
                                         'fldChar', 'fldSimple', 'rPrChange', 'pPrChange')}
    if any(node.tag in unsupported for node in root.iter()):
        raise ValueError('Use Word for documents with existing revisions or fields.')
    matches = []
    for paragraph in root.iter(W + 'p'):
        text = ''.join(t.text or '' for t in paragraph.iter(W + 't'))
        if old in text:
            if text.find(old, text.index(old) + 1) != -1:
                raise ValueError('Repeated text. Supply more context.')
            matches.append(paragraph)
    if len(matches) != 1:
        raise ValueError('Expected exactly one matching paragraph in the main document.')
    paragraph = matches[0]
    if paragraph.getparent().tag != W + 'body':
        raise ValueError('Only direct body paragraphs are supported.')
    runs = [r for r in paragraph.findall(W + 'r') if old in r.findtext(W + 't', '')]
    if len(runs) != 1 or [c.tag for c in runs[0]] not in ([W + 't'], [W + 'rPr', W + 't']):
        raise ValueError('Match must be inside one plain text run, not a link or split phrase.')
    run = runs[0]
    before, _, after = run.findtext(W + 't').partition(old)
    stamp = datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    first_id = max((int(n.get(W + 'id')) for n in root.iter()
                    if (n.get(W + 'id') or '').isdigit()), default=0) + 1
    for value, kind in [(before, None), (old, 'del'), (new, 'ins'), (after, None)]:
        if not value:
            continue
        piece = deepcopy(run)
        text = piece.find(W + 't')
        text.text = value
        text.set(SPACE, 'preserve')
        if kind is None:
            run.addprevious(piece)
        else:
            if kind == 'del':
                text.tag = W + 'delText'
            change = ET.Element(W + kind, {W + 'id': str(first_id + (kind == 'ins')),
                                          W + 'author': author, W + 'date': stamp})
            change.append(piece)
            run.addprevious(change)
    paragraph.remove(run)
    return ET.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def save(source, output, old, new, author):
    if source.suffix.lower() != '.docx' or output.suffix.lower() != '.docx':
        raise ValueError('Both paths must be .docx files.')
    with ZipFile(source) as package:
        names = package.namelist()
        if len(set(names)) != len(names) or any(n.startswith('_xmlsignatures/') for n in names):
            raise ValueError('Signed packages and duplicate part names are unsupported.')
        if 'word/settings.xml' in names:
            settings = ET.fromstring(package.read('word/settings.xml'),
                                     ET.XMLParser(resolve_entities=False, no_network=True))
            if settings.find(W + 'documentProtection') is not None:
                raise ValueError('Use Word to edit a document with protection settings.')
        updated = propose(package.read(PART), old, new, author)
        with ZipFile(output, 'x') as result:
            for info in package.infolist():
                result.writestr(deepcopy(info), updated if info.filename == PART else package.read(info))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('old')
    parser.add_argument('new')
    parser.add_argument('--author', required=True)
    args = parser.parse_args()
    try:
        save(args.source, args.output, args.old, args.new, args.author)
    except (ValueError, FileExistsError) as error:
        parser.error(str(error))

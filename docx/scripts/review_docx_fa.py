"""List Word text revisions and comments without accepting changes or rewriting the DOCX."""

import argparse
import json
import re
from zipfile import ZipFile

from lxml import etree


STORIES = re.compile(r'word/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml')
KINDS = {'ins', 'del', 'moveFrom', 'moveTo', 'comment'}


def review(path):
    with ZipFile(path) as package:
        for part in package.namelist():
            if not STORIES.fullmatch(part):
                continue
            parser = etree.XMLParser(resolve_entities=False, no_network=True)
            root = etree.fromstring(package.read(part), parser)
            w = '{' + etree.QName(root).namespace + '}'
            markers = {w + kind for kind in KINDS}
            paragraphs = {p: n for n, p in enumerate(root.iter(w + 'p'), 1)}
            for change in root.iter():
                if change.tag not in markers:
                    continue
                fragments = []
                for node in change.iter():
                    if node.tag in (w + 't', w + 'delText'):
                        fragments.append(node.text or '')
                    elif node.tag == w + 'tab':
                        fragments.append('\t')
                    elif node.tag in (w + 'br', w + 'cr', w + 'p'):
                        fragments.append('\n')
                paragraph = next(change.iterancestors(w + 'p'), None)
                yield {'part': part, 'paragraph': paragraphs.get(paragraph),
                       'kind': etree.QName(change).localname, 'id': change.get(w + 'id'),
                       'author': change.get(w + 'author'), 'date': change.get(w + 'date'),
                       'text': ''.join(fragments).removeprefix('\n')}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('document')
    args = parser.parse_args()
    print(json.dumps(list(review(args.document)), ensure_ascii=False, indent=2))

"""Правки и примечания из Word списком, чтобы перенести их в .tex.
python docx_edits.py ФАЙЛ.docx [--out правки.md]"""
import argparse, zipfile
from pathlib import Path
from lxml import etree

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def text(el):
    return ''.join(t.text or '' for t in el.iter(W + 't', W + 'delText'))


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('docx', type=Path); ap.add_argument('--out', type=Path)
    a = ap.parse_args()
    z = zipfile.ZipFile(a.docx)
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    comments = {}
    if 'word/comments.xml' in z.namelist():
        for c in etree.fromstring(z.read('word/comments.xml'), parser).iter(W + 'comment'):
            comments[c.get(W + 'id')] = text(c)
    out, n, seen = [], 0, set()
    parts = [p for p in z.namelist() if p == 'word/document.xml' or p.startswith(('word/footnotes', 'word/header', 'word/footer')) and p.endswith('.xml')]
    for part in parts:
        for p in etree.fromstring(z.read(part), parser).iter(W + 'p'):
            line, changed, notes = '', False, []
            for el in p.iter(W + 't', W + 'delText', W + 'commentReference', W + 'tab'):
                if el.tag == W + 'commentReference':
                    i = el.get(W + 'id'); seen.add(i)
                    notes.append(comments.get(i, '')); line += f'[*{len(notes)}]'; continue
                s = el.text or '' if el.tag != W + 'tab' else ' '
                up = {x.tag for x in el.iterancestors()}
                if up & {W + 'del', W + 'moveFrom'}: line += '{-' + s + '-}'; changed = True
                elif up & {W + 'ins', W + 'moveTo'}: line += '{+' + s + '+}'; changed = True
                else: line += s
            rpr = p.find(f'{W}pPr/{W}rPr')
            if rpr is not None and (rpr.find(W + 'del') is not None or rpr.find(W + 'ins') is not None):
                line += ' {знак абзаца добавлен или удалён}'; changed = True
            if changed or notes:
                n += 1
                out += [f'## {n}', line.replace('+}{+', '').replace('-}{-', '')] + [f'Примечание {i}: {t}' for i, t in enumerate(notes, 1)] + ['Решение: ', '']
    lost = [t for i, t in comments.items() if i not in seen]
    if lost: out += ['## Примечания без места в тексте'] + ['- ' + t for t in lost]
    if not out: out = ['Исправлений в режиме рецензирования и примечаний нет. Если текст правили без него, сравнить plain-текст с прошлой сборкой.']
    dst = a.out or a.docx.with_name(a.docx.stem + '_правки.md')
    dst.write_text('# Правки из Word\n\n{-удалено-} {+добавлено+}\n\n' + '\n'.join(out), 'utf-8')
    print(f'{n} мест с правками, примечаний {len(comments)}: {dst}')


main()

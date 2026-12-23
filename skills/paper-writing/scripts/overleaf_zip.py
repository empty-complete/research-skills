"""Архив статьи для Overleaf: исходники и journal.sty, без служебных таблиц и сборок.
python overleaf_zip.py СТАТЬЯ --journal ПАПКА_ЖУРНАЛА [--out файл.zip]"""
import argparse, zipfile
from pathlib import Path

ap = argparse.ArgumentParser(); ap.add_argument('paper', type=Path)
ap.add_argument('--journal', type=Path, required=True); ap.add_argument('--out', type=Path)
a = ap.parse_args()
out = a.out or a.paper / 'build' / 'overleaf.zip'; out.parent.mkdir(exist_ok=True)
keep = {'.tex', '.png', '.jpg', '.jpeg', '.pdf'}
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    for p in sorted(a.paper.rglob('*')):
        r = p.relative_to(a.paper)
        if p.is_file() and p.suffix.lower() in keep and r.parts[0] != 'build': z.write(p, r.as_posix())
    z.write(a.journal / 'journal.sty', 'journal.sty')
    print(out, *z.namelist(), sep='\n  ')

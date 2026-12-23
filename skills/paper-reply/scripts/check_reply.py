"""Проверка письма рецензентам: check_reply.py ПАПКА [--tex ПАПКА_СТАТЬИ]
В ПАПКЕ remarks.md (таблица, первый столбец – номер вида 1.2) и response.md.
В письме: заголовок «### 1.2» на каждое замечание; новая фраза из статьи – строка «> …»."""
import argparse, re, sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
a = argparse.ArgumentParser(); a.add_argument('folder'); a.add_argument('--tex'); a = a.parse_args(); d = Path(a.folder)


def norm(s):
    s = re.sub(r'(?<!\\)%.*', '', s); s = re.sub(r'\\(?:cite|ref|eqref|label)\{[^}]*\}|\[[\d,\s–-]+\]', '', s)
    s = s.replace('\\,', ' ').replace('~', ' ').replace('---', '–').replace('--', '–').replace('—', '–')
    return re.sub(r'[\s{}$\\*]+', '', s).lower()


rem = {m[1] for m in re.finditer(r'^\|\s*(\d+(?:\.\d+)+)\s*\|', (d / 'remarks.md').read_text('utf-8'), re.M)}
text = (d / 'response.md').read_text('utf-8'); parts = re.split(r'^###\s+(\d+(?:\.\d+)+)\b', text, flags=re.M); ans = dict(zip(parts[1::2], parts[2::2]))
if not rem: sys.exit('в remarks.md нет строк с номерами')
bad = [f'{n}: нет ответа' for n in sorted(rem - ans.keys())] + [f'{n}: нет в таблице замечаний' for n in sorted(ans.keys() - rem)]
bad += [f'{n}: ответ пустой' for n, t in ans.items() if len(re.sub(r'^>.*$', '', t, flags=re.M).split()) < 3]
tex = norm('\n'.join(p.read_text('utf-8') for p in Path(a.tex or d).rglob('*.tex'))); quotes = 0
for n, t in ans.items():
    for q in re.findall(r'(?:^>.*\n?)+', t, re.M):
        q = re.sub(r'^>\s?', '', q, flags=re.M).strip(); quotes += 1
        if norm(q) not in tex: bad.append(f'{n}: в статье нет фразы «{q[:80]}…»')
open_ = text.count('[РЕШАЕТ АВТОР')
print(f'Замечаний {len(rem)}, ответов {len(ans)}, новых фраз {quotes}, ждут автора {open_}.'); print('\n'.join(bad) or 'Ошибок нет.')
if open_: print('Это черновик: отправлять нельзя.')
sys.exit(bool(bad or open_))

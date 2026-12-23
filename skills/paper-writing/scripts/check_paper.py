"""Механическая проверка статьи в LaTeX.
python check_paper.py ПАПКА_СТАТЬИ --journal ПАПКА_ЖУРНАЛА [--self "Иванов,Ivanov"] [--year 2027]
ОШИБКА – исправить. СМОТРИ – прочитать и решить. Код выхода 1, если есть ошибки."""
import argparse, csv, datetime, json, re, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import tex

STOCK = ['важно отметить', 'стоит отметить', 'следует отметить', 'необходимо подчеркнуть', 'играет ключевую роль', 'играет важную роль',
         'в современном мире', 'на сегодняшний день', 'комплексн', 'инновационн', 'не только', 'не просто', 'таким образом', 'многие исследователи',
         'как известно', 'широкий спектр', 'открывает новые', 'подчёркивает', 'подчеркивает', 'значительно', 'существенно', 'впервые', 'доказано',
         'it is important to note', 'plays a crucial role', 'not only', 'novel', 'significantly']
bad, look = [], []


def table(p):
    if not p.exists(): bad.append(f'нет файла {p.name}'); return []
    return list(csv.DictReader(p.open(encoding='utf-8-sig'), delimiter=';'))


def num(s):
    return re.sub(r'[\s~]|\\,|\\(?=%)|\$|\{,\}', lambda m: ',' if m[0] == '{,}' else '', s)


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('paper', type=Path); ap.add_argument('--journal', type=Path, required=True)
    ap.add_argument('--draft', action='store_true', help='готовы не все разделы: пустое и недобранное отдельно')
    ap.add_argument('--self', default=''); ap.add_argument('--year', type=int, default=datetime.date.today().year)
    a = ap.parse_args()
    s = tex.flatten(a.paper / 'main.tex'); m = tex.macros(s); b = tex.body(s)
    rules = json.loads((a.journal / 'rules.json').read_text('utf-8')); L = rules['limits']
    refs = tex.bibitems(b); main_part = re.split(r'\\appendix|\\begin\{thebibliography\}', b)[0]
    text = re.split(r'\\begin\{thebibliography\}', b)[0]
    everything = text + ' ' + m.get('AbstractRu', '') + ' ' + m.get('AbstractEn', '')

    # числа
    rows = {r['id']: r for r in table(a.paper / 'numbers.csv')}
    used = tex.vals(everything)
    for i, v in used:
        if i not in rows: bad.append(f'число {v}: нет строки {i} в numbers.csv')
        elif num(v) != num(rows[i]['value']): bad.append(f'{i}: в тексте {v}, в numbers.csv {rows[i]["value"]}')
    for i, r in rows.items():
        if not (r.get('where') or '').strip(): bad.append(f'{i}: не указан файл с числом')
        if i not in {u[0] for u in used}: look.append(f'{i} не использовано в тексте')
    t = everything
    while (k := re.search(r'\\val\{[^}]*\}', t)): t = t[:k.start()] + ' ' + t[tex.group(t, k.end())[1]:]
    t = re.sub(r'\\TODO\{[^{}]*\}|\[TODO[^\]]*\]', ' ', t)
    t = re.sub(r'(?<!\\)\$[^$]*\$', lambda k: k[0] if re.search(r'=\s*\d', k[0]) else ' ', t)  # коэффициенты и степени в формулах – не результаты
    t = re.sub(r'\\begin\{(equation|align)\*?\}.*?\\end\{\1\*?\}', ' ', t, flags=re.S)
    t = re.sub(r'\\(cite|ref|eqref|label|includegraphics|begin|end|bibitem|vspace|hspace)(\[[^\]]*\])?\{[^}]*\}(\{[^}]*\})?', ' ', t)
    for k in re.finditer(r'(?<![\w.,])\d+(?:[.,]\d+)?(?![\w])', t):
        look.append('число без \\val: …' + ' '.join(t[max(0, k.start()-35):k.end()+20].split()) + '…')
    for k in re.finditer(r'(?<![\d.])\d+\.\d+(?![\d.])', tex.plain(text)): bad.append(f'десятичная точка: {k[0]}')
    for k in re.finditer(r'\d (?=(?:мм|см|м|Гц|кГц|Па|дБ|с|кг|К|\\%)(?![а-яё]))', text): bad.append('обычный пробел перед единицей: ' + text[max(0, k.start()-15):k.end()+5].replace('\n', ' '))

    # источники
    order = tex.cites(everything); src = {r['key']: r for r in table(a.paper / 'sources.csv')}
    for k in order:
        if k not in refs: bad.append(f'\\cite{{{k}}}: нет в списке литературы')
        c = (src.get(k, {}).get('checked') or '').strip().lower()
        if c == 'бриф': look.append(f'источник {k}: известен только по брифу, до подачи открыть и поставить «да»')
        elif c != 'да': bad.append(f'источник {k}: в sources.csv нет отметки «да» или «бриф»')
    for k in refs:
        if k not in order: bad.append(f'источник {k} не упомянут в тексте')
    if [k for k in refs if k in order] != [k for k in order if k in refs]: bad.append('порядок списка литературы не совпадает с порядком упоминания')
    en = a.paper / 'refs_en.tex'
    if en.exists() and (n := len(re.findall(r'\\bibitem', tex.strip_comments(en.read_text('utf-8'))))) != len(refs): bad.append(f'русский список: {len(refs)}, английский: {n}')
    if refs:
        years = {k: [int(y) for y in re.findall(r'\b(?:19|20)\d\d\b', v)] for k, v in refs.items()}
        fresh = sum(1 for y in years.values() if y and max(y) > a.year - L['fresh_years']) / len(refs)
        if fresh < L['fresh_share']: bad.append(f'свежих источников {fresh:.0%}, нужно {L["fresh_share"]:.0%}')
        names = [x.strip() for x in a.self.split(',') if x.strip()]
        if names:
            own = sum(any(x in v for x in names) for v in refs.values()) / len(refs)
            if own > L['self_share']: bad.append(f'своих работ {own:.0%}, можно до {L["self_share"]:.0%}')
        else: look.append('доля своих работ не посчитана: задать --self')
    if len(refs) < L['min_sources']: bad.append(f'источников {len(refs)}, нужно от {L["min_sources"]}')

    # требования журнала
    title = tex.plain(m.get('TitleRu', '')).strip()
    if len(title.split()) > L['title_words'] or len(title) > L['title_chars']: bad.append(f'название: {len(title.split())} слов, {len(title)} знаков')
    kws = {}
    for lang in ('Ru', 'En'):
        n = len(tex.plain(m.get('Abstract' + lang, '')).split()); lo, hi = L['abstract_words']
        if not lo <= n <= hi: bad.append(f'аннотация {lang}: {n} слов, нужно {lo}–{hi}')
        kws[lang] = [x.strip(' .') for x in m.get('Keywords' + lang, '').split(',') if x.strip(' .')]; lo, hi = L['keywords']
        if not lo <= len(kws[lang]) <= hi: bad.append(f'ключевых слов {lang}: {len(kws[lang])}, нужно {lo}–{hi}')
    if len(kws['Ru']) != len(kws['En']): bad.append('число ключевых слов на двух языках разное')
    low = (tex.plain(everything) + ' ' + title).lower()
    for k in kws['Ru']:
        if not all(w[:max(4, len(w)-3)] in low for w in re.findall(r'[а-яёa-z]{4,}', k.lower())): look.append(f'ключевое слово «{k}» не встречается в тексте')
    if len(re.findall(r'\\section\{', main_part)) < L['min_main_sections']: bad.append('мало разделов основной части')

    # рисунки, таблицы, формулы
    for lab in re.findall(r'\\label\{([^}]+)\}', b):
        if lab.startswith(('fig', 'tab', 'app')) and not re.search(r'\\ref\{' + re.escape(lab) + r'\}', b): bad.append(f'{lab}: нет ссылки в тексте')
    for lab in re.findall(r'\\(?:eq)?ref\{([^}]+)\}', b):
        if '\\label{' + lab + '}' not in b: bad.append(f'ссылка на несуществующую метку {lab}')
    if '\\appendix' in b and not re.search(r'[Пп]риложени', tex.plain(main_part)): bad.append('на приложение нет ссылки в основном тексте')
    for k in re.findall(r'\\includegraphics(?:\[[^\]]*\])?\{([^}]+)\}', b):
        if not (a.paper / k).exists(): bad.append(f'нет рисунка {k}')
    for part in re.split(r'\\(?:sub)?section\*?\{', main_part)[1:]:
        n = len(re.findall(r'\\begin\{(?:equation|align)', part))
        if n > 5: look.append(f'раздел «{part.split("}")[0]}»: {n} формул подряд, не выкладки ли это для приложения')

    # фразы и пометки
    p = ' '.join(tex.plain(everything).split())
    for w in STOCK:
        for k in re.finditer(re.escape(w), p, re.I): look.append(f'«{w}»: …{p[max(0, k.start()-40):k.end()+40]}…')
    for k in re.finditer(r'\\TODO|TODO|FIXME|\?\?|XXX', s): bad.append('пометка в тексте: ' + ' '.join(s[max(0, k.start()-20):k.end()+40].split()))

    if a.draft:
        soft = ('пометка в тексте', 'аннотация', 'ключевых слов', 'источников', 'свежих', 'мало разделов', 'название:')
        later = [x for x in bad if x.startswith(soft)]; bad[:] = [x for x in bad if x not in later]
        print(f'ДО ПОДАЧИ: {len(later)}'); print(*('  ' + x for x in later), sep='\n')
    print(f'ОШИБКА: {len(bad)}'); print(*('  ' + x for x in bad), sep='\n')
    print(f'СМОТРИ: {len(look)}'); print(*('  ' + x for x in look), sep='\n')
    print('Не проверено скриптом: смысл, повторяемость, верность формул, правдивость ссылок, число страниц.')
    sys.exit(bool(bad))


main()

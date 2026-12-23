"""Оформление журнала: один файл правил rules.json, из него стиль LaTeX и шаблон Word.

python journal.py read    ПРИМЕР.docx rules.json     прочитать правила из присланного журналом .docx
python journal.py compare rules.json ПРИМЕР.docx     чем пример (или наш файл) отличается от правил
python journal.py make    ПАПКА_ЖУРНАЛА               journal.sty и template.docx из rules.json в этой папке
"""
import json, re, sys
from collections import Counter
from pathlib import Path
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
if __name__ == '__main__': sys.stdout.reconfigure(encoding='utf-8')

# роль: (имя стиля в Word, что это)
ROLES = dict(
    body='Normal', heading_main='Heading 1', heading1='Heading 2', heading2='Heading 3', heading_refs='Статья Заголовок списка',
    udc='Статья УДК', title_ru='Статья Название', authors_ru='Статья Авторы', affil_ru='Статья Организация',
    abstract_head_ru='Статья Аннотация заголовок', abstract_ru='Статья Аннотация', keywords_ru='Статья Ключевые слова',
    title_en='Статья Название англ', authors_en='Статья Авторы англ', affil_en='Статья Организация англ',
    abstract_head_en='Статья Abstract заголовок', abstract_en='Статья Abstract', keywords_en='Статья Key words',
    equation='Статья Формула', where='Статья Где', figure='Статья Рисунок', caption_fig='Статья Подпись рисунка',
    caption_tab='Статья Подпись таблицы', table='Статья Таблица', reference='Статья Источник',
    header_odd='Статья Колонтитул нечётный', header_even='Статья Колонтитул чётный', footer='Статья Почта', page_number='Статья Номер страницы')
ALIGN = {'left': 0, 'center': 1, 'right': 2, 'justify': 3}
KEYS = ('font', 'size', 'bold', 'italic', 'align', 'indent', 'before', 'after')
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


def chain(style):
    while style is not None: yield style; style = style.base_style


def effective(p, doc):
    """Как абзац выглядит на деле: свойства самого абзаца, затем цепочка стилей, затем умолчания документа."""
    out = {}
    dd = doc.styles.element.find(qn('w:docDefaults'))
    def first(items, default=None):
        for x in items:
            if x is not None: return x
        return default
    pfs = [p.paragraph_format] + [s.paragraph_format for s in chain(p.style)]
    dp = dd.find('.//' + qn('w:pPrDefault') + '//' + qn('w:spacing')) if dd is not None else None
    dsp = lambda k: float(dp.get(qn('w:' + k))) / 20 if dp is not None and dp.get(qn('w:' + k)) else 0
    a = first(f.alignment for f in pfs)
    out['align'] = {v: k for k, v in ALIGN.items()}.get(int(a) if a is not None else 0, '?')
    out['before'] = first((f.space_before.pt if f.space_before is not None else None for f in pfs), dsp('before'))
    out['after'] = first((f.space_after.pt if f.space_after is not None else None for f in pfs), dsp('after'))
    out['indent'] = round(first((f.first_line_indent.cm if f.first_line_indent is not None else None for f in pfs), 0), 2)
    runs = [r for r in p.runs if r.text.strip()] or p.runs
    drp = dd.find('.//' + qn('w:rPrDefault') + '/' + qn('w:rPr')) if dd is not None else None
    def dflt(tag, attr):
        e = drp.find(qn(tag)) if drp is not None else None
        return e.get(qn(attr)) if e is not None else None
    got = {k: Counter() for k in ('font', 'size', 'bold', 'italic')}
    for r in runs:
        fs = [r.font] + ([s.font for s in chain(r.style)] if r.style is not None else []) + [s.font for s in chain(p.style)]
        n = len(r.text.strip()) or 1
        got['font'][first((f.name for f in fs), dflt('w:rFonts', 'w:ascii') or 'из темы')] += n
        d = dflt('w:sz', 'w:val')
        got['size'][first((f.size.pt if f.size else None for f in fs), float(d) / 2 if d else 10)] += n
        got['bold'][bool(first((f.bold for f in fs), False))] += n
        got['italic'][bool(first((f.italic for f in fs), False))] += n
    for k, c in got.items(): out[k] = c.most_common(1)[0][0] if c else None
    return out


def roles_in(doc):
    """Найти в статье абзацы каждой роли по месту и словам. Возвращает {роль: [(абзац, свойства)]}."""
    found = {}; stage = 'start'
    def add(role, p): found.setdefault(role, []).append((p, effective(p, doc)))
    for p in doc.paragraphs:
        t = p.text.strip(); low = t.lower()
        math = p._p.find('.//' + M + 'oMath') is not None
        obj = p._p.find('.//' + qn('w:object')) is not None
        if stage != 'refs' and re.search(r'(^|\s)\(\d+\)$', p.text) and len(t) < 12 or p._p.find('.//' + M + 'oMathPara') is not None: add('equation', p); continue
        if not t:
            if p._p.find('.//' + qn('w:drawing')) is not None or obj: add('figure', p)
            continue
        if low.startswith(('удк', 'oecd')): add('udc', p); stage = 'title_ru'; continue
        if low.rstrip('.') == 'аннотация': add('abstract_head_ru', p); stage = 'abstract_ru'; continue
        if low.startswith('ключевые слова'): add('keywords_ru', p); stage = 'title_en'; continue
        if low == 'abstract': add('abstract_head_en', p); stage = 'abstract_en'; continue
        if low.startswith(('key words', 'keywords')): add('keywords_en', p); stage = 'body'; continue
        if stage in ('title_ru', 'title_en'):
            add(stage, p); stage = stage.replace('title', 'authors'); continue
        if stage.startswith('authors'): add(stage, p); stage = stage.replace('authors', 'affil'); continue
        if stage.startswith(('affil', 'abstract')): add(stage, p); continue
        if low in ('введение', 'заключение'): add('heading_main' if low == 'введение' else 'heading1', p); stage = 'body'; continue
        if low in ('список использованных источников', 'references', 'список литературы') and effective(p, doc)['bold']: add('heading_refs', p); stage = 'refs'; continue
        if stage == 'refs': add('reference', p); continue
        if re.match(r'(рисунок|рис\.|figure)\s*\d+\s*[—–.-]', low): add('caption_fig', p); continue
        if re.match(r'(таблица|table)\s*\d+\s*[—–.-]', low): add('caption_tab', p); continue
        if low.startswith('где ') and len(found.get('equation', [])): add('where', p); continue
        e = effective(p, doc)
        if (p.style.name.lower().startswith(('heading', 'заголовок')) or (e['bold'] and len(t) < 120)) and stage == 'body':
            deep = re.match(r'\d+\.\d', t) or re.search(r'(второго|третьего) уровня', low)
            add('heading2' if deep else 'heading1', p); continue
        if stage == 'body' and len(t) > 60: add('body', p)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    if p.text.strip(): add('table', p)
    s = doc.sections[0]
    for role, parts in (('header_odd', [s.header, s.first_page_header]), ('header_even', [s.even_page_header])):
        for part in parts:
            for p in part.paragraphs:
                if p.text.strip(): add(role, p)
    for p in s.first_page_footer.paragraphs:
        if '@' in p.text: add('footer', p)
    return found


def summarize(items):
    out, mixed = {}, []
    for k in KEYS:
        c = Counter(e[k] for _, e in items)
        out[k] = c.most_common(1)[0][0]
        if len(c) > 1: mixed.append(k)
    return out, mixed


def page_of(doc):
    s = doc.sections[0]; r = lambda x: round(x.cm, 2)
    return dict(width=r(s.page_width), height=r(s.page_height), left=r(s.left_margin), right=r(s.right_margin), top=r(s.top_margin),
                bottom=r(s.bottom_margin), header=r(s.header_distance), footer=r(s.footer_distance))


def read(src, dst):
    if dst.exists(): sys.exit(f'{dst} уже есть, не перезаписываю')
    doc = Document(src); found = roles_in(doc); roles, notes = {}, []
    for role in ROLES:
        if role not in found: notes.append(f'{role} ({ROLES[role]}): в примере не найдено'); continue
        roles[role], mixed = summarize(found[role])
        if mixed: notes.append(f'{role}: в примере по-разному – {", ".join(mixed)}; взято самое частое')
    dash = Counter(m[1] for r in ('caption_fig', 'caption_tab') for p, _ in found.get(r, []) if (m := re.match(r'\D+\d+\s*([—–.-])', p.text)))
    rules = dict(name=dst.parent.name, source=src.name, page=page_of(doc), roles=roles,
                 text=dict(caption_dash=dash.most_common(1)[0][0] if dash else '–', header_odd='', cite='[1], [3]-[5]'), limits={},
                 not_determined=notes + ['limits: объём, число слов и источников берутся из текста требований', 'text.header_odd: проверить', 'text.cite: проверить вид ссылок'])
    dst.write_text(json.dumps(rules, ensure_ascii=False, indent=1), 'utf-8')
    print('Правила:', dst, '\nНе определено или требует решения:'); [print(' -', n) for n in rules['not_determined']]


def compare(rules, src):
    doc = Document(src); found = roles_in(doc); n = 0
    pg = page_of(doc)
    for k, v in rules['page'].items():
        if abs(pg[k] - v) > 0.03: print(f'страница, {k}: по правилам {v}, в файле {pg[k]}'); n += 1
    for role, want in rules['roles'].items():
        if role not in found:
            if role != 'page_number': print(f'{role}: в файле не найдено')
            continue
        for k in KEYS:
            if k not in want: continue
            bad = Counter(e[k] for _, e in found[role] if e[k] is not None and (abs(e[k] - want[k]) > 0.06 if isinstance(want[k], (int, float)) and not isinstance(want[k], bool) else e[k] != want[k]))
            if bad: n += 1; print(f'{role}, {k}: по правилам {want[k]}, в файле {dict(bad)} (абзацев {sum(bad.values())} из {len(found[role])})')
    print('Проверено ролей:', sum(r in found for r in rules['roles']), 'из', len(rules['roles']), '| расхождений:', n)


def set_style(st, r):
    f = st.font; f.name = r['font']; f.size = Pt(r['size']); f.bold = r['bold']; f.italic = r['italic']; f.color.rgb = RGBColor(0, 0, 0)
    rf = st.element.get_or_add_rPr().get_or_add_rFonts()
    for k in list(rf.attrib):
        if 'Theme' in k: del rf.attrib[k]
    for k in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'): rf.set(qn(k), r['font'])
    p = st.paragraph_format
    p.alignment = ALIGN[r['align']]; p.first_line_indent = Cm(r['indent']); p.left_indent = Cm(0)
    p.space_before, p.space_after, p.line_spacing = Pt(r['before']), Pt(r['after']), r.get('line', 1.0)
    p.keep_with_next = bool(r.get('keep_next')); p.widow_control = True


def apply_styles(doc, rules):
    """Завести в документе стили статьи и настроить страницу."""
    names = {s.name for s in doc.styles}
    for role, name in ROLES.items():
        st = doc.styles[name] if name in names else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if name.startswith('Статья'): st.base_style = doc.styles['Normal']; st.quick_style = True
        set_style(st, rules['roles'][role])
    s, g = doc.sections[0], rules['page']
    s.page_width, s.page_height, s.left_margin, s.right_margin = Cm(g['width']), Cm(g['height']), Cm(g['left']), Cm(g['right'])
    s.top_margin, s.bottom_margin, s.header_distance, s.footer_distance = Cm(g['top']), Cm(g['bottom']), Cm(g['header']), Cm(g['footer'])
    st = doc.settings.element
    if st.find(qn('w:autoHyphenation')) is None: h = OxmlElement('w:autoHyphenation'); h.set(qn('w:val'), '0'); st.append(h)


def template(rules, dst):
    doc = Document(); apply_styles(doc, rules)
    for role, name in ROLES.items(): doc.add_paragraph(f'{name}: образец', style=name)
    doc.save(dst)


def sty(rules):
    R, g, T = rules['roles'], rules['page'], rules['text']
    fs = lambda r: rf'\fontsize{{{R[r]["size"]:g}}}{{{R[r]["size"]*1.2:g}}}\selectfont' + (r'\bfseries' if R[r]['bold'] else r'\mdseries') + (r'\itshape{}' if R[r]['italic'] else r'\upshape{}')
    al = {'center': r'\centering', 'left': r'\raggedright', 'right': r'\raggedleft', 'justify': ''}
    def block(role, body):
        r = R[role]
        return rf'{{\addvspace{{{r["before"]:g}pt}}\setlength\parindent{{{r["indent"]:g}cm}}{al[r["align"]]}{fs(role)}{body}\par}}\nobreak\addvspace{{{r["after"]:g}pt}}'
    hl = {**al, 'left': r'\filright', 'center': r'\filcenter'}  # raggedright стёр бы отступ заголовка
    def head(cmd, role):
        r = R[role]; return rf'\titleformat{{\{cmd}}}{{{hl[r["align"]]}{fs(role)}}}{{\the{cmd}}}{{0.5em}}{{}}' + '\n' + rf'\titlespacing*{{\{cmd}}}{{{r["indent"]:g}cm}}{{{r["before"]:g}pt}}{{{r["after"]:g}pt}}'
    hm = R['heading_main']
    lang = lambda s, S, ab, kw: '\n'.join([block('title_'+s, rf'\Title{S}'), block('authors_'+s, rf'\Authors{S}'), block('affil_'+s, rf'\Affil{S}'),
        block('abstract_head_'+s, ab), block('abstract_'+s, rf'\Abstract{S}'), block('keywords_'+s, rf'{{\bfseries {kw}}}\Keywords{S}')])
    return rf'''% Создан journal.py из rules.json журнала «{rules["name"]}». Руками не править: править rules.json и пересобрать.
\NeedsTeXFormat{{LaTeX2e}}
\ProvidesPackage{{journal}}
\RequirePackage[paperwidth={g["width"]:g}cm,paperheight={g["height"]:g}cm,left={g["left"]:g}cm,right={g["right"]:g}cm,top={g["top"]:g}cm,bottom={g["bottom"]:g}cm]{{geometry}}
\RequirePackage{{iftex}}
\ifPDFTeX
\RequirePackage[T2A]{{fontenc}}
\RequirePackage[utf8]{{inputenc}}
\RequirePackage[english,russian]{{babel}}
\RequirePackage{{tempora}}% Times с кириллицей
\RequirePackage{{amsmath,newtxmath}}
\else% XeLaTeX, Tectonic
\renewcommand\rmdefault{{ntxtlf}}% цифры в формулах тоже Times
\RequirePackage{{amsmath,newtxmath}}
\RequirePackage[no-math]{{fontspec}}
\RequirePackage[english,russian]{{babel}}
\IfFontExistsTF{{{R["body"]["font"]}}}{{\setmainfont{{{R["body"]["font"]}}}}}{{\setmainfont{{Tempora}}}}
\fi
\RequirePackage{{graphicx,indentfirst,titlesec,fancyhdr,caption,tabularx,etoolbox}}
\RequirePackage{{cite}}
\RequirePackage[hidelinks]{{hyperref}}
% число с номером строки в numbers.csv: печатается только число
\providecommand{{\val}}[2]{{#2}}
\providecommand{{\TODO}}[1]{{\textbf{{[TODO: #1]}}}}% пробел в тексте виден в обеих сборках
\newcommand\journalapp{{}}
\setlength\parindent{{{R["body"]["indent"]:g}cm}}\setlength\parskip{{0pt}}\linespread{{1}}
\hyphenpenalty=10000\exhyphenpenalty=10000\emergencystretch=3em\sloppy% журнал просит без переносов
\widowpenalty=10000\clubpenalty=10000
{head("section", "heading1").replace(chr(92) + 'thesection', chr(92) + 'journalapp' + chr(92) + 'thesection')}
{head("subsection", "heading2")}
\titleformat{{name=\section,numberless}}{{{hl[hm["align"]]}{fs("heading1")}}}{{}}{{0pt}}{{}}
\titlespacing*{{name=\section,numberless}}{{{hm["indent"]:g}cm}}{{{R["heading1"]["before"]:g}pt}}{{{R["heading1"]["after"]:g}pt}}
% ссылки вида {T["cite"]}
\def\citeleft{{}}\def\citeright{{}}\def\citeform#1{{[#1]}}\def\citedash{{-}}\def\citepunct{{, }}
\DeclareCaptionLabelSeparator{{journal}}{{ {T["caption_dash"]} }}
\captionsetup{{labelsep=journal,font=normalsize}}
\captionsetup[figure]{{name=Рисунок,justification=centering,position=bottom,aboveskip=6pt,belowskip=0pt}}
\captionsetup[table]{{name=Таблица,justification=raggedright,singlelinecheck=false,position=top,skip=3pt}}
\AtBeginEnvironment{{tabular}}{{{fs("table")}}}\AtBeginEnvironment{{tabular*}}{{{fs("table")}}}\AtBeginEnvironment{{tabularx}}{{{fs("table")}}}
\setlength\intextsep{{{R["figure"]["before"]:g}pt}}\setlength\textfloatsep{{{R["figure"]["before"]:g}pt}}
\AtBeginDocument{{\setlength\abovedisplayskip{{{R["equation"]["before"]:g}pt}}\setlength\belowdisplayskip{{{R["equation"]["after"]:g}pt}}\setlength\abovedisplayshortskip{{{R["equation"]["before"]:g}pt}}\setlength\belowdisplayshortskip{{{R["equation"]["after"]:g}pt}}}}
\fancyhf{{}}\renewcommand\headrulewidth{{0pt}}\setlength\headheight{{28pt}}
\setlength\headsep{{\dimexpr {g["top"]:g}cm-{g["header"]:g}cm-14pt\relax}}\setlength\footskip{{\dimexpr {g["bottom"]:g}cm-{g["footer"]:g}cm\relax}}
\fancyhead[CO]{{{fs("header_odd")} {T["header_odd"]}}}
\fancyhead[CE]{{{fs("header_even")} \HeadAuthors\ \TitleRu}}
\fancyfoot[C]{{{fs("page_number")}\thepage}}
\fancypagestyle{{first}}{{\fancyfoot[L]{{{fs("footer")}*E-mail: \Email}}}}
\pagestyle{{fancy}}
\newcommand\FrontMatter{{\thispagestyle{{first}}
{{\noindent{fs("udc")}УДК \UDK\par\noindent OECD \OECD\par}}
{lang("ru", "Ru", "Аннотация", "Ключевые слова: ")}
\begingroup\selectlanguage{{english}}
{lang("en", "En", "Abstract", "Key words: ")}
\endgroup}}% соседние интервалы не складываются, берётся больший, как в Word
% списки источников: один и тот же порядок на двух языках
\newcommand\journalbib[1]{{\par{block("heading_refs", "#1")}\list{{\arabic{{enumiv}}.}}{{\usecounter{{enumiv}}\setlength\leftmargin{{0pt}}\setlength\itemindent{{{R["reference"]["indent"]:g}cm}}\setlength\labelwidth{{0pt}}\setlength\labelsep{{0.4em}}\setlength\itemsep{{0pt}}\setlength\parsep{{0pt}}\setlength\topsep{{0pt}}\setlength\partopsep{{0pt}}\let\makelabel\journallabel}}}}
\newcommand\journallabel[1]{{\hspace\labelsep#1}}
\renewenvironment{{thebibliography}}[1]{{\journalbib{{Список использованных источников}}}}{{\endlist}}
\newcommand\EnglishReferences[1]{{\begingroup\renewenvironment{{thebibliography}}[1]{{\journalbib{{References}}}}{{\endlist}}\def\bibitem##1{{\item}}\input{{#1}}\endgroup}}
\let\oldappendix\appendix
\renewcommand\appendix{{\oldappendix\renewcommand\thesection{{\Asbuk{{section}}}}\renewcommand\journalapp{{Приложение~}}}}
\endinput
'''


def load(path):
    r = json.loads(Path(path).read_text('utf-8')); miss = [x for x in ROLES if x not in r['roles']]
    if miss: sys.exit(f'в {path} нет ролей: {", ".join(miss)}')
    # значения попадают в .sty, поэтому команд TeX в них быть не должно
    for x in [v['font'] for v in r['roles'].values()]:
        if not re.fullmatch(r'[\w .-]{1,64}', x): sys.exit(f'в {path} недопустимое имя шрифта: {x!r}')
    for x in [r['name'], *(v for v in r['text'].values() if isinstance(v, str))]:
        if re.search(r'[\\{}%#$&^_~\n\r]', x): sys.exit(f'в {path} недопустимые знаки: {x!r}')
    return r


def make(folder):
    r = load(folder / 'rules.json')
    (folder / 'journal.sty').write_text(sty(r), 'utf-8', newline='\n'); template(r, folder / 'template.docx')
    print('Готово:', folder / 'journal.sty', 'и template.docx')


if __name__ == '__main__':
    c, *x = sys.argv[1:] or sys.exit(__doc__)
    if c == 'read': read(Path(x[0]), Path(x[1]))
    elif c == 'compare': compare(load(x[0]), Path(x[1]))
    elif c == 'make': make(Path(x[0]))
    else: sys.exit(__doc__)

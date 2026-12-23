"""Статья из LaTeX в Word по правилам журнала.

python build_docx.py ПАПКА_СТАТЬИ --journal ПАПКА_ЖУРНАЛА [--out файл.docx] [--pdf]

Оформление задают стили Word из rules.json журнала (см. journal.py), прямого форматирования нет.
Формулы остаются формулами Word (OMML), номера, подписи и ссылки расставляет скрипт.
Для --pdf нужен установленный Word.
"""
import argparse, copy, json, os, re, subprocess, sys, tempfile
from pathlib import Path
import pypandoc
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
sys.path.insert(0, str(Path(__file__).parent))
import tex, journal
from journal import ROLES

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


def cite_text(nums):
    """[1], [3]-[5] – вид ссылок, принятый в журнале."""
    nums, out, i = sorted(nums), [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j+1] == nums[j] + 1: j += 1
        out += [f'[{nums[i]}]-[{nums[j]}]'] if j - i >= 2 else [f'[{n}]' for n in nums[i:j+1]]
        i = j + 1
    return ', '.join(out)


def prepare(src, folder, T):
    """LaTeX → упрощённый LaTeX для pandoc с готовыми номерами и метками @@…@@."""
    s = tex.unwrap_vals(tex.body(src))
    s = re.sub(r'\\begin\{thebibliography\}.*?\\end\{thebibliography\}', '', s, flags=re.S)
    labels, n = {}, dict(eq=0, fig=0, tab=0, sec=0, sub=0, app=0)
    order = tex.cites(s)
    appendix = s.find(r'\appendix')

    def equation(m):
        inner, lab = m[2], re.search(r'\\label\{([^}]+)\}', m[2])
        if m[1] == 'align' and len(re.findall(r'\\label', inner)) > 1:
            sys.exit('align с несколькими номерами: раздели на отдельные equation')
        inner = re.sub(r'\\label\{[^}]+\}', '', inner).strip()
        if m[1] == 'align': inner = r'\begin{aligned}' + inner + r'\end{aligned}'
        mark = ''
        if lab: n['eq'] += 1; labels[lab[1]] = str(n['eq']); mark = f'@@EQ{n["eq"]}@@\n\n'
        return f'\n\n{mark}$${inner}$$\n\n'

    def floating(m):
        kind = 'fig' if m[1] == 'figure' else 'tab'
        n[kind] += 1
        inner = m[2]
        if (lab := re.search(r'\\label\{([^}]+)\}', inner)): labels[lab[1]] = str(n[kind])
        c = inner.find(r'\caption')
        cap = tex.group(inner, inner.index('{', c))[0] if c >= 0 else sys.exit(f'нет подписи: {m[2][:60]}')
        if kind == 'fig':
            pics = []
            for g in re.finditer(r'\\includegraphics(\[[^]]*\])?\{([^}]+)\}', inner):
                p = Path(g[2])
                if p.suffix.lower() not in ('.png', '.jpg', '.jpeg', '.emf'): p = p.with_suffix('.png')
                if not tex.inside(folder, p).exists(): sys.exit(f'нет рисунка {folder / p} (для Word нужен PNG)')
                w = re.search(r'width=([\d.]*)\\(?:text|line)width', g[1] or '')
                cm = 16 * float(w[1] or 1) if w else 12
                pics.append(f'@@PIC@@\\includegraphics[width={cm:.1f}cm]{{{p.as_posix()}}}')
            return '\n\n' + '\n\n'.join(pics) + f'\n\n@@CAPF@@Рисунок~{n["fig"]} {T["caption_dash"]} {cap}\n\n'
        t = re.search(r'\\begin\{tabular\*?\}.*?\\end\{tabular\*?\}', inner, re.S)
        if not t: sys.exit('в table нет tabular')
        return f'\n\n@@CAPT@@Таблица~{n["tab"]} {T["caption_dash"]} {cap}\n\n{t[0]}\n\n@@AFTERTABLE@@\n\n'

    def heading(m):
        if appendix >= 0 and m.start() > heading.app:
            if m[1] == 'section': n['app'] += 1; num = 'Приложение ' + 'АБВГДЕЖИК'[n['app']-1]
            else: num = ''
        elif m[2]: num = ''
        elif m[1] == 'section': n['sec'] += 1; n['sub'] = 0; num = str(n['sec'])
        else: n['sub'] += 1; num = f'{n["sec"]}.{n["sub"]}'
        title, end = tex.group(m.string, m.end() - 1)
        return m[1], num, title, end

    # номера формул, рисунков и таблиц идут в порядке текста
    s = re.sub(r'\\begin\{(equation|align)\}(.*?)\\end\{\1\}', equation, s, flags=re.S)
    s = re.sub(r'\\begin\{(figure|table)\*?\}(?:\[[^]]*\])?(.*?)\\end\{\1\*?\}', floating, s, flags=re.S)
    heading.app = s.find(r'\appendix')
    out, pos = '', 0
    for m in re.finditer(r'\\(section|subsection)(\*?)\{', s):
        kind, num, title, end = heading(m)
        if (lab := re.match(r'\s*\\label\{([^}]+)\}', s[end:])):
            labels[lab[1]] = num.replace('Приложение ', ''); end += lab.end()
        out += s[pos:m.start()] + f'\n\n\\{kind}{{{num + " " if num else ""}{title}}}\n\n'; pos = end
    s = (out + s[pos:]).replace(r'\appendix', '')

    def ref(m):
        if m[2] not in labels: sys.exit(f'ссылка на неизвестную метку {m[2]}')
        return f'({labels[m[2]]})' if m[1] == 'eqref' else labels[m[2]]
    s = re.sub(r'\\(ref|eqref)\{([^}]+)\}', ref, s)
    s = re.sub(r'\\cite\{([^}]+)\}', lambda m: cite_text([order.index(k.strip()) + 1 for k in m[1].split(',')]), s)
    return s, order


def number_equation(p, num):
    """Номер справа средствами самой формулы Word: eqArr с maxDist и разделителем #."""
    om = p._p.find('.//' + M + 'oMath')
    def el(name, **attr):
        e = om.makeelement(M + name, {M + k: v for k, v in attr.items()}); return e
    arr, pr, e = el('eqArr'), el('eqArrPr'), el('e')
    pr.append(el('maxDist', val='1')); arr.append(pr)
    for child in list(om): e.append(child)
    r, t = el('r'), el('t'); t.text = f'#({num})'; r.append(t); e.append(r)
    arr.append(e); om.append(arr)


def field(p, code):
    for typ, txt in (('begin', None), (None, code), ('end', None)):
        r = p.add_run()
        if typ: e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), typ)
        else: e = OxmlElement('w:instrText'); e.text = txt
        r._r.append(e)


def strip_mark(p, mark):
    left = mark
    for r in p.runs:
        if not left: break
        t = r.text
        k = 0
        while k < min(len(t), len(left)) and t[k] == left[k]: k += 1
        if k: r.text = t[k:]; left = left[k:]


def add_inline(p, s):
    """Верхний индекс и текст: больше в сведениях об авторах ничего не нужно."""
    for i, part in enumerate(re.split(r'\\textsuperscript\{([^}]*)\}', s.replace('~', '\u00a0').replace(r'\%', '%'))):
        if part: r = p.add_run(part); r.font.superscript = bool(i % 2)


def main():
    a = argparse.ArgumentParser(); a.add_argument('folder', type=Path); a.add_argument('--journal', type=Path, required=True)
    a.add_argument('--out', type=Path); a.add_argument('--pdf', action='store_true'); a = a.parse_args()
    folder = a.folder.resolve(); rules = journal.load(a.journal / 'rules.json'); T = rules['text']
    src = tex.show_todo(tex.flatten(folder / 'main.tex')); meta = tex.macros(src)
    s, order = prepare(src, folder, T)
    refs = tex.bibitems((folder / 'refs.tex').read_text('utf-8')); en = folder / 'refs_en.tex'
    refs_en = tex.bibitems(en.read_text('utf-8')) if en.exists() else {}
    if (miss := [k for k in order if k not in refs]): sys.exit(f'нет в refs.tex: {miss}')
    out = (a.out or folder / 'build' / 'paper.docx').resolve(); out.parent.mkdir(parents=True, exist_ok=True)
    if (bad := re.search(r'\\(input|include|subfile|import|lstinputlisting|verbatiminput|InputIfFileExists)\b', s)): sys.exit(f'команда читает файл с диска, для Word не поддержана: {bad[0]}')
    for g in re.finditer(r'\\includegraphics\*?\s*(?:\[[^]]*\])?\s*\{([^}]*)\}', s): tex.inside(folder, g[1])
    pypandoc.convert_text(s, 'docx', format='latex', outputfile=str(out), extra_args=[f'--resource-path={folder}'])
    d = Document(out); body = d.element.body; first = body[0]; journal.apply_styles(d, rules)
    def role(p, name): p.style = d.styles[ROLES[name]]

    num = None
    for p in list(d.paragraphs):
        t, name = p.text, p.style.name
        if (m := re.fullmatch(r'@@EQ(\d+)@@', t.strip())): num = m[1]; body.remove(p._p); continue
        for mark, r in (('@@PIC@@', 'figure'), ('@@CAPF@@', 'caption_fig'), ('@@CAPT@@', 'caption_tab'), ('@@AFTERTABLE@@', 'body')):
            if t.startswith(mark): strip_mark(p, mark); role(p, r); break
        else:
            if p._p.find('.//' + M + 'oMathPara') is not None:
                if num: number_equation(p, num); num = None
                role(p, 'equation')
            elif name.startswith('Heading'): role(p, 'heading_main' if t == 'Введение' else 'heading2' if name == 'Heading 2' else 'heading1')
            else: role(p, 'where' if t.startswith('где ') else 'body')
    for table in d.tables:
        table.alignment = 1
        tp = table._tbl.tblPr
        for tag in ('w:tblBorders', 'w:tblW'):
            if (e := tp.find(qn(tag))) is not None: tp.remove(e)
        def place(e, before):  # Word требует порядка элементов внутри tblPr
            nxt = next((x for x in tp if x.tag in {qn('w:' + k) for k in before}), None)
            tp.append(e) if nxt is None else nxt.addprevious(e)
        sec = d.sections[0]; width = round((sec.page_width - sec.left_margin - sec.right_margin) / 635)
        w = OxmlElement('w:tblW'); w.set(qn('w:w'), str(width)); w.set(qn('w:type'), 'dxa')  # ширина таблицы = ширина текста
        place(w, ('jc', 'tblCellSpacing', 'tblInd', 'tblLayout', 'tblCellMar', 'tblLook'))
        b = OxmlElement('w:tblBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            e = OxmlElement('w:' + side)
            for k, x in (('val', 'single'), ('sz', '4'), ('space', '0'), ('color', '000000')): e.set(qn('w:' + k), x)
            b.append(e)
        place(b, ('shd', 'tblLayout', 'tblCellMar', 'tblLook'))
        for row in table.rows:
            for c in row.cells:
                for p in c.paragraphs: role(p, 'table')

    def put(name, text, bold_head=''):
        p = d.add_paragraph(style=ROLES[name])
        if bold_head: p.add_run(bold_head).bold = True
        add_inline(p, text); first.addprevious(p._p)
    put('udc', f'УДК {meta["UDK"]}'); put('udc', f'OECD {meta["OECD"]}')
    for l, L, ab, kw in (('_ru', 'Ru', 'Аннотация', 'Ключевые слова: '), ('_en', 'En', 'Abstract', 'Key words: ')):
        put('title' + l, meta['Title' + L]); put('authors' + l, meta['Authors' + L])
        for line in meta['Affil' + L].split(r'\\'): put('affil' + l, line.strip())
        put('abstract_head' + l, ab); put('abstract' + l, meta['Abstract' + L]); put('keywords' + l, meta['Keywords' + L], kw)
    for title, items in (('Список использованных источников', refs), ('References', refs_en)):
        if not items: continue
        d.add_paragraph(title, style=ROLES['heading_refs'])
        for i, k in enumerate(order, 1):
            if k not in items: sys.exit(f'нет {k} в списке «{title}»')
            add_inline(d.add_paragraph(style=ROLES['reference']), f'{i}. {items[k]}')

    sc = d.sections[0]; d.settings.odd_and_even_pages_header_footer = True; sc.different_first_page_header_footer = True
    names = meta['HeadAuthors']
    for h, text, r in ((sc.header, T['header_odd'], 'header_odd'), (sc.first_page_header, T['header_odd'], 'header_odd'), (sc.even_page_header, f'{names} {meta["TitleRu"]}', 'header_even')):
        p = h.paragraphs[0]; p.add_run(text); role(p, r)
    p = sc.first_page_footer.paragraphs[0]; p.add_run('*E-mail: ' + meta['Email']); role(p, 'footer')
    for p in (sc.footer.paragraphs[0], sc.even_page_footer.paragraphs[0], sc.first_page_footer.add_paragraph()):
        field(p, 'PAGE'); role(p, 'page_number')
    if '@@' in '\n'.join(p.text for p in d.paragraphs): sys.exit('в тексте осталась служебная метка @@')
    d.core_properties.title = meta['TitleRu']; d.core_properties.author = names
    d.save(out); print('Word:', out)
    if a.pdf:
        pdf = out.with_suffix('.pdf')  # пути идут через окружение, а не в текст команды
        cmd = "$ErrorActionPreference='Stop'; $w=New-Object -ComObject Word.Application; $w.Visible=$false; try { $x=$w.Documents.Open($env:DOCX_IN,$false,$true); $x.ExportAsFixedFormat($env:PDF_OUT,17); 'Страниц: '+$x.ComputeStatistics(2); $x.Close(0) } finally { $w.Quit() }"
        subprocess.run(['powershell', '-NoProfile', '-Command', '[Console]::OutputEncoding=[Text.Encoding]::UTF8; ' + cmd], check=True, env={**os.environ, 'DOCX_IN': str(out), 'PDF_OUT': str(pdf)}); print('PDF:', pdf)


if __name__ == '__main__': sys.stdout.reconfigure(encoding='utf-8'); main()

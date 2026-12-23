"""Общее для сборки и проверки: чтение статьи из LaTeX в простые части."""
import re, sys
from pathlib import Path


def strip_comments(s):
    return re.sub(r'(?<!\\)%.*', '', s)


def inside(root, name):
    """Путь внутри папки статьи: чужой .tex не должен вставить в документ файл с диска."""
    p = (Path(root) / name).resolve()
    if not p.is_relative_to(Path(root).resolve()): sys.exit(f'файл вне папки статьи: {name}')
    return p


def flatten(path, root=None):
    path = Path(path); root = (root or path.parent).resolve()
    s = strip_comments(path.read_text('utf-8'))
    def sub(m):
        p = inside(root, m[1])
        if not p.suffix: p = p.with_suffix('.tex')
        if p.suffix != '.tex': sys.exit(f'\\input берёт только .tex: {m[1]}')
        if not p.exists(): sys.exit(f'нет файла {p}')
        return flatten(p, root)
    return re.sub(r'\\input\{([^}]+)\}', sub, s)


def group(s, i):
    """Содержимое {...}, начиная с открывающей скобки в позиции i, и позиция после неё."""
    assert s[i] == '{', s[i:i+40]
    depth = 0
    for j in range(i, len(s)):
        if s[j] in '{}' and (j == 0 or s[j-1] != '\\'):
            depth += 1 if s[j] == '{' else -1
            if depth == 0: return s[i+1:j], j + 1
    sys.exit('не закрыта скобка: ' + s[i:i+80])


def macros(s):
    out = {}
    for m in re.finditer(r'\\newcommand\{\\(\w+)\}(\[\d\])?', s):
        if m[2]: continue
        out[m[1]] = group(s, m.end())[0].strip()
    return out


def vals(s):
    out = []
    for m in re.finditer(r'\\val\{([^}]*)\}', s):
        out.append((m[1], group(s, m.end())[0]))
    return out


def unwrap_vals(s):
    while (m := re.search(r'\\val\{[^}]*\}', s)):
        body, end = group(s, m.end())
        s = s[:m.start()] + body + s[end:]
    return s


def show_todo(s):
    """\\TODO{чего нет} -> [TODO: чего нет]: пометка не должна пропасть из Word."""
    while (m := re.search(r'\\TODO(?=\{)', s)):
        body, end = group(s, m.end()); s = s[:m.start()] + '[TODO: ' + body + ']' + s[end:]
    return s


def bibitems(s):
    m = re.search(r'\\begin\{thebibliography\}\{[^}]*\}(.*?)\\end\{thebibliography\}', s, re.S)
    if not m: return {}
    parts = re.split(r'\\bibitem\{([^}]+)\}', m[1])[1:]
    return {k.strip(): ' '.join(v.split()) for k, v in zip(parts[::2], parts[1::2])}


def cites(s):
    seen = []
    for m in re.finditer(r'\\cite\{([^}]+)\}', s):
        for k in m[1].split(','):
            if k.strip() not in seen: seen.append(k.strip())
    return seen


def body(s):
    return s.split(r'\begin{document}', 1)[1].split(r'\end{document}')[0]


def plain(s):
    """Текст без команд, для подсчёта слов и поиска."""
    s = unwrap_vals(s)
    s = re.sub(r'\\begin\{(equation|align|table|figure|thebibliography)\*?\}.*?\\end\{\1\*?\}', ' ', s, flags=re.S)
    s = re.sub(r'\$[^$]*\$', ' ', s)
    s = re.sub(r'\\(cite|ref|eqref|label|textsuperscript)\{[^}]*\}', '', s)
    s = s.replace('~', ' ').replace(r'\%', '%').replace(r'\,', ' ')
    s = re.sub(r'\\[a-zA-Z]+\*?', ' ', s)
    return re.sub(r'[{}]', '', s)

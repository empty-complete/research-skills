"""Замок скиллов: какая версия принята и из каких версий источников взяты практики.
python skills_lock.py check             что изменилось после последнего «да»
python skills_lock.py accept "причина"  зафиксировать; только после «да» автора"""
import datetime, hashlib, json, sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
HERE = Path(__file__).parent; LOCK = HERE / 'skills.lock.json'
SKIP = {'lessons.md', 'local.md'}  # наблюдения и местные настройки – не правила


def now(skills):
    return {s: {p.relative_to(HERE / s).as_posix(): hashlib.sha256(p.read_bytes().replace(b'\r\n', b'\n')).hexdigest()[:16]
                for p in sorted((HERE / s).rglob('*')) if p.is_file() and p.name not in SKIP and '__pycache__' not in p.parts} for s in skills}


def main():
    lock = json.loads(LOCK.read_text('utf-8')); cur = now(lock['skills']); changed = []
    for s, files in cur.items():
        old = lock['skills'][s].get('files', {})
        d = [('нет в замке', f) for f in files.keys() - old.keys()] + [('удалён', f) for f in old.keys() - files.keys()] + [('изменён', f) for f in files.keys() & old.keys() if files[f] != old[f]]
        if d: changed.append(s); print(s, 'версия', lock['skills'][s].get('version', 0)); [print('  ', *x) for x in sorted(d)]
    if sys.argv[1:2] == ['accept'] and len(sys.argv) > 2:
        for s in changed:
            e = lock['skills'][s]; e['version'] = e.get('version', 0) + 1; e['accepted'] = str(datetime.date.today()); e['why'] = sys.argv[2]; e['files'] = cur[s]
        LOCK.write_text(json.dumps(lock, ensure_ascii=False, indent=1) + '\n', 'utf-8', newline='\n'); print('Зафиксировано:', ', '.join(changed) or 'изменений нет')
    elif sys.argv[1:] == ['check']: print('Всё совпадает с замком.' if not changed else 'Есть непринятые изменения.'); sys.exit(bool(changed))
    else: sys.exit(__doc__)


main()

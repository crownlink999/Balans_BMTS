"""Поднимает версию и время обновления в шапке сайта (APP_BUILD в index.html).
Запускается при каждой сборке данных (build_data.py) и перед каждым пушем кода."""
import datetime
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
INDEX = os.path.join(ROOT, 'index.html')


def now_local():
    try:
        from zoneinfo import ZoneInfo
        return datetime.datetime.now(ZoneInfo('Asia/Aqtau'))
    except Exception:
        return datetime.datetime.utcnow() + datetime.timedelta(hours=5)


def bump(path=INDEX):
    t = open(path, encoding='utf-8').read()
    m = re.search(r"var APP_BUILD=\{v:'(\d+)',t:'[^']*'\};", t)
    if not m:
        print('bump_version: APP_BUILD не найден в index.html')
        return None
    v = int(m.group(1)) + 1
    stamp = now_local().strftime('%d.%m.%Y %H:%M')
    t = t[:m.start()] + "var APP_BUILD={v:'%d',t:'%s'};" % (v, stamp) + t[m.end():]
    open(path, 'w', encoding='utf-8').write(t)
    print('версия сайта: v%d, обновлено %s' % (v, stamp))
    return v


if __name__ == '__main__':
    bump(sys.argv[1] if len(sys.argv) > 1 else INDEX)

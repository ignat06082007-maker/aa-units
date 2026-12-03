"""Anime Crusaders X — портреты юнитов из снимков внутриигровой вики (wiki_shots/walk/rRRcC/page.png).
Портрет в рамке редкости на странице юнита: x 101–253, y 12–164 → 96×96 webp в web/acx/img/<slug>.webp.
Имя юнита — как в импорте (data_acx/wiki_raw.json + wiki_names_fix.json). Запуск: python -I tools/acx_portraits.py"""
import json, os, re, sys
import cv2
sys.stdout.reconfigure(encoding='utf-8')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WALK = os.path.join(ROOT, 'wiki_shots', 'walk')
OUT = os.path.join(ROOT, 'web', 'acx', 'img')
SIZE = 96


def slug(name):
    s = re.sub(r'[^a-z0-9]+', '-', name.lower().replace('é', 'e')).strip('-')
    return s or 'unit'


def main():
    raw = json.load(open(os.path.join(ROOT, 'data_acx', 'wiki_raw.json'), encoding='utf-8'))
    fix_p = os.path.join(ROOT, 'data_acx', 'wiki_names_fix.json')
    fix = json.load(open(fix_p, encoding='utf-8')) if os.path.exists(fix_p) else {}
    os.makedirs(OUT, exist_ok=True)
    out, used = {}, set()
    for w in raw:
        name = fix.get(w['src'], w['name']).strip()
        p = os.path.join(WALK, w['src'], 'page.png')
        if not name or name in out or not os.path.exists(p): continue
        img = cv2.imread(p)[12:164, 101:253]
        img = cv2.resize(img, (SIZE, SIZE), interpolation=cv2.INTER_AREA)
        s = slug(name); k = 2
        while s in used: s = f'{slug(name)}-{k}'; k += 1
        used.add(s)
        cv2.imwrite(os.path.join(OUT, s + '.webp'), img, [cv2.IMWRITE_WEBP_QUALITY, 80])
        out[name] = f'img/{s}.webp'
    json.dump(out, open(os.path.join(ROOT, 'data_acx', 'portraits.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    size = sum(os.path.getsize(os.path.join(OUT, f)) for f in os.listdir(OUT))
    print(f'портретов {len(out)}, {size / 1024:.0f} КБ → {OUT}')


if __name__ == '__main__':
    main()

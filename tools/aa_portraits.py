"""Anime Adventures — картинки юнитов с Anime Adventures Wiki (fandom, CC BY-SA) через MediaWiki API.
Порядок поиска: File:<Имя>.png → миниатюра страницы юнита → первая картинка страницы с именем юнита.
Качает только миниатюры (96 px), ничего не выполняет; сохраняет web/aa/img/<slug>.webp и data/portraits.json.
Запуск: python -I tools/aa_portraits.py   (повторный запуск докачивает только недостающие)"""
import json, os, re, sys, time, urllib.parse, urllib.request
import cv2, numpy as np
sys.stdout.reconfigure(encoding='utf-8')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'web', 'aa', 'img')
MAP = os.path.join(ROOT, 'data', 'portraits.json')
API = 'https://animeadventures.fandom.com/api.php'
UA = {'User-Agent': 'anime-td-hub/1.0 (static unit calculator)'}
SIZE = 96


def api(**params):
    params.update(format='json')
    req = urllib.request.Request(API + '?' + urllib.parse.urlencode(params), headers=UA)
    for i in range(3):
        try:
            return json.load(urllib.request.urlopen(req, timeout=40))
        except Exception as e:
            if i == 2: raise
            time.sleep(2 + i * 3)


def slug(name):
    return re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-') or 'unit'


def chunks(a, n=50):
    for i in range(0, len(a), n): yield a[i:i + n]


def norm(t):
    return re.sub(r'[^a-z0-9]', '', t.lower())


def files_thumbs(files):
    """{'File:X.png': thumburl}"""
    out = {}
    for ch in chunks(files):
        r = api(action='query', prop='imageinfo', iiprop='url', iiurlwidth=SIZE, titles='|'.join(ch))
        norm_map = {x['to']: x['from'] for x in r['query'].get('normalized', [])}
        for p in r['query']['pages'].values():
            ii = (p.get('imageinfo') or [{}])[0]
            if ii.get('thumburl') or ii.get('url'):
                out[norm_map.get(p['title'], p['title'])] = ii.get('thumburl') or ii['url']
        time.sleep(0.3)
    return out


def find(todo):
    url = {}
    # 1) File:<Имя>.png
    t = files_thumbs([f'File:{n}.png' for n in todo])
    for n in todo:
        if f'File:{n}.png' in t: url[n] = t[f'File:{n}.png']
    # 2) миниатюра страницы
    rest = [n for n in todo if n not in url]
    for ch in chunks(rest):
        r = api(action='query', prop='pageimages', piprop='thumbnail', pithumbsize=SIZE, redirects=1, titles='|'.join(ch))
        back = {x['to']: x['from'] for x in r['query'].get('redirects', [])}
        back.update({x['to']: x['from'] for x in r['query'].get('normalized', [])})
        for p in r['query']['pages'].values():
            src = (p.get('thumbnail') or {}).get('source')
            title = back.get(p.get('title'), p.get('title'))
            if src and title in rest: url[title] = src
        time.sleep(0.3)
    # 3) картинка со страницы юнита, в имени файла которой есть имя юнита
    rest = [n for n in todo if n not in url]
    cand = {}
    for ch in chunks(rest, 20):
        r = api(action='query', prop='images', imlimit='max', redirects=1, titles='|'.join(ch))
        back = {x['to']: x['from'] for x in r['query'].get('redirects', [])}
        for p in r['query']['pages'].values():
            title = back.get(p.get('title'), p.get('title'))
            key = norm(title.split(' (')[0])
            imgs = [i['title'] for i in p.get('images', []) if re.search(r'\.(png|webp|jpg)$', i['title'], re.I)]
            best = next((i for i in imgs if norm(i[5:]).startswith(norm(title))), None) or next((i for i in imgs if key and key in norm(i)), None)
            if best: cand[title] = best
        time.sleep(0.3)
    if cand:
        t = files_thumbs(sorted(set(cand.values())))
        for n, f in cand.items():
            if f in t: url[n] = t[f]
    return url


def main():
    js = open(os.path.join(ROOT, 'web', 'aa', 'units.js'), encoding='utf-8').read()
    names = [u['n'] for u in json.loads(js[js.index('{'):js.rindex('}') + 1])['units']]
    os.makedirs(OUT, exist_ok=True)
    have = json.load(open(MAP, encoding='utf-8')) if os.path.exists(MAP) else {}
    todo = [n for n in names if not (have.get(n) and os.path.exists(os.path.join(ROOT, 'web', 'aa', have[n])))]
    print('нужно картинок:', len(todo), 'из', len(names))
    url = find(todo)
    # переименованные игрой юниты: на вики ещё под старыми именами (RENAMES из build_units)
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import build_units as B
    old = {new: o for o, new in B.RENAMES.items()}
    rest = [n for n in todo if n not in url and n in old]
    if rest:
        got = find([old[n] for n in rest])
        for n in rest:
            if old[n] in got: url[n] = got[old[n]]
    # скачать и сохранить
    ok = 0
    for n, u in url.items():
        try:
            data = urllib.request.urlopen(urllib.request.Request(u, headers=UA), timeout=40).read()
            img = cv2.imdecode(np.frombuffer(data, np.uint8), cv2.IMREAD_UNCHANGED)
            if img is None: continue
            if img.ndim == 2: img = cv2.cvtColor(img, cv2.COLOR_GRAY2BGRA)
            if img.shape[2] == 3: img = cv2.cvtColor(img, cv2.COLOR_BGR2BGRA)
            h, w = img.shape[:2]; k = SIZE / max(h, w)
            img = cv2.resize(img, (max(1, round(w * k)), max(1, round(h * k))), interpolation=cv2.INTER_AREA)
            sq = np.zeros((SIZE, SIZE, 4), np.uint8); y0 = (SIZE - img.shape[0]) // 2; x0 = (SIZE - img.shape[1]) // 2
            sq[y0:y0 + img.shape[0], x0:x0 + img.shape[1]] = img
            s = slug(n)
            cv2.imwrite(os.path.join(OUT, s + '.webp'), sq, [cv2.IMWRITE_WEBP_QUALITY, 82])
            have[n] = f'img/{s}.webp'; ok += 1
        except Exception as e:
            print('  ⚠', n, str(e)[:80])
        time.sleep(0.08)
    json.dump({n: have[n] for n in names if n in have}, open(MAP, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    miss = [n for n in names if n not in have]
    size = sum(os.path.getsize(os.path.join(OUT, f)) for f in os.listdir(OUT))
    print(f'скачано {ok}; всего с картинкой {len(names) - len(miss)} из {len(names)}; {size / 1024:.0f} КБ')
    print('без картинки:', miss[:60], '…' if len(miss) > 60 else '')


if __name__ == '__main__':
    main()

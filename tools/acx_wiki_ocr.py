"""Anime Crusaders X — распознавание снимков внутриигровой вики (tools/acx_wiki_grab.py walk).
wiki_shots/walk/rRRcC/{page,lv100,rNN}.png → data_acx/wiki_raw.json:
  {name, rarity, tags, upgrades:[{n, cost, dmg, spa, rng, unlock}], lv100_dmg, passives_text, src}
Числа «1.4K» → 1400 (вики округляет до 2–3 знаков). Запуск: python -I tools/acx_wiki_ocr.py"""
import json, os, re, sys
sys.stdout.reconfigure(encoding='utf-8')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, r'D:\1111\ignat\aa-agent\src')
import ocr as aa_ocr
import cv2, numpy as np, pytesseract

aa_ocr.ensure_tesseract()
os.environ.setdefault('OMP_THREAD_LIMIT', '1')
WALK = os.path.join(ROOT, 'wiki_shots', 'walk')


def prep(img, k=3, th=True):
    g = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    g = cv2.resize(g, None, fx=k, fy=k, interpolation=cv2.INTER_CUBIC)
    if th: _, g = cv2.threshold(g, th if th > 1 else 0, 255, cv2.THRESH_BINARY + (0 if th > 1 else cv2.THRESH_OTSU))
    return 255 - g  # светлый текст на тёмном → тёмный на светлом


def text(img, psm=6, k=3, th=True):
    return pytesseract.image_to_string(prep(img, k, th), lang='eng', config=f'--psm {psm}')


def num(s):
    s = s.strip().replace(',', '.').replace('O', '0').replace('o', '0')
    m = re.fullmatch(r'([\d.]+)\s*([KkMmBb]?)', s)
    if not m: return None
    try: v = float(m.group(1))
    except ValueError: return None
    return round(v * {'': 1, 'k': 1e3, 'm': 1e6, 'b': 1e9}[m.group(2).lower()], 3)


FIX = str.maketrans({'O': '0', 'o': '0', 'S': '5', 's': '5', 'l': '1', 'I': '1', 'B': '8', 'q': '4', 'Z': '2', 'g': '9'})
SPA = re.compile(r'^(\d{1,3}[.,]\d{1,2})s$')


def val(tok):
    t = tok.strip('()[]|~=#_-—').replace(',', '.')
    m = re.fullmatch(r'([0-9OoSslIBqZg.]+)([KkMm]?)', t)
    if not m: return None
    v = m.group(1).translate(FIX)
    if re.fullmatch(r'0+', v): return 0.0
    try: return round(float(v) * {'': 1, 'k': 1e3, 'm': 1e6}[m.group(2).lower()], 3)
    except ValueError: return None


def parse_rows(t, rows):
    """Строка таблицы: [#] cost dmg SPA(…s) range [+ unlock]. Номер — по тексту, иначе по порядку."""
    found = []
    for line in t.splitlines():
        toks = line.split()
        k = next((i for i, x in enumerate(toks) if SPA.match(x.replace('S', '5') if x.endswith('s') else x)), None)
        if k is None or k < 2 or k + 1 >= len(toks): continue
        spa = float(SPA.match(toks[k]).group(1).replace(',', '.'))
        rng = val(toks[k + 1]); dmg = val(toks[k - 1]); cost = val(toks[k - 2]) if k >= 2 else None
        if k >= 3 and toks[k - 3] in ('Base', 'Bas', 'ase'): idx = 0
        elif k >= 3 and re.fullmatch(r'\d{1,2}', toks[k - 3]): idx = int(toks[k - 3])
        elif k == 3 and 'ase' in toks[0]: idx = 0
        else: idx = None
        if k == 2:  # номер слился с ценой или пропал
            idx = None
        un = ' '.join(toks[k + 2:]).lstrip('+').strip() or None
        found.append(dict(n=idx, cost=cost, dmg=dmg, spa=spa, rng=rng, unlock=un))
    # восстановить номера по соседям
    for i, f in enumerate(found):
        if f['n'] is None:
            if i > 0 and found[i - 1]['n'] is not None: f['n'] = found[i - 1]['n'] + 1
    for i in range(len(found) - 2, -1, -1):
        if found[i]['n'] is None and found[i + 1]['n'] is not None: found[i]['n'] = found[i + 1]['n'] - 1
    for f in found:
        n = f['n']
        if n is None or n < 0: continue
        if n not in rows or sum(v is None for v in rows[n].values()) > sum(v is None for v in f.values()):
            rows[n] = f


TH = int(os.environ.get('ACX_TH', '140'))
PITCH = 27  # строки таблицы идут ровно через 27 px


def table_rows(img, rows, th=None, k=3):
    """Строки таблицы по image_to_data: номер строки = по высоте строки (шаг 27 px), якорь — уверенно прочитанные номера."""
    d = pytesseract.image_to_data(prep(img, k, th if th is not None else TH), lang='eng', config='--psm 6', output_type=pytesseract.Output.DICT)
    lines = {}
    for i, w in enumerate(d['text']):
        if not w.strip(): continue
        key = (d['block_num'][i], d['par_num'][i], d['line_num'][i])
        L = lines.setdefault(key, {'w': [], 'y': []}); L['w'].append((d['left'][i], w)); L['y'].append(d['top'][i] + d['height'][i] / 2)
    found = []
    for L in lines.values():
        toks = [w for _, w in sorted(L['w'])]
        y = float(np.median(L['y'])) / k
        kk = next((i for i, x in enumerate(toks) if SPA.match(x)), None)
        if kk is None or kk < 2 or kk + 1 >= len(toks): continue
        lab = toks[kk - 3] if kk >= 3 else ''
        idx = 0 if lab.lower() in ('base', 'bas', 'ase') else (int(lab) if re.fullmatch(r'\d{1,2}', lab) else None)
        cost = val(toks[kk - 2])
        if cost is not None and cost < 50: cost = 0.0      # «0» читается как O/Oo/(9)
        found.append(dict(y=y, n=idx, cost=cost, dmg=val(toks[kk - 1]), spa=float(SPA.match(toks[kk]).group(1).replace(',', '.')),
                          rng=val(toks[kk + 1]), unlock=' '.join(toks[kk + 2:]).lstrip('+').strip() or None))
    if not found: return
    cs = [f['n'] - f['y'] / PITCH for f in found if f['n'] is not None]
    if not cs: return
    c0 = float(np.median(cs))
    for f in found:
        n = int(round(f.pop('y') / PITCH + c0)); f['n'] = n
        if n < 0: continue
        rows.setdefault(n, []).append(f)


def vote(cands):
    """Каждое поле — самое частое непустое значение среди проходов OCR."""
    out = {}
    for k in ('n', 'cost', 'dmg', 'spa', 'rng', 'unlock'):
        vs = [c[k] for c in cands if c.get(k) is not None]
        out[k] = max(set(vs), key=vs.count) if vs else None
    return out


def sanity(rows):
    """Правдоподобие: цены 0 у «бесплатных» юнитов, потерянная точка в уроне, скачок дальности."""
    fl = []
    ns = sorted(rows)
    costs = [rows[n]['cost'] for n in ns if n > 0]
    if costs and sum(c == 0 for c in costs) >= len(costs) * 0.6:
        for n in ns:
            if n > 0 and rows[n]['cost'] not in (0, None): fl.append(f'{n}: цена {rows[n]["cost"]}→0'); rows[n]['cost'] = 0.0
    for n in ns:
        r = rows[n]
        for key in ('cost', 'dmg', 'spa', 'rng'):
            if r[key] is None: fl.append(f'{n}: нет {key}')
    for a, b in zip(ns, ns[1:]):
        if rows[a]['dmg'] and rows[b]['dmg'] and rows[a]['dmg'] > 5 * rows[b]['dmg'] and rows[a]['dmg'] % 1000 == 0:
            fl.append(f'{a}: урон {rows[a]["dmg"]}→{rows[a]["dmg"] / 10} (потерялась точка?)'); rows[a]['dmg'] /= 10
    for a, b, c in zip(ns, ns[1:], ns[2:]):
        ra, rb, rc = rows[a]['rng'], rows[b]['rng'], rows[c]['rng']
        if None not in (ra, rb, rc) and rb > max(ra, rc) * 1.3: fl.append(f'{b}: дальность {rb}? (соседи {ra}, {rc})')
    if ns and ns != list(range(len(ns))): fl.append(f'номера строк {ns}')
    return fl


def stitch(imgs):
    """Склеить снимки прокрутки в одну длинную картинку по сдвигу (phaseCorrelate), без повторов."""
    w = min(i.shape[1] for i in imgs)
    imgs = [i[:, :w] for i in imgs]
    tall = imgs[0]
    for a, b in zip(imgs, imgs[1:]):
        g = lambda x: np.float32(cv2.cvtColor(x, cv2.COLOR_BGR2GRAY))
        (dx, dy), resp = cv2.phaseCorrelate(g(a), g(b))
        dy = int(round(-dy)); h = b.shape[0]
        if not (3 <= dy < h) or abs(dx) > 3:
            # запасной путь: ищем верхнюю полосу b в нижней части a
            band = b[:60]; res = cv2.matchTemplate(a, band, cv2.TM_SQDIFF_NORMED)
            _, _, mn, _ = cv2.minMaxLoc(res); dy = mn[1] if mn[1] > 0 else h
        tall = np.vstack([tall, b[h - dy:]])
    return tall


def ocr_tall(img, step=1400):
    """OCR длинной картинки кусками с перекрытием по пустой строке."""
    out, y = [], 0
    H = img.shape[0]
    while y < H:
        y1 = min(H, y + step)
        if y1 < H:   # резать по самой тёмной (пустой) строке рядом с границей
            g = cv2.cvtColor(img[y1 - 80:y1], cv2.COLOR_BGR2GRAY).max(1)
            y1 = y1 - 80 + int(np.argmin(g))
        g = cv2.resize(img[y:y1].max(axis=2), None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)  # цветной текст → яркий
        out.append(pytesseract.image_to_string(255 - g, lang='eng', config='--psm 6')); y = y1
    return '\n'.join(out)


GRID_COLS = dict(cost=(44, 106, '0123456789.KMlI'), dmg=(104, 171, '0123456789.KM-lI'), spa=(169, 228, '0123456789.s-lI'), rng=(225, 284, '0123456789.lI'))
ONE = str.maketrans({'l': '1', 'I': '1'})
ROW_Y0, ROW_H = 92, 27


def table_grid(tall):
    """Таблица по сетке: строка n — на y = 92 + 27·n, колонки на фиксированных x; каждая колонка — одна полоса OCR."""
    g = cv2.cvtColor(tall, cv2.COLOR_BGR2GRAY)
    ys = []
    for n in range(60):
        yc = ROW_Y0 + ROW_H * n
        if yc + 13 > g.shape[0]: break
        cellspa = g[yc - 10:yc + 10, 172:226]
        if (cellspa > 150).sum() < 15: break         # строки кончились (SPA пуст)
        ys.append(yc)
    out = {n: {'n': n, 'cost': None, 'dmg': None, 'spa': None, 'rng': None, 'unlock': None} for n in range(len(ys))}
    if not ys: return out
    cand = {n: {k: [] for k in GRID_COLS} for n in out}
    for key, (x0, x1, wl) in GRID_COLS.items():
        for th in (110, 125, 140, 155, 170, 185):          # порог влияет на тонкие цифры — голосуем
            parts = []
            for yc in ys:
                c = g[yc - 11:yc + 11, x0:x1]
                c = cv2.resize(c, None, fx=4, fy=4, interpolation=cv2.INTER_CUBIC)
                _, c = cv2.threshold(c, th, 255, cv2.THRESH_BINARY)
                c = cv2.copyMakeBorder(255 - c, 12, 12, 20, 20, cv2.BORDER_CONSTANT, value=255)
                parts.append(c)
            H = parts[0].shape[0]
            d = pytesseract.image_to_data(np.vstack(parts), lang='eng', config=f'--psm 6 -c tessedit_char_whitelist={wl}', output_type=pytesseract.Output.DICT)
            words = {}
            for i, w in enumerate(d['text']):
                if not w.strip(): continue
                n = int((d['top'][i] + d['height'][i] / 2) // H)
                words.setdefault(n, []).append((d['left'][i], w))
            for n, ws in words.items():
                if n in cand: cand[n][key].append(''.join(w for _, w in sorted(ws)).translate(ONE))
    for n in out:
        for key in GRID_COLS:
            vs = []
            for t in cand[n][key]:
                if key == 'spa':
                    t = re.sub(r'^(\d{1,2})(\d{2})s?$', r'.s', t)
                    m = re.fullmatch(r'(\d{1,3}\.\d{1,2})s?', t); v = float(m.group(1)) if m else None
                else:
                    v = val(t) if t not in ('-', '--') else None
                    if key == 'cost' and v is not None and 0 < v < 50: v = None   # «0» не так, а 1–49 цен не бывает
                    if key == 'cost' and re.fullmatch(r'0+', t): v = 0.0
                if v is not None: vs.append((v, len(t)))
            if vs:
                cnt = {}
                for v, ln in vs: cnt[v] = (cnt.get(v, (0, 0))[0] + 1, max(cnt.get(v, (0, 0))[1], ln))
                out[n][key] = max(cnt, key=lambda v: cnt[v])       # большинство, при равенстве — длиннее
    # второй шанс: строка Base (фиолетовая подсветка) и пустые клетки — по одной клетке
    for n, yc in enumerate(ys):
        for key, (x0, x1, wl) in GRID_COLS.items():
            if out[n].get(key) is not None: continue
            best = None
            for th in (140, 170, 110):
                c = g[yc - 11:yc + 11, x0:x1]
                c = cv2.resize(c, None, fx=4, fy=4, interpolation=cv2.INTER_CUBIC)
                _, c = cv2.threshold(c, th, 255, cv2.THRESH_BINARY)
                c = cv2.copyMakeBorder(255 - c, 15, 15, 20, 20, cv2.BORDER_CONSTANT, value=255)
                t = pytesseract.image_to_string(c, lang='eng', config=f'--psm 7 -c tessedit_char_whitelist={wl}').strip().translate(ONE)
                if key == 'spa':
                    t = re.sub(r'^(\d{1,2})(\d{2})s?$', r'.s', t)
                    m = re.fullmatch(r'(\d{1,3}\.\d{1,2})s?', t); v = float(m.group(1)) if m else None
                else:
                    v = val(t) if t and t not in ('-', '--') else None
                if v is not None: best = v; break
            if best is not None and (out[n].get(key) is None or n == 0): out[n][key] = best
    # открывающиеся способности — обычный OCR по строке
    for n, yc in enumerate(ys):
        c = tall[yc - 11:yc + 11, 284:]
        t = text(c, psm=7, k=3, th=False).strip() if (g[yc - 10:yc + 10, 284:] > 150).sum() > 30 else ''
        out[n]['unlock'] = t.lstrip('+ ').strip() or None
    return out


def merge_lines(chunks):
    """Склеить тексты прокрутки без повторов: пропускаем строки, уже встреченные недавно."""
    out = []
    for t in chunks:
        lines = [l.rstrip() for l in t.splitlines() if l.strip()]
        best = 0
        for k in range(min(len(lines), 40), 0, -1):  # длиннейшее совпадение «хвост out» = «голова lines»
            if out[-k:] == lines[:k]: best = k; break
        out += lines[best:]
    return out


import difflib
KNOWN = [u['name'] for u in json.load(open(os.path.join(ROOT, 'data_acx', 'acx.json'), encoding='utf-8'))['units']]


def caption(page):
    c = page[168:198, 10:350]; g = c.max(axis=2)
    g = cv2.resize(g, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
    _, g = cv2.threshold(g, 110, 255, cv2.THRESH_BINARY)
    g = cv2.copyMakeBorder(255 - g, 15, 15, 15, 15, cv2.BORDER_CONSTANT, value=255)
    return pytesseract.image_to_string(g, lang='eng', config='--psm 7').strip()


def clean(t):
    return re.sub(r'\s+', ' ', re.sub(r"[^\w().'\- ]", '', t)).strip(" .-'")


def read_name(page):
    """Имя: подпись под портретом (цветная) и белая надпись на портрете; почти точное совпадение со справочником."""
    a = clean(caption(page)); b = clean(text(page[120:160, 100:255], psm=7, k=3, th=200))
    for t in (a, b):
        m = difflib.get_close_matches(t, KNOWN, n=1, cutoff=0.9)
        if m: return m[0], f'{a} | {b}'
    good = a if (a.count('(') == a.count(')') and len(a) >= 3) else (b or a)
    return good, f'{a} | {b} (нет в справочнике)'


def chips_text(page):
    """Значки под именем: редкость, «Max N placed», типы урона. Несколько проходов — значки разного цвета."""
    out = []
    for th in (200, 150, 235):
        g = page[195:262, 20:340].max(axis=2)
        g = cv2.resize(g, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
        _, g = cv2.threshold(g, th, 255, cv2.THRESH_BINARY)
        out.append(pytesseract.image_to_string(255 - g, lang='eng', config='--psm 6'))
    out.append(text(page[195:262, 20:340], psm=6, k=2, th=False))
    out.append(text(page[228:262, 20:340], psm=6, k=3, th=True))
    return ' || '.join(o.replace('\n', ' ').strip() for o in out)


RAR = [('The One', r'the\s*one'), ('Crusader', r'crusad'), ('Exclusive', r'xclus|clusive'), ('Secret', r'secre'),
       ('Mythic', r'[mv]y?[tv]hic|thic\b'), ('Legendary', r'egend'), ('Epic', r'\bepic'), ('Rare', r'\brare'), ('Hero', r'\bhero')]
TYP = [('Physical', r'phys'), ('Magic', r'magi'), ('True', r'\btru'), ('Blaze', r'blaz'), ('Tide', r'\btide'), ('Dark', r'\bdark'),
       ('Tempest', r'temp'), ('Thunder', r'thund'), ('Frost', r'fros'), ('Blossom', r'bloss'), ('Light', r'\blight')]


def parse_chips(t):
    lo = t.lower()
    rar = next((n for n, rx in RAR if re.search(rx, lo)), '')
    types = [n for n, rx in TYP if re.search(rx, lo)]
    m = re.search(r'ma[xv]\s*([\ditl])\s*\w*[pn]lac', lo)
    mp = None if not m else int(m.group(1).translate(str.maketrans('itl', '111')))
    return rar, types, mp


def unit(d):
    page = cv2.imread(os.path.join(d, 'page.png'))
    name, name2 = read_name(page)
    chips = chips_text(page)
    rows = {}
    right = [page[:, 365:]] + [cv2.imread(os.path.join(d, f)) for f in sorted(os.listdir(d)) if re.fullmatch(r'r\d\d\.png', f)]
    for im in right[:3]:
        for th, k in ((True, 3), (120, 3), (True, 4)): table_rows(im, rows, th, k)
    tall = stitch([right[0][:, :510]] + [im[:, :510] for im in right[1:]])
    cv2.imwrite(os.path.join(d, 'tall.png'), tall)
    grid = table_grid(tall)
    line = {n: vote(c) for n, c in rows.items()}
    if grid:                                       # сетка — главный источник; строки-OCR заполняют пустые клетки
        rows = {}
        for n, r in grid.items():
            rows[n] = dict(r)
            for k in ('cost', 'dmg', 'spa', 'rng', 'unlock'):
                if rows[n].get(k) is None and n in line and line[n].get(k) is not None: rows[n][k] = line[n][k]
    else:
        rows = line
    flags = sanity(rows)
    lines = [l.rstrip() for l in ocr_tall(tall).splitlines() if l.strip()]
    i = next((k for k, l in enumerate(lines) if 'Passives' in l), None)
    if i is None:   # заголовок не прочитался — начало после последней строки таблицы (… 9.00s 20.0)
        i = max((k for k, l in enumerate(lines) if re.search(r'\d[.,]\d\ds\b', l)), default=len(lines))
    j = next((k for k, l in enumerate(lines) if k > i and re.search(r'DPS Calculator|Evolution|Obtained From', l)), len(lines))
    passives = '\n'.join(lines[i + 1:j])
    lvi = cv2.imread(os.path.join(d, 'lv100.png'))
    c = cv2.cvtColor(lvi[168:200, 15:115], cv2.COLOR_BGR2GRAY)
    c = cv2.resize(c, None, fx=4, fy=4, interpolation=cv2.INTER_CUBIC); _, c = cv2.threshold(c, 150, 255, cv2.THRESH_BINARY)
    c = cv2.copyMakeBorder(255 - c, 15, 15, 20, 20, cv2.BORDER_CONSTANT, value=255)
    lv = pytesseract.image_to_string(c, lang='eng', config='--psm 7 -c tessedit_char_whitelist=0123456789.KMlI').strip().translate(ONE)
    m = re.search(r'[\d.,]+\s*[KkMm]?', lv); lv = m.group(0) if m else ''
    rar, types, maxp = parse_chips(chips)
    return dict(name=name, name2=name2, rarity=rar, types=types, max_placed=maxp, tags=chips.strip(), upgrades=[rows[k] for k in sorted(rows)],
                lv100_dmg=val(lv.strip()), passives_text=passives, src=os.path.basename(d), flags=flags)


if __name__ == '__main__':
    only = sys.argv[1:]
    from multiprocessing import Pool
    dirs = [os.path.join(WALK, d) for d in sorted(os.listdir(WALK))
            if os.path.isfile(os.path.join(WALK, d, 'page.png')) and (not only or d in only)]
    with Pool(int(os.environ.get('ACX_JOBS', '8'))) as pool:
        res = pool.map(unit, dirs, chunksize=1)
    for u in res:
        gaps = [k for k in range(len(u['upgrades'])) if u['upgrades'][k]['n'] != k]
        print(f"{u['src']} {u['name']!r} {u['rarity']} апгрейдов {len(u['upgrades'])} lv100 {u['lv100_dmg']}" + (f' ПРОПУСКИ {gaps}' if gaps else '') + (f' ⚠ {u["flags"]}' if u['flags'] else ''), flush=True)
    out = os.path.join(ROOT, 'data_acx', 'wiki_raw.json') if not only else os.path.join(ROOT, 'wiki_shots', 'ocr_test.json')
    json.dump(res, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('записано', out, len(res))

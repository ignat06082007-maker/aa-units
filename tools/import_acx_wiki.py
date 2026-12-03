"""Anime Crusaders X — перенос распознанной внутриигровой вики (data_acx/wiki_raw.json) в справочник сайта.
  • юниты data_acx/acx.json: имя как в игре, редкость, типы урона, Max placed, эволюции, текст пассивок (англ.);
  • бафы саппортов из блоков «GIVES … > кому» → acx.json buffs (auto: true — перезаписываются при каждом импорте);
  • цифры апгрейдов (Lv 1) → data_acx/stats.json (+ DoT из «Attacks inflict Burn for N seconds, dealing X%»).
Ручные бафы и русские описания способностей не трогает. Запуск: python -I tools/import_acx_wiki.py"""
import json, os, re, sys
sys.stdout.reconfigure(encoding='utf-8')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'data_acx')

# исправления имён, где OCR ошибся (сверено со снимками сетки); ключ — папка снимка
NAME_FIX = json.load(open(os.path.join(SRC, 'wiki_names_fix.json'), encoding='utf-8')) if os.path.exists(os.path.join(SRC, 'wiki_names_fix.json')) else {}
# старые имена справочника → имя в игре
ALIAS = {'Vejita (Ego)': 'Vejita (Ultra Ego)', 'Starrk': 'Coyote', 'Yamamoto': 'Yomomoto', 'AI': 'Al', 'AI (Idol)': 'Al (Idol)',
         'Ichi Masked': 'Ichi (Mask)', 'Vegetable Ape': 'Vejita (Ape)', 'Lloryo (Doctor)': 'Lioryo (Doctor)', 'Asuna': 'Asuno',
         'Chrollo (Phantom)': 'Chrolla (Phantom)', 'Dio': 'Beyond Heaven', 'Esdeath': 'Esdead', 'Frieren': 'Freeran',
         'Kaido x Luffy': 'Sun God VS Dragon', 'Trunks (Future Blade)': 'Tranks (Future Blade)'}
# клетки, которые OCR не прочитал, — вписаны по снимку
TITLE_FIX = {'Eskanoor': 'Rhitta', 'Zero (True Emperor)': 'Crown of Rebellion', 'Albaddy (Overseer)': 'support'}
CELL_FIX = {'Krillo': {0: {'dmg': 11}}}

KIND = [(r'dot damage|burn damage|bleed damage|dot dmg', 'DoT'), (r'crit(?:ical)? chance', 'Крит'), (r'crit(?:ical)? damage', 'КритУрон'),
        (r'damage|dmg', 'Урон'), (r'range', 'Радиус'), (r'spa|attack speed|cooldown', 'SPA')]
KIND_RU = {'Урон': 'урона', 'DoT': 'урона DoT', 'Крит': 'крит-шанса', 'КритУрон': 'крит-урона', 'Радиус': 'дальности', 'SPA': 'SPA'}
TYPES = ('Physical', 'Magic', 'True', 'Blaze', 'Tide', 'Dark', 'Tempest', 'Blossom', 'Frost', 'Light', 'Thunder')


def blocks(text):
    """Пассивки: заголовок — строка перед строкой-цитатой «…» (или GIVES); [UPG a-b] — с какого апгрейда."""
    L = [l.strip() for l in text.splitlines() if l.strip()]
    out, cur = [], None
    for i, l in enumerate(L):
        nxt = L[i + 1] if i + 1 < len(L) else ''
        is_title = len(l) <= 60 and not l.startswith(('-', '+', '(', '“', '"')) and (nxt.startswith(('“', '"', '‘')) or nxt.upper().startswith('GIVES'))
        if is_title or cur is None:
            m = re.search(r'\[?\s*UPG\s*(\d+)(?:\s*-\s*(\d+))?', l, re.I)
            title = re.sub(r'\[?\s*UPG.*$', '', l, flags=re.I).replace('SUPPORT BUFF', '').strip(' |[]') if is_title else ''
            title = re.sub(r'\s*[\(\[{]?\s*supp\w*.*$', '', title, flags=re.I).strip(' |[](){}')
            if re.match(r'(always on|unlocks|how to|gives)', title, re.I): title = ''
            if len(re.sub(r'[^A-Za-z]', '', title)) < 4 or re.search(r"[^\w\s'’.,!?&:-]", title): title = ''
            cur = dict(title=title, upg=int(m.group(1)) if m else 0, upg_to=int(m.group(2)) if m and m.group(2) else None, lines=[])
            out.append(cur)
            if is_title: continue
        cur['lines'].append(l)
    return out


def who_of(t):
    lo = t.lower()
    for ty in TYPES:
        if re.search(rf'\b{ty.lower()}\b(?: damage)? units', lo): return ty
    return 'Все'


def gives(b):
    """Строки после GIVES до HOW TO: «+50% Damage, -10% Spa > allies in range for 30 s»."""
    res, on = [], False
    for l in b['lines']:
        u = l.upper()
        if u.startswith('GIVES'): on = True; continue
        if u.startswith('HOW TO'): on = False; continue
        if not on: continue
        if '>' not in l and 'deal' not in l.lower(): continue
        eff, _, who = l.partition('>')
        dur = re.search(r'for\s*(\d+(?:\.\d+)?)\s*s', who or l)
        for m in re.finditer(r'([+-]?\s*\d+(?:\.\d+)?)\s*%\s*([A-Za-z ]+?)(?=,|$|>|\.|\(|for\b)', eff + ' '):
            raw_v = m.group(1).replace(' ', '').lstrip('+-'); v = float(m.group(1).replace(' ', ''))
            if raw_v.startswith('4') and len(raw_v) >= 3 and 0 < float(raw_v[1:]) <= 100 and abs(v) >= 400:
                v = (1 if v > 0 else -1) * float(raw_v[1:])   # «• +50%» → OCR «450%»
            what = m.group(2).strip().lower()
            kind = next((k for rx, k in KIND if re.search(rx, what)), None)
            if not kind: continue
            if kind == 'SPA': v = -v          # «-20% Spa» → баф SPA +20 (быстрее)
            if v <= 0 or v > 1000: continue
            res.append(dict(kind=kind, v=v, who=who_of(who or l), random='random' in (who or '').lower(),
                            dur=float(dur.group(1)) if dur else None, raw=l.lstrip('+ ').strip()))
    return res


DOT = re.compile(r'(?:attacks?|each attack|every attack|his attacks|her attacks|hits?)\s+(?:also\s+)?inflicts?\W+([A-Za-z]+)\W*for\s*(\d+(?:\.\d+)?)\s*seconds?,?\s*dealing\s*(\d+(?:\.\d+)?)\s*%', re.I)


def dots(b):
    t = ' '.join(b['lines'])
    m = DOT.search(t)
    if not m: return None
    return dict(name=m.group(1), dur=float(m.group(2)), pct=float(m.group(3)), stack='cannot stack' not in t[m.start():m.end() + 80].lower())


EFF = re.compile(r'([+-]\s*\d+(?:\.\d+)?)\s*%\s*(DoT Damage|Burn Damage|Bleed Damage|Crit(?:ical)? Chance|Crit(?:ical)? Damage|Damage|SPA|Spa|Range|Attack Speed)', re.I)


def act_info(b):
    """Активка: «Upon activation» / «Cooldown»; длительность — первое «for N seconds», перезарядка — «(N Second … Cooldown)»."""
    t = ' '.join(b['lines'])
    act = bool(re.search(r'upon activation|activat|cooldown', t, re.I))
    cd = re.search(r'\(\s*(\d+(?:\.\d+)?)\s*second[^)]*cooldown', t, re.I)
    dur = re.search(r'(?:for|lasts?)\s*(\d+(?:\.\d+)?)\s*seconds?', t, re.I)
    return act, float(cd.group(1)) if cd else None, float(dur.group(1)) if dur else None


def effects(b):
    """Эффекты пассивки вне блока GIVES: «+X% Damage/SPA/Range/Crit/DoT». t — кому (self/team), per — «за каждый …»."""
    out, on = [], False
    for l in b['lines']:
        u = l.upper()
        if u.startswith('GIVES'): on = True; continue
        if u.startswith('HOW TO'): on = False; continue
        if on or l.startswith(('“', '"', '‘')) or u.startswith('UNLOCKS'): continue
        lo = l.lower()
        for m in EFF.finditer(l):
            raw = m.group(1).replace(' ', ''); v = float(raw)
            digits = raw.lstrip('+-')
            if digits.startswith('4') and len(digits) >= 3 and 0 < float(digits[1:]) <= 100 and abs(v) >= 400: v = (1 if v > 0 else -1) * float(digits[1:])
            what = m.group(2).lower()
            kind = next((k for rx, k in KIND if re.search(rx, what)), None)
            if not kind or abs(v) > 1000 or v == 0: continue
            if kind == 'SPA': v = -v                       # «-20% SPA» → быстрее на 20
            pre = lo[:m.start()]
            enemy = bool(re.search(r'enem\w+[^.]*\b(take|receive)', lo))
            team = enemy or bool(re.search(r'\ball(?:ies|y)\b|all units|units? in (?:his|her|its|this unit.s|the)?\s*range|other units', lo))
            out.append(dict(k=kind, v=round(v, 3), t='team' if team else 'self', who=who_of(l), deb=enemy,
                            per=bool(re.search(r'for (?:every|each)|per |each (?:stack|enemy|wave|hit)', lo)),
                            s=l[:140]))
    return out


def main():
    raw = json.load(open(os.path.join(SRC, 'wiki_raw.json'), encoding='utf-8'))
    ref = json.load(open(os.path.join(SRC, 'acx.json'), encoding='utf-8'))
    names0 = {u['name'] for u in ref['units']}
    keep = []
    for u in ref['units']:
        if u['name'] in ALIAS:
            old, new = u['name'], ALIAS[u['name']]
            if new in names0 and new != old:      # уже есть под игровым именем — переносим описания туда
                tgt = next(x for x in ref['units'] if x['name'] == new)
                tgt['abilities_ru'] = (tgt.get('abilities_ru') or []) + [a for a in (u.get('abilities_ru') or []) if a not in (tgt.get('abilities_ru') or [])]
                continue
            u['name'] = new
            if old != 'Vejita (Ego)': u.setdefault('abilities_ru', []).append(f'Имя на сайтах также: {old}')
        keep.append(u)
    ref['units'] = keep
    for b in ref['buffs']:
        if b.get('from') in ALIAS: b['from'] = ALIAS[b['from']]
        if b.get('fromAlt'): b['fromAlt'] = [ALIAS.get(x, x) for x in b['fromAlt']]
    by = {u['name']: u for u in ref['units']}
    wiki_names, stats, auto_buffs, report = [], {}, [], []
    for w in raw:
        name = NAME_FIX.get(w['src'], w['name']).strip()
        if not name or name in wiki_names:
            report.append(f"{w['src']}: имя {name!r} пустое или повтор — пропущен"); continue
        wiki_names.append(name)
        u = by.get(name)
        if u is None:
            u = dict(name=name, rarity='', placement=None, damage_types=[], deploy_cost=None, evolves_from=None, abilities_ru=[], flying=None)
            ref['units'].append(u); by[name] = u; report.append(f'+ новый юнит {name}')
        if w.get('rarity') and w['rarity'] != 'The One': u['rarity'] = w['rarity']
        elif w.get('rarity') == 'The One': u['rarity'] = u.get('rarity') or 'Hero'
        if w.get('types'): u['damage_types'] = w['types']
        if w.get('max_placed'): u['max_placed'] = w['max_placed']
        u['wiki'] = True
        bl = blocks(w.get('passives_text') or '')
        u['passives_en'] = []
        for b in bl:
            if not b['lines']: continue
            act, cd, dur = act_info(b)
            b['pe'] = dict(title=b['title'], upg=b['upg'], text='\n'.join(b['lines']), act=act, cd=cd, dur=dur, fx=effects(b))
            u['passives_en'].append(b['pe'])
        # цифры апгрейдов
        ups = w['upgrades']
        if ups and sum(1 for r in ups if r.get('spa')) < 0.6 * len(ups): ups = []   # у саппорта таблицы нет — OCR читал пассивки
        rows = []
        for r in ups:
            for k, v in CELL_FIX.get(name, {}).get(r['n'], {}).items(): r[k] = v
            n = r['n']
            while len(rows) < n: rows.append({})
            row = {k: r[k] for k in ('cost', 'dmg', 'spa', 'rng') if r.get(k) is not None}
            if r.get('unlock'): row['note'] = '+ ' + r['unlock']
            rows.append(row)
        if rows and rows[0].get('cost'): u['deploy_cost'] = rows[0]['cost']
        # DoT из пассивок — с апгрейда, указанного в заголовке
        for b in bl:
            d = dots(b)
            if d:
                for i, row in enumerate(rows):
                    if i >= b['upg'] and (b['upg_to'] is None or i <= b['upg_to']) and row.get('dmg') and 'dot_pct' not in row:
                        row.update(dot_pct=d['pct'], dot_dur=d['dur'], dot_stack=d['stack'])
        if any(r.get('dmg') and r.get('spa') for r in rows): stats[name] = rows
        # бафы саппортов
        for b in bl:
            for g in gives(b):
                title = TITLE_FIX.get(name) or b['title'] or (bl[0]['title'] if bl and bl[0]['title'] and bl[0] is not b else 'support')
                dur = f" на {g['dur']:g} с" if g['dur'] else ''
                durEn = f" for {g['dur']:g} s" if g['dur'] else ''
                upg = f", с апгрейда {b['upg']}" if b['upg'] else ''
                whoRu = 'всем' if g['who'] == 'Все' else f"{g['who']}-союзникам"
                ab = dict(
                    n=f"{name} — {title}" + ('' if g['kind'] == 'Урон' else f" ({g['kind']})"),
                    nEn=f"{name} — {title}" + ('' if g['kind'] == 'Урон' else f" ({'Range' if g['kind'] == 'Радиус' else 'Crit' if g['kind'] == 'Крит' else 'Crit dmg' if g['kind'] == 'КритУрон' else g['kind']})"),
                    kind=g['kind'], v=g['v'], who=g['who'], **{'from': name},
                    note=f"Вики игры: {'+' if g['kind'] != 'SPA' else '−'}{g['v']:g}% {KIND_RU[g['kind']]} {whoRu}{dur}{upg}" + (' (случайному союзнику)' if g['random'] else ''),
                    noteEn=f"In-game wiki: {g['raw']}", auto=True)
                auto_buffs.append(ab)
                if b.get('pe') is not None:   # баф союзникам — тоже эффект пассивки (переключатель в карточке)
                    b['pe']['fx'].insert(0, dict(k=g['kind'], v=g['v'], t='team', who=g['who'], deb=False, per=False, s=g['raw'][:140], g=ab))
                    b['pe']['fx'] = [f for f in b['pe']['fx'] if f.get('g') or not (f['t'] == 'team' and f['k'] == g['kind'] and f['v'] == g['v'])]
    # эволюции: «Имя (Форма)» ← «Имя», если базовая форма есть в вики
    for n in wiki_names:
        m = re.fullmatch(r'(.+?) \((.+)\)', n)
        if m and m.group(1) in by and not by[n].get('evolves_from'):
            by[n]['evolves_from'] = m.group(1)
    # бафы: убрать старые авто, дубли (тот же источник+вид+значение) с ручными не добавлять
    REPLACED = {'Kaido x Luffy', 'Sun God VS Dragon', 'Gol D. (Pirate King) — аура', 'Goko (God) — урон', 'Goko (God) — крит-урон',
                'Albaddy (Blossom) — Magic', 'Albaddy (Blossom) — Blossom', 'Albaddy (Thunder) — Electrified'}
    manual = [b for b in ref['buffs'] if not b.get('auto') and b['n'] not in REPLACED]
    seen = {(b.get('from'), b['kind'], float(b['v'])): b['n'] for b in manual}
    names = {b['n'] for b in manual}
    added = []
    for b in auto_buffs:
        key = (b['from'], b['kind'], float(b['v']))
        if key in seen: b['n'] = seen[key]; continue    # уже есть — эффект ссылается на него
        seen[key] = None
        base = b['n']; k = 2
        while b['n'] in names: b['n'] = f'{base} #{k}'; b['nEn'] = f"{b['nEn']} #{k}"; k += 1
        names.add(b['n']); added.append(b); seen[key] = b['n']
    ref['buffs'] = manual + added
    for u in ref['units']:                            # ссылка эффекта на баф → имя бафа
        for pe in u.get('passives_en') or []:
            for f in pe.get('fx') or []:
                if isinstance(f.get('g'), dict): f['g'] = f['g']['n']
    # юниты справочника, которых нет в вики
    missing = [u['name'] for u in ref['units'] if u['name'] not in wiki_names]
    ref.setdefault('source', [])
    if 'Внутриигровая вики Anime Crusaders X (Units Wiki), снимки экрана 03.12.2026' not in ref['source']:
        ref['source'].insert(0, 'Внутриигровая вики Anime Crusaders X (Units Wiki), снимки экрана 03.12.2026')
    json.dump(ref, open(os.path.join(SRC, 'acx.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    json.dump(stats, open(os.path.join(SRC, 'stats.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'вики: {len(wiki_names)} юнитов; с цифрами {len(stats)}; авто-бафов {len(added)}; всего юнитов {len(ref["units"])}')
    print('нет в вики (проверить имена):', missing)
    for r in report: print(' ', r)


if __name__ == '__main__':
    main()

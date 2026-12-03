"""Anime Crusaders X — сборка web/acx/units.js (window.ACX_DATA) из data_acx/.
Отдельная среда: НИЧЕГО не берёт из данных Anime Adventures и не пишет в них.
  data_acx/acx.json   — справочник: юниты, трейты, реликвии, бафы, механики (собрано со справочных сайтов, факты)
  data_acx/stats.json — цифры апгрейдов из вики игры (Lv 1; tools/import_acx_wiki.py) или вписанные из игры: {"Юнит": [строка, ...]} (строка 0 — постановка).
      Поля строки: cost, dmg, spa, rng, targets, crit, dot_pct, dot_dur, deb_pct, deb_dur — числа ≥ 0;
      atk — тип атаки; dot_stack — да/нет; deb_for — тип урона для дебаффа; note — текст.
Запуск: python -I tools/export_acx.py"""
import datetime, json, math, os, sys

sys.stdout.reconfigure(encoding='utf-8')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'data_acx')
OUT = os.path.join(ROOT, 'web', 'acx', 'units.js')
NUM_FIELDS = ('cost', 'dmg', 'spa', 'rng', 'targets', 'crit', 'dot_pct', 'dot_dur', 'deb_pct', 'deb_dur')
ATYPES = ('Single', 'AoE (Circle)', 'AoE (Cone)', 'AoE (Line)', 'AoE (Full)')
TYPES = ('Все', 'Physical', 'Magic', 'True', 'Blaze', 'Tide', 'Dark', 'Tempest', 'Blossom', 'Frost', 'Light', 'Thunder')


def load(name, default):
    p = os.path.join(SRC, name)
    # utf-8-sig — файл, сохранённый Блокнотом с BOM, тоже читается
    if not os.path.exists(p):
        return default
    text = open(p, encoding='utf-8-sig').read()
    if not text.strip():          # пустой файл = нет данных
        return default
    return json.loads(text)


def to_num(v):
    """Число из ячейки: 12, 12.5, «12,5», « 1 500 » → float; bool, текст, inf/nan → None."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, str):
        v = v.strip().replace(' ', '').replace(' ', '').replace(',', '.')
        if not v:
            return None
    try:
        f = float(v)
    except (TypeError, ValueError, OverflowError):
        return None
    return f if math.isfinite(f) else None


def clean_row(unit, i, r, problems):
    if not isinstance(r, dict):
        problems.append(f'{unit} апгрейд {i}: строка не объект ({type(r).__name__}) — пропущена')
        return {}
    row = {}
    for k in NUM_FIELDS:
        if r.get(k) in (None, ''):
            continue
        v = to_num(r[k])
        if v is None:
            problems.append(f'{unit} апгрейд {i}: {k} не число ({str(r[k])[:40]!r})'); continue
        if v < 0:
            problems.append(f'{unit} апгрейд {i}: {k} < 0'); continue
        row[k] = v
    if r.get('atk') in ATYPES:
        row['atk'] = r['atk']
    elif r.get('atk'):
        problems.append(f'{unit} апгрейд {i}: неизвестный тип атаки {r["atk"]!r}')
    if r.get('deb_for') in TYPES:
        row['deb_for'] = r['deb_for']
    elif r.get('deb_for'):
        problems.append(f'{unit} апгрейд {i}: неизвестный тип дебаффа {r["deb_for"]!r}')
    if 'dot_stack' in r:
        row['dot_stack'] = not (r['dot_stack'] is False or str(r['dot_stack']).strip().lower() in ('false', '0', 'нет', 'no'))
    if r.get('note'):
        row['note'] = str(r['note'])[:200]
    return row


def clean_stats(stats, names):
    """Проверка вписанных цифр: только известные юниты, строки — объекты, числа ≥ 0 и конечные.
    Пустые строки в середине сохраняются (номера апгрейдов = позиции), пустые в конце отбрасываются."""
    out, problems = {}, []
    if not isinstance(stats, dict):
        return {}, [f'stats.json: ожидался объект {{юнит: [строки]}}, а не {type(stats).__name__}']
    for unit, rows in stats.items():
        if unit not in names:
            problems.append(f'нет такого юнита: {unit}'); continue
        if not isinstance(rows, list):
            problems.append(f'{unit}: апгрейды должны быть списком'); continue
        good = [clean_row(unit, i, r, problems) for i, r in enumerate(rows)]
        while good and not good[-1]:
            good.pop()
        if good:
            out[unit] = good
    return out, problems


def main():
    ref = load('acx.json', {'units': [], 'traits': [], 'relics': [], 'mechanics_ru': {}, 'source': []})
    names = {u['name'] for u in ref['units']}
    stats, problems = clean_stats(load('stats.json', {}), names)
    portraits = load('portraits.json', {})   # tools/acx_portraits.py
    data = dict(
        game='Anime Crusaders X', version=datetime.date.today().isoformat(), source=ref.get('source', []),
        units=[dict(n=u['name'], r=u.get('rarity') or '', place=u.get('placement') or '', types=u.get('damage_types') or [],
                    cost=u.get('deploy_cost'), evo=u.get('evolves_from'), ab=u.get('abilities_ru') or [],
                    flying=u.get('flying'), upd=u.get('update') or '', maxp=u.get('max_placed'), wiki=bool(u.get('wiki')), img=portraits.get(u['name']),
                    pas=[dict(t=str(p.get('title', ''))[:80], u=p.get('upg') or 0, x=str(p.get('text', ''))[:3000],
                             a=bool(p.get('act')), cd=p.get('cd'), d=p.get('dur'),
                             f=[{k: v for k, v in dict(k=f['k'], v=f['v'], t=f['t'], w=f.get('who') or 'Все', p=1 if f.get('per') else 0,
                                                          e=1 if f.get('deb') else 0, g=f.get('g'), s=f.get('s', '')[:140]).items() if v not in (None, 0, '')}
                                for f in (p.get('fx') or [])])
                        for p in (u.get('passives_en') or [])])
               for u in ref['units']],
        traits=ref.get('traits', []), relics=ref.get('relics', []), mech=ref.get('mechanics_ru', {}),
        buffs=[{k: v for k, v in b.items() if k != 'auto'} for b in ref.get('buffs', [])], stats=stats)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    s = json.dumps(data, ensure_ascii=False, separators=(',', ':'), allow_nan=False)
    with open(OUT, 'w', encoding='utf-8') as f:
        f.write('/* Данные Anime Crusaders X — генерируется tools/export_acx.py, руками не править */\n')
        f.write('window.ACX_DATA = ' + s + ';\n')
    print('OK', OUT, len(data['units']), 'юнитов, с цифрами:', len(stats), f'{len(s) / 1024:.0f} КБ')
    for p in problems:
        print('  ⚠', p)


if __name__ == '__main__':
    main()

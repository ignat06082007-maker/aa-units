"""Экспорт данных для веб-версии: web/aa/units.js (window.AA_DATA = {...}).
Берёт те же данные и константы, что и генератор Excel (build_units.load(), BUFFS, TRAITS, RELICS…),
поэтому сайт и таблица считают одинаково. Запуск: python -I tools/export_web.py
.js, а не .json — чтобы страница открывалась и двойным кликом (file://), где fetch() не работает."""
import json, os, sys, datetime

sys.stdout.reconfigure(encoding='utf-8')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_units as B
import web_en as EN

OUT = os.path.join(B.ROOT, 'web', 'aa', 'units.js')



def compact_row(r):
    """Одна строка апгрейда — массивом, чтобы файл был меньше (порядок = ROW_KEYS)."""
    sm = r['summon'] or {}
    return [r['upg'], r['step'], r['total'], r['dmg'], r['spa'], r['rng'], r['atype'], r['eff'], r['dotkind'],
            r['ticks'], r['mult'], r['note'], {k: v for k, v in sm.items()} or 0, 1 if r['own_hits'] else 0, r.get('hm', 1)]


ROW_KEYS = ['upg', 'step', 'total', 'dmg', 'spa', 'rng', 'atype', 'eff', 'dotkind', 'ticks', 'mult', 'note', 'summon', 'own', 'hm']


# цифры способностей (data/ability_fx.json): модель + числа + цитата с вики; нет файла — пусто
_FXP = os.path.join(B.ROOT, 'data', 'ability_fx.json')
FX = {n: [dict(type=f.get('type'), ability=f.get('ability'), model=f.get('model'), **{k: f[k] for k in
      ('pct', 'dur', 'cd', 'always', 'mult', 'hits', 'aoe', 'pct_dps', 'crit_pct', 'critdmg_pct', 'kind', 'needs_input', 'quote', 'ru', 'pas_overlap')
      if f.get(k) not in (None, '')}) for f in v] for n, v in
      (json.load(open(_FXP, encoding='utf-8')) if os.path.exists(_FXP) else {}).items()}


def main():
    units = B.load()
    pp = os.path.join(B.ROOT, 'data', 'portraits.json')   # tools/aa_portraits.py (картинки с вики)
    PORTRAITS = json.load(open(pp, encoding='utf-8')) if os.path.exists(pp) else {}
    out_units = []
    for u in units:
        out_units.append(dict(
            n=u['name'], img=PORTRAITS.get(u['name']), r=u['rarity'], dt=u['dtype'], role=u['role'], place=u['place'], cap=u['cap'] or 0,
            farm=u['farm'] or 0, crit=u['crit'], cdm=u['critdmg'] or 0, lim=u['limited'] == 'Да',
            el=u['elem'], pas=u['passives'], pp=u['pas_pct'], pc=u['pas_crit'], pcd=u['pas_cd'], pdot=u['pas_dot'],
            summ=u['summ'], evo=u['evo_from'],
            feats=('Призыв Shadow Sorcerer (Ritual): не ставится сам — его урон считается от Shadow Sorcerer (Ritual) на макс. апгрейде '
                   '(строка «↳ Divine General» в «Сравнении» и «Команде», режимы Атака / Защита / Босс)') if u['name'] == 'Divine General' else u['feats'],
            ab=[dict(t=a['type'], n=a['name'], x=a['text']) for a in u['abilities']],
            fx=FX.get(u['name'], []),
            rows=[compact_row(r) for r in u['rows']]))
    data = dict(
        version=datetime.date.today().isoformat(),
        source='Anime Adventures Wiki (animeadventures.fandom.com), CC BY-SA',
        rowKeys=ROW_KEYS,
        rarityOrder=B.RARITY_ORDER, rarityRu=B.RARITY_RU,
        lvl100=B.LVL100, lvl110=B.LVL110,
        buffs=[dict(n=b[0], kind=b[1], v=b[2], who=b[3], note=b[4], noteEn=EN.BUFF_NOTE_EN.get(b[0], '')) for b in B.BUFFS],
        noStack=[dict(kind=k, a=list(a), b=list(b)) for k, a, b in B.NO_STACK],
        traits=[dict(n=t[0], d=t[1], s=t[2], r=t[3], note=t[4], noteEn=EN.TRAIT_NOTE_EN.get(t[0], '')) for t in B.TRAITS],
        relics=[dict(n=t[0], d1=t[1], t1=t[2], d2=t[3], t2=t[4], c=t[5], ct=t[6], cd=t[7], sit=t[8], note=t[9], noteEn=EN.RELIC_NOTE_EN.get(t[0], ''),
                     dot=B.RELIC_DOT.get(t[0], (0, ''))[0], dotk=B.RELIC_DOT.get(t[0], (0, ''))[1],
                     pen=B.RELIC_PEN.get(t[0], (0, ''))[0], penk=B.RELIC_PEN.get(t[0], (0, ''))[1],
                     clkn=B.RELIC_CLOCK.get(t[0], (0, 0))[0], clkp=B.RELIC_CLOCK.get(t[0], (0, 0))[1],
                     pwr=0, pwrk='') for t in B.RELICS],
        teamBuffs={k: dict(a=v[0], a4=v[1], capa=v[2], b=v[3], capb=v[4]) for k, v in B.TEAM_BUFFS.items()},
        dotKinds=list(B.DOT_KINDS),
        elems=list(B.ELEM_RU.values()),
        ramExclude=list(B.RAM_EXCLUDE),
        special=list(B.SPECIAL),
        renames={**B.RENAMES, **B.BUFF_RENAMES},   # сайт переносит сохранения игрока на новые имена
        # имена призывов для строк «↳ призыв» на сайте: t — призыв по циклу, k — за убийства
        summonNames={
            'Commander': {'t': 'Survey Corps Member'}, 'Usurper': {'t': 'Titan'},
            'Usurper (Founder)': {'t': '10 Wall Titan + Founding Titan'}, 'Dracula (Unholy King)': {'t': '15 Ghoul + 5 Ghoul Rider'},
            'Supreme Being (Sovereign)': {'k': 'Shade Birth'}, 'Jackal (Alpha)': {'t': 'Spirit Wolf'},
            'Iron Sentinel (Arsenal)': {'k': 'Drone'}, 'Elyssia': {'t': 'Abyssal Jelly'},
            'Elyssia (Abyssal)': {'t': 'Abyssal Jelly', 'k': 'Abyssal Eel'},
            'Shadow Sorcerer (Ritual)': {'t': 'Divine General', 'dg': 1},
        },
        atypes=['Single', 'AoE (Circle)', 'AoE (Cone)', 'AoE (Line)', 'AoE (Full)', '(нет данных)'],
        units=out_units,
    )
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    s = json.dumps(data, ensure_ascii=False, separators=(',', ':'))
    with open(OUT, 'w', encoding='utf-8') as f:
        f.write('/* Данные юнитов Anime Adventures — генерируется tools/export_web.py, руками не править */\n')
        f.write('window.AA_DATA = ' + s + ';\n')
    print('OK', OUT, len(out_units), 'юнитов', sum(len(u['rows']) for u in out_units), 'апгрейдов',
          f'{len(s) / 1024:.0f} КБ')


if __name__ == '__main__':
    main()

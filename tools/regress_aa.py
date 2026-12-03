"""Регрессия Anime Adventures: Excel-книга ↔ независимая проверка (check_book) ↔ сайт (web/aa/model.js).
Собирает книгу во временную папку, вписывает стресс-пример (уровни 1–110, DoT, призывы, Divine General,
скрытый множитель, бафы, команда), пересчитывает LibreOffice, запускает check_book и сверяет модель сайта со
столбцом Z «Апгрейдов», «Сравнением» и «Командой». Рабочую книгу и данные пользователя НЕ трогает.
Запуск: python -I tools/regress_aa.py   (нужны LibreOffice и node)"""
import json, os, subprocess, sys, tempfile

sys.stdout.reconfigure(encoding='utf-8')
TOOLS = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(TOOLS)
sys.path.insert(0, TOOLS)
import build_units as B
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci

SOFFICE = r'C:\Program Files\LibreOffice\program\soffice.exe'
WD, GR, CM, BA = 'Windsong ×4 (бесконечный баф)', 'Griffin (Reincarnation)', 'Commander ×4 (бесконечный баф)', 'Bloodcry (Fallen) — Bleed Amp ×5'
ZB = 'Zombie (Risen) ×4 (соло, макс.)'
ROWS = [('Shinobi (Eternal)', 105, (WD, GR)), ('Bloodcry (Fallen)', 110, (BA, CM)), ('Izo (Black Fire)', 73, (GR,)),
        ('Elyssia (Abyssal)', 88, (WD,)), ('Supreme Being (Sovereign)', None, (WD, GR, CM)), ('Iron Sentinel (Arsenal)', 100, (WD,)),
        ('Legendary Assassin (Prime)', 1, (CM, GR)), ('Shadow Sorcerer (Ritual)', 100, (WD, GR, ZB)), ('Ghost-kun (Bound)', 100, (GR,)),
        ('Toxic (Rage)', 110, (WD,)), ('Bleed Queen', 100, (BA, CM)), ('Senkuro (Six Tails)', 110, (WD, GR)), ('Phoenix (Mythic Flames)', 57, ())]
TEAM = [('Commander', 4), ('Windsong', 4), ('Shinobi (Eternal)', 1), ('Bloodcry (Fallen)', 1), ('Dracula (Unholy King)', 1), ('Cursed Lord', 1)]

VERIFY_JS = r"""
const fs = require('fs');
global.window = {}; eval(fs.readFileSync(process.argv[2] + '/units.js', 'utf8'));
const M = require(process.argv[2] + '/model.js'); const D = window.AA_DATA;
const X = JSON.parse(fs.readFileSync(process.argv[3], 'utf8'));
const by = Object.fromEntries(D.units.map(u => [u.n, u]));
const S = { lvl: String(X.B4), time: X.H3 };
const near = (a, b) => Math.abs((a || 0) - (b || 0)) <= 1e-6 * Math.max(1, Math.abs(b || 0));
let bad = 0;
for (const [n, upg, z] of X.upg) { const r = M.calc(D, by[n], { upg }, S); if (!near(r.dps, z)) { if (bad++ < 5) console.log('  апгрейд', n, upg, z, r.dps); } }
let cb = 0;
for (const c of X.cmp) {
  const r = M.calc(D, by[c.name], { upg: c.upg, lvl: c.lvl_in == null ? null : String(c.lvl_in), buffs: [c.b1, c.b2, c.b3, c.b4].filter(Boolean) }, S);
  const diff = ['dmg', 'dotdps', 'sumdps', 'dps', 'tot', 'dps0'].filter(k => typeof c[k] === 'number' && !near(r[k], c[k]));
  if (diff.length) { cb++; console.log('  сравнение', c.name, diff.map(k => `${k}: ${c[k]} vs ${r[k]}`).join('; ')); }
}
const given = M.teamBuffs(D, X.team.map(t => ({ name: t.name, cnt: t.cnt_in })));
let tb = 0;
for (const t of X.team) { const r = M.calc(D, by[t.name], { upg: t.upg, buffs: given }, S); if (!near(r.dps, t.dps)) { tb++; console.log('  команда', t.name, t.dps, r.dps); } }
console.log(`сайт ↔ книга: апгрейды ${X.upg.length} — расхождений ${bad}; сравнение ${X.cmp.length} — ${cb}; команда ${X.team.length} — ${tb}`);
process.exit(bad || cb || tb ? 1 : 0);
"""


def main():
    tmp = tempfile.mkdtemp(prefix='aa_regress_')
    book, out = os.path.join(tmp, 'AA.xlsx'), os.path.join(tmp, 'out')
    subprocess.run([sys.executable, '-I', os.path.join(TOOLS, 'build_units.py'), book], check=True, capture_output=True)
    wb = load_workbook(book)
    C, cc = wb['Сравнение'], B.CC
    for r in B.CMP_SLOTS:
        for k in B.CMP_INPUT:
            C[f'{cc[k]}{r}'] = None
    for r, (n, lv, bs) in zip(B.CMP_SLOTS, ROWS):
        C[f'{cc["name"]}{r}'] = n; C[f'{cc["lvl_in"]}{r}'] = lv
        for k, b in zip(('b1', 'b2', 'b3', 'b4'), bs):
            C[f'{cc[k]}{r}'] = b
    T, tk = wb['Команда'], B.TK
    for r in B.TEAM_ROWS:
        for k in ('name', 'upg', 'cnt_in'):
            T[f'{tk[k]}{r}'] = None
    for r, (n, c) in zip(B.TEAM_ROWS, TEAM):
        T[f'{tk["name"]}{r}'] = n; T[f'{tk["cnt_in"]}{r}'] = c
    wb['Настройки']['B4'] = '73'
    wb.save(book)
    subprocess.run([SOFFICE, f'-env:UserInstallation=file:///{tmp.replace(os.sep, "/")}/lo', '--headless', '--calc',
                    '--convert-to', 'xlsx', '--outdir', out, book], check=True, capture_output=True, timeout=600)
    rec = os.path.join(out, 'AA.xlsx')
    chk = subprocess.run([sys.executable, '-I', os.path.join(TOOLS, 'check_book.py'), rec], capture_output=True, text=True, encoding='utf-8')
    lines = [l for l in chk.stdout.splitlines() if any(w in l for w in ('ошибок формул', 'расхожд', 'сверено'))]
    print('книга ↔ проверка:', *lines, sep='\n  ')
    wb = load_workbook(rec, data_only=True)
    C, ccn = wb['Сравнение'], {k: ci(v) for k, v in B.CC.items()}
    cmp = []
    for r in B.CMP_SLOTS:
        g = lambda k: C.cell(r, ccn[k]).value
        if g('name'):
            cmp.append({k: g(k) for k in ('name', 'upg', 'lvl_in', 'b1', 'b2', 'b3', 'b4', 'dmg', 'dotdps', 'sumdps', 'dps', 'tot', 'dps0')})
    T, tkn = wb['Команда'], {k: ci(v) for k, v in B.TK.items()}
    team = [{k: T.cell(r, tkn[k]).value for k in ('name', 'upg', 'cnt_in', 'dps')} for r in B.TEAM_ROWS if T.cell(r, tkn['name']).value]
    A = wb['Апгрейды']
    upg = [[A.cell(r, 1).value, A.cell(r, 2).value, A.cell(r, 26).value or 0] for r in range(5, A.max_row + 1) if A.cell(r, 1).value]
    dump, js = os.path.join(tmp, 'x.json'), os.path.join(tmp, 'verify.js')
    json.dump({'cmp': cmp, 'team': team, 'upg': upg, 'B4': wb['Настройки']['B4'].value, 'H3': C['H3'].value},
              open(dump, 'w', encoding='utf-8'), ensure_ascii=False, default=str)
    open(js, 'w', encoding='utf-8').write(VERIFY_JS)
    v = subprocess.run(['node', js, os.path.join(ROOT, 'web', 'aa'), dump], capture_output=True, text=True, encoding='utf-8')
    print(v.stdout.strip())
    bad_book = any(('ошибок формул' in l and not l.rstrip().endswith('0 []')) or ('расхождений' in l and 'расхождений 0' not in l and ': 0' not in l)
                   for l in lines)
    ok = chk.returncode == 0 and v.returncode == 0 and not bad_book
    print('ИТОГ:', 'всё сходится' if ok else 'ЕСТЬ РАСХОЖДЕНИЯ', f'(временная папка {tmp})')
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()

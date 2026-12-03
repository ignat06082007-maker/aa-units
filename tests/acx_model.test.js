// Тесты расчётной модели Anime Crusaders X (web/acx/model.js). Запуск: node tests/acx_model.test.js
// Ожидаемые значения посчитаны вручную, а не повторяют код модели.
const M = require('../web/acx/model.js');
const D = {
  buffs: [
    { n: 'Mr. Champion (аура)', kind: 'Урон', v: 100, who: 'Physical', from: 'Mr. Champion' },
    { n: 'Useless Goddess (аура)', kind: 'Урон', v: 100, who: 'Magic', from: 'Useless Goddess' },
    { n: 'Sun God VS Dragon', kind: 'Урон', v: 50, who: 'Все', from: 'Sun God VS Dragon' },
    { n: 'Kaido x Luffy', kind: 'Урон', v: 50, who: 'Все', from: 'Kaido x Luffy' },
    { n: 'Hesia — скорость', kind: 'SPA', v: 15, who: 'Все', from: 'Hesia (Sacred Flame)' },
    { n: 'Mastermind', kind: 'Радиус', v: 25, who: 'Все', from: 'Mastermind' },
    { n: 'Seven Sins (герой)', kind: 'Крит', v: 50, who: 'Все', from: '' },
  ],
};
const phys = { n: 'P', place: 'Ground', types: ['Physical', 'Blaze'], cost: 1000 };
const mag = { n: 'M', place: 'Hill', types: ['Magic'], cost: 2000 };
const rows = [{ cost: 1000, dmg: 500, spa: 5, rng: 20 }, { cost: 3000, dmg: 1000, spa: 5, rng: 20 }];
let fail = 0, n = 0;
const eq = (name, got, exp, eps = 1e-9) => { n++; const ok = Math.abs(got - exp) <= eps * Math.max(1, Math.abs(exp)); if (!ok) { fail++; console.log('✗', name, 'получено', got, 'ожидалось', exp); } };
const c = (u, o, s) => M.calc(D, u, rows, o, s);

eq('базовый DPS = 1000/5', c(phys).dps, 200);
eq('цена = 1000 + 3000', c(phys).cost, 4000);
eq('DPS на 1000 = 200/4000×1000', c(phys).dpsk, 50);
eq('апгрейд 0: 500/5', c(phys, { upg: 0 }).dps, 100);
eq('цена постановки из справочника, если в строке 0 нет цены', M.calc(D, phys, [{ dmg: 10, spa: 1 }], {}, {}).cost, 1000);
eq('Agile I: SPA 5×0,9', c(phys, { trait: { spa_pct: 10 } }).spa, 4.5);
eq('Agile I: DPS 1000/4,5', c(phys, { trait: { spa_pct: 10 } }).dps, 1000 / 4.5);
eq('Crusader +300%: ×4', c(phys, { trait: { dmg_pct: 300 } }).dps, 800);
eq('Mr. Champion на Physical: ×2', c(phys, { buffs: ['Mr. Champion (аура)'] }).dps, 400);
eq('Mr. Champion на Magic: не действует', c(mag, { buffs: ['Mr. Champion (аура)'] }).dps, 200);
eq('Useless Goddess на Magic: ×2', c(mag, { buffs: ['Useless Goddess (аура)'] }).dps, 400);
eq('дубль бафа в строке — один раз', c(phys, { buffs: ['Sun God VS Dragon', 'Sun God VS Dragon'] }).dps, 300);
eq('сложение: 50% + 50% = ×2', c(phys, { buffs: ['Sun God VS Dragon', 'Kaido x Luffy'] }, { stack: 'add' }).dps, 400);
eq('перемножение: 1,5 × 1,5 = ×2,25', c(phys, { buffs: ['Sun God VS Dragon', 'Kaido x Luffy'] }, { stack: 'mul' }).dps, 450);
eq('Hesia −15% SPA: 5×0,85', c(phys, { buffs: ['Hesia — скорость'] }).spa, 4.25);
eq('Mastermind +25% дальности', c(phys, { buffs: ['Mastermind'] }).rng, 25);
eq('крит 20% × ×1,5: DPS ×1,1', c(phys, {}, {}).dps * 1.1, M.calc(D, phys, [{ cost: 1000, dmg: 500, spa: 5 }, { cost: 3000, dmg: 1000, spa: 5, crit: 20 }], {}, {}).dps);
eq('Seven Sins +50% крит: ×1,25', c(phys, { buffs: ['Seven Sins (герой)'] }).dps, 250);
eq('крит-урон +50% (×2) при 50% крита: ×1,5', c(phys, { buffs: ['Seven Sins (герой)'], own: { critdmg: 50 } }).dps, 300);
eq('крит не больше 100%', c(phys, { own: { crit: 150 } }).crit, 1);
eq('DoT 100% от удара: DPS ×2', M.calc(D, phys, [{ cost: 1, dmg: 1000, spa: 5, dot_pct: 100 }], {}, {}).dps, 400);
eq('DoT выключен', M.calc(D, phys, [{ cost: 1, dmg: 1000, spa: 5, dot_pct: 100 }], {}, { dot: false }).dps, 200);
eq('DoT от финального удара (с бафом ×2)', M.calc(D, phys, [{ cost: 1, dmg: 1000, spa: 5, dot_pct: 50 }], { buffs: ['Mr. Champion (аура)'] }, {}).dotdps, 200);
eq('летающие: Ground 1/3', c(phys, {}, { flying: true }).dps, 200 / 3);
eq('летающие: Hill ×1,5', c(mag, {}, { flying: true }).dps, 300);
eq('летающие: Hybrid с земли ×2/3', c({ ...phys, place: 'Hybrid' }, {}, { flying: true }).dps, 400 / 3);
eq('летающие: Hybrid с холма ×1', c({ ...phys, place: 'Hybrid' }, {}, { flying: true, hybridHill: true }).dps, 200);
eq('Boss Lair: дальность ×0,5', c(phys, {}, { boss: true }).rng, 10);
eq('Boss Lair: Single без штрафа', c(phys, {}, { boss: true }).dps, 200);
eq('Boss Lair: полный AoE −30%', M.calc(D, phys, [{ cost: 1, dmg: 1000, spa: 5, atk: 'AoE (Full)' }], {}, { boss: true }).dps, 140);
eq('Limit Break ×3: +9%', c(phys, {}, { lb: 3 }).dps, 218);
eq('реликвия Magic-урона на Physical-юните: не действует', c(phys, { relic: { dmg: 20, dmgFor: 'Magic' } }).dps, 200);
eq('реликвия урона «Все»: +20%', c(phys, { relic: { dmg: 20, dmgFor: 'Все' } }).dps, 240);
eq('реликвия по стихии юнита (Blaze): +20%', c(phys, { relic: { dmg: 20, dmgFor: 'Blaze' } }).dps, 240);
eq('цели AoE из строки: ×3', M.calc(D, phys, [{ cost: 1, dmg: 1000, spa: 5, targets: 3 }], {}, {}).dps, 600);
eq('цели по типу атаки из настроек', M.calc(D, phys, [{ cost: 1, dmg: 1000, spa: 5, atk: 'AoE (Circle)' }], {}, { targets: { 'AoE (Circle)': 2 } }).dps, 400);
eq('свои % (Wishes): урон +10%', c(phys, { own: { dmg: 10 } }).dps, 220);
eq('без бафов (dps0) не зависит от бафов', c(phys, { buffs: ['Mr. Champion (аура)'] }).dps0, 200);
eq('прирост от бафов +100%', c(phys, { buffs: ['Mr. Champion (аура)'] }).gain, 1);
eq('урон за бой 60 с: атаки в 0, 5 … 60 = 13 ударов × 1000', c(phys).tot, 13000);
// DoT: своя длительность, складывается / обновляется
const dr = (o) => [{ cost: 1, dmg: 1000, spa: 5, dot_pct: 100, ...o }];
eq('DoT складывается: 1000 / SPA 5', M.calc(D, phys, dr({ dot_dur: 10 }), {}, {}).dotdps, 200);
eq('DoT не складывается, длительность 10 > SPA: 1000 / 10', M.calc(D, phys, dr({ dot_dur: 10, dot_stack: false }), {}, {}).dotdps, 100);
eq('DoT не складывается, длительность 3 < SPA: 1000 / 5', M.calc(D, phys, dr({ dot_dur: 3, dot_stack: false }), {}, {}).dotdps, 200);
eq('за бой, складывается, 10 с: 11 полных + половина = 11 500', M.calc(D, phys, dr({ dot_dur: 10 }), {}, {}).totDot, 11500);
eq('за бой, обновляется, 10 с: 1000/10 × 60 = 6000', M.calc(D, phys, dr({ dot_dur: 10, dot_stack: false }), {}, {}).totDot, 6000);
eq('dot_stack строкой "false" тоже выключает', M.calc(D, phys, dr({ dot_dur: 10, dot_stack: 'false' }), {}, {}).dotdps, 100);
// дебафф цели: время действия = длительность / SPA
const db = (o) => [{ cost: 1, dmg: 1000, spa: 5, deb_pct: 20, deb_for: 'Physical', ...o }];
eq('свой дебафф 20% на 2,5 с при SPA 5 → +10%', M.calc(D, phys, db({ deb_dur: 2.5 }), {}, {}).dps, 220);
eq('свой дебафф дольше SPA → +20%', M.calc(D, phys, db({ deb_dur: 9 }), {}, {}).dps, 240);
eq('свой дебафф Physical на Magic-юните не действует', M.calc(D, mag, db({ deb_dur: 9 }), {}, {}).dps, 200);
const td = M.teamDebuffs(D, [{ name: 'X', cnt: 2, row: { spa: 5, deb_pct: 40, deb_for: 'Magic', deb_dur: 10 } }, { name: 'Y', cnt: 0, row: { spa: 5, deb_pct: 50 } }]);
n++; if (td.length !== 1 || td[0].n !== 'Дебафф: X') { fail++; console.log('✗ дебаффы команды', td); }
eq('дебафф Magic от команды: Magic-юнит ×1,4', c(mag, { buffs: td }).dps, 280);
eq('дебафф Magic от команды: Physical-юнит без изменений', c(phys, { buffs: td }).dps, 200);
eq('свой дебафф не дублируется с командным', M.calc(D, { ...mag, n: 'X' }, [{ cost: 1, dmg: 1000, spa: 5, deb_pct: 40, deb_for: 'Magic', deb_dur: 10 }], { buffs: td }, {}).dps, 280);
eq('SPA не падает ниже 10% от исходной', c(phys, { own: { spa: 99 }, trait: { spa_pct: 99 } }).spa, 5 * 0.1 * 0.1);
n++; if (!c(phys, {}, {}).dps || !M.calc(D, phys, [], {}, {}).nodata) { fail++; console.log('✗ нет цифр → nodata'); }
n++; if (!M.calc(D, phys, [{ dmg: 'abc', spa: 5, cost: 1 }], {}, {}).nodata) { fail++; console.log('✗ текст вместо урона → нет цифр'); }
// найдено проверкой: номера апгрейдов не сдвигаются пустыми строками
const gap = [{ cost: 1000, dmg: 500, spa: 5 }, {}, { cost: 2000, dmg: 900, spa: 5 }, { cost: 3000, dmg: 1500, spa: 5 }];
eq('пустая строка в середине: апгрейд 2 = своя строка', M.calc(D, phys, gap, { upg: 2 }, {}).dps, 180);
eq('пустая строка в середине: макс. = 3', M.calc(D, phys, gap, {}, {}).maxUpg, 3);
eq('пустая строка в середине: цена до 3 = 6000', M.calc(D, phys, gap, {}, {}).cost, 6000);
eq('пустые строки в конце не становятся «макс.»', M.calc(D, phys, [...rows, {}, {}], {}, {}).upg, 1);
eq('пустая постановка → цена из справочника', M.calc(D, phys, [{}, { cost: 3000, dmg: 1000, spa: 5 }], {}, {}).cost, 4000);
eq('крит не уходит в минус', c(phys, { own: { crit: -50 } }).crit, 0);
eq('{n, m: 0} — баф не действует', c(phys, { buffs: [{ n: 'Sun God VS Dragon', m: 0 }] }).dps, 200);
eq('строка и {n} одного бафа — один раз', c(phys, { buffs: ['Sun God VS Dragon', { n: 'Sun God VS Dragon', m: 1 }] }).dps, 300);
const D2 = { buffs: [{ n: 'G — дебафф', kind: 'Урон', v: 30, who: 'Magic', from: 'G', deb: true }] };
const g = { n: 'G', types: ['Magic'] }, gRows = [{ cost: 1, dmg: 1000, spa: 5, deb_pct: 30, deb_for: 'Magic', deb_dur: 15 }];
eq('свой дебафф + такой же статичный баф: один раз', M.calc(D2, g, gRows, { buffs: ['G — дебафф'] }, {}).dps, 260);
const tb2 = M.teamBuffs(D2, [{ name: 'G', cnt: 1, row: gRows[0] }]);
n++; if (tb2.length !== 0) { fail++; console.log('✗ статичный дебафф не нужен, когда вписан свой', tb2); }
n++; if (M.tiers([5, 0, 3]).join() !== '—,—,—') { fail++; console.log('✗ тиры при <3 юнитов', M.tiers([5, 0, 3])); }
n++; if (M.calc(D, phys, 'abc', {}, {}).nodata !== true) { fail++; console.log('✗ rows не массив'); }
// команда: аура не стакается с копией
const tb = M.teamBuffs(D, [{ name: 'Mr. Champion', cnt: 3 }, { name: 'Sun God VS Dragon', cnt: 0 }, { name: 'Hesia (Sacred Flame)', cnt: 1 }]);
n++; if (JSON.stringify(tb.map(x => [x.n, x.m])) !== JSON.stringify([['Mr. Champion (аура)', 1], ['Hesia — скорость', 1]])) { fail++; console.log('✗ бафы команды', tb); }
eq('3 копии Mr. Champion = один баф ×2', c(phys, { buffs: tb }).dps, 200 * 2 / 0.85);
// найдено вторым кругом проверки
const loopTot = (dot, spa, dur, T) => { const nat = Math.floor(T / spa) + 1; let s = 0; for (let k = 0; k < nat; k++) s += dot * (dur > 0 ? Math.min(1, (T - k * spa) / dur) : 1); return s; };
for (const [spa, dur, T] of [[5, 10, 60], [5, 8, 12], [3, 7, 1], [2.5, 0, 30], [7, 3, 60], [1, 100, 60], [4, 4, 4]]) {
  const r = M.calc(D, phys, [{ cost: 1, dmg: 1000, spa, dot_pct: 100, dot_dur: dur }], {}, { time: T });
  eq(`DoT за бой формулой = циклом (SPA ${spa}, ${dur} с, ${T} с)`, r.totDot, loopTot(1000, spa, dur, T), 1e-9);
}
{ const t0 = Date.now(); M.calc(D, phys, [{ cost: 1, dmg: 1000, spa: 1e-9, dot_pct: 100, dot_dur: 5 }], {}, { time: 1e12 }); n++; if (Date.now() - t0 > 200) { fail++; console.log('✗ огромные числа вешают расчёт'); } }
const Dn = { buffs: [{ n: 'минус', kind: 'Урон', v: -300, who: 'Все' }, { n: 'минус крит', kind: 'КритУрон', v: -500, who: 'Все' }] };
n++; if (!(M.calc(Dn, phys, rows, { buffs: ['минус'] }, {}).dps >= 0)) { fail++; console.log('✗ отрицательный баф урона → DPS < 0'); }
n++; if (!(M.calc(Dn, phys, rows, { buffs: ['минус крит'], own: { crit: 50 } }, {}).dps >= 200 - 1e-9)) { fail++; console.log('✗ отрицательный крит-урон уменьшил DPS ниже без-критного'); }
const Da = { buffs: [{ n: 'A — Magic', kind: 'Урон', v: 50, who: 'Magic', from: 'A', fromAlt: ['A (Evo)'] }] };
n++; if (M.teamBuffs(Da, [{ name: 'A (Evo)', cnt: 1 }]).length !== 1) { fail++; console.log('✗ эволюция не даёт ауру базовой формы'); }

// уровень: вики игры даёт урон на Lv 1, рост ×1,02266 за уровень (Yuji 130 → 223/390/683/1.2K)
const yu = [130, 223, 390, 683, 1200], yl = [1, 25, 50, 75, 100];
yl.forEach((L, i) => { n++; const v = 130 * M.lvlMul(L); if (Math.abs(v - yu[i]) > (L === 100 ? 50 : 0.6)) { fail++; console.log('✗ уровень', L, v, yu[i]); } });
n++; { const a = M.calc(D, phys, rows, {}, {}).dps, b = M.calc(D, phys, rows, { wiki: true }, { lvl: 100 }).dps; if (Math.abs(b / a - M.lvlMul(100)) > 1e-9) { fail++; console.log('✗ уровень 100 из настроек не применился', a, b); } }
n++; { const a = M.calc(D, phys, rows, {}, { lvl: 100 }).dps, b = M.calc(D, phys, rows, {}, {}).dps; if (a !== b) { fail++; console.log('✗ свои цифры игрока не должны пересчитываться на уровень'); } }
n++; { const a = M.calc(D, phys, rows, { wiki: true, lvl: 50 }, { lvl: 100 }).dps, b = M.calc(D, phys, rows, { wiki: true }, { lvl: 50 }).dps; if (Math.abs(a - b) > 1e-9) { fail++; console.log('✗ уровень юнита не важнее общего'); } }
n++; { const a = M.calc(D, phys, rows, { wiki: true, lvl: 'abc' }, { lvl: -5 }).dps, b = M.calc(D, phys, rows, {}, {}).dps; if (Math.abs(a - b) > 1e-9) { fail++; console.log('✗ мусорный уровень должен давать Lv 1'); } }

// свои пассивки/активки юнита (opt.self)
n++; { const a = M.calc(D, phys, rows, {}, {}).dps, b = M.calc(D, phys, rows, { self: [{ kind: 'Урон', v: 25 }] }, {}).dps; if (Math.abs(b / a - 1.25) > 1e-9) { fail++; console.log('✗ свой +25% урона', a, b); } }
n++; { const a = M.calc(D, phys, rows, {}, {}).dps, b = M.calc(D, phys, rows, { self: [{ kind: 'SPA', v: 50 }] }, {}).dps; if (!(b > a * 1.9)) { fail++; console.log('✗ свой −50% SPA должен почти удваивать DPS', a, b); } }
n++; { const a = M.calc(D, phys, rows, { self: [{ kind: 'Урон', v: 25 }], buffs: [] }, { stack: 'add' }).dps, b = M.calc(D, phys, rows, { self: [{ kind: 'Урон', v: 25 }, { kind: 'Урон', v: 25 }] }, {}).dps; if (!(b > a)) { fail++; console.log('✗ два своих бафа складываются'); } }
n++; { const a = M.calc(D, phys, rows, { self: [null, 5, { kind: 'Чушь', v: 99 }, { kind: 'Урон', v: 'abc' }] }, {}).dps, b = M.calc(D, phys, rows, {}, {}).dps; if (Math.abs(a - b) > 1e-9) { fail++; console.log('✗ мусор в self не должен менять DPS'); } }
console.log(`ACX модель: ${n - fail}/${n} тестов прошло`);
process.exit(fail ? 1 : 0);

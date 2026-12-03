/* Расчётная модель Anime Crusaders X — отдельная от Anime Adventures (ничего не берёт из её файлов).
   Цифры юнитов вписываются из игры «как на экране» (уже с уровнем игрока), поэтому множителя уровня здесь нет.
   Работает в браузере (window.ACXModel) и в Node (require) — для тестов. */
(function (root) {
  'use strict';

  const DEFAULT_SETTINGS = {
    critMult: 1.5,     // множитель крита (в справочниках не указан; ×1,5 — догадка по Undead Knight: +50% → ×2)
    stack: 'add',      // бафы саппортов: 'add' — проценты складываются, 'mul' — перемножаются (в игре не подтверждено)
    lb: 0,             // юнитов с Limit Break в команде: +3% урона за каждого
    lvl: 1,            // уровень юнитов для встроенных цифр (вики игры даёт урон на Lv 1)
    dot: true,         // учитывать DoT
    flying: false,     // цель летающая: Ground 33,3%, Hybrid 66,6% (с холма 100%), Hill 150%
    hybridHill: false, // Hybrid стоит на холме
    boss: false,       // Boss Lair: дальность ×0,5, юниты с полным AoE −30% урона
    time: 60,          // время боя для «урона за бой», с
    targets: {},       // тип атаки → целей под ударом (по умолчанию 1)
  };
  const FLY = { Ground: 1 / 3, Hill: 1.5 };   // Hybrid — отдельно (с холма или с земли)
  // Рост урона с уровнем (вики игры, Yuji: 130 → 223 / 390 / 683 / 1.2K на Lv 25/50/75/100): урон × 1,02266^(ур.−1)
  const LVL_GROWTH = 1.02266;
  const lvlMul = lvl => Math.pow(LVL_GROWTH, Math.max(1, Math.min(200, num(lvl) || 1)) - 1);

  const num = v => { const n = typeof v === 'number' ? v : parseFloat(String(v ?? '').replace(',', '.')); return isFinite(n) ? n : 0; };

  /* Сумма бафов вида kind, подходящих юниту. names — строки (бафы строки «Сравнения», дубли — один раз)
     или {n, m} (бафы от команды: m — сколько раз, ауры не стакаются с копией — m уже ограничен).
     match — типы урона юнита (['Physical','Blaze']): баф с who = 'Все' или одним из типов. */
  function buffList(D, names, kind, types) {
    const seen = new Set(), out = [];
    const by0 = D._buffBy || (D._buffBy = Object.fromEntries((D.buffs || []).map(b => [b.n, b])));
    const by = D._dyn ? Object.assign({}, by0, D._dyn) : by0;
    for (const x of Array.isArray(names) ? names : []) {
      const it = typeof x === 'string' ? { n: x, m: 1 } : x;
      if (!it || typeof it !== 'object' || typeof it.n !== 'string' || !it.n) continue;
      if (seen.has(it.n)) continue;
      seen.add(it.n);
      const b = by[it.n];
      if (!b || b.kind !== kind) continue;
      if (types && b.who !== 'Все' && !types.includes(b.who)) continue;
      const m = it.m == null || it.m === '' ? 1 : Math.max(0, Math.floor(num(it.m)));
      for (let i = 0; i < Math.min(m, 50); i++) out.push(num(b.v));
    }
    return out;
  }
  // последний апгрейд, у которого вписаны урон и SPA (пустые строки «+ апгрейд» в конце не становятся «макс.»)
  function lastUpg(rows) {
    for (let i = (Array.isArray(rows) ? rows.length : 0) - 1; i >= 0; i--) if (rows[i] && num(rows[i].dmg) > 0 && num(rows[i].spa) > 0) return i;
    return -1;
  }

  // проценты бафов → итоговый % (сложение или перемножение — настройка)
  function combine(list, mode) {
    if (mode === 'mul') return (list.reduce((a, v) => a * (1 + v / 100), 1) - 1) * 100;
    return list.reduce((a, v) => a + v, 0);
  }

  // реликвия игрока (свой ролл): бонус урона — если «для типа» пусто/«Все» или совпадает с типом урона юнита
  function relicFx(rel, types) {
    if (!rel) return { dmg: 0, spa: 0, rng: 0, crit: 0, critdmg: 0, dot: 0 };
    const fits = !rel.dmgFor || rel.dmgFor === 'Все' || (types || []).includes(rel.dmgFor);
    return { dmg: fits ? num(rel.dmg) : 0, spa: num(rel.spa), rng: num(rel.rng), crit: num(rel.crit), critdmg: num(rel.critdmg), dot: num(rel.dot) };
  }

  /* Расчёт одного юнита.
     u — юнит справочника {n, place, types, cost}; rows — апгрейды [{cost, dmg, spa, rng, targets, atk, crit,
            dot_pct, dot_dur, dot_stack, deb_pct, deb_for, deb_dur}], строка 0 — постановка.
            dot_pct — % финального удара, который DoT наносит за всё действие; dot_dur — длительность, с;
            dot_stack — складываются ли DoT от разных атак (по умолчанию да); deb_* — дебафф цели: +deb_pct% урона
            для типа deb_for на deb_dur с (время действия = длительность / SPA, не больше 100%).
     opt: { upg (null = последний), buffs: [имена или {n,m}], trait: объект трейта, relic: объект реликвии,
            own: {dmg, spa, rng, crit, critdmg} — свои % (Wishes, перки), passive: true,
            self: [{kind, v}] — включённые пассивки/активки самого юнита (v уже с учётом стаков и доли времени) }  */
  function calc(D, u, rows, opt, S) {
    S = Object.assign({}, DEFAULT_SETTINGS, S || {});
    opt = opt || {};
    rows = (Array.isArray(rows) ? rows : []).map(r => r && typeof r === 'object' ? r : {});
    const last = lastUpg(rows);
    if (last < 0) return { nodata: true, upg: 0, maxUpg: -1 };
    const upg = opt.upg == null || opt.upg === '' ? last : Math.max(0, Math.min(parseInt(opt.upg, 10) || 0, rows.length - 1));
    const row = rows[upg];
    const types = Array.isArray(u.types) ? u.types : [];
    const tr = opt.trait || {}, rl = relicFx(opt.relic, types), own = opt.own || {};
    const B = opt.buffs || [];

    // цена: строка 0 — постановка (если не вписана — цена из справочника), дальше — цены шагов
    let cost = 0;
    for (let i = 0; i <= upg; i++) cost += i === 0 && !num(rows[0].cost) ? num(u.cost) : num(rows[i].cost);

    // свой дебафф цели (враг получает +X% урона): обновляется каждой атакой → доля времени = длительность / SPA
    const debUp = num(row.deb_pct) > 0 && num(row.spa) > 0 ? Math.min(1, num(row.deb_dur) > 0 ? num(row.deb_dur) / num(row.spa) : 1) : 0;
    const ownDeb = debUp && (!row.deb_for || row.deb_for === 'Все' || types.includes(row.deb_for)) ? num(row.deb_pct) * debUp : 0;
    const bdList = buffList(D, B, 'Урон', types);
    // свой дебафф не дублируем, если такой же уже пришёл от команды (тот же юнит)
    const by = D._buffBy || {};
    const sameSrc = (B || []).some(x => x && ((x.dyn && x.from === u.n) || (by[typeof x === 'string' ? x : x.n] || {}).deb && (by[typeof x === 'string' ? x : x.n] || {}).from === u.n));
    if (ownDeb && !sameSrc) bdList.push(ownDeb);
    // свои пассивки/активки юнита (включены в карточке): {kind, v} — v уже × стаки × доля времени
    const selfOf = k => (Array.isArray(opt.self) ? opt.self : []).filter(e => e && e.kind === k).map(e => num(e.v));
    bdList.push(...selfOf('Урон'));
    const bd = combine(bdList, S.stack);
    const bs = combine(buffList(D, B, 'SPA').concat(selfOf('SPA')), 'add');
    const br = combine(buffList(D, B, 'Радиус').concat(selfOf('Радиус')), 'add');
    const bc = combine(buffList(D, B, 'Крит').concat(selfOf('Крит')), 'add');
    const bcd = combine(buffList(D, B, 'КритУрон').concat(selfOf('КритУрон')), 'add');
    const bdot = combine(buffList(D, B, 'DoT').concat(selfOf('DoT')), 'add');

    const lbm = 1 + 0.03 * Math.max(0, Math.min(7, num(S.lb)));
    const fly = !S.flying ? 1 : u.place === 'Hybrid' ? (S.hybridHill ? 1 : 2 / 3) : (FLY[u.place] ?? 1);
    const atk = row.atk || 'Single';
    const bossAoe = S.boss && /full/i.test(atk) ? 0.7 : 1;

    // свой урон (Wishes/перки) × трейт × реликвия × Limit Break × летающие × Boss Lair — отдельные множители; бафы — свой множитель
    const pos1 = x => Math.max(0, 1 + x / 100);
    const mul0 = pos1(num(own.dmg)) * pos1(num(tr.dmg_pct)) * pos1(rl.dmg) * lbm * fly * bossAoe;
    const mulx = mul0 * Math.max(0, 1 + bd / 100);
    const spaOf = b => num(row.spa) * Math.max(0.1, 1 - num(own.spa) / 100) * Math.max(0.1, 1 - num(tr.spa_pct) / 100)
      * Math.max(0.1, 1 - rl.spa / 100) * Math.max(0.1, 1 - b / 100);
    const spa = spaOf(bs), s0 = spaOf(0);
    const rng = num(row.rng) * (1 + (num(own.rng) + num(tr.range_pct) + rl.rng + br) / 100) * (S.boss ? 0.5 : 1);
    const tg = num(row.targets) > 0 ? num(row.targets) : (S.targets && S.targets[atk] != null ? num(S.targets[atk]) : 1);

    const crit0 = Math.max(0, Math.min(1, (num(row.crit) + num(own.crit) + num(tr.crit_pct) + rl.crit) / 100));
    const crit = Math.max(0, Math.min(1, crit0 + bc / 100));
    const cm0 = Math.max(1, num(S.critMult) + (num(own.critdmg) + num(tr.crit_dmg_pct) + rl.critdmg) / 100);
    const cm = Math.max(1, cm0 + bcd / 100);

    // opt.wiki — цифры из вики игры (урон на Lv 1) → пересчёт на уровень; свои цифры игрока — «как в игре», без пересчёта
    const lm = opt.wiki ? lvlMul(opt.lvl != null && opt.lvl !== '' ? opt.lvl : S.lvl) : 1;
    const E = num(row.dmg) * lm;
    const dmg = E * mulx, d0 = E * mul0;
    // DoT (поджог/кровотечение) — % от финального удара за всё действие; своя длительность у каждого юнита.
    // Складывается: каждая атака вешает новый экземпляр → DPS = за атаку / SPA. Не складывается (обновляет таймер):
    // одновременно один экземпляр → DPS = за действие / max(SPA, длительность).
    const dotp = num(row.dot_pct) / 100, dur = num(row.dot_dur), stack = row.dot_stack !== false && row.dot_stack !== 'false';
    const amp = rl.dot + bdot;
    const dotatk = S.dot ? dmg * dotp * Math.max(0, 1 + amp / 100) : 0;
    const dotPer = (x, sp) => sp > 0 ? x / (stack ? sp : Math.max(sp, dur)) : 0;
    const dotdps = dotPer(dotatk, spa) * tg;
    const hitdps = spa > 0 ? dmg / spa * (1 + crit * (cm - 1)) * tg : 0;
    const dps = hitdps + dotdps;
    const dps0 = s0 > 0 ? (d0 / s0 * (1 + crit0 * (cm0 - 1)) + (S.dot ? dotPer(d0 * dotp * (1 + rl.dot / 100), s0) : 0)) * tg : 0;
    // урон за бой T: атаки в 0, SPA, 2·SPA…; DoT, не дотикавший к концу боя, считается только прошедшей частью
    const T = Math.min(36000, Math.max(0, num(S.time)));
    const nat = spa > 0 ? Math.floor(T / spa) + 1 : 0;
    const totHit = nat * dmg * (1 + crit * (cm - 1)) * tg;
    let totDot = 0;
    if (dotatk > 0 && nat) {
      if (stack || dur <= spa) {
        // атаки k = 0…nat−1 в момент k·SPA; экземпляр k успевает долю min(1, (T − k·SPA) / dur)
        if (dur <= 0) totDot = dotatk * nat;
        else {
          const nfull = dur > T ? 0 : Math.min(nat, Math.floor((T - dur) / spa) + 1);   // дотикали полностью
          const m = nat - nfull, sumK = (nfull + nat - 1) * m / 2;                     // остальные — частично
          totDot = dotatk * (nfull + Math.max(0, (m * T - spa * sumK) / dur));
        }
      } else totDot = dotatk / dur * T;      // один обновляемый экземпляр тикает весь бой
      totDot *= tg;
    }
    return {
      upg, maxUpg: rows.length - 1, row, cost, dmg, maxhit: dmg * (crit > 0 ? cm : 1), spa, rng, tg, crit, cm,
      dotatk, dotdps, hitdps, dps, dpsk: cost > 0 ? dps / cost * 1000 : 0, dps0, gain: dps0 ? dps / dps0 - 1 : 0,
      tot: totHit + totDot, totHit, totDot, nat, fly, lbm, lm, bossAoe, bd, ownDeb, debUp, dotStack: stack, dotDur: dur,
    };
  }

  /* Дебаффы цели от юнитов команды (их цифры: deb_pct / deb_for / deb_dur) → бафы «Урон» для всех подходящих.
     members: [{name, cnt, row}] — row: строка апгрейда, на котором стоит юнит. Копии одного юнита не стакаются. */
  function teamDebuffs(D, members) {
    const out = [], seen = new Set();
    D._dyn = {};
    for (const m of members || []) {
      const r = m.row || {};
      if (num(m.cnt) <= 0 || !(num(r.deb_pct) > 0) || seen.has(m.name)) continue;
      seen.add(m.name);
      const up = num(r.spa) > 0 ? Math.min(1, num(r.deb_dur) > 0 ? num(r.deb_dur) / num(r.spa) : 1) : 0;
      const n = `Дебафф: ${m.name}`;
      D._dyn[n] = { n, kind: 'Урон', v: num(r.deb_pct) * up, who: r.deb_for || 'Все', from: m.name };
      out.push({ n, m: 1, from: m.name, dyn: true });
    }
    return out;
  }

  // тир по месту в рейтинге среди юнитов с DPS > 0: S ≥ 90%, A ≥ 70%, B ≥ 40%, C ≥ 15%, иначе D
  function tiers(values) {
    const pos = values.filter(v => v > 0).sort((a, b) => b - a), n = pos.length;
    return values.map(v => {
      if (!(v > 0) || n < 3) return '—';
      const p = (n - (pos.indexOf(v) + 1)) / Math.max(1, n - 1);
      return p >= 0.9 ? 'S' : p >= 0.7 ? 'A' : p >= 0.4 ? 'B' : p >= 0.15 ? 'C' : 'D';
    });
  }

  /* Бафы от команды: юниты-источники аур (buff.from). Ауры не стакаются с копией самой себя → m = 1. */
  function teamBuffs(D, members) {
    const out = [];
    const have = new Set((members || []).filter(m => num(m.cnt) > 0).map(m => m.name));
    const ownDeb = new Set((members || []).filter(m => num(m.cnt) > 0 && m.row && num(m.row.deb_pct) > 0).map(m => m.name));
    for (const b of D.buffs || []) {
      const src = [b.from, ...(Array.isArray(b.fromAlt) ? b.fromAlt : [])].find(x => x && have.has(x));
      if (src && !(b.deb && ownDeb.has(src))) out.push({ n: b.n, m: 1, from: src });
    }
    return out;
  }

  const api = { calc, lvlMul, LVL_GROWTH, lastUpg, tiers, teamBuffs, teamDebuffs, buffList, combine, relicFx, num, DEFAULT_SETTINGS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ACXModel = api;
})(typeof window !== 'undefined' ? window : globalThis);

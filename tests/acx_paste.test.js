// Тест «Вставить списком» (parseBulk из web/acx/index.html). Запуск: node tests/acx_paste.test.js
const fs = require('fs'), path = require('path');
const html = fs.readFileSync(path.join(__dirname, '..', 'web', 'acx', 'index.html'), 'utf8');
const js = html.split('<script>').slice(1).map(x => x.split('</script>')[0]).pop();
const src = js.slice(js.indexOf('function parseBulk'), js.indexOf('function statInput'));
const parseBulk = new Function('L', src + '; return parseBulk;')(() => true);
const ok = {
  'Upg0: 1500,120,5,20': [1500, 120, 5, 20], 'Upg1 2500 250 4.8': [2500, 250, 4.8], 'Апгрейд 2: 3000 900 5 22': [3000, 900, 5, 22],
  'Lv 3 - 100 200': [100, 200], '2500\t250\t4,8\t21': [2500, 250, 4.8, 21], '4000; 600; 4.5': [4000, 600, 4.5],
  '1500 120 5 20': [1500, 120, 5, 20], '1500,120': [1500, 120], '1e3 5': [1000, 5], '  700   80  ': [700, 80],
};
let fail = 0, n = 0;
for (const [t, exp] of Object.entries(ok)) {
  n++; const r = parseBulk(t).rows;
  const got = r ? [r[0].cost, r[0].dmg, r[0].spa, r[0].rng].filter(v => v !== undefined) : null;
  if (JSON.stringify(got) !== JSON.stringify(exp)) { fail++; console.log('✗', JSON.stringify(t), 'получено', JSON.stringify(got), 'ожидалось', JSON.stringify(exp)); }
}
for (const t of ['1500 abc', '-5 10', '7', '', '1500 120\nоднo', '1,500 120 5', '1 2 3 4 5', '0x10 5']) { n++; if (!parseBulk(t).error) { fail++; console.log('✗ должно отклоняться:', JSON.stringify(t)); } }
n++; if (parseBulk('1 2\n3 4\n5 6').rows.length !== 3) { fail++; console.log('✗ несколько строк'); }
console.log(`ACX вставка списком: ${n - fail}/${n} тестов прошло`);
process.exit(fail ? 1 : 0);

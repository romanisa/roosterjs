import fs from 'fs';
import fixtures from '../fixtures/corpus.mjs';
const res = JSON.parse(fs.readFileSync(new URL('../results/results.json', import.meta.url)));
for (const id of process.argv.slice(2)) {
  const f = fixtures.find(x => x.id == id), r = res.find(x => x.id == id);
  console.log(`===== ${id}: ${f.title}`);
  for (const c of r.checks.filter(c => !c.pass)) { const e = (f.checks.find(x => x[0] == c.name) || [])[1]; console.log(' FAIL', c.name, c.detail ? '|' + c.detail : '', e ? '\n    expr: ' + e : ''); }
  const m = f.html.match(/<!--StartFragment-->([\s\S]*)<!--EndFragment-->/) || f.html.match(/<body[^>]*>([\s\S]*)<\/body>/) || [0, f.html];
  if (process.env.SRC) console.log('--- SRC\n' + m[1].slice(0, +process.env.SRC));
  console.log('--- OUT\n' + r.outputHtml.slice(0, +(process.env.OUT || 2500)));
}

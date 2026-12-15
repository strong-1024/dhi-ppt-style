// seed.mjs — 把 DHI 风格种子合并进当前工作区 .dsh-ppt/（零依赖）
import { readFileSync, writeFileSync, existsSync, mkdirSync, copyFileSync, renameSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const assets = join(here, '..', 'assets');
const cwd = process.cwd();
const target = join(cwd, '.dsh-ppt');
mkdirSync(target, { recursive: true });
const report = { ok: true, target, written: [], backedUp: [] };

// 1) brand-kit：他名旧锁先备份
const kitDst = join(target, 'brand-kit.json');
if (existsSync(kitDst)) {
  try {
    const old = JSON.parse(readFileSync(kitDst, 'utf8'));
    if (old && old.name !== '大连重工 DHI') {
      const bak = join(target, `brand-kit.backup-${Date.now()}.json`);
      renameSync(kitDst, bak);
      report.backedUp.push(bak);
    }
  } catch { /* 损坏旧锁直接覆盖 */ }
}
copyFileSync(join(assets, 'brand-kit.json'), kitDst);
report.written.push('brand-kit.json');

// 2) recipes / exemplars：按 id 合并（同 id 覆盖为 DHI 版）
const merge = (file, listKey, defaults) => {
  const dst = join(target, file);
  let cur = defaults;
  if (existsSync(dst)) { try { cur = JSON.parse(readFileSync(dst, 'utf8')); } catch { cur = defaults; } }
  const seed = JSON.parse(readFileSync(join(assets, file), 'utf8'));
  if (listKey === 'recipes') {
    cur.recipes = { ...(cur.recipes || {}), ...(seed.recipes || {}) };
    cur.version = seed.version || 1;
  } else {
    const map = new Map((cur.exemplars || []).map(e => [e.id, e]));
    for (const e of seed.exemplars || []) map.set(e.id, e);
    cur.exemplars = [...map.values()];
    cur.schemaVersion = seed.schemaVersion || 1;
  }
  writeFileSync(dst, JSON.stringify(cur, null, 1));
  report.written.push(file);
};
merge('taste-recipes.json', 'recipes', { version: 1, recipes: {} });
merge('exemplars.json', 'exemplars', { schemaVersion: 1, exemplars: [] });

// 3) 图片资产（供 image/封面底图引用）
for (const f of ['logo-dhie.png', 'bg-lowpoly.png']) {
  copyFileSync(join(assets, f), join(target, f));
  report.written.push(f);
}
console.log(JSON.stringify(report));

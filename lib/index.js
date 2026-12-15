import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { join } from 'node:path';

export const name = 'dhi-ppt-style';
export const inject = ['skills'];

const SKILL_DIR = fileURLToPath(new URL('../skills/dhi-ppt-style/', import.meta.url));

function unquoteYamlScalar(value) {
  const t = value.trim();
  if ((t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
    return t.slice(1, -1).replace(/\\"/g, '"').replace(/\\n/g, '\n').trim();
  }
  return t;
}
function parseSkillFile(text) {
  const normalized = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n');
  const match = /^---[ \t]*\n([\s\S]*?)\n---[ \t]*\n?/.exec(normalized);
  if (!match) return { name: '', description: '', content: normalized };
  let name = '', description = '';
  for (const rawLine of match[1].split('\n')) {
    const km = /^([A-Za-z][A-Za-z0-9_-]*):[ \t]*(.*)$/.exec(rawLine.trim());
    if (!km) continue;
    if (km[1] === 'name') name = unquoteYamlScalar(km[2]);
    else if (km[1] === 'description') description = unquoteYamlScalar(km[2]);
  }
  return { name, description, content: normalized.slice(match[0].length).trimStart() };
}

export function apply(ctx) {
  const parsed = parseSkillFile(readFileSync(join(SKILL_DIR, 'SKILL.md'), 'utf8'));
  if (!parsed.name || !parsed.description || !parsed.content) {
    throw new Error('dhi-ppt-style：SKILL.md frontmatter 不完整（name/description/content 均不能为空）');
  }
  const dispose = ctx.skills.register({
    ...parsed,
    resourceBase: { kind: 'directory', path: SKILL_DIR },
    source: 'runtime',
  });
  ctx.effect?.(() => dispose);
}

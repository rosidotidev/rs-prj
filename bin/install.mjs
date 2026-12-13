#!/usr/bin/env node
// Installs the rs-prj skills (rs-prj-backlog, rs-prj-plan) into a project, for Claude Code and/or GitHub Copilot.
// No dependencies: Node built-ins only.

import fs from 'node:fs';
import path from 'node:path';
import process from 'node:process';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const PACKAGE_ROOT = path.resolve(HERE, '..');
const DEFAULT_SOURCE = path.join(PACKAGE_ROOT, 'rs-skills');
const TARGETS = { claude: '.claude/skills', github: '.github/skills' };

const HELP = `rs-prj-skills installer

Usage: rs-prj-skills [options]      (run it in the root of the target project)

Options:
  --target claude|github|all   where to install (default: all)
                               claude -> .claude/skills, github -> .github/skills
  --mode copy|link             copy files or create symbolic links
                               (default: link from a local clone, copy otherwise)
  --skills a,b                 only these skills (default: all)
  --source <dir>               folder holding the skills (default: rs-skills/ of this package)
  --dest <dir>                 target project (default: current directory)
  --force                      replace skills that already exist
  --dry-run                    show what would happen, change nothing
  -h, --help                   show this help
`;

function parseArgs(argv) {
  const o = { target: 'all', mode: null, skills: null, source: DEFAULT_SOURCE,
    dest: process.cwd(), force: false, dryRun: false };
  const need = (i, name) => {
    if (i + 1 >= argv.length) fail(`${name} needs a value`);
    return argv[i + 1];
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    switch (a) {
      case '--target': o.target = need(i++, a); break;
      case '--mode': o.mode = need(i++, a); break;
      case '--skills': o.skills = need(i++, a).split(',').map(s => s.trim()).filter(Boolean); break;
      case '--source': o.source = path.resolve(need(i++, a)); break;
      case '--dest': o.dest = path.resolve(need(i++, a)); break;
      case '--force': o.force = true; break;
      case '--dry-run': o.dryRun = true; break;
      case '-h': case '--help': console.log(HELP); process.exit(0); break;
      default: fail(`unknown option: ${a}`);
    }
  }
  if (!['all', ...Object.keys(TARGETS)].includes(o.target)) fail(`bad --target: ${o.target}`);
  if (o.mode && !['copy', 'link'].includes(o.mode)) fail(`bad --mode: ${o.mode}`);
  return o;
}

function fail(msg) {
  console.error(`error: ${msg}\n\n${HELP}`);
  process.exit(1);
}

// Running through npx means the package lives in a cache that can disappear:
// a symlink into it would break, so default to copy there.
function runsFromTemporaryCopy() {
  const p = PACKAGE_ROOT.toLowerCase().split(path.sep).join('/');
  return p.includes('/_npx/') || p.includes('/node_modules/');
}

function listSkills(source) {
  if (!fs.existsSync(source)) fail(`source folder not found: ${source}`);
  return fs.readdirSync(source, { withFileTypes: true })
    .filter(d => d.isDirectory() && fs.existsSync(path.join(source, d.name, 'SKILL.md')))
    .map(d => d.name);
}

// never ship Python caches
const COPY_OPTS = { recursive: true, filter: src => !/__pycache__|\.pyc$/.test(src) };

const exists = p => { try { fs.lstatSync(p); return true; } catch { return false; } };

function main() {
  const o = parseArgs(process.argv.slice(2));
  const mode = o.mode ?? (runsFromTemporaryCopy() ? 'copy' : 'link');
  const available = listSkills(o.source);
  if (available.length === 0) fail(`no skills (folders with SKILL.md) in ${o.source}`);
  const skills = o.skills ?? available;
  const unknown = skills.filter(s => !available.includes(s));
  if (unknown.length) fail(`unknown skill(s): ${unknown.join(', ')} (available: ${available.join(', ')})`);

  const targets = o.target === 'all' ? Object.keys(TARGETS) : [o.target];
  const tag = o.dryRun ? '[dry-run] ' : '';
  console.log(`${tag}source: ${o.source}\n${tag}project: ${o.dest}\n${tag}mode: ${mode}\n`);

  const sum = { installed: 0, skipped: 0, fallback: 0 };
  for (const t of targets) {
    const dir = path.join(o.dest, TARGETS[t]);
    if (!o.dryRun) fs.mkdirSync(dir, { recursive: true });
    for (const s of skills) {
      const from = path.join(o.source, s);
      const to = path.join(dir, s);
      const label = `${TARGETS[t]}/${s}`;
      if (exists(to)) {
        if (!o.force) { console.log(`${tag}skip     ${label} (exists, use --force)`); sum.skipped++; continue; }
        if (!o.dryRun) fs.rmSync(to, { recursive: true, force: true });
      }
      let how = mode;
      if (!o.dryRun) {
        if (mode === 'link') {
          const rel = path.relative(dir, from);
          try { fs.symlinkSync(rel, to, 'dir'); }
          catch (e) {
            how = 'copy (link not allowed: ' + e.code + ')';
            sum.fallback++;
            fs.cpSync(from, to, COPY_OPTS);
          }
        } else {
          fs.cpSync(from, to, COPY_OPTS);
        }
      }
      console.log(`${tag}install  ${label}  [${how}]`);
      sum.installed++;
    }
  }
  console.log(`\n${tag}done: ${sum.installed} installed, ${sum.skipped} skipped` +
    (sum.fallback ? `, ${sum.fallback} fell back to copy` : ''));
}

main();

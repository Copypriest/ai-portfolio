#!/usr/bin/env node
/**
 * Daily books rollout: push the back end in ./backend to every client in clients.json,
 * redeploy each client's existing web app (same link), then check it reports the new version.
 *
 *   node rollout.mjs                   update every client (test clients first)
 *   node rollout.mjs --dry-run         show what would happen, change nothing
 *   node rollout.mjs --only "DEGPERFCTIONS"   update one client (name as in clients.json)
 *   node rollout.mjs --check           only check which version each client is running
 *   node rollout.mjs --yes             don't ask "Continue?" before updating
 *
 * Needs: Node.js 18+, clasp (npm install -g @google/clasp), "clasp login" done once,
 * the Apps Script API switched on at https://script.google.com/home/usersettings,
 * and your Google account added as an Editor on each client's Google Sheet.
 */
import { readFileSync, writeFileSync, mkdirSync, copyFileSync, appendFileSync, existsSync, rmSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import readline from 'node:readline/promises';

const here = dirname(fileURLToPath(import.meta.url));
const args = process.argv.slice(2);
const flag = f => args.includes(f);
const only = args.includes('--only') ? args[args.indexOf('--only') + 1] : null;
const DRY = flag('--dry-run'), CHECK = flag('--check'), YES = flag('--yes');
const CLASP = process.env.CLASP || 'clasp';

const code = readFileSync(join(here, 'backend', 'Code.gs'), 'utf8');
const VERSION = (code.match(/BACKEND_VERSION\s*=\s*'([^']+)'/) || [])[1];
if (!VERSION) die("Couldn't find BACKEND_VERSION in backend/Code.gs.");

const clientsFile = join(here, 'clients.json');
if (!existsSync(clientsFile)) die('No clients.json yet. Copy clients.example.json to clients.json and fill in your clients.');
let clients;
try { clients = JSON.parse(readFileSync(clientsFile, 'utf8')); } catch (e) { die('clients.json is not valid JSON: ' + e.message); }
clients = clients.filter(c => !c.skip && (!only || c.name.toLowerCase() === only.toLowerCase()));
if (!clients.length) die(only ? `No client called "${only}" in clients.json.` : 'clients.json has no clients.');
for (const c of clients) {
  if (!c.name || !/^[\w-]{20,}$/.test(c.scriptId || '') || !/^[\w-]{20,}$/.test(c.deploymentId || ''))
    die(`Client "${c.name || '?'}" needs a name, a scriptId and a deploymentId. Check clients.json.`);
}
clients.sort((a, b) => (b.test ? 1 : 0) - (a.test ? 1 : 0));

const log = line => { console.log(line); appendFileSync(join(here, 'rollout-log.txt'), `${new Date().toISOString()}  ${line}\n`); };
function die(msg) { console.error('\n' + msg + '\n'); process.exit(1); }
const sleep = ms => new Promise(r => setTimeout(r, ms));

async function liveVersion(c) {
  try {
    const r = await fetch(`https://script.google.com/macros/s/${c.deploymentId}/exec`, { redirect: 'follow' });
    const j = await r.json();
    return { ok: !!j.ok, version: j.version || '(before 2.1.0)', business: j.business || '' };
  } catch (e) { return { ok: false, version: 'unreachable', business: '' }; }
}

function clasp(cwd, cmd) {
  const r = spawnSync(`${CLASP} ${cmd}`, { cwd, shell: true, encoding: 'utf8' });
  const out = `${r.stdout || ''}${r.stderr || ''}`.trim();
  if (r.status !== 0) throw new Error(out || `clasp ${cmd} failed`);
  return out;
}

async function main() {
  console.log(`\nDaily books back end ${VERSION}. ${clients.length} client(s).\n`);

  if (CHECK) {
    for (const c of clients) { const v = await liveVersion(c); console.log(`${v.version === VERSION ? 'OK     ' : 'BEHIND '} ${c.name.padEnd(28)} ${v.version}${v.business ? '  (' + v.business + ')' : ''}`); }
    return;
  }

  if (!DRY) {
    const who = spawnSync(`${CLASP} show-authorized-user`, { shell: true, encoding: 'utf8' });
    if (who.status !== 0 || /not logged in/i.test(who.stdout + who.stderr)) die('clasp is not logged in. Run "clasp login" first.');
  }

  console.log('Order:', clients.map(c => c.name + (c.test ? ' (test)' : '')).join(', '));
  if (!DRY && !YES) {
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    const a = await rl.question(`\nUpdate these clients to ${VERSION}? Type yes to continue: `);
    rl.close();
    if (a.trim().toLowerCase() !== 'yes') die('Stopped. Nothing was changed.');
  }

  const work = join(here, '.work');
  const results = [];
  for (const c of clients) {
    const dir = join(work, c.scriptId);
    log(`--- ${c.name}`);
    const before = await liveVersion(c);
    log(`    running now: ${before.version}`);
    if (DRY) { results.push([c.name, before.version, '(dry run)']); continue; }
    try {
      rmSync(dir, { recursive: true, force: true });
      mkdirSync(dir, { recursive: true });
      writeFileSync(join(dir, '.clasp.json'), JSON.stringify({ scriptId: c.scriptId, rootDir: '.' }));
      copyFileSync(join(here, 'backend', 'Code.gs'), join(dir, 'Code.gs'));
      copyFileSync(join(here, 'backend', 'appsscript.json'), join(dir, 'appsscript.json'));
      log('    pushing code…');
      clasp(dir, 'push --force');
      log('    redeploying the existing web app (same link)…');
      clasp(dir, `create-deployment --deploymentId ${c.deploymentId} --description "Daily books ${VERSION}"`);
      let after = await liveVersion(c);
      for (let i = 0; i < 4 && after.version !== VERSION; i++) { await sleep(5000); after = await liveVersion(c); }
      if (after.version !== VERSION) throw new Error(`deployed, but the web app still reports ${after.version}`);
      log(`    OK: now on ${after.version}`);
      results.push([c.name, before.version, after.version]);
    } catch (e) {
      log(`    FAILED: ${String(e.message).split('\n').slice(0, 4).join(' | ')}`);
      results.push([c.name, before.version, 'FAILED']);
      if (c.test) { log('A test client failed, so no real clients were touched.'); break; }
    }
  }

  console.log('\nSummary');
  for (const [n, b, a] of results) console.log(`  ${n.padEnd(28)} ${String(b).padEnd(16)} -> ${a}`);
  const failed = results.filter(r => r[2] === 'FAILED').length;
  console.log(failed ? `\n${failed} failed. See rollout-log.txt.` : '\nAll done.');
  rmSync(work, { recursive: true, force: true });
  process.exit(failed ? 1 : 0);
}
main();

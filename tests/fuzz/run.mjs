// Bug hunter: many random testers at once, each in its own tab of a hidden browser.
//
//   npm run fuzz                              about 45 seconds, testers picked from free memory
//   npm run fuzz -- --seconds 300 --workers 8
//   npm run fuzz -- --seed 1234               repeat one run
//
// Each bug is shortened to the fewest steps that still cause it. Results: tests/fuzz/report.json
// Uses Edge or Chrome (already on the PC), its own temporary profile and its own dev server.

import { spawn, spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { cpus, freemem, tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createServer } from 'vite';

const here = dirname(fileURLToPath(import.meta.url));
const arg = (name, d) => {
  const i = process.argv.indexOf('--' + name);
  return i < 0 ? d : Number(process.argv[i + 1]);
};
const oneSeed = arg('seed', null);
const seconds = arg('seconds', oneSeed !== null ? 20 : 45);
const steps = arg('steps', 120);
const first = arg('from', Math.floor(Math.random() * 1e6));
// a tab needs about 120 MB; leave 700 MB and half the threads for everything else
const freeMB = () => freemem() / 1e6;
const auto = Math.max(1, Math.min(Math.ceil(cpus().length / 2), 24, Math.floor((freeMB() - 700) / 120)));
const workers = oneSeed !== null ? 1 : arg('workers', auto);
const STEP_TIMEOUT = 15000; // no sign of life for this long = frozen

const browserPath = [process.env.FUZZ_BROWSER, 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', 'C:/Program Files/Google/Chrome/Application/chrome.exe', '/usr/bin/google-chrome', '/usr/bin/chromium', '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'].find((p) => p && existsSync(p));
if (!browserPath) throw new Error('No Edge or Chrome found. Set FUZZ_BROWSER to its path.');

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// no hot reload: editing a file must not restart the testers
const server = await createServer({ root: join(here, '../..'), logLevel: 'error', server: { port: 0, strictPort: false, hmr: false, watch: null } });
await server.listen();
const url = `http://localhost:${server.httpServer.address().port}/`;

// profiles an earlier run could not delete because the browser still held them
for (const d of readdirSync(tmpdir())) {
  if (!/^pagely-fuzz-\w{6}$/.test(d)) continue;
  try {
    if (Date.now() - statSync(join(tmpdir(), d)).mtimeMs > 600000) rmSync(join(tmpdir(), d), { recursive: true, force: true });
  } catch {
    /* in use */
  }
}
const profile = mkdtempSync(join(tmpdir(), 'pagely-fuzz-'));
const browser = spawn(browserPath, ['--headless=new', '--remote-debugging-port=0', `--user-data-dir=${profile}`, '--no-first-run', '--no-default-browser-check', '--mute-audio', '--disable-gpu', '--disable-extensions', '--disable-background-timer-throttling', '--disable-renderer-backgrounding', '--disable-backgrounding-occluded-windows', '--js-flags=--max-old-space-size=512', 'about:blank'], { stdio: 'ignore' });

// ---- a very small Chrome DevTools client ----
/** Ends the browser with all its helper processes. */
let browserPid = browser.pid; // Edge hands over to a second process: the real id is asked for below
const killBrowser = () => {
  if (!browserPid) return;
  if (process.platform === 'win32') spawnSync('taskkill', ['/PID', String(browserPid), '/T', '/F'], { stdio: 'ignore' });
  else browser.kill('SIGKILL');
  browserPid = 0;
};
process.on('exit', killBrowser);
for (const s of ['SIGINT', 'SIGTERM', 'SIGHUP']) process.on(s, () => process.exit(2));

const portFile = join(profile, 'DevToolsActivePort');
for (let i = 0; i < 100 && !existsSync(portFile); i++) await sleep(100);
await sleep(100);
const [port, path] = readFileSync(portFile, 'utf8').trim().split('\n');
const ws = new WebSocket(`ws://127.0.0.1:${port}${path}`);
await new Promise((ok, no) => {
  ws.onopen = ok;
  ws.onerror = no;
});
let nextId = 1;
const waiting = new Map();
const listeners = new Map(); // sessionId -> (method, params)
ws.onmessage = (m) => {
  const d = JSON.parse(m.data);
  if (d.id) {
    const w = waiting.get(d.id);
    waiting.delete(d.id);
    if (d.error) w?.no(new Error(d.error.message));
    else w?.ok(d.result);
  } else listeners.get(d.sessionId)?.(d.method, d.params);
};
const send = (method, params = {}, sessionId) =>
  new Promise((ok, no) => {
    const id = nextId++;
    waiting.set(id, { ok, no });
    ws.send(JSON.stringify({ id, method, params, sessionId }));
  });

const { processInfo } = await send('SystemInfo.getProcessInfo');
browserPid = processInfo.find((p) => p.type === 'browser')?.id ?? browserPid;

/** One tab with its own storage. */
async function openTab() {
  const { browserContextId } = await send('Target.createBrowserContext');
  const { targetId } = await send('Target.createTarget', { url: 'about:blank', browserContextId, width: 1300, height: 900 });
  const { sessionId } = await send('Target.attachToTarget', { targetId, flatten: true });
  const tab = { beat: Date.now(), progress: null, dead: '' };
  listeners.set(sessionId, (method, p) => {
    if (method === 'Runtime.bindingCalled') {
      tab.beat = Date.now();
      tab.progress = JSON.parse(p.payload);
    } else if (method === 'Inspector.targetCrashed') tab.dead = 'the page ran out of memory or crashed the browser tab';
    else if (method === 'Page.javascriptDialogOpening') void send('Page.handleJavaScriptDialog', { accept: true }, sessionId).catch(() => {});
  });
  const S = (m, p) => send(m, p, sessionId);
  await S('Page.enable');
  await S('Runtime.enable');
  await S('Inspector.enable');
  await S('Runtime.addBinding', { name: 'fuzzProgress' });
  await S('Emulation.setFocusEmulationEnabled', { enabled: true }); // every tab thinks it is the active one
  await S('Page.navigate', { url });
  const evaluate = async (expression) => {
    const r = await S('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (r.exceptionDetails) throw new Error(r.exceptionDetails.exception?.description ?? r.exceptionDetails.text);
    return r.result.value;
  };
  let ready = false;
  for (let i = 0; i < 150 && !ready; i++) {
    await sleep(200);
    ready = await evaluate('!!window.pagely?.ed').catch(() => false);
  }
  if (!ready) throw new Error('Pagely did not start in the test browser');
  tab.close = async () => {
    listeners.delete(sessionId);
    await Promise.race([send('Target.disposeBrowserContext', { browserContextId }).catch(() => {}), sleep(3000)]);
  };
  /** Runs the monkey; resolves to its result, or to a failure when the page freezes or dies. */
  tab.run = async (opts) => {
    tab.beat = Date.now();
    tab.progress = null;
    let timer;
    const stuck = new Promise((ok) => {
      timer = setInterval(() => {
        const frozen = Date.now() - tab.beat > STEP_TIMEOUT;
        if (!frozen && !tab.dead) return;
        const p = tab.progress ?? { seed: opts.seed, step: 0, action: 'start', html: '' };
        tab.dead ||= 'frozen';
        ok({ ok: false, steps: p.step, log: [], errors: [{ sig: `freeze: ${p.action}`, kind: 'freeze', step: p.step, action: p.action, message: tab.dead === 'frozen' ? `Pagely froze during "${p.action}"` : tab.dead, html: p.html }] });
      }, 500);
    });
    const r = await Promise.race([evaluate(`import('/tests/fuzz/monkey.js').then((m) => m.run(${JSON.stringify(opts)}))`), stuck]).catch((e) => ({ ok: false, steps: 0, log: [], errors: [{ sig: 'tester: ' + e.message.split('\n')[0], kind: 'tester', step: 0, action: '', message: e.message }] }));
    clearInterval(timer);
    return r;
  };
  return tab;
}

// ---- the hunt ----
const started = Date.now();
const huntUntil = started + seconds * 1000;
const hardStop = huntUntil + 45000; // whatever happens, report and leave the PC alone
const shortenUntil = huntUntil + 20000; // bugs found late still get some shortening
const bugs = new Map(); // signature -> bug
let nextSeed = oneSeed ?? first;
let runs = 0; // started
let finished = 0;
let totalSteps = 0;
const time = {};

/** Drops steps while the same bug still happens (delta debugging, limited tries). */
async function shorten(getTab, bug) {
  let keep = Array.from({ length: bug.step + 1 }, (_, i) => i);
  let tries = 0;
  const still = async (k) => {
    tries++;
    const r = await (await getTab()).run({ seed: bug.seed, keep: k, want: bug.sig });
    const hit = r.errors.find((e) => e.sig === bug.sig);
    if (hit) Object.assign(bug, { log: r.log, message: hit.message, html: hit.html, extra: hit });
    return !!hit;
  };
  bug.repeats = await still(keep);
  if (!bug.repeats && (bug.kind === 'slow' || (bug.kind === 'freeze' && bug.action === 'start'))) bugs.delete(bug.sig); // the PC was busy, not Pagely
  if (!bug.repeats) return;
  const limit = bug.kind === 'freeze' ? 6 : 60;
  for (let size = Math.ceil(keep.length / 2); size >= 1 && tries < limit && Date.now() < shortenUntil; ) {
    let cut = false;
    for (let i = 0; i < keep.length - 1 && tries < limit && Date.now() < shortenUntil; ) {
      const less = keep.filter((s, k) => k < i || k >= i + size || k === keep.length - 1);
      if (less.length < keep.length && (await still(less))) {
        keep = less;
        cut = true;
      } else i += size;
    }
    if (size === 1 && !cut) break;
    size = size === 1 ? 1 : Math.ceil(size / 2);
  }
  bug.keep = keep;
}

let active = 0;
async function worker(i) {
  // the first tester always runs; more join only while the PC has memory to spare
  if (i > 0 && (freeMB() < 600 || Date.now() > huntUntil)) return;
  let tab = null;
  const getTab = async () => {
    if (tab?.dead) {
      await tab.close();
      tab = null;
    }
    return (tab ??= await openTab());
  };
  active++;
  try {
    await getTab();
  } catch (e) {
    active--;
    if (i === 0) throw e;
    return; // too busy for one more
  }
  while (oneSeed !== null ? runs === 0 : Date.now() < huntUntil) {
    if (active > 1 && freeMB() < 350) break; // running low: one tester less
    const seed = nextSeed++;
    runs++;
    const r = await (await getTab()).run({ seed, steps, ignore: [...bugs.keys()] });
    totalSteps += r.steps;
    finished++;
    for (const [k, v] of Object.entries(r.time ?? {})) time[k] = (time[k] ?? 0) + v;
    for (const e of r.errors) {
      if (bugs.has(e.sig)) continue;
      if (Date.now() > shortenUntil) {
        bugs.set(e.sig, { ...e, seed, log: r.log.slice(0, e.step + 1), extra: e });
        continue;
      }
      const bug = { ...e, seed, log: r.log.slice(0, e.step + 1), extra: e };
      bugs.set(e.sig, bug);
      await shorten(getTab, bug);
    }
  }
  active--;
  await tab?.close();
}

let failed = null;
try {
  console.log(`Pagely bug hunt: up to ${workers} testers at once, ${oneSeed !== null ? `seed ${oneSeed}` : `${seconds} seconds, seeds from ${first}`}`);
  // start the tabs a moment apart so loading does not spike
  const all = Promise.all(Array.from({ length: workers }, (_, i) => sleep(i * 400).then(() => worker(i))));
  await Promise.race([all, sleep(hardStop - Date.now())]);
} catch (e) {
  failed = e;
} finally {
  await Promise.race([send('Browser.close').catch(() => {}), sleep(3000)]);
  ws.close();
  killBrowser();
  await Promise.race([server.close(), sleep(2000)]);
  for (let i = 0; i < 25; i++) {
    try {
      rmSync(profile, { recursive: true, force: true });
      break;
    } catch {
      await sleep(300); // the browser is still letting go of its files
    }
  }
}
if (!failed && !finished) failed = 'Nothing was tested: Pagely did not load in time. The PC may be too busy; try again or give it more --seconds.';
if (failed) {
  console.error(failed);
  process.exit(2);
}

const list = [...bugs.values()].sort((a, b) => (a.keep?.length ?? 999) - (b.keep?.length ?? 999));
writeFileSync(join(here, 'report.json'), JSON.stringify({ when: new Date().toISOString(), workers, runs, steps: totalSteps, bugs: list }, null, 2));
console.log(`${finished} runs${finished < runs ? ` (${runs - finished} more cut off by the time limit)` : ''}, ${totalSteps.toLocaleString('en')} random actions in ${Math.round((Date.now() - started) / 1000)} s. ${list.length ? `${list.length} different problems:` : 'No problems found.'}`);
list.forEach((b, i) => {
  console.log(`\n${i + 1}. [${b.kind}] ${b.message.split('\n')[0]}${b.repeats === false ? '  (did not happen again on replay)' : ''}`);
  console.log(`   seed ${b.seed}${b.keep ? `, ${b.keep.length} steps: ${b.log.map((s) => s.slice(0, 160)).join('  >  ')}` : `, at step ${b.step}: ${b.action}`}`);
});
if (process.argv.includes('--time')) console.log('\nMilliseconds per action:', Object.fromEntries(Object.entries(time).map(([k, v]) => [k, +(v / totalSteps).toFixed(1)])));
if (list.length) console.log('\nDetails: tests/fuzz/report.json');
process.exit(list.length ? 1 : 0);

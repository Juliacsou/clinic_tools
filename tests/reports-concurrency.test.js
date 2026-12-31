'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = fs.promises;
const os = require('node:os');
const path = require('node:path');
const { spawn } = require('node:child_process');

const ROOT = path.resolve(__dirname, '..');

function runWorker(script) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, ['-e', script], {
      cwd: ROOT,
      stdio: ['ignore', 'pipe', 'pipe']
    });
    let stderr = '';
    child.stderr.on('data', (d) => { stderr += d.toString(); });
    child.on('error', reject);
    child.on('exit', (code) => {
      if (code !== 0) reject(new Error(`Worker exited ${code}: ${stderr}`));
      else resolve();
    });
  });
}

(async () => {
  const tmpDir = await fsp.mkdtemp(path.join(os.tmpdir(), 'clinic-reports-conc-'));
  try {
    const dataDir = path.join(tmpDir, 'data');
    await fsp.mkdir(dataDir, { recursive: true });

    // 1. Two separate OS processes concurrently saving/deleting different Weekly periods
    const weeklyWorker = (weeks, deleteWeek) => `
      const registerWeekly = require(${JSON.stringify(path.join(ROOT, 'src/weekly-backend.js'))});
      const handlers = new Map();
      registerWeekly({
        ipcMain: { handle(ch, fn) { handlers.set(ch, fn); } },
        dialog: {}, shell: {}, mainWindow: () => null,
        dataDir: () => ${JSON.stringify(dataDir)},
        queueWrite: (fn) => Promise.resolve().then(fn)
      });
      (async () => {
        for (const w of ${JSON.stringify(weeks)}) {
          await handlers.get('weekly:save-draft')({}, { weekEnding: w, overrides: { C: 2 }, comments: 'from-' + w, commentsEdited: true });
        }
        if (${JSON.stringify(deleteWeek)}) {
          await handlers.get('weekly:delete-draft')({}, ${JSON.stringify(deleteWeek)});
        }
      })().then(() => process.exit(0), (e) => { console.error(e); process.exit(1); });
    `;

    const weeksA = ['2026-01-09', '2026-01-16', '2026-01-23', '2026-01-30', '2026-02-06', '2026-02-13'];
    const weeksB = ['2026-02-20', '2026-02-27', '2026-03-06', '2026-03-13', '2026-03-20', '2026-03-27'];
    await Promise.all([
      runWorker(weeklyWorker(weeksA, '2026-02-13')),
      runWorker(weeklyWorker(weeksB, null))
    ]);

    const weeklyDrafts = JSON.parse(fs.readFileSync(path.join(dataDir, 'weekly-reports', 'drafts.json'), 'utf8'));
    const expectedWeeks = [...weeksA.slice(0, -1), ...weeksB].sort();
    assert.deepEqual(Object.keys(weeklyDrafts).sort(), expectedWeeks, 'All concurrent weekly periods must be preserved without loss');
    for (const w of expectedWeeks) {
      assert.equal(weeklyDrafts[w].comments, `from-${w}`);
    }

    // 2. Two separate OS processes concurrently saving/deleting different Monthly periods
    const monthlyWorker = (months, deleteMonth) => `
      const registerMonthly = require(${JSON.stringify(path.join(ROOT, 'src/monthly-backend.js'))});
      const handlers = new Map();
      registerMonthly({
        ipcMain: { handle(ch, fn) { handlers.set(ch, fn); } },
        dialog: {}, shell: {}, mainWindow: () => null,
        dataDir: () => ${JSON.stringify(dataDir)},
        queueWrite: (fn) => Promise.resolve().then(fn)
      });
      (async () => {
        for (const m of ${JSON.stringify(months)}) {
          await handlers.get('monthly:save')({}, { month: m, comments: 'month-' + m });
        }
        if (${JSON.stringify(deleteMonth)}) {
          await handlers.get('monthly:delete')({}, ${JSON.stringify(deleteMonth)});
        }
      })().then(() => process.exit(0), (e) => { console.error(e); process.exit(1); });
    `;

    const monthsA = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06'];
    const monthsB = ['2026-07', '2026-08', '2026-09', '2026-10', '2026-11', '2026-12'];
    await Promise.all([
      runWorker(monthlyWorker(monthsA, '2026-06')),
      runWorker(monthlyWorker(monthsB, null))
    ]);

    const monthlyDrafts = JSON.parse(fs.readFileSync(path.join(dataDir, 'monthly-reports', 'drafts.json'), 'utf8'));
    const expectedMonths = [...monthsA.slice(0, -1), ...monthsB].sort();
    assert.deepEqual(Object.keys(monthlyDrafts).sort(), expectedMonths, 'All concurrent monthly periods must be preserved without loss');
    for (const m of expectedMonths) {
      assert.equal(monthlyDrafts[m].comments, `month-${m}`);
    }

    console.log('Weekly & Monthly concurrent cross-process draft saves/deletes (zero lost periods): PASS');
  } finally {
    await fsp.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});

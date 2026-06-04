import { spawn } from 'child_process';
import axios from 'axios';
import path from 'path';
import { fileURLToPath } from 'url';
import net from 'net';
import fs from 'fs';
import { mkdir, readFile, stat, access } from 'fs/promises';

// One-command launcher for the distributed log system.
// Spawns coordinator, 2 mappers, 2 validators, aggregator (each with its own
// sidecar), submits a single job against logs/HealthApp_2k.log (or
// DEMO_LOG_FILE), and prints a clean status banner + final aggregation table.
//
// All per-node logs are written to logs/local/<role>.log so the console stays
// clean. Set DEBUG_DEMO=1 to also stream child stdio to the launcher console.

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');

const P = {
  coordApp: 13100,
  coordSide: 24100,
  aggApp: 13400,
  aggSide: 24400,
  valApp0: 13310,
  valSide0: 24310,
  mapApp0: 13210,
  mapSide0: 24210,
};

const DEBUG_DEMO = process.env.DEBUG_DEMO === '1';

const children = [];
let shuttingDown = false;

const ANSI = {
  reset: '\x1b[0m',
  bold: '\x1b[1m',
  dim: '\x1b[2m',
  red: '\x1b[31m',
  green: '\x1b[32m',
  yellow: '\x1b[33m',
  cyan: '\x1b[36m',
  gray: '\x1b[90m',
};

function color(c, s) {
  if (!process.stdout.isTTY) return s;
  return c + s + ANSI.reset;
}

function box(title, width = 60) {
  const inner =
    ' ' + title + ' '.repeat(Math.max(0, width - title.length - 1));
  return [
    '+' + '-'.repeat(width) + '+',
    '|' + inner + '|',
    '+' + '-'.repeat(width) + '+',
  ].join('\n');
}

function check(label, value, ok) {
  const mark = ok ? color(ANSI.green, '+') : color(ANSI.red, 'x');
  return `  ${label.padEnd(14)} ${mark} ${value}`;
}

function freshChildEnv(overrides) {
  const e = { ...process.env };
  for (const k of [
    'PORT',
    'SIDECAR_PORT',
    'APP_PORT',
    'NODE_APP_PORT',
    'LOCAL_SIDECAR_URL',
    'PUBLIC_SIDECAR_URL',
    'COORDINATOR_PUBLIC_URL',
    'NODE_ID',
  ]) {
    delete e[k];
  }
  return { ...e, ...overrides };
}

function runNode(scriptRel, extraEnv, argvSuffix, logPath) {
  let stdio;
  let logFd;
  if (DEBUG_DEMO || !logPath) {
    stdio = 'inherit';
  } else {
    logFd = fs.openSync(logPath, 'a');
    stdio = ['ignore', logFd, logFd];
  }
  const c = spawn(
    process.execPath,
    [path.join(ROOT, scriptRel), ...argvSuffix],
    {
      cwd: ROOT,
      env: freshChildEnv(extraEnv),
      stdio,
      windowsHide: true,
    },
  );
  c.on('exit', (code, sig) => {
    if (code !== 0 && code !== null && !shuttingDown) {
      console.error(
        color(
          ANSI.red,
          `\nchild exited: ${scriptRel} code=${code} signal=${sig ?? ''}`,
        ),
      );
      if (logPath) console.error(color(ANSI.dim, `see ${logPath}`));
    }
  });
  children.push(c);
  return c;
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function waitPortListening(port, ms = 30000) {
  const host = '127.0.0.1';
  const start = Date.now();
  return new Promise((resolve, reject) => {
    const attempt = () => {
      const sock = net.connect({ port, host }, () => {
        sock.destroy();
        resolve();
      });
      sock.on('error', () => {
        sock.destroy();
        if (Date.now() - start > ms) {
          reject(new Error(`port ${port} not reachable within ${ms}ms`));
        } else setTimeout(attempt, 80);
      });
    };
    attempt();
  });
}

async function isPortFree(port) {
  return new Promise((resolve) => {
    const s = net.createServer();
    s.once('error', () => resolve(false));
    s.once('listening', () => s.close(() => resolve(true)));
    s.listen({ port, host: '127.0.0.1' });
  });
}

async function waitClusterReady(maxMs = 30000) {
  let lastErr;
  const start = Date.now();
  while (Date.now() - start < maxMs) {
    try {
      const { data } = await axios.get(
        `http://127.0.0.1:${P.coordApp}/cluster`,
        { timeout: 2000 },
      );
      if (
        (data?.mappers?.length ?? 0) >= 2 &&
        (data?.validators?.length ?? 0) >= 2 &&
        data?.aggregator
      ) {
        return data;
      }
    } catch (e) {
      lastErr = e;
    }
    await sleep(250);
  }
  throw lastErr ?? new Error('cluster did not become ready in time');
}

function peerCoord(pathname) {
  return `http://127.0.0.1:${P.coordSide}/proxy/${pathname.replace(/^\//, '')}`;
}

process.on('SIGINT', () => {
  shuttingDown = true;
  for (const c of children) {
    try {
      c.kill('SIGTERM');
    } catch (_) {
      /* ignore */
    }
  }
  process.exit(0);
});

const startedAt = Date.now();

console.log('');
console.log(box('Distributed Log System - Local Launcher'));
console.log('');

const nodeVersion = process.version;
const nodeOk = Number(nodeVersion.replace(/^v/, '').split('.')[0]) >= 20;
console.log(check('Node.js', nodeVersion, nodeOk));

const logFilePath =
  process.env.DEMO_LOG_FILE || path.join(ROOT, 'logs', 'HealthApp_2k.log');
const logFileLabel = path.basename(logFilePath);
let logKB = 0;
let logExists = false;
try {
  const st = await stat(logFilePath);
  logKB = Math.round(st.size / 1024);
  logExists = st.isFile();
} catch (_) {
  /* missing */
}
console.log(
  check(logFileLabel, logExists ? `exists (${logKB} KB)` : 'NOT FOUND', logExists),
);
if (!logExists) {
  console.error(
    color(ANSI.red, `\n  log file missing: ${logFilePath}`),
  );
  process.exit(1);
}

const portsToCheck = [
  P.coordApp,
  P.coordSide,
  P.aggApp,
  P.aggSide,
  P.valApp0,
  P.valApp0 + 1,
  P.valSide0,
  P.valSide0 + 1,
  P.mapApp0,
  P.mapApp0 + 1,
  P.mapSide0,
  P.mapSide0 + 1,
];
let allFree = true;
for (const p of portsToCheck) {
  if (!(await isPortFree(p))) {
    allFree = false;
    console.error(color(ANSI.red, `  port ${p} is in use`));
  }
}
console.log(
  check('Ports', allFree ? 'all 12 demo ports are free' : 'CONFLICTS DETECTED', allFree),
);
if (!allFree) {
  console.error(
    color(
      ANSI.red,
      '\n  Free the ports above and rerun. On Windows, you can run:',
    ),
  );
  console.error(
    color(
      ANSI.dim,
      '  Get-NetTCPConnection -LocalPort <port> | Stop-Process -Id { $_.OwningProcess } -Force',
    ),
  );
  process.exit(1);
}

const localLogsDir = path.join(ROOT, 'logs', 'local');
await mkdir(localLogsDir, { recursive: true });
const outputsDir = path.join(ROOT, 'outputs');
await mkdir(outputsDir, { recursive: true });
console.log(check('logs/local', 'ready', true));
console.log(check('outputs', 'ready', true));

console.log('');
console.log(
  color(
    ANSI.bold,
    'Starting nodes (coordinator -> aggregator -> validators -> mappers):',
  ),
);
console.log('');

/** @type {{ role: string, app: import('child_process').ChildProcess, sidecar: import('child_process').ChildProcess, logPath: string }[]} */
const nodes = [];

async function startRolePair({ role, sidecarId, appId, appPort, sidePort, appScript, appEnv }) {
  const logPath = path.join(localLogsDir, `${role}.log`);
  const sidecar = runNode(
    'src/sidecar/index.js',
    { NODE_ID: sidecarId },
    [`--app-port=${appPort}`, `--sidecar-port=${sidePort}`],
    logPath,
  );
  await waitPortListening(sidePort);
  const app = runNode(
    appScript,
    {
      NODE_ID: appId,
      APP_PORT: String(appPort),
      LOCAL_SIDECAR_URL: `http://127.0.0.1:${sidePort}`,
      PUBLIC_SIDECAR_URL: `http://127.0.0.1:${sidePort}`,
      COORDINATOR_PUBLIC_URL: `http://127.0.0.1:${P.coordSide}`,
      ...appEnv,
    },
    [],
    logPath,
  );
  nodes.push({ role, app, sidecar, logPath });
  await sleep(150);
}

await startRolePair({
  role: 'coordinator',
  sidecarId: 'coord-sc',
  appId: 'coord-app',
  appPort: P.coordApp,
  sidePort: P.coordSide,
  appScript: 'src/app/coordinator.js',
  appEnv: {},
});

await startRolePair({
  role: 'aggregator',
  sidecarId: 'agg-sc',
  appId: 'aggregator-1',
  appPort: P.aggApp,
  sidePort: P.aggSide,
  appScript: 'src/app/aggregator.js',
  appEnv: {},
});

for (let i = 0; i < 2; i++) {
  await startRolePair({
    role: `validator-${i + 1}`,
    sidecarId: `val-sc-${i}`,
    appId: `validator-${i + 1}`,
    appPort: P.valApp0 + i,
    sidePort: P.valSide0 + i,
    appScript: 'src/app/validator.js',
    appEnv: {},
  });
}

for (let i = 0; i < 2; i++) {
  await startRolePair({
    role: `mapper-${i + 1}`,
    sidecarId: `map-sc-${i}`,
    appId: `mapper-${i + 1}`,
    appPort: P.mapApp0 + i,
    sidePort: P.mapSide0 + i,
    appScript: 'src/app/mapper.js',
    appEnv: {},
  });
}

const roleColWidth = Math.max(...nodes.map((n) => n.role.length));
for (const n of nodes) {
  const relLog = path.relative(ROOT, n.logPath).replace(/\\/g, '/');
  console.log(
    `  ${n.role.padEnd(roleColWidth)}   node pid=${String(n.app.pid).padEnd(6)} sidecar pid=${String(n.sidecar.pid).padEnd(6)}`,
  );
  console.log(`  ${' '.repeat(roleColWidth)}   ${color(ANSI.dim, relLog)}`);
}

console.log('');
const cluster = await waitClusterReady();
console.log(
  color(
    ANSI.green,
    `  All ${nodes.length} nodes started. Cluster epoch=${cluster.epoch}, mappers=${cluster.mappers.length}, validators=${cluster.validators.length}.`,
  ),
);
console.log(color(ANSI.dim, '  Press Ctrl+C to stop. Per-node logs are in logs/local/.'));

console.log('');
process.stdout.write('Watching for final output ');
const dotTimer = setInterval(() => process.stdout.write('.'), 1000);

let jobId;
let jobError;
try {
  const { data: jobRes } = await axios.post(
    peerCoord('/jobs'),
    { logFilePath },
    { headers: { 'content-type': 'application/json' }, timeout: 120_000 },
  );
  if (!jobRes.jobId) {
    jobError = `job submission failed: ${JSON.stringify(jobRes)}`;
  } else {
    jobId = jobRes.jobId;
    for (;;) {
      await sleep(400);
      try {
        const { data: status } = await axios.get(peerCoord(`jobs/${jobId}`));
        if (status.status === 'complete') break;
        if (status.error) {
          jobError = `coordinator reported: ${status.error}`;
          break;
        }
      } catch (e) {
        /* keep polling */
      }
    }
  }
} catch (e) {
  jobError = String(e?.message ?? e);
}
clearInterval(dotTimer);
console.log('');

if (jobError) {
  console.error('');
  console.error(color(ANSI.red, 'Job failed: ' + jobError));
  console.error(color(ANSI.dim, 'See logs/local/coordinator.log for details.'));
  if (process.env.DEMO_EXIT === '1') {
    shuttingDown = true;
    for (const c of children) {
      try { c.kill('SIGTERM'); } catch (_) { /* ignore */ }
    }
    process.exit(1);
  }
  process.exit(1);
}

const outputFile = path.join(outputsDir, `${jobId}.json`);
let parsed;
for (let i = 0; i < 60; i++) {
  try {
    await access(outputFile);
    const raw = await readFile(outputFile, 'utf8');
    parsed = JSON.parse(raw);
    break;
  } catch (_) {
    await sleep(150);
  }
}

console.log('');
console.log(box('FINAL AGGREGATION RESULT'));
console.log('');

if (parsed?.result?.table) {
  const sevWidth = Math.max(
    ...parsed.result.table.map((r) => r.severity.length),
  );
  const countCol = parsed.result.table.map((r) => `count=${r.finalCount}`);
  const countWidth = Math.max(...countCol.map((c) => c.length));
  for (let i = 0; i < parsed.result.table.length; i++) {
    const row = parsed.result.table[i];
    const samples =
      parsed.result.uniqueSamples?.[row.severity]?.length ?? 0;
    const sevCol = color(ANSI.bold, row.severity.padEnd(sevWidth));
    console.log(
      `  ${sevCol}   ${countCol[i].padEnd(countWidth)}   unique_messages=${samples}`,
    );
  }
  console.log('');
  console.log(`  ${'TOTAL'.padEnd(sevWidth)}   count=${parsed.result.totalCounted}`);
} else {
  console.log('  (output JSON not available yet, see ' + outputFile + ')');
}

const elapsedSec = ((Date.now() - startedAt) / 1000).toFixed(1);
console.log('');
console.log(`Completed in ${elapsedSec}s`);
console.log(
  `Full output: ${path.relative(ROOT, outputFile).replace(/\\/g, '/')}`,
);
console.log(
  color(
    ANSI.dim,
    `Latest copy: ${path.relative(ROOT, path.join(outputsDir, 'latest.json')).replace(/\\/g, '/')}`,
  ),
);
console.log('');

if (process.env.DEMO_EXIT === '1') {
  shuttingDown = true;
  for (const c of children) {
    try {
      c.kill('SIGTERM');
    } catch (_) {
      /* ignore */
    }
  }
  process.exit(0);
}

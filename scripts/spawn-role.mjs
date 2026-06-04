import { spawn } from 'child_process';
import net from 'net';
import path from 'path';
import { fileURLToPath } from 'url';

const role = process.argv[2];
const validRoles = new Set(['coordinator', 'mapper', 'validator', 'aggregator']);

if (!validRoles.has(role)) {
  console.error('Usage: node scripts/spawn-role.mjs <coordinator|mapper|validator|aggregator>');
  process.exit(1);
}

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..');

const index = Number(process.env.INSTANCE_INDEX || process.env.NODE_INDEX || 1);
const defaults = {
  coordinator: { app: 13100, sidecar: 24100, nodeId: 'coordinator-1' },
  mapper: { app: 13210 + index - 1, sidecar: 24210 + index - 1, nodeId: `mapper-${index}` },
  validator: { app: 13310 + index - 1, sidecar: 24310 + index - 1, nodeId: `validator-${index}` },
  aggregator: { app: 13400, sidecar: 24400, nodeId: 'aggregator-1' },
};

const cfg = defaults[role];
const APP_PORT = Number(process.env.APP_PORT || cfg.app);
const SIDECAR_PORT = Number(process.env.SIDECAR_PORT || process.env.PORT || cfg.sidecar);
const NODE_ID = process.env.NODE_ID || cfg.nodeId;
const LOCAL_SIDECAR_URL =
  process.env.LOCAL_SIDECAR_URL || `http://127.0.0.1:${SIDECAR_PORT}`;
const PUBLIC_SIDECAR_URL =
  process.env.PUBLIC_SIDECAR_URL || `http://127.0.0.1:${SIDECAR_PORT}`;
const COORDINATOR_PUBLIC_URL =
  process.env.COORDINATOR_PUBLIC_URL || 'http://127.0.0.1:24100';

const children = [];

function freshEnv(overrides) {
  const env = { ...process.env };
  for (const key of [
    'APP_PORT',
    'NODE_APP_PORT',
    'SIDECAR_PORT',
    'PORT',
    'LOCAL_SIDECAR_URL',
    'PUBLIC_SIDECAR_URL',
    'COORDINATOR_PUBLIC_URL',
    'NODE_ID',
  ]) {
    delete env[key];
  }
  return { ...env, ...overrides };
}

function run(scriptRel, env, args = []) {
  const child = spawn(process.execPath, [path.join(ROOT, scriptRel), ...args], {
    cwd: ROOT,
    env: freshEnv(env),
    stdio: 'inherit',
    windowsHide: true,
  });
  child.on('exit', (code, signal) => {
    if (code !== 0 && code !== null) {
      console.error(`${scriptRel} exited with code=${code} signal=${signal}`);
    }
  });
  children.push(child);
  return child;
}

function waitPort(port, timeoutMs = 30000) {
  const start = Date.now();
  return new Promise((resolve, reject) => {
    const attempt = () => {
      const socket = net.connect({ port, host: '127.0.0.1' }, () => {
        socket.destroy();
        resolve();
      });
      socket.on('error', () => {
        socket.destroy();
        if (Date.now() - start > timeoutMs) {
          reject(new Error(`sidecar port ${port} did not open within ${timeoutMs}ms`));
        } else {
          setTimeout(attempt, 100);
        }
      });
    };
    attempt();
  });
}

function shutdown() {
  for (const child of children) {
    try {
      child.kill('SIGTERM');
    } catch {
      // Ignore process shutdown races.
    }
  }
}

process.on('SIGINT', () => {
  shutdown();
  process.exit(0);
});
process.on('SIGTERM', () => {
  shutdown();
  process.exit(0);
});

console.log(`Starting ${role} sidecar on ${SIDECAR_PORT}, app on ${APP_PORT}`);
run(
  'src/sidecar/index.js',
  { NODE_ID: `${NODE_ID}-sidecar` },
  [`--app-port=${APP_PORT}`, `--sidecar-port=${SIDECAR_PORT}`],
);

await waitPort(SIDECAR_PORT);

const appEnv = {
  NODE_ID,
  APP_PORT: String(APP_PORT),
  LOCAL_SIDECAR_URL,
};

if (role !== 'coordinator') {
  appEnv.PUBLIC_SIDECAR_URL = PUBLIC_SIDECAR_URL;
  appEnv.COORDINATOR_PUBLIC_URL = COORDINATOR_PUBLIC_URL;
}

run(`src/app/${role}.js`, appEnv);

console.log(`${role} started. Press Ctrl+C to stop sidecar and app.`);

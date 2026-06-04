import Fastify from 'fastify';
import { Worker } from 'worker_threads';
import { fileURLToPath } from 'url';
import path from 'path';
import { analyzeFileArtifact } from '../lib/parseLines.js';
import { invokeViaLocalSidecar, peerProxyUrl } from '../lib/invokeViaSidecar.js';
const APP_PORT = Number(process.env.APP_PORT || 3201);
const LOCAL_SIDECAR = process.env.LOCAL_SIDECAR_URL || 'http://127.0.0.1:4201';
const NODE_ID = process.env.NODE_ID || 'mapper-1';
const COORDINATOR_PUBLIC = process.env.COORDINATOR_PUBLIC_URL;
const PUBLIC_SIDECAR = process.env.PUBLIC_SIDECAR_URL;
const USE_WORKER = process.env.USE_PARSE_WORKER === '1';

const fastify = Fastify({ logger: true });
fastify.latestConfig = null;

function parseWithOptionalWorker(artifactPath) {
  if (!USE_WORKER) return analyzeFileArtifact(artifactPath);
  return new Promise((resolve, reject) => {
    const workerPath = path.join(
      path.dirname(fileURLToPath(import.meta.url)),
      '..',
      'lib',
      'parseWorker.mjs',
    );
    const w = new Worker(workerPath, { workerData: { artifactPath } });
    let settled = false;
    w.on('message', (msg) => {
      if (settled) return;
      settled = true;
      if (msg?.error) reject(new Error(msg.error));
      else resolve(msg);
      w.terminate().catch(() => {});
    });
    w.on('error', (e) => {
      if (!settled) reject(e);
    });
    w.on('exit', (code) => {
      if (!settled && code !== 0) {
        settled = true;
        reject(new Error(`worker exit ${code}`));
      }
    });
  });
}

async function registerAndHeartbeat() {
  if (!COORDINATOR_PUBLIC || !PUBLIC_SIDECAR) {
    fastify.log.warn('COORDINATOR_PUBLIC_URL or PUBLIC_SIDECAR_URL missing');
    return;
  }
  const regUrl = peerProxyUrl(COORDINATOR_PUBLIC, 'register');
  await invokeViaLocalSidecar({
    localSidecarUrl: LOCAL_SIDECAR,
    targetUrl: regUrl,
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: { nodeId: NODE_ID, role: 'mapper', publicBaseUrl: PUBLIC_SIDECAR },
  });
  setInterval(() => {
    invokeViaLocalSidecar({
      localSidecarUrl: LOCAL_SIDECAR,
      targetUrl: peerProxyUrl(COORDINATOR_PUBLIC, 'heartbeat'),
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: { nodeId: NODE_ID },
    }).catch((e) => fastify.log.error({ err: String(e) }, 'heartbeat fail'));
  }, Number(process.env.HEARTBEAT_MS || 5000));
}

fastify.post('/internal/cluster-config', async (req) => {
  fastify.latestConfig = req.body;
  fastify.log.info({ epoch: req.body?.epoch }, 'mapper config');
  return { ok: true };
});

fastify.post('/mapper/work', async (req) => {
  const cfg = fastify.latestConfig;
  if (!cfg?.validators?.length || cfg.validators.length < 2) {
    return { error: 'cluster_config_not_ready' };
  }
  if (!cfg.aggregator) {
    return { error: 'no_aggregator_in_config' };
  }
  const { jobId, partitionId, artifactPath } = req.body || {};
  if (!jobId || !partitionId || !artifactPath) {
    return { error: 'jobId, partitionId, artifactPath required' };
  }
  const parsed = await parseWithOptionalWorker(artifactPath);
  const claimed = { counts: parsed.counts, uniqueSamples: parsed.uniqueSamples };
  const quorumNeeded = Math.floor(cfg.validators.length / 2) + 1;
  let accepts = 0;
  const acceptedBy = [];
  const rejections = [];
  for (const v of cfg.validators) {
    const url = peerProxyUrl(v.publicBaseUrl, 'validator/verify');
    try {
      const raw = await invokeViaLocalSidecar({
        localSidecarUrl: LOCAL_SIDECAR,
        targetUrl: url,
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: {
          jobId,
          partitionId,
          mapperNodeId: NODE_ID,
          claimed,
          artifactPath,
        },
      });
      if (!raw?.ok) {
        rejections.push({ validator: v.nodeId, transport: raw });
        continue;
      }
      const verdict = raw.body?.verdict ?? raw.verdict;
      if (verdict === 'ACCEPT') {
        accepts += 1;
        acceptedBy.push(v.nodeId);
      } else {
        rejections.push({ validator: v.nodeId, detail: raw });
      }
    } catch (e) {
      rejections.push({ validator: v.nodeId, err: String(e?.message ?? e) });
    }
  }
  if (accepts < quorumNeeded) {
    fastify.log.error(
      { accepts, quorumNeeded, rejections },
      'validation failed',
    );
    return {
      error: 'validation_quorum_failed',
      accepts,
      quorumNeeded,
      rejections,
    };
  }
  const aggUrl = peerProxyUrl(cfg.aggregator.publicBaseUrl, 'aggregator/commit');
  const quorumToken = acceptedBy.sort().join(',');
  const aggRes = await invokeViaLocalSidecar({
    localSidecarUrl: LOCAL_SIDECAR,
    targetUrl: aggUrl,
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: {
      jobId,
      partitionId,
      mapperNodeId: NODE_ID,
      counts: claimed.counts,
      uniqueSamples: claimed.uniqueSamples,
      quorumToken,
      acceptedByValidators: acceptedBy,
    },
  });
  if (!aggRes?.ok || aggRes.body?.error) {
    fastify.log.error({ aggRes }, 'aggregator commit failed');
    return { error: 'aggregator_commit_failed', aggRes };
  }

  if (COORDINATOR_PUBLIC) {
    await invokeViaLocalSidecar({
      localSidecarUrl: LOCAL_SIDECAR,
      targetUrl: peerProxyUrl(COORDINATOR_PUBLIC, `jobs/${jobId}/partition-done`),
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: { partitionId },
    });
  }

  return { ok: true, partitionId, accepts };
});

fastify.get('/mapper/health', async () => ({ ok: true, NODE_ID }));

await fastify.listen({ port: APP_PORT, host: '127.0.0.1' });
await registerAndHeartbeat();
fastify.log.info(`mapper listening ${APP_PORT}`);

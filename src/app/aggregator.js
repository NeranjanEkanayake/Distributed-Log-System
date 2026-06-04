import Fastify from 'fastify';
import { invokeViaLocalSidecar, peerProxyUrl } from '../lib/invokeViaSidecar.js';
import { SEVERITY_ORDER } from '../lib/severities.js';

const APP_PORT = Number(process.env.APP_PORT || 3400);
const LOCAL_SIDECAR = process.env.LOCAL_SIDECAR_URL || 'http://127.0.0.1:4400';
const NODE_ID = process.env.NODE_ID || 'aggregator-1';
const COORDINATOR_PUBLIC = process.env.COORDINATOR_PUBLIC_URL;
const PUBLIC_SIDECAR = process.env.PUBLIC_SIDECAR_URL;

const fastify = Fastify({ logger: true });
fastify.latestConfig = null;

/** jobId -> { counts, uniqueSamples, seenKeys:Set } */
const state = new Map();

function emptyCounts() {
  const o = {};
  for (const s of SEVERITY_ORDER) o[s] = 0;
  return o;
}

async function registerAndHeartbeat() {
  if (!COORDINATOR_PUBLIC || !PUBLIC_SIDECAR) {
    fastify.log.warn('COORDINATOR_PUBLIC_URL or PUBLIC_SIDECAR_URL missing');
    return;
  }
  await invokeViaLocalSidecar({
    localSidecarUrl: LOCAL_SIDECAR,
    targetUrl: peerProxyUrl(COORDINATOR_PUBLIC, 'register'),
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: { nodeId: NODE_ID, role: 'aggregator', publicBaseUrl: PUBLIC_SIDECAR },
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
  fastify.log.info({ epoch: req.body?.epoch }, 'aggregator config');
  return { ok: true };
});

fastify.post('/aggregator/commit', async (req) => {
  const {
    jobId,
    partitionId,
    counts,
    uniqueSamples,
    quorumToken,
    acceptedByValidators,
  } = req.body || {};
  if (!jobId || !partitionId || !counts || !quorumToken) {
    return { error: 'missing fields' };
  }
  const idem = `${jobId}:${partitionId}:${quorumToken}`;
  let job = state.get(jobId);
  if (!job) {
    job = {
      counts: emptyCounts(),
      uniqueSamples: {},
      seenKeys: new Set(),
    };
    state.set(jobId, job);
  }
  if (job.seenKeys.has(idem)) {
    fastify.log.info({ idem }, 'duplicate commit ignored');
    return { ok: true, duplicate: true };
  }
  job.seenKeys.add(idem);
  for (const s of SEVERITY_ORDER) {
    job.counts[s] += Number(counts[s] || 0);
  }
  if (uniqueSamples && typeof uniqueSamples === 'object') {
    for (const [sev, list] of Object.entries(uniqueSamples)) {
      const arr = Array.isArray(list) ? list : [];
      if (!job.uniqueSamples[sev]) job.uniqueSamples[sev] = [];
      const cur = job.uniqueSamples[sev];
      const cap = 200;
      for (const msg of arr) {
        if (cur.length >= cap) break;
        if (!cur.includes(msg)) cur.push(msg);
      }
    }
  }
  fastify.log.info(
    { jobId, partitionId, acceptedByValidators, idem },
    'partition committed',
  );
  return { ok: true, duplicate: false, jobId };
});

fastify.get('/aggregator/jobs/:jobId', async (req) => {
  const j = state.get(req.params.jobId);
  if (!j) return { error: 'unknown_job' };
  return {
    counts: j.counts,
    uniqueSamples: j.uniqueSamples,
    partitionsProcessed: j.seenKeys.size,
  };
});

fastify.get('/aggregator/health', async () => ({ ok: true, NODE_ID }));

await fastify.listen({ port: APP_PORT, host: '127.0.0.1' });
await registerAndHeartbeat();
fastify.log.info(`aggregator listening ${APP_PORT}`);

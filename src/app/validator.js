import Fastify from 'fastify';
import { analyzeFileArtifact } from '../lib/parseLines.js';
import { invokeViaLocalSidecar, peerProxyUrl } from '../lib/invokeViaSidecar.js';
import { SEVERITY_ORDER } from '../lib/severities.js';

const APP_PORT = Number(process.env.APP_PORT || 3301);
const LOCAL_SIDECAR = process.env.LOCAL_SIDECAR_URL || 'http://127.0.0.1:4301';
const NODE_ID = process.env.NODE_ID || 'validator-1';
const COORDINATOR_PUBLIC = process.env.COORDINATOR_PUBLIC_URL;
const PUBLIC_SIDECAR = process.env.PUBLIC_SIDECAR_URL;

const fastify = Fastify({ logger: true });
fastify.latestConfig = null;

function identicalCounts(claimed, actual) {
  const keys = new Set([
    ...Object.keys(claimed || {}),
    ...Object.keys(actual || {}),
  ]);
  for (const k of SEVERITY_ORDER) keys.add(k);
  for (const k of keys) {
    if (!k) continue;
    const a = Number(claimed[k] || 0);
    const b = Number(actual[k] || 0);
    if (a !== b) return false;
  }
  return true;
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
    body: { nodeId: NODE_ID, role: 'validator', publicBaseUrl: PUBLIC_SIDECAR },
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
  fastify.log.info({ epoch: req.body?.epoch }, 'validator config');
  return { ok: true };
});

fastify.post('/validator/verify', async (req) => {
  const { jobId, partitionId, mapperNodeId, claimed, artifactPath } =
    req.body || {};
  if (!artifactPath || !claimed?.counts) {
    return { verdict: 'REJECT', reason: 'bad_payload' };
  }
  const actual = await analyzeFileArtifact(artifactPath);
  const ok = identicalCounts(claimed.counts, actual.counts);
  const verdict = ok ? 'ACCEPT' : 'REJECT';
  fastify.log.info(
    { jobId, partitionId, mapperNodeId, verdict },
    'validator decision',
  );
  return {
    verdict,
    partitionId,
    recomputed: actual.counts,
  };
});

await fastify.listen({ port: APP_PORT, host: '127.0.0.1' });
await registerAndHeartbeat();
fastify.log.info(`validator listening ${APP_PORT}`);

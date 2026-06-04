import Fastify from 'fastify';
import path from 'path';
import { randomUUID } from 'crypto';
import { fileURLToPath } from 'url';
import { mkdir, writeFile } from 'fs/promises';
import {
  countLinesInFile,
  sliceLinesToFile,
} from '../lib/parseLines.js';
import { invokeViaLocalSidecar, peerProxyUrl } from '../lib/invokeViaSidecar.js';
import { SEVERITY_ORDER } from '../lib/severities.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.join(__dirname, '..', '..');

const APP_PORT = Number(process.env.APP_PORT || 3100);
const LOCAL_SIDECAR = process.env.LOCAL_SIDECAR_URL || 'http://127.0.0.1:4100';
const CHUNK_ROOT = process.env.CHUNK_DATA_DIR || path.join(ROOT, 'data', 'chunks');
const OUTPUT_ROOT = process.env.OUTPUT_DIR || path.join(ROOT, 'outputs');
const HEARTBEAT_MS = Number(process.env.HEARTBEAT_MS || 5000);
const HEARTBEAT_MISS = Number(process.env.HEARTBEAT_MISS || 3);

const fastify = Fastify({ logger: true });

const registry = new Map();
let configEpoch = 0;

const jobs = new Map();

function buildClusterSnapshot() {
  const mappers = [];
  const validators = [];
  let aggregator = null;
  for (const [_id, n] of registry) {
    if (n.role === 'mapper')
      mappers.push({ nodeId: _id, publicBaseUrl: n.publicBaseUrl });
    if (n.role === 'validator')
      validators.push({ nodeId: _id, publicBaseUrl: n.publicBaseUrl });
    if (n.role === 'aggregator')
      aggregator = { nodeId: _id, publicBaseUrl: n.publicBaseUrl };
  }
  return { mappers, validators, aggregator, epoch: configEpoch };
}

async function broadcastConfig(snapshot) {
  const payload = snapshot;
  const targets = [...registry.values()];
  const tasks = targets.map(async (n) => {
    const url = peerProxyUrl(n.publicBaseUrl, 'internal/cluster-config');
    await invokeViaLocalSidecar({
      localSidecarUrl: LOCAL_SIDECAR,
      targetUrl: url,
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: payload,
    });
  });
  await Promise.allSettled(tasks);
}

function quorumValidatorCount(snapshot) {
  return snapshot.validators.length;
}

function pruneStale(now = Date.now()) {
  let removed = false;
  for (const [id, node] of registry) {
    if (now - node.lastSeen > HEARTBEAT_MISS * HEARTBEAT_MS) {
      registry.delete(id);
      removed = true;
      fastify.log.warn({ id }, 'node pruned stale');
    }
  }
  return removed;
}

async function fetchAggregation(jobId, aggregatorBaseUrl) {
  const url = peerProxyUrl(aggregatorBaseUrl, `aggregator/jobs/${jobId}`);
  const res = await invokeViaLocalSidecar({
    localSidecarUrl: LOCAL_SIDECAR,
    targetUrl: url,
    method: 'GET',
    headers: { 'content-type': 'application/json' },
  });
  return res?.body ?? null;
}

async function fetchSidecarMetrics(publicBaseUrl) {
  try {
    const url = String(publicBaseUrl).replace(/\/$/, '') + '/sidecar/metrics';
    const res = await invokeViaLocalSidecar({
      localSidecarUrl: LOCAL_SIDECAR,
      targetUrl: url,
      method: 'GET',
      headers: { 'content-type': 'application/json' },
    });
    return res?.body ?? null;
  } catch (e) {
    return { error: String(e?.message ?? e) };
  }
}

function buildSeverityTable(counts) {
  const table = [];
  let total = 0;
  for (const sev of SEVERITY_ORDER) {
    const finalCount = Number(counts?.[sev] ?? 0);
    total += finalCount;
    table.push({ severity: sev, finalCount });
  }
  return { table, totalCounted: total };
}

function renderAsciiTable(table, totalCounted) {
  const headers = ['Severity', 'Final Count'];
  const rows = table.map((r) => [r.severity, String(r.finalCount)]);
  rows.push(['TOTAL', String(totalCounted)]);
  const widths = headers.map((h, i) =>
    Math.max(h.length, ...rows.map((r) => r[i].length)),
  );
  const fmtRow = (r) =>
    '| ' +
    r.map((c, i) => String(c).padEnd(widths[i])).join(' | ') +
    ' |';
  const sep =
    '+' + widths.map((w) => '-'.repeat(w + 2)).join('+') + '+';
  return [
    sep,
    fmtRow(headers),
    sep,
    ...rows.map(fmtRow),
    sep,
  ].join('\n');
}

async function writeJobOutput(jobId) {
  const job = jobs.get(jobId);
  if (!job) return;
  if (job.outputWritten) return;
  job.outputWritten = true;
  const completedAt = new Date();
  const cluster = job.clusterSnapshot;
  let aggregation = null;
  if (cluster?.aggregator?.publicBaseUrl) {
    try {
      aggregation = await fetchAggregation(jobId, cluster.aggregator.publicBaseUrl);
    } catch (e) {
      fastify.log.error({ err: String(e?.message ?? e) }, 'fetchAggregation failed');
    }
  }
  const counts = aggregation?.counts ?? {};
  const { table, totalCounted } = buildSeverityTable(counts);
  const ascii = renderAsciiTable(table, totalCounted);

  const sidecarMetrics = [];
  const allNodes = [
    ...(cluster?.mappers ?? []),
    ...(cluster?.validators ?? []),
    cluster?.aggregator,
  ].filter(Boolean);
  for (const n of allNodes) {
    const m = await fetchSidecarMetrics(n.publicBaseUrl);
    sidecarMetrics.push({ nodeId: n.nodeId, publicBaseUrl: n.publicBaseUrl, metrics: m });
  }

  const startedAt = job.startedAt ? new Date(job.startedAt) : null;
  const durationMs = startedAt ? completedAt.getTime() - startedAt.getTime() : null;
  const validatorCount = cluster?.validators?.length ?? 0;
  const quorumNeeded = Math.floor(validatorCount / 2) + 1;

  const output = {
    jobId,
    status: job.status,
    startedAt: startedAt ? startedAt.toISOString() : null,
    completedAt: completedAt.toISOString(),
    durationMs,
    logFile: {
      path: job.logFilePath,
      lineCount: job.lineCount,
    },
    cluster: {
      epoch: cluster?.epoch,
      coordinator: { nodeId: process.env.NODE_ID || 'coord-app' },
      mappers: cluster?.mappers ?? [],
      validators: cluster?.validators ?? [],
      aggregator: cluster?.aggregator ?? null,
    },
    workDistribution: {
      algorithm: 'line-range partitioning + round-robin mapper assignment',
      base: job.base,
      partitionCount: job.partitions?.length ?? 0,
      partitions: job.partitions ?? [],
    },
    validation: {
      algorithm: 'majority quorum (independent recompute)',
      validatorCount,
      quorumNeeded,
      rule: 'quorumNeeded = floor(numberOfValidators / 2) + 1',
    },
    aggregation: {
      algorithm: 'severity-wise summation with idempotency',
      idempotencyKey: 'jobId:partitionId:quorumToken',
      partitionsProcessed: aggregation?.partitionsProcessed ?? 0,
    },
    consistency: {
      perPartition: 'strong (validator majority quorum)',
      globalAggregation: 'eventual (all partitions converge into final counts)',
      duplicateHandling: 'idempotent commit at aggregator',
      delivery: 'at-least-once via sidecar retries, made safe by idempotency',
    },
    result: {
      table,
      totalCounted,
      asciiTable: ascii,
      counts,
      uniqueSamples: aggregation?.uniqueSamples ?? {},
    },
    sidecarMetrics,
  };

  await mkdir(OUTPUT_ROOT, { recursive: true });
  const file = path.join(OUTPUT_ROOT, `${jobId}.json`);
  const latest = path.join(OUTPUT_ROOT, 'latest.json');
  const json = JSON.stringify(output, null, 2);
  await writeFile(file, json, 'utf8');
  await writeFile(latest, json, 'utf8');
  fastify.log.info(
    { jobId, file, totalCounted, table },
    'job output written',
  );
}

fastify.post('/register', async (req) => {
  const now = Date.now();
  pruneStale(now);
  const { nodeId, role, publicBaseUrl } = req.body || {};
  if (!nodeId || !role || !publicBaseUrl) {
    return { error: 'nodeId, role, publicBaseUrl required' };
  }
  registry.set(nodeId, { role, publicBaseUrl, lastSeen: now });
  configEpoch += 1;
  const snapshot = { ...buildClusterSnapshot(), epoch: configEpoch };
  await broadcastConfig(snapshot);
  fastify.log.info({ nodeId, role, epoch: configEpoch }, 'registered');
  return { ok: true, epoch: configEpoch };
});

fastify.post('/heartbeat', async (req) => {
  const { nodeId } = req.body || {};
  if (!nodeId) return { error: 'nodeId required' };
  const n = registry.get(nodeId);
  if (!n) return { ok: false, reason: 'unknown_node' };
  n.lastSeen = Date.now();
  return { ok: true };
});

fastify.get('/cluster', async () => {
  pruneStale();
  return buildClusterSnapshot();
});

fastify.post('/internal/cluster-config', async (req) => {
  fastify.latestConfig = req.body;
  fastify.log.info(
    { epoch: req.body?.epoch, mappers: req.body?.mappers?.length },
    'received cluster config',
  );
  return { ok: true };
});

fastify.post('/jobs', async (req) => {
  pruneStale();
  const { logFilePath } = req.body || {};
  if (!logFilePath) {
    req.log.error('logFilePath missing');
    return { error: 'logFilePath required' };
  }
  const resolved = path.isAbsolute(logFilePath)
    ? logFilePath
    : path.join(ROOT, logFilePath);
  const snap = buildClusterSnapshot();
  if (!snap.mappers.length) {
    return { error: 'no_mappers_registered' };
  }
  if (quorumValidatorCount(snap) < 2) {
    return { error: 'need_at_least_two_validators', have: quorumValidatorCount(snap) };
  }
  if (!snap.aggregator) {
    return { error: 'no_aggregator_registered' };
  }
  const jobId = randomUUID();
  await mkdir(path.join(CHUNK_ROOT, jobId), { recursive: true });
  const lineCount = await countLinesInFile(resolved);
  if (lineCount === 0) {
    return { error: 'empty_log_file' };
  }
  const m = snap.mappers.length;
  const base = Math.ceil(lineCount / m);
  const parts = [];
  let start = 1;
  let i = 0;
  while (start <= lineCount) {
    const end = Math.min(lineCount, start + base - 1);
    const partitionId = `${jobId}-p-${i}`;
    const cp = path.join(CHUNK_ROOT, jobId, `part-${i}.txt`);
    await sliceLinesToFile(resolved, start, end, cp);
    const mapper = snap.mappers[i % snap.mappers.length];
    parts.push({
      partitionIndex: i,
      partitionId,
      lineRange: { start, end },
      lineCount: end - start + 1,
      artifactPath: cp,
      mapperNodeId: mapper.nodeId,
      mapperPublicBaseUrl: mapper.publicBaseUrl,
    });
    i += 1;
    start = end + 1;
  }
  const startedAt = Date.now();
  jobs.set(jobId, {
    total: parts.length,
    done: 0,
    status: 'running',
    logFilePath: resolved,
    lineCount,
    base,
    partitions: parts,
    clusterSnapshot: snap,
    startedAt,
    outputWritten: false,
  });
  const dispatch = parts.map(async (p) => {
    const targetUrl = peerProxyUrl(p.mapperPublicBaseUrl, 'mapper/work');
    const body = {
      jobId,
      partitionId: p.partitionId,
      artifactPath: p.artifactPath,
      lineRange: p.lineRange,
    };
    try {
      await invokeViaLocalSidecar({
        localSidecarUrl: LOCAL_SIDECAR,
        targetUrl,
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body,
      });
    } catch (e) {
      fastify.log.error(
        { err: String(e?.message ?? e), partitionId: p.partitionId },
        'mapper invoke failed',
      );
    }
  });
  Promise.all(dispatch).catch((e) =>
    fastify.log.error({ err: String(e) }, 'dispatch errors'),
  );
  return { jobId, partitions: parts.length, lineCount };
});

fastify.post('/jobs/:jobId/partition-done', async (req) => {
  const { jobId } = req.params;
  const j = jobs.get(jobId);
  if (!j) return { ok: false, reason: 'unknown_job' };
  j.done += 1;
  if (j.done >= j.total && j.status !== 'complete') {
    j.status = 'complete';
    setImmediate(() => {
      writeJobOutput(jobId).catch((e) =>
        fastify.log.error({ err: String(e?.message ?? e) }, 'writeJobOutput failed'),
      );
    });
  }
  return { ok: true, progress: `${j.done}/${j.total}`, status: j.status };
});

fastify.get('/jobs/:jobId', async (req) => {
  const j = jobs.get(req.params.jobId);
  if (!j) return { error: 'unknown_job' };
  return {
    total: j.total,
    done: j.done,
    status: j.status,
    logFilePath: j.logFilePath,
    lineCount: j.lineCount,
    partitionCount: j.partitions?.length ?? 0,
    outputWritten: j.outputWritten === true,
  };
});

setInterval(() => {
  if (pruneStale()) {
    configEpoch += 1;
    const snap = { ...buildClusterSnapshot(), epoch: configEpoch };
    broadcastConfig(snap).catch((e) =>
      fastify.log.error({ err: String(e) }, 're-broadcast failed'),
    );
  }
}, HEARTBEAT_MS).unref();

await fastify.listen({ port: APP_PORT, host: '127.0.0.1' });
fastify.log.info(`coordinator app on ${APP_PORT}, output dir ${OUTPUT_ROOT}`);
